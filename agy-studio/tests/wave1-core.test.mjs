import assert from 'node:assert/strict';
import { once } from 'node:events';
import fsp from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import WebSocket from 'ws';
import {
  applyMarkdownMutation, computeUnifiedDiff, extractMarkdownStructure, makeRevision, StudioHub, withPathLock,
} from '../server/live-hub.mjs';
import { scanWorkspaceFiles, StudioDaemon } from '../server/studio-daemon.mjs';
import { searchWorkspaceContent } from '../server/workspace-index.mjs';
import { writeSpreadsheetFromUniver } from '../server/office-xlsx.mjs';
import { writeDocxBlocks } from '../server/office-docx.mjs';
import { writePptxDeck } from '../server/office-pptx.mjs';

const pluginRoot = fileURLToPath(new URL('../', import.meta.url));

async function fixture(t, { serve = true } = {}) {
  const temp = await fsp.realpath(await fsp.mkdtemp(path.join(os.tmpdir(), 'studio-wave1-')));
  const workspace = path.join(temp, 'workspace');
  const dataDir = path.join(temp, 'data');
  await fsp.mkdir(workspace);
  const hub = new StudioHub({ pluginRoot, dataDir });
  const daemon = new StudioDaemon({ hub, pluginRoot, defaultWorkspace: workspace });
  const events = [];
  hub.onBroadcast((event) => events.push(event));
  t.after(async () => {
    await daemon.stop();
    for (const client of hub.liveDocs.clients.keys()) hub.liveDocs.leave(client);
    hub.liveModule.retireLiveStorage();
    hub.close();
    await fsp.rm(temp, { recursive: true, force: true });
  });
  if (serve) await daemon.start();

  async function api(route, body, status = 200) {
    const res = await fetch(`${daemon.baseUrl}/api/${route}`, body === undefined ? undefined : {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(body),
    });
    const payload = await res.json();
    assert.equal(res.status, status, `${route}: ${JSON.stringify(payload)}`);
    return payload;
  }

  return { workspace, dataDir, hub, daemon, events, api };
}

function withQuery(route, params) {
  return `${route}?${new URLSearchParams(params)}`;
}

function utf16(text, bigEndian = false) {
  const bytes = Buffer.from('\uFEFF' + text, 'utf16le');
  return bigEndian ? bytes.swap16() : bytes;
}

test('file locks run FIFO, release on failure, and allow independent writes', async (t) => {
  const { hub, workspace } = await fixture(t, { serve: false });
  const target = path.join(workspace, 'one.md');
  const aliasDir = path.join(workspace, 'alias');
  const alias = path.join(aliasDir, 'one.md');
  await fsp.symlink(workspace, aliasDir, 'junction');
  const timeline = [];
  const hold = Promise.withResolvers();
  const started = Promise.withResolvers();
  const first = hub.withFileLock(target, async () => {
    timeline.push('first in');
    started.resolve();
    await hold.promise;
    timeline.push('first out');
  });
  const second = assert.rejects(withPathLock(alias, () => {
    timeline.push('second');
    throw new Error('expected failure');
  }), /expected failure/);
  const third = hub.withFileLock(target, () => timeline.push('third'));
  await started.promise;
  try {
    await withPathLock(path.join(workspace, 'two.md'), () => timeline.push('independent'));
    assert.deepEqual(timeline, ['first in', 'independent']);
  } finally {
    hold.resolve();
  }
  await Promise.all([first, second, third]);
  assert.deepEqual(timeline, ['first in', 'independent', 'first out', 'second', 'third']);

  await fsp.writeFile(target, '# Notes\n');
  await Promise.all(['one', 'two', 'three'].map((line) => hub.applyMarkdownEdit({
    filePath: target, mutateText: (text) => text + line + '\n',
  })));
  assert.equal(await fsp.readFile(target, 'utf8'), '# Notes\none\ntwo\nthree\n');
});

test('text open, save, and Markdown edits preserve BOM, CRLF, and UTF-16 bytes', async (t) => {
  const { workspace, api, hub, daemon } = await fixture(t);
  const code = path.join(workspace, 'code.txt');
  const markdown = path.join(workspace, 'notes.md');
  await fsp.writeFile(code, utf16('α\r\nfirst\r\n'));
  await fsp.writeFile(markdown, utf16('# Notes\r\nold\r\n', true));

  const opened = await api('code/open', { filePath: code });
  assert.equal(opened.content, 'α\nfirst\n');
  assert.deepEqual([opened.bom, opened.eol, opened.encoding], [true, '\r\n', 'utf16le']);
  assert.equal(opened.revision, makeRevision('code', opened.content));
  const fromStat = await api(withQuery('fs/stat', { path: code }));
  assert.equal(fromStat.revision, opened.revision);

  const save = await api('code/save', { filePath: code, content: 'α\nupdated 😉\n', baseRevision: opened.revision, recordDiff: true });
  assert.deepEqual(await fsp.readFile(code), utf16('α\r\nupdated 😉\r\n'));
  const stale = await api('code/save', { filePath: code, content: 'stale', baseRevision: opened.revision }, 409);
  assert.equal(stale.code, 'STUDIO_STALE_REVISION');
  assert.equal(stale.currentRevision, save.revision);
  assert.equal(stale.expectedRevision, opened.revision);

  const base = await hub.readMarkdownState(markdown);
  assert.deepEqual([base.bom, base.eol, base.encoding], [true, '\r\n', 'utf16be']);
  const saved = await api('md/save', { filePath: markdown, content: '# Notes\nsaved\n', baseRevision: base.revision, recordDiff: true });
  assert.ok(saved.diffId);
  const edited = await api('md/edit', { filePath: markdown, baseRevision: saved.revision, heading: '# Notes', newString: 'new body' });
  assert.deepEqual(await fsp.readFile(markdown), utf16('# Notes\r\nnew body\r\n', true));
  await api('diff/rollback', { id: edited.diffId });
  assert.deepEqual(await fsp.readFile(markdown), utf16('# Notes\r\nsaved\r\n', true));
  await api('diff/rollback', { id: saved.diffId });
  assert.deepEqual(await fsp.readFile(markdown), utf16('# Notes\r\nold\r\n', true));
  await api('diff/redo', { id: saved.diffId });
  await api('diff/redo', { id: edited.diffId });
  assert.deepEqual(await fsp.readFile(markdown), utf16('# Notes\r\nnew body\r\n', true));

  const utf8 = path.join(workspace, 'bom.txt');
  const bytes = Buffer.from('\uFEFFone\r\ntwo\nthree\r\n');
  await fsp.writeFile(utf8, bytes);
  await hub.writeTextDocument(utf8, 'one\ntwo\nthree\n', { bom: false, encoding: 'utf16le' });
  assert.deepEqual(await fsp.readFile(utf8), bytes);

  const binary = path.join(workspace, 'binary.txt');
  await fsp.writeFile(binary, Buffer.from([0, 0, 0, 0]));
  const badOpen = await api('code/open', { filePath: binary }, 422);
  assert.equal(badOpen.code, 'MP_BINARY');
  const badSave = await api('code/save', { filePath: code, content: '\uD800' }, 422);
  assert.equal(badSave.code, 'MP_ENCODING');
  assert.deepEqual(await fsp.readFile(code), utf16('α\r\nupdated 😉\r\n'));
  await api('code/open', { filePath: path.join(workspace, 'missing.txt') }, 404);
  await api('code/save', {}, 400);

  const parallel = await Promise.all(['first editor\n', 'second editor\n'].map(async (content) => {
    const res = await fetch(`${daemon.baseUrl}/api/code/save`, {
      method: 'POST', body: JSON.stringify({ filePath: code, content, baseRevision: save.revision }),
    });
    return { status: res.status, content, payload: await res.json() };
  }));
  assert.deepEqual(parallel.map((result) => result.status).sort(), [200, 409]);
  const winner = parallel.find((result) => result.status === 200);
  const loser = parallel.find((result) => result.status === 409);
  assert.equal(loser.payload.currentRevision, winner.payload.revision);
  assert.deepEqual(await fsp.readFile(code), utf16(winner.content.replace(/\n/g, '\r\n')));
});

test('Markdown structure and mutations handle fenced content, sections, and original batch coordinates', () => {
  const source = [
    '---', 'title: Sample', '# Frontmatter comment', '---', '# Intro ##', 'Intro body',
    '## Results & Notes', 'Old result', '````js', '# Inside fence', '```', '## Still inside', '````',
    '~~~mermaid', 'graph TD', '  A --> B', '~~~', '$$x^2$$', '$$', 'y = z', '$$', '',
    '# Next', 'End',
  ].join('\n') + '\n';
  const structure = extractMarkdownStructure(source);
  assert.deepEqual(structure.frontmatter, { raw: 'title: Sample\n# Frontmatter comment', startLine: 1, endLine: 4 });
  assert.deepEqual(structure.headings, [
    { level: 1, title: 'Intro', slug: 'intro', line: 5, endLine: 22 },
    { level: 2, title: 'Results & Notes', slug: 'results-notes', line: 7, endLine: 22 },
    { level: 1, title: 'Next', slug: 'next', line: 23, endLine: 24 },
  ]);
  assert.deepEqual(structure.mathBlocks, [
    { startLine: 18, endLine: 18, latex: 'x^2' },
    { startLine: 19, endLine: 21, latex: 'y = z' },
  ]);
  assert.deepEqual(structure.mermaidBlocks, [{ startLine: 14, endLine: 17, code: 'graph TD\n  A --> B' }]);

  const input = '# One\nold\n\n## Nested\nchild\n\n# Two\nlast\n';
  const mutate = (spec) => applyMarkdownMutation(input, spec);
  assert.equal(mutate({ heading: 'ONE', newString: 'replacement' }), '# One\nreplacement\n# Two\nlast\n');
  assert.equal(mutate({ heading: '# One', newString: '# Renamed\nnew' }), '# Renamed\nnew\n# Two\nlast\n');
  assert.equal(mutate({ heading: 'nested', headingLevel: 2, sectionMode: 'append', newString: 'more' }),
    '# One\nold\n\n## Nested\nchild\nmore\n\n# Two\nlast\n');
  assert.equal(mutate({ heading: 'Nested', sectionMode: 'prepend', newString: 'start' }),
    '# One\nold\n\n## Nested\nstart\nchild\n\n# Two\nlast\n');
  assert.equal(mutate({ heading: 'nested', sectionMode: 'insertAfter', newString: '# Inserted' }),
    '# One\nold\n\n## Nested\nchild\n\n# Inserted\n# Two\nlast\n');
  assert.equal(mutate({ edits: [
    { heading: 'nested', newString: 'updated child' },
    { oldString: 'last', newString: 'end' },
    { fromLine: 2, toLine: 2, newString: 'start' },
    { appendString: 'tail' },
  ] }), '# One\nstart\n\n## Nested\nupdated child\n# Two\nend\ntail');
  assert.throws(() => mutate({ edits: [{ heading: 'One', newString: 'body' }, { oldString: 'child', newString: 'collision' }] }),
    { code: 'STUDIO_BAD_REQUEST' });
  assert.throws(() => mutate({ heading: 'Nested', headingLevel: 1, newString: 'mismatch' }), /heading not found/);
  assert.equal(applyMarkdownMutation('word word\r\nword', { oldString: 'word', newString: '$&', replaceAll: true }), '$& $&\n$&');
  assert.equal(applyMarkdownMutation('old old', { oldString: 'old', newString: 'new' }), 'new old');
  assert.deepEqual(extractMarkdownStructure('```mermaid\nA --> B\n```').mermaidBlocks,
    [{ startLine: 1, endLine: 3, code: 'A --> B' }]);
  const unfinishedMath = extractMarkdownStructure('$$\n# Repeated\n# Repeated\n');
  assert.deepEqual(unfinishedMath.mathBlocks, []);
  assert.deepEqual(unfinishedMath.headings.map((heading) => heading.slug), ['repeated', 'repeated-1']);
});

test('guarded rollback and redo return structured conflicts and retain exact snapshots', async (t) => {
  const { workspace, api, events } = await fixture(t);
  const filePath = path.join(workspace, 'rounds.txt');
  const original = 'alpha\nsecond\nomega\n';
  const changed = 'alpha\nchanged\nomega\n';
  await fsp.writeFile(filePath, original);
  const opened = await api('code/open', { filePath });
  const saved = await api('code/save', { filePath, content: changed, baseRevision: opened.revision, recordDiff: true });
  const id = saved.diffId;
  assert.ok(id);
  const { detail } = await api(withQuery('diff/detail', { id }));
  assert.deepEqual(detail.stats, { additions: 1, deletions: 1 });
  assert.deepEqual(detail.hunks, [{
    oldStart: 1, oldLines: 3, newStart: 1, newLines: 3, header: '@@ -1,3 +1,3 @@',
    lines: [
      { type: 'context', text: 'alpha', oldLine: 1, newLine: 1 },
      { type: 'del', text: 'second', oldLine: 2, newLine: null },
      { type: 'add', text: 'changed', oldLine: null, newLine: 2 },
      { type: 'context', text: 'omega', oldLine: 3, newLine: 3 },
    ],
  }]);

  await api('diff/redo', { id }, 409);
  await fsp.writeFile(filePath, 'External edit\n');
  const conflict = await api('diff/rollback', { id }, 409);
  assert.equal(conflict.code, 'STUDIO_ROLLBACK_CONFLICT');
  assert.equal(conflict.expectedRevision, saved.revision);
  assert.equal(conflict.currentRevision, makeRevision('code', 'External edit\n'));
  assert.equal(await fsp.readFile(filePath, 'utf8'), 'External edit\n');
  const rolled = await api('diff/rollback', { id, force: true });
  assert.equal(rolled.rolledBackId, id);
  assert.equal(await fsp.readFile(filePath, 'utf8'), original);
  assert.equal(typeof (await api(withQuery('diff/detail', { id }))).detail.undoneAt, 'number');

  await fsp.writeFile(filePath, 'External edit after undo\n');
  const redoConflict = await api('diff/redo', { id }, 409);
  assert.equal(redoConflict.code, 'STUDIO_ROLLBACK_CONFLICT');
  assert.equal(redoConflict.expectedRevision, opened.revision);
  await api('diff/redo', { id, force: true });
  await api('diff/rollback', { id });
  const redone = await api('diff/redo', { id });
  assert.equal(redone.redoneId, id);
  assert.equal((await api(withQuery('diff/detail', { id }))).detail.undoneAt, null);
  assert.equal(await fsp.readFile(filePath, 'utf8'), changed);
  assert.ok(events.some((event) => event.type === 'file-updated' && event.actor === 'redo' && event.diffId === id));
});

test('diffs split separated changes, detect EOF changes, cap large inputs, and prune per file', async (t) => {
  const { workspace, hub } = await fixture(t, { serve: false });
  const diff = computeUnifiedDiff('a\n1\n2\n3\n4\nz\n', 'b\n1\n2\n3\n4\nZ\n', 1);
  assert.deepEqual(diff.hunks.map((hunk) => [hunk.oldStart, hunk.oldLines, hunk.newStart, hunk.newLines]),
    [[1, 2, 1, 2], [5, 2, 5, 2]]);
  assert.equal(computeUnifiedDiff('', 'first\n').hunks[0].header, '@@ -0,0 +1 @@');
  assert.equal(computeUnifiedDiff('x', 'x\n').additions, 1);
  assert.equal(computeUnifiedDiff('x'.repeat(410_000), '').truncated, true);

  const filePath = path.join(workspace, 'many.txt');
  const other = path.join(workspace, 'other.txt');
  hub.recordDiff({ filePath: other, beforeBytes: 'a', afterBytes: 'b' });
  const ids = [];
  for (let i = 0; i < 68; i++) {
    ids.push(hub.recordDiff({ filePath, beforeBytes: String(i), afterBytes: String(i + 1) }).id);
  }
  assert.deepEqual(hub.listDiffs(filePath, 100).map((entry) => entry.id), ids.slice(-60).reverse());
  assert.equal(hub.getDiffDetail(ids[7]), null);
  assert.equal(hub.listDiffs(other).length, 1);
});

test('Markdown structure and undo/redo use the active room and live saves preserve the disk format', async (t) => {
  const { workspace, api, hub, events } = await fixture(t);
  const filePath = path.join(workspace, 'live.md');
  await fsp.writeFile(filePath, utf16('# Live\r\nbefore\r\n'));
  const opened = await api('md/open', { filePath });
  assert.ok(opened.live);
  const edited = await api('md/edit', { filePath, baseRevision: opened.revision, spec: { heading: 'live', newString: '# New\nbody' } });
  assert.equal(edited.authority, 'live');
  assert.equal((await api('md/structure', { filePath })).structure.headings[0].title, 'New');
  assert.deepEqual(await fsp.readFile(filePath), utf16('# Live\r\nbefore\r\n'));

  const undo = await api('diff/rollback', { id: edited.diffId });
  assert.equal(undo.mode, 'live-room');
  assert.equal((await hub.readMarkdownState(filePath)).text, '# Live\nbefore\n');
  const redo = await api('diff/redo', { id: edited.diffId });
  assert.equal(redo.mode, 'live-room');
  const state = await hub.readMarkdownState(filePath);
  assert.equal(state.text, '# New\nbody\n');
  const receipts = events.filter((event) => event.type === 'live-refresh');
  assert.equal(receipts.length, 3);
  assert.equal(receipts.at(-1).forceSave, true);

  const saved = await api('md/save', {
    filePath, client: opened.live.client, epoch: state.epoch, version: state.version,
    content: state.text, baseRevision: state.revision,
  });
  assert.equal(saved.savedVersion, state.version);
  assert.equal(saved.diskHash.length, 64);
  assert.deepEqual(await fsp.readFile(filePath), utf16('# New\r\nbody\r\n'));
});

test('annotation CRUD persists anchors and broadcasts changes', async (t) => {
  const { workspace, dataDir, api, events } = await fixture(t);
  const filePath = path.join(workspace, 'video.mp4');
  const { annotation } = await api('annotations/upsert', {
    filePath, kind: 'timestamp', anchor: { timeSeconds: 12.5 }, content: 'Start', color: 'purple', author: 'reviewer',
  });
  assert.equal(annotation.fileKind, 'media');
  assert.equal(annotation.resolved, false);
  const reopened = new StudioHub({ pluginRoot, dataDir });
  try {
    assert.deepEqual(reopened.listAnnotations(null, workspace), [annotation]);
    assert.deepEqual(reopened.listAnnotations(null, path.join(workspace, 'other')), []);
  } finally {
    reopened.close();
  }
  const update = await api('annotations/upsert', { id: annotation.id, resolved: true, color: null });
  assert.equal(update.annotation.resolved, true);
  assert.equal(update.annotation.color, null);
  assert.equal(update.annotation.createdAt, annotation.createdAt);
  assert.deepEqual(update.annotation.anchor, { timeSeconds: 12.5 });
  assert.deepEqual((await api(withQuery('annotations/list', { path: filePath }))).annotations, [update.annotation]);
  assert.equal((await api('annotations/delete', { id: annotation.id })).deleted, true);
  assert.deepEqual((await api('annotations/list')).annotations, []);
  assert.deepEqual(events.filter((event) => event.type === 'annotation-updated').map((event) => event.action),
    ['upsert', 'upsert', 'delete']);
  await api('annotations/upsert', { anchor: { line: 1 } }, 400);
});

test('filesystem APIs serialize creation, move metadata and watchers, and safely duplicate, download, and delete', async (t) => {
  const { workspace, hub, daemon, api, events } = await fixture(t);
  const folder = path.join(workspace, 'old');
  const moved = path.join(workspace, 'new');
  const filePath = path.join(folder, '表 (A).txt');
  const renamed = path.join(moved, '表 (A).txt');
  await api('fs/mkdir', { dirPath: folder });
  const results = await Promise.all(['one', 'two'].map((content) => fetch(`${daemon.baseUrl}/api/fs/create`, {
    method: 'POST',
    body: JSON.stringify({ filePath, content }),
  })));
  assert.deepEqual(results.map((response) => response.status).sort(), [200, 409]);
  const original = await fsp.readFile(filePath);
  await Promise.all(results.map((response) => response.json()));
  hub.recordRecentFile(filePath, folder, { line: 3 });
  const { annotation } = await api('annotations/upsert', { filePath, anchor: { line: 3 } });

  const occupied = path.join(workspace, 'occupied');
  await fsp.mkdir(occupied);
  await fsp.writeFile(path.join(occupied, 'keep.txt'), 'keep');
  const conflict = await api('fs/rename', { fromPath: folder, toPath: occupied, overwrite: true }, 409);
  assert.equal(conflict.code, 'ENOTEMPTY');
  assert.equal(await fsp.readFile(path.join(occupied, 'keep.txt'), 'utf8'), 'keep');
  assert.equal(hub.listAnnotations(filePath)[0].id, annotation.id);
  assert.equal(hub.listRecentFiles()[0].filePath, filePath);

  await fsp.mkdir(moved);
  await api('fs/rename', { fromPath: folder, toPath: moved, overwrite: true });
  assert.deepEqual(await fsp.readFile(renamed), original);
  assert.ok(daemon.fileWatchers.has(renamed));
  assert.ok(!daemon.fileWatchers.has(filePath));
  assert.equal(hub.listRecentFiles()[0].workspacePath, moved);
  assert.deepEqual(hub.listRecentFiles()[0].position, { line: 3 });
  assert.equal(hub.listAnnotations(renamed)[0].id, annotation.id);
  assert.equal(hub.listAnnotations(filePath).length, 0);

  const automatic = await api('fs/duplicate', { filePath: renamed });
  assert.equal(automatic.copyPath, path.join(moved, '表 (A)-copy.txt'));
  const custom = await api('fs/duplicate', { filePath: renamed, targetPath: path.join(moved, 'other.txt') });
  assert.deepEqual(await fsp.readFile(custom.copyPath), original);
  await api('fs/duplicate', { filePath: renamed, targetPath: custom.copyPath }, 409);
  await api('fs/rename', { fromPath: custom.copyPath, toPath: renamed }, 409);
  await api('fs/rename', { fromPath: custom.copyPath, toPath: renamed, overwrite: true });

  const stat = await api(withQuery('fs/stat', { path: renamed }));
  assert.deepEqual([stat.exists, stat.size, stat.category], [true, original.length, 'code']);
  const download = await fetch(`${daemon.baseUrl}/api/${withQuery('fs/download', { path: renamed })}`);
  assert.equal(download.status, 200);
  assert.equal(download.headers.get('content-type'), 'text/plain');
  assert.equal(download.headers.get('content-disposition'), "attachment; filename*=UTF-8''%E8%A1%A8%20%28A%29.txt");
  assert.deepEqual(Buffer.from(await download.arrayBuffer()), original);
  await api('fs/delete', { targetPath: workspace, recursive: true }, 400);
  await api('fs/delete', { targetPath: moved }, 409);
  await api('fs/delete', { targetPath: automatic.copyPath });
  await api('fs/delete', { targetPath: moved, recursive: true });
  assert.ok(!daemon.fileWatchers.has(renamed));
  assert.equal((await api(withQuery('fs/stat', { path: renamed }))).exists, false);
  await api('fs/delete', { targetPath: renamed }, 404);
  assert.ok(events.some((event) => event.type === 'fs-changed' && event.action === 'rename' && event.toPath === moved));
  assert.ok(events.some((event) => event.type === 'fs-changed' && event.action === 'delete' && event.targetPath === moved));
  assert.ok(events.some((event) => event.type === 'fs-changed' && event.action === 'duplicate' && event.copyPath === automatic.copyPath));
});

async function writeOfficeFixtures(workspace) {
  const xlsx = path.join(workspace, 'data.xlsx');
  const docx = path.join(workspace, 'blocks.docx');
  const pptx = path.join(workspace, 'slides.pptx');
  await Promise.all([
    writeSpreadsheetFromUniver(xlsx, {
      sheetOrder: ['sheet'], sheets: { sheet: { name: 'Measurements', cellData: { 1: { 2: { v: 'Needle cell' } } } } },
    }),
    writeDocxBlocks(docx, [
      { kind: 'paragraph', text: 'Needle paragraph' },
      { kind: 'table', rows: [[{ text: 'Needle table' }]] },
    ]),
    writePptxDeck(pptx, {
      title: 'Samples', layout: '16:9', slides: [{
        elements: [{ type: 'text', x: 10, y: 20, w: 250, h: 40, text: 'Needle slide' }],
        notes: 'Needle speaker note',
      }],
    }),
  ]);
  return { xlsx, docx, pptx };
}

test('cross-format search returns jump coordinates and supports workspace filters', async (t) => {
  const { workspace, api } = await fixture(t);
  const nested = path.join(workspace, 'chapter', 'notes');
  await fsp.mkdir(nested, { recursive: true });
  await Promise.all([
    fsp.writeFile(path.join(nested, 'article.md'), '# Topic\nA Needle entry\n'),
    fsp.writeFile(path.join(workspace, 'script.js'), 'const needle = true;\n'),
    fsp.writeFile(path.join(workspace, 'values.csv'), 'a,b\n1,Needle item\n'),
    fsp.writeFile(path.join(workspace, 'scene.vtt'), utf16('WEBVTT\r\n\r\n00:01.250 --> 00:03.000\r\nNeedle caption\r\n')),
    fsp.writeFile(path.join(workspace, '.hidden.txt'), 'Needle hidden\n'),
    fsp.writeFile(path.join(workspace, 'corrupt.docx'), 'corrupt Office archive'),
    writeOfficeFixtures(workspace),
  ]);
  const tree = await scanWorkspaceFiles(workspace, { category: 'markdown', query: 'article' });
  assert.deepEqual(tree.files.map((file) => file.relativePath), ['chapter/notes/article.md']);
  assert.equal(tree.directories[0].children[0].directoryPath, nested);
  assert.equal(tree.directories[0].fileCount, 1);
  assert.equal((await scanWorkspaceFiles(workspace, 1)).files.length, 1);
  assert.equal((await scanWorkspaceFiles(workspace, { includeHidden: true, query: 'hidden' })).files[0].name, '.hidden.txt');
  assert.equal((await api(withQuery('workspace/tree', { category: 'markdown' }))).files.length, 1);

  const hits = await searchWorkspaceContent(workspace, { query: 'needle' });
  const bySnippet = (snippet) => hits.find((hit) => hit.snippet.includes(snippet));
  assert.equal(hits.length, 9);
  assert.deepEqual(bySnippet('entry').jump, { line: 2, column: 3 });
  assert.deepEqual(bySnippet('true').jump, { line: 1, column: 7 });
  assert.deepEqual(bySnippet('item').jump, { line: 2, column: 3 });
  assert.deepEqual(bySnippet('caption').jump, { line: 4, column: 1, timeSeconds: 1.25 });
  assert.deepEqual(bySnippet('cell').jump, { sheet: 'Measurements', address: 'C2' });
  assert.deepEqual(bySnippet('paragraph').jump, { blockId: 'p-1' });
  assert.deepEqual(bySnippet('table').jump, { blockId: 'tbl-2' });
  assert.deepEqual(bySnippet('slide').jump, { slideIndex: 1 });
  assert.deepEqual(bySnippet('speaker').jump, { slideIndex: 1 });

  const getHits = (await api(withQuery('workspace/search', { query: 'Needle', categories: 'csv,subtitles' }))).hits;
  assert.deepEqual(getHits.map((hit) => hit.relativePath).sort(), ['scene.vtt', 'values.csv']);
  const postHits = (await api('workspace/search', {
    workspaceRoot: workspace, query: 'Needle.*', regex: true, caseSensitive: true, maxResults: 2,
  })).hits;
  assert.equal(postHits.length, 2);
  assert.ok(postHits.every((hit) => hit.snippet.includes('Needle')));
  await api('workspace/search', { query: '[', regex: true }, 400);
});

test('Office saves check revisions and record format-specific previews and bytes', async (t) => {
  const { workspace, api } = await fixture(t);
  const files = await writeOfficeFixtures(workspace);
  for (const [kind, filePath] of Object.entries(files)) {
    const before = await fsp.readFile(filePath);
    const opened = await api(`${kind}/open`, { filePath });
    const body = { filePath, baseRevision: opened.revision, recordDiff: true };
    if (kind === 'xlsx') {
      body.univerData = opened.univerData;
      body.univerData.sheets.sheet_1.cellData[1][2].v = 'Saved cell';
    } else if (kind === 'docx') {
      body.blocks = opened.blocks;
      body.blocks[0].text = 'Saved paragraph';
      body.blocks[0].runs = [{ text: 'Saved paragraph' }];
    } else {
      body.deck = opened.deck;
      body.deck.slides[0].notes = 'Saved notes';
    }

    const saved = await api(`${kind}/save`, body);
    const after = await fsp.readFile(filePath);
    assert.ok(saved.diffId);
    if (kind === 'docx') assert.equal(saved.blocks[0].text, 'Saved paragraph');
    else assert.equal(saved.bytes, after.length);
    const { detail } = await api(withQuery('diff/detail', { id: saved.diffId }));
    assert.match(detail.beforePreview, /Needle/);
    assert.match(detail.afterPreview, /Saved/);
    await api(`${kind}/save`, body, 409);
    await api('diff/rollback', { id: saved.diffId });
    assert.deepEqual(await fsp.readFile(filePath), before);
    await api('diff/redo', { id: saved.diffId });
    assert.deepEqual(await fsp.readFile(filePath), after);
  }
});

test('custom themes are listed and an external directory burst reaches the WebSocket', { timeout: 10_000 }, async (t) => {
  const { workspace, dataDir, api, daemon, hub } = await fixture(t);
  hub.markpilotRoot = path.join(dataDir, 'upstream-fixture');
  const upstream = path.join(hub.markpilotRoot, 'themes');
  await fsp.mkdir(upstream, { recursive: true });
  await fsp.writeFile(path.join(upstream, 'Paper.css'), 'body {}');
  const theme = { name: 'Evening.css', css: 'body { color: #123; }\n' };
  const saved = await api('md/themes', theme);
  assert.equal(saved.theme.filePath, path.join(dataDir, 'themes', 'Evening.css'));
  const listed = (await api('md/themes')).themes;
  assert.deepEqual(listed.find((item) => item.name === 'Evening'), saved.theme);
  assert.equal(listed.find((item) => item.name === 'Paper').source, 'upstream');
  await api('md/themes', { name: '../unsafe.css', css: '' }, 400);

  const ws = new WebSocket(daemon.wsUrl);
  try {
    await once(ws, 'open');
    const changed = new Promise((resolve, reject) => {
      const timeout = setTimeout(() => reject(new Error('Workspace change was not broadcast')), 6000);
      ws.on('message', (data) => {
        const event = JSON.parse(data.toString());
        if (event.type !== 'workspace-changed') return;
        clearTimeout(timeout);
        resolve(event);
      });
    });
    const first = path.join(workspace, 'external');
    const second = path.join(workspace, 'renamed');
    await fsp.mkdir(first);
    await fsp.writeFile(path.join(first, 'external.txt'), 'outside the daemon');
    await fsp.rename(first, second);
    await fsp.rm(second, { recursive: true });
    const event = await changed;
    assert.equal(event.workspaceRoot, workspace);
    assert.equal(typeof event.at, 'number');
  } finally {
    ws.terminate();
  }
});
