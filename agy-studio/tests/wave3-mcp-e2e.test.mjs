import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { once } from 'node:events';
import fsp from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import ExcelJS from 'exceljs';
import WebSocket from 'ws';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { resolveFfmpegBinaries } from '../server/media-tools.mjs';

const root = fileURLToPath(new URL('../', import.meta.url));
const run = promisify(execFile);
const appUri = 'ui://markpilot-studio/app.html';
const toolNames = [
  'studio_open', 'studio_inspect_workspace', 'studio_search_workspace', 'studio_read_markdown', 'studio_edit_markdown',
  'studio_read_code', 'studio_edit_code', 'studio_read_xlsx', 'studio_edit_xlsx', 'studio_read_docx', 'studio_edit_docx',
  'studio_read_pptx', 'studio_edit_pptx', 'studio_video_clip', 'studio_convert_document', 'studio_annotations',
  'studio_media_inspect', 'studio_app_status', 'studio_app_rollback', 'studio_app_redo',
];

async function connect(workspace, dataDir) {
  const client = new Client({ name: 'studio-wave3-suite', version: '1.0.0' });
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: ['--no-warnings', path.join(root, 'server/mcp-server.mjs'), '--workspace=' + workspace, '--data-dir=' + dataDir],
    stderr: 'inherit',
  });
  try {
    await client.connect(transport);
  } catch (error) {
    await client.close();
    throw error;
  }
  return client;
}

function checkSize(result, label) {
  const frame = JSON.stringify({ jsonrpc: '2.0', id: 12345, result }) + '\n';
  const bytes = Buffer.byteLength(frame);
  assert.ok(bytes < 1024 * 1024, label + ' returned ' + bytes + ' bytes');
}

function revision(result) {
  const token = /\bRevision:\s*(rev1:\S+)/.exec(result.content[0].text)?.[1];
  assert.ok(token, 'Missing revision in ' + result.content[0].text.slice(0, 200));
  return token;
}

function diffId(result) {
  const id = /Diff ID:\s*(\S+)/.exec(result.content[0].text)?.[1];
  assert.ok(id, 'Missing Diff ID');
  return id;
}

test('Wave 3 MCP server over stdio and its capability-scoped daemon', { timeout: 60_000 }, async (t) => {
  const scratch = await fsp.realpath(await fsp.mkdtemp(path.join(os.tmpdir(), 'studio-wave3-')));
  const workspace = path.join(scratch, 'workspace');
  const dataDir = path.join(scratch, 'data');
  const file = (name) => path.join(workspace, name);
  const md = file('notes.md');
  const code = file('sample.py');
  const xlsx = file('metrics.xlsx');
  const docx = file('proposal.docx');
  const pptx = file('deck.pptx');
  const video = file('media.mp4');
  const subtitles = file('media.en.srt');
  let client;
  let socket;
  t.after(async () => {
    socket?.terminate();
    await client?.close();
    await fsp.rm(scratch, { recursive: true, force: true });
  });
  await fsp.mkdir(workspace);
  client = await connect(workspace, dataDir);

  const called = new Set();
  const call = async (name, args = {}, status = undefined) => {
    called.add(name);
    const result = await client.callTool({ name, arguments: args });
    checkSize(result, name);
    assert.equal(result.isError === true, status !== undefined, JSON.stringify(result.content).slice(0, 500));
    if (status !== undefined) assert.equal(result.structuredContent.status, status, JSON.stringify(result.structuredContent));
    return result;
  };
  const data = async (...args) => (await call(...args)).structuredContent;
  const boot = await data('studio_open');
  const { baseUrl, daemonOrigin, wsUrl } = boot;
  const api = async (route, body, status = 200) => {
    const res = await fetch(baseUrl + '/api/' + route, body === undefined ? undefined : {
      method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body),
    });
    const payload = await res.json();
    assert.equal(res.status, status, JSON.stringify(payload).slice(0, 500));
    return payload;
  };
  const conflicts = (payload, currentRevision, expectedRevision, code = 'STUDIO_STALE_REVISION') => {
    assert.equal(payload.code, code);
    assert.equal(payload.currentRevision, currentRevision);
    assert.equal(payload.expectedRevision, expectedRevision);
  };

  await t.test('advertises all tools, preserves empty studio_open, and scopes HTTP and WebSocket access', async () => {
    assert.equal(client.getServerVersion().name, 'markpilot-studio');
    assert.equal(boot.workspaceRoot, workspace);
    assert.equal(boot.filePath, null);
    assert.match(baseUrl, /^http:\/\/127\.0\.0\.1:\d+\/s\/[a-f0-9]{48}$/);
    const listed = await client.listTools();
    checkSize(listed, 'tools/list');
    const tools = new Map(listed.tools.map((tool) => [tool.name, tool]));
    assert.equal(listed.tools.length, 20);
    assert.deepEqual([...tools.keys()].sort(), [...toolNames].sort());
    const open = tools.get('studio_open');
    assert.deepEqual(open.inputSchema.required ?? [], []);
    assert.deepEqual(open._meta['com.google.antigravity/ui'].entrypoints.map((entry) => entry.type), ['aux_pane', 'global']);
    for (const name of ['studio_app_status', 'studio_app_rollback', 'studio_app_redo']) {
      assert.deepEqual(tools.get(name)._meta.ui.visibility, ['app']);
    }
    const expectedProperties = {
      studio_edit_markdown: ['baseRevision', 'fromLine', 'oldString', 'appendString', 'heading', 'sectionMode', 'replaceAll', 'edits'],
      studio_read_xlsx: ['filePath', 'sheet', 'range', 'maxRows'],
      studio_edit_xlsx: ['renameSheets', 'freezePane', 'autoFilter', 'rowHeights', 'clearRanges'],
      studio_edit_docx: ['targetHeading', 'findReplace', 'headerText', 'footerText', 'operations'],
      studio_edit_pptx: ['duplicateSlideIndices', 'replaceAllSlides', 'updateSlides'],
    };
    for (const [name, props] of Object.entries(expectedProperties)) {
      for (const prop of props) assert.ok(tools.get(name).inputSchema.properties[prop], name + ' lacks ' + prop);
    }

    const listedResources = await client.listResources();
    checkSize(listedResources, 'resources/list');
    const [resource] = listedResources.resources;
    assert.equal(resource.uri, appUri);
    assert.equal(resource.mimeType, 'text/html;profile=mcp-app');
    const csp = {
      resourceDomains: [daemonOrigin], frameDomains: [daemonOrigin], baseUriDomains: [daemonOrigin],
      connectDomains: [daemonOrigin, new URL(wsUrl).origin],
    };
    assert.deepEqual(resource._meta.ui.csp, csp);
    const readResource = await client.readResource({ uri: appUri });
    checkSize(readResource, 'resources/read');
    const [shell] = readResource.contents;
    assert.deepEqual(shell._meta.ui.csp, csp);
    const bootstrap = JSON.parse(/window\.__STUDIO_BOOTSTRAP__ = (.+?);<\/script>/.exec(shell.text)[1]);
    assert.deepEqual(bootstrap, {
      daemonOrigin, baseUrl, wsUrl, workbenchUrl: baseUrl + '/workbench/index.html', defaultWorkspace: workspace,
    });
    assert.equal((await fetch(daemonOrigin + '/api/workspace/tree')).status, 403);
    const probe = await fetch(baseUrl + '/markpilot/img/C%3A/__dshmd_probe__/probe.png');
    assert.equal(probe.status, 404);
    assert.match(probe.headers.get('Content-Type'), /^text\/plain\b/);

    socket = new WebSocket(wsUrl);
    const connected = once(socket, 'message');
    assert.deepEqual(JSON.parse((await connected)[0]), { type: 'connected', defaultWorkspace: workspace });
    const pong = once(socket, 'message');
    socket.send(JSON.stringify({ type: 'ping' }));
    assert.equal(JSON.parse((await pong)[0]).type, 'pong');
  });

  await t.test('edits live Markdown sections and batches, checks both transports, and converts the active draft', async () => {
    const fence = String.fromCharCode(96).repeat(3);
    const initial = [
      '---', 'title: Notes', '---', '# Design', 'WaveAnchor original', '## Child', 'child body',
      '# References', 'legacy legacy', '$$x^2$$', fence + 'mermaid', 'graph TD', '# ignored', fence, '',
    ].join('\n');
    await call('studio_edit_markdown', { filePath: md, createIfMissing: true, newString: initial });
    const inspected = await call('studio_inspect_workspace', { workspaceRoot: workspace });
    assert.match(inspected.content[0].text, /\[markdown\] notes\.md/);

    const opened = await api('md/open', { filePath: md });
    const openedByTool = await data('studio_open', { filePath: md, line: 4, workspaceRoot: workspace });
    assert.equal(openedByTool.jump.line, 4);
    assert.equal(new URL(openedByTool.workbenchUrl).searchParams.get('file'), md);

    const { client: roomClient, epoch, version } = opened.live;
    const suffix = 'user draft\n';
    const exchange = (request) => api('md/live', { action: 'exchange', client: roomClient, request: { epoch, ...request } });
    await exchange({ version, seq: 1, changes: [{ from: initial.length, to: initial.length, insert: suffix }] });

    const read = await call('studio_read_markdown', { filePath: md, fromLine: 4, toLine: 6 });
    const state = read.structuredContent;
    assert.equal(state.authority, 'live');
    assert.equal(state.dirty, true);
    assert.match(read.content[0].text, /## Child \(L6-L7\)/);
    assert.match(read.content[0].text, /# Design \(L4-L7\)/);
    assert.deepEqual(state.structure.frontmatter, { raw: 'title: Notes', startLine: 1, endLine: 3 });
    assert.deepEqual(state.structure.headings.map(({ slug, span }) => [slug, span]), [
      ['design', 'L4-L7'], ['child', 'L6-L7'], ['references', 'L8-L15'],
    ]);
    assert.equal(state.structure.mathBlockCount, 1);
    assert.equal(state.structure.mermaidBlockCount, 1);
    assert.equal(await fsp.readFile(md, 'utf8'), initial);

    const edit = await data('studio_edit_markdown', {
      filePath: md, baseRevision: state.revision,
      edits: [
        { heading: 'Design', sectionMode: 'prepend', newString: 'WaveAnchor revised' },
        { heading: '## Child', sectionMode: 'replace', newString: 'child replacement' },
        { oldString: 'legacy', newString: 'current', replaceAll: true },
      ],
    });
    assert.equal(edit.authority, 'live');
    const stale = await data('studio_edit_markdown', { filePath: md, baseRevision: state.revision, appendString: 'stale' }, 409);
    conflicts(stale, edit.revision, state.revision);
    conflicts(await api('md/edit', { filePath: md, baseRevision: state.revision, appendString: 'stale' }, 409),
      edit.revision, state.revision);
    const overlap = await data('studio_edit_markdown', {
      filePath: md, baseRevision: edit.revision,
      edits: [{ fromLine: 4, toLine: 6, newString: 'a' }, { fromLine: 6, newString: 'b' }],
    }, 400);
    assert.match(overlap.error, /overlap/i);

    const appended = await data('studio_edit_markdown', {
      filePath: md, baseRevision: edit.revision, heading: 'design', sectionMode: 'append', newString: 'last design line',
    });
    const inserted = await data('studio_edit_markdown', {
      filePath: md, baseRevision: appended.revision, heading: '# Design', sectionMode: 'insertAfter', newString: '# Between',
    });
    const latest = await exchange({ version: version + 1 });
    assert.equal(latest.value.updates.length, 3);
    assert.ok(latest.value.updates.every(({ groupId }) => groupId));
    let text = initial + suffix;
    for (const update of latest.value.updates) {
      for (const change of update.changes) text = text.slice(0, change.from) + change.insert + text.slice(change.to);
    }
    assert.match(text, /# Design\nWaveAnchor revised\nWaveAnchor original\n## Child\nchild replacement\nlast design line\n# Between\n# References\ncurrent current/);
    assert.match(text, /user draft\n$/);
    assert.equal(await fsp.readFile(md, 'utf8'), initial);

    const draftDocx = file('live-draft.docx');
    const convertedDraft = await data('studio_convert_document', {
      direction: 'md-to-docx', filePath: md, outputPath: draftDocx, headerText: 'From Studio',
    });
    assert.equal(convertedDraft.outputPath, draftDocx);
    const openedDraft = await api('docx/open', { filePath: draftDocx });
    assert.equal(openedDraft.headerText, 'From Studio');
    assert.ok(openedDraft.blocks.some((block) => block.text === 'user draft'));

    const saved = await api('md/save', { filePath: md, content: text, client: roomClient, epoch,
      version: latest.value.version, baseRevision: inserted.revision });
    assert.equal(saved.savedVersion, latest.value.version);
    assert.equal(await fsp.readFile(md, 'utf8'), text);
    await api('md/live', { action: 'leave', client: roomClient });
  });

  await t.test('preserves code bytes and guards rollback and redo against later disk changes', async () => {
    const encode = (text) => Buffer.from('\ufeff' + text.replace(/\n/g, '\r\n'), 'utf16le');
    const before = encode('value = 1\n# WaveAnchor code\n');
    const after = encode('value = 42\n# WaveAnchor code\n');
    await fsp.writeFile(code, before);
    const codeRead = await call('studio_read_code', { filePath: code });
    const baseRevision = revision(codeRead);
    assert.match(codeRead.content[0].text, /2 \| # WaveAnchor code/);
    const edit = await call('studio_edit_code', { filePath: code, baseRevision, fromLine: 1, toLine: 1, newString: 'value = 42' });
    const changedRevision = revision(edit);
    const id = diffId(edit);
    assert.deepEqual(await fsp.readFile(code), after);
    conflicts(await data('studio_edit_code', { filePath: code, baseRevision, newString: 'stale' }, 409),
      changedRevision, baseRevision);
    await data('studio_app_redo', { diffId: id }, 409);

    const other = await api('code/save', { filePath: code, baseRevision: changedRevision, content: 'user write\n' });
    conflicts(await data('studio_app_rollback', { diffId: id }, 409),
      other.revision, changedRevision, 'STUDIO_ROLLBACK_CONFLICT');
    conflicts(await api('diff/rollback', { id }, 409), other.revision, changedRevision, 'STUDIO_ROLLBACK_CONFLICT');
    assert.deepEqual(await fsp.readFile(code), encode('user write\n'));
    await fsp.writeFile(code, after);

    const undone = await data('studio_app_rollback', { diffId: id });
    assert.equal(undone.rolledBackId, id);
    assert.equal(undone.mode, 'disk-atomic');
    assert.deepEqual(await fsp.readFile(code), before);
    assert.ok((await data('studio_app_status')).diffs.find((diff) => diff.id === id).undoneAt);

    await fsp.writeFile(code, encode('after undo\n'));
    const redoError = await data('studio_app_redo', { diffId: id }, 409);
    assert.equal(redoError.code, 'STUDIO_ROLLBACK_CONFLICT');
    assert.equal(redoError.expectedRevision, baseRevision);
    assert.deepEqual(await fsp.readFile(code), encode('after undo\n'));
    await fsp.writeFile(code, before);
    assert.equal((await data('studio_app_redo', { diffId: id })).redoneId, id);
    assert.deepEqual(await fsp.readFile(code), after);
    assert.equal((await data('studio_app_status')).diffs.find((diff) => diff.id === id).undoneAt, null);

    const { detail } = await api('diff/detail?id=' + id);
    assert.deepEqual(detail.stats, { additions: 1, deletions: 1 });
    assert.ok(detail.hunks[0].lines.some(({ type, text }) => type === 'add' && text === 'value = 42'));
  });

  await t.test('windows spreadsheet reads and serializes surgical spreadsheet edits', async () => {
    await call('studio_edit_xlsx', {
      filePath: xlsx, createIfMissing: true, sheetName: 'Inputs', addSheets: ['Inputs', 'Summary'],
      table: { headers: ['Item', 'Value'], rows: [['WaveAnchor cells', 10], ['Clear me', 50], ['Far row', 3]] },
      cells: [{ sheet: 'Summary', address: 'A1', formula: '=Inputs!B2*2' }],
    });
    const window = await call('studio_read_xlsx', { filePath: xlsx, range: 'Inputs!A2:B4', maxRows: 1 });
    assert.match(window.content[0].text, /Sheets \(1\): Inputs/);
    assert.match(window.content[0].text, /\| 2 \| WaveAnchor cells \| 10 \|/);
    assert.doesNotMatch(window.content[0].text, /Far row|Summary/);
    const token = revision(window);
    const args = {
      filePath: xlsx, baseRevision: token, sheetName: 'Data 2026',
      renameSheets: [{ from: 'Inputs', to: 'Data 2026' }], rowHeights: { 2: 28 },
      freezePane: { row: 1, column: 1 }, autoFilter: 'A1:B4', clearRanges: ["'Data 2026'!A3:B3"],
      cells: [{ address: 'B2', value: 19 }],
    };
    const [first, second] = await Promise.all([
      client.callTool({ name: 'studio_edit_xlsx', arguments: args }),
      client.callTool({ name: 'studio_edit_xlsx', arguments: args }),
    ]);
    for (const reply of [first, second]) checkSize(reply, 'concurrent studio_edit_xlsx');
    const [success, stale] = [first, second].sort((a, b) => Number(!!a.isError) - Number(!!b.isError));
    assert.ok(!success.isError);
    assert.equal(stale.isError, true);
    assert.equal(stale.structuredContent.status, 409);
    conflicts(stale.structuredContent, revision(success), token);

    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(xlsx);
    assert.equal(wb.getWorksheet('Inputs'), undefined);
    const sheet = wb.getWorksheet('Data 2026');
    assert.equal(sheet.getCell('A3').value, null);
    assert.equal(sheet.getCell('B3').value, null);
    assert.equal(sheet.getRow(2).height, 28);
    assert.equal(sheet.views[0].state, 'frozen');
    assert.equal(sheet.views[0].topLeftCell, 'B2');
    assert.equal(sheet.autoFilter, 'A1:B4');
    assert.equal(wb.getWorksheet('Summary').getCell('A1').formula, "'Data 2026'!B2*2");
    const summary = await call('studio_read_xlsx', { filePath: xlsx, sheet: 'Summary' });
    assert.match(summary.content[0].text, /Sheets \(1\): Summary/);
    assert.match(summary.content[0].text, /'Data 2026'!B2\*2/);
  });

  await t.test('edits Word sections and rich runs, and duplicates PowerPoint shapes and notes', async () => {
    await call('studio_edit_docx', {
      filePath: docx, createIfMissing: true, headerText: 'Old header', footerText: 'Old footer',
      findReplace: [{ find: 'Unreviewed', replace: 'Superseded' }],
      replaceAllBlocks: [
        { headingLevel: 1, text: 'Overview' }, { text: 'Unreviewed paragraph' },
        { headingLevel: 2, text: 'Child heading' }, { text: 'Superseded child' },
        { headingLevel: 1, text: 'Next' }, { kind: 'table', rows: [['Legacy', 'Legacy']] },
      ],
    });
    const docRead = await call('studio_read_docx', { filePath: docx });
    assert.match(docRead.content[0].text, /\[p-\d+\] H1 Overview/);
    assert.match(docRead.content[0].text, /Superseded paragraph/);
    await call('studio_edit_docx', {
      filePath: docx, baseRevision: revision(docRead), targetHeading: 'overview',
      headerText: 'New header', footerText: 'New footer',
      operations: [
        { action: 'replaceSection', blocks: [{ runs: [{ text: 'WaveAnchor ', bold: true }, { text: 'draft' }] }] },
        { action: 'insertAfterHeading', targetHeading: 'Next', text: 'Inserted beneath Next' },
        { action: 'findReplace', find: 'legacy', replace: 'Reviewed' },
      ],
      findReplace: { find: 'draft', replace: 'approved', matchCase: true },
    });
    const word = await api('docx/open', { filePath: docx });
    assert.equal(word.headerText, 'New header');
    assert.equal(word.footerText, 'New footer');
    assert.deepEqual(word.outline.map((item) => item.text), ['Overview', 'Next']);
    assert.deepEqual(word.blocks.map((block) => block.text ?? block.rows.flat().map((cell) => cell.text)),
      ['Overview', 'WaveAnchor approved', 'Next', 'Inserted beneath Next', ['Reviewed', 'Reviewed']]);
    assert.equal(word.blocks[1].runs[0].bold, true);

    await call('studio_edit_pptx', {
      filePath: pptx, createIfMissing: true, replaceAllSlides: [
        { title: 'Cover', notes: 'WaveAnchor notes' },
        { elements: [
          { type: 'shape', shapeType: 'diamond', paragraphs: [{ runs: [{ text: 'WaveAnchor ', bold: true }, { text: 'slide' }] }] },
          { type: 'shape', shapeType: 'star' },
          { type: 'shape', geometry: 'pentagon' },
          { type: 'connector', shapeType: 'line', w: 40, h: 20, style: { endArrowType: 'triangle' } },
        ], notes: 'Duplicate me' },
      ],
    });
    const slidesRead = await call('studio_read_pptx', { filePath: pptx });
    assert.match(slidesRead.content[0].text, /Slides: 2/);
    const original = (await api('pptx/open', { filePath: pptx })).deck.slides[1].elements[2];
    assert.equal(original.geometry, 'pentagon');
    await call('studio_edit_pptx', {
      filePath: pptx, baseRevision: revision(slidesRead),
      updateSlides: [{ slideIndex: 2, notes: 'Duplicated notes', patchElements: [{ id: original.id, geometry: 'hexagon' }] }],
      duplicateSlideIndices: [2],
      addSlides: [{ title: 'Appended' }],
    });
    const { deck } = await api('pptx/open', { filePath: pptx });
    assert.equal(deck.slides.length, 4);
    assert.equal(deck.slides[2].notes, 'Duplicated notes');
    const [diamond, star, hexagon, connector] = deck.slides[2].elements;
    assert.equal(diamond.shapeType, 'diamond');
    assert.equal(diamond.paragraphs[0].runs[0].bold, true);
    assert.equal(star.shapeType, 'star');
    assert.equal(hexagon.geometry, 'hexagon');
    assert.equal(connector.connector, true);
    assert.equal(connector.style.endArrowType, 'triangle');
  });

  await t.test('inspects audio and video, parses sidecars, and captures a frame and clip', async () => {
    const audio = file('sound.wav');
    const { ffmpeg } = resolveFfmpegBinaries();
    await Promise.all([
      run(ffmpeg, ['-v', 'error', '-f', 'lavfi', '-i', 'color=c=blue:s=160x90:r=15:d=1.4',
        '-f', 'lavfi', '-i', 'sine=frequency=440:sample_rate=8000:duration=1.4', '-c:v', 'mpeg4', '-c:a', 'aac', '-shortest', video]),
      run(ffmpeg, ['-v', 'error', '-f', 'lavfi', '-i', 'sine=frequency=330:sample_rate=8000:duration=1.0', audio]),
      fsp.writeFile(subtitles, '1\n00:00:00,200 --> 00:00:00,650\nWaveAnchor caption\n\n2\n00:00:00,700 --> 00:00:01,200\nSecond cue\n'),
      fsp.writeFile(file('media.zh.vtt'), Buffer.from('\ufeffWEBVTT\n\n00:00.100 --> 00:00.400\n字幕\n', 'utf16le')),
    ]);
    const inspected = await data('studio_media_inspect', { filePath: video, includeWaveform: true, buckets: 12, maxCues: 1 });
    assert.ok(inspected.duration > 1);
    assert.equal(inspected.width, 160);
    assert.equal(inspected.height, 90);
    assert.equal(inspected.fps, 15);
    assert.equal(inspected.hasAudio, true);
    assert.equal(inspected.audioCodec, 'aac');
    assert.equal(inspected.hasVideo, true);
    assert.equal(inspected.videoCodec, 'mpeg4');
    assert.equal(inspected.waveform.peaks.length, 12);
    assert.ok(inspected.waveform.rms.some((amplitude) => amplitude > 0));
    assert.equal(inspected.subtitles.length, 2);
    const en = inspected.subtitles.find((track) => track.format === 'srt');
    assert.equal(en.totalCues, 2);
    assert.equal(en.cues.length, 1);
    assert.equal(en.cues[0].startSeconds, 0.2);
    assert.equal(en.cues[0].text, 'WaveAnchor caption');
    assert.equal(inspected.subtitles.find((track) => track.format === 'vtt').cues[0].text, '字幕');
    const audioInfo = await data('studio_media_inspect', { filePath: audio });
    assert.equal(audioInfo.hasVideo, false);
    assert.equal(audioInfo.audioCodec, 'pcm_s16le');
    assert.equal(audioInfo.waveform, undefined);

    const frame = await data('studio_video_clip', { videoPath: video, mode: 'frame', startSeconds: 0.3, targetMarkdownPath: md });
    assert.match(frame.markdownSnippet, /\(assets\/[^)]+\.png\)/);
    assert.equal((await fsp.readFile(frame.outputPath)).subarray(1, 4).toString(), 'PNG');
    const clip = await data('studio_video_clip', { videoPath: video, startSeconds: 0.1, endSeconds: 0.9 });
    assert.equal((await fsp.readFile(clip.outputPath)).subarray(4, 8).toString(), 'ftyp');
    assert.ok(clip.bytes > 0);
  });

  await t.test('searches every requested format and returns usable jump coordinates', async () => {
    const { hits } = await data('studio_search_workspace', { query: 'waveanchor', workspaceRoot: workspace });
    const hit = (filePath, predicate = () => true) => hits.find((item) => item.filePath === filePath && predicate(item.jump));
    assert.deepEqual(hit(md).jump, { line: 5, column: 1 });
    assert.deepEqual(hit(code).jump, { line: 2, column: 3 });
    assert.deepEqual(hit(xlsx).jump, { sheet: 'Data 2026', address: 'A2' });
    assert.match(hit(docx).jump.blockId, /^p-\d+$/);
    assert.deepEqual(hit(pptx, (jump) => jump.slideIndex === 2).jump, { slideIndex: 2 });
    assert.deepEqual(hit(subtitles).jump, { line: 3, column: 1, timeSeconds: 0.2 });
    const narrowed = await data('studio_search_workspace', {
      query: '^WaveAnchor', caseSensitive: true, regex: true, categories: ['subtitles'], maxResults: 1,
    });
    assert.deepEqual(narrowed.hits.map((item) => item.filePath), [subtitles]);
    await call('studio_search_workspace', { query: '[', regex: true }, 400);
  });

  await t.test('converts Word and worksheet ranges to Markdown', async () => {
    const mdOutput = file('proposal.md');
    const word = await data('studio_convert_document', { direction: 'docx-to-md', docxPath: docx, outputPath: mdOutput, includeHtml: true });
    assert.match(word.markdown, /^# Overview/m);
    assert.match(word.markdown, /\*\*WaveAnchor\*\* approved/);
    assert.match(word.html, /<h1>Overview<\/h1>/);
    assert.equal(await fsp.readFile(mdOutput, 'utf8'), word.markdown);
    const table = await data('studio_convert_document', {
      direction: 'xlsx-to-md', filePath: xlsx, sheet: 'Data 2026', range: 'A1:B2', outputPath: file('metrics.md'),
    });
    assert.deepEqual(table.rows, [['Item', 'Value'], ['WaveAnchor cells', 19]]);
    assert.match(table.markdown, /\| WaveAnchor cells \| 19 \|/);
    assert.equal(await fsp.readFile(table.outputPath, 'utf8'), table.markdown);
    await call('studio_convert_document', { direction: 'xlsx-to-md', filePath: xlsx, outputPath: xlsx }, 400);
  });

  await t.test('persists bookmark, review, and timestamp annotations across a stdio server restart', async () => {
    const { annotation: bookmark } = await data('studio_annotations', {
      action: 'upsert', filePath: md, kind: 'bookmark', anchor: { line: 4 }, content: 'Design',
    });
    const { annotation: review } = await data('studio_annotations', {
      action: 'upsert', filePath: docx, kind: 'comment', anchor: { blockId: 'p-1' }, content: 'Review', author: 'test',
    });
    const { annotation: pin } = await data('studio_annotations', {
      action: 'upsert', filePath: video, kind: 'pin', anchor: { timeSeconds: 0.7 }, color: '#0EA5E9',
    });
    const resolved = await data('studio_annotations', { action: 'upsert', id: review.id, resolved: true });
    assert.equal(resolved.annotation.content, 'Review');
    assert.equal(resolved.annotation.createdAt, review.createdAt);
    assert.deepEqual((await api('annotations/list?path=' + encodeURIComponent(video))).annotations, [pin]);

    socket?.terminate();
    await client.close();
    client = await connect(workspace, dataDir);
    const { annotations } = await data('studio_annotations', { action: 'list', workspaceRoot: workspace });
    assert.deepEqual(annotations, [bookmark, resolved.annotation, pin]);
    assert.equal((await data('studio_annotations', { action: 'delete', id: pin.id })).deleted, true);
    assert.equal((await data('studio_annotations', { action: 'delete', id: pin.id })).deleted, false);
    assert.deepEqual((await data('studio_annotations', { action: 'list', filePath: video })).annotations, []);
  });

  await t.test('caps large tool responses without losing the Markdown revision', async () => {
    const large = file('large.md');
    await fsp.writeFile(large, '# ' + '引"'.repeat(350_000));
    const reply = await call('studio_read_markdown', { filePath: large });
    assert.match(reply.content[0].text, /Response truncated/);
    assert.equal(reply.structuredContent.revision, revision(reply));
    assert.deepEqual(reply.structuredContent.truncatedFields, ['structure']);
  });

  assert.deepEqual([...called].sort(), [...toolNames].sort());
});
