import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import fsp from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { StudioHub } from '../server/live-hub.mjs';
import { StudioDaemon } from '../server/studio-daemon.mjs';
import { applyAiSpreadsheetEdits, readSpreadsheet, writeSpreadsheetFromUniver } from '../server/office-xlsx.mjs';
import { applyAiDocxEdits, canvasEditorDataToBlocks, readDocx, writeDocxBlocks } from '../server/office-docx.mjs';
import { applyAiPptxEdits, buildPptxBuffer, readPptx } from '../server/office-pptx.mjs';
import { convertDocxToMarkdown, convertMarkdownToDocx, convertSpreadsheetToMarkdown } from '../server/doc-convert.mjs';
import {
  extractAudioWaveform, extractMediaThumbnails, parseSubtitles, resolveFfmpegBinaries, writeSubtitles,
} from '../server/media-tools.mjs';

const pluginRoot = fileURLToPath(new URL('../', import.meta.url));
const run = promisify(execFile);
const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII=';
const dataUrl = `data:image/png;base64,${png}`;

async function fixture(t, serve = false) {
  const dir = await fsp.realpath(await fsp.mkdtemp(path.join(os.tmpdir(), 'studio-wave2-')));
  const workspace = path.join(dir, 'workspace');
  const dataDir = path.join(dir, 'data');
  await fsp.mkdir(workspace);
  const file = (...parts) => path.join(workspace, ...parts);
  if (!serve) {
    t.after(() => fsp.rm(dir, { recursive: true, force: true }));
    return { file };
  }
  const hub = new StudioHub({ pluginRoot, dataDir });
  const daemon = new StudioDaemon({ hub, pluginRoot, defaultWorkspace: workspace });
  t.after(async () => {
    await daemon.stop();
    hub.liveModule.retireLiveStorage();
    hub.close();
    await fsp.rm(dir, { recursive: true, force: true });
  });
  await daemon.start();
  async function api(route, body, status = 200) {
    const result = await fetch(`${daemon.baseUrl}/api/${route}`, body === undefined ? undefined : {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(body),
    });
    const payload = await result.json();
    assert.equal(result.status, status, JSON.stringify(payload));
    return payload;
  }
  return { file, dataDir, daemon, api };
}

async function excelWorkbook(file) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await fsp.readFile(file));
  return wb;
}

test('XLSX surgical and windowed saves retain Office metadata and resolve themed styles', async (t) => {
  const { file, api } = await fixture(t, true);
  const target = file('rich.xlsx');
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Workbook Owner';
  wb.title = 'Workbook Metadata';
  wb.modified = new Date('2020-01-01T00:00:00Z');
  const ws = wb.addWorksheet('Data', { views: [{ state: 'frozen', xSplit: 1, ySplit: 2, showGridLines: false }] });
  wb.addWorksheet('Summary').getCell('A1').value = 'Untouched sheet';
  ws.addRows([['Item', 'Amount', 'Rate'], ['One', 5, 2], ['Two', 7, 1]]);
  ws.getCell('B2').font = { color: { theme: 4, tint: -0.25 }, underline: 'double' };
  ws.getCell('B2').fill = { type: 'pattern', pattern: 'solid', fgColor: { theme: 4, tint: 0.5 } };
  ws.getCell('C2').alignment = { indent: 2, vertical: 'middle', textRotation: 15 };
  ws.getCell('B3').font = { italic: true };
  ws.getCell('D1').value = { text: 'Documentation', hyperlink: 'https://example.org/help' };
  ws.getCell('D2').value = { richText: [{ text: 'Rich ', font: { bold: true } }, { text: 'cell' }] };
  ws.getCell('AA60').value = 'High row';
  ws.getCell('AA70').value = 'Outside window';
  ws.getRow(2).height = 8.75;
  ws.getRow(9).height = 19.25;
  ws.getColumn('B').width = 4.55;
  ws.getColumn('D').hidden = true;
  ws.mergeCells('B4:C4');
  ws.getCell('B4').value = 'Merged';
  ws.autoFilter = 'A1:C8';
  ws.getCell('B2').dataValidation = { type: 'whole', operator: 'between', formulae: [1, 100] };
  ws.addConditionalFormatting({
    ref: 'B2:B8', rules: [{ type: 'cellIs', operator: 'greaterThan', formulae: [6], style: { font: { bold: true } } }],
  });
  wb.definedNames.add('Data!$B$2:$B$3', 'Amounts');
  const original = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  const themePath = 'xl/theme/theme1.xml';
  const theme = await original.file(themePath).async('string');
  original.file(themePath, theme.replace(/(<a:accent1>\s*<a:srgbClr val=")[^"]+/, '$1800000'));
  const sheetPath = 'xl/worksheets/sheet1.xml';
  const sheetXml = await original.file(sheetPath).async('string');
  original.file(sheetPath, sheetXml.replace(/<autoFilter ref="A1:C8"\s*\/>/,
    '<autoFilter ref="A1:C8"><filterColumn colId="0"><filters><filter val="One"/></filters></filterColumn></autoFilter>'));
  const bookPath = 'xl/workbook.xml';
  const bookXml = await original.file(bookPath).async('string');
  original.file(bookPath, bookXml.replace('</definedNames>',
    '<definedName name="ScopedConstant" localSheetId="0" hidden="1">42</definedName></definedNames>'));
  await fsp.writeFile(target, await original.generateAsync({ type: 'nodebuffer' }));

  const opened = await readSpreadsheet(target);
  const data = opened.univerData.sheets.sheet_1;
  assert.equal(data.cellData[59][26].v, 'High row');
  assert.doesNotMatch(opened.preview, /High row/);
  const style = opened.univerData.styles[data.cellData[1][1].s];
  assert.equal(style.cl.rgb, '#600000');
  assert.equal(style.bg.rgb, '#FF4040');
  data.cellData[1][1].v = 9;
  data.cellData[2][1].s = null;
  data.mergeData.push({ startRow: 4, endRow: 4, startColumn: 1, endColumn: 2 });
  await writeSpreadsheetFromUniver(target, opened.univerData);

  const window = await api('xlsx/open', { filePath: target, sheet: 'Data', range: 'Z56:AB62', maxRows: 7 });
  assert.deepEqual(window.univerData.sheetOrder, ['sheet_1']);
  assert.equal(window.univerData.sheets.sheet_1.cellData[59][26].v, 'High row');
  assert.match(window.preview, /\| Z \| AA \| AB \|/);
  assert.match(window.preview, /\| 60 \| .*High row/);
  window.univerData.sheets.sheet_1.cellData[59][26].v = 'Window edited';
  await api('xlsx/save', { filePath: target, univerData: window.univerData, baseRevision: window.revision });

  const saved = await excelWorkbook(target);
  const sheet = saved.getWorksheet('Data');
  assert.equal(saved.creator, 'Workbook Owner');
  assert.equal(saved.title, 'Workbook Metadata');
  assert.equal(saved.modified.toISOString(), '2020-01-01T00:00:00.000Z');
  assert.equal(sheet.views[0].state, 'frozen');
  assert.equal(sheet.views[0].ySplit, 2);
  assert.equal(sheet.views[0].showGridLines, false);
  assert.deepEqual(saved.definedNames.getRanges('Amounts').ranges, ['Data!$B$2:$B$3']);
  assert.equal(sheet.getCell('B2').value, 9);
  assert.deepEqual(sheet.getCell('B2').fill.fgColor, { theme: 4, tint: 0.5 });
  assert.equal(sheet.getCell('B2').font.underline, 'double');
  assert.ok(!sheet.getCell('B3').font?.italic);
  assert.equal(sheet.getCell('C2').alignment.textRotation, 15);
  assert.equal(sheet.getRow(2).height, 8.75);
  assert.equal(sheet.getRow(9).height, 19.25);
  assert.equal(sheet.getColumn('B').width, 4.55);
  assert.equal(sheet.getColumn('D').hidden, true);
  assert.equal(sheet.getCell('D1').value.hyperlink, 'https://example.org/help');
  assert.equal(sheet.getCell('D2').value.richText[0].font.bold, true);
  assert.equal(sheet.getCell('B2').dataValidation.type, 'whole');
  assert.equal(sheet.conditionalFormattings[0].ref, 'B2:B8');
  assert.equal(sheet.getCell('C4').master.address, 'B4');
  assert.equal(sheet.getCell('C5').master.address, 'B5');
  assert.equal(sheet.getCell('AA60').value, 'Window edited');
  assert.equal(sheet.getCell('AA70').value, 'Outside window');
  assert.equal(saved.getWorksheet('Summary').getCell('A1').value, 'Untouched sheet');
  const zip = await JSZip.loadAsync(await fsp.readFile(target));
  assert.match(await zip.file(sheetPath).async('string'), /<filterColumn colId="0">/);
  assert.match(await zip.file(bookPath).async('string'), /name="ScopedConstant" localSheetId="0" hidden="1">42</);
});

test('XLSX AI operations preserve existing caches and compute results for formula dependencies', async (t) => {
  const { file } = await fixture(t);
  const target = file('formulas.xlsx');
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet('Data');
  sheet.addRows([[4, 8, 'clear this'], [6, 2]]);
  sheet.getCell('D1').value = { formula: 'UNSUPPORTED(A1)', result: 91 };
  sheet.fillFormula('F1:F3', 'A1+1', [5, 7, 1]);
  const other = wb.addWorksheet('Totals');
  other.getCell('A1').value = { formula: 'Data!A1', result: 4 };
  wb.definedNames.add('Data!$A$1:$A$2', 'Inputs');
  await wb.xlsx.writeFile(target);
  const formulas = {
    A5: ['SUM(A1:B2)', 20], B5: ['AVERAGE(A1:A2)', 5],
    C5: ['IF(A5>=20,(A5+B5)*2/5,UNSUPPORTED())', 10],
    D5: ['ROUND(ABS(-1.235),2)', 1.24], E5: ['MIN(A1:B2)+MAX(A1:B2)+COUNT(A1:B2)', 14],
    F5: ['A1-A1', 0], G5: ['IF(A1<0,TRUE,FALSE)', false], H5: ['Totals!A1+B2', 6],
    I5: ['SUM(A1:A2*2)', 20],
  };
  const patch = await applyAiSpreadsheetEdits({
    filePath: target, sheetName: 'Data',
    renameSheets: [{ from: 'Data', to: 'Sales Q4' }],
    clearRanges: ["'Sales Q4'!C1", 'F1'],
    freezePane: { row: 3, column: 2 },
    autoFilter: { sheet: 'Sales Q4', range: 'A1:H6' },
    rowHeights: { 5: 27 },
    cells: Object.entries(formulas).map(([address, [formula]]) => ({ address, formula })),
  });
  const saved = await excelWorkbook(target);
  const result = saved.getWorksheet('Sales Q4');
  assert.equal(saved.getWorksheet('Data'), undefined);
  assert.equal(result.getCell('C1').value, null);
  assert.equal(result.getCell('F1').value, null);
  assert.equal(result.getCell('F2').formula, 'A2+1');
  assert.equal(result.getCell('F2').result, 7);
  assert.equal(result.getRow(5).height, 27);
  assert.equal(result.views[0].topLeftCell, 'C4');
  assert.equal(result.autoFilter, 'A1:H6');
  assert.match(saved.getWorksheet('Totals').getCell('A1').formula, /'Sales Q4'!A1/);
  assert.match(saved.definedNames.getRanges('Inputs').ranges[0], /Sales Q4/);
  assert.equal(result.getCell('D1').result, 91);
  for (const [address, [formula, value]] of Object.entries(formulas)) {
    assert.equal(result.getCell(address).formula, formula, address);
    assert.equal(result.getCell(address).result, value, address);
  }
  assert.match(patch.afterPreview, /10 `\(=IF/);
  assert.match(patch.afterPreview, /false `\(=IF/);
});

test('Word canvas and OpenXML saves round-trip images, lists, rich runs, merged cells and section edits', async (t) => {
  const { file } = await fixture(t);
  const target = file('document.docx');
  await fsp.writeFile(file('local.png'), Buffer.from(png, 'base64'));
  await writeDocxBlocks(target, [
    { headingLevel: 1, text: 'Agenda' },
    { text: 'Original intro' },
    { headingLevel: 2, text: 'Subsection' },
    { text: 'Original subsection' },
    { headingLevel: 1, text: 'Gallery' },
    { runs: [
      { text: 'Rich ', bold: true, fontFamily: 'Aptos', highlight: '#FFFF00' },
      { text: 'link', italic: true, href: 'https://example.org/?a=1&b=2', shading: '#E2E8F0' },
      { kind: 'image', dataUrl, width: 126.5, height: 63, alt: 'Inline chart' },
      { text: ' after image' },
    ] },
    { kind: 'image', src: 'local.png', width: 34, height: 28, alt: 'Local file' },
    { kind: 'pageBreak' },
    { isList: true, listType: 'ol', listLevel: 0, text: 'First point' },
    { isList: true, listType: 'ul', listLevel: 1, text: 'Nested point' },
    { kind: 'table', rows: [
      [
        { text: 'Left', rowspan: 2, colspan: 2, align: 'right', verticalAlign: 'center', paragraphs: [
          { text: 'Left', runs: [{ text: 'Left', italic: true }] }, { text: 'Second paragraph' },
        ] },
        { text: 'Right top' },
      ],
      [{ text: 'Right bottom' }],
    ] },
  ], { headerText: 'Initial header' });

  const opened = await readDocx(target);
  assert.equal(opened.headerText, 'Initial header');
  assert.equal(opened.footerText, '');
  const imageInCanvas = opened.canvasData.main.find((item) => item.type === 'image');
  assert.ok(Math.abs(imageInCanvas.width - 126.5) < 1 / 9525);
  assert.equal(imageInCanvas.height, 63);
  const fromCanvas = canvasEditorDataToBlocks(opened.canvasData);
  await writeDocxBlocks(target, fromCanvas, { headerText: 'Updated header', footerText: 'New footer' });
  const reread = await readDocx(target);
  assert.equal(reread.headerText, 'Updated header');
  assert.equal(reread.footerText, 'New footer');
  const inline = reread.blocks.find((block) => block.text.startsWith('Rich link'));
  assert.deepEqual(inline.runs.map((run) => run.text ?? run.alt), ['Rich ', 'link', 'Inline chart', ' after image']);
  assert.equal(inline.runs[0].fontFamily, 'Aptos');
  assert.equal(inline.runs[0].highlight, '#FFFF00');
  assert.equal(inline.runs[1].href, 'https://example.org/?a=1&b=2');
  assert.equal(inline.runs[1].shading, '#E2E8F0');
  assert.equal(inline.images[0].dataUrl, dataUrl);
  assert.equal(reread.blocks.flatMap((block) => block.images || []).length, 2);
  assert.equal(reread.blocks.filter((block) => block.kind === 'pageBreak').length, 1);
  assert.deepEqual(reread.blocks.filter((block) => block.isList).map((block) => [block.listType, block.listLevel, block.text]),
    [['ol', 0, 'First point'], ['ul', 1, 'Nested point']]);
  const { rows } = reread.blocks.find((block) => block.kind === 'table');
  assert.equal(rows[0][0].rowspan, 2);
  assert.equal(rows[0][0].colspan, 2);
  assert.equal(rows[0][0].align, 'right');
  assert.equal(rows[0][0].verticalAlign, 'center');
  assert.deepEqual(rows[0][0].paragraphs.map((block) => block.text), ['Left', 'Second paragraph']);
  assert.deepEqual(rows[1].map((cell) => cell.text), ['Right bottom']);
  const archive = await JSZip.loadAsync(reread.rawBytes);
  assert.match(await archive.file('word/document.xml').async('string'), /<w:drawing><wp:inline>.*<a:blip r:embed="rId\d+"/s);
  assert.match(await archive.file('word/numbering.xml').async('string'), /w:numFmt w:val="decimal"/);
  assert.match(await archive.file('word/_rels/document.xml.rels').async('string'), /relationships\/image/);
  assert.match(await archive.file('[Content_Types].xml').async('string'), /image\/png/);

  await applyAiDocxEdits({
    filePath: target, baseRevision: reread.revision,
    operations: [
      { action: 'replaceSection', targetHeading: 'Agenda', blocks: [{ text: 'New section' }] },
      { action: 'insertAfterHeading', targetHeading: 'gallery', blocks: [{ text: 'Before gallery images' }] },
      { action: 'findReplace', find: 'rich link', replace: 'Updated link', matchCase: false },
      { action: 'findReplace', find: 'Right bottom', replace: 'Edited cell', matchCase: true },
    ],
  });
  const edited = await readDocx(target);
  assert.deepEqual(edited.outline.map((item) => item.text), ['Agenda', 'Gallery']);
  assert.deepEqual(edited.blocks.slice(0, 4).map((item) => item.text), ['Agenda', 'New section', 'Gallery', 'Before gallery images']);
  assert.equal(edited.blocks[4].text, 'Updated link after image');
  assert.equal(edited.blocks[4].runs[0].bold, true);
  assert.equal(edited.blocks[4].images[0].dataUrl, dataUrl);
  assert.equal(edited.blocks.find((item) => item.kind === 'table').rows[1][0].text, 'Edited cell');
  assert.equal(edited.headerText, 'Updated header');
  assert.equal(edited.footerText, 'New footer');
});

const pptNs = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const xfrm = (x, y, w, h) => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>`;
const ph = (type, index, transform = '', text = '') => `<p:sp><p:nvSpPr><p:cNvPr id="${index + 2}" name="${type}"/><p:cNvSpPr/><p:nvPr><p:ph type="${type}" idx="${index}"/></p:nvPr></p:nvSpPr><p:spPr>${transform}</p:spPr>${text}</p:sp>`;
const solid = (hex) => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
const tx = (text, paragraphProperties = '') => `<p:txBody><a:bodyPr/><a:lstStyle/><a:p>${paragraphProperties}<a:r><a:t>${text}</a:t></a:r></a:p></p:txBody>`;

test('PowerPoint resolves placeholder geometry, defaults and backgrounds from layout and master relationships', async (t) => {
  const { file } = await fixture(t);
  const target = file('inherited.pptx');
  const zip = await JSZip.loadAsync(await buildPptxBuffer({ slides: [{ elements: [] }] }));
  const group = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
  const part = (kind, background, shapes, extra = '') =>
    `<p:${kind} ${pptNs}><p:cSld>${background}<p:spTree>${group}${shapes}</p:spTree></p:cSld>${extra}</p:${kind}>`;
  zip.file('ppt/slides/slide1.xml', part('sld', '', ph('title', 0, '', tx('Inherited title')) + ph('obj', 3, '', tx('Inherited body'))));
  const layoutPart = 'ppt/slideLayouts/slideLayout1.xml';
  zip.file(layoutPart, part('sldLayout', '',
    ph('title', 0) + ph('body', 3, xfrm(914400, 457200, 4572000, 914400),
      tx('Layout prompt', `<a:pPr algn="r"><a:defRPr sz="2350">${solid('223344')}</a:defRPr></a:pPr>`))));
  const masterPath = 'ppt/slideMasters/slideMaster1.xml';
  zip.file(masterPath, part('sldMaster', `<p:bg><p:bgPr>${solid('112233')}<a:effectLst/></p:bgPr></p:bg>`,
    ph('title', 0, xfrm(457200, 914400, 5486400, 914400)),
    `<p:txStyles><p:titleStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="3600">${solid('AABBCC')}</a:defRPr></a:lvl1pPr></p:titleStyle></p:txStyles>`));
  await fsp.writeFile(target, await zip.generateAsync({ type: 'nodebuffer' }));

  const { deck } = await readPptx(target);
  const slide = deck.slides[0];
  assert.equal(slide.background, '#112233');
  const [title, body] = slide.elements;
  assert.deepEqual([title.x, title.y, title.w, title.h], [48, 96, 576, 96]);
  assert.deepEqual([title.text, title.style.fontSize, title.style.align, title.style.color], ['Inherited title', 36, 'center', '#AABBCC']);
  assert.deepEqual([body.x, body.y, body.w, body.h], [96, 48, 480, 96]);
  assert.deepEqual([body.text, body.style.fontSize, body.style.align, body.style.color], ['Inherited body', 24, 'right', '#223344']);
  assert.equal(body.paragraphs[0].runs[0].fontSize, 23.5);
});

test('PowerPoint writes multi-run paragraphs, connector lines and shapes and duplicates slides', async (t) => {
  const { file } = await fixture(t);
  const target = file('rich.pptx');
  const shapes = ['arrow', 'rightArrow', 'diamond', 'chevron', 'callout', 'star'].map((shapeType, index) => ({
    type: 'shape', shapeType, x: 10 + index * 70, y: 220, w: 60, h: 48,
    style: { fill: '#15BBCC', stroke: '#112233', strokeWidth: 2 },
  }));
  const deck = {
    title: 'Workshop',
    slides: [{
      notes: 'Speaker note.',
      elements: [
        { ...shapes[2], x: 60, y: 40, w: 300, h: 150, paragraphs: [
          { align: 'center', runs: [{ text: 'Bold ', bold: true, color: '#9A1122', fontSize: 24 }, { text: 'plain', bold: false }] },
          { bullet: true, bulletChar: '◦', level: 2, align: 'right', runs: [{ text: 'A\nB', italic: true }] },
        ] },
        { type: 'shape', shapeType: 'line', connector: true, geometry: 'straightConnector1',
          x: 35, y: 190, w: 150, h: 0, flipH: true, style: { stroke: '#121212', strokeWidth: 2, endArrowType: 'triangle' } },
        ...shapes,
      ],
    }, { elements: [{ type: 'text', text: 'Second slide', x: 20, y: 20, w: 100, h: 40 }] }],
  };
  await fsp.writeFile(target, await buildPptxBuffer(deck));
  const opened = await readPptx(target);
  const [rich] = opened.deck.slides[0].elements;
  assert.equal(rich.type, 'shape');
  assert.equal(rich.shapeType, 'diamond');
  assert.equal(rich.text, 'Bold plain\n• A\nB');
  assert.equal(rich.style.fontSize, 24);
  assert.deepEqual(rich.paragraphs.map((p) => [p.text, p.bullet, p.level, p.align]),
    [['Bold plain', false, 0, 'center'], ['A\nB', true, 2, 'right']]);
  assert.equal(rich.paragraphs[0].runs[1].bold, false);
  assert.equal(rich.paragraphs[1].bulletChar, '◦');
  for (const type of ['rightArrow', 'diamond', 'chevron', 'callout', 'star']) {
    assert.ok(opened.deck.slides[0].elements.some((el) => el.shapeType === type));
  }
  const line = opened.deck.slides[0].elements.find((element) => element.connector);
  assert.equal(line.shapeType, 'line');
  assert.equal(line.h, 0);
  assert.equal(line.flipH, true);
  assert.equal(line.style.endArrowType, 'triangle');
  const edited = await applyAiPptxEdits({
    filePath: target, baseRevision: opened.revision, duplicateSlideIndices: [1],
    updateSlides: [
      { slideIndex: 1, patchElements: [{ id: rich.id, style: { color: '#123456' } }] },
      { slideIndex: 2, patchElements: [{ id: opened.deck.slides[1].elements[0].id, text: 'Edited second slide' }] },
    ],
  });
  assert.deepEqual(edited.deck.slides.map((slide) => slide.index), [1, 2, 3]);
  assert.equal(edited.deck.slides[1].notes, 'Speaker note.');
  assert.equal(edited.deck.slides[1].elements[0].text, rich.text);
  assert.equal(edited.deck.slides[1].elements[0].paragraphs[0].runs[0].fontSize, 24);
  assert.equal(edited.deck.slides[1].elements[0].paragraphs[0].runs[0].color, '#123456');
  assert.ok(edited.deck.slides[1].elements.some((el) => el.connector));
  assert.equal(edited.deck.slides[2].elements[0].text, 'Edited second slide');
  const saved = await JSZip.loadAsync(edited.afterBytes);
  assert.match(await saved.file('ppt/slides/slide2.xml').async('string'), /<p:cxnSp>/);
});

test('Markdown, Word and spreadsheet converters work through the backend and daemon routes', async (t) => {
  const { file, api } = await fixture(t, true);
  const source = file('notes.md');
  const docxPath = file('notes.docx');
  const mdOutput = file('export', 'converted.md');
  await fsp.writeFile(file('diagram (one).png'), Buffer.from(png, 'base64'));
  await fsp.writeFile(source, [
    '# Roadmap', '',
    'A **bold** and *italic* item with `const x = 1` and [Docs](https://example.org/guide).', '',
    '3. First planned item', '   - Nested plan', '4. Next planned item', '',
    '```js', 'const x = 1;', '', 'console.log(x);', '```', '',
    '| Name | Result |', '| --- | ---: |', '| **Alpha** | 10 \\| 20 |', '',
    '![Local diagram](<diagram (one).png>)', '',
    `![Inline icon](${dataUrl})`, '',
  ].join('\n'));
  const result = await api('convert/md-to-docx', { markdownPath: source, outputPath: docxPath, headerText: 'Planning' });
  assert.equal(result.outputPath, docxPath);
  assert.ok(result.bytes > 1000);
  const direct = await convertMarkdownToDocx({ markdownText: 'Small report', outputPath: file('report.docx'), title: 'Report' });
  assert.equal((await readDocx(direct.outputPath)).outline[0].text, 'Report');
  const doc = await readDocx(docxPath);
  assert.equal(doc.headerText, 'Planning');
  assert.equal(doc.blocks.filter((b) => b.images?.length).length, 2);
  const converted = await api('convert/docx-to-md', { docxPath, outputPath: mdOutput, includeHtml: true });
  assert.match(converted.markdown, /^# Roadmap/m);
  assert.match(converted.markdown, /\*\*bold\*\* and \*italic\* item with `const x = 1`/);
  assert.match(converted.markdown, /\[Docs\]\(https:\/\/example.org\/guide\)/);
  assert.match(converted.markdown, /3\. First planned item\n    - Nested plan\n4\. Next planned item/);
  assert.match(converted.markdown, /```\nconst x = 1;\n\nconsole.log\(x\);\n```/);
  assert.match(converted.markdown, /\| \*\*Alpha\*\* \| 10 \\?\| 20 \|/);
  assert.match(converted.markdown, /!\[Local diagram\]\(assets\/[^)]+\.png\)/);
  assert.match(converted.html, /<h1>Roadmap<\/h1>/);
  assert.equal(converted.assets.length, 1);
  assert.deepEqual(await fsp.readFile(converted.assets[0].filePath), Buffer.from(png, 'base64'));
  assert.equal(await fsp.readFile(mdOutput, 'utf8'), converted.markdown);
  const preview = await convertDocxToMarkdown({ docxPath });
  assert.equal(preview.markdown, converted.markdown);
  assert.equal(preview.html, undefined);

  const xlsxPath = file('metrics.xlsx');
  await applyAiSpreadsheetEdits({
    filePath: xlsxPath, sheetName: 'Metrics', createIfMissing: true,
    table: { startCell: 'X51', headers: ['Metric', 'Value'], rows: [['Revenue | adjusted', 20], ['Doubled', '=Y52*2']] },
  });
  const options = { filePath: xlsxPath, sheet: 'Metrics', range: 'X51:Y53' };
  const spreadsheet = await convertSpreadsheetToMarkdown(options);
  assert.match(spreadsheet.markdown, /\| Metric \| Value \|/);
  assert.match(spreadsheet.markdown, /\| Revenue \\\| adjusted \| 20 \|/);
  assert.deepEqual(spreadsheet.rows, [['Metric', 'Value'], ['Revenue | adjusted', 20], ['Doubled', 40]]);
  assert.deepEqual(await api('convert/xlsx-to-md', options), { ok: true, ...spreadsheet });
});

test('FFmpeg waveform and timeline cache and scoped thumbnail serving', { timeout: 45_000 }, async (t) => {
  const { file, dataDir, daemon, api } = await fixture(t, true);
  const { ffmpeg } = resolveFfmpegBinaries();
  const audio = file('sound.wav');
  const video = file('silent.mp4');
  await Promise.all([
    run(ffmpeg, ['-v', 'error', '-f', 'lavfi', '-i', 'sine=frequency=440:sample_rate=8000:duration=1.2', '-c:a', 'pcm_s16le', audio]),
    run(ffmpeg, ['-v', 'error', '-f', 'lavfi', '-i', 'color=c=blue:s=160x90:r=12:d=1.6', '-c:v', 'mpeg4', '-an', video]),
  ]);
  const cacheDir = path.join(dataDir, 'media-cache');
  const waveform = await extractAudioWaveform(audio, { buckets: 24, cacheDir });
  assert.equal(waveform.peaks.length, 24);
  assert.equal(waveform.rms.length, 24);
  assert.ok(waveform.peaks.every((p, i) => p > 0 && p <= 1 && waveform.rms[i] > 0 && waveform.rms[i] <= p));
  assert.ok(waveform.peaks.every((p) => Number(p.toFixed(4)) === p));
  const [entry] = (await fsp.readdir(cacheDir)).filter((name) => name.startsWith('waveform-'));
  const before = await fsp.stat(path.join(cacheDir, entry), { bigint: true });
  assert.deepEqual(await api('media/waveform', { filePath: audio, buckets: 24 }), { ok: true, ...waveform });
  assert.equal((await fsp.stat(path.join(cacheDir, entry), { bigint: true })).mtimeNs, before.mtimeNs);
  const silent = await api('media/waveform', { filePath: video, buckets: 10 });
  assert.equal(silent.hasAudio, false);
  assert.deepEqual(silent.peaks, Array(10).fill(0));
  assert.deepEqual(silent.rms, Array(10).fill(0));

  const timeline = await api('media/thumbnails', { filePath: video, count: 4, width: 96 });
  assert.equal(timeline.frames.length, 4);
  assert.ok(timeline.frames.every((frame, i) => frame.index === i && (i === 0 || frame.timeSeconds > timeline.frames[i - 1].timeSeconds)));
  const thumb = timeline.frames[0];
  assert.equal(path.dirname(thumb.filePath), cacheDir);
  const original = await fsp.stat(thumb.filePath, { bigint: true });
  const direct = await extractMediaThumbnails(video, { count: 4, width: 96, cacheDir });
  assert.deepEqual(direct.frames.map((frame) => frame.filePath), timeline.frames.map((frame) => frame.filePath));
  assert.equal((await fsp.stat(thumb.filePath, { bigint: true })).mtimeNs, original.mtimeNs);
  const served = await fetch(thumb.url);
  assert.equal(served.status, 200);
  assert.equal(served.headers.get('content-type'), 'image/jpeg');
  assert.deepEqual(Buffer.from(await served.arrayBuffer()), await fsp.readFile(thumb.filePath));
  const outside = file('outside.jpg');
  await fsp.copyFile(thumb.filePath, outside);
  const getThumb = (requested) => fetch(`${daemon.baseUrl}/api/media/thumb-file?${new URLSearchParams({ file: requested })}`);
  assert.equal((await getThumb(outside)).status, 403);
  assert.equal((await getThumb('../outside.jpg')).status, 403);
  const link = `thumb-${'a'.repeat(64)}-0.jpg`;
  await fsp.symlink(outside, path.join(cacheDir, link));
  assert.equal((await getThumb(link)).status, 403);
});

test('structured subtitles read and atomically write SRT and VTT through the daemon', async (t) => {
  const { file, api } = await fixture(t, true);
  const srt = file('captions.srt');
  const vtt = file('captions.vtt');
  const cues = await parseSubtitles('\uFEFF1\r\n00:00:01,250 --> 00:00:03,500\r\nFirst line\r\nSecond line\r\n');
  assert.deepEqual(cues, [{
    id: '1', index: 1, startSeconds: 1.25, endSeconds: 3.5, startLabel: '00:00:01,250', endLabel: '00:00:03,500',
    text: 'First line\nSecond line',
  }]);
  await writeSubtitles(srt, cues);
  assert.deepEqual(await parseSubtitles(srt), cues);
  assert.match(await fsp.readFile(srt, 'utf8'), /00:00:01,250 --> 00:00:03,500/);
  const webCues = await parseSubtitles('WEBVTT\n\nNOTE omit this --> comment\n\nopening\n00:01.125 --> 00:03.250 align:start\nHello\nworld\n');
  const first = await api('media/subtitles', { filePath: vtt, cues: webCues });
  assert.equal(first.cues[0].id, 'opening');
  assert.equal(first.cues[0].settings, 'align:start');
  const get = () => `media/subtitles?${new URLSearchParams({ path: vtt })}`;
  assert.deepEqual((await api(get())).cues, first.cues);
  const changed = await api('media/subtitles', {
    path: vtt, baseRevision: first.revision, cues: [{ ...first.cues[0], text: 'Edited cue', endSeconds: 4.75 }],
  });
  assert.equal(changed.cues[0].endLabel, '00:00:04.750');
  assert.equal(changed.cues[0].text, 'Edited cue');
  await api('media/subtitles', { filePath: vtt, baseRevision: first.revision, cues: webCues }, 409);
  const bytes = await fsp.readFile(vtt);
  await api('media/subtitles', { filePath: vtt, cues: [{ startSeconds: 2, endSeconds: 1, text: 'Invalid' }] }, 400);
  assert.deepEqual(await fsp.readFile(vtt), bytes);
});
