import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import JSZip from 'jszip';
import { XMLParser, XMLBuilder } from 'fast-xml-parser';
import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  Table,
  TableRow,
  TableCell,
  WidthType,
  AlignmentType,
  Header,
  Footer,
} from 'docx';
import { writeFileAtomic, makeRevision, canonicalizePath } from './live-hub.mjs';

const xmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  preserveOrder: true,
  trimValues: false,
  parseTagValue: false,
});

const xmlBuilder = new XMLBuilder({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  preserveOrder: true,
  format: false,
  suppressEmptyNode: true,
});

function tagOf(node) {
  if (!node || typeof node !== 'object') return null;
  for (const k of Object.keys(node)) {
    if (k !== ':@' && k !== '#text') return k;
  }
  return null;
}

function attrsOf(node) {
  return (node && node[':@']) || {};
}

function childrenOf(node) {
  const tag = tagOf(node);
  return tag && Array.isArray(node[tag]) ? node[tag] : [];
}

function findChild(children, tagName) {
  if (!Array.isArray(children)) return null;
  return children.find((c) => tagOf(c) === tagName) || null;
}

function findChildren(children, tagName) {
  if (!Array.isArray(children)) return [];
  return children.filter((c) => tagOf(c) === tagName);
}

function textFromNode(node) {
  if (!node) return '';
  if (typeof node['#text'] === 'string' || typeof node['#text'] === 'number') {
    return String(node['#text']);
  }
  let out = '';
  for (const child of childrenOf(node)) {
    const t = tagOf(child);
    if (t === 'w:t') {
      const inner = child['w:t']?.[0]?.['#text'];
      if (inner !== undefined) out += String(inner);
    } else if (t === 'w:tab') {
      out += '\t';
    } else if (t === 'w:br' || t === 'w:cr') {
      out += '\n';
    } else {
      out += textFromNode(child);
    }
  }
  return out;
}

function normalizeWordColor(val) {
  if (!val || val === 'auto') return undefined;
  const clean = String(val).replace(/^#/, '').trim();
  if (/^[0-9A-Fa-f]{6}$/.test(clean)) return '#' + clean.toUpperCase();
  return undefined;
}

function isXmlFlagEnabled(node) {
  if (!node) return false;
  const val = String(attrsOf(node)['@_w:val'] ?? '').toLowerCase();
  if (val === 'false' || val === '0' || val === 'none' || val === 'off') return false;
  return true;
}

function parseParagraphNode(pNode, id, relsMap, mediaMap) {
  const pChildren = childrenOf(pNode);
  const pPr = findChild(pChildren, 'w:pPr');
  const pPrChildren = pPr ? childrenOf(pPr) : [];

  const pStyle = attrsOf(findChild(pPrChildren, 'w:pStyle'))['@_w:val'] || '';
  const jc = attrsOf(findChild(pPrChildren, 'w:jc'))['@_w:val'] || '';
  const numPr = findChild(pPrChildren, 'w:numPr');

  let headingLevel = null;
  const hm = /^(?:Heading|heading|标题\s*)([1-6])$/i.exec(pStyle) || /^([1-6])$/.exec(pStyle);
  if (hm) headingLevel = Number(hm[1]);

  let align = 'left';
  if (jc === 'center') align = 'center';
  else if (jc === 'right' || jc === 'end') align = 'right';
  else if (jc === 'both' || jc === 'distribute') align = 'alignment';

  const isList = !!numPr;
  const runs = [];
  const images = [];

  for (const child of pChildren) {
    const t = tagOf(child);
    if (t === 'w:r' || t === 'w:hyperlink') {
      const rNodes = t === 'w:hyperlink' ? findChildren(childrenOf(child), 'w:r') : [child];
      for (const rNode of rNodes) {
        const rChildren = childrenOf(rNode);
        const rPr = findChild(rChildren, 'w:rPr');
        const rPrKids = rPr ? childrenOf(rPr) : [];
        const bold = isXmlFlagEnabled(findChild(rPrKids, 'w:b'));
        const italic = isXmlFlagEnabled(findChild(rPrKids, 'w:i'));
        const underline = isXmlFlagEnabled(findChild(rPrKids, 'w:u'));
        const strike = isXmlFlagEnabled(findChild(rPrKids, 'w:strike'));
        const color = normalizeWordColor(attrsOf(findChild(rPrKids, 'w:color'))['@_w:val']);
        const szHalf = Number(attrsOf(findChild(rPrKids, 'w:sz'))['@_w:val'] || 0);
        const size = szHalf > 0 ? Math.round(szHalf / 2) : undefined;

        // Check embedded drawing image
        const drawing = findChild(rChildren, 'w:drawing');
        if (drawing) {
          const xmlStr = JSON.stringify(drawing);
          const blipMatch = /"@_r:embed":"(rId\d+)"/.exec(xmlStr);
          if (blipMatch && mediaMap.has(blipMatch[1])) {
            const img = mediaMap.get(blipMatch[1]);
            images.push(img);
          }
        }

        const txt = textFromNode(rNode);
        if (txt) {
          runs.push({
            text: txt,
            ...(bold ? { bold: true } : {}),
            ...(italic ? { italic: true } : {}),
            ...(underline ? { underline: true } : {}),
            ...(strike ? { strikeout: true } : {}),
            ...(color ? { color } : {}),
            ...(size ? { size } : {}),
          });
        }
      }
    }
  }

  const fullText = runs.map((r) => r.text).join('');
  return {
    id,
    kind: 'paragraph',
    style: pStyle || (headingLevel ? `Heading${headingLevel}` : 'Normal'),
    headingLevel,
    align,
    isList,
    text: fullText,
    runs,
    images,
  };
}

function parseTableNode(tblNode, id) {
  const tblChildren = childrenOf(tblNode);
  const trNodes = findChildren(tblChildren, 'w:tr');
  const rows = trNodes.map((tr) => {
    const tcNodes = findChildren(childrenOf(tr), 'w:tc');
    return tcNodes.map((tc) => {
      const tcChildren = childrenOf(tc);
      const tcPr = findChild(tcChildren, 'w:tcPr');
      const tcPrKids = tcPr ? childrenOf(tcPr) : [];
      const gridSpan = Number(attrsOf(findChild(tcPrKids, 'w:gridSpan'))['@_w:val'] || 1);
      const shd = normalizeWordColor(attrsOf(findChild(tcPrKids, 'w:shd'))['@_w:fill']);
      const pNodes = findChildren(tcChildren, 'w:p');
      const cellText = pNodes.map((p) => textFromNode(p)).join('\n');
      return {
        text: cellText,
        colspan: gridSpan > 1 ? gridSpan : 1,
        rowspan: 1,
        ...(shd ? { backgroundColor: shd } : {}),
      };
    });
  });
  return {
    id,
    kind: 'table',
    rows,
  };
}

function buildParagraphXmlNode(block) {
  const pKids = [];
  const pPrKids = [];

  if (block.headingLevel && block.headingLevel >= 1 && block.headingLevel <= 6) {
    pPrKids.push({ 'w:pStyle': [], ':@': { '@_w:val': `Heading${block.headingLevel}` } });
  } else if (block.style && block.style !== 'Normal') {
    pPrKids.push({ 'w:pStyle': [], ':@': { '@_w:val': block.style } });
  }

  if (block.align === 'center' || block.align === 'right' || block.align === 'alignment') {
    const jcVal = block.align === 'alignment' ? 'both' : block.align;
    pPrKids.push({ 'w:jc': [], ':@': { '@_w:val': jcVal } });
  }

  if (pPrKids.length > 0) {
    pKids.push({ 'w:pPr': pPrKids });
  }

  const runs = Array.isArray(block.runs) && block.runs.length > 0
    ? block.runs
    : [{ text: String(block.text ?? '') }];

  const defaultHeadingSizes = { 1: 44, 2: 34, 3: 28, 4: 24, 5: 22, 6: 20 };

  for (const r of runs) {
    const rPrKids = [];
    const isBold = r.bold || (block.headingLevel && block.headingLevel <= 3);
    if (isBold) rPrKids.push({ 'w:b': [] });
    if (r.italic) rPrKids.push({ 'w:i': [] });
    if (r.underline) rPrKids.push({ 'w:u': [], ':@': { '@_w:val': 'single' } });
    if (r.strikeout) rPrKids.push({ 'w:strike': [] });
    if (r.color) {
      rPrKids.push({ 'w:color': [], ':@': { '@_w:val': String(r.color).replace(/^#/, '').toUpperCase() } });
    }
    const halfPts = r.size ? Math.round(Number(r.size) * 2) : (block.headingLevel ? defaultHeadingSizes[block.headingLevel] : 0);
    if (halfPts > 0) {
      rPrKids.push({ 'w:sz': [], ':@': { '@_w:val': String(halfPts) } });
      rPrKids.push({ 'w:szCs': [], ':@': { '@_w:val': String(halfPts) } });
    }

    const lines = String(r.text ?? '').split('\n');
    const rChildren = [];
    if (rPrKids.length > 0) rChildren.push({ 'w:rPr': rPrKids });

    lines.forEach((seg, idx) => {
      if (idx > 0) rChildren.push({ 'w:br': [] });
      rChildren.push({
        'w:t': [{ '#text': seg }],
        ':@': { '@_xml:space': 'preserve' },
      });
    });

    pKids.push({ 'w:r': rChildren });
  }

  return { 'w:p': pKids };
}

function buildTableXmlNode(block) {
  const rows = Array.isArray(block.rows) ? block.rows : [];
  const tblPr = {
    'w:tblPr': [
      { 'w:tblW': [], ':@': { '@_w:w': '5000', '@_w:type': 'pct' } },
      {
        'w:tblBorders': [
          { 'w:top': [], ':@': { '@_w:val': 'single', '@_w:sz': '6', '@_w:space': '0', '@_w:color': 'CBD5E1' } },
          { 'w:bottom': [], ':@': { '@_w:val': 'single', '@_w:sz': '6', '@_w:space': '0', '@_w:color': 'CBD5E1' } },
          { 'w:left': [], ':@': { '@_w:val': 'single', '@_w:sz': '6', '@_w:space': '0', '@_w:color': 'CBD5E1' } },
          { 'w:right': [], ':@': { '@_w:val': 'single', '@_w:sz': '6', '@_w:space': '0', '@_w:color': 'CBD5E1' } },
          { 'w:insideH': [], ':@': { '@_w:val': 'single', '@_w:sz': '4', '@_w:space': '0', '@_w:color': 'E2E8F0' } },
          { 'w:insideV': [], ':@': { '@_w:val': 'single', '@_w:sz': '4', '@_w:space': '0', '@_w:color': 'E2E8F0' } },
        ],
      },
    ],
  };

  const trNodes = rows.map((row, rIdx) => {
    const cells = Array.isArray(row) ? row : [];
    const tcNodes = cells.map((cell) => {
      const cellObj = typeof cell === 'object' && cell !== null ? cell : { text: String(cell ?? '') };
      const tcPrKids = [];
      if (cellObj.colspan && cellObj.colspan > 1) {
        tcPrKids.push({ 'w:gridSpan': [], ':@': { '@_w:val': String(cellObj.colspan) } });
      }
      const bg = cellObj.backgroundColor || (rIdx === 0 ? '#F1F5F9' : '');
      if (bg) {
        tcPrKids.push({
          'w:shd': [],
          ':@': { '@_w:val': 'clear', '@_w:color': 'auto', '@_w:fill': bg.replace(/^#/, '').toUpperCase() },
        });
      }
      const pNode = buildParagraphXmlNode({
        text: cellObj.text ?? '',
        runs: [{ text: String(cellObj.text ?? ''), bold: rIdx === 0 }],
      });
      return {
        'w:tc': [
          ...(tcPrKids.length ? [{ 'w:tcPr': tcPrKids }] : []),
          pNode,
        ],
      };
    });
    return { 'w:tr': tcNodes };
  });

  return { 'w:tbl': [tblPr, ...trNodes] };
}

/**
 * Converts structured Word blocks -> `@hufe921/canvas-editor` `{ header, main, footer }` element list.
 */
export function blocksToCanvasEditorData(blocks, headerText = '', footerText = '') {
  const main = [];
  const levelMap = { 1: 'first', 2: 'second', 3: 'third', 4: 'fourth', 5: 'fifth', 6: 'sixth' };

  blocks.forEach((b, idx) => {
    if (b.kind === 'paragraph') {
      if (b.headingLevel && levelMap[b.headingLevel]) {
        const valueList = (b.runs?.length ? b.runs : [{ text: b.text || '' }]).map((r) => ({
          value: r.text,
          size: [26, 22, 18, 16, 15, 14][b.headingLevel - 1] || 16,
          bold: true,
          ...(r.italic ? { italic: true } : {}),
          ...(r.color ? { color: r.color } : {}),
        }));
        main.push({
          type: 'title',
          level: levelMap[b.headingLevel],
          value: '',
          rowFlex: b.align || 'left',
          valueList,
        });
      } else if (b.isList) {
        main.push({
          type: 'list',
          listType: 'ul',
          listStyle: 'disc',
          value: '',
          valueList: [{ value: b.text || '' }],
        });
      } else {
        const runs = b.runs?.length ? b.runs : [{ text: b.text || '' }];
        runs.forEach((r) => {
          main.push({
            value: r.text,
            size: r.size ? Math.round(r.size * 1.33) : 15,
            ...(r.bold ? { bold: true } : {}),
            ...(r.italic ? { italic: true } : {}),
            ...(r.underline ? { underline: true } : {}),
            ...(r.strikeout ? { strikeout: true } : {}),
            ...(r.color ? { color: r.color } : {}),
            ...(b.align && b.align !== 'left' ? { rowFlex: b.align } : {}),
          });
        });
        if (b.images?.length) {
          for (const img of b.images) {
            main.push({
              type: 'image',
              value: img.dataUrl,
              width: 460,
              height: 260,
            });
          }
        }
      }
      if (idx < blocks.length - 1 && !b.isList) {
        main.push({ value: '\n' });
      }
    } else if (b.kind === 'table') {
      const trList = (b.rows || []).map((row) => ({
        tdList: row.map((cell) => ({
          colspan: cell.colspan || 1,
          rowspan: cell.rowspan || 1,
          ...(cell.backgroundColor ? { backgroundColor: cell.backgroundColor } : {}),
          value: [{ value: String(cell.text ?? ''), size: 14 }],
        })),
      }));
      main.push({
        type: 'table',
        value: '',
        trList,
      });
      main.push({ value: '\n' });
    }
  });

  if (main.length === 0) {
    main.push({ value: '' });
  }

  return {
    header: headerText ? [{ value: headerText, size: 12, color: '#64748B' }] : [],
    main,
    footer: footerText ? [{ value: footerText, size: 12, color: '#64748B' }] : [],
  };
}

/**
 * Converts `@hufe921/canvas-editor` `getValue().data` back into structured Word blocks!
 */
export function canvasEditorDataToBlocks(editorData) {
  const main = Array.isArray(editorData?.main) ? editorData.main : [];
  const revLevel = { first: 1, second: 2, third: 3, fourth: 4, fifth: 5, sixth: 6 };
  const blocks = [];
  let currentRuns = [];
  let currentAlign = 'left';
  let seq = 1;

  const flushParagraph = () => {
    if (currentRuns.length === 0) return;
    const text = currentRuns.map((r) => r.text).join('');
    blocks.push({
      id: `p-${seq++}`,
      kind: 'paragraph',
      style: 'Normal',
      headingLevel: null,
      align: currentAlign,
      text,
      runs: currentRuns,
    });
    currentRuns = [];
    currentAlign = 'left';
  };

  for (const el of main) {
    if (!el) continue;
    if (el.type === 'title') {
      flushParagraph();
      const lvl = revLevel[el.level] || 2;
      const runs = (el.valueList || [{ value: el.value || '' }]).map((v) => ({
        text: String(v.value ?? '').replace(/\n/g, ''),
        bold: true,
        ...(v.italic ? { italic: true } : {}),
        ...(v.color ? { color: v.color } : {}),
      }));
      blocks.push({
        id: `p-${seq++}`,
        kind: 'paragraph',
        style: `Heading${lvl}`,
        headingLevel: lvl,
        align: el.rowFlex || 'left',
        text: runs.map((r) => r.text).join(''),
        runs,
      });
    } else if (el.type === 'table') {
      flushParagraph();
      const rows = (el.trList || []).map((tr) =>
        (tr.tdList || []).map((td) => ({
          colspan: td.colspan || 1,
          rowspan: td.rowspan || 1,
          ...(td.backgroundColor ? { backgroundColor: td.backgroundColor } : {}),
          text: (td.value || []).map((v) => v.value || '').join('').trim(),
        }))
      );
      blocks.push({
        id: `tbl-${seq++}`,
        kind: 'table',
        rows,
      });
    } else if (el.type === 'list') {
      flushParagraph();
      const text = (el.valueList || [{ value: el.value || '' }]).map((v) => v.value || '').join('');
      for (const line of text.split('\n').filter(Boolean)) {
        blocks.push({
          id: `p-${seq++}`,
          kind: 'paragraph',
          style: 'ListParagraph',
          headingLevel: null,
          isList: true,
          align: 'left',
          text: `• ${line}`,
          runs: [{ text: `• ${line}` }],
        });
      }
    } else if (el.type === 'pageBreak' || el.type === 'separator') {
      flushParagraph();
    } else if (el.type === 'latex') {
      currentRuns.push({ text: `$${el.value || ''}$`, italic: true });
    } else if (!el.type || el.type === 'text') {
      const val = String(el.value ?? '');
      if (el.rowFlex) currentAlign = el.rowFlex;
      if (val === '\n') {
        flushParagraph();
      } else if (val.includes('\n')) {
        const parts = val.split('\n');
        parts.forEach((part, idx) => {
          if (part) {
            currentRuns.push({
              text: part,
              ...(el.bold ? { bold: true } : {}),
              ...(el.italic ? { italic: true } : {}),
              ...(el.underline ? { underline: true } : {}),
              ...(el.strikeout ? { strikeout: true } : {}),
              ...(el.color ? { color: el.color } : {}),
              ...(el.size ? { size: Math.round(Number(el.size) * 0.75) } : {}),
            });
          }
          if (idx < parts.length - 1) flushParagraph();
        });
      } else if (val.length > 0) {
        currentRuns.push({
          text: val,
          ...(el.bold ? { bold: true } : {}),
          ...(el.italic ? { italic: true } : {}),
          ...(el.underline ? { underline: true } : {}),
          ...(el.strikeout ? { strikeout: true } : {}),
          ...(el.color ? { color: el.color } : {}),
          ...(el.size ? { size: Math.round(Number(el.size) * 0.75) } : {}),
        });
      }
    }
  }
  flushParagraph();
  return blocks;
}

export async function readDocx(filePath) {
  const canon = canonicalizePath(filePath);
  const rawBytes = await fsp.readFile(canon);
  const revision = makeRevision('docx', rawBytes);
  const zip = await JSZip.loadAsync(rawBytes);

  const docXmlFile = zip.file('word/document.xml');
  if (!docXmlFile) {
    throw new Error(`Invalid .docx archive (missing word/document.xml): ${canon}`);
  }

  // Load image relationships
  const relsMap = new Map();
  const mediaMap = new Map();
  const relsFile = zip.file('word/_rels/document.xml.rels');
  if (relsFile) {
    const relsXml = await relsFile.async('string');
    const relRe = /Id="(rId\d+)"[^>]*Target="([^"]+)"/g;
    let m;
    while ((m = relRe.exec(relsXml)) !== null) {
      relsMap.set(m[1], m[2]);
      const cleanTarget = m[2].replace(/^\/+/, '');
      const zipPath = cleanTarget.startsWith('word/') ? cleanTarget : `word/${cleanTarget}`;
      const mFile = zip.file(zipPath);
      if (mFile && /\.(png|jpe?g|gif|webp|svg)$/i.test(zipPath)) {
        const b64 = await mFile.async('base64');
        const ext = path.extname(zipPath).toLowerCase().slice(1);
        const mime = ext === 'jpg' ? 'image/jpeg' : ext === 'svg' ? 'image/svg+xml' : `image/${ext}`;
        mediaMap.set(m[1], { rId: m[1], zipPath, dataUrl: `data:${mime};base64,${b64}` });
      }
    }
  }

  // Read optional first header & footer text
  let headerText = '';
  let footerText = '';
  for (const name of Object.keys(zip.files)) {
    if (!headerText && /^word\/header\d*\.xml$/i.test(name)) {
      const hAst = xmlParser.parse(await zip.file(name).async('string'));
      headerText = hAst.map(textFromNode).join('').trim();
    }
    if (!footerText && /^word\/footer\d*\.xml$/i.test(name)) {
      const fAst = xmlParser.parse(await zip.file(name).async('string'));
      footerText = fAst.map(textFromNode).join('').trim();
    }
  }

  const docXml = await docXmlFile.async('string');
  const ast = xmlParser.parse(docXml);
  const docRoot = ast.find((n) => tagOf(n) === 'w:document');
  const bodyNode = docRoot ? findChild(childrenOf(docRoot), 'w:body') : null;
  const bodyKids = bodyNode ? childrenOf(bodyNode) : [];

  const blocks = [];
  let seq = 1;
  for (const child of bodyKids) {
    const t = tagOf(child);
    if (t === 'w:p') {
      blocks.push(parseParagraphNode(child, `p-${seq++}`, relsMap, mediaMap));
    } else if (t === 'w:tbl') {
      blocks.push(parseTableNode(child, `tbl-${seq++}`));
    }
  }

  const canvasData = blocksToCanvasEditorData(blocks, headerText, footerText);
  const outline = blocks
    .filter((b) => b.kind === 'paragraph' && b.headingLevel)
    .map((b) => ({ id: b.id, level: b.headingLevel, text: b.text }));

  return {
    filePath: canon,
    revision,
    rawBytes,
    headerText,
    footerText,
    blocks,
    outline,
    canvasData,
    preview: formatDocxPreview(blocks, headerText, footerText),
  };
}

/**
 * Surgical OpenXML writer: updates `<w:body>` inside the existing `.docx` ZIP while preserving
 * `<w:sectPr>` (margins, page size, header/footer references), `word/styles.xml`, headers, footers, and media!
 * If the file does not yet exist, creates a clean A4 `.docx` archive via `docx` first.
 */
export async function writeDocxBlocks(filePath, blocks, options = {}) {
  const canon = canonicalizePath(filePath);
  if (!fs.existsSync(canon)) {
    const bytes = await generateFreshDocxBuffer(blocks, options);
    await writeFileAtomic(canon, bytes);
    return { bytes, revision: makeRevision('docx', bytes) };
  }

  const existingBytes = await fsp.readFile(canon);
  const zip = await JSZip.loadAsync(existingBytes);
  const docXmlFile = zip.file('word/document.xml');
  if (!docXmlFile) {
    const bytes = await generateFreshDocxBuffer(blocks, options);
    await writeFileAtomic(canon, bytes);
    return { bytes, revision: makeRevision('docx', bytes) };
  }

  const docXml = await docXmlFile.async('string');
  const ast = xmlParser.parse(docXml);
  const docRoot = ast.find((n) => tagOf(n) === 'w:document');
  const bodyNode = docRoot ? findChild(childrenOf(docRoot), 'w:body') : null;
  if (!bodyNode) {
    const bytes = await generateFreshDocxBuffer(blocks, options);
    await writeFileAtomic(canon, bytes);
    return { bytes, revision: makeRevision('docx', bytes) };
  }

  // Preserve trailing <w:sectPr> (section properties: margins, A4 page dimensions, header/footer links!)
  const oldBodyKids = childrenOf(bodyNode);
  const sectPr = oldBodyKids.filter((c) => tagOf(c) === 'w:sectPr');

  const newBodyKids = [];
  for (const b of blocks) {
    if (b.kind === 'table') {
      newBodyKids.push(buildTableXmlNode(b));
    } else {
      newBodyKids.push(buildParagraphXmlNode(b));
    }
  }
  newBodyKids.push(...sectPr);
  bodyNode['w:body'] = newBodyKids;

  const updatedXml = xmlBuilder.build(ast);
  const xmlWithDecl = updatedXml.startsWith('<?xml')
    ? updatedXml
    : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${updatedXml}`;
  zip.file('word/document.xml', xmlWithDecl);

  const outBytes = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  await writeFileAtomic(canon, outBytes);
  return { bytes: outBytes, revision: makeRevision('docx', outBytes) };
}

export async function generateFreshDocxBuffer(blocks, { headerText = '', footerText = '' } = {}) {
  const hMap = {
    1: HeadingLevel.HEADING_1,
    2: HeadingLevel.HEADING_2,
    3: HeadingLevel.HEADING_3,
    4: HeadingLevel.HEADING_4,
    5: HeadingLevel.HEADING_5,
    6: HeadingLevel.HEADING_6,
  };
  const alignMap = {
    left: AlignmentType.LEFT,
    center: AlignmentType.CENTER,
    right: AlignmentType.RIGHT,
    alignment: AlignmentType.JUSTIFIED,
  };

  const children = [];
  for (const b of blocks) {
    if (b.kind === 'table') {
      const tRows = (b.rows || []).map((row, rIdx) =>
        new TableRow({
          children: (row || []).map((cell) => {
            const obj = typeof cell === 'object' && cell !== null ? cell : { text: String(cell ?? '') };
            return new TableCell({
              columnSpan: obj.colspan || 1,
              children: [
                new Paragraph({
                  children: [new TextRun({ text: String(obj.text ?? ''), bold: rIdx === 0 })],
                }),
              ],
            });
          }),
        })
      );
      if (tRows.length > 0) {
        children.push(
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: tRows,
          })
        );
      }
    } else {
      const runs = (b.runs?.length ? b.runs : [{ text: String(b.text ?? '') }]).map(
        (r) =>
          new TextRun({
            text: String(r.text ?? ''),
            ...(r.bold ? { bold: true } : {}),
            ...(r.italic ? { italics: true } : {}),
            ...(r.color ? { color: String(r.color).replace(/^#/, '') } : {}),
            ...(r.size ? { size: Math.round(Number(r.size) * 2) } : {}),
          })
      );
      children.push(
        new Paragraph({
          heading: b.headingLevel ? hMap[b.headingLevel] : undefined,
          alignment: alignMap[b.align] || AlignmentType.LEFT,
          children: runs,
        })
      );
    }
  }

  const section = {
    properties: {},
    children: children.length ? children : [new Paragraph({ text: '' })],
  };
  if (headerText) {
    section.headers = {
      default: new Header({
        children: [new Paragraph({ children: [new TextRun({ text: headerText, color: '64748B', size: 18 })] })],
      }),
    };
  }
  if (footerText) {
    section.footers = {
      default: new Footer({
        children: [new Paragraph({ children: [new TextRun({ text: footerText, color: '64748B', size: 18 })] })],
      }),
    };
  }

  const doc = new Document({ sections: [section] });
  return Buffer.from(await Packer.toBuffer(doc));
}

export async function applyAiDocxEdits({
  filePath,
  baseRevision,
  createIfMissing = false,
  headerText,
  footerText,
  operations = [],
  replaceAllBlocks = null,
}) {
  const canon = canonicalizePath(filePath);
  const exists = fs.existsSync(canon);
  if (!exists && !createIfMissing) {
    throw new Error(`Word document does not exist: ${canon} (pass createIfMissing: true to create it)`);
  }

  let beforeBytes = Buffer.alloc(0);
  let beforePreview = '(new Word document)';
  let beforeRev = 'rev1:docx:0:new';
  let blocks = [];
  let curHeader = headerText || '';
  let curFooter = footerText || '';

  if (exists) {
    const current = await readDocx(canon);
    if (baseRevision && baseRevision !== current.revision) {
      throw new Error(`Revision conflict on ${path.basename(canon)}: expected ${baseRevision}, got ${current.revision}`);
    }
    beforeBytes = current.rawBytes;
    beforePreview = current.preview;
    beforeRev = current.revision;
    blocks = current.blocks.slice();
    if (headerText === undefined) curHeader = current.headerText;
    if (footerText === undefined) curFooter = current.footerText;
  }

  if (Array.isArray(replaceAllBlocks)) {
    blocks = replaceAllBlocks.map((b, i) => normalizeInputBlock(b, i + 1));
  } else {
    for (const op of operations) {
      const action = op.action || 'append';
      if (action === 'append') {
        const items = Array.isArray(op.blocks) ? op.blocks : [op];
        for (const item of items) blocks.push(normalizeInputBlock(item, blocks.length + 1));
      } else {
        const idx = blocks.findIndex((b) => b.id === op.targetId);
        if (idx === -1) {
          throw new Error(`Target block ID "${op.targetId}" not found in ${path.basename(canon)}`);
        }
        if (action === 'delete') {
          blocks.splice(idx, 1);
        } else if (action === 'replace') {
          const items = Array.isArray(op.blocks) ? op.blocks : [op];
          blocks.splice(idx, 1, ...items.map((it, k) => normalizeInputBlock(it, idx + k + 1)));
        } else if (action === 'insertAfter') {
          const items = Array.isArray(op.blocks) ? op.blocks : [op];
          blocks.splice(idx + 1, 0, ...items.map((it, k) => normalizeInputBlock(it, idx + k + 2)));
        } else if (action === 'insertBefore') {
          const items = Array.isArray(op.blocks) ? op.blocks : [op];
          blocks.splice(idx, 0, ...items.map((it, k) => normalizeInputBlock(it, idx + k + 1)));
        }
      }
    }
  }

  await writeDocxBlocks(canon, blocks, { headerText: curHeader, footerText: curFooter });
  const afterRead = await readDocx(canon);

  return {
    filePath: canon,
    baseRevision: beforeRev,
    revision: afterRead.revision,
    beforeBytes,
    afterBytes: afterRead.rawBytes,
    beforePreview,
    afterPreview: afterRead.preview,
    blocks: afterRead.blocks,
    canvasData: afterRead.canvasData,
  };
}

function normalizeInputBlock(b, seq) {
  if (b.kind === 'table' || Array.isArray(b.rows)) {
    return {
      id: b.id || `tbl-${seq}`,
      kind: 'table',
      rows: (b.rows || []).map((r) =>
        r.map((c) => (typeof c === 'object' && c !== null ? c : { text: String(c ?? '') }))
      ),
    };
  }
  return {
    id: b.id || `p-${seq}`,
    kind: 'paragraph',
    headingLevel: b.headingLevel || null,
    style: b.headingLevel ? `Heading${b.headingLevel}` : (b.style || 'Normal'),
    align: b.align || 'left',
    text: String(b.text ?? ''),
    runs: Array.isArray(b.runs) ? b.runs : undefined,
  };
}

export function formatDocxPreview(blocks, headerText = '', footerText = '') {
  const out = [];
  if (headerText) out.push(`*[Header: ${headerText}]*\n`);
  for (const b of blocks) {
    if (b.kind === 'paragraph') {
      const prefix = b.headingLevel ? '#'.repeat(b.headingLevel) + ' ' : '';
      out.push(`<!-- ${b.id} --> ${prefix}${b.text}`);
    } else if (b.kind === 'table') {
      out.push(`<!-- ${b.id} (table) -->`);
      (b.rows || []).forEach((row, idx) => {
        const line = '| ' + row.map((c) => String(c.text ?? '').replace(/\|/g, '\\|').replace(/\n/g, ' ')).join(' | ') + ' |';
        out.push(line);
        if (idx === 0) {
          out.push('| ' + row.map(() => '---').join(' | ') + ' |');
        }
      });
    }
    out.push('');
  }
  if (footerText) out.push(`*[Footer: ${footerText}]*`);
  return out.join('\n');
}
