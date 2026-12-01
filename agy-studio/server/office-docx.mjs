import fsp from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import { XMLParser, XMLBuilder } from 'fast-xml-parser';
import { Document, Packer, Paragraph } from 'docx';
import { writeFileAtomic, makeRevision, canonicalizePath, sha256Hex, studioError } from './live-hub.mjs';

const XML_OPTIONS = { ignoreAttributes: false, preserveOrder: true, trimValues: false, parseTagValue: false };
const xmlParser = new XMLParser(XML_OPTIONS);
const xmlBuilder = new XMLBuilder({ ...XML_OPTIONS, suppressEmptyNode: true });
const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const DRAW_NS = {
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
};
const TYPES = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const DOCUMENT = 'word/document.xml';
const RELS = 'word/_rels/document.xml.rels';
const CONTENT_TYPES = '[Content_Types].xml';
const PIXEL_EMUS = 9525;
const IMAGE_MIMES = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif',
  webp: 'image/webp', svg: 'image/svg+xml', bmp: 'image/bmp', tif: 'image/tiff',
  tiff: 'image/tiff', emf: 'image/x-emf', wmf: 'image/x-wmf', ico: 'image/x-icon',
  avif: 'image/avif', heic: 'image/heic',
};
const IMAGE_MIME_ALIASES = {
  'image/jpg': 'image/jpeg', 'image/pjpeg': 'image/jpeg', 'image/x-png': 'image/png',
  'image/emf': 'image/x-emf', 'image/wmf': 'image/x-wmf', 'image/x-ms-bmp': 'image/bmp',
};
const HIGHLIGHTS = {
  yellow: '#FFFF00', green: '#00FF00', cyan: '#00FFFF', magenta: '#FF00FF',
  blue: '#0000FF', red: '#FF0000', darkBlue: '#000080', darkCyan: '#008080',
  darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000', darkYellow: '#808000',
  darkGray: '#808080', lightGray: '#C0C0C0', black: '#000000', white: '#FFFFFF',
};
const TITLE_LEVELS = ['first', 'second', 'third', 'fourth', 'fifth', 'sixth'];

function tagOf(node) {
  return Object.keys(node || {}).find((key) => key !== ':@' && key !== '#text');
}

function attr(node, key) {
  return node?.[':@']?.[`@_${key}`];
}

function childrenOf(node) {
  return node?.[tagOf(node)] || [];
}

function child(node, name) {
  return childrenOf(node).find((item) => Object.hasOwn(item, name));
}

function childrenNamed(node, name) {
  return childrenOf(node).filter((item) => Object.hasOwn(item, name));
}

function descendant(node, ...names) {
  if (names.includes(tagOf(node))) return node;
  for (const item of childrenOf(node)) {
    const found = descendant(item, ...names);
    if (found) return found;
  }
}

function element(tag, children = [], attrs = {}) {
  const entries = Object.entries(attrs).filter(([, value]) => value !== undefined);
  return {
    [tag]: children,
    ...(entries.length ? { ':@': Object.fromEntries(entries.map(([key, value]) => [`@_${key}`, String(value)])) } : {}),
  };
}

function wordValue(tag, value) {
  return element(`w:${tag}`, [], { 'w:val': value });
}

function getVal(node, tag) {
  return attr(child(node, `w:${tag}`), 'w:val');
}

function textFromNode(node) {
  if (node?.['#text'] !== undefined) return String(node['#text']);
  if (tagOf(node) === 'w:tab') return '\t';
  if (['w:br', 'w:cr'].includes(tagOf(node))) return '\n';
  return childrenOf(node).map(textFromNode).join('');
}

function paragraphText(block) {
  return block.runs?.length ? block.runs.map((run) => run.text || '').join('') : String(block.text ?? '');
}

function colorHex(value) {
  const hex = String(value ?? '').replace(/^#/, '').trim();
  return /^[0-9a-f]{6}$/i.test(hex) ? `#${hex.toUpperCase()}` : undefined;
}

function truthyFlag(properties, tag) {
  const node = child(properties, `w:${tag}`);
  return !!node && !/^(?:0|false|none|off)$/i.test(attr(node, 'w:val') ?? '');
}

function internalPart(target) {
  return target.startsWith('/') ? target.slice(1) : path.posix.normalize(path.posix.join('word', target));
}

async function readPart(zip, name) {
  const file = zip.file(name);
  return file ? xmlParser.parse(await file.async('string')) : [];
}

function writePart(zip, name, ast) {
  const xml = xmlBuilder.build(ast);
  zip.file(name, xml.startsWith('<?xml') ? xml : XML_DECLARATION + xml);
}

function readRelationships(ast, rootName = 'Relationships') {
  const root = ast.find((node) => Object.hasOwn(node, rootName));
  return new Map(childrenNamed(root, 'Relationship').map((node) => [attr(node, 'Id'), {
    target: attr(node, 'Target'), type: attr(node, 'Type'), mode: attr(node, 'TargetMode'),
  }]));
}

function mimeForPart(zipPath, types) {
  const ext = path.posix.extname(zipPath).slice(1).toLowerCase();
  const override = childrenNamed(types, 'Override').find((node) => attr(node, 'PartName') === `/${zipPath}`);
  const entry = childrenNamed(types, 'Default').find((node) => attr(node, 'Extension')?.toLowerCase() === ext);
  const declared = attr(override || entry, 'ContentType')?.toLowerCase();
  return IMAGE_MIME_ALIASES[declared] || (declared?.startsWith('image/') ? declared : IMAGE_MIMES[ext]);
}

async function readImages(zip, relsMap, types) {
  const images = new Map();
  await Promise.all([...relsMap.entries()].map(async ([rId, rel]) => {
    if (!rel.target || !rel.type?.endsWith('/image') || rel.mode === 'External') return;
    const zipPath = internalPart(rel.target);
    const mime = mimeForPart(zipPath, types);
    const file = zip.file(zipPath);
    if (file && mime?.startsWith('image/')) {
      images.set(rId, { rId, zipPath, dataUrl: `data:${mime};base64,${await file.async('base64')}` });
    }
  }));
  return images;
}

function numberingDefinitions(root) {
  const abstracts = new Map(childrenNamed(root, 'w:abstractNum').map((node) => [attr(node, 'w:abstractNumId'), node]));
  const numbers = new Map();
  for (const num of childrenNamed(root, 'w:num')) {
    const levels = new Map();
    const abstract = abstracts.get(getVal(num, 'abstractNumId'));
    for (const level of childrenNamed(abstract, 'w:lvl')) {
      levels.set(Number(attr(level, 'w:ilvl')), {
        format: getVal(level, 'numFmt'), start: Number(getVal(level, 'start') ?? 1),
      });
    }
    for (const override of childrenNamed(num, 'w:lvlOverride')) {
      const i = Number(attr(override, 'w:ilvl'));
      const level = child(override, 'w:lvl');
      levels.set(i, {
        format: getVal(level, 'numFmt') ?? levels.get(i)?.format,
        start: Number(getVal(override, 'startOverride') ?? getVal(level, 'start') ?? levels.get(i)?.start ?? 1),
      });
    }
    numbers.set(attr(num, 'w:numId'), levels);
  }
  return numbers;
}

function paragraphList(pPr, style, context) {
  const explicit = child(pPr, 'w:numPr');
  const styleProps = child(context.styles?.get(style), 'w:pPr');
  const inherited = child(styleProps, 'w:numPr');
  const number = explicit || inherited;
  const id = getVal(number, 'numId') ?? getVal(inherited, 'numId');
  if (id === '0') return {};
  const listLevel = Math.min(8, Math.max(0, Number(getVal(number, 'ilvl') ?? 0) || 0));
  const definition = context.numbering?.get(id)?.get(listLevel) ?? context.numbering?.get(id)?.get(0);
  const hinted = /^ListBullet/i.test(style) ? 'ul' : /^ListNumber/i.test(style) ? 'ol' : null;
  if (!number && !hinted) return {};
  const listType = definition?.format
    ? (['bullet', 'none'].includes(definition.format) ? 'ul' : 'ol')
    : hinted || 'ul';
  return {
    isList: true, listType, listLevel,
    ...(id ? { listId: id } : {}),
    ...(definition?.start && definition.start !== 1 ? { listStart: definition.start } : {}),
  };
}

function readImageRun(drawing, context) {
  const blip = descendant(drawing, 'asvg:svgBlip') || descendant(drawing, 'a:blip', 'v:imagedata');
  const id = attr(blip, 'r:embed') || attr(blip, 'r:id');
  const image = context.media.get(id);
  if (!image) return null;
  const extent = descendant(drawing, 'wp:extent') || descendant(drawing, 'a:ext');
  const width = Number(attr(extent, 'cx')) / PIXEL_EMUS;
  const height = Number(attr(extent, 'cy')) / PIXEL_EMUS;
  const description = descendant(drawing, 'wp:docPr');
  const alt = attr(description, 'descr') || attr(description, 'title') || '';
  return {
    ...image,
    ...(width > 0 ? { width } : {}),
    ...(height > 0 ? { height } : {}),
    ...(alt ? { alt } : {}),
  };
}

function parseRuns(node, context, href) {
  const out = [];
  for (const item of childrenOf(node)) {
    const tag = tagOf(item);
    if (tag === 'w:hyperlink') {
      const anchor = attr(item, 'w:anchor');
      const rel = context.rels.get(attr(item, 'r:id'));
      out.push(...parseRuns(item, context, rel?.target || (anchor ? `#${anchor}` : undefined)));
      continue;
    }
    if (tag !== 'w:r') {
      if (['w:ins', 'w:smartTag', 'w:sdt', 'w:sdtContent', 'w:customXml', 'w:fldSimple'].includes(tag)) {
        out.push(...parseRuns(item, context, href));
      }
      continue;
    }

    const properties = child(item, 'w:rPr');
    const font = child(properties, 'w:rFonts');
    const fontFamily = attr(font, 'w:ascii') || attr(font, 'w:hAnsi') || attr(font, 'w:eastAsia') || attr(font, 'w:cs');
    const color = colorHex(getVal(properties, 'color'));
    const highlight = HIGHLIGHTS[getVal(properties, 'highlight')];
    const shading = colorHex(attr(child(properties, 'w:shd'), 'w:fill'));
    const size = Number(getVal(properties, 'sz')) / 2;
    const style = getVal(properties, 'rStyle');
    const formatting = {
      ...(truthyFlag(properties, 'b') ? { bold: true } : {}),
      ...(truthyFlag(properties, 'i') ? { italic: true } : {}),
      ...(truthyFlag(properties, 'u') ? { underline: true } : {}),
      ...(truthyFlag(properties, 'strike') ? { strikeout: true } : {}),
      ...(fontFamily ? { fontFamily } : {}),
      ...(color ? { color } : {}),
      ...(highlight ? { highlight } : {}),
      ...(shading ? { shading } : {}),
      ...(size > 0 ? { size } : {}),
      ...(style ? { style } : {}),
      ...(href ? { href } : {}),
    };
    let text = '';
    const flush = () => {
      if (text) out.push({ text, ...formatting });
      text = '';
    };
    for (const part of childrenOf(item)) {
      const name = tagOf(part);
      if (['w:drawing', 'w:pict', 'mc:AlternateContent'].includes(name)) {
        const image = readImageRun(part, context);
        if (image) {
          flush();
          out.push({ kind: 'image', ...image, ...(href ? { href } : {}) });
        }
      } else if (name === 'w:br' && attr(part, 'w:type') === 'page') {
        flush();
        out.push({ kind: 'pageBreak' });
      } else if (['w:t', 'w:tab', 'w:br', 'w:cr'].includes(name)) {
        text += textFromNode(part);
      }
    }
    flush();
  }
  return out;
}

function paragraphWithRuns(block, runs) {
  return {
    ...block, runs, text: runs.map((run) => run.text || '').join(''),
    images: runs.filter((run) => run.kind === 'image').map(({ kind, ...image }) => image),
  };
}

function parseParagraphNode(pNode, id, context) {
  const pPr = child(pNode, 'w:pPr');
  const style = getVal(pPr, 'pStyle') || 'Normal';
  const jc = getVal(pPr, 'jc');
  const heading = /^(?:heading\s*|标题\s*)?([1-6])$/i.exec(style);
  const outline = getVal(pPr, 'outlineLvl') ?? getVal(child(context.styles?.get(style), 'w:pPr'), 'outlineLvl');
  const headingLevel = heading ? Number(heading[1]) : (/^[0-5]$/.test(outline) ? Number(outline) + 1 : null);
  const align = { center: 'center', right: 'right', end: 'right', both: 'alignment', distribute: 'alignment' }[jc] || 'left';
  const backgroundColor = colorHex(attr(child(pPr, 'w:shd'), 'w:fill'));
  const section = child(pPr, 'w:sectPr');
  return paragraphWithRuns({
    id, kind: 'paragraph', style, headingLevel, align, isList: false,
    ...paragraphList(pPr, style, context),
    ...(backgroundColor ? { backgroundColor } : {}),
    ...(section ? { section } : {}),
  }, parseRuns(pNode, context));
}

function splitPageBreaks(block) {
  if (!block.runs.some((run) => run.kind === 'pageBreak')) return [block];
  const blocks = [];
  let runs = [];
  for (const run of block.runs) {
    if (run.kind === 'pageBreak') {
      if (runs.length) blocks.push(paragraphWithRuns(block, runs));
      blocks.push({ kind: 'pageBreak' });
      runs = [];
    } else runs.push(run);
  }
  if (runs.length) blocks.push(paragraphWithRuns(block, runs));
  return blocks;
}

function parseTableNode(tblNode, id, context) {
  let merged = new Map();
  const rows = [];
  for (const tr of childrenNamed(tblNode, 'w:tr')) {
    const row = [];
    const next = new Map();
    let col = Number(getVal(child(tr, 'w:trPr'), 'gridBefore')) || 0;
    for (const tc of childrenNamed(tr, 'w:tc')) {
      const tcPr = child(tc, 'w:tcPr');
      const colspan = Math.max(1, Number(getVal(tcPr, 'gridSpan')) || 1);
      const vMerge = child(tcPr, 'w:vMerge');
      const origin = vMerge && getVal(tcPr, 'vMerge') !== 'restart' ? merged.get(col) : null;
      const paragraphs = childrenNamed(tc, 'w:p').flatMap((p) => splitPageBreaks(parseParagraphNode(p, undefined, context)));
      if (origin?.colspan === colspan) {
        origin.rowspan++;
        if (paragraphs.some((p) => p.text || p.images?.length || p.kind === 'pageBreak')) {
          origin.paragraphs.push(...paragraphs);
          origin.text = origin.paragraphs.map((p) => p.text || '').join('\n');
        }
        next.set(col, origin);
      } else {
        const backgroundColor = colorHex(attr(child(tcPr, 'w:shd'), 'w:fill'));
        const verticalAlign = getVal(tcPr, 'vAlign');
        const cell = {
          text: paragraphs.map((p) => p.text || '').join('\n'),
          colspan, rowspan: 1, paragraphs,
          align: paragraphs.find((p) => p.kind === 'paragraph')?.align || 'left',
          ...(verticalAlign ? { verticalAlign } : {}),
          ...(backgroundColor ? { backgroundColor } : {}),
        };
        if (vMerge) next.set(col, cell);
        row.push(cell);
      }
      col += colspan;
    }
    rows.push(row);
    merged = next;
  }
  return { id, kind: 'table', rows };
}

function imageDimensions(bytes, mime) {
  if (mime === 'image/png' && bytes.length >= 24 && bytes.subarray(1, 4).toString() === 'PNG') {
    return [bytes.readUInt32BE(16), bytes.readUInt32BE(20)];
  }
  if (mime === 'image/gif' && bytes.length >= 10) {
    return [bytes.readUInt16LE(6), bytes.readUInt16LE(8)];
  }
  if (mime === 'image/jpeg') {
    for (let i = 2; i + 9 <= bytes.length && bytes[i] === 0xff;) {
      const marker = bytes[i + 1];
      const length = bytes.readUInt16BE(i + 2);
      if ([0xc0, 0xc1, 0xc2, 0xc3, 0xc5, 0xc6, 0xc7, 0xc9, 0xca, 0xcb, 0xcd, 0xce, 0xcf].includes(marker)) {
        return [bytes.readUInt16BE(i + 7), bytes.readUInt16BE(i + 5)];
      }
      if (marker === 0xda || length < 2) break;
      i += length + 2;
    }
  }
  return [460, 260];
}

async function loadImage(run, baseDir) {
  const src = run.dataUrl || run.value || run.src || run.path;
  if (typeof src !== 'string' || !src) {
    throw studioError('STUDIO_BAD_REQUEST', 'A Word image requires a data URL or local path.');
  }
  const data = /^data:(image\/[^;,]+)(?:;[^;,=]+=[^;,]*)*(;base64)?,([\s\S]*)$/i.exec(src);
  let mime;
  let bytes;
  if (data) {
    mime = data[1].toLowerCase();
    mime = IMAGE_MIME_ALIASES[mime] || mime;
    bytes = data[2] ? Buffer.from(data[3], 'base64') : Buffer.from(decodeURIComponent(data[3]));
  } else {
    const filePath = src.startsWith('file:') ? fileURLToPath(src) : path.resolve(baseDir, src);
    mime = IMAGE_MIMES[path.extname(filePath).slice(1).toLowerCase()];
    if (mime) bytes = await fsp.readFile(filePath);
  }
  const ext = Object.keys(IMAGE_MIMES).find((key) => IMAGE_MIMES[key] === mime) ||
    /^image\/([a-z0-9-]+)(?:\+[a-z0-9-]+)?$/i.exec(mime)?.[1];
  if (!ext || !bytes?.length) throw studioError('STUDIO_BAD_REQUEST', 'Invalid or unsupported Word image.');
  return { mime, bytes, ext };
}

function paragraphRuns(block) {
  if (block.kind === 'image') return [block];
  const runs = block.runs?.length ? [...block.runs] : (block.text != null && block.text !== '' ? [{ text: block.text }] : []);
  if (!runs.some((run) => run.kind === 'image' || run.type === 'image')) {
    for (const image of block.images || []) runs.push({ ...image, kind: 'image' });
  }
  return runs;
}

function ensureContentType(root, part, type, isExtension = false) {
  const tag = isExtension ? 'Default' : 'Override';
  const key = isExtension ? 'Extension' : 'PartName';
  const value = isExtension ? part : `/${part}`;
  if (!childrenNamed(root, tag).some((node) => attr(node, key) === value)) {
    const entry = element(tag, [], { [key]: value, ContentType: type });
    const children = childrenOf(root);
    const order = isExtension ? children.findIndex((node) => tagOf(node) === 'Override') : -1;
    children.splice(order < 0 ? children.length : order, 0, entry);
  }
}

async function createPackageWriter(zip, options) {
  const [relsAst, typesAst] = await Promise.all([readPart(zip, RELS), readPart(zip, CONTENT_TYPES)]);
  const relsRoot = relsAst.find((node) => node.Relationships) || element('Relationships', [], { xmlns: RELS_NS });
  if (!relsAst.includes(relsRoot)) relsAst.push(relsRoot);
  const typesRoot = typesAst.find((node) => node.Types);
  const rels = readRelationships(relsAst);
  const media = await readImages(zip, rels, typesRoot);
  const mediaByContent = new Map([...media.values()].map((image) => [image.dataUrl, image.rId]));
  let nextId = 1;
  const relationship = (type, target, mode) => {
    const url = `${REL_TYPE}/${type}`;
    for (const [id, rel] of rels) {
      if (rel.type === url && rel.target === target && rel.mode === mode) return id;
    }
    while (rels.has(`rId${nextId}`)) nextId++;
    const id = `rId${nextId++}`;
    rels.set(id, { target, type: url, mode });
    childrenOf(relsRoot).push(element('Relationship', [], { Id: id, Type: url, Target: target, TargetMode: mode }));
    return id;
  };
  const numberingPart = internalPart([...rels.values()].find((rel) => rel.type?.endsWith('/numbering'))?.target || 'numbering.xml');
  const numberingAst = await readPart(zip, numberingPart);
  const numberingRoot = numberingAst.find((node) => node['w:numbering']) || element('w:numbering', [], { 'xmlns:w': WORD_NS });
  if (!numberingAst.includes(numberingRoot)) numberingAst.push(numberingRoot);
  const definitions = numberingDefinitions(numberingRoot);
  let nextNumberId = Math.max(0, ...[...definitions.keys()].map(Number).filter(Number.isFinite)) + 1;
  let nextAbstractId = Math.max(-1, ...childrenNamed(numberingRoot, 'w:abstractNum').map((item) => Number(attr(item, 'w:abstractNumId'))).filter(Number.isFinite)) + 1;
  const abstractByType = new Map();
  let numberingUsed = false;
  const getNumberId = (type, level, start, sourceId) => {
    numberingUsed = true;
    const existing = definitions.get(String(sourceId))?.get(level) ?? definitions.get(String(sourceId))?.get(0);
    if (existing?.format && (type === 'ul') === ['bullet', 'none'].includes(existing.format) &&
        (start == null || start === existing.start)) return String(sourceId);
    let abstractId = abstractByType.get(type);
    if (abstractId === undefined) {
      abstractId = nextAbstractId++;
      abstractByType.set(type, abstractId);
      const levels = Array.from({ length: 9 }, (_, i) => element('w:lvl', [
        wordValue('start', 1),
        wordValue('numFmt', type === 'ol' ? 'decimal' : 'bullet'),
        wordValue('lvlText', type === 'ol' ? `%${i + 1}.` : ['•', '◦', '▪'][i % 3]),
        wordValue('lvlJc', 'left'),
        element('w:pPr', [element('w:ind', [], { 'w:left': 720 + i * 360, 'w:hanging': 360 })]),
      ], { 'w:ilvl': i }));
      const children = childrenOf(numberingRoot);
      const index = children.findIndex((node) => ['w:num', 'w:numIdMacAtCleanup'].includes(tagOf(node)));
      children.splice(index < 0 ? children.length : index, 0, element('w:abstractNum', [
        wordValue('multiLevelType', 'multilevel'), ...levels,
      ], { 'w:abstractNumId': abstractId }));
    }
    const id = String(nextNumberId++);
    const definition = [wordValue('abstractNumId', abstractId)];
    if (start > 0 && start !== 1) {
      definition.push(element('w:lvlOverride', [wordValue('startOverride', start)], { 'w:ilvl': level }));
    }
    const numberingChildren = childrenOf(numberingRoot);
    const cleanup = numberingChildren.findIndex((node) => tagOf(node) === 'w:numIdMacAtCleanup');
    numberingChildren.splice(cleanup < 0 ? numberingChildren.length : cleanup, 0, element('w:num', definition, { 'w:numId': id }));
    return id;
  };

  const storeImage = ({ bytes, mime, ext }) => {
    const value = `data:${mime};base64,${bytes.toString('base64')}`;
    if (mediaByContent.has(value)) return mediaByContent.get(value);
    const target = `media/image-${sha256Hex(bytes)}.${ext}`;
    zip.file(`word/${target}`, bytes);
    ensureContentType(typesRoot, ext, mime, true);
    const id = relationship('image', target);
    mediaByContent.set(value, id);
    return id;
  };
  let nextDrawingId = 1;
  const buildImage = async (run) => {
    const image = await loadImage(run, options.imageBaseDir || process.cwd());
    const [naturalWidth, naturalHeight] = imageDimensions(image.bytes, image.mime);
    const scale = Math.min(1, 460 / (naturalWidth || 460));
    let width = Number(run.width);
    let height = Number(run.height);
    if (!(width > 0)) width = height > 0 ? height * naturalWidth / naturalHeight : naturalWidth * scale;
    if (!(height > 0)) height = width * naturalHeight / naturalWidth;
    const size = {
      cx: Math.max(1, Math.round((Number.isFinite(width) ? width : 460) * PIXEL_EMUS)),
      cy: Math.max(1, Math.round((Number.isFinite(height) ? height : 260) * PIXEL_EMUS)),
    };
    const imageId = storeImage(image);
    const id = nextDrawingId++;
    const description = { id, name: `Image ${id}`, descr: run.alt };
    let blip = element('a:blip', [], { 'r:embed': imageId });
    if (image.ext === 'svg') {
      // SVG uses a DrawingML extension with a raster fallback relationship.
      const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII=', 'base64');
      const fallback = storeImage({ bytes: png, mime: 'image/png', ext: 'png' });
      blip = element('a:blip', [element('a:extLst', [
        element('a:ext', [element('asvg:svgBlip', [], {
          'xmlns:asvg': 'http://schemas.microsoft.com/office/drawing/2016/SVG/main', 'r:embed': imageId,
        })], { uri: '{96DAC541-7B7A-43D3-8B79-37D633B846F1}' }),
      ])], { 'r:embed': fallback });
    }
    return element('w:drawing', [element('wp:inline', [
      element('wp:extent', [], size),
      element('wp:docPr', [], description),
      element('a:graphic', [element('a:graphicData', [element('pic:pic', [
        element('pic:nvPicPr', [element('pic:cNvPr', [], description), element('pic:cNvPicPr')]),
        element('pic:blipFill', [blip, element('a:stretch', [element('a:fillRect')])]),
        element('pic:spPr', [
          element('a:xfrm', [element('a:off', [], { x: 0, y: 0 }), element('a:ext', [], size)]),
          element('a:prstGeom', [element('a:avLst')], { prst: 'rect' }),
        ]),
      ])], { uri: DRAW_NS.pic })]),
    ])]);
  };

  return {
    rels, typesRoot, relationship, getNumberId, buildImage,
    save() {
      if (numberingUsed) {
        relationship('numbering', path.posix.relative('word', numberingPart));
        ensureContentType(typesRoot, numberingPart, `${TYPES}.numbering+xml`);
        writePart(zip, numberingPart, numberingAst);
      }
      writePart(zip, RELS, relsAst);
      writePart(zip, CONTENT_TYPES, typesAst);
    },
  };
}

function shadingNode(color) {
  return element('w:shd', [], { 'w:val': 'clear', 'w:color': 'auto', 'w:fill': color.slice(1) });
}

async function buildRun(run, headingLevel, writer) {
  const properties = [];
  const family = run.fontFamily || run.font;
  if (run.style) properties.push(wordValue('rStyle', run.style));
  if (family) properties.push(element('w:rFonts', [], { 'w:ascii': family, 'w:hAnsi': family, 'w:eastAsia': family, 'w:cs': family }));
  if (run.bold) properties.push(element('w:b'));
  if (run.italic) properties.push(element('w:i'));
  if (run.strikeout) properties.push(element('w:strike'));
  const color = colorHex(run.color);
  if (color) properties.push(wordValue('color', color.slice(1)));
  const headingSizes = [44, 34, 28, 24, 22, 20];
  const halfPts = run.size > 0 ? Math.round(Number(run.size) * 2) : headingSizes[headingLevel - 1];
  if (halfPts) properties.push(wordValue('sz', halfPts), wordValue('szCs', halfPts));
  const highlight = HIGHLIGHTS[run.highlight] ? run.highlight : Object.keys(HIGHLIGHTS).find((key) => HIGHLIGHTS[key] === colorHex(run.highlight));
  if (highlight) properties.push(wordValue('highlight', highlight));
  if (run.underline) properties.push(wordValue('u', 'single'));
  const shading = colorHex(run.shading || run.backgroundColor || (!highlight && run.highlight));
  if (shading) properties.push(shadingNode(shading));
  const content = properties.length ? [element('w:rPr', properties)] : [];
  if (run.kind === 'image' || run.type === 'image') content.push(await writer.buildImage(run));
  else if (run.kind === 'pageBreak') content.push(element('w:br', [], { 'w:type': 'page' }));
  else {
    for (const part of String(run.text ?? '').split(/(\r\n?|\n|\t)/)) {
      if (part === '\t') content.push(element('w:tab'));
      else if (/^[\r\n]+$/.test(part)) content.push(element('w:br'));
      else if (part) content.push(element('w:t', [{ '#text': part }], { 'xml:space': 'preserve' }));
    }
  }
  const node = element('w:r', content);
  const href = run.href || run.hyperlink || run.url;
  if (typeof href !== 'string' || !href) return node;
  return element('w:hyperlink', [node], href.startsWith('#')
    ? { 'w:anchor': href.slice(1) }
    : { 'r:id': writer.relationship('hyperlink', href, 'External') });
}

function listNumber(block, list, writer) {
  const type = block.listType === 'ol' ? 'ol' : 'ul';
  const level = Math.min(8, Math.max(0, Math.floor(Number(block.listLevel)) || 0));
  const start = Number(block.listStart) || undefined;
  const sourceId = block.listId ?? block.numId;
  const key = `${type}:${sourceId ?? ''}`;
  const previous = list.get(key);
  const keepPrevious = previous && (start == null ||
    (sourceId != null ? previous.start === start : start === 1 && level > previous.level));
  const id = keepPrevious ? previous.id : writer.getNumberId(type, level, start, sourceId);
  list.set(key, { id, level, start: keepPrevious ? previous.start ?? start : start });
  return element('w:numPr', [wordValue('ilvl', level), wordValue('numId', id)]);
}

async function buildParagraph(block, writer, list) {
  if (block.kind === 'pageBreak') {
    return element('w:p', [await buildRun(block, null, writer)]);
  }
  const properties = [];
  const style = block.headingLevel >= 1 && block.headingLevel <= 6 ? `Heading${block.headingLevel}` : block.style;
  if (style && style !== 'Normal') properties.push(wordValue('pStyle', style));
  if (block.isList || block.listType) properties.push(listNumber(block, list, writer));
  else list.clear();
  const backgroundColor = colorHex(block.backgroundColor);
  if (backgroundColor) properties.push(shadingNode(backgroundColor));
  const jc = { center: 'center', right: 'right', alignment: 'both', justify: 'both' }[block.align];
  if (jc) properties.push(wordValue('jc', jc));
  if (block.section) properties.push(block.section);
  const nodes = properties.length ? [element('w:pPr', properties)] : [];
  for (const run of paragraphRuns(block)) nodes.push(await buildRun(run, block.headingLevel, writer));
  return element('w:p', nodes);
}

function tableCell(value) {
  return typeof value === 'object' && value !== null ? value : { text: String(value ?? '') };
}

async function buildTable(block, writer) {
  const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side, i) =>
    element(`w:${side}`, [], { 'w:val': 'single', 'w:sz': i < 4 ? 6 : 4, 'w:space': 0, 'w:color': i < 4 ? 'CBD5E1' : 'E2E8F0' }));
  const properties = element('w:tblPr', [
    element('w:tblW', [], { 'w:w': 5000, 'w:type': 'pct' }),
    element('w:tblBorders', borders),
  ]);
  let active = new Map();
  let gridSize = 0;
  const tableRows = [];
  for (const [r, cells] of (block.rows || []).entries()) {
    const row = [];
    const next = new Map();
    let col = 0;
    let cellIndex = 0;
    const finalColumn = Math.max(-1, ...active.keys());
    while (cellIndex < cells.length || col <= finalColumn) {
      const continued = active.get(col);
      const cell = continued?.cell || tableCell(cells[cellIndex++]);
      const span = Math.max(1, Math.floor(Number(cell.colspan)) || 1);
      const rowspan = Math.min(block.rows.length - r, Math.max(1, Math.floor(Number(cell.rowspan)) || 1));
      const props = [];
      if (span > 1) props.push(wordValue('gridSpan', span));
      if (continued) {
        props.push(element('w:vMerge'));
        if (continued.remaining > 1) next.set(col, { cell, remaining: continued.remaining - 1 });
      } else if (rowspan > 1) {
        props.push(wordValue('vMerge', 'restart'));
        next.set(col, { cell, remaining: rowspan - 1 });
      }
      const bg = colorHex(cell.backgroundColor) || (r === 0 && !cell.paragraphs ? '#F1F5F9' : undefined);
      if (bg) props.push(shadingNode(bg));
      const vertical = cell.verticalAlign || cell.valign;
      if (['top', 'center', 'middle', 'bottom'].includes(vertical)) props.push(wordValue('vAlign', vertical === 'middle' ? 'center' : vertical));
      const align = cell.align || cell.horizontalAlign;
      const paragraphs = continued ? [{}] : cell.paragraphs?.length ? cell.paragraphs :
        String(cell.text ?? '').split('\n').map((text) => ({
          text, runs: cell.runs || [{ text, ...(r === 0 ? { bold: true } : {}) }],
        }));
      const list = new Map();
      const nodes = props.length ? [element('w:tcPr', props)] : [];
      for (const paragraph of paragraphs) {
        nodes.push(await buildParagraph({ ...paragraph, align: paragraph.align || align }, writer, list));
      }
      row.push(element('w:tc', nodes));
      col += span;
    }
    gridSize = Math.max(gridSize, col);
    active = next;
    if (row.length) tableRows.push(element('w:tr', row));
  }
  if (!tableRows.length) return element('w:p');
  const grid = element('w:tblGrid', Array.from({ length: gridSize }, () =>
    element('w:gridCol', [], { 'w:w': Math.round(9000 / gridSize) })));
  return element('w:tbl', [properties, grid, ...tableRows]);
}

function toCanvasRun(run, paragraph) {
  const image = run.kind === 'image' || run.type === 'image';
  const value = image ? {
    type: 'image', value: run.dataUrl || run.value || run.src || run.path,
    width: run.width || 460, height: run.height || 260,
    ...(run.alt ? { extension: { wordImageAlt: run.alt } } : {}),
  } : {
    value: String(run.text ?? ''),
    size: run.size ? Math.round(run.size * 1.33) : paragraph.headingLevel ? [26, 22, 18, 16, 15, 14][paragraph.headingLevel - 1] : 15,
    ...(run.bold || paragraph.headingLevel ? { bold: true } : {}),
    ...(run.italic ? { italic: true } : {}),
    ...(run.underline ? { underline: true } : {}),
    ...(run.strikeout ? { strikeout: true } : {}),
    ...(run.color ? { color: run.color } : {}),
    ...(run.fontFamily || run.font ? { font: run.fontFamily || run.font } : {}),
    ...(run.highlight || run.shading ? { highlight: run.highlight || run.shading } : {}),
    ...(run.style || run.shading || String(run.text ?? '').includes('\n') ? { extension: {
      wordRunStyle: run.style, wordShading: run.shading, wordSoftBreak: String(run.text ?? '').includes('\n'),
    } } : {}),
    ...(paragraph.align && paragraph.align !== 'left' ? { rowFlex: paragraph.align } : {}),
  };
  const href = run.href || run.hyperlink || run.url;
  return href ? { type: 'hyperlink', value: '', url: href, valueList: [value], rowFlex: value.rowFlex } : value;
}

function canvasElements(blocks) {
  const elements = [];
  let list;
  for (const [index, block] of blocks.entries()) {
    if (block.kind === 'table') {
      list = null;
      elements.push({
        type: 'table', value: '',
        trList: (block.rows || []).map((row) => ({
          tdList: row.map((value) => {
            const cell = tableCell(value);
            return {
              colspan: cell.colspan || 1, rowspan: cell.rowspan || 1,
              ...(cell.backgroundColor ? { backgroundColor: cell.backgroundColor } : {}),
              ...(cell.verticalAlign ? { verticalAlign: cell.verticalAlign === 'center' ? 'middle' : cell.verticalAlign } : {}),
              value: canvasElements(cell.paragraphs?.length ? cell.paragraphs : [{ text: cell.text, align: cell.align }]),
            };
          }),
        })),
      });
      elements.push({ value: '\n' });
      continue;
    }
    if (block.kind === 'pageBreak') {
      list = null;
      elements.push({ type: 'pageBreak', value: '\n' });
      continue;
    }
    const metadata = {
      ...(block.style && block.style !== 'Normal' ? { wordParagraphStyle: block.style } : {}),
      ...(block.backgroundColor ? { wordParagraphShade: block.backgroundColor } : {}),
      ...(block.section ? { wordSection: block.section } : {}),
    };
    const runs = paragraphRuns(block).map((run) => toCanvasRun(run, block));
    if (!runs.length) runs.push({ value: '', extension: { wordEmptyParagraph: true } });
    if (block.isList || block.listType) {
      const listType = block.listType || 'ul';
      const listItem = {
        ...metadata, wordListId: block.listId, wordListLevel: block.listLevel, wordListStart: block.listStart,
      };
      const key = `${listType}:${block.listId ?? ''}`;
      if (list?.key === key) {
        list.element.valueList.push({ value: '\n', extension: listItem }, ...runs);
      } else {
        const item = {
          type: 'list', listType, listStyle: listType === 'ol' ? 'decimal' : 'disc',
          value: '', valueList: runs, extension: listItem, rowFlex: block.align || 'left',
        };
        elements.push(item);
        list = { key, element: item };
      }
    } else {
      if (list) list = null;
      const level = TITLE_LEVELS[block.headingLevel - 1];
      if (level) {
        elements.push({ type: 'title', level, value: '', rowFlex: block.align || 'left', valueList: runs, extension: metadata });
      } else {
        if (Object.keys(metadata).length) runs[0].extension = { ...runs[0].extension, ...metadata };
        elements.push(...runs);
      }
      if (index < blocks.length - 1) elements.push({ value: '\n' });
    }
  }
  return elements.length ? elements : [{ value: '' }];
}

export function blocksToCanvasEditorData(blocks, headerText = '', footerText = '') {
  return {
    header: headerText ? [{ value: headerText, size: 12, color: '#64748B' }] : [],
    main: canvasElements(blocks),
    footer: footerText ? [{ value: footerText, size: 12, color: '#64748B' }] : [],
  };
}

function fromCanvasRun(el, text = String(el.value ?? '')) {
  if (el.type === 'image') return [{ kind: 'image', dataUrl: el.value, width: el.width, height: el.height, alt: el.extension?.wordImageAlt }];
  if (el.type === 'hyperlink') return (el.valueList || [{ value: text }]).flatMap((run) =>
    fromCanvasRun(run).map((item) => ({ ...item, href: el.url })));
  if (el.type === 'latex') return [{ text: `$${text}$`, italic: true }];
  if (!text) return [];
  return [{
    text,
    ...(el.bold ? { bold: true } : {}),
    ...(el.italic ? { italic: true } : {}),
    ...(el.underline ? { underline: true } : {}),
    ...(el.strikeout ? { strikeout: true } : {}),
    ...(el.color ? { color: el.color } : {}),
    ...(el.font ? { fontFamily: el.font } : {}),
    ...(el.size ? { size: Math.round(Number(el.size) * 1.5) / 2 } : {}),
    ...(el.highlight && el.highlight !== el.extension?.wordShading ? { highlight: el.highlight } : {}),
    ...(el.extension?.wordShading ? { shading: el.extension.wordShading } : {}),
    ...(el.extension?.wordRunStyle ? { style: el.extension.wordRunStyle } : {}),
  }];
}

function canvasParagraphProperties(extension) {
  const { wordParagraphStyle, wordParagraphShade, wordSection } = extension || {};
  return {
    ...(wordParagraphStyle ? { style: wordParagraphStyle } : {}),
    ...(wordParagraphShade ? { backgroundColor: wordParagraphShade } : {}),
    ...(wordSection ? { section: wordSection } : {}),
  };
}

export function canvasEditorDataToBlocks(editorData) {
  const blocks = [];
  let runs = [];
  let props = {};
  let align = 'left';
  const id = (kind = 'p') => `${kind}-${blocks.length + 1}`;
  const emit = (content, attributes = {}) => blocks.push(paragraphWithRuns({
    id: id(), kind: 'paragraph', style: 'Normal', headingLevel: null, align, ...attributes,
  }, content));
  const flush = () => {
    if (runs.length || Object.keys(props).length) emit(runs, props);
    runs = [];
    props = {};
    align = 'left';
  };

  for (const el of editorData?.main || []) {
    if (!el) continue;
    if (el.type === 'title') {
      flush();
      const headingLevel = TITLE_LEVELS.includes(el.level) ? TITLE_LEVELS.indexOf(el.level) + 1 : 2;
      emit((el.valueList || [el]).flatMap((run) => fromCanvasRun(run)), {
        ...canvasParagraphProperties(el.extension),
        headingLevel, style: `Heading${headingLevel}`, align: el.rowFlex || 'left',
      });
    } else if (el.type === 'list') {
      flush();
      let item = [];
      let meta = el.extension || {};
      const emitItem = () => {
        emit(item, {
          style: 'ListParagraph', ...canvasParagraphProperties(meta), align: el.rowFlex || 'left',
          isList: true, listType: el.listType === 'ol' ? 'ol' : 'ul',
          listLevel: meta.wordListLevel ?? el.listLevel ?? 0,
          ...(meta.wordListId ? { listId: meta.wordListId } : {}),
          ...(meta.wordListStart ? { listStart: meta.wordListStart } : {}),
        });
        item = [];
      };
      for (const run of el.valueList || [el]) {
        if (run.type || run.extension?.wordSoftBreak) {
          item.push(...fromCanvasRun(run));
          continue;
        }
        const lines = String(run.value ?? '').split('\n');
        for (const [i, line] of lines.entries()) {
          if (i) {
            emitItem();
            meta = run.extension || el.extension || {};
          }
          if (line) item.push(...fromCanvasRun(run, line));
        }
      }
      if (item.length || !(el.valueList || []).length) emitItem();
    } else if (el.type === 'table') {
      flush();
      const rows = (el.trList || []).map((tr) => (tr.tdList || []).map((td) => {
        const paragraphs = canvasEditorDataToBlocks({ main: td.value });
        return {
          colspan: td.colspan || 1, rowspan: td.rowspan || 1,
          ...(td.backgroundColor ? { backgroundColor: td.backgroundColor } : {}),
          ...(td.verticalAlign ? { verticalAlign: td.verticalAlign === 'middle' ? 'center' : td.verticalAlign } : {}),
          align: paragraphs.find((p) => p.kind === 'paragraph')?.align || 'left',
          text: paragraphs.map((p) => p.text || '').join('\n'),
          paragraphs,
        };
      }));
      blocks.push({ id: id('tbl'), kind: 'table', rows });
    } else if (el.type === 'pageBreak' || el.type === 'separator') {
      flush();
      if (el.type === 'pageBreak') blocks.push({ id: id('pb'), kind: 'pageBreak' });
    } else if (!el.type || ['text', 'image', 'hyperlink', 'latex'].includes(el.type)) {
      if (el.rowFlex) align = el.rowFlex;
      Object.assign(props, canvasParagraphProperties(el.extension));
      if (el.extension?.wordEmptyParagraph) props.text = '';
      if (['image', 'hyperlink', 'latex'].includes(el.type) || el.extension?.wordSoftBreak) {
        runs.push(...fromCanvasRun(el));
      } else {
        for (const [i, line] of String(el.value ?? '').split('\n').entries()) {
          if (i) flush();
          if (line) {
            if (el.rowFlex) align = el.rowFlex;
            runs.push(...fromCanvasRun(el, line));
          }
        }
      }
    }
  }
  flush();
  return blocks;
}

async function readHeaderFooter(zip, rels, kind) {
  const related = [...rels.values()].filter((rel) => rel.target && rel.type?.endsWith(`/${kind}`) && rel.mode !== 'External')
    .map((rel) => internalPart(rel.target));
  const conventional = Object.keys(zip.files).filter((name) => new RegExp(`^word/${kind}\\d*\\.xml$`, 'i').test(name));
  const files = [...new Set([...related, ...conventional])];
  for (const name of files) {
    const ast = await readPart(zip, name);
    const root = ast.find((node) => tagOf(node) === (kind === 'header' ? 'w:hdr' : 'w:ftr'));
    const text = childrenOf(root).filter(tagOf).map(textFromNode).join('\n').trim();
    if (text) return text;
  }
  return '';
}

export async function readDocx(filePath) {
  const canon = canonicalizePath(filePath);
  const rawBytes = await fsp.readFile(canon);
  const revision = makeRevision('docx', rawBytes);
  const zip = await JSZip.loadAsync(rawBytes);
  const [ast, relsAst, typesAst, stylesAst] = await Promise.all([
    readPart(zip, DOCUMENT), readPart(zip, RELS), readPart(zip, CONTENT_TYPES), readPart(zip, 'word/styles.xml'),
  ]);
  const body = child(ast.find((node) => node['w:document']), 'w:body');
  if (!body) throw new Error(`Invalid .docx archive (missing word/document.xml body): ${canon}`);
  const rels = readRelationships(relsAst);
  const numberingPart = internalPart([...rels.values()].find((rel) => rel.type?.endsWith('/numbering'))?.target || 'numbering.xml');
  const [media, numberingAst, headerText, footerText] = await Promise.all([
    readImages(zip, rels, typesAst.find((node) => node.Types)),
    readPart(zip, numberingPart),
    readHeaderFooter(zip, rels, 'header'),
    readHeaderFooter(zip, rels, 'footer'),
  ]);
  const styles = new Map(childrenNamed(stylesAst.find((node) => node['w:styles']), 'w:style').map((node) => [attr(node, 'w:styleId'), node]));
  const numbering = numberingDefinitions(numberingAst.find((node) => node['w:numbering']));
  const context = { media, rels, numbering, styles };
  const blocks = [];
  const collect = (node) => {
    for (const item of childrenOf(node)) {
      if (tagOf(item) === 'w:p') {
        for (const block of splitPageBreaks(parseParagraphNode(item, undefined, context))) {
          blocks.push({ ...block, id: `${block.kind === 'pageBreak' ? 'pb' : 'p'}-${blocks.length + 1}` });
        }
      } else if (tagOf(item) === 'w:tbl') {
        blocks.push(parseTableNode(item, `tbl-${blocks.length + 1}`, context));
      } else if (['w:sdt', 'w:sdtContent', 'w:customXml'].includes(tagOf(item))) collect(item);
    }
  };
  collect(body);
  return {
    filePath: canon, revision, rawBytes, headerText, footerText, blocks,
    outline: blocks.filter((b) => b.kind === 'paragraph' && b.headingLevel).map((b) => ({ id: b.id, level: b.headingLevel, text: b.text })),
    canvasData: blocksToCanvasEditorData(blocks, headerText, footerText),
    preview: formatDocxPreview(blocks, headerText, footerText),
  };
}

async function updateHeaderFooter(zip, body, writer, kind, value) {
  if (value === undefined) return;
  const rootTag = kind === 'header' ? 'w:hdr' : 'w:ftr';
  const related = [...writer.rels.values()].filter((rel) => rel.type?.endsWith(`/${kind}`) && rel.target && rel.mode !== 'External')
    .map((rel) => internalPart(rel.target));
  const files = [...new Set([...related, ...Object.keys(zip.files).filter((name) => new RegExp(`^word/${kind}\\d*\\.xml$`, 'i').test(name))])];
  if (!files.length) files.push(`word/${kind}1.xml`);
  const replacement = await buildRun({ text: String(value ?? ''), color: '#64748B', size: 9 }, null, writer);
  for (const part of files) {
    const ast = await readPart(zip, part);
    let root = ast.find((node) => Object.hasOwn(node, rootTag));
    if (!root) {
      root = element(rootTag, [], { 'xmlns:w': WORD_NS });
      ast.push(root);
    }
    let inserted = false;
    const replaceText = (node) => {
      const tag = tagOf(node);
      if (['w:drawing', 'w:pict', 'w:fldSimple', 'mc:AlternateContent'].includes(tag)) return;
      if (tag === 'w:r') {
        const content = childrenOf(node);
        const first = content.findIndex((item) => ['w:t', 'w:tab', 'w:br', 'w:cr'].includes(tagOf(item)));
        if (first < 0) return;
        const next = content.filter((item) => !['w:t', 'w:tab', 'w:br', 'w:cr'].includes(tagOf(item)));
        if (!inserted) {
          next.splice(first, 0, ...childrenOf(replacement).filter((item) => tagOf(item) !== 'w:rPr'));
          inserted = true;
        }
        node['w:r'] = next;
        return;
      }
      childrenOf(node).forEach(replaceText);
    };
    replaceText(root);
    if (!inserted) childrenOf(root).push(element('w:p', [replacement]));
    writePart(zip, part, ast);
    ensureContentType(writer.typesRoot, part, `${TYPES}.${kind}+xml`);
  }

  let section = child(body, 'w:sectPr');
  if (!section) {
    section = element('w:sectPr');
    childrenOf(body).push(section);
  }
  const refTag = `w:${kind}Reference`;
  if (!childrenNamed(section, refTag).length) {
    const relation = [...writer.rels.entries()].find(([, rel]) =>
      rel.type?.endsWith(`/${kind}`) && rel.target && internalPart(rel.target) === files[0])?.[0];
    const id = relation || writer.relationship(kind, path.posix.relative('word', files[0]));
    const sectionChildren = childrenOf(section);
    const first = sectionChildren.findIndex((item) => !['w:headerReference', ...(kind === 'footer' ? ['w:footerReference'] : [])].includes(tagOf(item)));
    sectionChildren.splice(first < 0 ? sectionChildren.length : first, 0,
      element(refTag, [], { 'w:type': 'default', 'r:id': id }));
  }
}

async function writeDocxArchive(zip, blocks, options) {
  const ast = await readPart(zip, DOCUMENT);
  const root = ast.find((node) => node['w:document']);
  const body = child(root, 'w:body');
  if (!body) return null;
  root[':@'] ??= {};
  for (const [prefix, uri] of Object.entries({ ...DRAW_NS, r: REL_TYPE })) root[':@'][`@_xmlns:${prefix}`] ??= uri;
  const writer = await createPackageWriter(zip, options);
  const section = childrenNamed(body, 'w:sectPr');
  const nodes = [];
  const list = new Map();
  for (const block of blocks) {
    if (block.kind === 'table') {
      list.clear();
      nodes.push(await buildTable(block, writer));
    } else {
      nodes.push(await buildParagraph(block, writer, list));
    }
  }
  body['w:body'] = [...(nodes.length ? nodes : [element('w:p')]), ...section];
  await updateHeaderFooter(zip, body, writer, 'header', options.headerText);
  await updateHeaderFooter(zip, body, writer, 'footer', options.footerText);
  writer.save();
  writePart(zip, DOCUMENT, ast);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

export async function writeDocxBlocks(filePath, blocks, options = {}) {
  const canon = canonicalizePath(filePath);
  const settings = { imageBaseDir: path.dirname(canon), ...options };
  const original = await fsp.readFile(canon).catch((error) => {
    if (error.code !== 'ENOENT') throw error;
    return null;
  });
  const bytes = (original && await writeDocxArchive(await JSZip.loadAsync(original), blocks, settings)) ||
    await generateFreshDocxBuffer(blocks, settings);
  await writeFileAtomic(canon, bytes);
  return { bytes, revision: makeRevision('docx', bytes) };
}

export async function generateFreshDocxBuffer(blocks, options = {}) {
  const template = new Document({
    title: options.title,
    styles: {
      paragraphStyles: [{ id: 'CodeBlock', name: 'Code Block', basedOn: 'Normal', run: { font: 'Consolas', size: 20 } }],
      characterStyles: [{ id: 'CodeChar', name: 'Inline Code', run: { font: 'Consolas', size: 20 } }],
    },
    sections: [{
      properties: { page: { size: { width: 11906, height: 16838 } } },
      children: [new Paragraph('')],
    }],
  });
  return writeDocxArchive(await JSZip.loadAsync(await Packer.toBuffer(template)), blocks, options);
}

function findReplaceParagraph(block, pattern, replacement) {
  const runs = paragraphRuns(block).map((run) => ({ ...run }));
  const matches = [...runs.map((run) => run.text || '').join('').matchAll(pattern)];
  if (!matches.length) return block;
  for (const match of matches.reverse()) {
    const start = match.index;
    const end = start + match[0].length;
    let cursor = 0;
    let inserted = false;
    for (const run of runs) {
      const text = String(run.text ?? '');
      const next = cursor + text.length;
      if (next > start && cursor < end && text) {
        run.text = text.slice(0, Math.max(0, start - cursor)) + (inserted ? '' : replacement) + text.slice(Math.max(0, end - cursor));
        inserted = true;
      }
      cursor = next;
    }
  }
  return paragraphWithRuns(block, runs.filter((run) => run.text || run.kind === 'image' || run.type === 'image'));
}

function findReplaceBlocks(blocks, { find, replace = '', matchCase = false }) {
  if (typeof find !== 'string' || !find) throw studioError('STUDIO_BAD_REQUEST', 'Find/replace requires nonempty find text.');
  const pattern = new RegExp(find.replace(/[.*+?^$(){}|[\]\\]/g, '\\$&'), matchCase ? 'gu' : 'giu');
  return blocks.map((block) => {
    if (block.kind === 'pageBreak') return block;
    if (block.kind !== 'table') return findReplaceParagraph(block, pattern, String(replace));
    const rows = block.rows.map((row) => row.map((value) => {
      const cell = tableCell(value);
      if (!cell.paragraphs?.length) return findReplaceParagraph(cell, pattern, String(replace));
      const paragraphs = findReplaceBlocks(cell.paragraphs, { find, replace, matchCase });
      return { ...cell, paragraphs, text: paragraphs.map(paragraphText).join('\n') };
    }));
    return { ...block, rows };
  });
}

export async function applyAiDocxEdits({
  filePath,
  baseRevision,
  createIfMissing = false,
  headerText,
  footerText,
  targetHeading,
  findReplace,
  operations = [],
  replaceAllBlocks = null,
}) {
  const canon = canonicalizePath(filePath);
  const current = await readDocx(canon).catch((error) => {
    if (error.code !== 'ENOENT') throw error;
    if (!createIfMissing) {
      throw new Error(`Word document does not exist: ${canon} (pass createIfMissing: true to create it)`);
    }
    return null;
  });
  if (current && baseRevision && baseRevision !== current.revision) {
    throw new Error(`Revision conflict on ${path.basename(canon)}: expected ${baseRevision}, got ${current.revision}`);
  }

  let blocks = current?.blocks.slice() || [];
  let seq = blocks.length + 1;
  const normalize = (item) => normalizeInputBlock(item, seq++);
  const heading = (text) => String(text ?? '').trim().replace(/\s+/g, ' ').toLowerCase();
  if (Array.isArray(replaceAllBlocks)) {
    blocks = replaceAllBlocks.map(normalize);
  } else {
    for (const op of operations) {
      const action = op.action || 'append';
      if (action === 'findReplace') {
        blocks = findReplaceBlocks(blocks, op);
        continue;
      }
      const items = Array.isArray(op.blocks) ? op.blocks : [op];
      if (action === 'append') {
        blocks.push(...items.map(normalize));
        continue;
      }
      const headingAction = action === 'replaceSection' || action === 'insertAfterHeading';
      const title = headingAction ? op.targetHeading ?? targetHeading : undefined;
      const index = title
        ? blocks.findIndex((b) => b.headingLevel && heading(b.text) === heading(title))
        : blocks.findIndex((b) => b.id === op.targetId);
      if (index < 0) {
        throw studioError('STUDIO_BAD_REQUEST',
          `Target ${headingAction ? 'heading' : 'block ID'} "${title ?? op.targetId}" not found in ${path.basename(canon)}`);
      }
      if (action === 'replaceSection') {
        const level = blocks[index].headingLevel;
        if (!level) throw studioError('STUDIO_BAD_REQUEST', 'A section replacement must target a heading.');
        const boundary = blocks.findIndex((block, i) => i > index && block.headingLevel && block.headingLevel <= level);
        blocks.splice(index + 1, (boundary < 0 ? blocks.length : boundary) - index - 1, ...items.map(normalize));
      } else if (action === 'delete') blocks.splice(index, 1);
      else if (action === 'replace') blocks.splice(index, 1, ...items.map(normalize));
      else if (action === 'insertAfter' || action === 'insertAfterHeading') blocks.splice(index + 1, 0, ...items.map(normalize));
      else if (action === 'insertBefore') blocks.splice(index, 0, ...items.map(normalize));
    }
  }
  const replacements = Array.isArray(findReplace) ? findReplace : findReplace === undefined ? [] : [findReplace];
  for (const replacement of replacements) blocks = findReplaceBlocks(blocks, replacement ?? {});
  await writeDocxBlocks(canon, blocks, { headerText, footerText });
  const afterRead = await readDocx(canon);
  return {
    filePath: canon,
    baseRevision: current?.revision || 'rev1:docx:0:new',
    revision: afterRead.revision,
    beforeBytes: current?.rawBytes || Buffer.alloc(0),
    afterBytes: afterRead.rawBytes,
    beforePreview: current?.preview || '(new Word document)',
    afterPreview: afterRead.preview,
    blocks: afterRead.blocks,
    canvasData: afterRead.canvasData,
  };
}

function normalizeInputBlock(block, seq) {
  if (block.kind === 'table' || Array.isArray(block.rows)) {
    return { id: block.id || `tbl-${seq}`, kind: 'table', rows: (block.rows || []).map((row) => row.map(tableCell)) };
  }
  if (block.kind === 'image' || block.type === 'image') {
    return { ...block, id: block.id || `p-${seq}`, kind: 'image' };
  }
  if (block.kind === 'pageBreak') return { id: block.id || `pb-${seq}`, kind: 'pageBreak' };
  const { images, listType, listLevel, listId, listStart, isList, backgroundColor } = block;
  return {
    id: block.id || `p-${seq}`, kind: 'paragraph', headingLevel: block.headingLevel || null,
    style: block.headingLevel ? `Heading${block.headingLevel}` : block.style || 'Normal',
    align: block.align || 'left', text: String(block.text ?? ''),
    ...(Array.isArray(block.runs) ? { runs: block.runs } : {}),
    images, listType, listLevel, listId, listStart, isList, backgroundColor,
  };
}

export function formatDocxPreview(blocks, headerText = '', footerText = '') {
  const out = [];
  if (headerText) out.push(`*[Header: ${headerText}]*\n`);
  for (const block of blocks) {
    if (block.kind === 'paragraph') {
      const indent = '  '.repeat(Math.min(8, Math.max(0, Number(block.listLevel) || 0)));
      const prefix = block.headingLevel ? '#'.repeat(block.headingLevel) + ' ' :
        block.isList ? indent + (block.listType === 'ol' ? '1. ' : '- ') : '';
      const text = paragraphText(block);
      const images = block.images?.map((image) => `[Image${image.alt ? ': ' + image.alt : ''}]`).join(' ');
      out.push(`<!-- ${block.id} --> ${prefix}${[text, images].filter(Boolean).join(' ')}`);
    } else if (block.kind === 'table') {
      out.push(`<!-- ${block.id} (table) -->`);
      (block.rows || []).forEach((row, i) => {
        out.push('| ' + row.map((cell) => String(cell.text ?? '').replace(/\|/g, '\\|').replace(/\n/g, ' ')).join(' | ') + ' |');
        if (!i) out.push('| ' + row.map(() => '---').join(' | ') + ' |');
      });
    } else if (block.kind === 'pageBreak') out.push(`<!-- ${block.id} (page break) -->`);
    out.push('');
  }
  if (footerText) out.push(`*[Footer: ${footerText}]*`);
  return out.join('\n');
}
