import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import JSZip from 'jszip';
import { XMLParser, XMLBuilder } from 'fast-xml-parser';
import PptxGenPkg from 'pptxgenjs';
import { writeFileAtomic, makeRevision, canonicalizePath } from './live-hub.mjs';

const PptxGenJS = PptxGenPkg?.default || PptxGenPkg;

// Standard 16:9 stage in pixels: 960 x 540 (10 in x 5.625 in @ 96 dpi; 1 inch = 914400 EMUs => 1 px = 9525 EMUs)
const STAGE_W_16_9 = 960;
const STAGE_H_16_9 = 540;
const STAGE_W_4_3 = 960;
const STAGE_H_4_3 = 720;

const xmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  removeNSPrefix: true,
  parseTagValue: false,
  trimValues: false,
  // Keep text fields and hard line breaks in their original position among runs.
  updateTag: (tag) => tag === 'br' || tag === 'fld' ? 'r' : tag,
});

function asArray(v) {
  if (v === undefined || v === null) return [];
  return Array.isArray(v) ? v : [v];
}

function normalizeHex(hex, fallback = null) {
  if (!hex || typeof hex !== 'string') return fallback;
  const clean = hex.replace(/^#/, '').trim();
  if (/^[0-9A-Fa-f]{6}$/.test(clean)) return '#' + clean.toUpperCase();
  if (/^[0-9A-Fa-f]{8}$/.test(clean)) return '#' + clean.slice(-6).toUpperCase();
  return fallback;
}

const DEFAULT_THEME_SCHEME = {
  dk1: '#0F172A',
  lt1: '#FFFFFF',
  dk2: '#1E293B',
  lt2: '#F1F5F9',
  accent1: '#3B82F6',
  accent2: '#6366F1',
  accent3: '#10B981',
  accent4: '#F59E0B',
  accent5: '#EC4899',
  accent6: '#8B5CF6',
  tx1: '#0F172A',
  tx2: '#334155',
  bg1: '#FFFFFF',
  bg2: '#F8FAFC',
};

function resolveColorNode(container, themeMap = DEFAULT_THEME_SCHEME) {
  if (!container || typeof container !== 'object') return null;
  if (container.srgbClr?.['@_val']) {
    return normalizeHex(container.srgbClr['@_val']);
  }
  if (container.sysClr?.['@_lastClr']) {
    return normalizeHex(container.sysClr['@_lastClr']);
  }
  if (container.schemeClr?.['@_val']) {
    const key = container.schemeClr['@_val'];
    return themeMap[key] || DEFAULT_THEME_SCHEME[key] || null;
  }
  return null;
}

function extractSolidFill(node, themeMap) {
  if (!node || typeof node !== 'object') return null;
  if (node.noFill !== undefined) return 'transparent';
  if (node.solidFill) return resolveColorNode(node.solidFill, themeMap);
  if (node.gradFill?.gsLst?.gs) {
    const stops = asArray(node.gradFill.gsLst.gs);
    if (stops.length > 0) return resolveColorNode(stops[0], themeMap);
  }
  return null;
}

function parseThemeColors(themeXml) {
  const map = { ...DEFAULT_THEME_SCHEME };
  if (!themeXml) return map;
  try {
    const parsed = xmlParser.parse(themeXml);
    const clrScheme = parsed?.theme?.themeElements?.clrScheme;
    if (clrScheme && typeof clrScheme === 'object') {
      for (const k of ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6']) {
        const c = resolveColorNode(clrScheme[k], map);
        if (c) map[k] = c;
      }
      map.tx1 = map.dk1;
      map.tx2 = map.dk2;
      map.bg1 = map.lt1;
      map.bg2 = map.lt2;
    }
  } catch {
    // fallback to defaults
  }
  return map;
}

const ALIGNMENTS = { l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'justify' };
const SHAPE_GEOMETRIES = {
  rect: 'rect', roundRect: 'roundRect', ellipse: 'ellipse', triangle: 'triangle', line: 'line',
  arrow: 'rightArrow', rightArrow: 'rightArrow', diamond: 'diamond', chevron: 'chevron',
  callout: 'wedgeRoundRectCallout', star: 'star5',
};

function boolAttr(value) {
  return value === '1' || value === 'true';
}

function runFormatting(properties, theme) {
  if (!properties) return {};
  const color = extractSolidFill(properties, theme);
  const size = Number(properties['@_sz']);
  const family = properties.latin?.['@_typeface'] || properties.ea?.['@_typeface'];
  return {
    ...(size > 0 ? { fontSize: size / 100 } : {}),
    ...(color && color !== 'transparent' ? { color } : {}),
    ...(properties['@_b'] !== undefined ? { bold: boolAttr(properties['@_b']) } : {}),
    ...(properties['@_i'] !== undefined ? { italic: boolAttr(properties['@_i']) } : {}),
    ...(properties['@_u'] !== undefined ? { underline: properties['@_u'] !== 'none' } : {}),
    ...(properties['@_strike'] !== undefined ? { strikeout: properties['@_strike'] !== 'noStrike' } : {}),
    ...(family ? { fontFamily: family } : {}),
  };
}

function paragraphFormatting(properties, theme) {
  if (!properties) return {};
  const align = ALIGNMENTS[properties['@_algn']];
  const char = properties.buChar?.['@_char'];
  const number = properties.buAutoNum;
  const bullet = properties.buNone !== undefined ? { bullet: false, bulletChar: undefined, bulletType: undefined } :
    char || number ? {
      bullet: true,
      bulletChar: char,
      bulletType: number?.['@_type'],
      bulletStart: number ? Number(number['@_startAt'] || 1) : undefined,
    } : {};
  return { ...(align ? { align } : {}), ...bullet, ...runFormatting(properties.defRPr, theme) };
}

function levelFormatting(style, level, theme) {
  return {
    ...paragraphFormatting(style?.defPPr, theme),
    ...paragraphFormatting(style?.[`lvl${level + 1}pPr`], theme),
  };
}

function inheritedTextFormatting(shape, level, theme) {
  const body = shape?.txBody;
  const paragraphs = asArray(body?.p);
  const paragraph = paragraphs.find((p) => Number(p?.pPr?.['@_lvl'] || 0) === level);
  const textRun = asArray(paragraph?.r).find((run) => run?.t !== undefined);
  const referenceColor = resolveColorNode(shape?.style?.fontRef, theme);
  return {
    ...(referenceColor ? { color: referenceColor } : {}),
    ...levelFormatting(body?.lstStyle, level, theme),
    ...paragraphFormatting(paragraph?.pPr, theme),
    ...runFormatting(paragraph?.endParaRPr, theme),
    ...runFormatting(textRun?.rPr, theme),
  };
}

function legacyParagraphText(paragraphs) {
  return paragraphs.map(({ text, bullet }) =>
    bullet && text.trim() && !/^[•\-*]/.test(text.trim()) ? `• ${text}` : text).join('\n');
}

function extractTxBody(txBody, theme, inherited = () => ({})) {
  const paragraphs = asArray(txBody?.p).map((paragraph) => {
    const level = Number(paragraph?.pPr?.['@_lvl'] || 0);
    const {
      align = 'left', bullet = false, bulletChar, bulletType, bulletStart, ...defaults
    } = {
      ...inherited(level),
      ...levelFormatting(txBody?.lstStyle, level, theme),
      ...paragraphFormatting(paragraph?.pPr, theme),
    };
    const runs = asArray(paragraph?.r ?? paragraph?.fld).map((run) => {
      const value = run?.t;
      const text = value === undefined ? '\n' : String(value?.['#text'] ?? value ?? '');
      return { ...defaults, ...runFormatting(run?.rPr, theme), text };
    });
    return {
      text: runs.map((run) => run.text).join(''), bullet, level, align, runs,
      ...(bulletChar ? { bulletChar } : {}),
      ...(bulletType ? { bulletType, bulletStart } : {}),
    };
  });
  const first = paragraphs.find((p) => p.runs.some((run) => run.text.trim())) || paragraphs[0];
  const firstRun = first?.runs.find((run) => run.text.trim());
  const fallback = inherited(first?.level || 0);
  return {
    text: legacyParagraphText(paragraphs), paragraphs,
    align: first?.align || fallback.align || 'left',
    fontSize: Math.round(firstRun?.fontSize || fallback.fontSize || 18),
    bold: firstRun?.bold ?? fallback.bold ?? false,
    italic: firstRun?.italic ?? fallback.italic ?? false,
    color: firstRun?.color || fallback.color || null,
    fontFamily: firstRun?.fontFamily || fallback.fontFamily || null,
  };
}

function placeholderOf(shape) {
  return shape?.nvSpPr?.nvPr?.ph ?? shape?.nvPicPr?.nvPr?.ph ?? shape?.nvGraphicFramePr?.nvPr?.ph;
}

function phType(ph) {
  const type = ph?.['@_type'];
  return type === 'ctrTitle' ? 'title' : type || 'obj';
}

function matchPlaceholder(part, wanted, isMaster = false) {
  if (wanted === undefined) return undefined;
  const shapes = asArray(part?.cSld?.spTree?.sp).filter((shape) => placeholderOf(shape) !== undefined);
  const type = phType(wanted);
  const idx = wanted?.['@_idx'];
  if (idx !== undefined && !isMaster) {
    const byIndex = shapes.filter((shape) => (placeholderOf(shape)?.['@_idx'] ?? '0') === idx);
    const matchingType = byIndex.find((shape) => phType(placeholderOf(shape)) === type);
    if (matchingType || byIndex.length) return matchingType || byIndex[0];
  }
  const byType = shapes.filter((shape) => phType(placeholderOf(shape)) === type);
  if (byType.length) {
    return byType.find((shape) => (placeholderOf(shape)?.['@_idx'] ?? '0') === (idx ?? '0')) || byType[0];
  }
  if (isMaster && ['obj', 'subTitle', 'chart', 'tbl', 'pic', 'clipArt', 'dgm', 'media'].includes(type)) {
    return shapes.find((shape) => phType(placeholderOf(shape)) === 'body') || matchPlaceholder(part, wanted);
  }
}

function inheritedTransform(...shapes) {
  const transforms = shapes.map((shape) => shape?.spPr?.xfrm ?? shape?.xfrm).filter(Boolean);
  const xfrm = Object.assign({}, ...transforms.reverse());
  return xfrm.off && xfrm.ext ? xfrm : null;
}

function shapeTypeFromGeometry(geometry) {
  if (/^star\d+$/i.test(geometry)) return 'star';
  if (/callout/i.test(geometry)) return 'callout';
  return Object.hasOwn(SHAPE_GEOMETRIES, geometry) ? geometry : 'rect';
}

function getBackground(parts, theme) {
  const background = parts.find((part) => part?.cSld?.bg)?.cSld.bg;
  const color = extractSolidFill(background?.bgPr, theme) || resolveColorNode(background?.bgRef, theme);
  return color && color !== 'transparent' ? color : '#FFFFFF';
}

function themeWithColorMaps(theme, master, layout, slide) {
  const map = {
    ...master?.clrMap,
    ...layout?.clrMapOvr?.overrideClrMapping,
    ...slide?.clrMapOvr?.overrideClrMapping,
  };
  return { ...theme, ...Object.fromEntries(Object.entries(map).flatMap(([key, value]) =>
    key.startsWith('@_') && theme[value] ? [[key.slice(2), theme[value]]] : [])) };
}

function parseRelsXml(xmlStr) {
  const map = new Map();
  if (!xmlStr) return map;
  try {
    const parsed = xmlParser.parse(xmlStr);
    const rels = asArray(parsed?.Relationships?.Relationship);
    for (const r of rels) {
      if (r?.['@_Id'] && r?.['@_Target']) {
        map.set(r['@_Id'], {
          target: r['@_Target'],
          type: r['@_Type'] || '',
        });
      }
    }
  } catch {
    // ignore
  }
  return map;
}

function resolvePptZipTarget(baseDir, relTarget) {
  const clean = String(relTarget || '').replace(/\\/g, '/');
  if (clean.startsWith('/')) return clean.slice(1);
  return path.posix.normalize(path.posix.join(baseDir, clean));
}

export async function readPptx(filePath) {
  const canon = canonicalizePath(filePath);
  const rawBytes = await fsp.readFile(canon);
  const revision = makeRevision('pptx', rawBytes);
  const zip = await JSZip.loadAsync(rawBytes);

  const presXmlFile = zip.file('ppt/presentation.xml');
  if (!presXmlFile) {
    throw new Error(`Invalid .pptx archive (missing ppt/presentation.xml): ${canon}`);
  }

  const parts = new Map();
  const relationships = new Map();
  const themes = new Map();
  const readCached = (cache, name, parse) => {
    if (!cache.has(name)) {
      cache.set(name, Promise.resolve(zip.file(name)?.async('string')).then((xml) => parse(xml || '')));
    }
    return cache.get(name);
  };
  const readPart = (name) => readCached(parts, name, (xml) => xml ? xmlParser.parse(xml) : {});
  const readRels = (name) => readCached(relationships, path.posix.join(path.posix.dirname(name), '_rels', path.posix.basename(name) + '.rels'), parseRelsXml);
  const relatedPart = async (name, type) => {
    if (!name) return null;
    const rel = [...(await readRels(name)).values()].find((entry) => entry.type.endsWith('/' + type));
    return rel ? resolvePptZipTarget(path.posix.dirname(name), rel.target) : null;
  };

  const presParsed = xmlParser.parse(await presXmlFile.async('string'));
  const presRoot = presParsed?.presentation || {};
  const cxEmu = Number(presRoot.sldSz?.['@_cx'] || 12192000);
  const cyEmu = Number(presRoot.sldSz?.['@_cy'] || 6858000);
  const ratio = cxEmu / Math.max(1, cyEmu);
  const isWide = ratio > 1.5;
  const stageWidth = isWide ? STAGE_W_16_9 : STAGE_W_4_3;
  const stageHeight = isWide ? STAGE_H_16_9 : STAGE_H_4_3;

  const emuToX = (v) => Math.round((Number(v || 0) / cxEmu) * stageWidth * 10) / 10;
  const emuToY = (v) => Math.round((Number(v || 0) / cyEmu) * stageHeight * 10) / 10;

  const presRelsFile = zip.file('ppt/_rels/presentation.xml.rels');
  const presRels = parseRelsXml(presRelsFile ? await presRelsFile.async('string') : '');

  const sldIds = asArray(presRoot.sldIdLst?.sldId);
  const slidePaths = [];
  for (const sld of sldIds) {
    const rId = sld?.['@_id'] && presRels.has(sld['@_id']) ? sld['@_id'] : sld?.['@_r:id'] || Object.values(sld || {}).find((v) => typeof v === 'string' && v.startsWith('rId'));
    const rel = presRels.get(rId);
    if (rel) {
      slidePaths.push(resolvePptZipTarget('ppt', rel.target));
    }
  }
  if (slidePaths.length === 0) {
    // Fallback lexical slide discovery
    const names = Object.keys(zip.files)
      .filter((n) => /^ppt\/slides\/slide\d+\.xml$/i.test(n))
      .sort((a, b) => {
        const na = parseInt(/\d+/.exec(a)?.[0] || '0', 10);
        const nb = parseInt(/\d+/.exec(b)?.[0] || '0', 10);
        return na - nb;
      });
    slidePaths.push(...names);
  }

  const slides = [];
  for (let sIdx = 0; sIdx < slidePaths.length; sIdx++) {
    const sPath = slidePaths[sIdx];
    if (!zip.file(sPath)) continue;

    const sDir = path.posix.dirname(sPath);
    const [sRels, sParsed, layoutPath] = await Promise.all([readRels(sPath), readPart(sPath), relatedPart(sPath, 'slideLayout')]);
    const [layoutPart, masterPath] = await Promise.all([layoutPath ? readPart(layoutPath) : null, relatedPart(layoutPath, 'slideMaster')]);
    const [masterPart, themePath] = await Promise.all([masterPath ? readPart(masterPath) : null, relatedPart(masterPath, 'theme')]);
    const slideRoot = sParsed.sld;
    const layout = layoutPart?.sldLayout;
    const master = masterPart?.sldMaster;
    const theme = await readCached(themes, themePath || 'ppt/theme/theme1.xml', parseThemeColors);
    const themeMap = themeWithColorMaps(theme, master, layout, slideRoot);
    const cSld = slideRoot?.cSld || {};
    const background = getBackground([slideRoot, layout, master], themeMap);

    // Speaker notes
    let notes = '';
    for (const [, rel] of sRels) {
      if (rel.type.includes('/notesSlide')) {
        const notesPath = resolvePptZipTarget(sDir, rel.target);
        const nFile = zip.file(notesPath);
        if (nFile) {
          const nParsed = xmlParser.parse(await nFile.async('string'));
          const nShapes = asArray(nParsed?.notes?.cSld?.spTree?.sp);
          const noteTexts = [];
          for (const sp of nShapes) {
            const phType = sp?.nvSpPr?.nvPr?.ph?.['@_type'];
            if (phType === 'sldNum') continue;
            const extracted = extractTxBody(sp?.txBody, themeMap).text.trim();
            if (extracted) noteTexts.push(extracted);
          }
          notes = noteTexts.join('\n').trim();
        }
      }
    }

    const elements = [];
    let elSeq = 1;
    const spTree = cSld.spTree || {};

    const collectFromTree = async (treeNode) => {
      // 1. Shapes & TextBoxes (<p:sp>)
      for (const sp of asArray(treeNode.sp)) {
        const ph = placeholderOf(sp);
        const layoutShape = matchPlaceholder(layout, ph);
        const masterShape = matchPlaceholder(master, placeholderOf(layoutShape) ?? ph, true);
        const xfrm = inheritedTransform(sp, layoutShape, masterShape);
        if (!xfrm) continue;
        const x = emuToX(xfrm.off['@_x']);
        const y = emuToY(xfrm.off['@_y']);
        const w = Math.max(24, emuToX(xfrm.ext['@_cx']));
        const h = Math.max(20, emuToY(xfrm.ext['@_cy']));
        const rot = xfrm['@_rot'] ? Math.round(Number(xfrm['@_rot']) / 60000) : 0;

        const prst = sp?.spPr?.prstGeom?.['@_prst'] || 'rect';
        const isTextBoxFlag = sp?.nvSpPr?.cNvSpPr?.['@_txBox'] === '1' || sp?.nvSpPr?.cNvSpPr?.['@_txBox'] === 'true';
        const fill = extractSolidFill(sp?.spPr, themeMap);
        const strokeNode = sp?.spPr?.ln;
        const stroke = extractSolidFill(strokeNode, themeMap);
        const strokeWidth = strokeNode?.['@_w'] ? Math.max(1, Math.round(Number(strokeNode['@_w']) / 12700)) : (stroke && stroke !== 'transparent' ? 1.5 : 0);

        const type = phType(placeholderOf(layoutShape) ?? ph);
        const style = type === 'title' ? 'titleStyle' : ['obj', 'body', 'subTitle'].includes(type) ? 'bodyStyle' : 'otherStyle';
        const fontRef = resolveColorNode(sp?.style?.fontRef, themeMap);
        const tx = extractTxBody(sp?.txBody, themeMap, (level) => ({
          ...(ph !== undefined ? levelFormatting(master?.txStyles?.[style], level, themeMap) : {}),
          ...inheritedTextFormatting(masterShape, level, themeMap),
          ...inheritedTextFormatting(layoutShape, level, themeMap),
          ...(fontRef ? { color: fontRef } : {}),
        }));
        const hasVisibleShape = (fill && fill !== 'transparent') || (stroke && stroke !== 'transparent') || (prst !== 'rect' && !isTextBoxFlag);
        const shapeType = shapeTypeFromGeometry(prst);

        elements.push({
          id: `el-${sIdx + 1}-${elSeq++}`,
          type: hasVisibleShape && !isTextBoxFlag ? 'shape' : 'text',
          shapeType,
          ...(['star', 'callout'].includes(shapeType) || SHAPE_GEOMETRIES[shapeType] !== prst ? { geometry: prst } : {}),
          x,
          y,
          w,
          h,
          rotate: rot,
          text: tx.text,
          paragraphs: tx.paragraphs,
          style: {
            fill: fill && fill !== 'transparent' ? fill : 'transparent',
            stroke: stroke && stroke !== 'transparent' ? stroke : 'transparent',
            strokeWidth,
            color: tx.color || (background && isDarkHex(background) ? '#F8FAFC' : '#0F172A'),
            fontSize: tx.fontSize || 18,
            bold: tx.bold,
            italic: tx.italic,
            align: tx.align || 'left',
            fontFamily: tx.fontFamily || 'Segoe UI, Microsoft YaHei, sans-serif',
            borderRadius: prst === 'roundRect' ? 12 : 0,
          },
        });
      }

      for (const connector of asArray(treeNode.cxnSp)) {
        const xfrm = inheritedTransform(connector);
        if (!xfrm) continue;
        const line = connector.spPr?.ln;
        const stroke = extractSolidFill(line, themeMap) ||
          resolveColorNode(connector.style?.lnRef, themeMap) ||
          (isDarkHex(background) ? '#F8FAFC' : '#0F172A');
        elements.push({
          id: `el-${sIdx + 1}-${elSeq++}`,
          type: 'shape',
          shapeType: 'line',
          connector: true,
          geometry: connector.spPr?.prstGeom?.['@_prst'] || 'line',
          x: emuToX(xfrm.off['@_x']),
          y: emuToY(xfrm.off['@_y']),
          w: emuToX(xfrm.ext['@_cx']),
          h: emuToY(xfrm.ext['@_cy']),
          rotate: Math.round(Number(xfrm['@_rot'] || 0) / 60000),
          flipH: boolAttr(xfrm['@_flipH']),
          flipV: boolAttr(xfrm['@_flipV']),
          text: '',
          paragraphs: [],
          style: {
            fill: 'transparent', stroke,
            strokeWidth: line?.['@_w'] ? Number(line['@_w']) / 12700 : 1.5,
            beginArrowType: line?.headEnd?.['@_type'],
            endArrowType: line?.tailEnd?.['@_type'],
          },
        });
      }

      // 2. Pictures (<p:pic>)
      for (const pic of asArray(treeNode.pic)) {
        const ph = placeholderOf(pic);
        const layoutShape = matchPlaceholder(layout, ph);
        const masterShape = matchPlaceholder(master, placeholderOf(layoutShape) ?? ph, true);
        const xfrm = inheritedTransform(pic, layoutShape, masterShape);
        if (!xfrm?.off || !xfrm?.ext) continue;
        const x = emuToX(xfrm.off['@_x']);
        const y = emuToY(xfrm.off['@_y']);
        const w = Math.max(24, emuToX(xfrm.ext['@_cx']));
        const h = Math.max(24, emuToY(xfrm.ext['@_cy']));
        const rot = xfrm['@_rot'] ? Math.round(Number(xfrm['@_rot']) / 60000) : 0;

        const blip = pic?.blipFill?.blip || {};
        const rId = blip['@_embed'] || blip['@_r:embed'] || Object.values(blip).find((v) => typeof v === 'string' && v.startsWith('rId'));
        const rel = rId ? sRels.get(rId) : null;
        if (rel) {
          const mediaPath = resolvePptZipTarget(sDir, rel.target);
          const mFile = zip.file(mediaPath);
          if (mFile) {
            const b64 = await mFile.async('base64');
            const ext = path.posix.extname(mediaPath).toLowerCase().slice(1);
            const mime = ext === 'jpg' ? 'image/jpeg' : ext === 'svg' ? 'image/svg+xml' : `image/${ext || 'png'}`;
            elements.push({
              id: `el-${sIdx + 1}-${elSeq++}`,
              type: 'image',
              x,
              y,
              w,
              h,
              rotate: rot,
              src: `data:${mime};base64,${b64}`,
              style: { borderRadius: 0 },
            });
          }
        }
      }

      // 3. Tables (<p:graphicFrame> -> <a:tbl>)
      for (const gf of asArray(treeNode.graphicFrame)) {
        const xfrm = gf?.xfrm;
        const tbl = gf?.graphic?.graphicData?.tbl;
        if (!tbl || !xfrm?.off || !xfrm?.ext) continue;
        const x = emuToX(xfrm.off['@_x']);
        const y = emuToY(xfrm.off['@_y']);
        const w = Math.max(80, emuToX(xfrm.ext['@_cx']));
        const h = Math.max(40, emuToY(xfrm.ext['@_cy']));

        const rows = asArray(tbl.tr).map((tr) =>
          asArray(tr.tc).map((tc) => {
            const tx = extractTxBody(tc?.txBody, themeMap);
            const cellBg = extractSolidFill(tc?.tcPr, themeMap);
            return {
              text: tx.text,
              bold: tx.bold,
              color: tx.color || undefined,
              fill: cellBg && cellBg !== 'transparent' ? cellBg : undefined,
            };
          })
        );

        elements.push({
          id: `el-${sIdx + 1}-${elSeq++}`,
          type: 'table',
          x,
          y,
          w,
          h,
          rotate: 0,
          rows,
          style: {
            fontSize: 14,
            borderColor: '#CBD5E1',
          },
        });
      }

      // 4. Nested groups (<p:grpSp>)
      for (const grp of asArray(treeNode.grpSp)) {
        await collectFromTree(grp);
      }
    };

    await collectFromTree(spTree);

    slides.push({
      id: `slide-${sIdx + 1}`,
      index: sIdx + 1,
      background,
      elements,
      notes,
    });
  }

  const deck = {
    title: path.basename(canon, path.extname(canon)),
    layout: isWide ? '16:9' : '4:3',
    stageWidth,
    stageHeight,
    slides,
  };

  return {
    filePath: canon,
    revision,
    rawBytes,
    deck,
    preview: formatPptxPreview(deck),
  };
}

function isDarkHex(hex) {
  const c = normalizeHex(hex);
  if (!c) return false;
  const r = parseInt(c.slice(1, 3), 16);
  const g = parseInt(c.slice(3, 5), 16);
  const b = parseInt(c.slice(5, 7), 16);
  return (r * 299 + g * 587 + b * 114) / 1000 < 128;
}

function normalizeParagraphs(paragraphs) {
  return paragraphs.map((paragraph) => {
    const runs = paragraph.runs?.length
      ? paragraph.runs.map((run) => ({ ...run, text: String(run.text ?? '') }))
      : [{ text: String(paragraph.text ?? '') }];
    return { ...paragraph, text: runs.map((run) => run.text).join(''), runs };
  });
}

function saveableParagraphs(el) {
  if (!el.paragraphs?.length) return null;
  const paragraphs = normalizeParagraphs(el.paragraphs);
  const plain = paragraphs.map((paragraph) => paragraph.text).join('\n');
  if (el.text != null && el.text !== plain && el.text !== legacyParagraphText(paragraphs)) return null;
  return paragraphs;
}

function updateElementStyle(element, patch) {
  const previous = element.style || {};
  for (const paragraph of element.paragraphs || []) {
    if (patch.align && paragraph.align === previous.align) paragraph.align = patch.align;
    for (const run of paragraph.runs) {
      for (const field of ['color', 'fontSize', 'fontFamily', 'bold', 'italic']) {
        const value = field === 'fontSize' && run.fontSize != null ? Math.round(run.fontSize) : run[field];
        if (patch[field] !== undefined && (value === undefined || value === previous[field])) {
          run[field] = field === 'fontSize' ? Math.max(8, Math.round(Number(patch.fontSize) * 0.75)) : patch[field];
        }
      }
    }
  }
  element.style = { ...previous, ...patch };
}

const pptxXmlOptions = { preserveOrder: true, ignoreAttributes: false, parseTagValue: false, trimValues: false };
const pptxXmlParser = new XMLParser(pptxXmlOptions);
const pptxXmlBuilder = new XMLBuilder({ ...pptxXmlOptions, suppressEmptyNode: true });

function pptNode(tag, children = [], attrs = {}) {
  const fields = Object.entries(attrs).filter(([, value]) => value !== undefined && value !== null);
  return { [tag]: children, ...(fields.length ? { ':@': Object.fromEntries(fields.map(([key, value]) => [`@_${key}`, String(value)])) } : {}) };
}

function pptChild(parent, parentTag, tag) {
  return parent[parentTag]?.find((node) => Object.hasOwn(node, tag));
}

function richParagraphXml(paragraph, defaults) {
  const align = { left: 'l', center: 'ctr', right: 'r', justify: 'just' }[paragraph.align || defaults.align];
  const level = Math.max(0, Math.min(8, Math.floor(Number(paragraph.level) || 0)));
  const bullet = paragraph.bulletType && /^[A-Za-z0-9]+$/.test(paragraph.bulletType)
    ? pptNode('a:buAutoNum', [], { type: paragraph.bulletType, startAt: Number(paragraph.bulletStart) || undefined })
    : paragraph.bullet
      ? pptNode('a:buChar', [], { char: paragraph.bulletChar || '•' })
      : pptNode('a:buNone');
  const nodes = [pptNode('a:pPr', [bullet], { algn: align, lvl: level || undefined })];
  for (const run of paragraph.runs) {
    const color = normalizeHex(run.color || defaults.color);
    const font = run.fontFamily || run.fontFace || defaults.fontFace;
    const size = Number(run.fontSize || defaults.fontSize);
    const properties = pptNode('a:rPr', [
      ...(color ? [pptNode('a:solidFill', [pptNode('a:srgbClr', [], { val: color.slice(1) })])] : []),
      ...(font ? [pptNode('a:latin', [], { typeface: font })] : []),
    ], {
      lang: 'en-US',
      sz: size > 0 ? Math.round(size * 100) : undefined,
      b: (run.bold ?? defaults.bold) ? 1 : 0,
      i: (run.italic ?? defaults.italic) ? 1 : 0,
      u: run.underline ? 'sng' : undefined,
      strike: run.strikeout ? 'sngStrike' : undefined,
    });
    for (const [i, text] of run.text.split(/\r\n?|\n/).entries()) {
      if (i) nodes.push(pptNode('a:br', [properties]));
      if (text) nodes.push(pptNode('a:r', [properties, pptNode('a:t', [{ '#text': text }])]));
    }
  }
  nodes.push(pptNode('a:endParaRPr', [], { lang: 'en-US' }));
  return pptNode('a:p', nodes);
}

async function writeRichSlideParts(bytes, customShapes) {
  if (!customShapes.size) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  await Promise.all([...customShapes.entries()].map(async ([index, shapes]) => {
    const name = `ppt/slides/slide${index}.xml`;
    const file = zip.file(name);
    const ast = pptxXmlParser.parse(await file.async('string'));
    const root = ast.find((node) => node['p:sld']);
    const slide = pptChild(root, 'p:sld', 'p:cSld');
    const tree = pptChild(slide, 'p:cSld', 'p:spTree');
    tree['p:spTree'] = tree['p:spTree'].map((node) => {
      if (!node['p:sp']) return node;
      const nv = pptChild(node, 'p:sp', 'p:nvSpPr');
      const identity = pptChild(nv, 'p:nvSpPr', 'p:cNvPr');
      const custom = shapes.get(identity?.[':@']?.['@_name']);
      if (!custom) return node;
      if (custom.connector) {
        const properties = pptChild(node, 'p:sp', 'p:spPr');
        return pptNode('p:cxnSp', [
          pptNode('p:nvCxnSpPr', [identity, pptNode('p:cNvCxnSpPr'), pptNode('p:nvPr')]),
          properties,
        ]);
      }
      const body = pptChild(node, 'p:sp', 'p:txBody');
      body['p:txBody'] = [
        ...body['p:txBody'].filter((child) => !Object.hasOwn(child, 'a:p')),
        ...custom.paragraphs.map((paragraph) => richParagraphXml(paragraph, custom.style)),
      ];
      return node;
    });
    zip.file(name, pptxXmlBuilder.build(ast));
  }));
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

/**
 * Serializes our rich interactive Slide Deck model into a standard OpenXML `.pptx` buffer using PptxGenJS 4.0.1.
 */
export async function buildPptxBuffer(deck) {
  const pptx = new PptxGenJS();
  const is4x3 = deck?.layout === '4:3';
  pptx.layout = is4x3 ? 'LAYOUT_4x3' : 'LAYOUT_16x9';
  pptx.title = deck?.title || 'MarkPilot Studio Presentation';
  pptx.author = 'MarkPilot Studio for Antigravity';

  const stageW = deck?.stageWidth || STAGE_W_16_9;
  const stageH = deck?.stageHeight || (is4x3 ? STAGE_H_4_3 : STAGE_H_16_9);
  const inchW = 10;
  const inchH = is4x3 ? 7.5 : 5.625;

  const pxToInX = (px) => Math.round(((Number(px || 0) / stageW) * inchW) * 1000) / 1000;
  const pxToInY = (px) => Math.round(((Number(px || 0) / stageH) * inchH) * 1000) / 1000;
  const stripHash = (hex, fallback = '0F172A') => {
    const h = normalizeHex(hex);
    return h ? h.slice(1) : fallback;
  };

  const slides = Array.isArray(deck?.slides) && deck.slides.length > 0
    ? deck.slides
    : [{ id: 'slide-1', background: '#FFFFFF', elements: [], notes: '' }];

  const customShapes = new Map();
  for (const [index, sData] of slides.entries()) {
    const slide = pptx.addSlide();
    const remember = (custom) => {
      if (!customShapes.has(index + 1)) customShapes.set(index + 1, new Map());
      const shapes = customShapes.get(index + 1);
      const name = `MarkPilot shape ${shapes.size + 1}`;
      shapes.set(name, custom);
      return name;
    };
    if (sData.background && sData.background !== 'transparent') {
      slide.background = { color: stripHash(sData.background, 'FFFFFF') };
    }

    for (const el of sData.elements || []) {
      const x = pxToInX(el.x);
      const y = pxToInY(el.y);
      const w = Math.max(0.2, pxToInX(el.w));
      const h = Math.max(0.2, pxToInY(el.h));
      const st = el.style || {};

      if (el.type === 'image' && el.src) {
        try {
          slide.addImage({
            ...(el.src.startsWith('data:') ? { data: el.src } : { path: el.src }),
            x,
            y,
            w,
            h,
            rotate: Number(el.rotate || 0),
          });
        } catch {
          // ignore broken image URI
        }
      } else if (el.type === 'table' && Array.isArray(el.rows) && el.rows.length > 0) {
        const tableRows = el.rows.map((row, rIdx) =>
          (Array.isArray(row) ? row : []).map((cell) => {
            const cObj = typeof cell === 'object' && cell !== null ? cell : { text: String(cell ?? '') };
            return {
              text: String(cObj.text ?? ''),
              options: {
                bold: cObj.bold !== undefined ? !!cObj.bold : rIdx === 0,
                color: stripHash(cObj.color, rIdx === 0 ? '0F172A' : '1E293B'),
                fill: cObj.fill
                  ? { color: stripHash(cObj.fill) }
                  : rIdx === 0
                    ? { color: 'E2E8F0' }
                    : { color: 'FFFFFF' },
                fontSize: Math.round((Number(st.fontSize) || 14) * 0.75),
                valign: 'middle',
              },
            };
          })
        );
        slide.addTable(tableRows, {
          x,
          y,
          w,
          h,
          border: { type: 'solid', pt: 1, color: stripHash(st.borderColor, 'CBD5E1') },
        });
      } else if (el.connector || el.type === 'connector') {
        const geometry = /^(?:line(?:Inv)?|straightConnector1|(?:bent|curved)Connector[2-5])$/.test(el.geometry) ? el.geometry : 'line';
        slide.addShape(geometry, {
          x, y, w: Math.max(0, pxToInX(el.w)), h: Math.max(0, pxToInY(el.h)),
          rotate: Number(el.rotate || 0), flipH: !!el.flipH, flipV: !!el.flipV,
          line: st.stroke === 'transparent' ? { type: 'none' } : {
            color: stripHash(st.stroke), width: Number(st.strokeWidth || 1.5),
            beginArrowType: st.beginArrowType, endArrowType: st.endArrowType,
          },
          objectName: remember({ connector: true }),
        });
      } else {
        const isShape = el.type === 'shape';
        const geometry = (el.geometry && Object.hasOwn(pptx.ShapeType, el.geometry) ? el.geometry : SHAPE_GEOMETRIES[el.shapeType]) || 'rect';
        const paragraphs = saveableParagraphs(el);
        const hasFill = st.fill && st.fill !== 'transparent';
        const hasStroke = st.stroke && st.stroke !== 'transparent' && Number(st.strokeWidth ?? (isShape ? 1 : 0)) > 0;
        const style = {
          color: stripHash(st.color, !isShape && isDarkHex(sData.background) ? 'F8FAFC' : '0F172A'),
          fontSize: Math.max(8, Math.round((Number(st.fontSize) || (isShape ? 18 : 20)) * 0.75)),
          fontFace: st.fontFamily?.split(',')[0].trim() || undefined,
          bold: !!st.bold,
          italic: !!st.italic,
          align: st.align || (isShape ? 'center' : 'left'),
        };
        const options = {
          x, y, w, h,
          rotate: Number(el.rotate || 0),
          fill: hasFill ? { color: stripHash(st.fill) } : undefined,
          line: hasStroke ? { color: stripHash(st.stroke), width: Number(st.strokeWidth || (isShape ? 1.5 : 1)) } :
            geometry === 'line' ? { type: 'none' } : undefined,
          rectRadius: el.shapeType === 'roundRect' ? 0.12 : undefined,
        };
        if (isShape && !paragraphs && !String(el.text ?? '').trim()) {
          slide.addShape(geometry, options);
        } else {
          slide.addText(paragraphs ? '' : String(el.text ?? ''), {
            ...options, ...style,
            ...(isShape ? { shape: geometry, valign: 'middle' } : { valign: 'top', margin: 6 }),
            ...(paragraphs ? { objectName: remember({ paragraphs, style }) } : {}),
          });
        }
      }
    }

    if (sData.notes && String(sData.notes).trim()) {
      slide.addNotes(String(sData.notes).trim());
    }
  }

  const out = await pptx.write({ outputType: 'nodebuffer' });
  return writeRichSlideParts(Buffer.from(out), customShapes);
}

export async function writePptxDeck(filePath, deck) {
  const canon = canonicalizePath(filePath);
  const bytes = await buildPptxBuffer(deck);
  await writeFileAtomic(canon, bytes);
  return { bytes, revision: makeRevision('pptx', bytes) };
}

/**
 * AI structured PPTX creation & editing (`studio_edit_pptx`).
 * Supports:
 * - Creating a complete styled presentation from high-level `slides` specs (`title`, `subtitle`, `bullets`, `table`, `elements`, `background`, `notes`)
 * - Updating specific slides (`updateSlides`: by `slideIndex` 1-based, patching `elements` by `id`, replacing `elements`, updating `background` or `notes`)
 * - Adding, duplicating, deleting, or reordering slides!
 */
export async function applyAiPptxEdits({
  filePath,
  baseRevision,
  createIfMissing = false,
  layout = '16:9',
  replaceAllSlides = null,
  addSlides = [],
  updateSlides = [],
  duplicateSlideIndices = [],
  deleteSlideIndices = [],
  reorderSlides = null,
}) {
  const canon = canonicalizePath(filePath);
  const exists = fs.existsSync(canon);
  if (!exists && !createIfMissing) {
    throw new Error(`Presentation does not exist: ${canon} (pass createIfMissing: true to create it)`);
  }

  let beforeBytes = Buffer.alloc(0);
  let beforePreview = '(new presentation)';
  let beforeRev = 'rev1:pptx:0:new';
  let deck = {
    title: path.basename(canon, path.extname(canon)),
    layout,
    stageWidth: STAGE_W_16_9,
    stageHeight: layout === '4:3' ? STAGE_H_4_3 : STAGE_H_16_9,
    slides: [],
  };

  if (exists) {
    const current = await readPptx(canon);
    if (baseRevision && baseRevision !== current.revision) {
      throw new Error(`Revision conflict on ${path.basename(canon)}: expected ${baseRevision}, got ${current.revision}`);
    }
    beforeBytes = current.rawBytes;
    beforePreview = current.preview;
    beforeRev = current.revision;
    deck = structuredClone(current.deck);
  }

  let duplicateSources;
  const findDuplicateSources = () => duplicateSlideIndices.map((slideIndex) => {
    const index = Number(slideIndex);
    if (!Number.isSafeInteger(index) || index < 1 || index > deck.slides.length) {
      throw new Error(`Slide to duplicate ${slideIndex} is out of range (1..${deck.slides.length})`);
    }
    return deck.slides[index - 1];
  });
  if (Array.isArray(replaceAllSlides)) {
    deck.slides = replaceAllSlides.map((spec, idx) => materializeSlideSpec(spec, idx + 1));
    duplicateSources = findDuplicateSources();
  } else {
    // 1. Update existing slides (1-based slideIndex)
    for (const patch of updateSlides) {
      const idx = Number(patch.slideIndex) - 1;
      if (idx < 0 || idx >= deck.slides.length) {
        throw new Error(`slideIndex ${patch.slideIndex} out of range (1..${deck.slides.length})`);
      }
      const target = deck.slides[idx];
      if (patch.background) target.background = patch.background;
      if (patch.notes !== undefined) target.notes = String(patch.notes ?? '');

      if (Array.isArray(patch.elements)) {
        target.elements = patch.elements.map((el, k) => normalizeSlideElement(el, idx + 1, k + 1, target.background));
      } else if (patch.title || patch.bullets || patch.table) {
        const rebuilt = materializeSlideSpec({ ...patch, background: target.background, notes: target.notes }, idx + 1);
        target.elements = rebuilt.elements;
      }

      if (Array.isArray(patch.patchElements)) {
        for (const ep of patch.patchElements) {
          const found = target.elements.find((e) => e.id === ep.id);
          if (found) {
            if (Array.isArray(ep.paragraphs)) {
              found.paragraphs = normalizeParagraphs(ep.paragraphs);
              found.text = ep.text === undefined ? legacyParagraphText(found.paragraphs) : String(ep.text);
            } else if (ep.text !== undefined) {
              found.text = String(ep.text);
              delete found.paragraphs;
            }
            if (ep.x !== undefined) found.x = Number(ep.x);
            if (ep.y !== undefined) found.y = Number(ep.y);
            if (ep.w !== undefined) found.w = Number(ep.w);
            if (ep.h !== undefined) found.h = Number(ep.h);
            if (ep.rotate !== undefined) found.rotate = Number(ep.rotate);
            if (ep.rows !== undefined) found.rows = ep.rows;
            if (ep.shapeType !== undefined) delete found.geometry;
            if (ep.type !== undefined && ep.type !== found.type) delete found.connector;
            for (const field of ['type', 'shapeType', 'geometry', 'connector', 'flipH', 'flipV', 'src']) {
              if (ep[field] !== undefined) found[field] = ep[field];
            }
            if (ep.style) updateElementStyle(found, ep.style);
          } else {
            target.elements.push(normalizeSlideElement(ep, idx + 1, target.elements.length + 1, target.background));
          }
        }
      }
    }

    duplicateSources = findDuplicateSources();
    // 2. Delete slides (descending so indices stay valid)
    const delSorted = [...new Set(deleteSlideIndices.map(Number))].filter((n) => n >= 1).sort((a, b) => b - a);
    for (const sNum of delSorted) {
      if (sNum <= deck.slides.length) deck.slides.splice(sNum - 1, 1);
    }

    // 3. Add slides
    for (const addSpec of addSlides) {
      const built = materializeSlideSpec(addSpec, deck.slides.length + 1);
      if (Number.isSafeInteger(addSpec.insertAt) && addSpec.insertAt >= 1 && addSpec.insertAt <= deck.slides.length + 1) {
        deck.slides.splice(addSpec.insertAt - 1, 0, built);
      } else {
        deck.slides.push(built);
      }
    }

  }

  const tails = new Map();
  for (const source of duplicateSources) {
    const index = deck.slides.indexOf(tails.get(source) || source);
    const copy = structuredClone(source);
    deck.slides.splice(index < 0 ? deck.slides.length : index + 1, 0, copy);
    tails.set(source, copy);
  }
  if (!Array.isArray(replaceAllSlides) && Array.isArray(reorderSlides) && reorderSlides.length === deck.slides.length) {
    deck.slides = reorderSlides.map((oneBased) => deck.slides[oneBased - 1]).filter(Boolean);
  }

  if (deck.slides.length === 0) {
    deck.slides.push(materializeSlideSpec({ title: deck.title, subtitle: 'Created with MarkPilot Studio' }, 1));
  }

  // Re-index cleanly
  deck.slides.forEach((s, i) => {
    s.index = i + 1;
    s.id = `slide-${i + 1}`;
  });

  await writePptxDeck(canon, deck);
  const afterRead = await readPptx(canon);

  return {
    filePath: canon,
    baseRevision: beforeRev,
    revision: afterRead.revision,
    beforeBytes,
    afterBytes: afterRead.rawBytes,
    beforePreview,
    afterPreview: afterRead.preview,
    deck: afterRead.deck,
  };
}

function materializeSlideSpec(spec, slideNum) {
  const bg = spec.background || (spec.template === 'cover' ? '#0F172A' : '#FFFFFF');
  const dark = isDarkHex(bg);

  if (Array.isArray(spec.elements) && spec.elements.length > 0) {
    return {
      id: `slide-${slideNum}`,
      index: slideNum,
      background: bg,
      notes: String(spec.notes ?? ''),
      elements: spec.elements.map((el, k) => normalizeSlideElement(el, slideNum, k + 1, bg)),
    };
  }

  const elements = [];
  let seq = 1;

  if (spec.template === 'cover' || (slideNum === 1 && spec.subtitle && !spec.bullets && !spec.table)) {
    elements.push({
      id: `el-${slideNum}-${seq++}`,
      type: 'shape',
      shapeType: 'roundRect',
      x: 64,
      y: 72,
      w: 112,
      h: 8,
      rotate: 0,
      text: '',
      style: { fill: '#38BDF8', stroke: 'transparent', strokeWidth: 0, borderRadius: 4 },
    });
    elements.push({
      id: `el-${slideNum}-${seq++}`,
      type: 'text',
      x: 64,
      y: 116,
      w: 832,
      h: 130,
      rotate: 0,
      text: String(spec.title || 'Presentation Title'),
      style: {
        fill: 'transparent',
        color: dark ? '#F8FAFC' : '#0F172A',
        fontSize: 44,
        bold: true,
        align: 'left',
      },
    });
    if (spec.subtitle) {
      elements.push({
        id: `el-${slideNum}-${seq++}`,
        type: 'text',
        x: 64,
        y: 264,
        w: 780,
        h: 96,
        rotate: 0,
        text: String(spec.subtitle),
        style: {
          fill: 'transparent',
          color: dark ? '#94A3B8' : '#475569',
          fontSize: 22,
          bold: false,
          align: 'left',
        },
      });
    }
  } else {
    if (spec.title) {
      elements.push({
        id: `el-${slideNum}-${seq++}`,
        type: 'text',
        x: 56,
        y: 36,
        w: 848,
        h: 58,
        rotate: 0,
        text: String(spec.title),
        style: {
          fill: 'transparent',
          color: dark ? '#F8FAFC' : '#0F172A',
          fontSize: 30,
          bold: true,
          align: 'left',
        },
      });
      elements.push({
        id: `el-${slideNum}-${seq++}`,
        type: 'shape',
        shapeType: 'rect',
        x: 56,
        y: 98,
        w: 848,
        h: 3,
        rotate: 0,
        text: '',
        style: { fill: dark ? '#334155' : '#E2E8F0', stroke: 'transparent', strokeWidth: 0 },
      });
    }

    let bodyY = spec.title ? 122 : 56;
    if (spec.subtitle) {
      elements.push({
        id: `el-${slideNum}-${seq++}`,
        type: 'text',
        x: 56,
        y: bodyY,
        w: 848,
        h: 40,
        rotate: 0,
        text: String(spec.subtitle),
        style: {
          fill: 'transparent',
          color: dark ? '#94A3B8' : '#475569',
          fontSize: 18,
          italic: true,
          align: 'left',
        },
      });
      bodyY += 48;
    }

    if (Array.isArray(spec.bullets) && spec.bullets.length > 0) {
      const bulletText = spec.bullets.map((b) => `• ${String(b).replace(/^[•\-*]\s*/, '')}`).join('\n\n');
      elements.push({
        id: `el-${slideNum}-${seq++}`,
        type: 'text',
        x: 56,
        y: bodyY,
        w: spec.table ? 400 : 848,
        h: 500 - bodyY,
        rotate: 0,
        text: bulletText,
        style: {
          fill: 'transparent',
          color: dark ? '#E2E8F0' : '#1E293B',
          fontSize: 20,
          align: 'left',
        },
      });
    }

    if (Array.isArray(spec.table) && spec.table.length > 0) {
      const tableX = Array.isArray(spec.bullets) && spec.bullets.length > 0 ? 476 : 56;
      const tableW = Array.isArray(spec.bullets) && spec.bullets.length > 0 ? 428 : 848;
      elements.push({
        id: `el-${slideNum}-${seq++}`,
        type: 'table',
        x: tableX,
        y: bodyY,
        w: tableW,
        h: Math.min(340, spec.table.length * 46 + 16),
        rotate: 0,
        rows: spec.table.map((r) => r.map((c) => (typeof c === 'object' && c !== null ? c : { text: String(c ?? '') }))),
        style: { fontSize: 15, borderColor: '#CBD5E1' },
      });
    }
  }

  return {
    id: `slide-${slideNum}`,
    index: slideNum,
    background: bg,
    notes: String(spec.notes ?? ''),
    elements,
  };
}

function normalizeSlideElement(el, slideNum, seq, bg) {
  const dark = isDarkHex(bg);
  const connector = el.connector || el.type === 'connector';
  const paragraphs = Array.isArray(el.paragraphs) ? normalizeParagraphs(el.paragraphs) : undefined;
  return {
    id: el.id || `el-${slideNum}-${seq}`,
    type: el.type || (el.rows ? 'table' : el.src ? 'image' : el.shapeType ? 'shape' : 'text'),
    shapeType: el.shapeType || 'rect',
    x: Number(el.x ?? 60),
    y: Number(el.y ?? 60),
    w: Number(el.w ?? 320),
    h: Number(el.h ?? 80),
    rotate: Number(el.rotate ?? 0),
    text: el.text !== undefined ? String(el.text) : paragraphs ? legacyParagraphText(paragraphs) : '',
    ...(paragraphs ? { paragraphs } : {}),
    ...(connector ? { connector: true, flipH: !!el.flipH, flipV: !!el.flipV } : {}),
    ...(el.geometry ? { geometry: el.geometry } : {}),
    src: el.src || undefined,
    rows: el.rows || undefined,
    style: {
      fill: el.style?.fill ?? (el.type === 'shape' ? '#E0F2FE' : 'transparent'),
      stroke: el.style?.stroke ?? (el.type === 'shape' || connector ? '#38BDF8' : 'transparent'),
      strokeWidth: Number(el.style?.strokeWidth ?? (el.type === 'shape' || connector ? 2 : 0)),
      color: el.style?.color ?? (dark ? '#F8FAFC' : '#0F172A'),
      fontSize: Number(el.style?.fontSize ?? 20),
      bold: !!el.style?.bold,
      italic: !!el.style?.italic,
      align: el.style?.align || 'left',
      borderRadius: Number(el.style?.borderRadius ?? 0),
      ...(el.style?.fontFamily ? { fontFamily: el.style.fontFamily } : {}),
      ...(el.style?.beginArrowType ? { beginArrowType: el.style.beginArrowType } : {}),
      ...(el.style?.endArrowType ? { endArrowType: el.style.endArrowType } : {}),
    },
  };
}

export function formatPptxPreview(deck) {
  const lines = [`# Presentation: ${deck.title} (${deck.layout}, ${deck.slides.length} slides)\n`];
  for (const s of deck.slides) {
    lines.push(`## Slide ${s.index} (bg: ${s.background})`);
    for (const el of s.elements || []) {
      if (el.type === 'table') {
        lines.push(`- **[${el.id} · table @ (${el.x},${el.y} ${el.w}x${el.h})]**`);
        for (const r of el.rows || []) {
          lines.push('  | ' + r.map((c) => String(c.text ?? '').replace(/\n/g, ' ')).join(' | ') + ' |');
        }
      } else if (el.type === 'image') {
        lines.push(`- **[${el.id} · image @ (${el.x},${el.y} ${el.w}x${el.h})]**`);
      } else {
        const txt = String(el.text || '').replace(/\n/g, ' ↵ ');
        lines.push(`- **[${el.id} · ${el.type}${el.type === 'shape' ? ':' + el.shapeType : ''} @ (${el.x},${el.y} ${el.w}x${el.h})]**: ${txt || '(shape)'}`);
      }
    }
    if (s.notes) {
      lines.push(`> Speaker Notes: ${s.notes.replace(/\n/g, ' ')}`);
    }
    lines.push('');
  }
  return lines.join('\n');
}
