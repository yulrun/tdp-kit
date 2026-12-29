/**
 * Pure TypeScript OOXML DrawingML worksheet drawing parser & serializer
 * (`xl/drawings/drawing*.xml`).
 *
 * Supports `twoCellAnchor`, `oneCellAnchor`, `absoluteAnchor`, `sp`, `cxnSp`,
 * `grpSp` (recursive flattening into normalized `groupSubBox`), and
 * `mc:AlternateContent` unwrapping. Zero React / DOM imports.
 */

import type { Document, Element, Node } from '@xmldom/xmldom';
import type { OpcPackage } from '../../../formats/vsdx/opcPackage';
import type {
  SDrawingAnchor,
  SDrawingArrowEnd,
  SDrawingCellPoint,
  SDrawingDashStyle,
  SDrawingFill,
  SDrawingGroupSubBox,
  SDrawingShape,
  SDrawingStroke,
  SParseWarning,
} from '../../../../types/sheets';
import { normalizeArgbToHex } from './builtinFormats';

const XDR_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const DRAWINGML_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const XML_HEADER = '<?xml version="1.0" encoding="utf-8" standalone="yes"?>';

const LINE_PRESET_RE = /^(?:line|lineInv|straightConnector\d*|bentConnector\d*|curvedConnector\d*)$/i;

const SCHEME_SLOT_INDEX: Readonly<Record<string, number>> = {
  lt1: 0,
  bg1: 0,
  dk1: 1,
  tx1: 1,
  lt2: 2,
  bg2: 2,
  dk2: 3,
  tx2: 3,
  accent1: 4,
  accent2: 5,
  accent3: 6,
  accent4: 7,
  accent5: 8,
  accent6: 9,
  hlink: 10,
  folHlink: 11,
};

const PRESET_COLORS: Readonly<Record<string, string>> = {
  black: '#000000',
  white: '#FFFFFF',
  red: '#FF0000',
  green: '#008000',
  blue: '#0000FF',
  yellow: '#FFFF00',
  cyan: '#00FFFF',
  magenta: '#FF00FF',
  gray: '#808080',
  grey: '#808080',
  darkGray: '#A9A9A9',
  darkGrey: '#A9A9A9',
  lightGray: '#D3D3D3',
  lightGrey: '#D3D3D3',
  silver: '#C0C0C0',
  maroon: '#800000',
  navy: '#000080',
  olive: '#808000',
  purple: '#800080',
  teal: '#008080',
  orange: '#FFA500',
  darkRed: '#8B0000',
  darkGreen: '#006400',
  darkBlue: '#00008B',
  lightBlue: '#ADD8E6',
  lightGreen: '#90EE90',
  gold: '#FFD700',
  brown: '#A52A2A',
  pink: '#FFC0CB',
  coral: '#FF7F50',
  crimson: '#DC143C',
  indigo: '#4B0082',
  lime: '#00FF00',
  slateGray: '#708090',
  steelBlue: '#4682B4',
  transparent: '#FFFFFF',
};

const VALID_DASH_STYLES = new Set<SDrawingDashStyle>([
  'solid',
  'sysDot',
  'sysDash',
  'dash',
  'dashDot',
  'lgDash',
  'lgDashDot',
  'lgDashDotDot',
  'dot',
]);

const VALID_ARROW_TYPES = new Set<SDrawingArrowEnd['type']>([
  'none',
  'triangle',
  'stealth',
  'diamond',
  'oval',
  'arrow',
]);

interface ResolvedColor {
  color: string;
  opacity?: number;
}

function isElement(node: Node): node is Element {
  return node.nodeType === 1;
}

function getLocalName(el: Element): string {
  if (el.localName) return el.localName;
  const colon = el.tagName.indexOf(':');
  return colon >= 0 ? el.tagName.slice(colon + 1) : el.tagName;
}

function childElements(parent: Element, localName?: string): Element[] {
  const out: Element[] = [];
  const list = parent.childNodes;
  for (let i = 0; i < list.length; i += 1) {
    const node = list.item(i);
    if (!node || !isElement(node)) continue;
    if (!localName || getLocalName(node) === localName) {
      out.push(node);
    }
  }
  return out;
}

function firstChildElement(parent: Element, localName: string): Element | undefined {
  const list = parent.childNodes;
  for (let i = 0; i < list.length; i += 1) {
    const node = list.item(i);
    if (!node || !isElement(node)) continue;
    if (getLocalName(node) === localName) {
      return node;
    }
  }
  return undefined;
}

function parseIntAttr(raw: string | null | undefined, fallback = 0): number {
  if (raw === null || raw === undefined || raw.trim() === '') return fallback;
  const n = Number(raw);
  return Number.isFinite(n) ? Math.round(n) : fallback;
}

function parseNumAttr(raw: string | null | undefined): number | undefined {
  if (raw === null || raw === undefined || raw.trim() === '') return undefined;
  const n = Number(raw);
  return Number.isFinite(n) ? n : undefined;
}

function parseBoolAttr(raw: string | null | undefined): boolean {
  if (!raw) return false;
  return raw === '1' || raw.toLowerCase() === 'true';
}

function childIntText(parent: Element, localName: string, fallback = 0): number {
  const el = firstChildElement(parent, localName);
  if (!el) return fallback;
  const txt = el.textContent ?? '';
  const n = Number(txt.trim());
  return Number.isFinite(n) ? Math.round(n) : fallback;
}

function clampByte(v: number): number {
  return Math.max(0, Math.min(255, Math.round(v)));
}

function rgbToHex(r: number, g: number, b: number): string {
  const h = (n: number) => clampByte(n).toString(16).padStart(2, '0').toUpperCase();
  return `#${h(r)}${h(g)}${h(b)}`;
}

function hexToRgb(hex: string): [number, number, number] {
  const clean = hex.replace(/^#/, '');
  return [
    parseInt(clean.slice(0, 2), 16),
    parseInt(clean.slice(2, 4), 16),
    parseInt(clean.slice(4, 6), 16),
  ];
}

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  const rn = r / 255;
  const gn = g / 255;
  const bn = b / 255;
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h = 0;
  switch (max) {
    case rn:
      h = (gn - bn) / d + (gn < bn ? 6 : 0);
      break;
    case gn:
      h = (bn - rn) / d + 2;
      break;
    default:
      h = (rn - gn) / d + 4;
      break;
  }
  return [h / 6, s, l];
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) {
    const v = clampByte(l * 255);
    return [v, v, v];
  }
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const hue2rgb = (tIn: number): number => {
    let t = tIn;
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  return [
    clampByte(hue2rgb(h + 1 / 3) * 255),
    clampByte(hue2rgb(h) * 255),
    clampByte(hue2rgb(h - 1 / 3) * 255),
  ];
}

function applyDrawingColorModifiers(
  baseHex: string,
  colorEl: Element,
): ResolvedColor {
  let [r, g, b] = hexToRgb(baseHex);
  let opacity: number | undefined;

  for (const mod of childElements(colorEl)) {
    const name = getLocalName(mod);
    const val = parseNumAttr(mod.getAttribute('val'));
    if (val === undefined) continue;
    const f = val / 100000;

    if (name === 'alpha') {
      opacity = Math.max(0, Math.min(1, f));
    } else if (name === 'tint') {
      // DrawingML tint: factor toward white (1 - f)
      const amount = Math.max(0, Math.min(1, f));
      r = clampByte(r * amount + 255 * (1 - amount));
      g = clampByte(g * amount + 255 * (1 - amount));
      b = clampByte(b * amount + 255 * (1 - amount));
    } else if (name === 'shade') {
      // DrawingML shade: factor toward black (f)
      const amount = Math.max(0, Math.min(1, f));
      r = clampByte(r * amount);
      g = clampByte(g * amount);
      b = clampByte(b * amount);
    } else if (name === 'lumMod') {
      const [h, s, l] = rgbToHsl(r, g, b);
      const nextL = Math.max(0, Math.min(1, l * f));
      [r, g, b] = hslToRgb(h, s, nextL);
    } else if (name === 'lumOff') {
      const [h, s, l] = rgbToHsl(r, g, b);
      const nextL = Math.max(0, Math.min(1, l + f));
      [r, g, b] = hslToRgb(h, s, nextL);
    }
  }

  return {
    color: rgbToHex(r, g, b),
    ...(opacity !== undefined && opacity < 1 ? { opacity: Math.round(opacity * 1000) / 1000 } : {}),
  };
}

function resolveColorContainer(
  parent: Element | undefined,
  themeColors: readonly string[],
): ResolvedColor | undefined {
  if (!parent) return undefined;

  const srgb = firstChildElement(parent, 'srgbClr');
  if (srgb) {
    const hex = normalizeArgbToHex(srgb.getAttribute('val'));
    if (hex) return applyDrawingColorModifiers(hex, srgb);
  }

  const scheme = firstChildElement(parent, 'schemeClr');
  if (scheme) {
    const key = scheme.getAttribute('val') ?? '';
    const slot = SCHEME_SLOT_INDEX[key];
    const hex =
      slot !== undefined && slot < themeColors.length ? themeColors[slot] : undefined;
    if (hex) return applyDrawingColorModifiers(hex, scheme);
  }

  const sys = firstChildElement(parent, 'sysClr');
  if (sys) {
    const hex =
      normalizeArgbToHex(sys.getAttribute('lastClr')) ??
      normalizeArgbToHex(sys.getAttribute('val'));
    if (hex) return applyDrawingColorModifiers(hex, sys);
  }

  const prst = firstChildElement(parent, 'prstClr');
  if (prst) {
    const name = prst.getAttribute('val') ?? '';
    const hex = PRESET_COLORS[name] ?? PRESET_COLORS[name.toLowerCase()];
    if (hex) return applyDrawingColorModifiers(hex, prst);
  }

  return undefined;
}

function parseCellPoint(el: Element): SDrawingCellPoint {
  return {
    col: Math.max(0, childIntText(el, 'col', 0)),
    colOffEmu: childIntText(el, 'colOff', 0),
    row: Math.max(0, childIntText(el, 'row', 0)),
    rowOffEmu: childIntText(el, 'rowOff', 0),
  };
}

function parseArrowEnd(el: Element | undefined): SDrawingArrowEnd | undefined {
  if (!el) return undefined;
  const rawType = el.getAttribute('type') ?? 'none';
  const type = (VALID_ARROW_TYPES.has(rawType as SDrawingArrowEnd['type'])
    ? rawType
    : 'none') as SDrawingArrowEnd['type'];
  if (type === 'none') return undefined;

  const wRaw = el.getAttribute('w');
  const lRaw = el.getAttribute('len');
  const width = wRaw === 'sm' || wRaw === 'med' || wRaw === 'lg' ? wRaw : undefined;
  const length = lRaw === 'sm' || lRaw === 'med' || lRaw === 'lg' ? lRaw : undefined;
  return {
    type,
    ...(width ? { width } : {}),
    ...(length ? { length } : {}),
  };
}

function parseShapeStyle(
  shapeEl: Element,
  spPr: Element | undefined,
  preset: string,
  themeColors: readonly string[],
): { stroke?: SDrawingStroke; fill?: SDrawingFill; styleFontColor?: string } {
  const styleEl = firstChildElement(shapeEl, 'style');
  const isLineLike = LINE_PRESET_RE.test(preset);

  // Explicit direct children of <a:spPr> ONLY (never descend into <a:extLst> -> <a14:hiddenFill>!)
  const explicitSolidFill = spPr ? firstChildElement(spPr, 'solidFill') : undefined;
  const explicitNoFill = spPr ? firstChildElement(spPr, 'noFill') : undefined;
  const lnEl = spPr ? firstChildElement(spPr, 'ln') : undefined;

  // Fill resolution
  let fill: SDrawingFill | undefined;
  if (explicitNoFill) {
    fill = { type: 'none' };
  } else if (explicitSolidFill) {
    const resolved = resolveColorContainer(explicitSolidFill, themeColors);
    fill = resolved
      ? {
          type: 'solid',
          color: resolved.color,
          ...(resolved.opacity !== undefined ? { opacity: resolved.opacity } : {}),
        }
      : { type: 'none' };
  } else {
    const fillRef = styleEl ? firstChildElement(styleEl, 'fillRef') : undefined;
    const fillIdx = parseIntAttr(fillRef?.getAttribute('idx'), 0);
    if (fillRef && fillIdx > 0 && !isLineLike) {
      const resolved = resolveColorContainer(fillRef, themeColors);
      if (resolved) {
        fill = {
          type: 'solid',
          color: resolved.color,
          ...(resolved.opacity !== undefined ? { opacity: resolved.opacity } : {}),
        };
      }
    }
    if (!fill && isLineLike) {
      fill = { type: 'none' };
    }
  }

  // Stroke resolution
  let stroke: SDrawingStroke | undefined;
  if (lnEl) {
    const nextStroke: SDrawingStroke = {};
    const wAttr = parseNumAttr(lnEl.getAttribute('w'));
    if (wAttr !== undefined) nextStroke.widthEmu = wAttr;

    const capAttr = lnEl.getAttribute('cap');
    if (capAttr === 'flat' || capAttr === 'rnd' || capAttr === 'sq') {
      nextStroke.cap = capAttr;
    }

    if (firstChildElement(lnEl, 'round')) {
      nextStroke.join = 'round';
      // Default round cap on lines/connectors when cap is omitted so 1px T-junctions seal cleanly
      if (!nextStroke.cap && isLineLike) {
        nextStroke.cap = 'rnd';
      }
    } else if (firstChildElement(lnEl, 'bevel')) {
      nextStroke.join = 'bevel';
    } else if (firstChildElement(lnEl, 'miter')) {
      nextStroke.join = 'miter';
    }

    const prstDash = firstChildElement(lnEl, 'prstDash')?.getAttribute('val');
    if (prstDash && VALID_DASH_STYLES.has(prstDash as SDrawingDashStyle)) {
      nextStroke.dash = prstDash as SDrawingDashStyle;
    }

    const headEnd = parseArrowEnd(firstChildElement(lnEl, 'headEnd'));
    const tailEnd = parseArrowEnd(firstChildElement(lnEl, 'tailEnd'));
    if (headEnd) nextStroke.headEnd = headEnd;
    if (tailEnd) nextStroke.tailEnd = tailEnd;

    const lnNoFill = firstChildElement(lnEl, 'noFill');
    const lnSolidFill = firstChildElement(lnEl, 'solidFill');
    if (lnNoFill) {
      nextStroke.noLine = true;
    } else if (lnSolidFill) {
      const resolved = resolveColorContainer(lnSolidFill, themeColors);
      if (resolved) {
        nextStroke.color = resolved.color;
        if (resolved.opacity !== undefined) nextStroke.opacity = resolved.opacity;
      }
    } else {
      const lnRef = styleEl ? firstChildElement(styleEl, 'lnRef') : undefined;
      const lnIdx = parseIntAttr(lnRef?.getAttribute('idx'), 0);
      if (lnRef && lnIdx > 0) {
        const resolved = resolveColorContainer(lnRef, themeColors);
        if (resolved) {
          nextStroke.color = resolved.color;
          if (resolved.opacity !== undefined) nextStroke.opacity = resolved.opacity;
        }
      }
    }

    stroke = nextStroke;
  } else {
    const lnRef = styleEl ? firstChildElement(styleEl, 'lnRef') : undefined;
    const lnIdx = parseIntAttr(lnRef?.getAttribute('idx'), 0);
    if (lnRef && lnIdx > 0) {
      const resolved = resolveColorContainer(lnRef, themeColors);
      if (resolved) {
        stroke = {
          color: resolved.color,
          ...(resolved.opacity !== undefined ? { opacity: resolved.opacity } : {}),
        };
      }
    }
  }

  // Style font color fallback
  let styleFontColor: string | undefined;
  const fontRef = styleEl ? firstChildElement(styleEl, 'fontRef') : undefined;
  if (fontRef) {
    styleFontColor = resolveColorContainer(fontRef, themeColors)?.color;
  }

  return { stroke, fill, styleFontColor };
}

function parseAdjustValues(prstGeom: Element | undefined): Record<string, number> | undefined {
  if (!prstGeom) return undefined;
  const avLst = firstChildElement(prstGeom, 'avLst');
  if (!avLst) return undefined;
  const result: Record<string, number> = {};
  let hasAny = false;
  for (const gd of childElements(avLst, 'gd')) {
    const name = gd.getAttribute('name');
    const fmla = gd.getAttribute('fmla') ?? '';
    if (!name) continue;
    const match = fmla.trim().match(/^val\s+(-?\d+(?:\.\d+)?)$/i);
    if (match) {
      result[name] = Number(match[1]);
      hasAny = true;
    }
  }
  return hasAny ? result : undefined;
}

function parseTxBody(
  txBody: Element | undefined,
  themeColors: readonly string[],
  styleFontColor?: string,
): {
  text?: string;
  textColor?: string;
  fontSizePt?: number;
  fontFamily?: string;
  textAlign?: 'left' | 'center' | 'right';
  verticalAlign?: 'top' | 'middle' | 'bottom';
} {
  if (!txBody) return {};

  let verticalAlign: 'top' | 'middle' | 'bottom' | undefined;
  const bodyPr = firstChildElement(txBody, 'bodyPr');
  const vAnchor = bodyPr?.getAttribute('anchor');
  if (vAnchor === 't') verticalAlign = 'top';
  else if (vAnchor === 'ctr') verticalAlign = 'middle';
  else if (vAnchor === 'b') verticalAlign = 'bottom';

  let textAlign: 'left' | 'center' | 'right' | undefined;
  let fontSizePt: number | undefined;
  let fontFamily: string | undefined;
  let textColor: string | undefined;
  const paragraphTexts: string[] = [];

  for (const p of childElements(txBody, 'p')) {
    if (!textAlign) {
      const pPr = firstChildElement(p, 'pPr');
      const algn = pPr?.getAttribute('algn');
      if (algn === 'l') textAlign = 'left';
      else if (algn === 'ctr') textAlign = 'center';
      else if (algn === 'r') textAlign = 'right';
    }

    let pText = '';
    for (const child of childElements(p)) {
      const tag = getLocalName(child);
      if (tag === 'r') {
        const rPr = firstChildElement(child, 'rPr');
        if (rPr) {
          if (fontSizePt === undefined) {
            const sz = parseNumAttr(rPr.getAttribute('sz'));
            if (sz !== undefined && sz > 0) fontSizePt = sz / 100;
          }
          if (!fontFamily) {
            const latin = firstChildElement(rPr, 'latin');
            const tf = latin?.getAttribute('typeface');
            if (tf) fontFamily = tf;
          }
          if (!textColor) {
            const rSolid = firstChildElement(rPr, 'solidFill');
            textColor = resolveColorContainer(rSolid, themeColors)?.color;
          }
        }
        const t = firstChildElement(child, 't');
        if (t?.textContent) pText += t.textContent;
      } else if (tag === 'br') {
        pText += '\n';
      } else if (tag === 'fld') {
        const t = firstChildElement(child, 't');
        if (t?.textContent) pText += t.textContent;
      }
    }
    paragraphTexts.push(pText);
  }

  const joined = paragraphTexts.join('\n');
  if (!joined) return {};

  return {
    text: joined,
    ...(textColor ?? styleFontColor ? { textColor: textColor ?? styleFontColor } : {}),
    ...(fontSizePt !== undefined ? { fontSizePt } : {}),
    ...(fontFamily ? { fontFamily } : {}),
    ...(textAlign ? { textAlign } : {}),
    ...(verticalAlign ? { verticalAlign } : {}),
  };
}

function getXfrmMetrics(xfrm: Element | undefined): {
  x: number;
  y: number;
  cx: number;
  cy: number;
  chX: number;
  chY: number;
  chCx: number;
  chCy: number;
  flipH: boolean;
  flipV: boolean;
  rotationDeg?: number;
} {
  if (!xfrm) {
    return { x: 0, y: 0, cx: 0, cy: 0, chX: 0, chY: 0, chCx: 0, chCy: 0, flipH: false, flipV: false };
  }
  const off = firstChildElement(xfrm, 'off');
  const ext = firstChildElement(xfrm, 'ext');
  const chOff = firstChildElement(xfrm, 'chOff');
  const chExt = firstChildElement(xfrm, 'chExt');
  const rotRaw = parseNumAttr(xfrm.getAttribute('rot'));
  const rotationDeg = rotRaw !== undefined && rotRaw !== 0 ? rotRaw / 60000 : undefined;

  return {
    x: parseIntAttr(off?.getAttribute('x'), 0),
    y: parseIntAttr(off?.getAttribute('y'), 0),
    cx: parseIntAttr(ext?.getAttribute('cx'), 0),
    cy: parseIntAttr(ext?.getAttribute('cy'), 0),
    chX: parseIntAttr(chOff?.getAttribute('x'), 0),
    chY: parseIntAttr(chOff?.getAttribute('y'), 0),
    chCx: parseIntAttr(chExt?.getAttribute('cx'), 0),
    chCy: parseIntAttr(chExt?.getAttribute('cy'), 0),
    flipH: parseBoolAttr(xfrm.getAttribute('flipH')),
    flipV: parseBoolAttr(xfrm.getAttribute('flipV')),
    ...(rotationDeg !== undefined ? { rotationDeg } : {}),
  };
}

function combineSubBox(parent: SDrawingGroupSubBox, local: SDrawingGroupSubBox): SDrawingGroupSubBox {
  const pw = parent.u1 - parent.u0;
  const ph = parent.v1 - parent.v0;
  return {
    u0: parent.u0 + local.u0 * pw,
    v0: parent.v0 + local.v0 * ph,
    u1: parent.u0 + local.u1 * pw,
    v1: parent.v0 + local.v1 * ph,
  };
}

function isShapeNodeName(tag: string): boolean {
  return tag === 'sp' || tag === 'cxnSp' || tag === 'grpSp';
}

function isAnchorNodeName(tag: string): boolean {
  return tag === 'twoCellAnchor' || tag === 'oneCellAnchor' || tag === 'absoluteAnchor';
}

function unwrapAlternateContentAnchor(acEl: Element): Element[] {
  for (const choice of childElements(acEl, 'Choice')) {
    const anchors = childElements(choice).filter((c) => isAnchorNodeName(getLocalName(c)));
    if (anchors.length > 0) return anchors;
  }
  const fallback = firstChildElement(acEl, 'Fallback');
  if (fallback) {
    return childElements(fallback).filter((c) => isAnchorNodeName(getLocalName(c)));
  }
  return [];
}

function unwrapAlternateContent(acEl: Element): Element | undefined {
  for (const choice of childElements(acEl, 'Choice')) {
    const candidate = childElements(choice).find((c) => isShapeNodeName(getLocalName(c)));
    if (candidate) return candidate;
  }
  const fallback = firstChildElement(acEl, 'Fallback');
  if (fallback) {
    return childElements(fallback).find((c) => isShapeNodeName(getLocalName(c)));
  }
  return undefined;
}

function parseSingleShapeNode(
  node: Element,
  anchor: SDrawingAnchor,
  themeColors: readonly string[],
  out: SDrawingShape[],
  seqRef: { value: number },
  parentSubBox?: SDrawingGroupSubBox,
): void {
  const tag = getLocalName(node);

  if (tag === 'AlternateContent') {
    const unwrapped = unwrapAlternateContent(node);
    if (unwrapped) {
      parseSingleShapeNode(unwrapped, anchor, themeColors, out, seqRef, parentSubBox);
    }
    return;
  }

  if (tag === 'grpSp') {
    const grpSpPr = firstChildElement(node, 'grpSpPr');
    const grpXfrm = grpSpPr ? firstChildElement(grpSpPr, 'xfrm') : undefined;
    const gm = getXfrmMetrics(grpXfrm);
    const chW = gm.chCx > 0 ? gm.chCx : gm.cx;
    const chH = gm.chCy > 0 ? gm.chCy : gm.cy;
    const baseBox: SDrawingGroupSubBox = parentSubBox ?? { u0: 0, v0: 0, u1: 1, v1: 1 };

    for (const child of childElements(node)) {
      const cTag = getLocalName(child);
      const effectiveChild =
        cTag === 'AlternateContent' ? unwrapAlternateContent(child) : child;
      if (!effectiveChild) continue;
      const eTag = getLocalName(effectiveChild);
      if (!isShapeNodeName(eTag)) continue;

      const childPr =
        eTag === 'grpSp'
          ? firstChildElement(effectiveChild, 'grpSpPr')
          : firstChildElement(effectiveChild, 'spPr');
      const childXfrm = getXfrmMetrics(childPr ? firstChildElement(childPr, 'xfrm') : undefined);

      let localU0 = chW > 0 ? (childXfrm.x - gm.chX) / chW : 0;
      let localV0 = chH > 0 ? (childXfrm.y - gm.chY) / chH : 0;
      let localU1 = chW > 0 ? (childXfrm.x - gm.chX + childXfrm.cx) / chW : 1;
      let localV1 = chH > 0 ? (childXfrm.y - gm.chY + childXfrm.cy) / chH : 1;

      if (gm.flipH) {
        const nextU0 = 1 - localU1;
        const nextU1 = 1 - localU0;
        localU0 = nextU0;
        localU1 = nextU1;
      }
      if (gm.flipV) {
        const nextV0 = 1 - localV1;
        const nextV1 = 1 - localV0;
        localV0 = nextV0;
        localV1 = nextV1;
      }

      const subBox = combineSubBox(baseBox, {
        u0: localU0,
        v0: localV0,
        u1: localU1,
        v1: localV1,
      });

      const prevLen = out.length;
      parseSingleShapeNode(effectiveChild, anchor, themeColors, out, seqRef, subBox);
      // Propagate group flip to emitted leaf shapes so diagonal lines/arrows orient correctly
      if (gm.flipH || gm.flipV) {
        for (let i = prevLen; i < out.length; i += 1) {
          if (gm.flipH) out[i].flipH = !out[i].flipH;
          if (gm.flipV) out[i].flipV = !out[i].flipV;
        }
      }
    }
    return;
  }

  if (tag !== 'sp' && tag !== 'cxnSp') return;

  const isConnector = tag === 'cxnSp';
  const nvPr = isConnector
    ? firstChildElement(node, 'nvCxnSpPr')
    : firstChildElement(node, 'nvSpPr');
  const cNvPr = nvPr ? firstChildElement(nvPr, 'cNvPr') : undefined;
  const rawId = cNvPr?.getAttribute('id');
  const id = rawId && rawId.trim() !== '' ? `shape-${rawId}` : `shape-auto-${seqRef.value++}`;
  const name = cNvPr?.getAttribute('name') || undefined;
  const hidden = parseBoolAttr(cNvPr?.getAttribute('hidden'));

  const spPr = firstChildElement(node, 'spPr');
  const xfrm = spPr ? firstChildElement(spPr, 'xfrm') : undefined;
  // IMPORTANT: On twoCellAnchor, NEVER override anchor cell coordinates from xfrm off/ext!
  // Only read flipH, flipV, and rotationDeg from xfrm.
  const xfrmMetrics = getXfrmMetrics(xfrm);

  const prstGeom = spPr ? firstChildElement(spPr, 'prstGeom') : undefined;
  const preset = prstGeom?.getAttribute('prst') || (isConnector ? 'straightConnector1' : 'rect');
  const adjustValues = parseAdjustValues(prstGeom);

  const { stroke, fill, styleFontColor } = parseShapeStyle(node, spPr, preset, themeColors);
  const txBody = parseTxBody(firstChildElement(node, 'txBody'), themeColors, styleFontColor);

  const shape: SDrawingShape = {
    id,
    ...(name ? { name } : {}),
    kind: isConnector ? 'connector' : 'shape',
    preset,
    anchor,
    ...(parentSubBox ? { groupSubBox: { ...parentSubBox } } : {}),
    ...(xfrmMetrics.flipH ? { flipH: true } : {}),
    ...(xfrmMetrics.flipV ? { flipV: true } : {}),
    ...(xfrmMetrics.rotationDeg !== undefined ? { rotationDeg: xfrmMetrics.rotationDeg } : {}),
    ...(adjustValues ? { adjustValues } : {}),
    ...(stroke ? { stroke } : {}),
    ...(fill ? { fill } : {}),
    ...txBody,
    ...(hidden ? { hidden: true } : {}),
  };

  out.push(shape);
}

/**
 * Parses an OOXML worksheet drawing part (`xl/drawings/drawing*.xml`) into
 * canonical `SDrawingShape[]`.
 */
export function parseWorksheetDrawing(
  pkg: OpcPackage,
  drawingPartPath: string,
  themeColors: readonly string[],
  warnings: SParseWarning[],
): SDrawingShape[] {
  let doc: Document | undefined;
  try {
    doc = pkg.getXml(drawingPartPath);
  } catch (err) {
    warnings.push({
      code: 'XLSX_DRAWING_XML',
      message: `Failed to parse drawing XML: ${err instanceof Error ? err.message : String(err)}`,
      context: drawingPartPath,
    });
    return [];
  }
  const root = doc?.documentElement;
  if (!root) return [];

  const shapes: SDrawingShape[] = [];
  const seqRef = { value: 1 };

  const anchorElements: Element[] = [];
  for (const child of childElements(root)) {
    const tag = getLocalName(child);
    if (tag === 'AlternateContent') {
      anchorElements.push(...unwrapAlternateContentAnchor(child));
    } else if (isAnchorNodeName(tag)) {
      anchorElements.push(child);
    }
  }

  for (const anchorEl of anchorElements) {
    const anchorTag = getLocalName(anchorEl);
    let anchor: SDrawingAnchor | undefined;

    if (anchorTag === 'twoCellAnchor') {
      const fromEl = firstChildElement(anchorEl, 'from');
      const toEl = firstChildElement(anchorEl, 'to');
      if (!fromEl || !toEl) continue;
      const editAsAttr = anchorEl.getAttribute('editAs');
      const editAs =
        editAsAttr === 'twoCell' || editAsAttr === 'oneCell' || editAsAttr === 'absolute'
          ? editAsAttr
          : undefined;
      anchor = {
        type: 'twoCell',
        from: parseCellPoint(fromEl),
        to: parseCellPoint(toEl),
        ...(editAs ? { editAs } : {}),
      };
    } else if (anchorTag === 'oneCellAnchor') {
      const fromEl = firstChildElement(anchorEl, 'from');
      const extEl = firstChildElement(anchorEl, 'ext');
      if (!fromEl || !extEl) continue;
      anchor = {
        type: 'oneCell',
        from: parseCellPoint(fromEl),
        widthEmu: parseIntAttr(extEl.getAttribute('cx'), 0),
        heightEmu: parseIntAttr(extEl.getAttribute('cy'), 0),
      };
    } else if (anchorTag === 'absoluteAnchor') {
      const posEl = firstChildElement(anchorEl, 'pos');
      const extEl = firstChildElement(anchorEl, 'ext');
      if (!posEl || !extEl) continue;
      anchor = {
        type: 'absolute',
        xEmu: parseIntAttr(posEl.getAttribute('x'), 0),
        yEmu: parseIntAttr(posEl.getAttribute('y'), 0),
        widthEmu: parseIntAttr(extEl.getAttribute('cx'), 0),
        heightEmu: parseIntAttr(extEl.getAttribute('cy'), 0),
      };
    } else {
      continue;
    }

    for (const child of childElements(anchorEl)) {
      const cTag = getLocalName(child);
      if (isShapeNodeName(cTag) || cTag === 'AlternateContent') {
        parseSingleShapeNode(child, anchor, themeColors, shapes, seqRef);
      }
    }
  }

  return shapes;
}

function escapeXml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function hexNoHash(color: string | undefined, fallback = '000000'): string {
  if (!color) return fallback;
  const clean = color.replace(/^#/, '').toUpperCase();
  return /^[0-9A-F]{6}$/.test(clean) ? clean : fallback;
}

function serializeColorXml(color: string | undefined, opacity?: number): string {
  const hex = hexNoHash(color);
  if (opacity !== undefined && opacity < 1) {
    const alphaVal = Math.max(0, Math.min(100000, Math.round(opacity * 100000)));
    return `<a:srgbClr val="${hex}"><a:alpha val="${alphaVal}"/></a:srgbClr>`;
  }
  return `<a:srgbClr val="${hex}"/>`;
}

function serializeCellPoint(tag: 'from' | 'to', pt: SDrawingCellPoint): string {
  return (
    `<xdr:${tag}>` +
    `<xdr:col>${Math.max(0, Math.round(pt.col))}</xdr:col>` +
    `<xdr:colOff>${Math.round(pt.colOffEmu)}</xdr:colOff>` +
    `<xdr:row>${Math.max(0, Math.round(pt.row))}</xdr:row>` +
    `<xdr:rowOff>${Math.round(pt.rowOffEmu)}</xdr:rowOff>` +
    `</xdr:${tag}>`
  );
}

function serializeArrowXml(tag: 'headEnd' | 'tailEnd', end?: SDrawingArrowEnd): string {
  if (!end || end.type === 'none') return `<a:${tag}/>`;
  const attrs = [`type="${end.type}"`];
  if (end.width) attrs.push(`w="${end.width}"`);
  if (end.length) attrs.push(`len="${end.length}"`);
  return `<a:${tag} ${attrs.join(' ')}/>`;
}

/**
 * Serializes canonical `SDrawingShape[]` into a valid OOXML `<xdr:wsDr>` XML document.
 */
export function buildWorksheetDrawingXml(shapes: readonly SDrawingShape[]): string {
  const items: string[] = [];

  shapes.forEach((shape, idx) => {
    const numericIdMatch = shape.id.match(/(\d+)$/);
    const numericId = numericIdMatch ? numericIdMatch[1] : String(idx + 1);
    const name = shape.name ?? `${shape.preset} ${idx + 1}`;
    const hiddenAttr = shape.hidden ? ' hidden="1"' : '';

    const xfrmAttrs: string[] = [];
    if (shape.flipH) xfrmAttrs.push('flipH="1"');
    if (shape.flipV) xfrmAttrs.push('flipV="1"');
    if (shape.rotationDeg !== undefined && shape.rotationDeg !== 0) {
      xfrmAttrs.push(`rot="${Math.round(shape.rotationDeg * 60000)}"`);
    }
    const xfrmOpen = xfrmAttrs.length > 0 ? `<a:xfrm ${xfrmAttrs.join(' ')}>` : '<a:xfrm>';

    const avLst = shape.adjustValues && Object.keys(shape.adjustValues).length > 0
      ? `<a:avLst>${Object.entries(shape.adjustValues)
          .map(([k, v]) => `<a:gd name="${escapeXml(k)}" fmla="val ${v}"/>`)
          .join('')}</a:avLst>`
      : '<a:avLst/>';

    let fillXml = '';
    if (shape.fill?.type === 'none') {
      fillXml = '<a:noFill/>';
    } else if (shape.fill?.type === 'solid' && shape.fill.color) {
      fillXml = `<a:solidFill>${serializeColorXml(shape.fill.color, shape.fill.opacity)}</a:solidFill>`;
    }

    let lnXml = '';
    if (shape.stroke) {
      const lnAttrs: string[] = [];
      if (shape.stroke.widthEmu !== undefined) {
        lnAttrs.push(`w="${Math.max(0, Math.round(shape.stroke.widthEmu))}"`);
      }
      if (shape.stroke.cap) {
        lnAttrs.push(`cap="${shape.stroke.cap}"`);
      }
      const lnParts: string[] = [];
      if (shape.stroke.noLine) {
        lnParts.push('<a:noFill/>');
      } else if (shape.stroke.color) {
        lnParts.push(`<a:solidFill>${serializeColorXml(shape.stroke.color, shape.stroke.opacity)}</a:solidFill>`);
      }
      if (shape.stroke.dash && shape.stroke.dash !== 'solid') {
        lnParts.push(`<a:prstDash val="${shape.stroke.dash}"/>`);
      }
      if (shape.stroke.join === 'round') lnParts.push('<a:round/>');
      else if (shape.stroke.join === 'bevel') lnParts.push('<a:bevel/>');
      else if (shape.stroke.join === 'miter') lnParts.push('<a:miter/>');
      lnParts.push(serializeArrowXml('headEnd', shape.stroke.headEnd));
      lnParts.push(serializeArrowXml('tailEnd', shape.stroke.tailEnd));

      const lnOpen = lnAttrs.length > 0 ? `<a:ln ${lnAttrs.join(' ')}>` : '<a:ln>';
      lnXml = `${lnOpen}${lnParts.join('')}</a:ln>`;
    }

    const spPr =
      `<xdr:spPr>` +
      `${xfrmOpen}<a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm>` +
      `<a:prstGeom prst="${escapeXml(shape.preset)}">${avLst}</a:prstGeom>` +
      fillXml +
      lnXml +
      `</xdr:spPr>`;

    let txBodyXml = '';
    if (shape.text !== undefined && shape.text !== '') {
      const bodyAnchor =
        shape.verticalAlign === 'top'
          ? ' anchor="t"'
          : shape.verticalAlign === 'middle'
            ? ' anchor="ctr"'
            : shape.verticalAlign === 'bottom'
              ? ' anchor="b"'
              : '';
      const pAlgn =
        shape.textAlign === 'left'
          ? ' algn="l"'
          : shape.textAlign === 'center'
            ? ' algn="ctr"'
            : shape.textAlign === 'right'
              ? ' algn="r"'
              : '';
      const rPrAttrs: string[] = [];
      if (shape.fontSizePt !== undefined && shape.fontSizePt > 0) {
        rPrAttrs.push(`sz="${Math.round(shape.fontSizePt * 100)}"`);
      }
      const rPrChildren: string[] = [];
      if (shape.textColor) {
        rPrChildren.push(`<a:solidFill>${serializeColorXml(shape.textColor)}</a:solidFill>`);
      }
      if (shape.fontFamily) {
        rPrChildren.push(`<a:latin typeface="${escapeXml(shape.fontFamily)}"/>`);
      }
      const rPr =
        rPrChildren.length > 0
          ? `<a:rPr${rPrAttrs.length ? ` ${rPrAttrs.join(' ')}` : ''}>${rPrChildren.join('')}</a:rPr>`
          : `<a:rPr${rPrAttrs.length ? ` ${rPrAttrs.join(' ')}` : ''}/>`;
      const paragraphs = shape.text.split(/\r?\n/).map(
        (line) =>
          `<a:p>${pAlgn ? `<a:pPr${pAlgn}/>` : ''}<a:r>${rPr}<a:t>${escapeXml(line)}</a:t></a:r></a:p>`,
      );
      txBodyXml = `<xdr:txBody><a:bodyPr${bodyAnchor}/><a:lstStyle/>${paragraphs.join('')}</xdr:txBody>`;
    }

    const shapeBody =
      shape.kind === 'connector'
        ? `<xdr:cxnSp macro="">` +
          `<xdr:nvCxnSpPr><xdr:cNvPr id="${escapeXml(numericId)}" name="${escapeXml(name)}"${hiddenAttr}/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>` +
          spPr +
          `</xdr:cxnSp>`
        : `<xdr:sp macro="" textlink="">` +
          `<xdr:nvSpPr><xdr:cNvPr id="${escapeXml(numericId)}" name="${escapeXml(name)}"${hiddenAttr}/><xdr:cNvSpPr/></xdr:nvSpPr>` +
          spPr +
          txBodyXml +
          `</xdr:sp>`;

    if (shape.anchor.type === 'twoCell') {
      const editAsAttr = shape.anchor.editAs ? ` editAs="${shape.anchor.editAs}"` : '';
      items.push(
        `<xdr:twoCellAnchor${editAsAttr}>` +
          serializeCellPoint('from', shape.anchor.from) +
          serializeCellPoint('to', shape.anchor.to) +
          shapeBody +
          `<xdr:clientData/></xdr:twoCellAnchor>`,
      );
    } else if (shape.anchor.type === 'oneCell') {
      items.push(
        `<xdr:oneCellAnchor>` +
          serializeCellPoint('from', shape.anchor.from) +
          `<xdr:ext cx="${Math.round(shape.anchor.widthEmu)}" cy="${Math.round(shape.anchor.heightEmu)}"/>` +
          shapeBody +
          `<xdr:clientData/></xdr:oneCellAnchor>`,
      );
    } else {
      items.push(
        `<xdr:absoluteAnchor>` +
          `<xdr:pos x="${Math.round(shape.anchor.xEmu)}" y="${Math.round(shape.anchor.yEmu)}"/>` +
          `<xdr:ext cx="${Math.round(shape.anchor.widthEmu)}" cy="${Math.round(shape.anchor.heightEmu)}"/>` +
          shapeBody +
          `<xdr:clientData/></xdr:absoluteAnchor>`,
      );
    }
  });

  return (
    `${XML_HEADER}\n` +
    `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${DRAWINGML_NS}">` +
    items.join('') +
    `</xdr:wsDr>`
  );
}
