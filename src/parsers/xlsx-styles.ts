import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { XMLParser } from 'fast-xml-parser';

export interface XlsxCellStyle {
  bg?: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontSize?: number;
  fontFamily?: string;
  hAlign?: 'left' | 'center' | 'right' | 'justify';
  vAlign?: 'top' | 'middle' | 'bottom';
  wrap?: boolean;
  indent?: number;
  bt?: string;
  br?: string;
  bb?: string;
  bl?: string;
}

export interface SheetStyleSlice {
  styled: boolean;
  colWidths: number[];
  hiddenCols: number[];
  defaultRowHeightPx: number;
  rowHeights: Array<number | null>;
  hiddenRowFlags: boolean[];
  styles: Record<string, XlsxCellStyle>;
  cellStyleIds: Array<Array<number | null>>;
}

interface ParsedSheetStyleData {
  colWidthsPx: number[];
  hiddenCols: Set<number>;
  defaultRowHeightPx: number;
  rowHeightsPx: Map<number, number>;
  hiddenRows: Set<number>;
  cellStyleMap: Map<string, number>; // `${r}:${c}` -> xfIndex (0-based)
}

interface ParsedWorkbookStyles {
  cellXfs: XlsxCellStyle[];
  sheetsByName: Map<string, string>; // sheet name -> zip path
  sheetCache: Map<string, ParsedSheetStyleData>;
  zip: JSZip;
}

const MAX_STYLE_CACHE_ENTRIES = 4;
const styleWorkbookCache = new Map<string, ParsedWorkbookStyles>();

const xmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  trimValues: false,
  parseTagValue: false,
  removeNSPrefix: false,
});

// Standard OOXML indexed color palette (indices 0..63)
const INDEXED_COLORS: string[] = [
  '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF',
  '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF',
  '#800000', '#008000', '#000080', '#808000', '#800080', '#008080', '#C0C0C0', '#808080',
  '#9999FF', '#993366', '#FFFFCC', '#CCFFFF', '#660066', '#FF8080', '#0066CC', '#CCCCFF',
  '#000080', '#FF00FF', '#FFFF00', '#00FFFF', '#800080', '#800000', '#008080', '#0000FF',
  '#00CCFF', '#CCFFFF', '#CCFFCC', '#FFFF99', '#99CCFF', '#FF99CC', '#CC99FF', '#FFCC99',
  '#3366FF', '#33CCCC', '#99CC00', '#FFCC00', '#FF9900', '#FF6600', '#666699', '#969696',
  '#003366', '#339966', '#003300', '#333300', '#993300', '#993366', '#333399', '#333333',
];

// Default Office theme colors fallback if theme1.xml is missing
const DEFAULT_THEME_COLORS: string[] = [
  '#FFFFFF', // 0: lt1
  '#000000', // 1: dk1
  '#E7E6E6', // 2: lt2
  '#44546A', // 3: dk2
  '#4472C4', // 4: accent1
  '#ED7D31', // 5: accent2
  '#A5A5A5', // 6: accent3
  '#FFC000', // 7: accent4
  '#5B9BD5', // 8: accent5
  '#70AD47', // 9: accent6
  '#0563C1', // 10: hlink
  '#954F72', // 11: folHlink
];

function toArray<T>(val: T | T[] | undefined | null): T[] {
  if (val === undefined || val === null) return [];
  return Array.isArray(val) ? val : [val];
}

function isXmlFlagTrue(node: unknown): boolean {
  if (node === undefined || node === null) return false;
  if (typeof node === 'object') {
    const v = (node as Record<string, unknown>)['@_val'];
    if (v === undefined || v === null) return true;
    const s = String(v).trim().toLowerCase();
    return s !== '0' && s !== 'false' && s !== 'none';
  }
  const s = String(node).trim().toLowerCase();
  return s !== '0' && s !== 'false' && s !== 'none';
}

function normalizeHex6(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const clean = raw.trim().replace(/^#/, '');
  if (/^[0-9a-f]{8}$/i.test(clean)) {
    return `#${clean.slice(2).toUpperCase()}`;
  }
  if (/^[0-9a-f]{6}$/i.test(clean)) {
    return `#${clean.toUpperCase()}`;
  }
  if (/^[0-9a-f]{3}$/i.test(clean)) {
    return `#${clean[0]}${clean[0]}${clean[1]}${clean[1]}${clean[2]}${clean[2]}`.toUpperCase();
  }
  return undefined;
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
  if (max === rn) h = (gn - bn) / d + (gn < bn ? 6 : 0);
  else if (max === gn) h = (bn - rn) / d + 2;
  else h = (rn - gn) / d + 4;
  return [h / 6, s, l];
}

function hue2rgb(p: number, q: number, t: number): number {
  let tt = t;
  if (tt < 0) tt += 1;
  if (tt > 1) tt -= 1;
  if (tt < 1 / 6) return p + (q - p) * 6 * tt;
  if (tt < 1 / 2) return q;
  if (tt < 2 / 3) return p + (q - p) * (2 / 3 - tt) * 6;
  return p;
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) {
    const v = Math.round(l * 255);
    return [v, v, v];
  }
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  return [
    Math.round(hue2rgb(p, q, h + 1 / 3) * 255),
    Math.round(hue2rgb(p, q, h) * 255),
    Math.round(hue2rgb(p, q, h - 1 / 3) * 255),
  ];
}

function clampByte(n: number): number {
  return Math.max(0, Math.min(255, Math.round(n)));
}

function applyTint(hex: string, tint: number): string {
  if (!Number.isFinite(tint) || tint === 0) return hex;
  const clean = hex.replace(/^#/, '');
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  const [h, s, l] = rgbToHsl(r, g, b);
  // Exact OOXML tint formula (ECMA-376)
  const nl = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  const [nr, ng, nb] = hslToRgb(h, s, Math.max(0, Math.min(1, nl)));
  return `#${clampByte(nr).toString(16).padStart(2, '0')}${clampByte(ng).toString(16).padStart(2, '0')}${clampByte(nb).toString(16).padStart(2, '0')}`.toUpperCase();
}

function extractThemeColor(node: any): string | undefined {
  if (!node || typeof node !== 'object') return undefined;
  if (node['a:srgbClr']?.['@_val']) {
    return normalizeHex6(String(node['a:srgbClr']['@_val']));
  }
  if (node['a:sysClr']?.['@_lastClr']) {
    return normalizeHex6(String(node['a:sysClr']['@_lastClr']));
  }
  if (node['a:sysClr']?.['@_val']) {
    const val = String(node['a:sysClr']['@_val']);
    if (val === 'windowText') return '#000000';
    if (val === 'window') return '#FFFFFF';
  }
  return undefined;
}

function parseThemeColors(themeXml: string | undefined): string[] {
  const colors = [...DEFAULT_THEME_COLORS];
  if (!themeXml) return colors;
  try {
    const parsed = xmlParser.parse(themeXml);
    const clrScheme =
      parsed?.['a:theme']?.['a:themeElements']?.['a:clrScheme'] ||
      parsed?.theme?.themeElements?.clrScheme;
    if (!clrScheme) return colors;
    // OOXML swaps lt1/dk1 (0/1) and lt2/dk2 (2/3) relative to schema order
    const keys = [
      'a:lt1',
      'a:dk1',
      'a:lt2',
      'a:dk2',
      'a:accent1',
      'a:accent2',
      'a:accent3',
      'a:accent4',
      'a:accent5',
      'a:accent6',
      'a:hlink',
      'a:folHlink',
    ];
    for (let i = 0; i < keys.length; i++) {
      const hex = extractThemeColor(clrScheme[keys[i]]);
      if (hex) colors[i] = hex;
    }
  } catch {
    // Keep defaults on malformed theme XML
  }
  return colors;
}

function resolveColorNode(
  node: any,
  themeColors: string[],
  customIndexed: string[] | null,
  fallback?: string,
): string | undefined {
  if (!node || typeof node !== 'object') return fallback;
  let hex: string | undefined;
  if (node['@_rgb']) {
    const rawRgb = String(node['@_rgb']).trim();
    // Excel/openpyxl both use the last 6 hex digits; alpha byte "00" is still opaque in spreadsheets.
    hex = normalizeHex6(rawRgb);
  } else if (node['@_theme'] !== undefined) {
    const idx = Number(node['@_theme']);
    if (Number.isInteger(idx) && idx >= 0 && idx < themeColors.length) {
      hex = themeColors[idx];
    }
  } else if (node['@_indexed'] !== undefined) {
    const idx = Number(node['@_indexed']);
    if (idx === 64 || idx === 65) {
      return fallback;
    }
    const palette = customIndexed && customIndexed.length > idx ? customIndexed : INDEXED_COLORS;
    if (Number.isInteger(idx) && idx >= 0 && idx < palette.length) {
      hex = palette[idx];
    }
  } else if (node['@_auto'] !== undefined && isXmlFlagTrue(node['@_auto'])) {
    return fallback;
  }

  if (!hex) return fallback;

  if (node['@_tint'] !== undefined) {
    const tint = Number(node['@_tint']);
    if (Number.isFinite(tint) && tint !== 0) {
      hex = applyTint(hex, tint);
    }
  }
  return hex;
}

function mapFontFamily(name: string | undefined): string | undefined {
  if (!name) return undefined;
  const clean = name.trim();
  if (!clean) return undefined;
  const lower = clean.toLowerCase();
  const quoted = `"${clean.replace(/"/g, '')}"`;
  if (lower.includes('yahei') || clean.includes('雅黑')) {
    return `${quoted}, "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC", sans-serif`;
  }
  if (lower.includes('simsun') || lower.includes('nsimsun') || clean.includes('宋体')) {
    return `${quoted}, "Songti SC", "STSong", "Noto Serif CJK SC", serif`;
  }
  if (lower.includes('simhei') || clean.includes('黑体')) {
    return `${quoted}, "Heiti SC", "PingFang SC", sans-serif`;
  }
  if (lower.includes('kaiti') || clean.includes('楷体')) {
    return `${quoted}, "Kaiti SC", "STKaiti", serif`;
  }
  if (lower.includes('fangsong') || clean.includes('仿宋')) {
    return `${quoted}, "STFangsong", "FangSong", serif`;
  }
  if (lower.includes('dengxian') || clean.includes('等线')) {
    return `${quoted}, "PingFang SC", "Helvetica Neue", sans-serif`;
  }
  if (lower.includes('times')) {
    return `${quoted}, "Times New Roman", Times, serif`;
  }
  if (lower.includes('consolas') || lower.includes('courier') || lower.includes('mono')) {
    return `${quoted}, ui-monospace, SFMono-Regular, Menlo, monospace`;
  }
  return `${quoted}, "PingFang SC", "Helvetica Neue", Arial, sans-serif`;
}

function mapBorderEdge(
  edge: any,
  themeColors: string[],
  customIndexed: string[] | null,
): string | undefined {
  if (!edge || typeof edge !== 'object') return undefined;
  const styleAttr = String(edge['@_style'] || '').trim();
  if (!styleAttr || styleAttr === 'none') return undefined;
  const color = resolveColorNode(edge.color, themeColors, customIndexed, '#000000') || '#000000';
  switch (styleAttr) {
    case 'thin':
    case 'hair':
      return `1px solid ${color}`;
    case 'medium':
      return `2px solid ${color}`;
    case 'thick':
      return `3px solid ${color}`;
    case 'double':
      return `3px double ${color}`;
    case 'dotted':
      return `1px dotted ${color}`;
    case 'dashed':
    case 'dashDot':
    case 'dashDotDot':
    case 'slantDashDot':
      return `1px dashed ${color}`;
    case 'mediumDashed':
    case 'mediumDashDot':
    case 'mediumDashDotDot':
      return `2px dashed ${color}`;
    default:
      return `1px solid ${color}`;
  }
}

function resolveWorksheetZipPath(target: string): string {
  const clean = target.replace(/^\/+/, '');
  if (clean.startsWith('xl/')) return clean;
  return path.posix.normalize(path.posix.join('xl', clean));
}

function parseCellXfs(
  stylesXml: string | undefined,
  themeColors: string[],
): XlsxCellStyle[] {
  if (!stylesXml) return [];
  try {
    const parsed = xmlParser.parse(stylesXml);
    const ss = parsed?.styleSheet || parsed?.['x:styleSheet'];
    if (!ss) return [];

    // Custom indexed color overrides if present
    let customIndexed: string[] | null = null;
    const rgbColors = toArray(ss?.colors?.indexedColors?.rgbColor);
    if (rgbColors.length > 0) {
      customIndexed = [...INDEXED_COLORS];
      rgbColors.forEach((entry: any, idx: number) => {
        const hex = normalizeHex6(entry?.['@_rgb']);
        if (hex && idx < customIndexed!.length) customIndexed![idx] = hex;
      });
    }

    const fonts = toArray(ss?.fonts?.font).map((f: any) => {
      const sz = f?.sz?.['@_val'] !== undefined ? Number(f.sz['@_val']) : undefined;
      const fontName = f?.name?.['@_val'] !== undefined ? String(f.name['@_val']) : undefined;
      return {
        bold: isXmlFlagTrue(f?.b),
        italic: isXmlFlagTrue(f?.i),
        underline: isXmlFlagTrue(f?.u),
        strike: isXmlFlagTrue(f?.strike),
        fontSize: sz && Number.isFinite(sz) && sz > 0 ? sz : undefined,
        fontFamily: mapFontFamily(fontName),
        color: resolveColorNode(f?.color, themeColors, customIndexed),
      };
    });

    const fills = toArray(ss?.fills?.fill).map((fl: any) => {
      const pf = fl?.patternFill;
      if (!pf) return undefined;
      const pType = String(pf['@_patternType'] || '').trim().toLowerCase();
      if (!pType || pType === 'none') return undefined;
      if (pType === 'solid') {
        return resolveColorNode(pf.fgColor, themeColors, customIndexed);
      }
      if (pType === 'gray125') return '#E5E7EB';
      if (pType === 'gray0625') return '#F3F4F6';
      return (
        resolveColorNode(pf.fgColor, themeColors, customIndexed) ||
        resolveColorNode(pf.bgColor, themeColors, customIndexed)
      );
    });

    const borders = toArray(ss?.borders?.border).map((bd: any) => ({
      bt: mapBorderEdge(bd?.top, themeColors, customIndexed),
      br: mapBorderEdge(bd?.right, themeColors, customIndexed),
      bb: mapBorderEdge(bd?.bottom, themeColors, customIndexed),
      bl: mapBorderEdge(bd?.left, themeColors, customIndexed),
    }));

    return toArray(ss?.cellXfs?.xf).map((xf: any) => {
      const style: XlsxCellStyle = {};
      const fontId = Number(xf?.['@_fontId']);
      if (Number.isInteger(fontId) && fonts[fontId]) {
        const f = fonts[fontId];
        if (f.bold) style.bold = true;
        if (f.italic) style.italic = true;
        if (f.underline) style.underline = true;
        if (f.strike) style.strike = true;
        if (f.fontSize) style.fontSize = f.fontSize;
        if (f.fontFamily) style.fontFamily = f.fontFamily;
        if (f.color) style.color = f.color;
      }

      const fillId = Number(xf?.['@_fillId']);
      if (Number.isInteger(fillId) && fills[fillId]) {
        style.bg = fills[fillId];
      }

      const borderId = Number(xf?.['@_borderId']);
      if (Number.isInteger(borderId) && borders[borderId]) {
        const b = borders[borderId];
        if (b.bt) style.bt = b.bt;
        if (b.br) style.br = b.br;
        if (b.bb) style.bb = b.bb;
        if (b.bl) style.bl = b.bl;
      }

      const align = xf?.alignment;
      if (align && typeof align === 'object') {
        const h = String(align['@_horizontal'] || '').trim().toLowerCase();
        if (h === 'left' || h === 'center' || h === 'right' || h === 'justify') {
          style.hAlign = h;
        } else if (h === 'centercontinuous' || h === 'distributed') {
          style.hAlign = 'center';
        }
        const v = String(align['@_vertical'] || '').trim().toLowerCase();
        if (v === 'top' || v === 'bottom') {
          style.vAlign = v;
        } else if (v === 'center' || v === 'distributed' || v === 'justify') {
          style.vAlign = 'middle';
        }
        if (isXmlFlagTrue(align['@_wrapText'])) {
          style.wrap = true;
        }
        const indent = Number(align['@_indent']);
        if (Number.isFinite(indent) && indent > 0) {
          style.indent = Math.min(indent, 12);
        }
      }
      return style;
    });
  } catch {
    return [];
  }
}

function colRefToIndex(ref: string): number {
  let col = 0;
  for (let i = 0; i < ref.length; i++) {
    const code = ref.charCodeAt(i);
    if (code >= 65 && code <= 90) {
      col = col * 26 + (code - 64);
    } else if (code >= 97 && code <= 122) {
      col = col * 26 + (code - 96);
    } else {
      break;
    }
  }
  return col - 1;
}

function readAttr(tagXml: string, name: string): string | undefined {
  const re = new RegExp(`\\b${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`);
  const m = tagXml.match(re);
  return m ? (m[1] ?? m[2]) : undefined;
}

function excelColWidthToPx(widthChars: number): number {
  if (!Number.isFinite(widthChars) || widthChars <= 0) return 0;
  // Standard Excel approximation: ~7px per character + 5px padding
  return Math.max(24, Math.min(600, Math.round(widthChars * 7.2 + 6)));
}

function ptToPx(pt: number): number {
  if (!Number.isFinite(pt) || pt <= 0) return 0;
  return Math.max(12, Math.min(480, Math.round((pt * 4) / 3)));
}

function parseWorksheetStyleXml(
  sheetXml: string,
  maxDisplayCols: number,
): ParsedSheetStyleData {
  let defaultColWidthPx = excelColWidthToPx(9);
  let defaultRowHeightPx = ptToPx(15);

  const sfpMatch = sheetXml.match(/<sheetFormatPr\b[^>]*>/);
  if (sfpMatch) {
    const dcw = Number(readAttr(sfpMatch[0], 'defaultColWidth'));
    if (Number.isFinite(dcw) && dcw > 0) {
      defaultColWidthPx = excelColWidthToPx(dcw);
    }
    const drh = Number(readAttr(sfpMatch[0], 'defaultRowHeight'));
    if (Number.isFinite(drh) && drh > 0) {
      defaultRowHeightPx = ptToPx(drh);
    }
  }

  const colWidthsPx: number[] = new Array(maxDisplayCols).fill(defaultColWidthPx);
  const hiddenCols = new Set<number>();

  const colsMatch = sheetXml.match(/<cols\b[^>]*>([\s\S]*?)<\/cols>/);
  if (colsMatch) {
    const colRe = /<col\b[^>]*\/?>/g;
    let cm: RegExpExecArray | null;
    while ((cm = colRe.exec(colsMatch[1])) !== null) {
      const tag = cm[0];
      const min = Number(readAttr(tag, 'min'));
      const max = Number(readAttr(tag, 'max'));
      if (!Number.isInteger(min) || !Number.isInteger(max) || min < 1) continue;
      const hidden = readAttr(tag, 'hidden');
      const isHidden = hidden === '1' || hidden === 'true';
      const widthVal = Number(readAttr(tag, 'width'));
      const px =
        isHidden
          ? 0
          : Number.isFinite(widthVal) && widthVal > 0
            ? excelColWidthToPx(widthVal)
            : defaultColWidthPx;
      const start = Math.max(0, min - 1);
      const end = Math.min(maxDisplayCols - 1, max - 1);
      for (let c = start; c <= end; c++) {
        colWidthsPx[c] = px;
        if (isHidden) hiddenCols.add(c);
      }
    }
  }

  const rowHeightsPx = new Map<number, number>();
  const hiddenRows = new Set<number>();
  const cellStyleMap = new Map<string, number>();

  const sdStart = sheetXml.indexOf('<sheetData');
  const sdEnd = sheetXml.indexOf('</sheetData>');
  if (sdStart !== -1 && sdEnd !== -1 && sdEnd > sdStart) {
    const sdXml = sheetXml.slice(sdStart, sdEnd);
    const rowRe = /<row\b([^>]*)>([\s\S]*?)<\/row>|<row\b([^>]*)\/>/g;
    let rm: RegExpExecArray | null;
    let fallbackRow = 0;
    while ((rm = rowRe.exec(sdXml)) !== null) {
      const attrs = rm[1] ?? rm[3] ?? '';
      const body = rm[2] ?? '';
      const rAttr = Number(readAttr(`<row ${attrs}>`, 'r'));
      const rowIdx =
        Number.isInteger(rAttr) && rAttr >= 1 ? rAttr - 1 : fallbackRow;
      fallbackRow = rowIdx + 1;

      const hidden = readAttr(`<row ${attrs}>`, 'hidden');
      if (hidden === '1' || hidden === 'true') {
        hiddenRows.add(rowIdx);
      }
      const htAttr = Number(readAttr(`<row ${attrs}>`, 'ht'));
      if (Number.isFinite(htAttr) && htAttr > 0) {
        rowHeightsPx.set(rowIdx, ptToPx(htAttr));
      }

      if (!body) continue;
      const cellOpenRe = /<c\b[^>]*\/?>/g;
      let cellMatch: RegExpExecArray | null;
      let fallbackCol = 0;
      while ((cellMatch = cellOpenRe.exec(body)) !== null) {
        const tag = cellMatch[0];
        const ref = readAttr(tag, 'r');
        const colIdx = ref ? colRefToIndex(ref) : fallbackCol;
        fallbackCol = colIdx + 1;
        if (colIdx < 0 || colIdx >= maxDisplayCols) continue;
        const sAttr = readAttr(tag, 's');
        if (sAttr !== undefined) {
          const xfIdx = Number(sAttr);
          if (Number.isInteger(xfIdx) && xfIdx > 0) {
            cellStyleMap.set(`${rowIdx}:${colIdx}`, xfIdx);
          }
        }
      }
    }
  }

  return {
    colWidthsPx,
    hiddenCols,
    defaultRowHeightPx,
    rowHeightsPx,
    hiddenRows,
    cellStyleMap,
  };
}

export function invalidateWorkbookStyleCache(filePath: string): void {
  const prefix = `${path.resolve(filePath).toLowerCase()}|`;
  for (const key of Array.from(styleWorkbookCache.keys())) {
    if (key.toLowerCase().startsWith(prefix)) {
      styleWorkbookCache.delete(key);
    }
  }
}

async function getWorkbookStyles(filePath: string): Promise<ParsedWorkbookStyles | null> {
  const ext = path.extname(filePath).toLowerCase();
  if (ext !== '.xlsx' && ext !== '.xlsm') return null;

  const resolved = path.resolve(filePath);
  const stat = fs.statSync(resolved);
  const cacheKey = `${resolved}|${stat.size}|${stat.mtimeMs}`;
  const cached = styleWorkbookCache.get(cacheKey);
  if (cached) {
    styleWorkbookCache.delete(cacheKey);
    styleWorkbookCache.set(cacheKey, cached);
    return cached;
  }

  const buf = await fs.promises.readFile(resolved);
  const zip = await JSZip.loadAsync(buf);

  const wbXml = await zip.file('xl/workbook.xml')?.async('string');
  const relsXml = await zip.file('xl/_rels/workbook.xml.rels')?.async('string');
  if (!wbXml || !relsXml) return null;

  const wbParsed = xmlParser.parse(wbXml);
  const relsParsed = xmlParser.parse(relsXml);

  const relMap = new Map<string, string>();
  for (const rel of toArray(relsParsed?.Relationships?.Relationship)) {
    const id = String(rel?.['@_Id'] || '');
    const target = String(rel?.['@_Target'] || '');
    if (id && target) {
      relMap.set(id, resolveWorksheetZipPath(target));
    }
  }

  const sheetsByName = new Map<string, string>();
  for (const sh of toArray(wbParsed?.workbook?.sheets?.sheet)) {
    const name = String(sh?.['@_name'] || '');
    const rId = String(sh?.['@_r:id'] || '');
    const zipPath = relMap.get(rId);
    if (name && zipPath) {
      sheetsByName.set(name, zipPath);
    }
  }

  const themeXml = await zip.file('xl/theme/theme1.xml')?.async('string');
  const themeColors = parseThemeColors(themeXml);
  const stylesXml = await zip.file('xl/styles.xml')?.async('string');
  const cellXfs = parseCellXfs(stylesXml, themeColors);

  const entry: ParsedWorkbookStyles = {
    cellXfs,
    sheetsByName,
    sheetCache: new Map(),
    zip,
  };

  styleWorkbookCache.set(cacheKey, entry);
  while (styleWorkbookCache.size > MAX_STYLE_CACHE_ENTRIES) {
    const oldest = styleWorkbookCache.keys().next().value;
    if (oldest !== undefined) styleWorkbookCache.delete(oldest);
    else break;
  }
  return entry;
}

function isStyleNonEmpty(style: XlsxCellStyle | undefined): boolean {
  if (!style) return false;
  return Object.keys(style).length > 0;
}

export async function extractSheetStyleSlice(
  filePath: string,
  sheetName: string,
  rowNumbers: number[],
  totalCols: number,
  maxDisplayCols: number,
  rawMerges?: Array<{ s: { r: number; c: number }; e: { r: number; c: number } }>,
): Promise<SheetStyleSlice | null> {
  try {
    const wbStyles = await getWorkbookStyles(filePath);
    if (!wbStyles) return null;
    const sheetPath = wbStyles.sheetsByName.get(sheetName);
    if (!sheetPath) return null;

    let sheetData = wbStyles.sheetCache.get(sheetName);
    if (!sheetData) {
      const sheetXml = await wbStyles.zip.file(sheetPath)?.async('string');
      if (!sheetXml) return null;
      sheetData = parseWorksheetStyleXml(sheetXml, maxDisplayCols);
      wbStyles.sheetCache.set(sheetName, sheetData);
    }

    const colWidths = sheetData.colWidthsPx.slice(0, totalCols);
    const hiddenCols: number[] = [];
    for (let c = 0; c < totalCols; c++) {
      if (sheetData.hiddenCols.has(c)) hiddenCols.push(c);
    }

    // Build quick lookup for merged outer edges so merged headers get full borders
    const mergeMap = new Map<string, { er: number; ec: number }>();
    if (rawMerges) {
      for (const m of rawMerges) {
        if (m.s.c < totalCols) {
          mergeMap.set(`${m.s.r}:${m.s.c}`, {
            er: m.e.r,
            ec: Math.min(totalCols - 1, m.e.c),
          });
        }
      }
    }

    const styles: Record<string, XlsxCellStyle> = {};
    const syntheticStyleMap = new Map<string, number>();
    let nextSyntheticId = wbStyles.cellXfs.length + 1;

    const rowHeights: Array<number | null> = [];
    const hiddenRowFlags: boolean[] = [];
    const cellStyleIds: Array<Array<number | null>> = [];

    for (let i = 0; i < rowNumbers.length; i++) {
      const r0 = rowNumbers[i] - 1;
      rowHeights.push(sheetData.rowHeightsPx.get(r0) ?? sheetData.defaultRowHeightPx);
      hiddenRowFlags.push(sheetData.hiddenRows.has(r0));

      const rowIds: Array<number | null> = new Array(totalCols).fill(null);
      for (let c = 0; c < totalCols; c++) {
        const key = `${r0}:${c}`;
        const xfIdx = sheetData.cellStyleMap.get(key);
        const merge = mergeMap.get(key);

        if (merge) {
          const base = xfIdx !== undefined ? wbStyles.cellXfs[xfIdx] : undefined;
          const rightIdx = sheetData.cellStyleMap.get(`${r0}:${merge.ec}`);
          const bottomIdx = sheetData.cellStyleMap.get(`${merge.er}:${c}`);
          const rightStyle = rightIdx !== undefined ? wbStyles.cellXfs[rightIdx] : undefined;
          const bottomStyle = bottomIdx !== undefined ? wbStyles.cellXfs[bottomIdx] : undefined;
          const mergedStyle: XlsxCellStyle = { ...(base || {}) };
          if (!mergedStyle.br && rightStyle?.br) mergedStyle.br = rightStyle.br;
          if (!mergedStyle.bb && bottomStyle?.bb) mergedStyle.bb = bottomStyle.bb;

          if (isStyleNonEmpty(mergedStyle)) {
            const sig = JSON.stringify(mergedStyle);
            let id = syntheticStyleMap.get(sig);
            if (id === undefined) {
              id = nextSyntheticId++;
              syntheticStyleMap.set(sig, id);
              styles[String(id)] = mergedStyle;
            }
            rowIds[c] = id;
          }
          continue;
        }

        if (xfIdx !== undefined && isStyleNonEmpty(wbStyles.cellXfs[xfIdx])) {
          const idKey = String(xfIdx);
          if (!styles[idKey]) {
            styles[idKey] = wbStyles.cellXfs[xfIdx];
          }
          rowIds[c] = xfIdx;
        }
      }
      cellStyleIds.push(rowIds);
    }

    return {
      styled: true,
      colWidths,
      hiddenCols,
      defaultRowHeightPx: sheetData.defaultRowHeightPx,
      rowHeights,
      hiddenRowFlags,
      styles,
      cellStyleIds,
    };
  } catch {
    return null;
  }
}
