import type { CellBorderSide, CellStyle } from '../types/workbook.ts';
import { getBuiltinNumFmt } from './xlsxNumberFormat.ts';

const INDEXED_COLORS: Record<number, string> = {
  0: '#000000', 1: '#FFFFFF', 2: '#FF0000', 3: '#00FF00', 4: '#0000FF',
  5: '#FFFF00', 6: '#FF00FF', 7: '#00FFFF', 8: '#000000', 9: '#FFFFFF',
  10: '#FF0000', 11: '#00FF00', 12: '#0000FF', 13: '#FFFF00', 14: '#FF00FF',
  15: '#00FFFF', 16: '#800000', 17: '#008000', 18: '#000080', 19: '#808000',
  22: '#C0C0C0', 23: '#808080', 24: '#9999FF', 27: '#FFFFCC', 40: '#00CCFF',
  43: '#CCFFCC', 44: '#FFFF99', 45: '#99CCFF', 47: '#CC99FF', 50: '#339966',
  64: '#000000', 65: '#FFFFFF',
};

const DEFAULT_THEME_COLORS = [
  '#FFFFFF', '#000000', '#E7E6E6', '#44546A', '#4472C4',
  '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47',
];

export function toArray<T>(val: T | T[] | undefined | null): T[] {
  if (val === undefined || val === null) return [];
  return Array.isArray(val) ? val : [val];
}

function applyTint(hex: string, tint?: number): string {
  if (tint === undefined || tint === 0) return hex;
  const clean = hex.replace('#', '');
  if (clean.length !== 6) return hex;
  const channels = [
    Number.parseInt(clean.slice(0, 2), 16),
    Number.parseInt(clean.slice(2, 4), 16),
    Number.parseInt(clean.slice(4, 6), 16),
  ];
  const adjusted = channels.map((c) => {
    const val = tint < 0 ? c * (1 + tint) : c + (255 - c) * tint;
    return Math.max(0, Math.min(255, Math.round(val)))
      .toString(16)
      .padStart(2, '0');
  });
  return `#${adjusted.join('').toUpperCase()}`;
}

function resolveColorNode(
  node: Record<string, unknown> | undefined,
  themeColors: string[],
): string | undefined {
  if (!node) return undefined;
  if (node['@_auto'] === '1' || node['@_auto'] === 1 || node['@_auto'] === true) {
    return '#000000';
  }
  if (typeof node['@_rgb'] === 'string') {
    const rgb = node['@_rgb'].trim();
    const hex = rgb.length === 8 ? rgb.slice(2) : rgb;
    if (/^[0-9A-Fa-f]{6}$/.test(hex)) return `#${hex.toUpperCase()}`;
  }
  if (node['@_theme'] !== undefined) {
    const idx = Number(node['@_theme']);
    const base = themeColors[idx] ?? DEFAULT_THEME_COLORS[idx] ?? '#000000';
    const tint = node['@_tint'] !== undefined ? Number(node['@_tint']) : undefined;
    return applyTint(base, tint);
  }
  if (node['@_indexed'] !== undefined) {
    const idx = Number(node['@_indexed']);
    if (idx === 64 || idx === 65) return undefined;
    return INDEXED_COLORS[idx];
  }
  return undefined;
}

export function parseThemeColors(themeDoc: Record<string, unknown> | null): string[] {
  const colors = [...DEFAULT_THEME_COLORS];
  if (!themeDoc) return colors;
  const theme = themeDoc['a:theme'] as Record<string, unknown> | undefined;
  const elements = theme?.['a:themeElements'] as Record<string, unknown> | undefined;
  const scheme = elements?.['a:clrScheme'] as Record<string, unknown> | undefined;
  if (!scheme) return colors;
  const slots = [
    'a:lt1', 'a:dk1', 'a:lt2', 'a:dk2', 'a:accent1',
    'a:accent2', 'a:accent3', 'a:accent4', 'a:accent5', 'a:accent6',
  ];
  slots.forEach((slot, idx) => {
    const entry = scheme[slot] as Record<string, unknown> | undefined;
    const srgb = entry?.['a:srgbClr'] as Record<string, unknown> | undefined;
    const sys = entry?.['a:sysClr'] as Record<string, unknown> | undefined;
    const hex = (srgb?.['@_val'] ?? sys?.['@_lastClr']) as string | undefined;
    if (typeof hex === 'string' && /^[0-9A-Fa-f]{6}$/.test(hex)) {
      colors[idx] = `#${hex.toUpperCase()}`;
    }
  });
  return colors;
}

function parseBorderSide(
  side: Record<string, unknown> | undefined,
  themeColors: string[],
): CellBorderSide | undefined {
  const styleRaw = side?.['@_style'];
  if (typeof styleRaw !== 'string' || styleRaw === 'none') return undefined;
  const color = resolveColorNode(side?.color as Record<string, unknown> | undefined, themeColors) ?? '#000000';
  const mapped: CellBorderSide['style'] =
    styleRaw === 'medium' || styleRaw === 'thick' || styleRaw === 'dashed' || styleRaw === 'dotted' || styleRaw === 'double'
      ? styleRaw
      : 'thin';
  return { style: mapped, color };
}

function resolveFillBgColor(fill: Record<string, unknown> | undefined, themeColors: string[]): string | undefined {
  const pFill = fill?.patternFill as Record<string, unknown> | undefined;
  if (!pFill || pFill['@_patternType'] !== 'solid') return undefined;
  return (
    resolveColorNode(pFill.fgColor as Record<string, unknown> | undefined, themeColors) ??
    resolveColorNode(pFill.bgColor as Record<string, unknown> | undefined, themeColors)
  );
}

export interface ParsedStyles {
  cellStyles: CellStyle[];
  numFmtIds: number[];
  dxfStyles: Partial<CellStyle>[];
}

export function parseDxfsXml(
  sheet: Record<string, unknown>,
  themeColors: string[],
): Partial<CellStyle>[] {
  const dxfsNode = sheet.dxfs as Record<string, unknown> | undefined;
  return toArray(dxfsNode?.dxf as Record<string, unknown>[]).map((dxf) => {
    const font = dxf.font as Record<string, unknown> | undefined;
    const fill = dxf.fill as Record<string, unknown> | undefined;
    const border = dxf.border as Record<string, unknown> | undefined;
    const style: Partial<CellStyle> = {};
    const bgColor = resolveFillBgColor(fill, themeColors);
    if (bgColor) style.bgColor = bgColor;
    const fontColor = resolveColorNode(font?.color as Record<string, unknown> | undefined, themeColors);
    if (fontColor) style.fontColor = fontColor;
    if (font?.b !== undefined) style.bold = true;
    if (font?.i !== undefined) style.italic = true;
    const bTop = parseBorderSide(border?.top as Record<string, unknown> | undefined, themeColors);
    const bRight = parseBorderSide(border?.right as Record<string, unknown> | undefined, themeColors);
    const bBottom = parseBorderSide(border?.bottom as Record<string, unknown> | undefined, themeColors);
    const bLeft = parseBorderSide(border?.left as Record<string, unknown> | undefined, themeColors);
    if (bTop) style.borderTop = bTop;
    if (bRight) style.borderRight = bRight;
    if (bBottom) style.borderBottom = bBottom;
    if (bLeft) style.borderLeft = bLeft;
    return style;
  });
}

export function parseStylesXml(
  stylesDoc: Record<string, unknown> | null,
  themeColors: string[],
): ParsedStyles {
  if (!stylesDoc) return { cellStyles: [], numFmtIds: [], dxfStyles: [] };
  const sheet = stylesDoc.styleSheet as Record<string, unknown> | undefined;
  if (!sheet) return { cellStyles: [], numFmtIds: [], dxfStyles: [] };

  const customFmts = new Map<number, string>();
  const numFmtsNode = sheet.numFmts as Record<string, unknown> | undefined;
  for (const nf of toArray(numFmtsNode?.numFmt as Record<string, unknown>[])) {
    const id = Number(nf['@_numFmtId']);
    const code = nf['@_formatCode'];
    if (!Number.isNaN(id) && typeof code === 'string') customFmts.set(id, code);
  }

  const fonts = toArray((sheet.fonts as Record<string, unknown> | undefined)?.font as Record<string, unknown>[]);
  const fills = toArray((sheet.fills as Record<string, unknown> | undefined)?.fill as Record<string, unknown>[]);
  const borders = toArray((sheet.borders as Record<string, unknown> | undefined)?.border as Record<string, unknown>[]);
  const xfs = toArray((sheet.cellXfs as Record<string, unknown> | undefined)?.xf as Record<string, unknown>[]);

  const cellStyles: CellStyle[] = [];
  const numFmtIds: number[] = [];

  for (const xf of xfs) {
    const font = fonts[Number(xf['@_fontId'] ?? 0)];
    const fill = fills[Number(xf['@_fillId'] ?? 0)];
    const border = borders[Number(xf['@_borderId'] ?? 0)];
    const fmtId = Number(xf['@_numFmtId'] ?? 0);
    const alignNode = xf.alignment as Record<string, unknown> | undefined;

    const hAlign = alignNode?.['@_horizontal'];
    const vAlign = alignNode?.['@_vertical'];
    const mappedAlign =
      hAlign === 'center' || hAlign === 'right' || hAlign === 'left'
        ? hAlign
        : hAlign === 'justify'
          ? 'left'
          : undefined;

    const style: CellStyle = {
      bold: font?.b !== undefined,
      italic: font?.i !== undefined,
      underline: font?.u !== undefined,
      strike: font?.strike !== undefined,
      fontSize: Number((font?.sz as Record<string, unknown> | undefined)?.['@_val'] ?? 10),
      fontColor: resolveColorNode(font?.color as Record<string, unknown> | undefined, themeColors),
      bgColor: resolveFillBgColor(fill, themeColors),
      align: mappedAlign,
      valign: vAlign === 'top' || vAlign === 'bottom' || vAlign === 'center' ? (vAlign === 'center' ? 'middle' : vAlign) : undefined,
      wrapText: alignNode?.['@_wrapText'] === '1' || alignNode?.['@_wrapText'] === 1 || alignNode?.['@_wrapText'] === true,
      numFmt: customFmts.get(fmtId) ?? getBuiltinNumFmt(fmtId),
      borderTop: parseBorderSide(border?.top as Record<string, unknown> | undefined, themeColors),
      borderRight: parseBorderSide(border?.right as Record<string, unknown> | undefined, themeColors),
      borderBottom: parseBorderSide(border?.bottom as Record<string, unknown> | undefined, themeColors),
      borderLeft: parseBorderSide(border?.left as Record<string, unknown> | undefined, themeColors),
    };
    cellStyles.push(style);
    numFmtIds.push(fmtId);
  }

  return { cellStyles, numFmtIds, dxfStyles: parseDxfsXml(sheet, themeColors) };
}
