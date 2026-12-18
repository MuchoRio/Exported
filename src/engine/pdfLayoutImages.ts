import type { LayoutImageBox } from '../types/exportConfig.ts';
import type { SheetData } from '../types/workbook.ts';

const EMU_PER_MM = 36000;

export function buildPageImages(
  sheet: SheetData,
  tileColSet: Set<number>,
  colXMap: Map<number, number>,
  colWMm: Map<number, number>,
  rowYMap: Map<number, number>,
  rowHMm: Map<number, number>,
  scaleFactor: number,
  pageWidthMm: number,
  pageHeightMm: number,
): LayoutImageBox[] {
  const out: LayoutImageBox[] = [];
  for (const img of sheet.images) {
    const startY = rowYMap.get(img.fromRow);
    const startX = colXMap.get(img.fromCol);
    if (startY === undefined || startX === undefined || !tileColSet.has(img.fromCol)) continue;

    const fromColW = colWMm.get(img.fromCol) ?? 15;
    const fromRowH = rowHMm.get(img.fromRow) ?? 5;
    const x1 = startX + Math.min(fromColW * 0.95, (img.fromColOffEmu / EMU_PER_MM) * scaleFactor);
    const y1 = startY + Math.min(fromRowH * 0.95, (img.fromRowOffEmu / EMU_PER_MM) * scaleFactor);

    let x2: number;
    let y2: number;
    const endX = colXMap.get(img.toCol);
    const endY = rowYMap.get(img.toRow);

    if (endX !== undefined && tileColSet.has(img.toCol)) {
      const toColW = colWMm.get(img.toCol) ?? 15;
      x2 = endX + Math.min(toColW, (img.toColOffEmu / EMU_PER_MM) * scaleFactor);
    } else if (img.extCxEmu) {
      x2 = x1 + (img.extCxEmu / EMU_PER_MM) * scaleFactor;
    } else {
      x2 = x1 + 14;
    }

    if (endY !== undefined) {
      const toRowH = rowHMm.get(img.toRow) ?? 5;
      y2 = endY + Math.min(toRowH, (img.toRowOffEmu / EMU_PER_MM) * scaleFactor);
    } else if (img.extCyEmu) {
      y2 = y1 + (img.extCyEmu / EMU_PER_MM) * scaleFactor;
    } else {
      y2 = y1 + 10;
    }

    const w = Math.max(2, Math.min(pageWidthMm - x1 - 2, x2 - x1));
    const h = Math.max(2, Math.min(pageHeightMm - y1 - 2, y2 - y1));
    out.push({
      id: img.id,
      mediaPath: img.mediaPath,
      mimeType: img.mimeType,
      bytes: img.bytes,
      dataUrl: img.dataUrl,
      xMm: x1,
      yMm: y1,
      widthMm: w,
      heightMm: h,
      srcRect: img.srcRect,
    });
  }
  return out;
}
