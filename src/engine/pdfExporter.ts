import { jsPDF } from 'jspdf';
import { zipSync } from 'fflate';
import type { ExportSettings, LayoutCellBox, PaginatedDocument, PaginatedPage } from '../types/exportConfig.ts';
import { prepareCroppedImageBytes, type PreparedImage } from './imageCropper.ts';

function hexToRgb(hex: string): [number, number, number] {
  const clean = hex.replace('#', '');
  if (clean.length !== 6) return [24, 24, 27];
  return [
    Number.parseInt(clean.slice(0, 2), 16) || 0,
    Number.parseInt(clean.slice(2, 4), 16) || 0,
    Number.parseInt(clean.slice(4, 6), 16) || 0,
  ];
}

export function sanitizePdfText(text: string): string {
  return text
    .replace(/[\u2013\u2014]/g, '-')
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/\u2026/g, '...')
    .replace(/\u00A0/g, ' ')
    .replace(/[^\x20-\xFF]/gu, '?');
}

function drawBorderEdge(
  doc: jsPDF,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  border: { style: string; color: string },
): void {
  const [r, g, b] = hexToRgb(border.color);
  doc.setDrawColor(r, g, b);
  if (border.style === 'double') {
    doc.setLineWidth(0.14);
    const isHoriz = Math.abs(y1 - y2) < 0.01;
    const d = 0.24;
    if (isHoriz) {
      doc.line(x1, y1 - d, x2, y2 - d);
      doc.line(x1, y1 + d, x2, y2 + d);
    } else {
      doc.line(x1 - d, y1, x2 - d, y2);
      doc.line(x1 + d, y1, x2 + d, y2);
    }
    return;
  }
  doc.setLineWidth(border.style === 'thick' ? 0.55 : border.style === 'medium' ? 0.35 : 0.18);
  doc.line(x1, y1, x2, y2);
}

function drawCellBox(doc: jsPDF, box: LayoutCellBox, showGridlines: boolean): void {
  if (box.style.bgColor) {
    const [r, g, b] = hexToRgb(box.style.bgColor);
    doc.setFillColor(r, g, b);
    doc.rect(box.xMm, box.yMm, box.widthMm, box.heightMm, 'F');
  }

  if (showGridlines) {
    doc.setDrawColor(226, 232, 240);
    doc.setLineWidth(0.12);
    doc.rect(box.xMm, box.yMm, box.widthMm, box.heightMm, 'S');
  }

  if (box.style.borderTop) drawBorderEdge(doc, box.xMm, box.yMm, box.xMm + box.widthMm, box.yMm, box.style.borderTop);
  if (box.style.borderRight) drawBorderEdge(doc, box.xMm + box.widthMm, box.yMm, box.xMm + box.widthMm, box.yMm + box.heightMm, box.style.borderRight);
  if (box.style.borderBottom) drawBorderEdge(doc, box.xMm, box.yMm + box.heightMm, box.xMm + box.widthMm, box.yMm + box.heightMm, box.style.borderBottom);
  if (box.style.borderLeft) drawBorderEdge(doc, box.xMm, box.yMm, box.xMm, box.yMm + box.heightMm, box.style.borderLeft);

  const nonEmpty = box.lines.some((l) => l.length > 0);
  if (!nonEmpty) return;

  const fontStyle = box.style.bold && box.style.italic
    ? 'bolditalic'
    : box.style.bold
      ? 'bold'
      : box.style.italic
        ? 'italic'
        : 'normal';

  doc.setFont('helvetica', fontStyle);
  doc.setFontSize(box.fontSizePt);
  const [tr, tg, tb] = hexToRgb(box.style.fontColor);
  doc.setTextColor(tr, tg, tb);

  const padX = Math.max(0.7, Math.min(1.4, box.widthMm * 0.08));
  const textBlockH = box.lines.length * box.lineHeightMm;
  const baselineOffset = box.fontSizePt * 0.27;
  let startY = box.yMm + 0.8 + baselineOffset;
  if (box.style.valign === 'middle') {
    startY = box.yMm + Math.max(0.6, (box.heightMm - textBlockH) / 2) + baselineOffset;
  } else if (box.style.valign === 'bottom') {
    startY = box.yMm + box.heightMm - textBlockH - 0.6 + baselineOffset;
  }

  const xAnchor =
    box.style.align === 'center'
      ? box.xMm + box.widthMm / 2
      : box.style.align === 'right'
        ? box.xMm + box.widthMm - padX
        : box.xMm + padX;

  box.lines.forEach((line, idx) => {
    const clean = sanitizePdfText(line);
    if (!clean) return;
    doc.text(clean, xAnchor, startY + idx * box.lineHeightMm, {
      align: box.style.align,
    });
  });
}

function drawChrome(
  doc: jsPDF,
  page: PaginatedPage,
  totalPages: number,
  fileName: string,
  settings: ExportSettings,
  timestampLabel: string,
): void {
  if (settings.showHeader || settings.showSheetTitle) {
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8.5);
    doc.setTextColor(24, 24, 27);
    const titleParts = [
      settings.showHeader ? sanitizePdfText(fileName) : '',
      settings.showSheetTitle ? sanitizePdfText(page.sheetName) : '',
      page.tileColTotal > 1 ? `Tile ${page.tileColIndex}/${page.tileColTotal}` : '',
    ].filter(Boolean);
    doc.text(titleParts.join('  |  '), page.marginMm.left, page.marginMm.top + 3.5);
  }

  if (settings.showFooter || settings.showPageNumbers || settings.showTimestamp) {
    const footerY = page.heightMm - Math.max(4, page.marginMm.bottom - 4);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.5);
    doc.setTextColor(82, 82, 91);

    const leftFooter = [
      settings.showFooter ? 'Generated locally with Exported' : '',
      settings.showTimestamp ? timestampLabel : '',
    ]
      .filter(Boolean)
      .join('  |  ');
    if (leftFooter) doc.text(sanitizePdfText(leftFooter), page.marginMm.left, footerY);

    if (settings.showPageNumbers) {
      doc.text(
        `Page ${page.pageNumber} of ${totalPages}`,
        page.widthMm - page.marginMm.right,
        footerY,
        { align: 'right' },
      );
    }
  }

  const wm = settings.watermarkText.trim();
  if (wm) {
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(34);
    doc.setTextColor(228, 228, 231);
    doc.text(sanitizePdfText(wm), page.widthMm / 2, page.heightMm / 2, {
      align: 'center',
      angle: 35,
    });
  }
}

async function renderPageImages(
  doc: jsPDF,
  page: PaginatedPage,
  cache: Map<string, PreparedImage>,
): Promise<void> {
  for (const img of page.images) {
    try {
      const prepared = await prepareCroppedImageBytes(img, cache);
      doc.addImage(
        prepared.bytes,
        prepared.format,
        img.xMm,
        img.yMm,
        img.widthMm,
        img.heightMm,
        undefined,
        'FAST',
      );
    } catch {
      // Skip unreadable image bytes gracefully
    }
  }
}

function buildPdfFromItems(
  items: Array<{ fileName: string; doc: PaginatedDocument; settings: ExportSettings }>,
): { pdf: jsPDF; pages: Array<{ page: PaginatedPage; imgCacheKey?: string }> } {
  const allTotal = items.reduce((s, item) => s + item.doc.totalPages, 0);
  const firstPage = items[0]?.doc.pages[0];
  const pdf = new jsPDF({
    orientation: firstPage?.orientation ?? 'portrait',
    unit: 'mm',
    format: firstPage ? [firstPage.widthMm, firstPage.heightMm] : 'a4',
    compress: true,
  });
  const drawnPages: Array<{ page: PaginatedPage }> = [];
  let globalPage = 1;
  let started = false;
  for (const item of items) {
    const stamp = new Date(item.doc.generatedAtIso).toISOString().slice(0, 16).replace('T', ' ');
    for (const page of item.doc.pages) {
      if (started) pdf.addPage([page.widthMm, page.heightMm], page.orientation);
      started = true;
      drawChrome(pdf, { ...page, pageNumber: globalPage++ }, allTotal, item.fileName, item.settings, stamp);
      for (const box of page.cells) drawCellBox(pdf, box, page.showGridlines);
      drawnPages.push({ page });
    }
  }
  return { pdf, pages: drawnPages };
}

export async function renderPdfBytesAsync(
  paginated: PaginatedDocument,
  fileName: string,
  settings: ExportSettings,
): Promise<Uint8Array> {
  return renderMergedPdfBytesAsync([{ fileName, doc: paginated, settings }]);
}

export function renderPdfBytes(
  paginated: PaginatedDocument,
  fileName: string,
  settings: ExportSettings,
): Uint8Array {
  return renderMergedPdfBytes([{ fileName, doc: paginated, settings }]);
}

export async function renderMergedPdfBytesAsync(
  items: Array<{ fileName: string; doc: PaginatedDocument; settings: ExportSettings }>,
): Promise<Uint8Array> {
  const { pdf, pages } = buildPdfFromItems(items);
  const imgCache = new Map<string, PreparedImage>();
  for (let i = 0; i < pages.length; i++) {
    pdf.setPage(i + 1);
    await renderPageImages(pdf, pages[i]!.page, imgCache);
  }
  return new Uint8Array(pdf.output('arraybuffer'));
}

export function renderMergedPdfBytes(
  items: Array<{ fileName: string; doc: PaginatedDocument; settings: ExportSettings }>,
): Uint8Array {
  const { pdf } = buildPdfFromItems(items);
  return new Uint8Array(pdf.output('arraybuffer'));
}

export function createBatchPdfZip(
  entries: Array<{ fileName: string; pdfBytes: Uint8Array }>,
): Uint8Array {
  const zipMap: Record<string, Uint8Array> = {};
  for (const entry of entries) {
    const base = entry.fileName.replace(/\.(xlsx|csv|tsv)$/i, '');
    zipMap[`${base}.pdf`] = entry.pdfBytes;
  }
  return zipSync(zipMap);
}
