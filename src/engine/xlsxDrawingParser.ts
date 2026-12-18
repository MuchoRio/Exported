import { strFromU8 } from 'fflate';
import { XMLParser } from 'fast-xml-parser';
import type { ImageCropRect, SheetImage } from '../types/workbook.ts';
import { toArray } from './xlsxStyleParser.ts';

const xmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  trimValues: false,
  parseTagValue: false,
});

function resolveRelativePath(baseFilePath: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const dirParts = baseFilePath.split('/').slice(0, -1);
  for (const part of target.split('/')) {
    if (!part || part === '.') continue;
    if (part === '..') dirParts.pop();
    else dirParts.push(part);
  }
  return dirParts.join('/');
}

function parseRelsMap(files: Record<string, Uint8Array>, sourceXmlPath: string): Map<string, string> {
  const parts = sourceXmlPath.split('/');
  const fileName = parts.pop() ?? '';
  const relsPath = [...parts, '_rels', `${fileName}.rels`].join('/');
  const bytes = files[relsPath];
  const map = new Map<string, string>();
  if (!bytes) return map;

  const doc = xmlParser.parse(strFromU8(bytes)) as Record<string, unknown>;
  const root = doc.Relationships as Record<string, unknown> | undefined;
  for (const rel of toArray(root?.Relationship as Record<string, unknown>[])) {
    const id = rel['@_Id'];
    const target = rel['@_Target'];
    if (typeof id === 'string' && typeof target === 'string') {
      map.set(id, resolveRelativePath(sourceXmlPath, target));
    }
  }
  return map;
}

function detectMimeType(path: string): string {
  const lower = path.toLowerCase();
  if (lower.endsWith('.png')) return 'image/png';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  if (lower.endsWith('.webp')) return 'image/webp';
  return 'image/png';
}

const B64_ALPHA = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';

function bytesToBase64(bytes: Uint8Array): string {
  if (typeof btoa === 'function') {
    const chunkSize = 0x8000;
    let binary = '';
    for (let i = 0; i < bytes.length; i += chunkSize) {
      binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
    }
    return btoa(binary);
  }
  let out = '';
  for (let i = 0; i < bytes.length; i += 3) {
    const b0 = bytes[i] ?? 0;
    const b1 = bytes[i + 1] ?? 0;
    const b2 = bytes[i + 2] ?? 0;
    const triplet = (b0 << 16) | (b1 << 8) | b2;
    out +=
      B64_ALPHA.charAt((triplet >> 18) & 63) +
      B64_ALPHA.charAt((triplet >> 12) & 63) +
      (i + 1 < bytes.length ? B64_ALPHA.charAt((triplet >> 6) & 63) : '=') +
      (i + 2 < bytes.length ? B64_ALPHA.charAt(triplet & 63) : '=');
  }
  return out;
}

function parseCropRect(srcRectNode: Record<string, unknown> | undefined): ImageCropRect | undefined {
  if (!srcRectNode) return undefined;
  const l = Math.max(0, Math.min(0.48, Number(srcRectNode['@_l'] ?? 0) / 100000));
  const t = Math.max(0, Math.min(0.48, Number(srcRectNode['@_t'] ?? 0) / 100000));
  const r = Math.max(0, Math.min(0.48, Number(srcRectNode['@_r'] ?? 0) / 100000));
  const b = Math.max(0, Math.min(0.48, Number(srcRectNode['@_b'] ?? 0) / 100000));
  if (l === 0 && t === 0 && r === 0 && b === 0) return undefined;
  return { l, t, r, b };
}

function parseAnchorPoint(node: Record<string, unknown> | undefined) {
  return {
    col: Number(node?.['xdr:col'] ?? 0) || 0,
    colOffEmu: Number(node?.['xdr:colOff'] ?? 0) || 0,
    row: Number(node?.['xdr:row'] ?? 0) || 0,
    rowOffEmu: Number(node?.['xdr:rowOff'] ?? 0) || 0,
  };
}

export function parseSheetDrawings(
  files: Record<string, Uint8Array>,
  sheetTargetPath: string,
  drawingRelId: string | undefined,
): SheetImage[] {
  if (!drawingRelId) return [];
  const sheetRels = parseRelsMap(files, sheetTargetPath);
  const drawingPath = sheetRels.get(drawingRelId);
  if (!drawingPath || !files[drawingPath]) return [];

  const drawingRels = parseRelsMap(files, drawingPath);
  const doc = xmlParser.parse(strFromU8(files[drawingPath]!)) as Record<string, unknown>;
  const wsDr = doc['xdr:wsDr'] as Record<string, unknown> | undefined;
  if (!wsDr) return [];

  const images: SheetImage[] = [];
  const dataUrlCache = new Map<string, string>();
  let seq = 1;

  const extractPic = (
    picNode: Record<string, unknown> | undefined,
    fromPt: ReturnType<typeof parseAnchorPoint>,
    toPt: ReturnType<typeof parseAnchorPoint>,
    extNode?: Record<string, unknown>,
  ) => {
    const blipFill = picNode?.['xdr:blipFill'] as Record<string, unknown> | undefined;
    const blip = blipFill?.['a:blip'] as Record<string, unknown> | undefined;
    const embedId = blip?.['@_r:embed'];
    if (typeof embedId !== 'string') return;
    const mediaPath = drawingRels.get(embedId);
    if (!mediaPath) return;
    const bytes = files[mediaPath];
    if (!bytes) return;

    const mimeType = detectMimeType(mediaPath);
    let dataUrl = dataUrlCache.get(mediaPath);
    if (!dataUrl) {
      dataUrl = `data:${mimeType};base64,${bytesToBase64(bytes)}`;
      dataUrlCache.set(mediaPath, dataUrl);
    }

    const srcRect = parseCropRect(blipFill?.['a:srcRect'] as Record<string, unknown> | undefined);
    const spPr = picNode?.['xdr:spPr'] as Record<string, unknown> | undefined;
    const xfrm = spPr?.['a:xfrm'] as Record<string, unknown> | undefined;
    const aExt = (xfrm?.['a:ext'] as Record<string, unknown> | undefined) ?? extNode;

    images.push({
      id: `img-${seq++}`,
      mediaPath,
      mimeType,
      bytes,
      dataUrl,
      fromCol: fromPt.col,
      fromColOffEmu: fromPt.colOffEmu,
      fromRow: fromPt.row,
      fromRowOffEmu: fromPt.rowOffEmu,
      toCol: toPt.col,
      toColOffEmu: toPt.colOffEmu,
      toRow: toPt.row,
      toRowOffEmu: toPt.rowOffEmu,
      extCxEmu: Number(aExt?.['@_cx'] ?? 0) || undefined,
      extCyEmu: Number(aExt?.['@_cy'] ?? 0) || undefined,
      srcRect,
    });
  };

  for (const anchor of toArray(wsDr['xdr:twoCellAnchor'] as Record<string, unknown>[])) {
    const fromPt = parseAnchorPoint(anchor['xdr:from'] as Record<string, unknown> | undefined);
    const toPt = parseAnchorPoint(anchor['xdr:to'] as Record<string, unknown> | undefined);
    extractPic(anchor['xdr:pic'] as Record<string, unknown> | undefined, fromPt, toPt);
  }

  for (const anchor of toArray(wsDr['xdr:oneCellAnchor'] as Record<string, unknown>[])) {
    const fromPt = parseAnchorPoint(anchor['xdr:from'] as Record<string, unknown> | undefined);
    const ext = anchor['xdr:ext'] as Record<string, unknown> | undefined;
    extractPic(anchor['xdr:pic'] as Record<string, unknown> | undefined, fromPt, fromPt, ext);
  }

  return images;
}
