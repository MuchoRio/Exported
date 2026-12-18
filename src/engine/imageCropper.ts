import type { ImageCropRect } from '../types/workbook.ts';

export interface PreparedImage {
  bytes: Uint8Array;
  format: 'PNG' | 'JPEG';
}

function getImageFormat(mimeType: string): 'PNG' | 'JPEG' {
  return mimeType.includes('jpeg') || mimeType.includes('jpg') ? 'JPEG' : 'PNG';
}

export function buildCropCacheKey(mediaPath: string, srcRect?: ImageCropRect): string {
  if (!srcRect) return mediaPath;
  return `${mediaPath}:${srcRect.l.toFixed(4)},${srcRect.t.toFixed(4)},${srcRect.r.toFixed(4)},${srcRect.b.toFixed(4)}`;
}

async function cropWithDomCanvas(
  bitmap: ImageBitmap,
  sx: number,
  sy: number,
  sw: number,
  sh: number,
): Promise<Uint8Array | null> {
  if (typeof document === 'undefined') return null;
  const canvas = document.createElement('canvas');
  canvas.width = sw;
  canvas.height = sh;
  const ctx = canvas.getContext('2d');
  if (!ctx) return null;
  ctx.drawImage(bitmap, sx, sy, sw, sh, 0, 0, sw, sh);
  const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, 'image/png'));
  if (!blob) return null;
  return new Uint8Array(await blob.arrayBuffer());
}

export async function prepareCroppedImageBytes(
  img: { mediaPath: string; mimeType: string; bytes: Uint8Array; srcRect?: ImageCropRect },
  cache: Map<string, PreparedImage>,
): Promise<PreparedImage> {
  const key = buildCropCacheKey(img.mediaPath, img.srcRect);
  const hit = cache.get(key);
  if (hit) return hit;

  const fallback: PreparedImage = {
    bytes: img.bytes,
    format: getImageFormat(img.mimeType),
  };

  if (!img.srcRect || typeof createImageBitmap !== 'function') {
    cache.set(key, fallback);
    return fallback;
  }

  try {
    const copy = new Uint8Array(img.bytes);
    const blob = new Blob([copy], { type: img.mimeType });
    const bitmap = await createImageBitmap(blob);
    const sx = Math.round(bitmap.width * img.srcRect.l);
    const sy = Math.round(bitmap.height * img.srcRect.t);
    const sw = Math.max(1, Math.round(bitmap.width * (1 - img.srcRect.l - img.srcRect.r)));
    const sh = Math.max(1, Math.round(bitmap.height * (1 - img.srcRect.t - img.srcRect.b)));

    let outBytes: Uint8Array | null = null;
    if (typeof OffscreenCanvas === 'function') {
      const canvas = new OffscreenCanvas(sw, sh);
      const ctx = canvas.getContext('2d');
      if (ctx) {
        ctx.drawImage(bitmap, sx, sy, sw, sh, 0, 0, sw, sh);
        const outBlob = await canvas.convertToBlob({ type: 'image/png' });
        outBytes = new Uint8Array(await outBlob.arrayBuffer());
      }
    } else {
      outBytes = await cropWithDomCanvas(bitmap, sx, sy, sw, sh);
    }
    bitmap.close();

    if (!outBytes) {
      cache.set(key, fallback);
      return fallback;
    }
    const result: PreparedImage = { bytes: outBytes, format: 'PNG' };
    cache.set(key, result);
    return result;
  } catch {
    cache.set(key, fallback);
    return fallback;
  }
}
