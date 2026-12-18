import type { ExportSettings, PaginatedPage } from '../types/exportConfig.ts';

export const MM_TO_PX = 3.7795;

function toCssBorder(b?: { style: string; color: string }): string | undefined {
  if (!b) return undefined;
  if (b.style === 'double') return `2.5px double ${b.color}`;
  const px = b.style === 'thick' ? 2 : b.style === 'medium' ? 1.5 : 1;
  return `${px}px solid ${b.color}`;
}

interface PaperSheetRendererProps {
  page: PaginatedPage;
  totalPages: number;
  generatedAtIso: string;
  fileName: string;
  settings: ExportSettings;
  className?: string;
  style?: React.CSSProperties;
}

export function PaperSheetRenderer({
  page,
  totalPages,
  generatedAtIso,
  fileName,
  settings,
  className = '',
  style,
}: PaperSheetRendererProps) {
  return (
    <div
      className={`relative overflow-hidden bg-white text-[#18181B] ${className}`}
      style={{
        width: page.widthMm * MM_TO_PX,
        height: page.heightMm * MM_TO_PX,
        ...style,
      }}
    >
      {(settings.showHeader || settings.showSheetTitle) && (
        <div
          className="absolute truncate font-bold text-[#18181B]"
          style={{
            left: page.marginMm.left * MM_TO_PX,
            top: page.marginMm.top * MM_TO_PX,
            fontSize: `${8.5 * 1.33}px`,
          }}
        >
          {[
            settings.showHeader ? fileName : '',
            settings.showSheetTitle ? page.sheetName : '',
            page.tileColTotal > 1 ? `Tile ${page.tileColIndex}/${page.tileColTotal}` : '',
          ]
            .filter(Boolean)
            .join('  |  ')}
        </div>
      )}

      {page.cells.map((box) => {
        const gridBorder = page.showGridlines ? '1px solid #E2E8F0' : 'none';
        const padX = Math.max(2, Math.min(5, box.widthMm * MM_TO_PX * 0.08));
        return (
          <div
            key={`${box.row}-${box.col}`}
            className="absolute box-border flex overflow-hidden"
            style={{
              left: box.xMm * MM_TO_PX,
              top: box.yMm * MM_TO_PX,
              width: box.widthMm * MM_TO_PX,
              height: box.heightMm * MM_TO_PX,
              backgroundColor: box.style.bgColor ?? 'transparent',
              color: box.style.fontColor,
              borderTop: toCssBorder(box.style.borderTop) ?? gridBorder,
              borderRight: toCssBorder(box.style.borderRight) ?? gridBorder,
              borderBottom: toCssBorder(box.style.borderBottom) ?? gridBorder,
              borderLeft: toCssBorder(box.style.borderLeft) ?? gridBorder,
              alignItems: box.style.valign === 'top' ? 'flex-start' : box.style.valign === 'bottom' ? 'flex-end' : 'center',
              justifyContent: box.style.align === 'center' ? 'center' : box.style.align === 'right' ? 'flex-end' : 'flex-start',
              padding: `1px ${padX}px`,
              fontWeight: box.style.bold ? 700 : 400,
              fontStyle: box.style.italic ? 'italic' : 'normal',
              fontSize: `${box.fontSizePt * 1.333}px`,
              lineHeight: `${box.lineHeightMm * MM_TO_PX}px`,
              textAlign: box.style.align,
            }}
          >
            <div className="w-full break-words">
              {box.lines.map((line, idx) => (
                <div key={idx}>{line || '\u00A0'}</div>
              ))}
            </div>
          </div>
        );
      })}

      {page.images.map((img) => {
        const crop = img.srcRect;
        const visW = crop ? Math.max(0.05, 1 - crop.l - crop.r) : 1;
        const visH = crop ? Math.max(0.05, 1 - crop.t - crop.b) : 1;
        return (
          <div
            key={img.id}
            className="pointer-events-none absolute overflow-hidden"
            style={{
              left: img.xMm * MM_TO_PX,
              top: img.yMm * MM_TO_PX,
              width: img.widthMm * MM_TO_PX,
              height: img.heightMm * MM_TO_PX,
            }}
          >
            <img
              src={img.dataUrl}
              alt=""
              style={
                crop
                  ? {
                      position: 'absolute',
                      left: `-${(crop.l / visW) * 100}%`,
                      top: `-${(crop.t / visH) * 100}%`,
                      width: `${(1 / visW) * 100}%`,
                      height: `${(1 / visH) * 100}%`,
                      maxWidth: 'none',
                    }
                  : { width: '100%', height: '100%', objectFit: 'fill' }
              }
            />
          </div>
        );
      })}

      {settings.watermarkText.trim() && (
        <div className="pointer-events-none absolute inset-0 flex items-center justify-center">
          <span className="-rotate-35 select-none text-5xl font-bold tracking-widest text-zinc-200/70">
            {settings.watermarkText.trim()}
          </span>
        </div>
      )}

      {(settings.showFooter || settings.showPageNumbers || settings.showTimestamp) && (
        <div
          className="absolute flex items-center justify-between text-[#52525B]"
          style={{
            left: page.marginMm.left * MM_TO_PX,
            right: page.marginMm.right * MM_TO_PX,
            bottom: Math.max(4, page.marginMm.bottom - 5) * MM_TO_PX,
            fontSize: `${7.5 * 1.33}px`,
          }}
        >
          <span>
            {[
              settings.showFooter ? 'Generated locally with Exported' : '',
              settings.showTimestamp ? generatedAtIso.slice(0, 16).replace('T', ' ') : '',
            ]
              .filter(Boolean)
              .join('  |  ')}
          </span>
          {settings.showPageNumbers && (
            <span>
              Page {page.pageNumber} of {totalPages}
            </span>
          )}
        </div>
      )}
    </div>
  );
}
