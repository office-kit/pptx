// The HTML report: every cell as reference | ours, worst first.

import { writeFileSync } from 'node:fs';

export interface CellResult {
  readonly family: string;
  readonly slide: number;
  readonly cell: number;
  readonly label: string;
  /** The cell in raster pixels. */
  readonly rect: {
    readonly x: number;
    readonly y: number;
    readonly w: number;
    readonly h: number;
  };
  readonly reference: string;
  readonly ours: string;
  /** Mismatched ink over total ink: 0 is identical. */
  readonly score: number;
  /** How far our ink's centre sits from the reference's, in raster pixels. */
  readonly shiftX: number;
  readonly shiftY: number;
}

const escapeHtml = (text: string): string =>
  text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('"', '&quot;');

export const writeReport = (
  path: string,
  results: ReadonlyArray<CellResult>,
  raster: { readonly width: number; readonly height: number },
): void => {
  const crop = (file: string, { x, y, w, h }: CellResult['rect']): string =>
    `<i style="width:${w}px;height:${h}px;background:url(png/${file}) -${x}px -${y}px/${raster.width}px ${raster.height}px"></i>`;
  const cards = results.map(
    (r) =>
      `<figure data-family="${r.family}"><div>${crop(r.reference, r.rect)}${crop(r.ours, r.rect)}</div>` +
      `<figcaption><b>${r.score.toFixed(2)}</b> ${r.family} s${r.slide}c${r.cell} Δ${r.shiftX.toFixed(1)},${r.shiftY.toFixed(1)} ` +
      `${escapeHtml(r.label.slice(0, 220))}</figcaption></figure>`,
  );
  writeFileSync(
    path,
    `<!doctype html><meta charset="utf-8"><title>Preview fuzz report</title><style>
body{font:11px/1.35 system-ui;margin:12px;display:flex;flex-wrap:wrap;gap:10px;background:#e5e7eb}
figure{margin:0;background:#fff;padding:4px;width:min-content}
figure div{display:flex;gap:4px}i{display:block;outline:1px solid #cbd5e1}
figcaption{padding-top:3px;overflow-wrap:anywhere}
</style>${cards.join('\n')}`,
  );
};
