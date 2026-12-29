// CSS for the parts of `<a:bodyPr>` that HTML expresses directly: vertical
// writing and multi-column text bodies. The renderer's `<foreignObject>` path
// and any HTML editing surface have to agree on these, so they live here
// rather than inside the SVG emitter.

import type {
  getParagraphPropertiesEffective,
  getShapeTextColumns,
  getShapeTextDirection,
} from '@office-kit/pptx';

/** The reference desktop app on Mac uses zero spacing when `spcCol` is absent. */
const DEFAULT_COLUMN_GAP_PX = 0;

const EMU_PER_PX = 9525;

/** Distance between single-spaced baselines, in font sizes, for every face. */
export const SINGLE_LINE_HEIGHT = 1.2;

export interface VerticalTextStyle {
  /** Declarations to add to the text container, without a trailing `;`. */
  readonly declarations: string;
  /** Transform function to compose with whatever the caller already applies,
   *  or `''`. Kept apart so a caller that rotates the box for shape rotation
   *  can append it instead of losing one of the two. */
  readonly transform: string;
}

const NONE: VerticalTextStyle = { declarations: '', transform: '' };

/**
 * `<a:bodyPr vert="…"/>` as CSS. `writing-mode` is the right primitive for
 * the East-Asian and Mongolian cases, `text-orientation:sideways` for `vert` and
 * `vert270`, which turn every glyph with the line, and `text-orientation` for the
 * `wordArtVert` ones, which stack upright glyphs, their columns running left to
 * right and, for the `Rtl` one, right to left. `vert270` reads bottom-to-top, which no
 * writing-mode expresses on its own — hence the half turn. Its columns still
 * follow the OOXML vertical-rl progression before that half turn; using
 * vertical-lr here reverses the column order relative to the SVG renderer.
 */
export function verticalTextStyle(
  vert: ReturnType<typeof getShapeTextDirection>,
): VerticalTextStyle {
  switch (vert) {
    case 'vert':
      return { declarations: 'writing-mode:vertical-rl;text-orientation:sideways', transform: '' };
    case 'eaVert':
      return { declarations: 'writing-mode:vertical-rl', transform: '' };
    case 'mongolianVert':
      return { declarations: 'writing-mode:vertical-lr', transform: '' };
    case 'vert270':
      return {
        declarations: 'writing-mode:vertical-rl;text-orientation:sideways',
        transform: 'rotate(180deg)',
      };
    case 'wordArtVert':
      return { declarations: 'writing-mode:vertical-lr;text-orientation:upright', transform: '' };
    case 'wordArtVertRtl':
      return {
        declarations: 'writing-mode:vertical-rl;text-orientation:upright',
        transform: '',
      };
    case null:
      return NONE;
  }
}

/**
 * `<a:bodyPr numCol="N" spcCol="EMU"/>` as CSS declarations, without a
 * trailing `;`. Empty below two columns, which is the same as not splitting
 * the body.
 */
export function textColumnsStyle(cols: ReturnType<typeof getShapeTextColumns>): string {
  if (!cols || cols.count < 2) return '';
  const gapPx =
    cols.gapEmu !== undefined ? (cols.gapEmu / EMU_PER_PX).toFixed(2) : DEFAULT_COLUMN_GAP_PX;
  return `column-count:${cols.count};column-gap:${gapPx}px`;
}

/**
 * Space above and below paragraph `index` of `count`, in points. `<a:spcPct>`
 * counts in single lines of the paragraph's own text, `sizePt`. The first
 * paragraph has nothing above to stand off from and the last nothing below.
 */
export const paragraphSpacingPts = (
  spacing: Pick<
    ReturnType<typeof getParagraphPropertiesEffective>,
    'spcBefPts' | 'spcAftPts' | 'spcBefPct' | 'spcAftPct'
  >,
  index: number,
  count: number,
  sizePt: number,
): { spcBefPts: number | null; spcAftPts: number | null } => {
  const points = (pts: number | null, pct: number | null): number | null =>
    pts ?? (pct === null ? null : pct * SINGLE_LINE_HEIGHT * sizePt);
  return {
    spcBefPts: index === 0 ? null : points(spacing.spcBefPts, spacing.spcBefPct),
    spcAftPts: index === count - 1 ? null : points(spacing.spcAftPts, spacing.spcAftPct),
  };
};
