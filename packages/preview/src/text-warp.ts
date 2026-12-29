// WordArt transforms (`<a:bodyPr><a:prstTxWarp>`, ECMA-376 §20.1.9.19).
//
// A warp either stretches the text between two curves that span the shape, or
// runs it along a path at its own size. SVG has no text envelope, so each
// character is drawn with the affine map closest to the warp where it stands:
// exact for straight warps, and a facet per character on curved ones.

import type { TextWarp } from '@office-kit/pptx';
import {
  graphemesOf,
  type FontSpec,
  type PieceInput,
  type TextBlockBounds,
  type TextBodyInput,
  type TextMeasurer,
} from './text-layout.ts';

/** Edges of the envelope across the shape's width; everything runs 0 to 1. */
interface Envelope {
  readonly top: (u: number) => number;
  readonly bottom: (u: number) => number;
  /** How far the sides are pulled in at a height, as a share of the width. */
  readonly inset?: (v: number) => { readonly left: number; readonly right: number };
}

type Adjust = (name: string, fallback: number) => number;

const FULL = 100_000;
const line =
  (from: number, to: number) =>
  (u: number): number =>
    from + (to - from) * u;
/** Straight to a corner in the middle and back. */
const peak =
  (side: number, middle: number) =>
  (u: number): number =>
    side + (middle - side) * (1 - Math.abs(2 * u - 1));
/** A quadratic curve through `middle`. */
const bow =
  (side: number, middle: number) =>
  (u: number): number =>
    middle + (side - middle) * (1 - 2 * u) ** 2;
/** Half an ellipse. */
const arc =
  (side: number, middle: number) =>
  (u: number): number =>
    side + (middle - side) * Math.sqrt(Math.max(0, 1 - (2 * u - 1) ** 2));
const wave =
  (level: number, amplitude: number, periods: number) =>
  (u: number): number => {
    const t = (u * periods) % 1;
    return level - amplitude * 10 * t * (1 - t) * (1 - 2 * t);
  };
const level = (at: number) => (): number => at;

const ENVELOPES: Readonly<Record<string, (adjust: Adjust) => Envelope>> = {
  textPlain: () => ({ top: level(0), bottom: level(1) }),
  textStop: (adjust) => {
    const a = adjust('adj', 25_000);
    const shoulder = (u: number): number => a * (1 - Math.min(1, 3 * Math.min(u, 1 - u)));
    return { top: shoulder, bottom: (u) => 1 - shoulder(u) };
  },
  textTriangle: (adjust) => ({ top: peak(adjust('adj', 50_000), 0), bottom: level(1) }),
  textTriangleInverted: (adjust) => ({ top: level(0), bottom: peak(adjust('adj', 50_000), 1) }),
  textChevron: (adjust) => {
    const a = adjust('adj', 25_000);
    return { top: peak(a, 0), bottom: peak(1, 1 - a) };
  },
  textChevronInverted: (adjust) => {
    const a = adjust('adj', 75_000);
    return { top: peak(0, 1 - a), bottom: peak(a, 1) };
  },
  textCanUp: (adjust) => {
    const a = adjust('adj', 85_714);
    return { top: arc(1 - a, 0), bottom: arc(1, a) };
  },
  textCanDown: (adjust) => {
    const a = adjust('adj', 14_286);
    return { top: arc(0, a), bottom: arc(1 - a, 1) };
  },
  textWave1: (adjust) => {
    const a = adjust('adj1', 12_500);
    return { top: wave(a, a, 1), bottom: wave(1 - a, a, 1) };
  },
  textWave2: (adjust) => {
    const a = adjust('adj1', 12_500);
    return { top: wave(a, -a, 1), bottom: wave(1 - a, -a, 1) };
  },
  textDoubleWave1: (adjust) => {
    const a = adjust('adj1', 6_250);
    return { top: wave(a, a, 2), bottom: wave(1 - a, a, 2) };
  },
  textWave4: (adjust) => {
    const a = adjust('adj1', 6_250);
    return { top: wave(a, -a, 2), bottom: wave(1 - a, -a, 2) };
  },
  textInflate: (adjust) => {
    const a = adjust('adj', 18_750);
    return { top: bow(a, 0), bottom: bow(1 - a, 1) };
  },
  textDeflate: (adjust) => {
    const a = adjust('adj', 18_750);
    return { top: bow(0, a), bottom: bow(1, 1 - a) };
  },
  textInflateBottom: (adjust) => ({ top: level(0), bottom: bow(adjust('adj', 81_250), 1) }),
  textDeflateBottom: (adjust) => ({ top: level(0), bottom: bow(1, adjust('adj', 50_000)) }),
  textInflateTop: (adjust) => ({ top: bow(adjust('adj', 18_750), 0), bottom: level(1) }),
  textDeflateTop: (adjust) => ({ top: bow(0, adjust('adj', 50_000)), bottom: level(1) }),
  textFadeRight: (adjust) => {
    const a = adjust('adj', 33_333);
    return { top: line(0, a), bottom: line(1, 1 - a) };
  },
  textFadeLeft: (adjust) => {
    const a = adjust('adj', 33_333);
    return { top: line(a, 0), bottom: line(1 - a, 1) };
  },
  textFadeUp: (adjust) => {
    const a = adjust('adj', 33_333);
    const inset = (v: number) => ({ left: a * (1 - v), right: a * (1 - v) });
    return { top: level(0), bottom: level(1), inset };
  },
  textFadeDown: (adjust) => {
    const a = adjust('adj', 33_333);
    const inset = (v: number) => ({ left: a * v, right: a * v });
    return { top: level(0), bottom: level(1), inset };
  },
  textSlantUp: (adjust) => {
    const a = adjust('adj', 55_556);
    return { top: line(a, 0), bottom: line(1, 1 - a) };
  },
  textSlantDown: (adjust) => {
    const a = adjust('adj', 44_444);
    return { top: line(0, 1 - a), bottom: line(a, 1) };
  },
  textCascadeUp: (adjust) => {
    const a = adjust('adj', 44_444);
    return { top: line(a * CASCADE_SHARE, 0), bottom: line(1, a) };
  },
  textCascadeDown: (adjust) => {
    const a = adjust('adj', 44_444);
    return { top: line(0, a * CASCADE_SHARE), bottom: line(a, 1) };
  },
};
// The large end of a cascade starts this share of the small end's height down.
const CASCADE_SHARE = 0.2857;

/** Sweeps in degrees, clockwise on screen from the ellipse's right end. */
const FOLLOWED: Readonly<Record<string, { readonly start: number; readonly sweep: number }>> = {
  textArchUp: { start: 180, sweep: 180 },
  textArchDown: { start: 180, sweep: -180 },
  textCircle: { start: 180, sweep: 360 },
  // Its first line; the others run across the middle and along the bottom.
  textButton: { start: 180, sweep: 180 },
};

export const isDrawableWarp = (warp: TextWarp, paragraphs: number): boolean =>
  Object.hasOwn(ENVELOPES, warp.preset) ||
  (Object.hasOwn(FOLLOWED, warp.preset) && (warp.preset !== 'textButton' || paragraphs === 1));

interface Glyph {
  readonly text: string;
  readonly piece: PieceInput;
  /** From the line's start. */
  readonly x: number;
  readonly width: number;
}

interface WarpLine {
  readonly glyphs: ReadonlyArray<Glyph>;
  readonly width: number;
  readonly ascent: number;
  readonly descent: number;
  readonly align: string;
}

const specOf = (piece: PieceInput): FontSpec => ({
  family: piece.family,
  sizePx: piece.sizePx,
  bold: piece.bold,
  italic: piece.italic,
  letterSpacingPx: piece.letterSpacingPx,
  ...(piece.kerning === undefined ? {} : { kerning: piece.kerning }),
});

// Ink extents for a measurer that reports widths only.
const CAP_HEIGHT = 0.72;

/** One line per paragraph and break: a warp never wraps. */
const warpLines = (
  input: TextBodyInput,
  measure: TextMeasurer,
  extent: 'ink' | 'font',
): WarpLine[] => {
  const lines: WarpLine[] = [];
  for (const paragraph of input.paragraphs) {
    let glyphs: Glyph[] = [];
    let [x, ascent, descent] = [0, 0, 0];
    const flush = (): void => {
      if (glyphs.length > 0)
        lines.push({ glyphs, width: x, ascent, descent, align: paragraph.align });
      glyphs = [];
      [x, ascent, descent] = [0, 0, 0];
    };
    for (const piece of paragraph.pieces) {
      if (piece.isBreak) {
        flush();
        continue;
      }
      const spec = specOf(piece);
      const metrics = measure(piece.text, spec);
      ascent = Math.max(
        ascent,
        (extent === 'ink' ? metrics.inkAscentPx : metrics.ascentPx) ?? piece.sizePx * CAP_HEIGHT,
      );
      descent = Math.max(
        descent,
        (extent === 'ink' ? metrics.inkDescentPx : metrics.descentPx) ?? 0,
      );
      // Measuring growing prefixes keeps the kerning between characters.
      let prefix = '';
      let start = 0;
      for (const text of graphemesOf(piece.text)) {
        prefix += text;
        const end = measure(prefix, spec).widthPx;
        glyphs.push({ text, piece, x: x + start, width: end - start });
        start = end;
      }
      x += start;
    }
    flush();
  }
  return lines;
};

type Matrix = readonly [number, number, number, number, number, number];

const glyphSvg = (glyph: Glyph, fill: string, stroke: string, matrix: Matrix): string => {
  const { piece } = glyph;
  const style = `${piece.bold ? ' font-weight="700"' : ''}${piece.italic ? ' font-style="italic"' : ''}`;
  return `<text transform="matrix(${matrix.map((n) => n.toFixed(4)).join(' ')})" font-family="${escapeXml(piece.cssFamily ?? piece.family)}" font-size="${piece.sizePx.toFixed(2)}"${style} fill="${fill}"${stroke} xml:space="preserve">${escapeXml(glyph.text)}</text>`;
};

const escapeXml = (value: string): string =>
  value
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;');

const stretched = (
  lines: ReadonlyArray<WarpLine>,
  envelope: Envelope,
  box: TextBlockBounds,
  draw: (glyph: Glyph, matrix: Matrix) => string,
): string => {
  const total = lines.reduce((sum, l) => sum + l.ascent + l.descent, 0);
  let above = 0;
  return lines
    .map((textLine) => {
      const height = textLine.ascent + textLine.descent;
      const [vTop, vBottom] = [above / total, (above + height) / total];
      const vBase = (above + textLine.ascent) / total;
      above += height;
      // Where a point of the flat line, in shares of its width, ends up.
      const place = (u: number, v: number): { x: number; y: number } => {
        const inset = envelope.inset?.(v) ?? { left: 0, right: 0 };
        const top = envelope.top(u);
        return {
          x: box.x + box.w * (inset.left + u * (1 - inset.left - inset.right)),
          y: box.y + box.h * (top + (envelope.bottom(u) - top) * v),
        };
      };
      return textLine.glyphs
        .map((glyph) => {
          if (glyph.width <= 0 || glyph.text.trim() === '') return '';
          const u0 = glyph.x / textLine.width;
          const u1 = (glyph.x + glyph.width) / textLine.width;
          const middle = (u0 + u1) / 2;
          const slope = (v: number) => {
            const [from, to] = [place(u0, v), place(u1, v)];
            return { x: (to.x - from.x) / glyph.width, y: (to.y - from.y) / glyph.width };
          };
          const [upper, lower] = [slope(vTop), slope(vBottom)];
          const across = { x: (upper.x + lower.x) / 2, y: (upper.y + lower.y) / 2 };
          const [head, foot] = [place(middle, vTop), place(middle, vBottom)];
          const down = { x: (foot.x - head.x) / height, y: (foot.y - head.y) / height };
          const base = place(middle, vBase);
          return draw(glyph, [
            across.x,
            across.y,
            down.x,
            down.y,
            base.x - (across.x * glyph.width) / 2,
            base.y - (across.y * glyph.width) / 2,
          ]);
        })
        .join('');
    })
    .join('');
};

const PATH_STEPS = 720;

const followed = (
  lines: ReadonlyArray<WarpLine>,
  { start, sweep }: { readonly start: number; readonly sweep: number },
  box: TextBlockBounds,
  draw: (glyph: Glyph, matrix: Matrix) => string,
): string => {
  const [rx, ry] = [box.w / 2, box.h / 2];
  const [cx, cy] = [box.x + rx, box.y + ry];
  const points: { x: number; y: number; length: number }[] = [];
  for (let i = 0; i <= PATH_STEPS; i++) {
    const angle = ((start + (sweep * i) / PATH_STEPS) * Math.PI) / 180;
    const [x, y] = [cx + rx * Math.cos(angle), cy + ry * Math.sin(angle)];
    const previous = points[i - 1];
    const length = previous ? previous.length + Math.hypot(x - previous.x, y - previous.y) : 0;
    points.push({ x, y, length });
  }
  const total = points[PATH_STEPS]!.length;
  const at = (length: number): { x: number; y: number; cos: number; sin: number } => {
    let i = 1;
    while (i < PATH_STEPS && points[i]!.length < length) i++;
    const [a, b] = [points[i - 1]!, points[i]!];
    const span = b.length - a.length || 1;
    const t = (length - a.length) / span;
    return {
      x: a.x + (b.x - a.x) * t,
      y: a.y + (b.y - a.y) * t,
      cos: (b.x - a.x) / span,
      sin: (b.y - a.y) / span,
    };
  };
  // The path runs through the bottom of the descenders of the first line.
  let drop = 0;
  return lines
    .map((textLine) => {
      drop += drop === 0 ? textLine.descent : textLine.ascent + textLine.descent;
      const slack = total - textLine.width;
      const from = textLine.align === 'center' ? slack / 2 : textLine.align === 'right' ? slack : 0;
      const offset = drop;
      return textLine.glyphs
        .map((glyph) => {
          if (glyph.text.trim() === '') return '';
          const p = at(from + glyph.x + glyph.width / 2);
          const half = glyph.width / 2;
          return draw(glyph, [
            p.cos,
            p.sin,
            -p.sin,
            p.cos,
            p.x - p.cos * half - p.sin * offset,
            p.y - p.sin * half + p.cos * offset,
          ]);
        })
        .join('');
    })
    .join('');
};

/** Draws a text body through `warp` across the whole of `box`, insets ignored. */
export const warpedTextSvg = (
  input: TextBodyInput,
  warp: TextWarp,
  box: TextBlockBounds,
  measure: TextMeasurer,
): string => {
  let defs = '';
  const paints = new Map<unknown, string>();
  const paint = (server: PieceInput['fillPaint'], solid: string): string => {
    if (!server) return solid;
    let fill = paints.get(server);
    if (fill === undefined) {
      const built = server(box);
      defs += built.defs;
      fill = built.fill;
      paints.set(server, fill);
    }
    return fill;
  };
  const draw = (glyph: Glyph, matrix: Matrix): string => {
    const { piece } = glyph;
    const stroke =
      piece.outlineWidthPx === undefined || piece.outlineHex === undefined
        ? ''
        : ` stroke="${paint(piece.outlinePaint, piece.outlineHex)}" stroke-width="${piece.outlineWidthPx.toFixed(2)}" vector-effect="non-scaling-stroke" paint-order="stroke"`;
    return glyphSvg(glyph, paint(piece.fillPaint, piece.fillHex), stroke, matrix);
  };
  const path = FOLLOWED[warp.preset];
  const envelope = ENVELOPES[warp.preset];
  const adjust: Adjust = (name, fallback) => (warp.adjust[name] ?? fallback) / FULL;
  const body = path
    ? followed(warpLines(input, measure, 'font'), path, box, draw)
    : envelope
      ? stretched(warpLines(input, measure, 'ink'), envelope(adjust), box, draw)
      : '';
  return defs + body;
};
