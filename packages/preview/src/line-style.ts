// The parts of `<a:ln>` a single SVG stroke cannot express: line ends, which
// shorten the line they sit on, and compound lines, which are several parallel
// strokes. Everything here works on path data in CSS px.

/** `<a:headEnd>` / `<a:tailEnd>`, already resolved to a drawable type. */
export interface LineEnd {
  readonly type: string;
  readonly width: 'sm' | 'med' | 'lg';
  readonly length: 'sm' | 'med' | 'lg';
  readonly color: string;
}

export interface LineDash {
  readonly array: string;
  readonly offset: string;
}

export interface LineStyle {
  readonly stroke: string;
  readonly widthPx: number;
  /** Stroke attributes other than colour and width, without a leading space. */
  readonly attrs: string;
  readonly cap: 'flat' | 'rnd' | 'sq';
  readonly dash: LineDash | null;
  readonly opacity: number;
  readonly compound: string | null;
  readonly head: LineEnd | null;
  readonly tail: LineEnd | null;
}

interface Point {
  readonly x: number;
  readonly y: number;
}

/** A line (two points) or a cubic Bézier (four). */
type Segment = readonly [Point, Point] | readonly [Point, Point, Point, Point];

interface Subpath {
  readonly segments: Segment[];
  readonly closed: boolean;
}

// Multiples of the line width the reference desktop app gives a line end.
const END_SCALE = { sm: 2, med: 3, lg: 5 } as const;
// Ends stop shrinking below a 2 pt line.
const MIN_END_BASE_PX = 2 * (96 / 72);
// Where a stealth end's notch sits, from the tip, as a share of its length.
const STEALTH_NOTCH = 0.65;

// Each stripe's centre and width as shares of the whole line, from the left of
// the drawing direction: the outside of a clockwise outline.
const COMPOUND_STRIPES: Readonly<Record<string, ReadonlyArray<readonly [number, number]>>> = {
  dbl: [
    [-1 / 3, 1 / 3],
    [1 / 3, 1 / 3],
  ],
  thickThin: [
    [-0.2, 0.6],
    [0.4, 0.2],
  ],
  thinThick: [
    [-0.4, 0.2],
    [0.2, 0.6],
  ],
  tri: [
    [-5 / 12, 1 / 6],
    [0, 1 / 3],
    [5 / 12, 1 / 6],
  ],
};

const CURVE_STEPS = 24;
const MITER_LIMIT = 8;

const lerp = (a: Point, b: Point, t: number): Point => ({
  x: a.x + (b.x - a.x) * t,
  y: a.y + (b.y - a.y) * t,
});
const distance = (a: Point, b: Point): number => Math.hypot(b.x - a.x, b.y - a.y);

/** Reads the absolute M / L / Q / C / Z path data this package writes. */
const parsePath = (d: string): Subpath[] => {
  const subpaths: Subpath[] = [];
  let segments: Segment[] = [];
  let start: Point = { x: 0, y: 0 };
  let pen = start;
  const finish = (closed: boolean): void => {
    if (segments.length > 0) subpaths.push({ segments, closed });
    segments = [];
  };
  for (const [, command, args] of d.matchAll(/([MLQCZ])([^MLQCZ]*)/g)) {
    const n = (args!.match(/-?[\d.]+/g) ?? []).map(Number);
    const at = (i: number): Point => ({ x: n[i * 2]!, y: n[i * 2 + 1]! });
    if (command === 'M') {
      finish(false);
      start = at(0);
      pen = start;
    } else if (command === 'L') {
      if (distance(pen, at(0)) > 0) segments.push([pen, at(0)]);
      pen = at(0);
    } else if (command === 'Q') {
      segments.push([pen, lerp(pen, at(0), 2 / 3), lerp(at(1), at(0), 2 / 3), at(1)]);
      pen = at(1);
    } else if (command === 'C') {
      segments.push([pen, at(0), at(1), at(2)]);
      pen = at(2);
    } else {
      if (distance(pen, start) > 0) segments.push([pen, start]);
      pen = start;
      finish(true);
    }
  }
  finish(false);
  return subpaths;
};

const pointAt = (segment: Segment, t: number): Point => {
  if (segment.length === 2) return lerp(segment[0], segment[1], t);
  const [a, b, c, d] = segment;
  const [ab, bc, cd] = [lerp(a, b, t), lerp(b, c, t), lerp(c, d, t)];
  return lerp(lerp(ab, bc, t), lerp(bc, cd, t), t);
};

/** The part of a segment after `t`. */
const after = (segment: Segment, t: number): Segment => {
  if (segment.length === 2) return [lerp(segment[0], segment[1], t), segment[1]];
  const [a, b, c, d] = segment;
  const [ab, bc, cd] = [lerp(a, b, t), lerp(b, c, t), lerp(c, d, t)];
  const [abc, bcd] = [lerp(ab, bc, t), lerp(bc, cd, t)];
  return [lerp(abc, bcd, t), bcd, cd, d];
};

const reversed = (segments: ReadonlyArray<Segment>): Segment[] =>
  segments
    .map((segment): Segment =>
      segment.length === 2
        ? [segment[1], segment[0]]
        : [segment[3], segment[2], segment[1], segment[0]],
    )
    .reverse();

/** Drops everything within `radius` of the path's start. */
const trimStart = (segments: ReadonlyArray<Segment>, radius: number): Segment[] => {
  if (radius <= 0) return [...segments];
  const origin = segments[0]![0];
  for (const [i, segment] of segments.entries()) {
    if (distance(origin, segment[segment.length - 1]!) <= radius) continue;
    let [inside, outside] = [0, 1];
    for (let step = 0; step < CURVE_STEPS; step++) {
      const middle = (inside + outside) / 2;
      if (distance(origin, pointAt(segment, middle)) < radius) inside = middle;
      else outside = middle;
    }
    return [after(segment, outside), ...segments.slice(i + 1)];
  }
  return [];
};

const toPathData = (segments: ReadonlyArray<Segment>, closed: boolean): string => {
  const at = ({ x, y }: Point): string => `${x.toFixed(2)},${y.toFixed(2)}`;
  if (segments.length === 0) return '';
  const steps = segments.map((segment) =>
    segment.length === 2
      ? `L${at(segment[1])}`
      : `C${at(segment[1])} ${at(segment[2])} ${at(segment[3])}`,
  );
  return `M${at(segments[0]![0])} ${steps.join(' ')}${closed ? ' Z' : ''}`;
};

const flatten = ({ segments, closed }: Subpath): Point[] => {
  const points: Point[] = [segments[0]![0]];
  for (const segment of segments) {
    if (segment.length === 2) points.push(segment[1]);
    else for (let i = 1; i <= CURVE_STEPS; i++) points.push(pointAt(segment, i / CURVE_STEPS));
  }
  if (closed && points.length > 1 && distance(points[0]!, points[points.length - 1]!) < 0.01)
    points.pop();
  return points;
};

/** The path `offset` px to the right of its drawing direction, mitred. */
const offsetPath = (subpath: Subpath, offset: number): string => {
  const points = flatten(subpath);
  const count = points.length;
  const normal = (from: Point, to: Point): Point => {
    const length = distance(from, to) || 1;
    return { x: -(to.y - from.y) / length, y: (to.x - from.x) / length };
  };
  const moved = points.map((point, i): Point => {
    const previous = points[(i - 1 + count) % count]!;
    const next = points[(i + 1) % count]!;
    const before = subpath.closed || i > 0 ? normal(previous, point) : normal(point, next);
    const behind = subpath.closed || i < count - 1 ? normal(point, next) : before;
    const sum = { x: before.x + behind.x, y: before.y + behind.y };
    const scale = Math.min(MITER_LIMIT, 2 / Math.max(1e-6, sum.x * sum.x + sum.y * sum.y));
    return { x: point.x + sum.x * scale * offset, y: point.y + sum.y * scale * offset };
  });
  return `M${moved.map(({ x, y }) => `${x.toFixed(2)},${y.toFixed(2)}`).join(' L')}${subpath.closed ? ' Z' : ''}`;
};

interface DrawnEnd {
  readonly svg: string;
  /** How much of the line the end replaces. */
  readonly trimPx: number;
}

const drawEnd = (
  end: LineEnd | null,
  segments: ReadonlyArray<Segment>,
  style: LineStyle,
): DrawnEnd => {
  if (end === null) return { svg: '', trimPx: 0 };
  const base = Math.max(style.widthPx, MIN_END_BASE_PX);
  const half = (END_SCALE[end.width] * base) / 2;
  const length = END_SCALE[end.length] * base;
  const tip = segments[0]![0];
  // An open arrow is two strokes as heavy as the line; this is how far their
  // mitred corner reaches past the centre of the joint.
  const inset = (style.widthPx / 2) * (Math.hypot(half, length) / half);
  // The end lies along the chord to where the line meets it, not the tangent at
  // the very tip, which on a tight curve points somewhere else.
  const joint =
    end.type === 'arrow' ? inset : end.type === 'stealth' ? length * STEALTH_NOTCH : length;
  const rest = trimStart(segments, joint);
  const toward = rest[0]?.[0] ?? segments[segments.length - 1]!.at(-1)!;
  const span = distance(tip, toward) || 1;
  const [ux, uy] = [(toward.x - tip.x) / span, (toward.y - tip.y) / span];
  // `along` runs from the tip into the line, `across` to its side.
  const at = (along: number, across: number): string =>
    `${(tip.x + ux * along - uy * across).toFixed(2)},${(tip.y + uy * along + ux * across).toFixed(2)}`;
  const opacity = style.opacity < 1 ? ` fill-opacity="${style.opacity.toFixed(3)}"` : '';
  const solid = (d: string): string => `<path d="${d}" fill="${end.color}"${opacity}/>`;
  switch (end.type) {
    case 'triangle':
      return {
        svg: solid(`M${at(0, 0)} L${at(length, half)} L${at(length, -half)} Z`),
        trimPx: length * 0.95,
      };
    case 'stealth':
      return {
        svg: solid(
          `M${at(0, 0)} L${at(length, half)} L${at(length * STEALTH_NOTCH, 0)} L${at(length, -half)} Z`,
        ),
        trimPx: length * STEALTH_NOTCH * 0.95,
      };
    case 'diamond':
      return {
        svg: solid(
          `M${at(-length / 2, 0)} L${at(0, half)} L${at(length / 2, 0)} L${at(0, -half)} Z`,
        ),
        trimPx: 0,
      };
    case 'oval': {
      const angle = (Math.atan2(uy, ux) * 180) / Math.PI;
      return {
        svg: `<ellipse rx="${(length / 2).toFixed(2)}" ry="${half.toFixed(2)}" transform="translate(${tip.x.toFixed(2)} ${tip.y.toFixed(2)}) rotate(${angle.toFixed(2)})" fill="${end.color}"${opacity}/>`,
        trimPx: 0,
      };
    }
    case 'arrow': {
      const strokeOpacity =
        style.opacity < 1 ? ` stroke-opacity="${style.opacity.toFixed(3)}"` : '';
      return {
        svg: `<path d="M${at(length + inset, half)} L${at(inset, 0)} L${at(length + inset, -half)}" fill="none" stroke="${end.color}" stroke-width="${style.widthPx.toFixed(2)}" stroke-linecap="round" stroke-linejoin="miter" stroke-miterlimit="10"${strokeOpacity}/>`,
        trimPx: inset,
      };
    }
    default:
      return { svg: '', trimPx: 0 };
  }
};

/** Whether {@link strokePathSvg} is needed instead of plain stroke attributes. */
export const needsLinePath = (style: LineStyle): boolean =>
  style.head !== null || style.tail !== null || stripesOf(style) !== null;

const stripesOf = (style: LineStyle): ReadonlyArray<readonly [number, number]> | null =>
  style.compound === null ? null : (COMPOUND_STRIPES[style.compound] ?? null);

const strokeSvg = (d: string, color: string, widthPx: number, attrs: string): string =>
  `<path d="${d}" fill="none" stroke="${color}" stroke-width="${widthPx.toFixed(2)}"${attrs ? ` ${attrs}` : ''}/>`;

// Large enough for any slide, and in user space: a bounding box of a straight
// line has no area for a mask to cover.
const maskSvg = (id: string, content: string): string =>
  `<mask id="${id}" maskUnits="userSpaceOnUse" x="-10000" y="-10000" width="30000" height="30000">${content}</mask>`;

/**
 * A compound line. Dashes and caps belong to the whole line, not to each
 * stripe, so those are painted as one stroke with the gaps between the stripes
 * cut out of it. A cap stays solid.
 */
const compoundSvg = (
  subpath: Subpath,
  stripes: ReadonlyArray<readonly [number, number]>,
  style: LineStyle,
  mintId: () => string,
): string => {
  const width = style.widthPx;
  const centre = toPathData(subpath.segments, subpath.closed);
  const opacity = style.opacity < 1 ? ` stroke-opacity="${style.opacity.toFixed(3)}"` : '';
  const miter = 'stroke-linejoin="miter" stroke-miterlimit="8"';
  const at = (offset: number): string =>
    offset === 0 ? centre : offsetPath(subpath, offset * width);
  const capped = style.cap !== 'flat' && (!subpath.closed || style.dash !== null);
  if (style.dash === null && !capped) {
    return stripes
      .map(([offset, share]) =>
        strokeSvg(at(offset), style.stroke, share * width, `${miter}${opacity}`),
      )
      .join('');
  }
  const gaps = stripes
    .slice(1)
    .map(([offset, share], i) => {
      const from = stripes[i]![0] + stripes[i]![1] / 2;
      const to = offset - share / 2;
      return strokeSvg(at((from + to) / 2), '#000', (to - from) * width, miter);
    })
    .join('');
  const dash = style.dash
    ? ` stroke-dasharray="${style.dash.array}" stroke-dashoffset="${style.dash.offset}"`
    : '';
  const cap = capped ? ` stroke-linecap="${style.cap === 'rnd' ? 'round' : 'square'}"` : '';
  const [stripeMask, dashMask] = [mintId(), mintId()];
  const uncapped = capped
    ? maskSvg(dashMask, strokeSvg(centre, '#fff', width * 2, `${miter}${dash}`))
    : '';
  const cut = `<rect x="-10000" y="-10000" width="30000" height="30000" fill="#fff"/><g${capped ? ` mask="url(#${dashMask})"` : ''}>${gaps}</g>`;
  return `<defs>${uncapped}${maskSvg(stripeMask, cut)}</defs><g mask="url(#${stripeMask})">${strokeSvg(centre, style.stroke, width, `${miter}${dash}${cap}${opacity}`)}</g>`;
};

/** Strokes `d` with a line's ends and compound stripes. */
export const strokePathSvg = (d: string, style: LineStyle, mintId: () => string): string => {
  const stripes = stripesOf(style);
  return parsePath(d)
    .map((subpath) => {
      let { segments } = subpath;
      let ends = '';
      // A closed outline has no ends to put an arrowhead on.
      if (!subpath.closed) {
        const head = drawEnd(style.head, segments, style);
        const tail = drawEnd(style.tail, reversed(segments), style);
        ends = head.svg + tail.svg;
        segments = trimStart(segments, head.trimPx);
        if (segments.length > 0) segments = reversed(trimStart(reversed(segments), tail.trimPx));
      }
      if (segments.length === 0) return ends;
      const trimmed: Subpath = { segments, closed: subpath.closed };
      const body =
        stripes === null
          ? strokeSvg(
              toPathData(segments, subpath.closed),
              style.stroke,
              style.widthPx,
              style.attrs,
            )
          : compoundSvg(trimmed, stripes, style, mintId);
      return body + ends;
    })
    .join('');
};
