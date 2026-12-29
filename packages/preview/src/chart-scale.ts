// Automatic value-axis scaling and tick-label number formats for charts.

export interface ValueScale {
  readonly min: number;
  readonly max: number;
  readonly step: number;
}

export interface ScaleInput {
  /** Data range. */
  readonly lo: number;
  readonly hi: number;
  /** Authored `<c:scaling>` bounds; an open bound is chosen from the data. */
  readonly min?: number | undefined;
  readonly max?: number | undefined;
  readonly majorUnit?: number | undefined;
  /** Most major intervals the axis has room for. */
  readonly maxIntervals: number;
  /** Headroom beyond the data as a share of the range. */
  readonly headroom?: number;
}

// The reference desktop app leaves 1/20 of the range beyond the data, and lets
// the axis leave zero only when the data spans less than 1/6 of its largest
// magnitude; the open end then starts half the data range before the data.
const AUTO_HEADROOM = 1 / 20;
const NARROW_RANGE_RATIO = 1 / 6;
const NARROW_RANGE_LEAD = 1 / 2;
// Major steps are 1, 2 or 5 × 10ⁿ, and an axis never has more than ten of them.
const NICE_MULTIPLIERS = [1, 2, 5] as const;
const MAX_AUTO_INTERVALS = 10;
// Absorbs binary-fraction noise when a range divides exactly into steps.
const STEP_TOLERANCE = 1e-9;
// Rounds away the same noise (49.000000000000004) so bounds equal the tick
// values that `intervalTicks` produces.
const AXIS_BOUND_PRECISION = 12;
// Imported files and the editor can author intervals far below a screen pixel.
// Bound preview work without changing the interval stored in the presentation.
const MAX_AXIS_TICKS = 1000;

const niceStep = (range: number, maxIntervals: number): number => {
  if (!(range > 0)) return 1;
  const raw = range / Math.max(1, Math.min(MAX_AUTO_INTERVALS, Math.floor(maxIntervals)));
  const base = 10 ** Math.floor(Math.log10(raw));
  const multiplier = NICE_MULTIPLIERS.find((m) => raw / base <= m + STEP_TOLERANCE) ?? 10;
  return multiplier * base;
};

const snapToStep = (value: number, step: number, round: (x: number) => number): number =>
  Number((round(value / step) * step).toPrecision(AXIS_BOUND_PRECISION));

const openMinimum = (lo: number, hi: number, headroom: number): number => {
  if (lo < 0) return lo - headroom * (Math.max(hi, 0) - lo);
  return hi > lo && hi - lo < hi * NARROW_RANGE_RATIO ? lo - (hi - lo) * NARROW_RANGE_LEAD : 0;
};

export const autoScale = (input: ScaleInput): ValueScale => {
  const lo = input.min ?? Math.min(input.lo, input.max ?? input.lo);
  const hi = input.max ?? Math.max(input.hi, lo);
  const headroom = input.headroom ?? AUTO_HEADROOM;
  // The maximum of all-negative data mirrors the minimum of all-positive data.
  const openMin = input.min ?? openMinimum(lo, hi, headroom);
  const openMax =
    input.max ??
    (hi > 0
      ? hi + headroom * (hi - Math.max(openMin, Math.min(lo, 0)))
      : -openMinimum(-hi, -lo, headroom));
  const step = input.majorUnit ?? niceStep(openMax - openMin, input.maxIntervals);
  const min = input.min ?? snapToStep(openMin, step, Math.floor);
  const max = input.max ?? snapToStep(openMax, step, Math.ceil);
  return { min, max: max > min ? max : min + step, step };
};

export const intervalTicks = (min: number, max: number, step: number): number[] => {
  if (!(step > 0) || !Number.isFinite(step)) return [];
  const start = Math.ceil(min / step - STEP_TOLERANCE) * step;
  const count = Math.floor((max - start) / step + STEP_TOLERANCE) + 1;
  if (!Number.isFinite(count) || count <= 0 || count > MAX_AXIS_TICKS) return [];
  const ticks: number[] = [];
  for (let i = 0; i < count; i++) {
    // Multiplication avoids cumulative rounding drift and an addition loop that
    // never advances when the step is smaller than the value's precision.
    const value = start + i * step;
    if (Number.isFinite(value) && value !== ticks.at(-1)) ticks.push(value);
  }
  return ticks;
};

// Dense or unusable intervals fall back to automatic ticks in the preview; the
// authored setting remains intact for export.
export const axisTicks = (min: number, max: number, step: number): number[] => {
  const ticks = intervalTicks(min, max, step);
  if (ticks.length > 0) return ticks;
  const automatic = intervalTicks(min, max, niceStep(max - min, MAX_AUTO_INTERVALS));
  return automatic.length > 0 ? automatic : [min, max];
};

// "General" shows up to ten significant digits, without grouping or units.
const GENERAL_PRECISION = 10;

const formatGeneral = (v: number): string =>
  v === 0 || !Number.isFinite(v) ? '0' : String(Number(v.toPrecision(GENERAL_PRECISION)));

const formatFixed = (v: number, code: string): string => {
  const decimals = /\.(0+)/.exec(code)?.[1]?.length ?? 0;
  const [int, fraction] = Math.abs(v).toFixed(decimals).split('.');
  const grouped = code.includes(',') ? int!.replace(/\B(?=(\d{3})+(?!\d))/g, ',') : int!;
  return `${v < 0 ? '-' : ''}${grouped}${fraction ? `.${fraction}` : ''}`;
};

// Project a subset of spreadsheet number-format codes onto a label.
// Covers the most common cases real templates emit:
//   - '0%'  / '0.0%'  / '#%' : percent (multiplied by 100)
//   - '#,##0' / '#,##0.0'    : thousand separator
//   - '$#,##0' / '¥#,##0'    : currency prefix
//   - 'm/d/yyyy', 'yyyy-mm-dd': skipped (we don't get Date inputs)
// Unrecognised formats show the plain number, as "General" does.
export const formatChartNumber = (v: number, formatCode: string | undefined): string => {
  if (!formatCode) return formatGeneral(v);
  // Strip quoted "literal" text from the format code. `"\$"#,##0` and `"$"#,##0`
  // are both common encodings of "dollar prefix then formatted number".
  let prefix = '';
  let suffix = '';
  let body = formatCode;
  const leadMatch = /^"((?:\\.|[^"\\])*)"/.exec(body);
  if (leadMatch) {
    prefix = leadMatch[1]!.replace(/\\(.)/g, '$1');
    body = body.slice(leadMatch[0].length);
  } else if (/^[$¥£€]/.test(body)) {
    prefix = body[0]!;
    body = body.slice(1);
  }
  // Trailing quoted literal (rarely a unit suffix like "kg").
  const tailMatch = /"((?:\\.|[^"\\])*)"$/.exec(body);
  if (tailMatch) {
    suffix = tailMatch[1]!.replace(/\\(.)/g, '$1');
    body = body.slice(0, body.length - tailMatch[0].length);
  }
  if (body.includes('%')) {
    const decimals = /0\.(0+)%/.exec(body)?.[1]?.length ?? 0;
    return `${prefix}${(v * 100).toFixed(decimals)}%${suffix}`;
  }
  if (body.includes('#,##') || /\.(0+)/.test(body) || /^0+$/.test(body)) {
    return prefix + formatFixed(v, body) + suffix;
  }
  return prefix + formatGeneral(v) + suffix;
};
