import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import {
  addSlide,
  addSlideChart,
  findSlideLayout,
  inches,
  loadPresentation,
  type ChartSpec,
  type ComboChartSpec,
  type ReadChartSpec,
} from '../src/api/index.ts';
import { renderSlideToSvg } from '../packages/preview/src/index.ts';
import { attrsOf } from './lib/svg-query.ts';

const CATEGORY_COLOR = '#11AA11';
const VALUE_COLOR = '#AA1111';
const PLOT_FILL = '#FFFFCC';
const plotFrame = (svg: string) => {
  const plot = attrsOf(svg, 'rect').find((r) => r.fill === PLOT_FILL)!;
  const [left, top, width, height] = [plot.x, plot.y, plot.width, plot.height].map(Number) as [
    number,
    number,
    number,
    number,
  ];
  return { left, top, width, height, bottom: top + height };
};
async function render(spec: ChartSpec) {
  const pres = await loadPresentation(
    await readFile(new URL('./fixtures/minimal/blank.pptx', import.meta.url)),
  );
  const slide = addSlide(pres, { layout: findSlideLayout(pres, 'Blank')! });
  addSlideChart(slide, { x: inches(1), y: inches(1), w: inches(8), h: inches(5), spec });
  return renderSlideToSvg(pres, slide);
}
type AxisOverrides = Pick<
  ReadChartSpec,
  | 'valueAxisHidden'
  | 'valueAxisLineHidden'
  | 'categoryAxisHidden'
  | 'categoryAxisLineHidden'
  | 'categoryAxisMajorTickMark'
  | 'categoryAxisMinorTickMark'
>;
// `ChartSpec` is a union over `kind`, so spreading one and adding axis
// properties loses the member. Bar / column / line / area share one member
// (`ComboChartSpec`), so they are built through it.
type PlainSpec = ComboChartSpec;
// Only the axis knobs these tests set: `Omit<…, 'kind'>` would also carry the
// mutually exclusive category-axis fields, whose `never` members cannot be
// spread back in.
type PlainOverrides = Partial<
  Pick<
    PlainSpec,
    | 'series'
    | 'valueAxis'
    | 'valueAxisMajorGridlines'
    | 'valueAxisMajorGridlineColor'
    | 'valueAxisMinorGridlines'
    | 'valueAxisMinorGridlineColor'
    | 'valueAxisMinorGridlineWidthEmu'
    | 'valueAxisHidden'
    | 'valueAxisLineHidden'
    | 'categoryAxisHidden'
    | 'categoryAxisLineHidden'
    | 'categoryAxisMajorTickMark'
    | 'categoryAxisMinorTickMark'
  >
>;

function plainChart(
  kind: 'column' | 'bar' | 'line' | 'area' | 'combo',
  overrides: PlainOverrides = {},
): PlainSpec {
  const { series, ...rest } = overrides;
  return {
    categories: ['Q1', 'Q2'],
    valueAxis: { min: 0, max: 100, majorUnit: 20 },
    plotAreaFill: PLOT_FILL,
    valueAxisLineColor: VALUE_COLOR,
    categoryAxisLineColor: CATEGORY_COLOR,
    ...rest,
    kind: kind === 'combo' ? 'column' : kind,
    series: series ?? [
      { name: 'S', values: [20, 60] },
      ...(kind === 'combo' ? [{ name: 'Line', values: [30, 40], chartKind: 'line' as const }] : []),
    ],
  };
}

function chart(
  kind: 'column' | 'bar' | 'line' | 'area' | 'combo' | 'scatter' | 'bubble',
  overrides: AxisOverrides = {},
): ChartSpec {
  const common = {
    categories: ['Q1', 'Q2'],
    valueAxis: { min: 0, max: 100, majorUnit: 20 },
    plotAreaFill: PLOT_FILL,
    valueAxisLineColor: VALUE_COLOR,
    categoryAxisLineColor: CATEGORY_COLOR,
    ...overrides,
  };
  const xy = { name: 'S', values: [20, 60], xValues: [1, 2] };
  if (kind === 'scatter') return { ...common, kind, series: [xy] };
  if (kind === 'bubble') return { ...common, kind, series: [{ ...xy, bubbleSizes: [5, 10] }] };
  return plainChart(kind, overrides);
}
const spines = (svg: string) =>
  attrsOf(svg, 'line').filter(
    (l) => Math.abs(Number(l.x1) - Number(l.x2)) > 20 || Math.abs(Number(l.y1) - Number(l.y2)) > 20,
  );

describe.each(['column', 'bar', 'line', 'area', 'combo'] as const)('%s axis visibility', (kind) => {
  it('hides only the spines, retaining labels and ticks', async () => {
    const svg = await render(
      chart(kind, { valueAxisLineHidden: true, categoryAxisLineHidden: true }),
    );
    expect(spines(svg)).toHaveLength(0);
    expect(svg).toContain('>Q1</text>');
    expect(svg).toContain('>100</text>');
    // Bar-family category axes are written without major ticks by default; an
    // area chart has one tick per category, a line chart one per band edge.
    expect(attrsOf(svg, 'line')).toHaveLength(kind === 'line' ? 9 : kind === 'area' ? 8 : 6);
  });
  it.each(['value', 'category'] as const)('hides only the %s axis spine', async (axis) => {
    const svg = await render(
      chart(kind, {
        valueAxisLineHidden: axis === 'value',
        categoryAxisLineHidden: axis === 'category',
      }),
    );
    const coloredSpines = spines(svg).filter(
      (l) => l.stroke === CATEGORY_COLOR || l.stroke === VALUE_COLOR,
    );
    expect(coloredSpines).toHaveLength(1);
    expect(coloredSpines[0]?.stroke).toBe(axis === 'value' ? CATEGORY_COLOR : VALUE_COLOR);
    expect(svg).toContain('>Q1</text>');
    expect(svg).toContain('>100</text>');
  });
  it('keeps explicitly visible spines', async () => {
    const svg = await render(
      chart(kind, { valueAxisLineHidden: false, categoryAxisLineHidden: false }),
    );
    expect(
      spines(svg).filter((l) => l.stroke === CATEGORY_COLOR || l.stroke === VALUE_COLOR),
    ).toHaveLength(2);
  });
  it('still removes the entire axis when AxisHidden is set', async () => {
    const svg = await render(chart(kind, { valueAxisHidden: true, categoryAxisHidden: true }));
    expect(spines(svg)).toHaveLength(0);
    expect(svg).not.toContain('>Q1</text>');
    expect(svg).not.toContain('>100</text>');
  });
});

describe.each(['column', 'bar', 'combo'] as const)('%s category ticks', (kind) => {
  describe.each(['major', 'minor'] as const)('%s marks', (level) => {
    it.each(['none', 'in', 'out', 'cross'] as const)(
      'renders %s marks at the correct positions',
      async (mark) => {
        const svg = await render(
          chart(kind, {
            valueAxisHidden: true,
            categoryAxisLineHidden: true,
            categoryAxisMajorTickMark: level === 'major' ? mark : 'none',
            categoryAxisMinorTickMark: level === 'minor' ? mark : 'none',
          }),
        );
        const ticks = attrsOf(svg, 'line');
        const count = level === 'major' ? 3 : 2;
        expect(ticks).toHaveLength(mark === 'none' ? 0 : count);
        const frame = plotFrame(svg);
        const length = level === 'major' ? 4.2 : 2.5;
        const outward = mark === 'in' ? 0 : length;
        const inward = mark === 'out' ? 0 : -length;
        ticks.forEach((tick, i) => {
          const fraction = (i + (level === 'minor' ? 0.5 : 0)) / 2;
          if (kind === 'bar') {
            expect(Number(tick.x1)).toBeCloseTo(frame.left - outward, 1);
            expect(Number(tick.x2)).toBeCloseTo(frame.left - inward, 1);
            expect(Number(tick.y1)).toBeCloseTo(frame.top + frame.height * fraction, 1);
            expect(tick.y2).toBe(tick.y1);
          } else {
            expect(Number(tick.y1)).toBeCloseTo(frame.bottom + outward, 1);
            expect(Number(tick.y2)).toBeCloseTo(frame.bottom + inward, 1);
            expect(Number(tick.x1)).toBeCloseTo(frame.left + frame.width * fraction, 1);
            expect(tick.x2).toBe(tick.x1);
          }
        });
        expect(svg).toContain('>Q1</text>');
      },
    );
  });
  it('draws no category ticks by default', async () => {
    const svg = await render(chart(kind, { valueAxisHidden: true, categoryAxisLineHidden: true }));
    expect(attrsOf(svg, 'line')).toHaveLength(0);
  });
});

describe.each(['scatter', 'bubble'] as const)('%s numeric axis spines', (kind) => {
  it('honors line-only visibility independently of whole-axis visibility', async () => {
    const svg = await render(
      chart(kind, { valueAxisLineHidden: true, categoryAxisLineHidden: true }),
    );
    expect(spines(svg)).toHaveLength(0);
    expect(svg).toContain('>100</text>');
    expect(attrsOf(svg, 'line').length).toBeGreaterThan(0);
    const hidden = await render(chart(kind, { valueAxisHidden: true, categoryAxisHidden: true }));
    expect(attrsOf(hidden, 'line')).toHaveLength(0);
    expect(hidden).not.toContain('>100</text>');
  });
});

it.each([0.01, 1e-100, Number.MIN_VALUE])(
  'keeps dense value-axis interval %s responsive',
  async (majorUnit) => {
    const svg = await render(
      plainChart('column', {
        valueAxis: { min: 0, max: 100, majorUnit },
        valueAxisMajorGridlines: true,
      }),
    );
    expect(attrsOf(svg, 'line').length).toBeLessThan(2100);
    expect(svg).toContain('>0</text>');
    expect(svg).toContain('>100</text>');
  },
);

it('renders fractional authored ticks without accumulation drift', async () => {
  const svg = await render(
    plainChart('bar', {
      valueAxis: { min: -0.3, max: 0.3, majorUnit: 0.1, numberFormat: '0.0' },
      valueAxisMajorGridlines: true,
      valueAxisMajorGridlineColor: '#ABCDEF',
    }),
  );
  const grid = attrsOf(svg, 'line').filter((line) => line.stroke === '#ABCDEF');
  expect(grid).toHaveLength(7);
  expect(svg).toContain('>0.0</text>');
});

it('finishes automatic ticks when increments are below floating-point precision', async () => {
  const svg = await render(
    plainChart('column', {
      valueAxis: { min: 1e16, max: 1e16 + 2 },
      series: [{ name: 'Large values', values: [1e16, 1e16 + 2] }],
    }),
  );
  expect(attrsOf(svg, 'line').length).toBeLessThan(2100);
  expect(svg).not.toMatch(/(?:NaN|Infinity)/);
});

describe.each(['column', 'bar', 'line', 'area', 'combo'] as const)('%s minor gridlines', (kind) => {
  it('renders authored spacing, color and width without duplicating major gridlines', async () => {
    const svg = await render(
      plainChart(kind, {
        valueAxis: { min: 0, max: 100, majorUnit: 20, minorUnit: 4 },
        valueAxisMajorGridlines: true,
        valueAxisMajorGridlineColor: '#ABCDEF',
        valueAxisMinorGridlines: true,
        valueAxisMinorGridlineColor: '#123456',
        valueAxisMinorGridlineWidthEmu: 9525,
      }),
    );
    const minor = attrsOf(svg, 'line').filter((line) => line.stroke === '#123456');
    expect(minor).toHaveLength(20);
    const frame = plotFrame(svg);
    minor.forEach((line, i) => {
      const fraction = (Math.floor(i / 4) * 20 + ((i % 4) + 1) * 4) / 100;
      expect(Number(line['stroke-width'])).toBe(1);
      if (kind === 'bar') {
        expect(line.x1).toBe(line.x2);
        expect(Number(line.x1)).toBeCloseTo(frame.left + frame.width * fraction, 1);
      } else {
        expect(line.y1).toBe(line.y2);
        expect(Number(line.y1)).toBeCloseTo(frame.bottom - frame.height * fraction, 1);
      }
    });
    expect(attrsOf(svg, 'line').filter((line) => line.stroke === '#ABCDEF')).toHaveLength(6);
  });
});

it.each([undefined, 1e-100])(
  'uses bounded automatic minor spacing for interval %s',
  async (minorUnit) => {
    const svg = await render(
      plainChart('column', {
        valueAxis: {
          min: 0,
          max: 100,
          majorUnit: 20,
          ...(minorUnit === undefined ? {} : { minorUnit }),
        },
        valueAxisMinorGridlines: true,
      }),
    );
    expect(
      attrsOf(svg, 'line').filter((line) => line['data-chart-gridline'] === 'minor'),
    ).toHaveLength(20);
  },
);

it.each([false, true])(
  'does not draw minor gridlines when disabled or the axis is hidden (%s)',
  async (hidden) => {
    const svg = await render(
      plainChart('column', { valueAxisMinorGridlines: hidden, valueAxisHidden: hidden }),
    );
    expect(svg).not.toContain('data-chart-gridline="minor"');
  },
);
