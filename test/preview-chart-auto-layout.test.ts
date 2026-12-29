// Automatic chart layout, scaling and default styling. The expected positions
// are measured from vector output of the reference desktop app for the same
// charts in a 608.5 × 328.5 px frame, with the theme body font's metrics.

import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import {
  addSlide,
  addSlideChart,
  emu,
  findSlideLayout,
  loadPresentation,
  type ChartSpec,
} from '../src/api/index.ts';
import { buildFontkitMeasurer, renderSlideToSvg } from '../packages/preview/src/node.ts';
import { attrsOf } from './lib/svg-query.ts';

const EMU_PER_PX = 9525;
const PX_PER_PT = 96 / 72;
const PX_PER_MM = 96 / 25.4;
const FRAME = { w: 608.5, h: 328.5 };
const PLOT_FILL = '#FFFFCC';
const measureText = buildFontkitMeasurer();

// The chart sits at the slide's origin, so positions are frame-relative.
async function render(spec: ChartSpec) {
  const pres = await loadPresentation(
    await readFile(new URL('./fixtures/minimal/blank.pptx', import.meta.url)),
  );
  const slide = addSlide(pres, { layout: findSlideLayout(pres, 'Blank')! });
  addSlideChart(slide, {
    x: emu(0),
    y: emu(0),
    w: emu(FRAME.w * EMU_PER_PX),
    h: emu(FRAME.h * EMU_PER_PX),
    spec: { ...spec, plotAreaFill: PLOT_FILL },
  });
  return renderSlideToSvg(pres, slide, { textLayout: 'svg', measureText });
}

const plotOf = (svg: string) => {
  const plot = attrsOf(svg, 'rect').find((r) => r.fill === PLOT_FILL)!;
  const [x, y, w, h] = [plot.x, plot.y, plot.width, plot.height].map(Number) as [
    number,
    number,
    number,
    number,
  ];
  return { left: x, top: y, right: x + w, bottom: y + h };
};

const texts = (svg: string) =>
  [...svg.matchAll(/<text x="([\d.-]+)" y="([\d.-]+)" ([^>]*)>([^<]*)<\/text>/g)].map((m) => ({
    x: Number(m[1]),
    y: Number(m[2]),
    attrs: m[3]!,
    text: m[4]!,
  }));

const textOf = (svg: string, text: string) => texts(svg).find((t) => t.text === text)!;

// Measured positions are rounded to the reference's own pixel grid.
const near = (actual: number, expected: number) =>
  expect(Math.abs(actual - expected), `${actual} vs ${expected}`).toBeLessThan(1);

const quarters = ['Q1', 'Q2', 'Q3', 'Q4'];
const months = ['January forecast', 'February actual', 'March actual', 'April plan', 'May plan'];
const showValue = {
  showValue: true,
  showCategory: false,
  showSeriesName: false,
  showPercent: false,
};

describe('automatic chart layout', () => {
  it('stacks a title, a top legend, tick labels and a side axis title around the plot', async () => {
    const svg = await render({
      kind: 'column',
      categories: quarters,
      series: [
        { name: 'Series 1', values: [5.8, 6, 7.3, 8.5] },
        { name: 'Series 2', values: [847.5, 2532.8, 733.9, 2225.1] },
      ],
      title: 'Revenue by quarter',
      legend: { position: 't' },
      valueAxisTitle: 'Amount',
    });
    const plot = plotOf(svg);

    near(plot.left, 76.3);
    near(plot.top, 75.2);
    near(plot.right, 593.8);
    near(plot.bottom, 295.1);
    // Value labels: every 500 up to 3000, in full.
    expect(
      texts(svg)
        .filter((t) => /^\d+$/.test(t.text))
        .map((t) => t.text),
    ).toEqual(['0', '500', '1000', '1500', '2000', '2500', '3000']);
    near(textOf(svg, 'Amount').x, 25.45);
  });

  it('gives East Asian category labels their taller line under the axis', async () => {
    const plot = plotOf(
      await render({
        kind: 'line',
        categories: ['東京', '大阪', '名古屋', '福岡', '札幌', '仙台'],
        series: [{ name: 'Series 1', values: [864.9, 1667.9, 684.5, 2497.7, 487.7, 1149.7] }],
        legend: { position: 'b' },
      }),
    );

    near(plot.left, 48.1);
    near(plot.top, 14.8);
    near(plot.bottom, 257);
  });

  it('puts area categories on the plot edges and keeps their labels in the frame', async () => {
    const svg = await render({
      kind: 'area',
      categories: months,
      series: [{ name: 'S', values: [709.3, 1616.1, 497.4, 2435.3, 1783.7] }],
    });
    const plot = plotOf(svg);

    near(plot.left, 59.1);
    near(plot.right, 568.7);
    near(textOf(svg, months[0]!).x, plot.left);
    near(textOf(svg, months[4]!).x, plot.right);
  });

  it('leaves room for a legend on the right', async () => {
    const svg = await render({
      kind: 'pie',
      categories: quarters,
      series: [{ name: 'S', values: [1, 2, 3, 4] }],
      legend: { position: 'r' },
    });

    near(plotOf(svg).right, 547.5);
    near(textOf(svg, 'Q1').x, 579.3);
  });

  it('keeps category labels next to a zero line inside the plot', async () => {
    const svg = await render({
      kind: 'column',
      categories: months,
      series: [{ name: 'S', values: [1431.7, 1810, 1432.4, 2468.7, -1600.1] }],
      legend: { position: 't' },
      valueAxisHidden: true,
    });

    near(plotOf(svg).bottom, 313.8);
    const axis = attrsOf(svg, 'line').find((l) => Number(l.x2) - Number(l.x1) > 500)!;
    near(Number(axis.y1), 207);
    expect(textOf(svg, 'May plan').y - Number(axis.y1)).toBeLessThan(25);
  });

  it('wraps a category label that is wider than its slot instead of cutting it off', async () => {
    const svg = await render({
      kind: 'column',
      categories: ['Customers waiting for a reply from support', 'Q2', 'Q3', 'Q4', 'Q5'],
      series: [{ name: 'S', values: [1, 2, 3, 4, 5] }],
    });

    const lines = [...svg.matchAll(/<tspan[^>]*>([^<]*)<\/tspan>/g)].map((m) => m[1]!);
    expect(lines.join(' ')).toBe('Customers waiting for a reply from support');
    expect(plotOf(svg).bottom).toBeLessThan(295.1 - 16 * (lines.length - 1));
  });
});

describe('automatic axis scale', () => {
  const scaleLabels = (svg: string) =>
    texts(svg)
      .filter((t) => /^-?[\d.]+%?$/.test(t.text))
      .map((t) => t.text);

  it('starts a percent-stacked axis after zero when one series fills every stack', async () => {
    const svg = await render({
      kind: 'bar',
      grouping: 'percentStacked',
      categories: quarters,
      series: [
        { name: 'S1', values: [36.7, 70, 103.9, 80.2] },
        { name: 'S2', values: [0.4, 0.9, 0.7, 0.8] },
        { name: 'S3', values: [0.9, 0.6, 0.2, 0.6] },
        { name: 'S4', values: [0.6, 0.8, 0.3, 0.8] },
      ],
    });

    expect(scaleLabels(svg)).toEqual(
      ['92', '93', '94', '95', '96', '97', '98', '99', '100'].map((v) => `${v}%`),
    );
  });

  it('takes larger steps when the axis is short', async () => {
    const svg = await render({
      kind: 'radar',
      categories: months,
      series: [{ name: 'S', values: [109.4, 95, 61, 10.9, 102] }],
    });

    expect(scaleLabels(svg)).toEqual(['0', '20', '40', '60', '80', '100', '120']);
  });

  it('groups thousands only when the number format does', async () => {
    const chart = (numberFormat: string) =>
      render({
        kind: 'column',
        categories: ['A'],
        series: [{ name: 'S', values: [2598.9] }],
        valueAxisHidden: true,
        dataLabels: { ...showValue, numberFormat },
      });

    expect(await chart('General')).toContain('>2598.9</text>');
    expect(await chart('0.0')).toContain('>2598.9</text>');
    expect(await chart('#,##0')).toContain('>2,599</text>');
  });
});

describe('default chart styling', () => {
  it('sets chart text in the theme body font at 10 pt black, with a bold title', async () => {
    const svg = await render({
      kind: 'column',
      categories: quarters,
      series: [{ name: 'S', values: [1, 2, 3, 4] }],
      title: 'Title',
    });

    expect(svg).toMatch(/<g[^>]* font-family="Carlito">/);
    expect(textOf(svg, 'Q1').attrs).toContain('font-size="13.3" fill="#000000"');
    expect(textOf(svg, 'Q1').attrs).not.toContain('font-weight');
    expect(textOf(svg, 'Title').attrs).toContain('font-size="13.3" fill="#000000" font-weight');
  });

  it('puts line labels right of their points and repeats line and marker in the legend', async () => {
    const svg = await render({
      kind: 'line',
      categories: ['A', 'B'],
      series: [{ name: 'S', values: [51, 60], color: '#123456' }],
      legend: { position: 'b' },
      dataLabels: showValue,
    });

    const line = attrsOf(svg, 'path').find((p) => p.stroke === '#123456')!;
    expect(Number(line['stroke-width'])).toBe(3);
    const firstX = Number(/^M([\d.]+),/.exec(line.d!)![1]);
    near(textOf(svg, '51').x - firstX, 12.6);
    expect(textOf(svg, '51').attrs).toContain('text-anchor="start"');
    const key = attrsOf(svg, 'line').find((l) => l.stroke === '#123456')!;
    near(Number(key.x2) - Number(key.x1), 25.6);
    // Two points and the legend key.
    expect(attrsOf(svg, 'polygon').filter((p) => p.fill === '#123456')).toHaveLength(3);
  });

  it('keeps a line label above its point 1 mm clear of the marker', async () => {
    const labelPt = 12;
    const markerPt = 7;
    const svg = await render({
      kind: 'line',
      categories: ['A', 'B'],
      series: [{ name: 'Rate', values: [55, 55], markerSymbol: 'circle', markerSizePt: markerPt }],
      valueAxis: { min: 0, max: 110 },
      dataLabels: { ...showValue, position: 't', textStyle: { sizePt: labelPt } },
    });
    const plot = plotOf(svg);
    const descent = labelPt * PX_PER_PT * 0.269;

    expect(textOf(svg, '55').y).toBeCloseTo(
      (plot.top + plot.bottom) / 2 - (markerPt * PX_PER_PT) / 2 - PX_PER_MM - descent,
      1,
    );
  });

  it('paints later areas over earlier ones, without outlines', async () => {
    const svg = await render({
      kind: 'area',
      categories: ['A', 'B'],
      series: [
        { name: 'S1', values: [1, 2], color: '#111111' },
        { name: 'S2', values: [3, 4], color: '#222222' },
      ],
    });

    const paths = attrsOf(svg, 'path').filter((p) => /^#(1|2){6}$/.test(p.fill ?? ''));
    expect(paths.map((p) => p.fill)).toEqual(['#111111', '#222222']);
    expect(attrsOf(svg, 'path').some((p) => /^#(1|2){6}$/.test(p.stroke ?? ''))).toBe(false);
  });

  it('draws pie slices without borders and shrinks the pie when it has labels', async () => {
    const radius = async (labels: boolean) => {
      const svg = await render({
        kind: 'pie',
        categories: quarters,
        series: [{ name: 'S', values: [1, 2, 3, 4], color: '#123456' }],
        ...(labels ? { dataLabels: showValue } : {}),
      });
      const slice = attrsOf(svg, 'path').find((p) => p.fill === '#123456')!;
      expect(slice.stroke).toBe('none');
      return Number(/A([\d.]+),/.exec(slice.d!)![1]);
    };

    near(await radius(false), (FRAME.h - 2 * 14.7) / 2);
    near(await radius(true), ((FRAME.h - 2 * 14.7) / 2) * 0.861);
  });

  it('fills a pie whose only value takes the whole circle', async () => {
    const svg = await render({
      kind: 'pie',
      categories: ['A'],
      series: [{ name: 'S', values: [5], color: '#123456' }],
    });

    const slice = attrsOf(svg, 'path').find((p) => p.fill === '#123456')!;
    expect(slice.d!.match(/A/g)).toHaveLength(2);
  });

  it('inverts negative bars to white with an outline', async () => {
    const svg = await render({
      kind: 'column',
      categories: ['A', 'B'],
      series: [{ name: 'S', values: [5, -5], color: '#123456', invertIfNegative: true }],
    });

    expect(attrsOf(svg, 'rect').filter((r) => r.fill === '#123456')).toHaveLength(1);
    expect(attrsOf(svg, 'rect').some((r) => r.stroke === '#000000')).toBe(true);
  });

  it('draws radar rings only when the axis has gridlines', async () => {
    const rings = async (valueAxisMajorGridlines: boolean) =>
      attrsOf(
        await render({
          kind: 'radar',
          categories: months,
          series: [{ name: 'S', values: [1, 2, 3, 4, 5], color: '#123456' }],
          valueAxisMajorGridlines,
        }),
        'polygon',
      ).filter((p) => p.stroke !== '#123456').length;

    expect(await rings(false)).toBe(0);
    expect(await rings(true)).toBe(5);
  });
});
