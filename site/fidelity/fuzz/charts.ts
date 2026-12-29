// Randomized chart specs. Charts need their own part and embedded workbook, so
// they go through the authoring API instead of raw XML.

import type { ChartSpec } from '@office-kit/pptx';
import type { Rng } from './rng.ts';

const CATEGORY_SETS = [
  ['Q1', 'Q2', 'Q3', 'Q4'],
  ['東京', '大阪', '名古屋', '福岡', '札幌', '仙台'],
  ['January forecast', 'February actual', 'March actual', 'April plan', 'May plan'],
] as const;
const FORMATS = ['General', '#,##0', '0%', '0.0'] as const;

const values = (rng: Rng, count: number, signed: boolean): number[] => {
  const scale = rng.pick([1, 10, 100, 2500]);
  return Array.from({ length: count }, () => {
    const magnitude = Math.round((0.1 + rng.next()) * scale * 10) / 10;
    return signed && rng.chance(0.3) ? -magnitude : magnitude;
  });
};

export const chartSpec = (rng: Rng, index: number): { label: string; spec: ChartSpec } => {
  const categories = rng.pick(CATEGORY_SETS);
  const seriesCount = rng.int(1, 4);
  const signed = rng.chance(0.25);
  const series = Array.from({ length: seriesCount }, (_, i) => ({
    name: `Series ${i + 1}`,
    values: values(rng, categories.length, signed),
  }));
  const legend = rng.pick(['r', 'b', 't', undefined] as const);
  const common = {
    categories,
    ...(rng.chance(0.5) ? { title: rng.pick(['Revenue by quarter', '売上推移']) } : {}),
    ...(legend === undefined ? {} : { legend: { position: legend } }),
    ...(rng.chance(0.4)
      ? {
          dataLabels: {
            showValue: true,
            showCategory: false,
            showSeriesName: false,
            showPercent: false,
            numberFormat: rng.pick(FORMATS),
          },
        }
      : {}),
  };
  const axes = {
    valueAxisMajorGridlines: rng.chance(0.7),
    ...(rng.chance(0.3) ? { valueAxisTitle: 'Amount' } : {}),
    ...(rng.chance(0.3) ? { categoryAxisTitle: 'Period' } : {}),
    ...(rng.chance(0.2) ? { valueAxisHidden: true } : {}),
  };
  const grouping = rng.pick(['clustered', 'stacked', 'percentStacked'] as const);
  const single = [{ name: series[0]!.name, values: series[0]!.values.map(Math.abs) }] as const;
  const xy = series.map((s) => ({
    name: s.name,
    values: s.values,
    xValues: values(rng, s.values.length, false),
  }));
  const specs: ReadonlyArray<ChartSpec> = [
    { kind: 'column', series, grouping, ...common, ...axes },
    { kind: 'bar', series, grouping, ...common, ...axes },
    { kind: 'line', series, ...common, ...axes },
    { kind: 'pie', series: single, ...common },
    { kind: 'area', series, ...common, ...axes },
    { kind: 'doughnut', series: single, ...common },
    { kind: 'scatter', series: xy, ...common, categories: [], ...axes },
    { kind: 'radar', series, ...common },
  ];
  const spec = specs[index % specs.length]!;
  return { label: `${JSON.stringify(spec).slice(0, 400)}`, spec };
};
