// Line ends, dashes and compound lines, measured against the reference desktop app.

import { describe, expect, it } from 'vitest';
import { strokePathSvg, type LineStyle } from '../packages/preview/src/line-style.ts';

const style = (over: Partial<LineStyle> = {}): LineStyle => ({
  stroke: '#112233',
  widthPx: 4,
  attrs: '',
  cap: 'flat',
  dash: null,
  opacity: 1,
  compound: null,
  head: null,
  tail: null,
  ...over,
});
const draw = (d: string, over: Partial<LineStyle>): string => {
  let id = 0;
  return strokePathSvg(d, style(over), () => `id${id++}`);
};
const end = (type: string, size: 'sm' | 'med' | 'lg' = 'med') =>
  ({ type, width: size, length: size, color: '#112233' }) as const;
const xs = (svg: string): number[] =>
  [...svg.matchAll(/[ML](-?[\d.]+),/g)].map((m) => Number(m[1]));

describe('strokePathSvg', () => {
  it.each([
    ['sm', 2],
    ['med', 3],
    ['lg', 5],
  ] as const)('sizes a %s end %i line widths long and stops the stroke in it', (size, widths) => {
    const svg = draw('M0,0 L200,0', { tail: end('triangle', size) });
    const [stroke, tip] = svg.split(/(?<=\/>)/);
    expect(tip).toContain('fill="#112233"');
    expect(Math.min(...xs(tip!))).toBeCloseTo(200 - widths * 4, 1);
    expect(Math.max(...xs(tip!))).toBeCloseTo(200, 1);
    expect(Math.max(...xs(stroke!))).toBeLessThan(200);
  });

  it('puts no ends on a closed outline', () => {
    const closed = 'M0,0 L100,0 L100,100 Z';
    expect(draw(closed, { head: end('triangle'), tail: end('oval') })).toBe(draw(closed, {}));
  });

  it('draws a double line as two strokes of one third', () => {
    const svg = draw('M0,0 L100,0', { compound: 'dbl', widthPx: 9 });
    const widths = [...svg.matchAll(/stroke-width="([\d.]+)"/g)].map((m) => Number(m[1]));
    expect(widths).toEqual([3, 3]);
  });
});
