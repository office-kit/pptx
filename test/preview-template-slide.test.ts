// A slide master or layout opened with `getTemplateSlide`, drawn like a slide.

import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { expect, it } from 'vitest';
import {
  getSlideLayout,
  getSlideLayoutPartName,
  getSlideMasterPartNames,
  getSlides,
  getTemplateSlide,
  loadPresentation,
} from '../src/api/index.ts';
import { renderSlideToSvg } from '../packages/preview/src/index.ts';

const load = async () =>
  loadPresentation(
    await readFile(
      fileURLToPath(new URL('./fixtures/minimal/layout-decoration.pptx', import.meta.url)),
    ),
  );
const count = (svg: string, text: string): number => svg.split(text).length - 1;
const PX_PER_PT = 4 / 3;
const TITLE = (44 * PX_PER_PT).toFixed(2);

it('draws a layout once, over its master, with the master text styles', async () => {
  const pres = await load();
  const layout = getSlideLayoutPartName(getSlideLayout(getSlides(pres)[0]!)!);
  const svg = renderSlideToSvg(pres, getTemplateSlide(pres, layout)!);
  expect(count(svg, 'TEMPLATE')).toBe(1);
  expect(svg).toContain(TITLE);
  const onSlide = renderSlideToSvg(pres, getSlides(pres)[0]!);
  expect(count(onSlide, 'TEMPLATE')).toBe(1);
});

it('draws a master with its body levels and without any layout decoration', async () => {
  const pres = await load();
  const master = getTemplateSlide(pres, getSlideMasterPartNames(pres)[0]!)!;
  const svg = renderSlideToSvg(pres, master);
  expect(count(svg, 'TEMPLATE')).toBe(0);
  const sizes = [32, 28, 24, 20].map((pt) => svg.indexOf((pt * PX_PER_PT).toFixed(2)));
  expect(sizes.every((at) => at >= 0)).toBe(true);
  expect(sizes).toEqual([...sizes].sort((a, b) => a - b));
});
