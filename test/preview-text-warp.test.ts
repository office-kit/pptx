// Text warps: how `<a:prstTxWarp>` is read and where the preview puts glyphs.

import { describe, expect, it } from 'vitest';
import {
  addBlankSlide,
  addSlideTextBox,
  createPresentation,
  getShapeTextWarp,
  getSlideShapes,
  getSlides,
  inches,
  loadPresentation,
  savePresentation,
} from '@office-kit/pptx';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { renderSlideToSvg } from '../packages/preview/src/index.ts';

const warped = async (warp: string) => {
  const pres = createPresentation();
  addSlideTextBox(addBlankSlide(pres), {
    x: inches(1),
    y: inches(1),
    w: inches(4),
    h: inches(2),
    text: 'AB CD',
  });
  const files = unzipSync(await savePresentation(pres));
  const path = 'ppt/slides/slide1.xml';
  const xml = strFromU8(files[path]!).replace(
    /<a:bodyPr([^>]*?)(?:\/>|>.*?<\/a:bodyPr>)/s,
    `<a:bodyPr$1>${warp}</a:bodyPr>`,
  );
  files[path] = strToU8(xml);
  const loaded = await loadPresentation(zipSync(files));
  const slide = getSlides(loaded)[0]!;
  return { pres: loaded, slide, shape: getSlideShapes(slide)[0]! };
};
const matrices = (svg: string): number[][] =>
  [...svg.matchAll(/transform="matrix\(([^)]+)\)"/g)].map((m) => m[1]!.split(' ').map(Number));

describe('text warps', () => {
  it('reads the preset and its adjustments', async () => {
    const { shape } = await warped(
      '<a:prstTxWarp prst="textWave1"><a:avLst><a:gd name="adj1" fmla="val 20000"/><a:gd name="adj2" fmla="val -500"/></a:avLst></a:prstTxWarp>',
    );
    expect(getShapeTextWarp(shape)).toEqual({
      preset: 'textWave1',
      adjust: { adj1: 20000, adj2: -500 },
    });
  });

  it('reads textNoShape as no warp', async () => {
    const { shape } = await warped('<a:prstTxWarp prst="textNoShape"><a:avLst/></a:prstTxWarp>');
    expect(getShapeTextWarp(shape)).toBeNull();
  });

  it('stretches plain text across the whole shape', async () => {
    const { pres, slide } = await warped(
      '<a:prstTxWarp prst="textPlain"><a:avLst/></a:prstTxWarp>',
    );
    const glyphs = matrices(renderSlideToSvg(pres, slide));
    expect(glyphs).toHaveLength(4);
    for (const [, b, c] of glyphs) expect([Math.abs(b!), Math.abs(c!)]).toEqual([0, 0]);
    // The first glyph starts at the shape's edge, not inside its inset.
    expect(glyphs[0]![4]).toBeCloseTo(96, 1);
  });

  it('runs an arch along the ellipse without resizing the glyphs', async () => {
    const { pres, slide } = await warped(
      '<a:prstTxWarp prst="textArchUp"><a:avLst/></a:prstTxWarp>',
    );
    const glyphs = matrices(renderSlideToSvg(pres, slide));
    expect(glyphs).toHaveLength(4);
    for (const [a, b] of glyphs) expect(Math.hypot(a!, b!)).toBeCloseTo(1, 3);
    // Left-aligned text climbs from the ellipse's left end.
    expect(glyphs[0]![1]).toBeLessThan(0);
  });

  it.each(['textRingInside', 'constructor'])('lays %s out as ordinary text', async (prst) => {
    const { pres, slide } = await warped(`<a:prstTxWarp prst="${prst}"><a:avLst/></a:prstTxWarp>`);
    const svg = renderSlideToSvg(pres, slide);
    expect(matrices(svg)).toHaveLength(0);
    expect(svg).toContain('AB CD');
  });
});
