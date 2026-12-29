import { describe, expect, it } from 'vitest';
import {
  addSlide,
  createPresentation,
  findSlideLayout,
  getShapePlaceholderType,
  getShapeText,
  getSlideLayout,
  getSlideLayoutName,
  getSlideShapes,
  isShapePlaceholder,
  setShapeText,
} from '../src/api/index.ts';
import { changeSlideLayout } from '../packages/editor/src/core/slide-layout.ts';

const types = (slide: Parameters<typeof getSlideShapes>[0]) =>
  getSlideShapes(slide).filter(isShapePlaceholder).map(getShapePlaceholderType);

describe('changeSlideLayout', () => {
  it('swaps the empty placeholders for those of the new layout', () => {
    const pres = createPresentation();
    const slide = addSlide(pres, { layout: findSlideLayout(pres, 'Title and Content')! });
    changeSlideLayout(slide, findSlideLayout(pres, 'Title Slide')!);
    expect(getSlideLayoutName(getSlideLayout(slide)!)).toBe('Title Slide');
    expect(types(slide)).toEqual(['ctrTitle', 'subTitle']);

    changeSlideLayout(slide, findSlideLayout(pres, 'Blank')!);
    expect(getSlideShapes(slide)).toHaveLength(0);
  });

  it('keeps what was typed', () => {
    const pres = createPresentation();
    const slide = addSlide(pres, { layout: findSlideLayout(pres, 'Title and Content')! });
    const [title, body] = getSlideShapes(slide);
    setShapeText(title!, 'Results');
    setShapeText(body!, 'Up 12%');
    changeSlideLayout(slide, findSlideLayout(pres, 'Title Slide')!);
    changeSlideLayout(slide, findSlideLayout(pres, 'Blank')!);
    expect(getSlideShapes(slide).map(getShapeText)).toEqual(['Results', 'Up 12%']);
  });
});
