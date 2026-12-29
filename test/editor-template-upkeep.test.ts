import { describe, expect, it } from 'vitest';
import {
  applyHeaderFooter,
  inheritHeaderFooter,
  readHeaderFooter,
} from '../packages/editor/src/core/header-footer.ts';
import { fitReplacedImage } from '../packages/editor/src/core/image-fit.ts';
import {
  addSlide,
  addSlideImage,
  createPresentation,
  findSlideLayout,
  getShapeBounds,
  inches,
  setShapeImageCrop,
} from '../src/api/index.ts';

const PNG = Uint8Array.from(
  atob(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  ),
  (char) => char.charCodeAt(0),
);
const deck = () => {
  const pres = createPresentation();
  const add = (name: string) => addSlide(pres, { layout: findSlideLayout(pres, name)! });
  return { pres, add };
};
const shown = { date: null, slideNumber: true, footer: 'Confidential' };
const settings = { ...shown, hideOnTitle: true };

describe('a new slide', () => {
  it('shows the number and footer of the slide before it', () => {
    const { pres, add } = deck();
    const first = add('Title and Content');
    applyHeaderFooter(pres, first, settings);
    const next = add('Title and Content');
    inheritHeaderFooter(pres, next, first);
    expect(readHeaderFooter(next)).toEqual(shown);
  });

  it('asks another slide when a title slide hides them', () => {
    const { pres, add } = deck();
    const title = add('Title Slide');
    const content = add('Title and Content');
    for (const slide of [title, content]) applyHeaderFooter(pres, slide, settings);
    const next = add('Title and Content');
    inheritHeaderFooter(pres, next, title);
    expect(readHeaderFooter(next)).toEqual(shown);
  });

  it('shows none when the deck only has empty slots', () => {
    const { pres, add } = deck();
    const first = add('Title and Content');
    const next = add('Title and Content');
    inheritHeaderFooter(pres, next, first);
    expect(readHeaderFooter(next)).toEqual({ date: null, slideNumber: false, footer: null });
  });
});

describe('a replaced picture', () => {
  const picture = (crop: Parameters<typeof setShapeImageCrop>[1]) => {
    const { pres, add } = deck();
    const shape = addSlideImage(add('Title and Content'), PNG, {
      x: inches(1),
      y: inches(1),
      w: inches(2),
      h: inches(2),
    });
    setShapeImageCrop(shape, crop);
    return { pres, shape };
  };

  it('fits the old frame without stretching', () => {
    const { pres, shape } = picture(null);
    fitReplacedImage(pres, shape, { width: 400, height: 100 });
    expect(getShapeBounds(shape)).toEqual({
      x: inches(1),
      y: inches(1.75),
      w: inches(2),
      h: inches(0.5),
    });
  });

  it('keeps the proportions of what the crop leaves', () => {
    const { pres, shape } = picture({ left: 0.25, top: 0, right: 0.25, bottom: 0 });
    fitReplacedImage(pres, shape, { width: 400, height: 100 });
    expect(getShapeBounds(shape)).toMatchObject({ w: inches(2), h: inches(1) });
  });
});
