// `getTemplateSlide`: a master or layout edited with the shape helpers slides use.

import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import {
  addSlideImage,
  addSlideTextBox,
  emu,
  findShapeById,
  setParagraphAlignment,
  isShapePlaceholder,
  getShapeRunFormat,
  getShapePlaceholderIdx,
  getShapeRunFormatEffective,
  getParagraphPropertiesEffective,
  getShapeBounds,
  getShapeDescription,
  getShapeId,
  getShapeImageBytes,
  getShapeName,
  getShapePlaceholderType,
  getShapeText,
  getSlideLayout,
  getSlideLayoutPartName,
  getSlideMasterPartNames,
  getSlideShapes,
  getSlides,
  getTemplateSlide,
  loadPresentation,
  type PresentationData,
  removeShape,
  savePresentation,
  setShapeDescription,
  setShapeImage,
  setShapePosition,
  setShapeSize,
  setShapeText,
  setShapeTextFormat,
  type SlideData,
} from '../src/api/index.ts';

const PNG = new Uint8Array(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
    'base64',
  ),
);

const load = async (): Promise<PresentationData> =>
  loadPresentation(
    await readFile(
      fileURLToPath(new URL('./fixtures/minimal/layout-decoration.pptx', import.meta.url)),
    ),
  );
const reload = async (pres: PresentationData): Promise<PresentationData> =>
  loadPresentation(await savePresentation(pres));

const parts = (pres: PresentationData): { master: string; layout: string } => ({
  master: getSlideMasterPartNames(pres)[0]!,
  layout: getSlideLayoutPartName(getSlideLayout(getSlides(pres)[0]!)!),
});
const open = (pres: PresentationData, part: string): SlideData => {
  const slide = getTemplateSlide(pres, part);
  if (slide === null) throw new Error(`no template part ${part}`);
  return slide;
};
const named = (slide: SlideData, name: string) =>
  getSlideShapes(slide).find((shape) => getShapeName(shape) === name);

describe('getTemplateSlide', () => {
  it('returns null for a part that is not a master or layout', async () => {
    const pres = await load();
    expect(getTemplateSlide(pres, '/ppt/slides/slide1.xml')).toBeNull();
    expect(getTemplateSlide(pres, '/ppt/slideMasters/missing.xml')).toBeNull();
  });

  it('lists placeholders and decoration of both kinds of part', async () => {
    const pres = await load();
    const { master, layout } = parts(pres);
    expect(named(open(pres, layout), 'Logo')).toBeDefined();
    expect(named(open(pres, master), 'Master Footer Bar')).toBeDefined();
    expect(getSlideShapes(open(pres, master)).map(getShapePlaceholderType)).toContain('sldNum');
  });

  it('swaps, moves and describes a layout logo, and keeps it after saving', async () => {
    const pres = await load();
    const { layout } = parts(pres);
    const logo = named(open(pres, layout), 'Logo')!;
    setShapeImage(logo, PNG);
    setShapePosition(logo, emu(111), emu(222));
    setShapeSize(logo, emu(333000), emu(444000));
    setShapeDescription(logo, 'Company logo');

    const saved = named(open(await reload(pres), layout), 'Logo')!;
    expect(getShapeImageBytes(saved)).toEqual(PNG);
    expect(getShapeBounds(saved)).toEqual({ x: 111, y: 222, w: 333000, h: 444000 });
    expect(getShapeDescription(saved)).toBe('Company logo');
  });

  for (const kind of ['master', 'layout'] as const)
    it(`adds and removes shapes on a ${kind}`, async () => {
      const pres = await load();
      const part = parts(pres)[kind];
      const slide = open(pres, part);
      const before = getSlideShapes(slide).length;
      const box = { x: emu(0), y: emu(0), w: emu(914400), h: emu(457200) };
      const logo = addSlideImage(slide, PNG, box);
      const text = addSlideTextBox(slide, { ...box, text: 'Confidential' });
      expect(getShapeId(logo)).not.toBe(getShapeId(text));
      const textId = getShapeId(text)!;

      const saved = await reload(pres);
      const again = open(saved, part);
      expect(getSlideShapes(again)).toHaveLength(before + 2);
      expect(getShapeText(findShapeById(again, textId)!)).toBe('Confidential');
      removeShape(findShapeById(again, textId)!);
      expect(getSlideShapes(open(await reload(saved), part))).toHaveLength(before + 1);
    });

  it('edits the text and format of a master placeholder', async () => {
    const pres = await load();
    const { master } = parts(pres);
    const number = getSlideShapes(open(pres, master)).find(
      (shape) => getShapePlaceholderType(shape) === 'sldNum',
    )!;
    const name = getShapeName(number);
    setShapeTextFormat(number, { size: 18, bold: true });
    setShapePosition(number, emu(1000), emu(2000));
    const saved = named(open(await reload(pres), master), name)!;
    expect(getShapeBounds(saved)).toMatchObject({ x: 1000, y: 2000 });
    expect(getShapePlaceholderType(saved)).toBe('sldNum');
  });

  describe('placeholder text format', () => {
    const slideFormat = (pres: PresentationData, type: 'title' | 'body') => {
      const slide = getSlides(pres)[0]!;
      const shape = getSlideShapes(slide).find((s) =>
        type === 'title'
          ? ['title', 'ctrTitle'].includes(getShapePlaceholderType(s) ?? '')
          : isShapePlaceholder(s) && getShapePlaceholderIdx(s) === 1,
      )!;
      if (getShapeText(shape) === '') setShapeText(shape, 'Text');
      return {
        run: getShapeRunFormatEffective(pres, shape, 0, 0),
        paragraph: getParagraphPropertiesEffective(pres, shape, 0),
      };
    };
    const placeholder = (slide: SlideData, type: string) =>
      getSlideShapes(slide).find((s) => getShapePlaceholderType(s) === type)!;

    it('reaches the slides from the master title, and keeps the rest of the style', async () => {
      const pres = await load();
      const { master } = parts(pres);
      const before = slideFormat(pres, 'title');
      const title = placeholder(open(pres, master), 'title');
      setShapeTextFormat(title, { size: 20, bold: true, color: '#C00000' });
      setParagraphAlignment(title, 0, 'left');
      const after = slideFormat(await reload(pres), 'title');
      expect(after.run).toMatchObject({ size: 20, bold: true });
      expect(after.run.color).not.toEqual(before.run.color);
      expect(after.run.font).toEqual(before.run.font);
      expect(after.paragraph.align).toBe('left');
      // The prompt text keeps no format of its own that could hide the style.
      const saved = placeholder(open(await reload(pres), master), 'title');
      expect(getShapeRunFormat(saved, 0, 0)?.size).toBeUndefined();
    });

    it('formats only the outline level it was applied to', async () => {
      const pres = await load();
      const { master } = parts(pres);
      const levels = () => {
        const body = placeholder(open(pres, master), 'body');
        return [0, 1, 2].map((i) => getShapeRunFormatEffective(pres, body, i, 0).size);
      };
      expect(levels()).toEqual([32, 28, 24]);
      setShapeTextFormat(
        placeholder(open(pres, master), 'body'),
        { size: 14 },
        { range: { start: 0, end: 5 } },
      );
      expect(levels()).toEqual([14, 28, 24]);
    });

    it('stays within the layout when a layout placeholder is formatted', async () => {
      const pres = await load();
      const { master, layout } = parts(pres);
      setShapeTextFormat(placeholder(open(pres, layout), 'title'), { size: 26 });
      expect(slideFormat(pres, 'title').run.size).toBe(26);
      const title = placeholder(open(pres, master), 'title');
      expect(getShapeRunFormatEffective(pres, title, 0, 0).size).toBe(44);
    });

    it('is not touched by moving a placeholder', async () => {
      const pres = await load();
      const { master } = parts(pres);
      const before = slideFormat(pres, 'title');
      setShapePosition(placeholder(open(pres, master), 'title'), emu(5), emu(6));
      expect(slideFormat(pres, 'title')).toEqual(before);
    });
  });

  it('leaves slides and other template parts unchanged', async () => {
    const pres = await load();
    const { master, layout } = parts(pres);
    const text = () => getSlides(pres).map((slide) => getSlideShapes(slide).map(getShapeText));
    const slidesBefore = text();
    const masterBefore = getSlideShapes(open(pres, master)).map(getShapeName);
    setShapeText(named(open(pres, layout), 'Template Bar')!, 'CHANGED');
    expect(text()).toEqual(slidesBefore);
    expect(getSlideShapes(open(pres, master)).map(getShapeName)).toEqual(masterBefore);
    expect(getShapeText(named(open(pres, layout), 'Template Bar')!)).toBe('CHANGED');
  });
});
