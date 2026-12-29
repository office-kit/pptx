import {
  addMissingSlidePlaceholders,
  getShapeId,
  getShapeKind,
  getShapePlaceholderType,
  getShapeText,
  getSlideShapes,
  isShapePlaceholder,
  removeShape,
  setSlideLayout,
  type SlideData,
  type SlideLayoutData,
} from '@office-kit/pptx';

const FOOTER_TYPES = new Set(['dt', 'ftr', 'sldNum']);

/**
 * Moves the slide to another layout as the reference desktop app does: what was
 * typed stays, empty placeholders of the old layout go, and those of the new one
 * appear. A date, footer or slide number is only on a slide that asked for it.
 */
export function changeSlideLayout(slide: SlideData, layout: SlideLayoutData): void {
  for (const shape of getSlideShapes(slide))
    if (
      getShapeKind(shape) === 'shape' &&
      isShapePlaceholder(shape) &&
      !FOOTER_TYPES.has(getShapePlaceholderType(shape) ?? '') &&
      getShapeText(shape) === ''
    )
      removeShape(shape);
  setSlideLayout(slide, layout);
  const kept = new Set(getSlideShapes(slide).map(getShapeId));
  addMissingSlidePlaceholders(slide);
  for (const shape of getSlideShapes(slide))
    if (!kept.has(getShapeId(shape)) && FOOTER_TYPES.has(getShapePlaceholderType(shape) ?? ''))
      removeShape(shape);
}
