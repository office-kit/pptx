import { getShapeFlip, getShapeId, getSlideShapes, setShapeFlip } from '@office-kit/pptx';
import { t } from '../i18n/i18n.svelte.ts';
import type { EditorController } from './controller.svelte.ts';
import { selectedShapeIds } from './selection.ts';

/** Mirrors each selected object in place. */
export function flipSelection(editor: EditorController, axis: 'horizontal' | 'vertical'): void {
  const doc = editor.doc;
  if (!doc.currentSlide || editor.selectionLocked()) return;
  const ids = new Set(selectedShapeIds(doc.selection));
  const shapes = getSlideShapes(doc.currentSlide).filter((shape) => ids.has(getShapeId(shape)));
  if (!shapes.length) return;
  doc.transact(t(axis === 'horizontal' ? 'Flip Horizontal' : 'Flip Vertical'), () => {
    for (const shape of shapes) setShapeFlip(shape, { [axis]: !getShapeFlip(shape)?.[axis] });
  });
}
