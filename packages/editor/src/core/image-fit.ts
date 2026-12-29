import {
  emu,
  getShapeBoundsResolved,
  getShapeImageCrop,
  setShapeBounds,
  type PresentationData,
  type SlideShapeData,
} from '@office-kit/pptx';

/**
 * Fits a replaced picture inside the frame of the old one, centred, so a logo of
 * another shape is not stretched. The crop stays, and it is the part it leaves
 * visible that has to keep its proportions.
 */
export function fitReplacedImage(
  pres: PresentationData,
  shape: SlideShapeData,
  image: { readonly width: number; readonly height: number },
): void {
  const frame = getShapeBoundsResolved(pres, shape);
  if (!frame) return;
  const crop = getShapeImageCrop(shape);
  const width = image.width * (1 - (crop?.left ?? 0) - (crop?.right ?? 0));
  const height = image.height * (1 - (crop?.top ?? 0) - (crop?.bottom ?? 0));
  const scale = Math.min(frame.w / width, frame.h / height);
  const w = Math.round(width * scale);
  const h = Math.round(height * scale);
  setShapeBounds(shape, {
    x: emu(frame.x + Math.round((frame.w - w) / 2)),
    y: emu(frame.y + Math.round((frame.h - h) / 2)),
    w: emu(w),
    h: emu(h),
  });
}
