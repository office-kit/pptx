// Where the selection toolbar goes: beside the selection, off everything else.

export interface Box {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
}

/** The selection on screen, in the coordinates of the toolbar's container. */
export interface ToolbarTarget extends Box {
  /** The objects that are not selected. */
  readonly others: readonly Box[];
  readonly slide: Box;
}

interface Size {
  readonly width: number;
  readonly height: number;
}

// Clears the rotation handle, which stands 24 px above the selection.
const ABOVE = 34;
const BELOW = 14;
const EDGE = 8;
// Farther than this, the toolbar no longer reads as belonging to the selection.
const REACH = 160;

const contains = (outer: Box, inner: Box) =>
  outer.left <= inner.left &&
  outer.top <= inner.top &&
  outer.right >= inner.right &&
  outer.bottom >= inner.bottom;

/** `inset` is what the rulers cover along the container's top and left edges. */
export function toolbarPosition(
  target: ToolbarTarget,
  size: Size,
  container: Size,
  inset: number,
): { left: number; top: number } {
  const left = Math.max(
    EDGE + inset,
    Math.min((target.left + target.right - size.width) / 2, container.width - size.width - EDGE),
  );
  // A card or a background behind the selection is not something to keep clear of.
  const others = target.others.filter((box) => !contains(box, target));
  const fits = (top: number) => top >= EDGE + inset && top + size.height <= container.height - EDGE;
  const covered = (top: number) =>
    others.reduce((area, box) => {
      const width = Math.min(box.right, left + size.width) - Math.max(box.left, left);
      const height = Math.min(box.bottom, top + size.height) - Math.max(box.top, top);
      return area + Math.max(0, width) * Math.max(0, height);
    }, 0);
  const near = (top: number) =>
    target.top - top - size.height <= REACH && top - target.bottom <= REACH;
  // Nearest first: a tie keeps the toolbar beside the selection. Off the slide
  // it covers nothing.
  const [best] = [
    target.top - ABOVE - size.height,
    target.bottom + BELOW,
    target.slide.top - EDGE - size.height,
    target.slide.bottom + EDGE,
  ]
    .filter((top) => fits(top) && near(top))
    .map((top) => ({ top, area: covered(top) }))
    .sort((a, b) => a.area - b.area);
  // A selection as tall as the view leaves no room outside it.
  const top = best?.top ?? EDGE + inset;
  return { left, top };
}
