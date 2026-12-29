import {
  getGroupChildren,
  getGroupTransform,
  getShapeFlip,
  getShapeId,
  getShapeRotation,
  getSlideShapes,
  type SlideData,
  type SlideShapeData,
} from '@office-kit/pptx';

/** Affine coordinates in EMU, using the same order as SVG/CSS matrix(). */
export type Matrix = readonly [number, number, number, number, number, number];
export const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];
export interface Point {
  readonly x: number;
  readonly y: number;
}

export function compose(parent: Matrix, child: Matrix): Matrix {
  const [a, b, c, d, e, f] = parent;
  const [g, h, i, j, k, l] = child;
  return [
    a * g + c * h,
    b * g + d * h,
    a * i + c * j,
    b * i + d * j,
    a * k + c * l + e,
    b * k + d * l + f,
  ];
}
export function project(matrix: Matrix, point: Point): Point {
  const [a, b, c, d, e, f] = matrix;
  return { x: a * point.x + c * point.y + e, y: b * point.x + d * point.y + f };
}
export function invert(matrix: Matrix): Matrix | null {
  const [a, b, c, d, e, f] = matrix;
  const determinant = a * d - b * c;
  if (!Number.isFinite(determinant) || determinant === 0) return null;
  const result: Matrix = [
    d / determinant,
    -b / determinant,
    -c / determinant,
    a / determinant,
    (c * f - d * e) / determinant,
    (b * e - a * f) / determinant,
  ];
  return result.every(Number.isFinite) ? result : null;
}

/** Internal child coordinates → the group's parent coordinate system. */
export function groupMatrix(group: SlideShapeData): Matrix {
  const transform = getGroupTransform(group);
  if (!transform) return IDENTITY;
  const { outer, inner } = transform;
  const flip = getShapeFlip(group);
  const sx = (outer.w / (inner.w || 1)) * (flip?.horizontal ? -1 : 1);
  const sy = (outer.h / (inner.h || 1)) * (flip?.vertical ? -1 : 1);
  const angle = (getShapeRotation(group) * Math.PI) / 180;
  const cos = Math.cos(angle),
    sin = Math.sin(angle);
  const a = cos * sx,
    b = sin * sx,
    c = -sin * sy,
    d = cos * sy;
  const ix = inner.x + (inner.w || 1) / 2,
    iy = inner.y + (inner.h || 1) / 2;
  return [
    a,
    b,
    c,
    d,
    outer.x + outer.w / 2 - a * ix - c * iy,
    outer.y + outer.h / 2 - b * ix - d * iy,
  ];
}

interface Frame {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}

/**
 * How a resized group draws its children, as the preview does: a child's box is
 * scaled about its centre and never skewed, and a child on its side takes the
 * group's horizontal scale on what is then its height.
 */
class ChildSpace {
  readonly #sx: number;
  readonly #sy: number;
  readonly #outer: Frame;
  readonly #inner: Frame;

  constructor(outer: Frame, inner: Frame) {
    this.#outer = outer;
    this.#inner = inner;
    this.#sx = outer.w / (inner.w || 1);
    this.#sy = outer.h / (inner.h || 1);
  }

  get matrix(): Matrix {
    const [sx, sy] = [this.#sx, this.#sy];
    return [sx, 0, 0, sy, this.#outer.x - this.#inner.x * sx, this.#outer.y - this.#inner.y * sy];
  }

  #sizeScale(rotation: number): [number, number] {
    const turn = ((rotation % 180) + 180) % 180;
    return turn >= 45 && turn < 135 ? [this.#sy, this.#sx] : [this.#sx, this.#sy];
  }

  place(box: Frame, rotation: number): Frame {
    const [scaleW, scaleH] = this.#sizeScale(rotation);
    const w = box.w * scaleW;
    const h = box.h * scaleH;
    const center = project(this.matrix, { x: box.x + box.w / 2, y: box.y + box.h / 2 });
    return { x: center.x - w / 2, y: center.y - h / 2, w, h };
  }

  unplace(box: Frame, rotation: number): Frame {
    const [scaleW, scaleH] = this.#sizeScale(rotation);
    const w = box.w / (scaleW || 1);
    const h = box.h / (scaleH || 1);
    const x = (box.x + box.w / 2 - this.#outer.x) / (this.#sx || 1) + this.#inner.x;
    const y = (box.y + box.h / 2 - this.#outer.y) / (this.#sy || 1) + this.#inner.y;
    return { x: x - w / 2, y: y - h / 2, w, h };
  }
}

/** Rotation and flips about the centre of `box`. */
function turnAbout(box: Frame, group: SlideShapeData): Matrix {
  const flip = getShapeFlip(group);
  const angle = (getShapeRotation(group) * Math.PI) / 180;
  const cos = Math.cos(angle),
    sin = Math.sin(angle);
  const mx = flip?.horizontal ? -1 : 1,
    my = flip?.vertical ? -1 : 1;
  const x = box.x + box.w / 2,
    y = box.y + box.h / 2;
  const [a, b, c, d] = [cos * mx, sin * mx, -sin * my, cos * my];
  return [a, b, c, d, x - a * x - c * y, y - b * x - d * y];
}

export interface ShapeScope {
  readonly parent: SlideShapeData | null;
  readonly shapes: readonly SlideShapeData[];
  /** Authored child coordinates → slide coordinates, including all ancestors. */
  readonly matrix: Matrix;
  /** The ancestors' rotations and flips: drawn boxes → slide coordinates. */
  readonly frame: Matrix;
  /** Authored box → the box the shape is drawn at, before `frame`. */
  place(box: Frame, rotation: number): Frame;
  unplace(box: Frame, rotation: number): Frame;
}

/** Select siblings in their original stacking order, with an iterative ancestor walk. */
export function shapeScope(slide: SlideData, selectedId: number | null): ShapeScope {
  const shapes = getSlideShapes(slide);
  const parents = new Map<number, SlideShapeData>();
  const children = new Map<number, readonly SlideShapeData[]>();
  for (const shape of shapes) {
    const members = getGroupChildren(shape);
    if (!members.length) continue;
    children.set(getShapeId(shape), members);
    for (const child of members) parents.set(getShapeId(child), shape);
  }
  const parent = selectedId === null ? null : (parents.get(selectedId) ?? null);
  const ancestors: SlideShapeData[] = [];
  for (let group = parent; group; group = parents.get(getShapeId(group)) ?? null)
    ancestors.unshift(group);
  let frame = IDENTITY;
  let space: ChildSpace | null = null;
  for (const group of ancestors) {
    const transform = getGroupTransform(group);
    if (!transform) continue;
    const outer: Frame = space
      ? space.place(transform.outer, getShapeRotation(group))
      : transform.outer;
    frame = compose(frame, turnAbout(outer, group));
    space = new ChildSpace(outer, transform.inner);
  }
  const childSpace = space;
  return {
    parent,
    frame,
    place: (box, rotation) => childSpace?.place(box, rotation) ?? box,
    unplace: (box, rotation) => childSpace?.unplace(box, rotation) ?? box,
    shapes: parent
      ? children.get(getShapeId(parent))!
      : shapes.filter((shape) => !parents.has(getShapeId(shape))),
    matrix: childSpace ? compose(frame, childSpace.matrix) : IDENTITY,
  };
}
