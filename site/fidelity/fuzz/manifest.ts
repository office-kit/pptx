import type { CellRect } from './cases.ts';

export interface ManifestCell {
  readonly label: string;
  readonly rect: CellRect;
  readonly xml: string;
}

export interface ManifestSlide {
  readonly family: string;
  readonly cells: ReadonlyArray<ManifestCell>;
}

export interface Manifest {
  readonly seed: number;
  readonly slide: { readonly width: number; readonly height: number };
  readonly slides: ReadonlyArray<ManifestSlide>;
}
