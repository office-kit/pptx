import {
  getSlideMasterLayouts,
  getSlideMasterPartNames,
  type PresentationData,
  type SlideLayoutData,
} from '@office-kit/pptx';

export interface MasterGroup {
  readonly partName: string;
  readonly layouts: readonly SlideLayoutData[];
}

/** Masters in presentation order, each with its layouts in the master's order. */
export function masterGroups(pres: PresentationData): MasterGroup[] {
  return getSlideMasterPartNames(pres).map((partName) => ({
    partName,
    layouts: getSlideMasterLayouts(pres, partName),
  }));
}
