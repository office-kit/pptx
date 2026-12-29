import { describe, expect, it } from 'vitest';
import { paragraphSpacingPts } from '../packages/preview/src/text-body-style.ts';

const none = { spcBefPts: null, spcAftPts: null, spcBefPct: null, spcAftPct: null };

describe('paragraphSpacingPts', () => {
  it('counts a percentage in single lines of the text', () => {
    expect(paragraphSpacingPts({ ...none, spcBefPct: 0.5, spcAftPct: 1 }, 1, 3, 20)).toEqual({
      spcBefPts: 12,
      spcAftPts: 24,
    });
  });

  it('drops the space above the first paragraph and below the last', () => {
    const spacing = { ...none, spcBefPts: 10, spcAftPts: 6 };
    expect(paragraphSpacingPts(spacing, 0, 2, 18)).toEqual({ spcBefPts: null, spcAftPts: 6 });
    expect(paragraphSpacingPts(spacing, 1, 2, 18)).toEqual({ spcBefPts: 10, spcAftPts: null });
  });
});
