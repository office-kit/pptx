import assert from 'node:assert/strict';
import test from 'node:test';
import { FONT_PAIRS, THEMES } from '../src/core/design-presets.ts';

test('the first three themes pair the same-named color set and font pair', () => {
  assert.deepEqual(
    THEMES.slice(0, 3).map((theme) => [theme.name, theme.colors.name, theme.fonts.name]),
    [
      ['Standard Theme', 'Standard', 'Standard'],
      ['Classic Theme', 'Classic', 'Classic'],
      ['Legacy Theme', 'Legacy', 'Legacy'],
    ],
  );
  assert.deepEqual(
    FONT_PAIRS.slice(0, 3).map((pair) => pair.name),
    ['Standard', 'Classic', 'Legacy'],
  );
});
