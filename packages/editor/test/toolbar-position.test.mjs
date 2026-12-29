import assert from 'node:assert/strict';
import test from 'node:test';
import { toolbarPosition } from '../src/canvas/toolbar-position.ts';

const container = { width: 1000, height: 800 };
const size = { width: 400, height: 40 };
const box = (left, top, right, bottom) => ({ left, top, right, bottom });
const slide = box(50, 150, 950, 650);
const place = (target, others = [], inset = 0) =>
  toolbarPosition({ ...target, others, slide }, size, container, inset);

test('the toolbar stands above the selection, centred on it', () => {
  assert.deepEqual(place(box(400, 300, 600, 400)), { left: 300, top: 226 });
});

test('it goes below when a title would be covered above', () => {
  const title = box(100, 220, 900, 290);
  assert.equal(place(box(100, 300, 900, 500), [title]).top, 514);
});

test('it leaves the slide when both sides would cover something', () => {
  const title = box(100, 220, 900, 290);
  const note = box(100, 510, 900, 560);
  assert.equal(place(box(100, 300, 900, 500), [title, note]).top, 102);
});

test('it stays by the selection when the slide edge is far, covering the least', () => {
  const above = box(100, 350, 900, 420);
  const below = box(100, 505, 420, 540);
  assert.equal(place(box(400, 430, 600, 490), [above, below]).top, 504);
});

test('a card behind the selection does not push it away', () => {
  assert.equal(place(box(400, 300, 600, 400), [box(60, 160, 940, 640)]).top, 226);
});

test('a selection as tall as the view keeps it on screen, clear of the rulers', () => {
  const view = box(0, 0, 1000, 800);
  const target = { ...view, others: [], slide: view };
  assert.equal(toolbarPosition(target, size, container, 22).top, 30);
});
