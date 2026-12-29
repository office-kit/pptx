// The editor has no controls for some of what a file can hold. An edit
// elsewhere on the slide must leave all of it as it was.

import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { chromium } from 'playwright';
import {
  addBlankSlide,
  addSlideMedia,
  addSlideTextBox,
  createPresentation,
  getCustomShows,
  getShapeFill,
  getShapeImageDuotone,
  getShapeMedia,
  getShapeMediaPlayback,
  getShapeRunFormat,
  getSlides,
  getSlideSections,
  getSlideShapes,
  getSlideTransition,
  inches,
  isShapeImageGrayscale,
  loadPresentation,
  savePresentation,
  setCustomShows,
  setHandoutMasterPlaceholderIncluded,
  setNotesMasterPlaceholderIncluded,
  setShapeFill,
  setShapeMediaPlayback,
  setSlideSections,
  setSlideTransition,
} from '@office-kit/pptx';
import { chooseObjectMenu } from '../helpers/editor.mjs';
import { startPreview, waitForState } from '../helpers/server.mjs';

const SLIDE = 'ppt/slides/slide1.xml';
const SLIDE_RELS = 'ppt/slides/_rels/slide1.xml.rels';
const INK = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML"><inkml:trace>0 0, 10 10, 20 5</inkml:trace></inkml:ink>`;
const INK_SHAPE = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:contentPart p14:bwMode="auto" r:id="rIdInk"><p14:nvContentPartPr><p14:cNvPr id="90" name="Ink 90"/><p14:cNvContentPartPr/><p14:nvPr/></p14:nvContentPartPr><p14:xfrm><a:off x="914400" y="5029200"/><a:ext cx="914400" cy="457200"/></p14:xfrm></p:contentPart></mc:Choice></mc:AlternateContent>`;

const textBox = (slide, text, x) =>
  addSlideTextBox(slide, { text, x: inches(x), y: inches(0.8), w: inches(3), h: inches(1) });

async function richDeck() {
  const pres = createPresentation();
  const slides = [addBlankSlide(pres), addBlankSlide(pres)];
  textBox(slides[0], 'Edited', 1);
  const video = addSlideMedia(slides[0], {
    kind: 'video',
    // A container header is enough for a file that is never played.
    data: Uint8Array.from('\0\0\0\x18ftypmp42\0\0\0\0mp42isom', (char) => char.charCodeAt(0)),
    x: inches(6),
    y: inches(3),
    w: inches(4),
    h: inches(2),
  });
  setShapeMediaPlayback(video, {
    rewindAfterPlaying: true,
    fade: { inMs: 150, outMs: 250 },
    bookmarks: [{ name: 'Chorus', timeMs: 1200 }],
  });
  setSlideTransition(slides[0], { effect: 'push', direction: 'u', speed: 'slow' });
  setCustomShows(pres, [{ id: 0, name: 'Short', slides: [slides[1]] }]);
  setNotesMasterPlaceholderIncluded(pres, 'dt', false);
  setHandoutMasterPlaceholderIncluded(pres, 'ftr', false);

  const parts = unzipSync(await savePresentation(pres));
  const replace = (path, pattern, value) => {
    const before = strFromU8(parts[path]);
    const after = before.replace(pattern, value);
    assert.notEqual(after, before, path);
    parts[path] = strToU8(after);
  };
  replace(
    SLIDE,
    /<a:blip([^>]*)\/>/,
    '<a:blip$1><a:grayscl/><a:duotone><a:srgbClr val="FF0000"/><a:srgbClr val="0000FF"/></a:duotone></a:blip>',
  );
  replace(SLIDE, '</p:spTree>', `${INK_SHAPE}</p:spTree>`);
  replace(
    SLIDE_RELS,
    '</Relationships>',
    '<Relationship Id="rIdInk" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../ink/ink1.xml"/></Relationships>',
  );
  replace(
    '[Content_Types].xml',
    '</Types>',
    '<Override PartName="/ppt/ink/ink1.xml" ContentType="application/inkml+xml"/></Types>',
  );
  parts['ppt/ink/ink1.xml'] = strToU8(INK);
  return zipSync(parts);
}

async function keptContent(bytes) {
  const parts = unzipSync(bytes);
  const text = (folder) =>
    Object.keys(parts)
      .filter((path) => path.startsWith(`ppt/${folder}/`) && path.endsWith('.xml'))
      .map((path) => strFromU8(parts[path]));
  const pres = await loadPresentation(bytes);
  const slides = getSlides(pres);
  const video = getSlideShapes(slides[0]).find((shape) => getShapeMedia(shape));
  return {
    ink: text('ink'),
    inkShape: /<p:contentPart\b[\s\S]*?<\/p:contentPart>/.exec(strFromU8(parts[SLIDE]))?.[0],
    notesMaster: text('notesMasters'),
    handoutMaster: text('handoutMasters'),
    customShows: getCustomShows(pres).map((show) => ({
      name: show.name,
      slides: show.slides.map((slide) => slides.indexOf(slide)),
    })),
    transition: getSlideTransition(slides[0]),
    playback: getShapeMediaPlayback(video),
    recolor: [isShapeImageGrayscale(video), getShapeImageDuotone(pres, video)],
  };
}

async function withEditor(source, run) {
  const dir = await mkdtemp(join(tmpdir(), 'office-kept-content-'));
  let preview, browser;
  try {
    const path = join(dir, 'source.pptx');
    await writeFile(path, source);
    const file = join(dir, 'deck.tsx');
    await writeFile(
      file,
      `import {readFile} from 'node:fs/promises';import {Presentation} from '@office-kit/pptx-dsl';export default <Presentation source={await readFile(${JSON.stringify(path)})} />;`,
    );
    preview = await startPreview(file);
    browser = await chromium.launch({ headless: true });
    const page = await browser.newPage({ viewport: { width: 1500, height: 900 } });
    const errors = [];
    page.on('pageerror', (error) => errors.push(error.message));
    await page.goto(preview.url);
    const editor = page.frameLocator('#editor-frame');
    await editor.getByText('Saved to this project', { exact: true }).waitFor();
    const read = async () =>
      new Uint8Array(await (await fetch(preview.url + '/deck.pptx')).arrayBuffer());
    const changed = async (action) => {
      const { revision } = await waitForState(preview.url, () => true);
      await action();
      await waitForState(preview.url, (state) => state.revision !== revision);
      return read();
    };
    await run({ editor, read, changed });
    assert.deepEqual(errors, []);
  } finally {
    await browser?.close();
    await preview?.close();
    await rm(dir, { recursive: true, force: true });
  }
}

test('an edit keeps what the editor has no controls for', { timeout: 60000 }, async () => {
  const source = await richDeck();
  const expected = await keptContent(source);
  assert.deepEqual(expected.ink, [INK]);
  assert.ok(expected.inkShape);
  assert.equal(expected.notesMaster.length, 1);
  assert.equal(expected.handoutMaster.length, 1);
  assert.deepEqual(expected.customShows, [{ name: 'Short', slides: [1] }]);
  assert.equal(expected.transition.effect, 'push');
  assert.deepEqual(expected.playback.bookmarks, [{ name: 'Chorus', timeMs: 1200 }]);
  assert.deepEqual(expected.playback.fade, { inMs: 150, outMs: 250 });
  assert.equal(expected.playback.rewindAfterPlaying, true);
  assert.deepEqual(expected.recolor, [true, { firstColor: '#FF0000', secondColor: '#0000FF' }]);

  await withEditor(source, async ({ editor, changed }) => {
    await editor
      .locator('.hit')
      .first()
      .click({ position: { x: 2, y: 2 } });
    const saved = await changed(() =>
      editor
        .getByRole('toolbar', { name: 'Selection', exact: true })
        .getByRole('button', { name: 'Bold', exact: true })
        .click(),
    );
    const [slide] = getSlides(await loadPresentation(saved));
    assert.equal(getShapeRunFormat(getSlideShapes(slide)[0], 0, 0).bold, true);
    assert.deepEqual(await keptContent(saved), expected);
  });
});

test(
  'the object menu copies formatting, and a section is renamed in the thumbnail pane',
  { timeout: 60000 },
  async () => {
    const pres = createPresentation();
    const slides = [addBlankSlide(pres), addBlankSlide(pres)];
    setShapeFill(textBox(slides[0], 'From', 1), '#336699');
    textBox(slides[0], 'To', 6);
    setSlideSections(pres, [
      { name: 'Opening', slides: [slides[0]] },
      { name: 'Details', slides: [slides[1]] },
    ]);
    await withEditor(await savePresentation(pres), async ({ editor, changed }) => {
      await chooseObjectMenu(editor, editor.locator('.hit').first(), 'Copy Formatting');
      let deck = await loadPresentation(
        await changed(() =>
          chooseObjectMenu(editor, editor.locator('.hit').nth(1), 'Paste Formatting'),
        ),
      );
      const [from, to] = getSlideShapes(getSlides(deck)[0]);
      assert.deepEqual(getShapeFill(to), getShapeFill(from));

      const names = editor.getByRole('textbox', { name: 'Section name', exact: true });
      assert.equal(await names.count(), 2);
      deck = await loadPresentation(
        await changed(async () => {
          await names.nth(1).fill('Results');
          await names.nth(1).press('Enter');
        }),
      );
      assert.deepEqual(
        getSlideSections(deck).map((section) => [section.name, section.slides.length]),
        [
          ['Opening', 1],
          ['Results', 1],
        ],
      );
    });
  },
);
