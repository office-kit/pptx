import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import {
  _internalPackageOf,
  getSlidePartName,
  getSlides,
  loadPresentation,
  removeSlide,
  savePresentation,
  validatePresentation,
} from '../src/api/index.ts';
import { partName } from '../src/internal/opc/index.ts';

const PRES = partName('/ppt/presentation.xml');
const decode = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);
const encode = (text: string): Uint8Array => new TextEncoder().encode(text);

const GOOGLE_EXT_URI = 'GoogleSlidesCustomDataVersion2';
const KEPT_EXT_URI = 'urn:example:kept';

// Google Slides keeps the relationship id of the deck it imported in this
// extension, so after an export the id can be the one of a slide.
const withExtensions = async (relId: (slideRelId: string) => string) => {
  const pres = await loadPresentation(
    await readFile(new URL('./fixtures/minimal/two-slides.pptx', import.meta.url)),
  );
  const pkg = _internalPackageOf(pres);
  const secondSlide = getSlidePartName(getSlides(pres)[1]!);
  const slideRel = pkg
    .getRels(PRES)!
    .items.find((rel) => rel.target.endsWith(secondSlide.split('/').pop()!))!;
  const part = pkg.getPart(PRES)!;
  const extensions =
    `<p:ext uri="${GOOGLE_EXT_URI}"><go:slidesCustomData xmlns:go="http://customooxmlschemas.google.com/" r:id="${relId(slideRel.id)}" roundtripDataSignature="x"/></p:ext>` +
    `<p:ext uri="${KEPT_EXT_URI}"><k:data xmlns:k="urn:example:kept"/></p:ext>`;
  const xml = decode(part.data);
  part.data = encode(
    xml.includes('<p:extLst>')
      ? xml.replace('<p:extLst>', `<p:extLst>${extensions}`)
      : xml.replace('</p:presentation>', `<p:extLst>${extensions}</p:extLst></p:presentation>`),
  );
  return loadPresentation(await savePresentation(pres));
};

const presentationXml = (pres: Awaited<ReturnType<typeof loadPresentation>>): string =>
  decode(_internalPackageOf(pres).getPart(PRES)!.data);

it('drops presentation extensions that refer to the removed slide', async () => {
  const pres = await withExtensions((slideRelId) => slideRelId);
  removeSlide(pres, getSlides(pres)[1]!);

  const reloaded = await loadPresentation(await savePresentation(pres));
  const xml = presentationXml(reloaded);
  expect(xml).not.toContain(GOOGLE_EXT_URI);
  expect(xml).toContain(KEPT_EXT_URI);
  expect(validatePresentation(reloaded)).toEqual([]);
});

it('keeps presentation extensions that refer to another relationship', async () => {
  const pres = await withExtensions(() => 'rId1');
  removeSlide(pres, getSlides(pres)[1]!);

  expect(presentationXml(pres)).toContain(GOOGLE_EXT_URI);
});

it('reports a relationship reference in presentation.xml that has no rel', async () => {
  const pres = await withExtensions(() => 'rId999');

  expect(validatePresentation(pres)).toEqual([
    expect.objectContaining({
      severity: 'error',
      message: '<slidesCustomData> in presentation.xml references missing rel rId999',
    }),
  ]);
});
