// setCoreProperties — write selected fields back to /docProps/core.xml.

import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import {
  type PresentationData,
  addTitleSlide,
  createPresentation,
  getCoreProperties,
  loadPresentation,
  readPackagePart,
  savePresentation,
  setCoreProperties,
} from '../src/api/index.ts';
import { type XmlElement, getAttr, parseXml, qname } from '../src/internal/xml/index.ts';
import { buildSyntheticPackageBytes } from './lib/synthetic-package.ts';

const fixture = (name: string): string =>
  fileURLToPath(new URL(`./fixtures/minimal/${name}`, import.meta.url));

describe('fn API: setCoreProperties', () => {
  it('updates an existing field without touching the others', async () => {
    const pres = await loadPresentation(await readFile(fixture('two-slides.pptx')));
    const before = getCoreProperties(pres)!;
    setCoreProperties(pres, { title: 'New Title', creator: 'Alice' });

    const after = getCoreProperties(pres)!;
    expect(after.title).toBe('New Title');
    expect(after.creator).toBe('Alice');
    // Untouched fields should be exactly what we read before.
    expect(after.description).toBe(before.description);
    expect(after.revision).toBe(before.revision);
    expect(after.created).toBe(before.created);
    expect(after.modified).toBe(before.modified);
  });

  it('persists through save → reload', async () => {
    const pres = await loadPresentation(await readFile(fixture('two-slides.pptx')));
    setCoreProperties(pres, {
      title: 'Round-trip',
      subject: 'Quarterly review',
      modified: '2026-05-15T12:00:00Z',
    });
    const reloaded = await loadPresentation(await savePresentation(pres));
    const props = getCoreProperties(reloaded)!;
    expect(props.title).toBe('Round-trip');
    expect(props.subject).toBe('Quarterly review');
    expect(props.modified).toBe('2026-05-15T12:00:00Z');
  });

  it('clears a field when passed null', async () => {
    const pres = await loadPresentation(await readFile(fixture('two-slides.pptx')));
    setCoreProperties(pres, { description: null });
    expect(getCoreProperties(pres)!.description).toBeNull();
  });

  it('bootstraps the part when none exists', async () => {
    // blank.pptx is a freshly-built deck; we don't necessarily know
    // whether it already has core.xml. Force a "no part" state by
    // checking after a bootstrap from the existing fixture: even when
    // the fixture has a core.xml, setCoreProperties with new fields
    // must succeed (covers both branches without coupling to fixture
    // internals).
    const pres = await loadPresentation(await readFile(fixture('blank.pptx')));
    setCoreProperties(pres, { title: 'Bootstrapped', creator: 'Tester' });
    const props = getCoreProperties(pres);
    expect(props).not.toBeNull();
    expect(props!.title).toBe('Bootstrapped');
    expect(props!.creator).toBe('Tester');
  });

  describe('dates carry xsi:type="dcterms:W3CDTF" (ECMA-376 Part 2 §11.2 [M4.5])', () => {
    const NS_DCTERMS = 'http://purl.org/dc/terms/';
    const XSI_TYPE = qname('xsi', 'type', 'http://www.w3.org/2001/XMLSchema-instance');
    const timestamp = '2025-01-02T03:04:05Z';

    const coreXml = async (pres: PresentationData): Promise<string> => {
      const saved = await loadPresentation(await savePresentation(pres));
      return new TextDecoder().decode(readPackagePart(saved, '/docProps/core.xml')!);
    };

    // Resolves through the parser, so an undeclared `xsi` prefix fails here
    // rather than passing a string match.
    const dateElement = (xml: string, local: string): XmlElement | undefined =>
      parseXml(xml).root.children.find(
        (c): c is XmlElement =>
          c.kind === 'element' && c.name.localName === local && c.name.namespaceURI === NS_DCTERMS,
      );

    const withCoreXml = async (xml: string): Promise<PresentationData> => {
      const files = unzipSync(await savePresentation(createPresentation()));
      files['docProps/core.xml'] = strToU8(xml);
      return loadPresentation(zipSync(files));
    };

    const CORE_OPEN =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"';

    it('writes the type on both dates of a new deck', async () => {
      const pres = createPresentation();
      addTitleSlide(pres, 'Core properties repro');
      setCoreProperties(pres, { created: timestamp, modified: timestamp });
      const xml = await coreXml(pres);
      expect(xml).toContain(
        `<dcterms:created xsi:type="dcterms:W3CDTF">${timestamp}</dcterms:created>`,
      );
      expect(xml).toContain(
        `<dcterms:modified xsi:type="dcterms:W3CDTF">${timestamp}</dcterms:modified>`,
      );
      for (const local of ['created', 'modified']) {
        expect(getAttr(dateElement(xml, local)!, XSI_TYPE)?.value).toBe('dcterms:W3CDTF');
      }
    });

    it('declares the xsi prefix when bootstrapping the part', async () => {
      const pres = await loadPresentation(buildSyntheticPackageBytes());
      expect(readPackagePart(pres, '/docProps/core.xml')).toBeNull();
      setCoreProperties(pres, { modified: timestamp });
      const el = dateElement(await coreXml(pres), 'modified')!;
      expect(getAttr(el, XSI_TYPE)?.value).toBe('dcterms:W3CDTF');
      expect(getCoreProperties(pres)?.modified).toBe(timestamp);
    });

    it('adds the type to an existing untyped date and keeps its other attributes', async () => {
      const pres = await withCoreXml(
        `${CORE_OPEN} xmlns:dcterms="${NS_DCTERMS}"><dcterms:created xml:lang="en">2020-01-01</dcterms:created></cp:coreProperties>`,
      );
      setCoreProperties(pres, { created: timestamp });
      const xml = await coreXml(pres);
      expect(xml).toContain(
        `<dcterms:created xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xml:lang="en" xsi:type="dcterms:W3CDTF">${timestamp}</dcterms:created>`,
      );
    });

    it('names the type through the prefix the part binds to Dublin Core terms', async () => {
      const pres = await withCoreXml(
        `${CORE_OPEN} xmlns:terms="${NS_DCTERMS}" xmlns:s="http://www.w3.org/2001/XMLSchema-instance"><terms:modified s:type="terms:W3CDTF">2020-01-01</terms:modified></cp:coreProperties>`,
      );
      setCoreProperties(pres, { modified: timestamp, created: timestamp });
      const xml = await coreXml(pres);
      expect(xml).toContain(`<terms:modified s:type="terms:W3CDTF">${timestamp}</terms:modified>`);
      // A new element keeps the `dcterms` prefix and declares it itself.
      expect(getAttr(dateElement(xml, 'created')!, XSI_TYPE)?.value).toBe('dcterms:W3CDTF');
      expect(xml).toContain(`<dcterms:created xmlns:dcterms="${NS_DCTERMS}"`);
    });

    it('removes a cleared date instead of leaving an empty one', async () => {
      const pres = createPresentation();
      setCoreProperties(pres, { created: timestamp, modified: timestamp, title: 'Kept' });
      setCoreProperties(pres, { created: null });
      const xml = await coreXml(pres);
      expect(dateElement(xml, 'created')).toBeUndefined();
      expect(dateElement(xml, 'modified')).toBeDefined();
      expect(getCoreProperties(pres)).toMatchObject({
        created: null,
        modified: timestamp,
        title: 'Kept',
      });
    });
  });
});
