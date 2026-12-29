// Text formatting on the placeholders of a slide master or layout.
//
// A slide inherits a placeholder's format from the template's list styles,
// never from the runs of its prompt text (ECMA-376 Part 1 §19.3.1.51 `txStyles`,
// §21.1.2.4.12 `lstStyle`). The reference desktop app therefore writes a format applied to
// prompt text into the list style, for the whole outline level even when only
// part of its text was selected. The same is done here after the change is made on the runs.

import {
  NS,
  type XmlElement,
  allChildElements,
  elem,
  firstChildElement,
  getAttrValue,
  qname,
  serializeFragment,
} from '../../internal/xml/index.ts';

const NAME_TX_BODY = qname('p', 'txBody', NS.pml);
const NAME_LST_STYLE = qname('a', 'lstStyle', NS.dml);
const NAME_P = qname('a', 'p', NS.dml);
const NAME_PPR = qname('a', 'pPr', NS.dml);
const NAME_RPR = qname('a', 'rPr', NS.dml);
const NAME_DEF_RPR = qname('a', 'defRPr', NS.dml);
const NAME_BODY_PR = qname('a', 'bodyPr', NS.dml);

// Properties of the prompt text itself, which are not formatting.
const RUN_ONLY_ATTRS = new Set([
  'lang',
  'altLang',
  'dirty',
  'err',
  'noProof',
  'smtClean',
  'smtId',
  'bmk',
]);
const RUN_ONLY_CHILDREN = new Set(['hlinkClick', 'hlinkMouseOver', 'extLst']);

// Schema order; the members of one entry are alternatives that replace each other.
const FILLS = ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'];
const RUN_CHILDREN: ReadonlyArray<ReadonlyArray<string>> = [
  ['ln'],
  FILLS,
  ['effectLst', 'effectDag'],
  ['highlight'],
  ['uLnTx', 'uLn'],
  ['uFillTx', 'uFill'],
  ['latin'],
  ['ea'],
  ['cs'],
  ['sym'],
  ['hlinkClick'],
  ['hlinkMouseOver'],
  ['rtl'],
  ['extLst'],
];
const PARAGRAPH_CHILDREN: ReadonlyArray<ReadonlyArray<string>> = [
  ['lnSpc'],
  ['spcBef'],
  ['spcAft'],
  ['buClrTx', 'buClr'],
  ['buSzTx', 'buSzPct', 'buSzPts'],
  ['buFontTx', 'buFont'],
  ['buNone', 'buAutoNum', 'buChar', 'buBlip'],
  ['tabLst'],
  ['defRPr'],
  ['extLst'],
];

const isElement = (node: XmlElement['children'][number]): node is XmlElement =>
  node.kind === 'element';

const move = (
  from: XmlElement,
  to: XmlElement,
  order: ReadonlyArray<ReadonlyArray<string>>,
  keepAttrs: ReadonlySet<string>,
  keepChildren: ReadonlySet<string>,
): void => {
  const rank = (name: string): number => order.findIndex((group) => group.includes(name));
  const attrs = from.attrs.filter((a) => !keepAttrs.has(a.name.localName));
  const moved = new Set(attrs.map((a) => a.name.localName));
  to.attrs = [...to.attrs.filter((a) => !moved.has(a.name.localName)), ...attrs];
  from.attrs = from.attrs.filter((a) => keepAttrs.has(a.name.localName));

  const children = from.children
    .filter(isElement)
    .filter((c) => !keepChildren.has(c.name.localName));
  const ranks = new Set(children.map((c) => rank(c.name.localName)));
  to.children = [
    ...to.children.filter(isElement).filter((c) => !ranks.has(rank(c.name.localName))),
    ...children,
  ].sort((a, b) => rank(a.name.localName) - rank(b.name.localName));
  from.children = from.children.filter((c) => !isElement(c) || keepChildren.has(c.name.localName));
};

const paragraphsOf = (shape: XmlElement): XmlElement[] => {
  const body = firstChildElement(shape, NAME_TX_BODY);
  return body === null ? [] : allChildElements(body, NAME_P);
};

const runPropertiesOf = (paragraph: XmlElement): XmlElement[] =>
  paragraph.children.filter(isElement).flatMap((run) => firstChildElement(run, NAME_RPR) ?? []);

const formatOf = (paragraph: XmlElement | undefined): string => {
  if (paragraph === undefined) return '';
  const pPr = firstChildElement(paragraph, NAME_PPR);
  return [...(pPr ? [pPr] : []), ...runPropertiesOf(paragraph)]
    .map((el) => serializeFragment(el))
    .join('');
};

const levelOf = (paragraph: XmlElement): number => {
  const pPr = firstChildElement(paragraph, NAME_PPR);
  return Number((pPr && getAttrValue(pPr, qname('', 'lvl', ''))) ?? 0);
};

const ensureLevel = (style: XmlElement, level: number): XmlElement => {
  const name = `lvl${level + 1}pPr`;
  const existing = firstChildElement(style, qname('a', name, NS.dml));
  if (existing) return existing;
  const created = elem(qname('a', name, NS.dml));
  // Levels are in order, after the optional `defPPr`.
  const at = style.children.findIndex(
    (c) =>
      isElement(c) &&
      (c.name.localName === 'extLst' || (c.name.localName !== 'defPPr' && c.name.localName > name)),
  );
  style.children.splice(at < 0 ? style.children.length : at, 0, created);
  return created;
};

/** The list style slides read for this placeholder at `level`. */
const inheritedLevel = (
  root: XmlElement,
  shape: XmlElement,
  type: string | null,
  level: number,
): XmlElement => {
  const body = firstChildElement(shape, NAME_TX_BODY)!;
  let own = firstChildElement(body, NAME_LST_STYLE);
  const ownLevel = own && firstChildElement(own, qname('a', `lvl${level + 1}pPr`, NS.dml));
  if (ownLevel) return ownLevel;
  const styles =
    root.name.localName === 'sldMaster'
      ? firstChildElement(root, qname('p', 'txStyles', NS.pml))
      : null;
  const styleName = type === 'title' ? 'titleStyle' : type === 'body' ? 'bodyStyle' : null;
  const shared =
    styles && styleName ? firstChildElement(styles, qname('p', styleName, NS.pml)) : null;
  if (shared) return ensureLevel(shared, level);
  if (own === null) {
    own = elem(NAME_LST_STYLE);
    const bodyPr = body.children.findIndex(
      (c) => isElement(c) && c.name.localName === NAME_BODY_PR.localName,
    );
    body.children.splice(bodyPr + 1, 0, own);
  }
  return ensureLevel(own, level);
};

/**
 * Moves the paragraph and run formatting that differs between `before` and
 * `shape`, two states of one placeholder, into the style its slides inherit.
 */
export const moveFormatToTemplateStyle = (
  root: XmlElement,
  before: XmlElement | null,
  shape: XmlElement,
  type: string | null,
): void => {
  const previous = before ? paragraphsOf(before) : [];
  paragraphsOf(shape).forEach((paragraph, i) => {
    if (formatOf(paragraph) === formatOf(previous[i])) return;
    const level = inheritedLevel(root, shape, type, levelOf(paragraph));
    const pPr = firstChildElement(paragraph, NAME_PPR);
    if (pPr) move(pPr, level, PARAGRAPH_CHILDREN, new Set(['lvl']), new Set(['defRPr', 'extLst']));
    for (const rPr of runPropertiesOf(paragraph)) {
      let target = firstChildElement(level, NAME_DEF_RPR);
      if (target === null) {
        target = elem(NAME_DEF_RPR);
        const ext = level.children.findIndex((c) => isElement(c) && c.name.localName === 'extLst');
        level.children.splice(ext < 0 ? level.children.length : ext, 0, target);
      }
      move(rPr, target, RUN_CHILDREN, RUN_ONLY_ATTRS, RUN_ONLY_CHILDREN);
    }
  });
};
