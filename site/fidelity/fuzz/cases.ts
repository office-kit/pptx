// Randomized DrawingML cases for the native-app comparison.
//
// The cases are raw XML rather than calls to the authoring API: the preview
// must read what other apps write, including markup our API never emits.
// Values stay inside their ECMA-376 domains, because one invalid attribute
// makes the reference desktop app offer to repair the whole deck.

import { PRESET_GEOMETRY } from '../../../src/internal/drawingml/preset-geometry.generated.ts';
import { BUILTIN_TABLE_STYLES } from '@office-kit/pptx';
import type { Rng } from './rng.ts';

/** A cell's rectangle on the slide, in EMU. */
export interface CellRect {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}

export interface CaseContext {
  readonly rng: Rng;
  readonly rect: CellRect;
  /** Allocates a shape id unique within the slide. */
  readonly id: () => number;
  /** Relationship id of the slide's test picture. */
  readonly imageRelId: string;
}

export interface FuzzCase {
  readonly label: string;
  readonly xml: string;
}

export interface Family {
  readonly name: string;
  readonly columns: number;
  readonly rows: number;
  readonly count: number;
  readonly build: (ctx: CaseContext, index: number) => FuzzCase;
}

const ACCENTS = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'] as const;
const HEXES = ['C00000', 'FFC000', '00B050', '0070C0', '7030A0', '404040', 'F4B183'] as const;
const LATIN = 'The quick brown fox jumps over the lazy dog near the river bank';
const JAPANESE = '吾輩は猫である。名前はまだ無い。「どこで生れたか」とんと見当がつかぬ。';
const MIXED = '2026年度の売上高は前年比 12.5% 増の ¥1,234 million、Growth は継続中です。';
const FONTS = ['Arial', 'Times New Roman', 'Verdana', 'Georgia', 'Hiragino Sans'] as const;

const escapeText = (text: string): string =>
  text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');

const inset = (r: CellRect, fx: number, fy = fx): CellRect => ({
  x: Math.round(r.x + r.w * fx),
  y: Math.round(r.y + r.h * fy),
  w: Math.round(r.w * (1 - 2 * fx)),
  h: Math.round(r.h * (1 - 2 * fy)),
});

const xfrm = (r: CellRect, attrs = '', tag = 'a:xfrm'): string =>
  `<${tag}${attrs}><a:off x="${r.x}" y="${r.y}"/><a:ext cx="${r.w}" cy="${r.h}"/></${tag}>`;

const solid = (color: string, mods = ''): string =>
  /^[0-9A-F]{6}$/.test(color)
    ? `<a:solidFill><a:srgbClr val="${color}">${mods}</a:srgbClr></a:solidFill>`
    : `<a:solidFill><a:schemeClr val="${color}">${mods}</a:schemeClr></a:solidFill>`;

const thinLine = `<a:ln w="9525">${solid('404040')}</a:ln>`;

const geometry = (preset: string, adjust: Readonly<Record<string, number>> = {}): string => {
  const guides = Object.entries(adjust)
    .map(([name, value]) => `<a:gd name="${name}" fmla="val ${value}"/>`)
    .join('');
  return `<a:prstGeom prst="${preset}"><a:avLst>${guides}</a:avLst></a:prstGeom>`;
};

interface ShapeParts {
  readonly rect: CellRect;
  readonly xfrmAttrs?: string;
  readonly geom?: string;
  /** Fill, line, effects and 3-D, in schema order. */
  readonly paint: string;
  readonly text?: string;
  readonly textBox?: boolean;
}

const shape = (ctx: CaseContext, parts: ShapeParts): string => {
  const id = ctx.id();
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Case ${id}"/>` +
    `<p:cNvSpPr${parts.textBox ? ' txBox="1"' : ''}/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr>${xfrm(parts.rect, parts.xfrmAttrs)}${parts.geom ?? geometry('rect')}${parts.paint}</p:spPr>` +
    `${parts.text ?? ''}</p:sp>`
  );
};

const run = (text: string, attrs = 'sz="1200"', children = solid('tx1')): string =>
  `<a:r><a:rPr lang="en-US" ${attrs}>${children}</a:rPr><a:t>${escapeText(text)}</a:t></a:r>`;

const fontElements = (family: string): string =>
  `<a:latin typeface="${family}"/><a:ea typeface="Hiragino Sans"/>`;

const body = (paragraphs: string, bodyAttrs = '', bodyChildren = ''): string =>
  `<p:txBody><a:bodyPr ${bodyAttrs}>${bodyChildren}</a:bodyPr><a:lstStyle/>${paragraphs}</p:txBody>`;

const degrees = (value: number): number => Math.round(value * 60000);

// ---------------------------------------------------------------------------
// Geometry

const PRESETS = Object.keys(PRESET_GEOMETRY);

const presetLabel = (name: string, values: Readonly<Record<string, number>>): string =>
  `${name} ${JSON.stringify(values)}`;

const presetDefault = (ctx: CaseContext, index: number): FuzzCase => {
  const preset = PRESETS[index]!;
  return {
    label: preset,
    xml: shape(ctx, {
      rect: inset(ctx.rect, 0.2),
      geom: geometry(preset),
      paint: solid('accent1') + thinLine,
    }),
  };
};

const presetAdjusted = (ctx: CaseContext, index: number): FuzzCase => {
  const { rng } = ctx;
  const adjustable = PRESETS.filter((name) => PRESET_GEOMETRY[name]!.av.length > 0);
  const preset = adjustable[index % adjustable.length]!;
  const adjust: Record<string, number> = {};
  for (const [name, formula] of PRESET_GEOMETRY[preset]!.av) {
    const initial = Number(formula.replace('val ', ''));
    adjust[name] = Math.round(initial * (0.4 + rng.next() * 1.4));
  }
  const flip = rng.pick(['', ' flipH="1"', ' flipV="1"']);
  const rotation = rng.pick([0, 0, 30, 90, 215]);
  return {
    label: presetLabel(`${preset}${flip} rot${rotation}`, adjust),
    xml: shape(ctx, {
      rect: inset(ctx.rect, 0.24),
      xfrmAttrs: ` rot="${degrees(rotation)}"${flip}`,
      geom: geometry(preset, adjust),
      paint: solid('accent2') + thinLine,
    }),
  };
};

const presetText = (ctx: CaseContext, index: number): FuzzCase => {
  const { rng } = ctx;
  const filled = PRESETS.filter((name) => !/connector|line|callout/i.test(name));
  const preset = filled[(index * 7) % filled.length]!;
  const rotation = rng.pick([0, 0, 0, 45, 180]);
  const flip = rng.pick(['', ' flipH="1"', ' flipV="1"']);
  const anchor = rng.pick(['t', 'ctr', 'b']);
  return {
    label: `${preset} text rot${rotation}${flip} ${anchor}`,
    xml: shape(ctx, {
      rect: inset(ctx.rect, 0.15),
      xfrmAttrs: ` rot="${degrees(rotation)}"${flip}`,
      geom: geometry(preset),
      paint: solid('accent4', '<a:lumMod val="40000"/><a:lumOff val="60000"/>') + thinLine,
      text: body(
        `<a:p><a:pPr algn="ctr"/>${run('Quarterly plan 四半期', 'sz="1100"', solid('tx1') + fontElements('Arial'))}</a:p>`,
        `anchor="${anchor}"`,
      ),
    }),
  };
};

// ---------------------------------------------------------------------------
// Fills

const COLOR_MODS = [
  '<a:lumMod val="75000"/>',
  '<a:lumMod val="40000"/><a:lumOff val="60000"/>',
  '<a:tint val="50000"/>',
  '<a:shade val="50000"/>',
  '<a:satMod val="200000"/>',
  '<a:satMod val="30000"/>',
  '<a:hueOff val="3600000"/>',
  '<a:hueMod val="150000"/>',
  '<a:alpha val="45000"/>',
  '<a:comp/>',
  '<a:inv/>',
  '<a:gray/>',
  '<a:gamma/>',
  '<a:invGamma/>',
  '<a:tint val="30000"/><a:satMod val="250000"/>',
  '<a:shade val="60000"/><a:satMod val="150000"/>',
  '<a:lum val="60000"/>',
  '<a:sat val="20000"/>',
  '<a:hue val="7200000"/>',
  '<a:red val="80000"/>',
  '<a:blueMod val="50000"/>',
] as const;

const colorTransform = (ctx: CaseContext, index: number): FuzzCase => {
  const mods = COLOR_MODS[index % COLOR_MODS.length]!;
  const color = index < COLOR_MODS.length ? 'accent1' : ctx.rng.pick([...ACCENTS, ...HEXES]);
  return {
    label: `${color} ${mods}`,
    xml: shape(ctx, { rect: inset(ctx.rect, 0.1), paint: solid(color, mods) }),
  };
};

const gradientStops = (rng: Rng): string => {
  const count = rng.int(2, 4);
  const stops = Array.from({ length: count }, (_, i) => {
    const pos = Math.round((i / (count - 1)) * 100000);
    const alpha = rng.chance(0.2) ? `<a:alpha val="${rng.int(2, 8) * 10000}"/>` : '';
    return `<a:gs pos="${pos}"><a:srgbClr val="${rng.pick(HEXES)}">${alpha}</a:srgbClr></a:gs>`;
  });
  return `<a:gsLst>${stops.join('')}</a:gsLst>`;
};

const gradient = (ctx: CaseContext, index: number): FuzzCase => {
  const { rng } = ctx;
  const linear = index % 2 === 0;
  const angle = rng.pick([0, 30, 45, 90, 135, 200, 270, 315]);
  const scaled = rng.pick([0, 1]);
  const path = rng.pick(['circle', 'rect', 'shape']);
  const [l, t] = [rng.int(0, 100) * 1000, rng.int(0, 100) * 1000];
  const direction = linear
    ? `<a:lin ang="${degrees(angle)}" scaled="${scaled}"/>`
    : `<a:path path="${path}"><a:fillToRect l="${l}" t="${t}" r="${100000 - l}" b="${100000 - t}"/></a:path>`;
  const rotWithShape = rng.pick([0, 1]);
  const rotation = rng.pick([0, 0, 40]);
  const preset = rng.pick(['rect', 'ellipse', 'roundRect', 'rightArrow']);
  return {
    label: `${linear ? `lin ${angle} scaled${scaled}` : `path ${path} ${l / 1000},${t / 1000}`} ${preset} rot${rotation} rws${rotWithShape}`,
    xml: shape(ctx, {
      rect: inset(ctx.rect, 0.12, 0.2),
      xfrmAttrs: ` rot="${degrees(rotation)}"`,
      geom: geometry(preset),
      paint: `<a:gradFill rotWithShape="${rotWithShape}">${gradientStops(rng)}${direction}</a:gradFill>`,
    }),
  };
};

const PATTERNS =
  'pct5 pct10 pct20 pct25 pct30 pct40 pct50 pct60 pct70 pct75 pct80 pct90 horz vert ltHorz ltVert dkHorz dkVert narHorz narVert dashHorz dashVert cross dnDiag upDiag ltDnDiag ltUpDiag dkDnDiag dkUpDiag wdDnDiag wdUpDiag dashDnDiag dashUpDiag diagCross smCheck lgCheck smGrid lgGrid dotGrid smConfetti lgConfetti horzBrick diagBrick solidDmnd openDmnd dotDmnd plaid sphere weave divot shingle wave trellis zigZag'.split(
    ' ',
  );

const pattern = (ctx: CaseContext, index: number): FuzzCase => {
  const preset = PATTERNS[index]!;
  return {
    label: preset,
    xml: shape(ctx, {
      rect: inset(ctx.rect, 0.1),
      paint: `<a:pattFill prst="${preset}"><a:fgClr><a:srgbClr val="1F4E79"/></a:fgClr><a:bgClr><a:srgbClr val="FFF2CC"/></a:bgClr></a:pattFill>`,
    }),
  };
};

const picture = (ctx: CaseContext, index: number): FuzzCase => {
  const { rng, rect } = ctx;
  const r = inset(rect, 0.12);
  const crop = `<a:srcRect l="${rng.int(-2, 3) * 10000}" t="${rng.int(-2, 3) * 10000}" r="${rng.int(0, 3) * 10000}" b="${rng.int(0, 3) * 10000}"/>`;
  const effects = [
    '',
    '<a:grayscl/>',
    '<a:biLevel thresh="50000"/>',
    '<a:lum bright="30000"/>',
    '<a:lum contrast="40000"/>',
    '<a:lum bright="-20000" contrast="-40000"/>',
    '<a:alphaModFix amt="40000"/>',
    '<a:duotone><a:srgbClr val="1F3864"/><a:srgbClr val="FFE699"/></a:duotone>',
  ];
  const effect = effects[index % effects.length]!;
  const mode = rng.pick(['pic', 'pic', 'stretch', 'tile']);
  const blip = `<a:blip r:embed="${ctx.imageRelId}">${effect}</a:blip>`;
  if (mode === 'pic') {
    const id = ctx.id();
    const preset = rng.pick(['rect', 'ellipse', 'roundRect', 'hexagon']);
    return {
      label: `pic ${preset} ${crop} ${effect}`,
      xml:
        `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Case ${id}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
        `<p:blipFill>${blip}${crop}<a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
        `<p:spPr>${xfrm(r, ` rot="${degrees(rng.pick([0, 0, 25]))}"`)}${geometry(preset)}${thinLine}</p:spPr></p:pic>`,
    };
  }
  const placement =
    mode === 'stretch'
      ? `<a:stretch><a:fillRect l="${rng.int(-2, 2) * 10000}" t="${rng.int(-2, 2) * 10000}" r="0" b="${rng.int(-2, 2) * 10000}"/></a:stretch>`
      : `<a:tile tx="${rng.int(0, 3) * 100000}" ty="0" sx="${rng.pick([20000, 35000, 50000])}" sy="${rng.pick([20000, 35000])}" flip="${rng.pick(['none', 'x', 'y', 'xy'])}" algn="${rng.pick(['tl', 'ctr', 'br', 't'])}"/>`;
  return {
    label: `${mode} ${placement} ${effect}`,
    xml: shape(ctx, {
      rect: r,
      geom: geometry(rng.pick(['rect', 'ellipse'])),
      paint: `<a:blipFill dpi="0" rotWithShape="1">${blip}<a:srcRect/>${placement}</a:blipFill>${thinLine}`,
    }),
  };
};

// ---------------------------------------------------------------------------
// Lines

const DASHES =
  'solid dot dash lgDash dashDot lgDashDot lgDashDotDot sysDash sysDot sysDashDot sysDashDotDot'.split(
    ' ',
  );
const ENDS = ['none', 'triangle', 'stealth', 'diamond', 'oval', 'arrow'];
const SIZES = ['sm', 'med', 'lg'];

const line = (ctx: CaseContext, index: number): FuzzCase => {
  const { rng } = ctx;
  const dash = DASHES[index % DASHES.length]!;
  const width = rng.pick([6350, 12700, 28575, 57150, 114300]);
  const cap = rng.pick(['flat', 'rnd', 'sq']);
  const compound = rng.pick(['sng', 'sng', 'dbl', 'thickThin', 'thinThick', 'tri']);
  const join = rng.pick(['<a:round/>', '<a:bevel/>', '<a:miter lim="800000"/>']);
  const [head, tail] = [rng.pick(ENDS), rng.pick(ENDS)];
  const size = (): string => `w="${rng.pick(SIZES)}" len="${rng.pick(SIZES)}"`;
  const headXml = `<a:headEnd type="${head}" ${size()}/>`;
  const tailXml = `<a:tailEnd type="${tail}" ${size()}/>`;
  const preset = rng.pick(['line', 'line', 'bentConnector3', 'curvedConnector3', 'rect', 'star5']);
  const flip = rng.pick(['', ' flipV="1"', ' flipH="1"']);
  return {
    label: `${preset}${flip} w${width / 12700}pt ${dash} ${cap} ${compound} ${join} ${headXml} ${tailXml}`,
    xml: shape(ctx, {
      rect: inset(ctx.rect, 0.18, 0.25),
      xfrmAttrs: flip,
      geom: geometry(preset),
      paint: `<a:noFill/><a:ln w="${width}" cap="${cap}" cmpd="${compound}">${solid('0070C0')}<a:prstDash val="${dash}"/>${join}${headXml}${tailXml}</a:ln>`,
    }),
  };
};

// ---------------------------------------------------------------------------
// Effects

const effect = (ctx: CaseContext, index: number): FuzzCase => {
  const { rng } = ctx;
  const color = `<a:srgbClr val="${rng.pick(['000000', 'C00000', '0070C0'])}"><a:alpha val="${rng.int(3, 9) * 10000}"/></a:srgbClr>`;
  const geometryAttrs = `blurRad="${rng.int(0, 12) * 12700}" dist="${rng.int(0, 12) * 12700}" dir="${degrees(rng.int(0, 11) * 30)}"`;
  const kinds = [
    `<a:outerShdw ${geometryAttrs} algn="${rng.pick(['tl', 'ctr', 'b'])}" rotWithShape="0">${color}</a:outerShdw>`,
    `<a:outerShdw ${geometryAttrs} sx="${rng.int(80, 115) * 1000}" sy="${rng.pick([100000, 50000, -60000])}" kx="${rng.pick([0, 0, 1200000])}" algn="bl" rotWithShape="0">${color}</a:outerShdw>`,
    `<a:innerShdw ${geometryAttrs}>${color}</a:innerShdw>`,
    `<a:glow rad="${rng.int(2, 14) * 12700}">${color}</a:glow>`,
    `<a:softEdge rad="${rng.int(1, 10) * 12700}"/>`,
    `<a:reflection blurRad="6350" stA="${rng.int(4, 9) * 10000}" endA="300" endPos="${rng.int(3, 9) * 10000}" dist="${rng.int(0, 4) * 12700}" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>`,
  ];
  const chosen = kinds[index % kinds.length]!;
  const preset = rng.pick(['rect', 'ellipse', 'star5', 'roundRect']);
  const filled = rng.chance(0.8);
  return {
    label: `${preset} fill:${filled} ${chosen}`,
    xml: shape(ctx, {
      rect: inset(ctx.rect, 0.25),
      geom: geometry(preset),
      paint: `${filled ? solid('accent1') : '<a:noFill/>'}<a:ln w="25400">${solid('404040')}</a:ln><a:effectLst>${chosen}</a:effectLst>`,
    }),
  };
};

// ---------------------------------------------------------------------------
// Text

const textFrame = `<a:noFill/><a:ln w="3175">${solid('BFBFBF')}</a:ln>`;
const SAMPLES = [LATIN, JAPANESE, MIXED] as const;

const textCase = (
  ctx: CaseContext,
  label: string,
  paragraphs: string,
  bodyAttrs = 'wrap="square"',
  bodyChildren = '',
  xfrmAttrs = '',
): FuzzCase => ({
  label,
  xml: shape(ctx, {
    rect: inset(ctx.rect, 0.06),
    xfrmAttrs,
    paint: textFrame,
    textBox: true,
    text: body(paragraphs, bodyAttrs, bodyChildren),
  }),
});

const textWrap = (ctx: CaseContext, index: number): FuzzCase => {
  const { rng } = ctx;
  const sample = SAMPLES[index % SAMPLES.length]!;
  const font = rng.pick(FONTS);
  const size = rng.pick([900, 1050, 1200, 1400, 1800, 2400]);
  const align = rng.pick(['l', 'ctr', 'r', 'just', 'dist']);
  const anchor = rng.pick(['t', 'ctr', 'b']);
  const style = rng.pick(['', ' b="1"', ' i="1"']);
  const margins = rng.chance(0.4)
    ? ` lIns="${rng.int(0, 4) * 45720}" tIns="${rng.int(0, 4) * 45720}" rIns="${rng.int(0, 4) * 45720}" bIns="0"`
    : '';
  return textCase(
    ctx,
    `${font} ${size / 100}pt ${align} ${anchor}${style}${margins}`,
    `<a:p><a:pPr algn="${align}"/>${run(sample, `sz="${size}"${style}`, solid('tx1') + fontElements(font))}</a:p>`,
    `wrap="square" anchor="${anchor}"${margins}`,
  );
};

const textSpacing = (ctx: CaseContext): FuzzCase => {
  const { rng } = ctx;
  const spacing = rng.pick([
    '',
    '<a:lnSpc><a:spcPct val="80000"/></a:lnSpc>',
    '<a:lnSpc><a:spcPct val="90000"/></a:lnSpc>',
    '<a:lnSpc><a:spcPct val="150000"/></a:lnSpc>',
    '<a:lnSpc><a:spcPts val="1800"/></a:lnSpc>',
    '<a:lnSpc><a:spcPts val="1000"/></a:lnSpc>',
  ]);
  const before = rng.pick([
    '',
    '<a:spcBef><a:spcPts val="1000"/></a:spcBef>',
    '<a:spcBef><a:spcPct val="50000"/></a:spcBef>',
  ]);
  const after = rng.pick(['', '<a:spcAft><a:spcPts val="600"/></a:spcAft>']);
  const font = rng.pick(FONTS);
  const anchor = rng.pick(['t', 'ctr', 'b']);
  const attributes = solid('tx1') + fontElements(font);
  const paragraph = (text: string, size: number): string =>
    `<a:p><a:pPr>${spacing}${before}${after}</a:pPr>${run(text, `sz="${size}"`, attributes)}</a:p>`;
  return textCase(
    ctx,
    `${font} ${anchor} ${spacing}${before}${after}`,
    paragraph('First line 一行目', 1200) +
      paragraph('Second larger', 1600) +
      `<a:p><a:pPr>${spacing}${before}${after}</a:pPr><a:endParaRPr lang="en-US" sz="1200"/></a:p>` +
      paragraph('Fourth wraps on to the next line here', 1200),
    `wrap="square" anchor="${anchor}"`,
  );
};

const NUMBERINGS =
  'arabicPeriod arabicParenR arabicParenBoth alphaLcPeriod alphaUcParenR romanUcPeriod romanLcParenBoth circleNumDbPlain ea1JpnKorPeriod arabicPlain'.split(
    ' ',
  );

const textBullets = (ctx: CaseContext, index: number): FuzzCase => {
  const { rng } = ctx;
  const bullet = rng.pick([
    '<a:buFont typeface="Arial"/><a:buChar char="•"/>',
    '<a:buFont typeface="Wingdings"/><a:buChar char="§"/>',
    '<a:buFont typeface="Wingdings"/><a:buChar char="ü"/>',
    '<a:buFont typeface="Courier New"/><a:buChar char="o"/>',
    '<a:buFont typeface="Arial"/><a:buChar char="–"/>',
    ...NUMBERINGS.map((type) => `<a:buFont typeface="+mj-lt"/><a:buAutoNum type="${type}"/>`),
  ]);
  const color = rng.pick(['', '<a:buClr><a:srgbClr val="C00000"/></a:buClr>']);
  const size = rng.pick(['', '<a:buSzPct val="60000"/>', '<a:buSzPct val="150000"/>']);
  const indent = rng.pick([171450, 285750, 342900, 457200]);
  const sample = SAMPLES[index % SAMPLES.length]!;
  const paragraph = (text: string, level: number): string =>
    `<a:p><a:pPr marL="${indent * (level + 1)}" lvl="${level}" indent="${-indent}">${color}${size}${bullet}</a:pPr>` +
    `${run(text, 'sz="1200"', solid('tx1') + fontElements('Arial'))}</a:p>`;
  return textCase(
    ctx,
    `${bullet}${color}${size} indent${indent}`,
    paragraph(sample.slice(0, 34), 0) + paragraph('Nested 二段目', 1) + paragraph('Last', 0),
  );
};

const RUN_STYLES = [
  'u="sng"',
  'u="dbl"',
  'u="heavy"',
  'u="dotted"',
  'u="dash"',
  'u="wavy"',
  'u="wavyDbl"',
  'u="words"',
  'strike="sngStrike"',
  'strike="dblStrike"',
  'cap="all"',
  'cap="small"',
  'baseline="30000"',
  'baseline="-25000"',
  'spc="300"',
  'spc="-100"',
  'kern="0"',
  'b="1" i="1"',
] as const;

const textRuns = (ctx: CaseContext, index: number): FuzzCase => {
  const { rng } = ctx;
  const first = RUN_STYLES[index % RUN_STYLES.length]!;
  const second = rng.pick(RUN_STYLES);
  const font = rng.pick(FONTS);
  const fonts = fontElements(font);
  const highlight = rng.chance(0.25) ? '<a:highlight><a:srgbClr val="FFFF00"/></a:highlight>' : '';
  const outlined = rng.chance(0.15) ? `<a:ln w="9525">${solid('C00000')}</a:ln>` : '';
  return textCase(
    ctx,
    `${font} [${first}] [${second}] ${highlight}${outlined}`,
    `<a:p>${run('Plain ', 'sz="1600"', solid('tx1') + fonts)}` +
      `${run('styled 装飾 gyp', `sz="1600" ${first}`, outlined + solid('0070C0') + highlight + fonts)}` +
      `${run(' mid ', 'sz="1000"', solid('tx1') + fonts)}` +
      `${run('tail Words 末尾', `sz="2000" ${second}`, solid('C00000') + fonts)}</a:p>`,
  );
};

const textBody = (ctx: CaseContext, index: number): FuzzCase => {
  const { rng } = ctx;
  const sample = SAMPLES[index % SAMPLES.length]!;
  const variants: ReadonlyArray<readonly [string, string, string]> = [
    ['vert="vert"', '', ''],
    ['vert="vert270"', '', ''],
    ['vert="eaVert"', '', ''],
    ['vert="textWarpVert"', '', ''],
    ['vert="mongolianVert"', '', ''],
    ['numCol="2" spcCol="91440"', '', ''],
    ['numCol="3"', '', ''],
    ['wrap="none"', '', ''],
    ['wrap="none" anchor="ctr" anchorCtr="1"', '', ''],
    ['wrap="square" anchorCtr="1"', '', ''],
    ['rot="2700000"', '', ''],
    ['upright="1"', '', ` rot="${degrees(30)}"`],
    ['', '<a:normAutofit fontScale="62500" lnSpcReduction="20000"/>', ''],
    ['', '<a:normAutofit fontScale="85000"/>', ''],
    ['', '', ` rot="${degrees(20)}"`],
    ['', '', ' flipV="1"'],
    ['', '', ' flipH="1"'],
  ];
  const [attributes, children, transform] = variants[index % variants.length]!;
  const anchor = attributes.includes('anchor=') ? '' : ` anchor="${rng.pick(['t', 'ctr', 'b'])}"`;
  const align = rng.pick(['l', 'ctr', 'r']);
  const paragraph = (text: string): string =>
    `<a:p><a:pPr algn="${align}"/>${run(text, 'sz="1200"', solid('tx1') + fontElements('Arial'))}</a:p>`;
  return textCase(
    ctx,
    `${attributes}${anchor} ${children}${transform} ${align}`,
    paragraph(sample) + paragraph('Second 二'),
    `${attributes}${anchor}`,
    children,
    transform,
  );
};

const textTabs = (ctx: CaseContext): FuzzCase => {
  const { rng } = ctx;
  const stops = [1, 2, 3]
    .map((n) => `<a:tab pos="${n * 700000}" algn="${rng.pick(['l', 'ctr', 'r', 'dec'])}"/>`)
    .join('');
  const attributes = solid('tx1') + fontElements('Arial');
  const row = (cells: ReadonlyArray<string>): string =>
    `<a:p><a:pPr><a:tabLst>${stops}</a:tabLst></a:pPr>${run(cells.join('\t'), 'sz="1100"', attributes)}</a:p>`;
  return textCase(
    ctx,
    stops,
    row(['A', '12.5', '売上', 'x']) +
      row(['Long', '1,234.75', '利益率', 'yy']) +
      row(['', '7', 'b']),
  );
};

const WARPS =
  'textArchUp textArchDown textCircle textWave1 textInflate textDeflate textSlantUp textCascadeUp textChevron textFadeUp textTriangle textButton'.split(
    ' ',
  );

const textWarp = (ctx: CaseContext, index: number): FuzzCase => {
  const warp = WARPS[index % WARPS.length]!;
  return {
    label: warp,
    xml: shape(ctx, {
      rect: inset(ctx.rect, 0.12),
      paint: '<a:noFill/>',
      textBox: true,
      text: body(
        `<a:p><a:pPr algn="ctr"/>${run('Text Warp', 'sz="2800" b="1"', solid('accent1') + fontElements('Arial'))}</a:p>`,
        'wrap="square"',
        `<a:prstTxWarp prst="${warp}"><a:avLst/></a:prstTxWarp>`,
      ),
    }),
  };
};

// ---------------------------------------------------------------------------
// Groups, 3-D

const group = (ctx: CaseContext): FuzzCase => {
  const { rng } = ctx;
  const outer = inset(ctx.rect, 0.18);
  const childW = Math.round(outer.w * rng.pick([0.5, 1, 2]));
  const childH = Math.round(outer.h * rng.pick([0.5, 1, 1.5]));
  const rotation = rng.pick([0, 0, 30, 90]);
  const flip = rng.pick(['', '', ' flipH="1"', ' flipV="1"']);
  const childRotation = rng.pick([0, 45, 90]);
  const id = ctx.id();
  const left = shape(ctx, {
    rect: { x: 0, y: 0, w: Math.round(childW * 0.5), h: Math.round(childH * 0.6) },
    geom: geometry('rightArrow'),
    paint: solid('accent1') + thinLine,
    text: body(`<a:p>${run('Grp 群', 'sz="1000"', solid('bg1') + fontElements('Arial'))}</a:p>`),
  });
  const right = shape(ctx, {
    rect: {
      x: Math.round(childW * 0.55),
      y: Math.round(childH * 0.4),
      w: Math.round(childW * 0.45),
      h: Math.round(childH * 0.6),
    },
    xfrmAttrs: ` rot="${degrees(childRotation)}"`,
    geom: geometry('roundRect'),
    paint: rng.pick([solid('accent2'), '<a:grpFill/>']) + thinLine,
    text: body(
      `<a:p>${run('Child text', 'sz="1000"', solid('tx1') + fontElements('Arial'))}</a:p>`,
    ),
  });
  return {
    label: `scale ${(outer.w / childW).toFixed(2)}x${(outer.h / childH).toFixed(2)} rot${rotation}${flip} child${childRotation}`,
    xml:
      `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="Case ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
      `<p:grpSpPr><a:xfrm rot="${degrees(rotation)}"${flip}><a:off x="${outer.x}" y="${outer.y}"/><a:ext cx="${outer.w}" cy="${outer.h}"/>` +
      `<a:chOff x="0" y="0"/><a:chExt cx="${childW}" cy="${childH}"/></a:xfrm>${solid('accent6')}</p:grpSpPr>${left}${right}</p:grpSp>`,
  };
};

const styled = (ctx: CaseContext, index: number): FuzzCase => {
  const { rng } = ctx;
  const accent = ACCENTS[index % ACCENTS.length]!;
  const [lineIdx, fillIdx, effectIdx] = [rng.int(0, 3), rng.int(0, 3), rng.int(0, 3)];
  const id = ctx.id();
  const reference = (tag: string, value: number | string): string =>
    `<a:${tag} idx="${value}"><a:schemeClr val="${accent}"/></a:${tag}>`;
  return {
    label: `style ${accent} ln${lineIdx} fill${fillIdx} fx${effectIdx}`,
    xml:
      `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Case ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
      `<p:spPr>${xfrm(inset(ctx.rect, 0.15))}${geometry('roundRect')}</p:spPr>` +
      `<p:style>${reference('lnRef', lineIdx)}${reference('fillRef', fillIdx)}${reference('effectRef', effectIdx)}` +
      `<a:fontRef idx="minor"><a:schemeClr val="${fillIdx === 0 ? 'tx1' : 'lt1'}"/></a:fontRef></p:style>` +
      `${body('<a:p><a:r><a:rPr lang="en-US" sz="1400"><a:latin typeface="Arial"/></a:rPr><a:t>Styled</a:t></a:r></a:p>', 'anchor="ctr"')}</p:sp>`,
  };
};

// ---------------------------------------------------------------------------
// Tables

const table = (ctx: CaseContext, index: number): FuzzCase => {
  const { rng } = ctx;
  const rect = inset(ctx.rect, 0.06);
  // Step through the gallery so a small run still samples every category.
  const style = BUILTIN_TABLE_STYLES[(index * 7) % BUILTIN_TABLE_STYLES.length]!;
  const [columns, rows] = [rng.int(2, 4), rng.int(2, 4)];
  const flags = ['firstRow', 'bandRow', 'firstCol', 'lastRow', 'lastCol', 'bandCol'].filter(
    (_, i) => rng.chance(i < 2 ? 0.8 : 0.25),
  );
  const mergeFirst = rng.chance(0.3);
  const rowHeight = Math.round((rect.h * rng.pick([0.5, 0.8])) / rows);
  const words = ['Item', '売上高', '1,234', 'Long label that wraps', '前年比', '—', 'B2'];
  const cell = (row: number, column: number): string => {
    const merged = mergeFirst && row === 1 && column < 2;
    const attributes = merged ? (column === 0 ? ' gridSpan="2"' : ' hMerge="1"') : '';
    const border = rng.chance(0.15)
      ? `<a:lnB w="28575">${solid('C00000')}<a:prstDash val="${rng.pick(['solid', 'dash', 'sysDot'])}"/></a:lnB>`
      : '';
    const fill = rng.chance(0.1) ? solid('FFC000') : '';
    const cellAttributes = `anchor="${rng.pick(['t', 'ctr', 'b'])}"${rng.chance(0.2) ? ' marL="0" marR="0"' : ''}`;
    const text = merged && column === 1 ? '' : rng.pick(words);
    const paragraph = `<a:p><a:pPr algn="${rng.pick(['l', 'ctr', 'r'])}"/>${
      text === ''
        ? '<a:endParaRPr lang="en-US" sz="1100"/>'
        : `<a:r><a:rPr lang="en-US" sz="1100">${fontElements('Arial')}</a:rPr><a:t>${text}</a:t></a:r>`
    }</a:p>`;
    return `<a:tc${attributes}><a:txBody><a:bodyPr/><a:lstStyle/>${paragraph}</a:txBody><a:tcPr ${cellAttributes}>${border}${fill}</a:tcPr></a:tc>`;
  };
  const indices = (n: number): number[] => Array.from({ length: n }, (_, i) => i);
  const id = ctx.id();
  return {
    label: `${style.name} ${rows}x${columns} ${flags.join(',')} merge:${mergeFirst}`,
    xml:
      `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Case ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
      `${xfrm({ ...rect, h: rowHeight * rows }, '', 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">` +
      `<a:tbl><a:tblPr ${flags.map((flag) => `${flag}="1"`).join(' ')}><a:tableStyleId>${style.id}</a:tableStyleId></a:tblPr>` +
      `<a:tblGrid>${indices(columns)
        .map(() => `<a:gridCol w="${Math.round(rect.w / columns)}"/>`)
        .join('')}</a:tblGrid>` +
      `${indices(rows)
        .map(
          (r) =>
            `<a:tr h="${rowHeight}">${indices(columns)
              .map((c) => cell(r, c))
              .join('')}</a:tr>`,
        )
        .join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`,
  };
};

export const FAMILIES: ReadonlyArray<Family> = [
  { name: 'preset', columns: 8, rows: 5, count: PRESETS.length, build: presetDefault },
  { name: 'preset-adjust', columns: 8, rows: 5, count: 160, build: presetAdjusted },
  { name: 'preset-text', columns: 5, rows: 4, count: 80, build: presetText },
  { name: 'color', columns: 8, rows: 5, count: 40, build: colorTransform },
  { name: 'gradient', columns: 6, rows: 4, count: 48, build: gradient },
  { name: 'pattern', columns: 9, rows: 6, count: PATTERNS.length, build: pattern },
  { name: 'picture', columns: 5, rows: 4, count: 40, build: picture },
  { name: 'line', columns: 6, rows: 4, count: 72, build: line },
  { name: 'effect', columns: 6, rows: 4, count: 48, build: effect },
  { name: 'text-wrap', columns: 4, rows: 3, count: 60, build: textWrap },
  { name: 'text-spacing', columns: 4, rows: 3, count: 36, build: textSpacing },
  { name: 'text-bullets', columns: 4, rows: 3, count: 36, build: textBullets },
  { name: 'text-runs', columns: 4, rows: 4, count: 48, build: textRuns },
  { name: 'text-body', columns: 4, rows: 3, count: 36, build: textBody },
  { name: 'text-tabs', columns: 3, rows: 4, count: 12, build: textTabs },
  { name: 'text-warp', columns: 4, rows: 3, count: 12, build: textWarp },
  { name: 'group', columns: 4, rows: 3, count: 36, build: group },
  { name: 'style', columns: 6, rows: 4, count: 24, build: styled },
  { name: 'table', columns: 3, rows: 2, count: 36, build: table },
];
