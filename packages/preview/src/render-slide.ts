import { resolveTextBodyRect, shapeTextRect } from './text-body-rect.ts';
import {
  paragraphSpacingPts,
  SINGLE_LINE_HEIGHT,
  textColumnsStyle,
  verticalTextStyle,
} from './text-body-style.ts';
import { textUnderlineStyle } from './text-underline-style.ts';
import { paragraphNumberLabels } from './paragraph-number-labels.ts';
import { decimalSeparatorOf } from './decimal-separator.ts';
// Per-slide SVG renderer for the playground.
//
// @office-kit/pptx does not ship a full DrawingML renderer — that would be a
// project in its own right (see python-pptx-renderer, pptxgenjs viewer,
// or the LibreOffice headless pipeline). What we do here is build a
// reasonable approximation by:
//
//   1. Painting each shape's preset geometry on the slide canvas at its
//      actual EMU bounds, with the rotation / flip / solid fill / stroke
//      @office-kit/pptx reports.
//   2. Laying the shape's text on top via an SVG `<foreignObject>` that
//      hosts real HTML — that's how we get proper word wrap, per-run
//      bold / italic / underline / font, paragraph alignment, vertical
//      anchor, and bullets without re-implementing line-break logic.
//   3. Resolving theme colors (`scheme:accent1`, `scheme:tx1`, ...) via
//      `getPresentationTheme` so brand colors light up correctly.
//
// Embedded charts, tables, SmartArt, gradient / pattern / picture fills,
// the full text-property inheritance cascade (rPr → defRPr → lstStyle →
// placeholder → master → theme), and custom geometry stay as labelled
// placeholders — proper handling needs a real renderer.

import type {
  getParagraphLineSpacing,
  getShapeEffects,
  ParagraphBulletDetail,
} from '@office-kit/pptx';
import {
  getParagraphAlignment,
  getParagraphBullet,
  getParagraphBulletStyle,
  getParagraphBulletImageBytes,
  isParagraphBulletPicture,
  getParagraphIndent,
  getParagraphElementLanguages,
  getParagraphLevel,
  getParagraphPropertiesEffective,
  getEffectiveColorMap,
  getParagraphSpacing,
  getPresentationFonts,
  getPresentationTheme,
  resolveDeckBodyTextColor,
  getShapeBoundsResolved,
  getShapeEffectsEffective,
  getShape3D,
  getShapeFillEffective,
  getShapeFillOpacity,
  getShapeFillColorResolved,
  getShapeFlip,
  getShapeGradientFill,
  getShapeGradientFillEffective,
  getShapePatternFill,
  getShapeBodyPrEffective,
  getShapeChartSpec,
  getShapeClickAction,
  getPresentationFirstSlideNumber,
  getSlides,
  isSlideBackgroundGraphicsHidden,
  isSlideLayoutBackgroundGraphicsHidden,
  getShapeAltTitle,
  getShapeDescription,
  getShapeHyperlinkTooltip,
  getShapeId,
  getShapeName,
  getShapeTextBodyRotationDeg,
  getShapeTextWarp,
  getShapeText3D,
  getShapeTextDirection,
  getShapeImageBiLevelThreshold,
  getShapeImageBrightness,
  getShapeImageLinkUrl,
  getShapeImageBytes,
  getShapeImageContrast,
  getShapeImageCrop,
  getShapeImageDuotone,
  getShapeImageFillBytes,
  getShapeImageFillLayout,
  getSlideBackgroundImageFillLayout,
  getSlideBackgroundImageCrop,
  getSlideBackgroundImageIntrinsicSize,
  type ImageFillLayout,
  getShapeImageIntrinsicSize,
  getShapeImageOpacity,
  getSlideBackgroundImageOpacity,
  getShapeImagePartName,
  getShapeImageFormat,
  emu,
  getPresetGeometry,
  getShapeAdjustValues,
  getShapeCustomGeometry,
  getShapeKind,
  getShapeParagraphCount,
  getShapeParagraphElements,
  getShapeRunClickAction,
  getShapeRunHyperlink,
  getShapeRunHyperlinkTooltip,
  getShapePlaceholderType,
  getShapePreset,
  getShapeXmlString,
  getShapeRotation,
  getShapeRunFormat,
  getShapeRunFormatEffective,
  getShapeStrokeEffective,
  getShapeStrokeArrow,
  getShapeStrokeCap,
  getShapeStrokeColorResolved,
  getShapeStrokeGradient,
  getShapeStrokeSketch,
  getShapeStrokeCompound,
  getShapeStrokeDash,
  getShapeStrokeJoin,
  getShapeStrokeOpacity,
  getShapeTextAnchor,
  getShapeTextAutoFitParams,
  getShapeTextAutoFit,
  getShapeTextColumns,
  getShapeTextMargins,
  getGroupChildren,
  getGroupTransform,
  getSlideBackground,
  getSlideBackgroundGradientFill,
  getSlideLayoutBackgroundGradientFill,
  getSlideMasterBackgroundGradientFill,
  getSlideBackgroundImageBytes,
  getSlideBackgroundPatternFill,
  getSlideIndex,
  getSlideLayout,
  getSlideLayoutBackground,
  getSlideLayoutBackgroundImageBytes,
  getSlideLayoutBackgroundPatternFill,
  getSlidePartName,
  getSlideMasterPartName,
  getSlideLayoutPartName,
  getSlideLayoutShapes,
  getSlideMasterShapes,
  getSlideMasterBackground,
  getSlideMasterBackgroundImageBytes,
  getSlideMasterBackgroundPatternFill,
  getSlideShapes,
  isShapeHidden,
  getSlideSize,
  getTableCellAnchor,
  getTableCellTextDirection,
  getTableCellText3D,
  getTableCellMargins,
  getTableCellAppearanceEffective,
  getTableBackgroundEffective,
  getTableCellParagraphs,
  getTableCellRunFormatEffective,
  getTableCellSpan,
  getTableCells,
  getTableColumnWidths,
  getTableDimensions,
  getTableRowHeights,
  isChartShape,
  isShapeImageGrayscale,
  isShapePlaceholder,
  isTableShape,
  type PresentationData,
  type PresentationTheme,
  type ChartKind,
  type ChartSeries,
  type ReadChartSpec,
  type ChartTextStyle,
  type CustomGeometry,
  type GeomCommand,
  type GeomPath,
  type GeomPoint,
  type LineSketch,
  type PathFillMode,
  type ReadGradientFill,
  type ReadGradientStop,
  type ShapeFill,
  type ShapeStroke,
  type SlideData,
  type SlideLayoutData,
  type SlideShapeData,
  type TableCellParagraph,
  type ReadTextFormat,
  type MathNodes,
} from '@office-kit/pptx';
import { renderEmfToSvg } from './emf.ts';
import { layoutMath } from './math-layout.ts';
import {
  defaultMeasurer,
  layoutTextSvg,
  layoutCore,
  measureTextBodyHeight,
  substituteFamily,
  cssFamilyName,
  EAST_ASIAN_CHAR,
  graphemesOf,
  SMALL_CAPS_LOWERCASE_RATIO,
  type BulletInput,
  type ColumnLayout,
  type ParaInput,
  type PieceInput,
  type TextBevelInput,
  type RenderSlideOptions,
  type TextBlockBounds,
  type TextBodyInput,
  type TextEffectKind,
  type TextFillPaint,
  type TextLayoutMode,
  type TextMeasurer,
  type VerticalLayout,
} from './text-layout.ts';
import { browserTextMeasurer } from './browser-measure.ts';
import { isDrawableWarp, warpedTextSvg } from './text-warp.ts';
import {
  autoScale,
  axisTicks,
  formatChartNumber,
  intervalTicks,
  type ScaleInput,
  type ValueScale,
} from './chart-scale.ts';
import { textBevelOf } from './text-bevel.ts';
import { bevelFilterPrimitives, cameraTransform } from './shape-3d.ts';
import { safeLinkHref } from './link-href.ts';
import {
  needsLinePath,
  strokePathSvg,
  type LineDash,
  type LineEnd,
  type LineStyle,
} from './line-style.ts';
import { presetPatternSvg } from './pattern-fill.ts';

export type { RenderSlideOptions, TextMeasurer, FontSpec, MeasureResult } from './text-layout.ts';

interface Box {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}

// Nearer to a quarter turn than to level.
const isSideways = (rotation: number): boolean => {
  const turn = ((rotation % 180) + 180) % 180;
  return turn >= 45 && turn < 135;
};

// Browsers may round glyph advances to whole screen pixels, so text would wrap
// and align differently at each zoom.
const LINEAR_TEXT = ' text-rendering="geometricPrecision"';

/** The level box `upright` text is laid out in while its shape is turned. */
const uprightTextBox = (box: Box, rotation: number): Box =>
  isSideways(rotation)
    ? {
        x: box.x + (box.w - box.h) / 2,
        y: box.y + (box.h - box.w) / 2,
        w: box.h,
        h: box.w,
      }
    : box;

interface GroupSpace {
  readonly outer: Box;
  readonly inner: Box;
}

/**
 * Where a resized group puts a child. The reference desktop app never skews one:
 * it scales the child's box about its centre and draws the shape at that size,
 * so strokes, corner radii, arrowheads and text keep their own. A child on its
 * side takes the group's horizontal scale on what is then its height.
 */
const placeInGroup = (box: Box, rotation: number, group: GroupSpace | null): Box => {
  if (group === null) return box;
  const { outer, inner } = group;
  const sx = outer.w / (inner.w || 1);
  const sy = outer.h / (inner.h || 1);
  const sideways = isSideways(rotation);
  const w = box.w * (sideways ? sy : sx);
  const h = box.h * (sideways ? sx : sy);
  return {
    x: outer.x + (box.x + box.w / 2 - inner.x) * sx - w / 2,
    y: outer.y + (box.y + box.h / 2 - inner.y) * sy - h / 2,
    w,
    h,
  };
};

// Threaded through the shape walk so the text path (foreignObject vs pure SVG)
// and its measurer are chosen once at the top and never re-derived.
interface LayoutCtx {
  readonly mode: TextLayoutMode;
  readonly measure: TextMeasurer;
  // Family mapping for text the SVG engine lays out in 'svg' mode, and for the
  // autofit measurement shared by both modes. foreignObject text always uses
  // `browserFontFamily`, a CSS stack that keeps the authored name.
  readonly resolveFamily: (family: string | null) => string;
  // `RenderSlideOptions.eastAsianFamily`, svg mode only.
  readonly eastAsianFamily: string | undefined;
  // Maps a group child's coordinates (`<a:chOff>` / `<a:chExt>`) to where the
  // enclosing groups draw them, before those groups' rotations and flips; null
  // outside a group. See `placeInGroup`.
  readonly group: GroupSpace | null;
  // An odd number of ancestor reflections reverses glyph handedness.
  readonly groupReflected: boolean;
  // Whether the shapes being drawn are the slide's own. Only those carry
  // `data-pptx-shape-id`: a slide's `<p:spTgt spid>` names shape ids on the
  // slide, and the layout and master have their own id spaces where the same
  // number means a different shape.
  readonly ownShapes: boolean;
  readonly background: { id: string; width: number; height: number };
  readonly inverseGroupTransform: string;
}

const clickActionHref = (
  pres: PresentationData,
  action: ReturnType<typeof getShapeClickAction>,
): string | undefined => {
  if (!action) return undefined;
  if (action.kind === 'url') return safeLinkHref(action.url);
  if (action.kind === 'customShow')
    return `#pptx-custom-show?id=${action.id}&return=${action.returnToShow}`;
  if (action.kind === 'endShow') return '#pptx-end-show';
  if (action.kind === 'lastSlideViewed') return '#pptx-last-slide-viewed';
  if (action.kind === 'slide') {
    const index = getSlideIndex(pres, action.slide);
    return index >= 0 ? `#slide-${index + 1}` : undefined;
  }
  const destinations = {
    nextSlide: '#pptx-next-slide',
    prevSlide: '#pptx-prev-slide',
    firstSlide: '#pptx-first-slide',
    lastSlide: '#pptx-last-slide',
  };
  return destinations[action.kind];
};

// Widescreen 16:9 fallback in EMU (13.333" × 7.5"), the default of the reference desktop app
// since 2013. See ECMA-376 §19.3.1.39 `SlideSizeType`.
const DEFAULT_SIZE = { width: 12_192_000, height: 6_858_000 };

// The renderer projects EMU coordinates onto a CSS-pixel-at-96-DPI grid
// before emitting them. 1 CSS px = 9525 EMU at 96 DPI, so this lets us
// use natural-looking numbers in the SVG (viewBox ≈ 1280×720 for a
// 16:9 slide) and matches what HTML inside `<foreignObject>` expects.
// Real browsers refuse to render text when CSS font-size grows into
// the hundreds of thousands of pixels (which is what happens if you
// keep EMU as the SVG user unit).
export const EMU_PER_PX = 9525;

// CSS px per typographic point.
const PX_PER_PT = 96 / 72;

// The reference desktop app's stock master defaults — we now honour
// `<a:normAutofit fontScale=…>` when it's set on the shape's text
// body, so the title can claim its full 44pt size without
// auto-shrinking blindly. A heuristic autofit still kicks in only
// when neither an explicit normAutofit nor a small enough authored
// size keeps the text inside the placeholder.
const DEFAULT_BODY_PT = 18;
const DEFAULT_TITLE_PT = 44;
// Single quotes only — these strings are emitted into `style="..."`
// attributes, so any embedded double quote would close the attribute
// early and silently drop every property after it (notably `color:`,
// which then inherits the site's dark-mode white = invisible text).
// Carlito has Calibri's metrics, for systems without it.
const DEFAULT_FONT = "Calibri, Carlito, 'Helvetica Neue', Arial, sans-serif";
const browserFontFamily = (family: string | null): string =>
  family ? `${JSON.stringify(family)}, ${DEFAULT_FONT}` : DEFAULT_FONT;
// `<a:latin>` then `<a:ea>`: a browser picks per glyph, so listing the East
// Asian face second gives it exactly the characters the first one lacks.
const runFontFamily = (format: ReadTextFormat | null): string | null => {
  const latin = format?.font;
  const eastAsian = format?.fontEastAsian;
  if (!latin || latin.startsWith('+')) return null;
  const faces = [latin, ...(eastAsian && !eastAsian.startsWith('+') ? [eastAsian] : [])];
  return `${[...new Set(faces)].map((face) => JSON.stringify(face)).join(', ')}, ${DEFAULT_FONT}`;
};
// An unresolved theme token such as `+mj-lt` names no face, so the element
// keeps the font it inherits.
const fontFamilyStyles = (font: string): string[] =>
  font.startsWith('+') ? [] : [`font-family:${escapeXml(browserFontFamily(font))}`];
// SVG text laid out beside foreignObject HTML (custom tabs, character effects)
// names its face with the same CSS stack, which is already a valid
// `font-family` value and is written verbatim.
const BROWSER_FAMILIES = { resolveFamily: browserFontFamily, familyIsCssList: true } as const;
const svgFamilies = (ctx: LayoutCtx): Pick<SvgTextArgs, 'resolveFamily' | 'eastAsianFamily'> => ({
  resolveFamily: ctx.resolveFamily,
  ...(ctx.eastAsianFamily === undefined ? {} : { eastAsianFamily: ctx.eastAsianFamily }),
});
// Bullet font when no buFont is authored or inherited. The stock
// template's master bodyStyle sets buFont="Arial", and its '•'/'◦' glyphs are
// smaller and higher than the theme minor face (Calibri) — so Arial, not the
// body text face, is the right default.
const DEFAULT_BULLET_FONT = 'Arial';

// Default body inset (the reference desktop app's default), per ECMA-376: 91440 EMU
// horizontal × 45720 EMU vertical.
const DEFAULT_INSET_X = 91_440;
const DEFAULT_INSET_Y = 45_720;

const u8ToBase64 = (data: Uint8Array): string => {
  let s = '';
  const chunk = 0x8000;
  for (let i = 0; i < data.length; i += chunk) {
    s += String.fromCharCode(...data.subarray(i, i + chunk));
  }
  return btoa(s);
};

const imageMime: Record<string, string> = {
  png: 'image/png',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  tiff: 'image/tiff',
  webp: 'image/webp',
  svg: 'image/svg+xml',
};

// Inlines raw image bytes as a `data:` URL, sniffing the format from the
// magic bytes (defaulting to PNG when unknown).
const bytesToDataUrl = (bytes: Uint8Array): string => {
  const fmt = detectImageFormatLocal(bytes);
  const mime = fmt ? (imageMime[fmt] ?? 'image/png') : 'image/png';
  return `data:${mime};base64,${u8ToBase64(bytes)}`;
};

// Fallback for when @office-kit/pptx's `getShapeImageFormat` returns `null` —
// usually that means the magic bytes don't match a recognised format
// (EMF / WMF / HEIC / etc.), but the file extension on the media part
// is often enough to get the right MIME for the browser to try.
const EXT_TO_MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  avif: 'image/avif',
  heic: 'image/heic',
  heif: 'image/heif',
};

const mimeFromPartName = (name: string | null): string | null => {
  if (!name) return null;
  const dot = name.lastIndexOf('.');
  if (dot < 0) return null;
  const ext = name.slice(dot + 1).toLowerCase();
  return EXT_TO_MIME[ext] ?? null;
};

// Unsupported image formats retain a labelled placeholder so users can
// identify artwork that the preview cannot render.
const renderPicture = (
  shape: SlideShapeData,
  pres: PresentationData,
  x: number,
  y: number,
  w: number,
  h: number,
  transform: string,
  textOverlay: string,
  bytes: Uint8Array | null,
  format: string | null,
  outline: PaintResult,
): string => {
  let mime: string | null = null;
  if (bytes && format) {
    mime = imageMime[format] ?? null;
  }
  if (bytes && !mime) {
    const svg = renderEmfToSvg(bytes);
    if (svg !== null) {
      bytes = new TextEncoder().encode(svg);
      mime = 'image/svg+xml';
    }
  }
  if (bytes && !mime) {
    // Format detection failed (likely EMF/WMF/HEIC). Try the part
    // name's extension — most browsers can still render HEIC / AVIF
    // and friends if labelled correctly.
    mime = mimeFromPartName(getShapeImagePartName(shape));
  }
  if (bytes && mime) {
    const dataUrl = `data:${mime};base64,${u8ToBase64(bytes)}`;
    // Apply <a:srcRect> crop, brightness/contrast (lum),
    // and opacity (alphaModFix) so the reference desktop app's "Picture Format >
    // Corrections" matches what the playground paints.
    const crop = getShapeImageCrop(shape);
    const layout = getShapeImageFillLayout(shape);
    const stretch = layout?.mode === 'stretch' ? layout : null;
    const fillL = stretch?.left ?? 0;
    const fillT = stretch?.top ?? 0;
    const fillR = stretch?.right ?? 0;
    const fillB = stretch?.bottom ?? 0;
    const hasFillOffsets = fillL !== 0 || fillT !== 0 || fillR !== 0 || fillB !== 0;
    let imgX = x + w * fillL,
      imgY = y + h * fillT,
      imgW = Math.max(0, w * (1 - fillL - fillR)),
      imgH = Math.max(0, h * (1 - fillT - fillB));
    let clipDef = '';
    let clipAttr = '';
    const cropL = crop?.left ?? 0;
    const cropT = crop?.top ?? 0;
    const cropR = crop?.right ?? 0;
    const cropB = crop?.bottom ?? 0;
    if (cropL !== 0 || cropT !== 0 || cropR !== 0 || cropB !== 0) {
      // ECMA-376 <a:srcRect> sides are fractions of the source image;
      // the reference desktop app crops by adjusting the visible region. We project
      // the same effect by scaling and positioning the <image>, clipping it
      // to the shape's bounds.
      const scaleX = 1 / Math.max(0.001, 1 - cropL - cropR);
      const scaleY = 1 / Math.max(0.001, 1 - cropT - cropB);
      imgW *= scaleX;
      imgH *= scaleY;
      imgX -= imgW * cropL;
      imgY -= imgH * cropT;
    }
    const preset = getShapePreset(shape) ?? 'rect';
    if (crop || hasFillOffsets || preset !== 'rect') {
      const clipId = mintId();
      const geometry = pictureClipGeometry(shape, preset, x, y, w, h);
      clipDef = `<defs><clipPath id="${clipId}">${geometry}</clipPath></defs>`;
      clipAttr = ` clip-path="url(#${clipId})"`;
    }
    const brightness = getShapeImageBrightness(shape) ?? 0;
    const contrast = getShapeImageContrast(shape) ?? 0;
    const opacity = getShapeImageOpacity(shape) ?? 1;
    const grayscale = isShapeImageGrayscale(shape);
    const biLevel = getShapeImageBiLevelThreshold(shape);
    const duotone = getShapeImageDuotone(pres, shape);
    let filterAttr = '';
    if (
      brightness !== 0 ||
      contrast !== 0 ||
      grayscale ||
      biLevel !== null ||
      (duotone && (duotone.firstColor || duotone.secondColor))
    ) {
      // SVG filter pipeline: contrast/brightness (linear), then optional
      // grayscale (luminance matrix), then optional biLevel two-tone
      // (discrete table that snaps each channel to 0 or 1 at thresh).
      // The reference desktop app works on sRGB values throughout, where SVG would
      // default to linear RGB.
      const fid = mintId();
      const prims: string[] = [];
      if (brightness !== 0 || contrast !== 0) {
        // The reference desktop app applies picture brightness in two halves: one before and
        // one after contrast. This is the MSO-compatible branch of
        // LibreOffice's Bitmap::Adjust (vcl/source/bitmap/bitmap.cxx), rather
        // than the simpler CSS-style `slope = 1 + contrast` approximation.
        // Values here are normalized sRGB channels (the source algorithm uses
        // 0..255 channels and a midpoint of 128).
        const midpoint = 128 / 255;
        const msoBrightness = Math.max(-1, Math.min(1, brightness));
        const slope =
          contrast >= 0
            ? 128 / (128 - 127 * Math.min(1, contrast))
            : (128 + 127 * Math.max(-1, contrast)) / 128;
        const intercept = (msoBrightness / 2 - midpoint) * slope + midpoint + msoBrightness / 2;
        prims.push(
          `<feComponentTransfer><feFuncR type="linear" slope="${slope}" intercept="${intercept}"/><feFuncG type="linear" slope="${slope}" intercept="${intercept}"/><feFuncB type="linear" slope="${slope}" intercept="${intercept}"/></feComponentTransfer>`,
        );
      }
      if (grayscale) {
        // Luminance-preserving desaturation matrix.
        prims.push(
          `<feColorMatrix type="matrix" values="0.2126 0.7152 0.0722 0 0  0.2126 0.7152 0.0722 0 0  0.2126 0.7152 0.0722 0 0  0 0 0 1 0"/>`,
        );
      }
      if (duotone && duotone.firstColor && duotone.secondColor) {
        // Duotone mixes the two colors by luminance.
        const [r1, g1, b1] = hexChannels(duotone.firstColor);
        const [r2, g2, b2] = hexChannels(duotone.secondColor);
        prims.push(
          `<feColorMatrix type="matrix" values="0.2126 0.7152 0.0722 0 0  0.2126 0.7152 0.0722 0 0  0.2126 0.7152 0.0722 0 0  0 0 0 1 0"/>`,
          `<feComponentTransfer><feFuncR type="table" tableValues="${r1 / 255} ${r2 / 255}"/><feFuncG type="table" tableValues="${g1 / 255} ${g2 / 255}"/><feFuncB type="table" tableValues="${b1 / 255} ${b2 / 255}"/></feComponentTransfer>`,
        );
      }
      if (biLevel !== null) {
        const t = biLevel / 100;
        // DrawingML's biLevel effect compares the pixel luminance with the
        // threshold, then emits an achromatic black or white pixel.  Reducing
        // each channel independently would leave saturated colours (for
        // example, pure red) partially coloured, which is not the reference desktop app's
        // "Black and White" picture recolour.
        // Always reduce to luminance immediately before biLevel.  A preceding
        // duotone can reintroduce saturated RGB values even when the source
        // also carries grayscl, and biLevel must threshold that resulting
        // luminance rather than each channel independently.
        prims.push(
          `<feColorMatrix type="matrix" values="0.2126 0.7152 0.0722 0 0  0.2126 0.7152 0.0722 0 0  0.2126 0.7152 0.0722 0 0  0 0 0 1 0"/>`,
        );
        // A two-entry discrete transfer changes at 0.5. Shift the luminance
        // by (0.5 - t) first, making that fixed split equivalent to the
        // arbitrary DrawingML threshold t without quantising it to a table.
        const shift = 0.5 - t;
        prims.push(
          `<feComponentTransfer><feFuncR type="linear" slope="1" intercept="${shift}"/><feFuncG type="linear" slope="1" intercept="${shift}"/><feFuncB type="linear" slope="1" intercept="${shift}"/></feComponentTransfer>`,
          '<feComponentTransfer><feFuncR type="discrete" tableValues="0 1"/><feFuncG type="discrete" tableValues="0 1"/><feFuncB type="discrete" tableValues="0 1"/></feComponentTransfer>',
        );
      }
      clipDef += `<defs><filter id="${fid}" color-interpolation-filters="sRGB">${prims.join('')}</filter></defs>`;
      filterAttr = ` filter="url(#${fid})"`;
    }
    const opacityAttr = opacity !== 1 ? ` opacity="${opacity.toFixed(3)}"` : '';
    // Paint the outline outside the image clip: otherwise half its width is
    // cut off at the mask boundary. It shares the image's rotation and flips.
    const border =
      outline.stroke !== 'none' && outline.strokeWidth > 0
        ? `<g${transform}>${customGeometryToSvg(getPresetGeometry(preset, { w: emu(w), h: emu(h) }, getShapeAdjustValues(shape)) ?? getPresetGeometry('rect', { w: emu(w), h: emu(h) }, {})!, x, y, w, h, { ...outline, fill: 'none' })}</g>`
        : '';
    // A picture's own `<p:spPr>` fill (Picture Styles write one) shows
    // wherever the picture is transparent.
    const under =
      outline.fill !== 'none'
        ? `${outline.defs}<g${transform} fill="${outline.fill}"${outline.fillAttrs}>${pictureClipGeometry(shape, preset, x, y, w, h)}</g>`
        : '';
    if (layout?.mode === 'tile') {
      const intrinsic = getShapeImageIntrinsicSize(shape);
      if (intrinsic) {
        const pattern = imageTilePattern(
          dataUrl,
          layout,
          intrinsic,
          x,
          y,
          w,
          h,
          cropL,
          cropT,
          cropR,
          cropB,
        );
        const geometry = pictureClipGeometry(shape, preset, x, y, w, h);
        return `${clipDef}${pattern.defs}${pictureEffects(pres, shape, { x, y, w, h }, `${under}<g${transform} fill="${pattern.fill}"${filterAttr}${opacityAttr}>${geometry}</g>${border}`)}<g${transform}>${textOverlay}</g>`;
      }
    }
    return `${clipDef}${pictureEffects(pres, shape, { x, y, w, h }, `${under}<g${transform}${clipAttr}><image x="${E(imgX)}" y="${E(imgY)}" width="${E(imgW)}" height="${E(imgH)}" href="${dataUrl}" xlink:href="${dataUrl}" preserveAspectRatio="none"${filterAttr}${opacityAttr}/></g>${border}`)}<g${transform}>${textOverlay}</g>`;
  }
  // B14 — external r:link pictures don't ship bytes in the package.
  // Surface the URL in the placeholder so users can see where the
  // picture lives.
  const linkUrl = getShapeImageLinkUrl(shape);
  const label = !bytes
    ? linkUrl
      ? `picture (link: ${linkUrl.length > 48 ? linkUrl.slice(0, 45) + '…' : linkUrl})`
      : 'picture (no bytes)'
    : `picture (${format ?? 'unknown'}${bytes ? `, ${bytes.byteLength} B` : ''})`;
  return `<g data-pptx-fallback="image"${transform}><rect x="${E(x)}" y="${E(y)}" width="${E(w)}" height="${E(h)}" fill="#F3F4F6" stroke="#9CA3AF" stroke-width="${E(9_525)}" stroke-dasharray="${E(50_000)},${E(30_000)}"/>${renderPicturePlaceholderLabel(x, y, w, h, label)}${textOverlay}</g>`;
};

/**
 * Wraps a picture's markup in its 3-D approximation (bevel lighting, then the
 * camera rotation) and its `<a:effectLst>` (shadows, glow, soft edge and the
 * reflection), the same effects a shape gets.
 */
const pictureEffects = (
  pres: PresentationData,
  shape: SlideShapeData,
  box: { x: number; y: number; w: number; h: number },
  markup: string,
): string => {
  const shape3d = getShape3D(shape);
  let defs = '';
  let content = markup;
  // The mirrored copy skips the bevel: lighting filters under the mirror's
  // negative scale paint the whole filter region in Chromium.
  let mirrored = markup;
  const bevel = bevelFilterPrimitives(shape3d);
  if (bevel) {
    const id = mintId();
    defs += `<defs><filter id="${id}" x="-10%" y="-10%" width="120%" height="120%" color-interpolation-filters="sRGB">${bevel}</filter></defs>`;
    content = `<g filter="url(#${id})">${content}</g>`;
  }
  const camera = cameraTransform(
    shape3d,
    (box.x + box.w / 2) / EMU_PER_PX,
    (box.y + box.h / 2) / EMU_PER_PX,
  );
  if (camera) {
    content = `<g transform="${camera}">${content}</g>`;
    mirrored = `<g transform="${camera}">${mirrored}</g>`;
  }
  const reflection = buildReflection(pres, shape, mirrored, box);
  const fx = buildEffectsFilter(pres, shape);
  if (fx) {
    defs += fx.defs;
    content = `<g filter="url(#${fx.id})">${content}</g>`;
  }
  if (reflection) {
    defs += reflection.defs;
    content = reflection.svg + content;
  }
  return defs + content;
};

const imageTilePattern = (
  dataUrl: string,
  layout: Extract<ImageFillLayout, { mode: 'tile' }>,
  intrinsic: { width: number; height: number },
  x: number,
  y: number,
  w: number,
  h: number,
  cropL = 0,
  cropT = 0,
  cropR = 0,
  cropB = 0,
): { defs: string; fill: string } => {
  const sourceW = intrinsic.width * (layout.scaleX ?? 1);
  const sourceH = intrinsic.height * (layout.scaleY ?? 1);
  const tileW = sourceW * (1 - cropL - cropR);
  const tileH = sourceH * (1 - cropT - cropB);
  if (tileW <= 0 || tileH <= 0) return { defs: '', fill: 'none' };
  const alignment = layout.alignment ?? 'tl';
  const horizontal = ['t', 'ctr', 'b'].includes(alignment)
    ? 0.5
    : ['tr', 'r', 'br'].includes(alignment)
      ? 1
      : 0;
  const vertical = ['l', 'ctr', 'r'].includes(alignment)
    ? 0.5
    : ['bl', 'b', 'br'].includes(alignment)
      ? 1
      : 0;
  const tileX = x + (w - tileW) * horizontal + (layout.offsetX ?? 0);
  const tileY = y + (h - tileH) * vertical + (layout.offsetY ?? 0);
  const mirrorX = layout.flip === 'x' || layout.flip === 'xy';
  const mirrorY = layout.flip === 'y' || layout.flip === 'xy';
  const patternId = mintId();
  const images: string[] = [];
  for (let row = 0; row < (mirrorY ? 2 : 1); row++) {
    for (let col = 0; col < (mirrorX ? 2 : 1); col++) {
      const reflection =
        col || row
          ? ` transform="translate(${E(col * 2 * tileW)} ${E(row * 2 * tileH)}) scale(${col ? -1 : 1} ${row ? -1 : 1})"`
          : '';
      images.push(
        `<g${reflection}><svg width="${E(tileW)}" height="${E(tileH)}" overflow="hidden"><image x="${E(-sourceW * cropL)}" y="${E(-sourceH * cropT)}" width="${E(sourceW)}" height="${E(sourceH)}" href="${dataUrl}" xlink:href="${dataUrl}" preserveAspectRatio="none"/></svg></g>`,
      );
    }
  }
  const pattern = `<defs><pattern id="${patternId}" patternUnits="userSpaceOnUse" x="${E(tileX)}" y="${E(tileY)}" width="${E(tileW * (mirrorX ? 2 : 1))}" height="${E(tileH * (mirrorY ? 2 : 1))}">${images.join('')}</pattern></defs>`;

  return { defs: pattern, fill: `url(#${patternId})` };
};

// Picture masks use the same preset geometry as native shapes, in slide
// coordinates, so they transform together with the cropped image.
const pictureClipGeometry = (
  shape: SlideShapeData,
  preset: string,
  x: number,
  y: number,
  w: number,
  h: number,
): string => {
  const geometry =
    preset === 'rect'
      ? null
      : getPresetGeometry(preset, { w: emu(w), h: emu(h) }, getShapeAdjustValues(shape));
  const d = (geometry?.paths ?? [])
    .filter((path) => path.fill !== 'none')
    .map((path) => geometryPathData(path, x, y, w, h))
    .filter((data) => data !== '')
    .join(' ');
  if (d !== '') return `<path d="${d}" clip-rule="evenodd"/>`;
  return `<rect x="${E(x)}" y="${E(y)}" width="${E(w)}" height="${E(h)}"/>`;
};

const renderPicturePlaceholderLabel = (
  x: number,
  y: number,
  w: number,
  h: number,
  text: string,
): string => {
  const cx = x + w / 2;
  const cy = y + h / 2;
  // <title> shows on hover in every SVG viewer — useful when the
  // shape is small enough that the inline <text> gets cropped.
  const title = `<title>${escapeXml(text)}</title>`;
  const label = `<text x="${E(cx)}" y="${E(cy)}" text-anchor="middle" dominant-baseline="middle" font-family="sans-serif" font-weight="600" font-size="${(13 * PX_PER_PT).toFixed(2)}" fill="#374151">${escapeXml(text)}</text>`;
  return `${title}${label}`;
};

const escapeXml = (s: string): string =>
  s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');

// ---------------------------------------------------------------------------
// Color resolution.

const SCHEME_TO_THEME: Record<string, keyof Omit<PresentationTheme, 'name'>> = {
  tx1: 'dark1',
  bg1: 'light1',
  tx2: 'dark2',
  bg2: 'light2',
  dk1: 'dark1',
  lt1: 'light1',
  dk2: 'dark2',
  lt2: 'light2',
  accent1: 'accent1',
  accent2: 'accent2',
  accent3: 'accent3',
  accent4: 'accent4',
  accent5: 'accent5',
  accent6: 'accent6',
  hlink: 'hyperlink',
  folHlink: 'followedHyperlink',
};

// Parse `#RRGGBB` (or bare `RRGGBB`) into 0-255 channels.
const hexChannels = (hex: string): [number, number, number] => {
  const h = hex.startsWith('#') ? hex.slice(1) : hex;
  return [
    Number.parseInt(h.slice(0, 2), 16) || 0,
    Number.parseInt(h.slice(2, 4), 16) || 0,
    Number.parseInt(h.slice(4, 6), 16) || 0,
  ];
};

// Linearly mix two #RRGGBB colors. `t` = weight of `a` in [0,1].
const mixHex = (aHex: string, bHex: string, t: number): string => {
  const aa = aHex.startsWith('#') ? aHex.slice(1) : aHex;
  const bb = bHex.startsWith('#') ? bHex.slice(1) : bHex;
  const part = (h: string, off: number): number => Number.parseInt(h.slice(off, off + 2), 16);
  const r = Math.round(part(aa, 0) * t + part(bb, 0) * (1 - t));
  const g = Math.round(part(aa, 2) * t + part(bb, 2) * (1 - t));
  const b = Math.round(part(aa, 4) * t + part(bb, 4) * (1 - t));
  const h = (n: number): string =>
    Math.max(0, Math.min(255, n)).toString(16).padStart(2, '0').toUpperCase();
  return `#${h(r)}${h(g)}${h(b)}`;
};

const normalizeHex = (s: string): string => {
  if (s.startsWith('#')) return s;
  if (/^[0-9A-Fa-f]{6}$/.test(s)) return `#${s}`;
  if (/^[0-9A-Fa-f]{8}$/.test(s)) return `#${s.slice(2)}`; // alpha-prefixed
  return s;
};

const resolveColor = (
  c: string | null | undefined,
  theme: PresentationTheme | null,
  fallback = '#1F2937',
): string => {
  if (!c) return fallback;
  // Accept either `scheme:tx1` (the form fills + strokes use) or a bare
  // ECMA-376 token (`tx1`, `accent1`, ...) from the run-format cascade.
  let token: string | null = null;
  if (c.startsWith('scheme:')) token = c.slice('scheme:'.length);
  else if (SCHEME_TO_THEME[c]) token = c;
  if (token !== null) {
    if (theme) {
      // Remap the slide token through the effective color map first, then index
      // the theme — so an inverted map (tx1→lt1) paints what the reference desktop app paints.
      const mapped = activeColorMap?.[token] ?? token;
      const key = SCHEME_TO_THEME[mapped] ?? SCHEME_TO_THEME[token];
      if (key) return normalizeHex(theme[key]);
    }
    if (token === 'tx1' || token === 'dk1') return '#000000';
    if (token === 'bg1' || token === 'lt1') return '#FFFFFF';
    if (token === 'tx2' || token === 'dk2') return '#1F2937';
    if (token === 'bg2' || token === 'lt2') return '#E5E7EB';
    return fallback;
  }
  return normalizeHex(c);
};

// ---------------------------------------------------------------------------
// Fill / stroke paint with theme resolution.

// Module-scoped id counter for SVG `<defs>` references (gradients,
// patterns). Each renderSlideSvg call mints fresh ids; collisions
// across slides don't matter because each slide's SVG is a separate
// document. Plain monotonic counter is fine.
let nextDefId = 0;
const mintId = (): string => `pkdef-${(nextDefId++).toString(36)}`;

// Effective color map (`<p:clrMap>` overlaid by `<p:clrMapOvr>`) for the slide
// currently rendering. The reference desktop app remaps the slide tokens (`tx1`, `bg1`, …) to
// theme slots through this map before the theme lookup; an inverted map
// (`bg1="dk1" tx1="lt1"`) is common in Google-Slides / Canva exports and makes
// `tx1` resolve to the light slot. `renderSlideSvg` sets this at the start of
// each (synchronous, single-slide) render and `resolveColor` reads it. Like
// `nextDefId` above, every entry overwrites it, so it needs no reset.
let activeColorMap: Readonly<Record<string, string>> | null = null;

// Default body-text color for the slide currently rendering. The reference desktop app takes
// the fallback text color from the master's `bodyStyle` (e.g. `schemeClr bg1`),
// not from the `tx1` token — and in an inverted color map `tx1` resolves to the
// background slot, which would paint default text the same color as the surface
// (white-on-white, an invisible slide). renderSlideSvg sets this from
// `resolveDeckBodyTextColor`; overwritten on every entry, so no reset needed.
let activeDeckTextColor = '#000000';

// The number a `slidenum` field shows on the slide being rendered: the deck's
// `firstSlideNum` plus the slide's position. Set on every renderSlideSvg entry
// alongside the color map, for the same reason — the text path is several
// calls deep and the slide is not one of its arguments.
let activeSlideNumber = '1';

// `<linearGradient>` definition + `fill="url(#…)"` reference, projected
// from @office-kit/pptx's `{ stops, angleDeg }` shape onto SVG's
// objectBoundingBox unit cube. ECMA-376 measures `angleDeg` clockwise
// from 3 o'clock, which matches the trig below (0° = +x, 90° = +y).
//
// `box` maps the same unit cube onto a user-space rectangle instead of the
// painted element's own bounding box — text runs need this, because each
// glyph line is its own element but the gradient spans the whole text block.
const gradientDef = (
  grad: ReadGradientFill,
  theme: PresentationTheme | null,
  transform = '',
  box?: TextBlockBounds,
): { defs: string; fillAttr: string } => {
  const id = mintId();
  const units = box ? 'userSpaceOnUse' : 'objectBoundingBox';
  if (box) {
    transform = ` gradientTransform="matrix(${[box.w, 0, 0, box.h, box.x, box.y].map((value) => value.toFixed(4)).join(' ')})"`;
  }
  const orderedStops = [...grad.stops].sort((a, b) => a.offset - b.offset);
  const stops = orderedStops
    .map(
      (s) =>
        `<stop offset="${s.offset.toFixed(4)}" stop-color="${s.resolvedColor ?? resolveColor(s.color, theme, '#E5E7EB')}"${s.opacity !== undefined ? ` stop-opacity="${s.opacity}"` : ''}/>`,
    )
    .join('');
  if (grad.path === 'rect') {
    const focus = grad.focus ?? { left: 0.5, top: 0.5, right: 0.5, bottom: 0.5 };
    const tile = grad.tileRect ?? { left: 0, top: 0, right: 0, bottom: 0 };
    const l = tile.left;
    const t = tile.top;
    const r = 1 - tile.right;
    const b = 1 - tile.bottom;
    const fl = focus.left;
    const ft = focus.top;
    const fr = 1 - focus.right;
    const fb = 1 - focus.bottom;
    // Each side interpolates perpendicular to its edge. Together the four
    // trapezoids produce rectangular contours, including the reference desktop app's corner
    // presets whose tiles extend beyond the shape. Inverted imported rectangles
    // keep the radial fallback below.
    if (l <= fl && fl <= fr && fr <= r && t <= ft && ft <= fb && fb <= b && l < r && t < b) {
      const sides = [
        { points: `${l},${t} ${r},${t} ${fr},${ft} ${fl},${ft}`, x1: l, y1: t, x2: l, y2: ft },
        { points: `${r},${t} ${r},${b} ${fr},${fb} ${fr},${ft}`, x1: r, y1: t, x2: fr, y2: t },
        { points: `${r},${b} ${l},${b} ${fl},${fb} ${fr},${fb}`, x1: l, y1: b, x2: l, y2: fb },
        { points: `${l},${b} ${l},${t} ${fl},${ft} ${fl},${fb}`, x1: l, y1: t, x2: fl, y2: t },
      ];
      let gradients = '';
      let polygons = '';
      for (const side of sides) {
        if (side.x1 === side.x2 && side.y1 === side.y2) continue;
        const sideId = mintId();
        gradients += `<linearGradient id="${sideId}" gradientUnits="userSpaceOnUse" x1="${side.x2}" y1="${side.y2}" x2="${side.x1}" y2="${side.y1}">${stops}</linearGradient>`;
        polygons += `<polygon points="${side.points}" fill="url(#${sideId})"/>`;
      }
      const first = orderedStops[0];
      const center =
        first && fr > fl && fb > ft
          ? `<rect x="${fl}" y="${ft}" width="${fr - fl}" height="${fb - ft}" fill="${first.resolvedColor ?? resolveColor(first.color, theme, '#E5E7EB')}"${first.opacity !== undefined ? ` fill-opacity="${first.opacity}"` : ''}/>`
          : '';
      // Antialiasing adjacent transparent polygons separately leaves hairline
      // gaps. Their colors meet continuously, so rasterize only their shared
      // boundaries without antialiasing; the shape's outer clip stays smooth.
      const defs = `<defs>${gradients}<pattern id="${id}" patternUnits="${units}" patternContentUnits="${units}" x="${l}" y="${t}" width="${r - l}" height="${b - t}"${transform.replace('gradientTransform', 'patternTransform')}><g shape-rendering="crispEdges" transform="translate(${-l} ${-t})">${polygons}${center}</g></pattern></defs>`;
      return { defs, fillAttr: `url(#${id})` };
    }
  }
  if (grad.path === 'circle' || grad.path === 'rect' || grad.path === 'shape') {
    // Shape-following paths still use an elliptical approximation.
    const focus = grad.focus ?? { left: 0.5, top: 0.5, right: 0.5, bottom: 0.5 };
    // fillToRect describes insets from each edge, not absolute coordinates.
    // The reference desktop app's bottom-right focus has l=t=1 and r=b=0.
    const cx = (focus.left + 1 - focus.right) / 2;
    const cy = (focus.top + 1 - focus.bottom) / 2;
    // The reference desktop app on Mac places the first stop at the focus, as SVG does.
    const defs = `<defs><radialGradient id="${id}" gradientUnits="${units}"${box ? transform : ''} cx="${cx.toFixed(4)}" cy="${cy.toFixed(4)}" r="${Math.max(0.5, Math.max(cx, cy, 1 - cx, 1 - cy)).toFixed(4)}">${stops}</radialGradient></defs>`;
    return { defs, fillAttr: `url(#${id})` };
  }
  const angleRad = ((grad.angleDeg ?? 0) * Math.PI) / 180;
  const dx = Math.cos(angleRad) / 2;
  const dy = Math.sin(angleRad) / 2;
  const x1 = 0.5 - dx;
  const y1 = 0.5 - dy;
  const x2 = 0.5 + dx;
  const y2 = 0.5 + dy;
  const defs = `<defs><linearGradient id="${id}" gradientUnits="${units}"${transform} x1="${x1.toFixed(4)}" y1="${y1.toFixed(4)}" x2="${x2.toFixed(4)}" y2="${y2.toFixed(4)}">${stops}</linearGradient></defs>`;
  return { defs, fillAttr: `url(#${id})` };
};

const patternDef = (pat: {
  preset: string;
  foreground: string;
  background: string;
}): { defs: string; fillAttr: string } => {
  const id = mintId();
  return {
    defs: `<defs>${presetPatternSvg(id, pat.preset, pat.foreground, pat.background)}</defs>`,
    fillAttr: `url(#${id})`,
  };
};

type ReadTextFill = NonNullable<ReadTextFormat['textFill']>;

// A run's `<a:gradFill>` / `<a:pattFill>` / `<a:blipFill>` / `<a:noFill>` as
// an SVG paint, built by the same helpers that paint shape fills. The text
// engine supplies the laid-out block's bounds (see resolveFillPaints in
// text-layout.ts).
const textFillPaint =
  (fill: ReadTextFill, theme: PresentationTheme | null, solid: string): TextFillPaint =>
  (box) => {
    if (fill.kind === 'none') return { defs: '', fill: 'none' };
    if (fill.kind === 'image') {
      // The reference desktop app stretches a text picture fill over the whole text block,
      // like a gradient. A picture the reader could not reach paints solid.
      if (!fill.bytes) return { defs: '', fill: solid };
      const id = mintId();
      const defs = `<defs><pattern id="${id}" patternUnits="userSpaceOnUse" x="${box.x.toFixed(2)}" y="${box.y.toFixed(2)}" width="${box.w.toFixed(2)}" height="${box.h.toFixed(2)}"><image href="${bytesToDataUrl(fill.bytes)}" width="${box.w.toFixed(2)}" height="${box.h.toFixed(2)}" preserveAspectRatio="none"/></pattern></defs>`;
      return { defs, fill: `url(#${id})` };
    }
    if (fill.kind === 'pattern') {
      const built = patternDef({
        preset: fill.preset,
        foreground: resolveColor(fill.foreground, theme, '#000000'),
        background: resolveColor(fill.background, theme, '#FFFFFF'),
      });
      return { defs: built.defs, fill: built.fillAttr };
    }
    const built = gradientDef(fill, theme, '', box);
    return { defs: built.defs, fill: built.fillAttr };
  };

interface PaintResult {
  fill: string;
  /** Pre-built `fill-opacity` attribute for a translucent solid fill, else ''. */
  fillAttrs: string;
  stroke: string;
  strokeWidth: number;
  /** Extra SVG `<defs>` the caller should emit before the shape. */
  defs: string;
  /** Pre-built stroke style attributes (dasharray, linecap, linejoin, etc.). */
  strokeAttrs: string;
  /** Set when the outline has line ends or is compound: see `strokePathSvg`. */
  line: LineStyle | null;
}

// ECMA-376 `<a:prstDash val="…"/>` → SVG `stroke-dasharray` (in stroke widths).
// The reference desktop app scales the pattern by the line width; the multipliers below were
// reverse-engineered from real PPTX exports so the visual cadence matches.
const DASH_PATTERNS: Record<string, string> = {
  solid: '',
  dot: '1 3',
  dash: '4 3',
  lgDash: '8 3',
  dashDot: '4 3 1 3',
  lgDashDot: '8 3 1 3',
  lgDashDotDot: '8 3 1 3 1 3',
  sysDash: '3 1',
  sysDot: '1 1',
  sysDashDot: '3 1 1 1',
  sysDashDotDot: '3 1 1 1 1 1',
};

// A cap is painted inside its dash: the reference desktop app keeps the cadence
// when the cap changes, so an SVG cap, which adds to both ends, has to be taken
// off the dash and given to the gap.
const lineDash = (dash: string, widthPx: number, cap: string | null): LineDash | null => {
  const pattern = DASH_PATTERNS[dash];
  if (!pattern) return null;
  const capUnits = cap === 'rnd' || cap === 'sq' ? 1 : 0;
  const units = pattern.split(' ').map(Number);
  return {
    array: units
      // Some renderers skip a zero-length dash, and its caps with it.
      .map((n, i) =>
        Math.max(0.01, (n + (i % 2 === 0 ? -capUnits : capUnits)) * widthPx).toFixed(2),
      )
      .join(' '),
    // The first dash starts where the line does, cap included; a dot is centred there.
    offset: (units[0]! > 1 ? (-capUnits / 2) * widthPx : 0).toFixed(2),
  };
};

// `gradientTransform` for a `rotWithShape="0"` gradient painted in the shape's
// object bounding box; '' when the gradient turns with the shape.
const unrotatedGradientTransform = (
  grad: ReadGradientFill,
  shape: SlideShapeData | null,
  bounds: Box,
): string => {
  if (grad.rotateWithShape !== false || !shape || bounds.w <= 0 || bounds.h <= 0) {
    return '';
  }
  // The reference desktop app on Mac anchors a non-rotating gradient to the rotated shape's
  // axis-aligned bounding box. Undo the shape transform in physical space;
  // rotating the unit square alone distorts wide or tall shapes.
  const angle = (getShapeRotation(shape) * Math.PI) / 180;
  const cos = Math.cos(angle);
  const sin = Math.sin(angle);
  const w = bounds.w;
  const h = bounds.h;
  const rotatedW = Math.abs(cos) * w + Math.abs(sin) * h;
  const rotatedH = Math.abs(sin) * w + Math.abs(cos) * h;
  const flip = getShapeFlip(shape);
  const sx = flip?.horizontal ? -1 : 1;
  const sy = flip?.vertical ? -1 : 1;
  const a = (sx * cos * rotatedW) / w;
  const b = (-sy * sin * rotatedW) / h;
  const c = (sx * sin * rotatedH) / w;
  const d = (sy * cos * rotatedH) / h;
  const matrix = [a, b, c, d, (1 - a - c) / 2, (1 - b - d) / 2];
  return ` gradientTransform="matrix(${matrix.map((value) => value.toFixed(6)).join(' ')})"`;
};

const paint = (
  shape: SlideShapeData | null,
  fill: ShapeFill,
  stroke: ShapeStroke,
  theme: PresentationTheme | null,
  isPlaceholder: boolean,
  bounds: Box,
  pres?: PresentationData,
): PaintResult => {
  let fillColor: string;
  let fillAttrs = '';
  let defs = '';
  if (fill.kind === 'solid') {
    // Prefer the transform-aware reader when we have a presentation
    // handle — `<a:lumMod>` / `<a:shade>` / `<a:tint>` etc. on the
    // shape's fill produce the actual painted color, while `fill.color`
    // is only the base value. Falls through to the legacy path when
    // the resolver can't produce a hex (theme missing, etc.).
    let resolved: string | null = null;
    if (shape && pres) resolved = getShapeFillColorResolved(pres, shape);
    fillColor = resolved ?? resolveColor(fill.color, theme, '#E5E7EB');
    // `<a:alpha>` lives beside the color, not in it — a 27% "veil" over
    // layout artwork must not paint as an opaque block.
    const opacity = shape ? getShapeFillOpacity(shape, pres) : null;
    if (opacity !== null && opacity < 1) fillAttrs = ` fill-opacity="${opacity.toFixed(3)}"`;
  } else if (fill.kind === 'none') {
    fillColor = 'none';
  } else if (fill.kind === 'gradient') {
    // Resolve the gradient through the shape → layout → master
    // placeholder cascade so inherited gradFills paint a real
    // `<linearGradient>` / `<radialGradient>`, not a placeholder color.
    const grad = shape
      ? pres
        ? getShapeGradientFillEffective(pres, shape)
        : getShapeGradientFill(shape)
      : null;
    if (grad) {
      const transform = unrotatedGradientTransform(grad, shape, bounds);
      const built = gradientDef(grad, theme, transform);
      defs = built.defs;
      fillColor = built.fillAttr;
    } else {
      // The fill reads as a gradient but no `<a:gradFill>` is reachable
      // (for example, an unresolved placeholder style reference). Fall back
      // to the resolved solid color
      // when the shape carries one, else transparent — never a spurious
      // tint that masks real content.
      fillColor = (shape && pres ? getShapeFillColorResolved(pres, shape) : null) ?? 'none';
    }
  } else if (fill.kind === 'pattern') {
    const pat = shape && pres ? getShapePatternFill(pres, shape) : null;
    if (pat) {
      const built = patternDef(pat);
      defs = built.defs;
      fillColor = built.fillAttr;
    } else {
      fillColor = '#BFDBFE';
    }
  } else if (fill.kind === 'image') {
    // `renderPicture` draws it. Nothing may show where the picture does not reach.
    fillColor = 'none';
  } else {
    // Unresolved fills remain transparent, matching the reference desktop app and LibreOffice
    // rendering of unstyled text boxes, content placeholders, and bare autoshapes
    // (verified against ground truth), and never paints a spurious grey box
    // over real content. (`isPlaceholder` no longer changes the fill: a
    // no-type `<p:ph>` reads as phType null, so keying on it mislabelled
    // content placeholders as non-placeholders anyway.)
    void isPlaceholder;
    fillColor = 'none';
  }

  let strokeColor = 'none';
  let strokeWidth = 0;
  const strokeAttrParts: string[] = [];
  let line: LineStyle | null = null;
  // Arrowheads are solid; a gradient line's ends take its end stops' colors.
  let headColor = strokeColor;
  let tailColor = strokeColor;
  if (stroke.kind === 'solid') {
    let resolved: string | null = null;
    if (shape && pres) resolved = getShapeStrokeColorResolved(pres, shape);
    strokeColor = resolved ?? resolveColor(stroke.color, theme, '#9CA3AF');
    headColor = strokeColor;
    tailColor = strokeColor;
  } else if (stroke.kind === 'gradient') {
    const grad = shape ? getShapeStrokeGradient(shape, pres) : null;
    if (grad) {
      const stopColor = (stop: ReadGradientFill['stops'][number] | undefined): string =>
        stop ? (stop.resolvedColor ?? resolveColor(stop.color, theme, '#9CA3AF')) : '#9CA3AF';
      const ordered = [...grad.stops].sort((a, b) => a.offset - b.offset);
      headColor = stopColor(ordered[0]);
      tailColor = stopColor(ordered[ordered.length - 1]);
      const widthEmu = stroke.widthEmu ?? 9_525;
      // A straight connector has a zero-width or zero-height bounding box,
      // which an objectBoundingBox paint server cannot span (SVG then drops
      // the stroke), so such lines paint against a box one line wide.
      const built =
        bounds.w > 0 && bounds.h > 0
          ? gradientDef(grad, theme, unrotatedGradientTransform(grad, shape, bounds))
          : gradientDef(grad, theme, '', {
              x: (bounds.w > 0 ? bounds.x : bounds.x - widthEmu / 2) / EMU_PER_PX,
              y: (bounds.h > 0 ? bounds.y : bounds.y - widthEmu / 2) / EMU_PER_PX,
              w: Math.max(bounds.w, widthEmu) / EMU_PER_PX,
              h: Math.max(bounds.h, widthEmu) / EMU_PER_PX,
            });
      defs += built.defs;
      strokeColor = built.fillAttr;
    }
  }
  if (strokeColor !== 'none' && (stroke.kind === 'solid' || stroke.kind === 'gradient')) {
    strokeWidth = stroke.widthEmu ?? 9_525; // 1pt
    if (shape) {
      const opacity = getShapeStrokeOpacity(shape, pres);
      if (opacity !== null && opacity < 1) {
        strokeAttrParts.push(`stroke-opacity="${opacity.toFixed(3)}"`);
      }
      const cap = getShapeStrokeCap(shape, pres);
      const dash = getShapeStrokeDash(shape, pres);
      const dashes = dash ? lineDash(dash, strokeWidth / EMU_PER_PX, cap) : null;
      if (dashes) {
        strokeAttrParts.push(`stroke-dasharray="${dashes.array}"`);
        if (Number(dashes.offset) !== 0)
          strokeAttrParts.push(`stroke-dashoffset="${dashes.offset}"`);
      }
      if (cap === 'rnd') strokeAttrParts.push('stroke-linecap="round"');
      else if (cap === 'sq') strokeAttrParts.push('stroke-linecap="square"');
      const join = getShapeStrokeJoin(shape, pres);
      if (join === 'bevel') strokeAttrParts.push('stroke-linejoin="bevel"');
      else if (join === 'miter')
        strokeAttrParts.push('stroke-linejoin="miter" stroke-miterlimit="8"');
      // Corners are round unless the line says otherwise; SVG's default is a miter.
      else strokeAttrParts.push('stroke-linejoin="round"');
      const end = (which: 'head' | 'tail', color: string): LineEnd | null => {
        const arrow = getShapeStrokeArrow(shape, which, pres);
        if (arrow === null || arrow.type === 'none') return null;
        return {
          type: arrow.type,
          width: arrow.width ?? 'med',
          length: arrow.length ?? 'med',
          color,
        };
      };
      const style: LineStyle = {
        stroke: strokeColor,
        widthPx: strokeWidth / EMU_PER_PX,
        attrs: strokeAttrParts.join(' '),
        cap: cap ?? 'flat',
        dash: dashes,
        opacity: opacity ?? 1,
        compound: getShapeStrokeCompound(shape, pres),
        head: end('head', headColor),
        tail: end('tail', tailColor),
      };
      if (needsLinePath(style)) line = style;
    }
  }
  return {
    fill: fillColor,
    fillAttrs,
    stroke: strokeColor,
    strokeWidth,
    defs,
    strokeAttrs: strokeAttrParts.join(' '),
    line,
  };
};

// ---------------------------------------------------------------------------
// Text body rendering via foreignObject + XHTML.

const ALIGNMENT_TO_CSS: Record<string, string> = {
  left: 'left',
  center: 'center',
  right: 'right',
  justify: 'justify',
  distribute: 'justify',
};

const ANCHOR_TO_CSS: Record<string, string> = {
  top: 'flex-start',
  center: 'center',
  bottom: 'flex-end',
};

// The reference desktop app's stock master defaults per placeholder type. Used when
// the run has no `<a:rPr sz=…>` of its own — @office-kit/pptx doesn't walk
// the lstStyle cascade to find the resolved size, so we mirror the
// well-known master defaults here.
const placeholderDefaultPt = (phType: string | null): number => {
  if (phType === 'title' || phType === 'ctrTitle') return DEFAULT_TITLE_PT; // 44pt
  if (phType === 'subTitle') return 32;
  if (phType === 'ftr' || phType === 'dt' || phType === 'sldNum') return 12;
  return DEFAULT_BODY_PT; // 18pt
};

// `text-shadow` takes one color per layer and no separate opacity, so an
// effect's `<a:alpha>` has to travel inside the color.
const cssColorWithOpacity = (hex: string, opacity: number | undefined): string => {
  if (opacity === undefined || opacity >= 1) return hex;
  const match = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(hex);
  if (!match) return hex;
  const [r, g, b] = [match[1]!, match[2]!, match[3]!].map((part) => Number.parseInt(part, 16));
  return `rgba(${r},${g},${b},${Math.max(0, opacity).toFixed(3)})`;
};

// `effectivePt` is the post-autofit font size in points. Callers pass
// `format.size` (the authored size, if any) scaled by the body's
// autofit factor, or the placeholder default scaled the same way.
const renderRun = (
  text: string,
  format: ReadTextFormat | null,
  theme: PresentationTheme | null,
  effectivePt: number,
  defaultColor: string,
  /* unused but kept for forward compatibility */ _wasDefault = false,
  suppressLineHeight = false,
  lineHeightOverride: string | undefined = undefined,
): string => {
  if (text === '') return '';
  void _wasDefault;
  // A gradient or pattern fill has no HTML spelling that spans the whole text
  // block, so the sibling SVG fill layer draws these glyphs — outline, shadow,
  // glow and decorations included, so nothing sits misaligned beside them.
  // The HTML glyphs stay for layout, selection and the caret.
  if (format?.textFill || format?.outline?.fill) {
    const {
      textFill: _fill,
      outline: _outline,
      shadow: _shadow,
      glow: _glow,
      underline: _underline,
      strike: _strike,
      ...layout
    } = format;
    return renderRun(
      text,
      { ...layout, color: 'transparent' },
      theme,
      effectivePt,
      defaultColor,
      _wasDefault,
      suppressLineHeight,
      lineHeightOverride,
    );
  }
  const styles: string[] = [];
  styles.push(`font-size:${(effectivePt * PX_PER_PT).toFixed(2)}px`);
  styles.push(
    suppressLineHeight
      ? 'line-height:0;vertical-align:top'
      : lineHeightOverride !== undefined
        ? `line-height:${lineHeightOverride}`
        : `line-height:${LINE_HEIGHT}`,
  );
  const family = runFontFamily(format);
  if (family !== null) styles.push(`font-family:${escapeXml(family)}`);
  if (format?.bold) styles.push('font-weight:700');
  if (format?.italic) styles.push('font-style:italic');
  const underline = format?.underline;
  const strike = format?.strike;
  const hasUnderline = underline !== undefined && underline !== false && underline !== 'none';
  const hasStrike = strike !== undefined && strike !== false && strike !== 'noStrike';
  // Keep strike on the outer span so underline patterns never alter its style.
  if (hasStrike)
    styles.push(`text-decoration:line-through${strike === 'dblStrike' ? ' double' : ''}`);
  const underlineCss = hasUnderline
    ? textUnderlineStyle(
        underline,
        resolveColor(format?.underlineColor ?? format?.color, theme, defaultColor),
        format?.underlineColor !== undefined && format.underlineColor !== null,
      )
    : '';
  if (format?.color !== undefined && format.color !== null) {
    styles.push(`color:${resolveColor(format.color, theme, '#000000')}`);
  }
  // S3 — additional rPr attributes that change how the glyphs lay out.
  if (format?.spc !== undefined && format.spc !== 0) {
    // ECMA-376 `spc` is in 1/100 pt; convert to CSS px at the run's size.
    const trackingPx = (format.spc / 100) * PX_PER_PT;
    styles.push(`letter-spacing:${trackingPx.toFixed(3)}px`);
  }
  if (format?.baseline !== undefined && format.baseline !== 0) {
    // The offset uses the authored size, before the preview's script-size
    // approximation. Using em here would instead shrink the parent's font.
    styles.push(`vertical-align:${(format.baseline * effectivePt * PX_PER_PT).toFixed(2)}px`);
    styles.push(`font-size:${(effectivePt * PX_PER_PT * 0.65).toFixed(2)}px`);
  }
  if (format?.cap === 'all') styles.push('text-transform:uppercase');
  if (format?.kern !== undefined)
    styles.push(
      `font-kerning:${format.kern > 0 && effectivePt >= format.kern / 100 ? 'normal' : 'none'}`,
    );
  if (format?.highlight !== undefined && format.highlight !== null) {
    styles.push(`background-color:${resolveColor(format.highlight, theme, '#FFFF00')}`);
  }
  // Character-level `<a:ln>` and `<a:effectLst>`. The outline is drawn behind
  // the glyph fill, the way the reference desktop app draws it — `paint-order` is the SVG
  // spelling and `-webkit-text-stroke` the HTML one, and only the latter has
  // any effect inside a `<foreignObject>`.
  const outline = format?.outline;
  if (outline && outline.color) {
    const widthPx = (outline.widthEmu ?? 9525) / EMU_PER_PX;
    styles.push(
      `-webkit-text-stroke:${widthPx.toFixed(2)}px ${resolveColor(outline.color, theme, '#000000')}`,
    );
    styles.push('paint-order:stroke fill');
  }
  const textShadows: string[] = [];
  const glow = format?.glow;
  if (glow?.color) {
    const radiusPx = (glow.radiusEmu ?? 63500) / EMU_PER_PX;
    const color = cssColorWithOpacity(resolveColor(glow.color, theme, '#FFFF00'), glow.opacity);
    textShadows.push(`0 0 ${radiusPx.toFixed(2)}px ${color}`);
  }
  const shadow = format?.shadow;
  if (shadow) {
    const distancePx = (shadow.offsetEmu ?? 38100) / EMU_PER_PX;
    const radians = ((shadow.angleDeg ?? 45) * Math.PI) / 180;
    const blurPx = (shadow.blurEmu ?? 50800) / EMU_PER_PX;
    const color = cssColorWithOpacity(
      resolveColor(shadow.color ?? '#000000', theme, '#000000'),
      shadow.opacity,
    );
    textShadows.push(
      `${(Math.cos(radians) * distancePx).toFixed(2)}px ${(Math.sin(radians) * distancePx).toFixed(2)}px ${blurPx.toFixed(2)}px ${color}`,
    );
  }
  if (textShadows.length) styles.push(`text-shadow:${textShadows.join(',')}`);
  // Explicit `\n` in the run text comes from <a:br> line breaks; project
  // each to an HTML <br/> so the foreignObject's CSS layout honours it.
  // Everything else is escaped as XML text.
  const escapeText =
    format?.cap === 'small'
      ? (part: string) =>
          part
            .split(/(\p{Ll}+)/u)
            .map((letters, i) =>
              i % 2 === 0
                ? escapeXml(letters)
                : `<span style="font-size:${SMALL_CAPS_LOWERCASE_RATIO}em;text-transform:uppercase">${escapeXml(letters)}</span>`,
            )
            .join('')
      : escapeXml;
  const html = text.split('\n').map(escapeText).join('<br/>');
  const content = !hasUnderline
    ? html
    : underline === 'words'
      ? text
          .split(/(\s+)/u)
          .map((part) =>
            /^\s+$/u.test(part)
              ? escapeXml(part).replaceAll('\n', '<br/>')
              : part === ''
                ? ''
                : `<span style="${underlineCss}">${escapeXml(part)}</span>`,
          )
          .join('')
      : `<span style="${underlineCss}">${html}</span>`;
  return `<span style="${styles.join(';')}">${content}</span>`;
};

// The reference desktop app sets single-spaced lines 1.2 font sizes apart
// whatever the face, and scales `<a:spcPct>` from there.
const LINE_HEIGHT = SINGLE_LINE_HEIGHT;

// DrawingML has no setting for space between CJK and Latin text (`a:pPr` only
// has eaLnBrk / latinLnBrk / hangingPunct, which govern line breaking), and the
// reference desktop app inserts none. CSS `text-autospace` may default to
// adding it, which would widen browser-laid text past what the SVG layout and
// auditTextLayout measure.
// Nor does it close up the space around full-width punctuation, which a browser
// may do by default.
const NO_AUTOSPACE = 'text-autospace:no-autospace;text-spacing-trim:space-all;';

const cssLineHeight = (lines: number): string => String(Number((LINE_HEIGHT * lines).toFixed(4)));

// `<a:normAutofit/>` shrink-to-fit search bounds. The reference desktop app reduces the font
// in discrete steps until the body fits its box; we sweep from 1.0 down to the
// floor in fixed decrements. The floor stops a pathologically small box from
// collapsing text to an unreadable size (the reference desktop app clamps similarly).
const AUTOFIT_FLOOR = 0.25;
const AUTOFIT_STEP = 0.05;

const decimalSeparatorField = (lang: string | null | undefined): { decimalSeparator?: string } => {
  const separator = decimalSeparatorOf(lang);
  return separator === '.' ? {} : { decimalSeparator: separator };
};

type RunData = {
  text: string;
  fmt: ReadTextFormat | null;
  sizePt: number;
  /** An equation, drawn as one inline box; `text` is then its plain run text. */
  math?: { readonly display: boolean; readonly nodes: MathNodes };
  /** Omitted for `.`, the separator of runs without a language. */
  decimalSeparator?: string;
  href?: string;
  hrefTip?: string;
};
interface ParaData {
  readonly emptySizePt?: number;
  readonly latinLineBreak?: boolean | undefined;
  readonly tabStops?: ReturnType<typeof getParagraphPropertiesEffective>['tabStops'];
  readonly defaultTabSizeEmu?: number | undefined;
  readonly align: string;
  readonly level: number;
  readonly bulletStyle: ReturnType<typeof getParagraphBullet>;
  readonly bulletDetail: ParagraphBulletDetail;
  readonly bulletIsPicture: boolean;
  // Data URL for a picture bullet (`<a:buBlip>`) whose bytes resolved,
  // else null — null falls back to the "■" glyph.
  readonly bulletImageHref: string | null;
  readonly runs: RunData[];
  readonly lineSpacing: ReturnType<typeof getParagraphLineSpacing>;
  readonly spcBefPts: number | null;
  readonly spcAftPts: number | null;
  readonly indent: ReturnType<typeof getParagraphIndent>;
}

const underlineStyleOf = (fmt: ReadTextFormat | null): PieceInput['underline'] => {
  const u = fmt?.underline;
  if (u === undefined || u === false || u === 'none') return 'none';
  switch (u) {
    case 'words':
    case 'sng':
    case 'dbl':
    case 'heavy':
    case 'dotted':
    case 'dottedHeavy':
    case 'dash':
    case 'dashHeavy':
    case 'dashLong':
    case 'dashLongHeavy':
    case 'dotDash':
    case 'dotDashHeavy':
    case 'dotDotDash':
    case 'dotDotDashHeavy':
    case 'wavy':
    case 'wavyHeavy':
    case 'wavyDbl':
      return u;
    default:
      return 'sng';
  }
};
const strikeStyleOf = (fmt: ReadTextFormat | null): PieceInput['strike'] => {
  const s = fmt?.strike;
  if (s === 'dblStrike') return 'double';
  return s !== undefined && s !== false && s !== 'noStrike';
};

export interface SvgTextArgs {
  readonly pres: PresentationData;
  readonly shape: SlideShapeData;
  readonly theme: PresentationTheme | null;
  readonly paraData: readonly ParaData[];
  readonly numberLabels: ReadonlyArray<string | null>;
  readonly autoFitScale: number;
  readonly lineHeightScale: number;
  readonly defaultPt: number;
  readonly themeFace: string | null;
  readonly defaultColor: string;
  readonly anchor: 'top' | 'center' | 'bottom';
  readonly anchorCentered?: boolean;
  readonly wrap: boolean;
  readonly innerX: number;
  readonly innerY: number;
  readonly innerW: number;
  readonly innerH: number;
  readonly measure: TextMeasurer;
  readonly vert: VerticalLayout;
  readonly columns: ColumnLayout | null;
  readonly effectsOnly?: boolean;
  readonly effectKind?: TextEffectKind;
  /** The text body's bevel, shaded over every run's glyphs. */
  readonly bevel?: TextBevelInput | null;
  /** Maps an authored font name onto the family the measurer keys off.
   *  Unset means `substituteFamily`, whose output must match the bundled
   *  TTFs' internal names for resvg; svg-mode renders pass the host's
   *  `RenderSlideOptions.resolveFamily` when it has one. The audit path
   *  passes the authored name through so a fontkit measurer with
   *  user-registered fonts can resolve it before falling back to the
   *  substitution map. */
  readonly resolveFamily?: (family: string | null) => string;
  /** `resolveFamily` returns a CSS font-family list rather than one name, so
   *  it is written as is instead of being quoted as a single family. */
  readonly familyIsCssList?: boolean;
  /** `RenderSlideOptions.eastAsianFamily`; unset keeps East Asian text in
   *  the run's family. */
  readonly eastAsianFamily?: string;
}

// Runs whose glyphs the SVG fill layer paints — a non-solid fill or a
// gradient outline, which HTML text cannot draw; a hyperlink's theme color
// replaces the run's own fill.
const hasPaintedTextFill = (run: RunData): boolean =>
  !!(run.fmt?.textFill || run.fmt?.outline?.fill) && !run.href;

const alignOf = (a: string): ParaInput['align'] =>
  a === 'center' || a === 'right' || a === 'justify' ? a : 'left';

// Map the OOXML `vert` token onto the engine's layout modes, mirroring the
// foreignObject path's writing-mode grouping so server == browser: the
// `vertical-rl` family (columns right-to-left) rotates 90° clockwise, the
// `vertical-lr` family (columns left-to-right) rotates 270°. `wordArtVert`
// (ST_TextVerticalType, §21.1.2.1.1) means "one letter on top of another" —
// glyphs stay UPRIGHT and stack, not rotated — matching the browser path's
// `text-orientation:upright` and the reference desktop app and LibreOffice.
//
// KNOWN DIVERGENCE (overflow only): when an upright run is taller than its box,
// the browser path wraps the overflow into a second column (CSS writing-mode),
// while the SVG path stacks it as one column that clips at the box edge. Both
// agree for text that fits; they differ only past the box, where the deck is
// already out of spec. Faithful multi-column upright wrapping in the SVG engine
// is disproportionate to that edge case, so we accept the clip.
export const verticalLayoutOf = (
  vert: ReturnType<typeof getShapeTextDirection>,
): VerticalLayout => {
  switch (vert) {
    case 'vert':
    case 'eaVert':
      return 'cw90';
    case 'wordArtVert':
    case 'wordArtVertRtl':
      return 'upright';
    case 'vert270':
    case 'mongolianVert':
      return 'cw270';
    case null:
      return 'none';
  }
};

const isSmallCapsLowercase = (grapheme: string): boolean =>
  grapheme.toLowerCase() === grapheme && grapheme.toUpperCase() !== grapheme;

// DrawingML's small-caps flag changes the presentation of lowercase source
// letters, while authored capitals retain the run's size. Keep those source
// categories in separate pieces so the SVG layout engine can measure and paint
// them independently without changing the paragraph's authored line metrics.
const smallCapsParts = (
  text: string,
  base: Omit<PieceInput, 'text' | 'isBreak'>,
): Array<Omit<PieceInput, 'isBreak'>> => {
  const parts: Array<Omit<PieceInput, 'isBreak'>> = [];
  let current = '';
  let currentSmall = false;
  const flush = (): void => {
    if (current === '') return;
    parts.push({
      ...base,
      text: current,
      ...(currentSmall ? { smallCaps: true } : {}),
    });
    current = '';
  };

  for (const grapheme of graphemesOf(text)) {
    const small = isSmallCapsLowercase(grapheme);
    if (current !== '' && small !== currentSmall) flush();
    currentSmall = small;
    current += grapheme.toUpperCase();
  }
  flush();
  return parts;
};

// The face a piece or bullet is measured and written with.
const faceOf = (
  a: SvgTextArgs,
  font: string | null,
): { readonly family: string; readonly cssFamily?: string } => {
  const family = (a.resolveFamily ?? substituteFamily)(font);
  return a.familyIsCssList ? { family } : { family, cssFamily: cssFamilyName(family) };
};

// Presentation apps draw a run's East Asian characters with its East Asian
// font, so they become their own pieces in `eastAsianFamily`.
const eastAsianParts = <P extends { readonly text: string }>(
  piece: P,
  family: string | undefined,
): P[] => {
  if (family === undefined || !EAST_ASIAN_CHAR.test(piece.text)) return [piece];
  const face = { family, cssFamily: cssFamilyName(family) };
  const parts: P[] = [];
  let current = '';
  let currentEastAsian = false;
  const flush = (): void => {
    if (current === '') return;
    parts.push(
      currentEastAsian ? { ...piece, ...face, text: current } : { ...piece, text: current },
    );
    current = '';
  };
  for (const ch of piece.text) {
    const eastAsian = EAST_ASIAN_CHAR.test(ch);
    if (eastAsian !== currentEastAsian) flush();
    currentEastAsian = eastAsian;
    current += ch;
  }
  flush();
  return parts;
};

// Build the px-native engine input from the resolved paraData (at a.autoFitScale).
export const buildSvgTextInput = (a: SvgTextArgs): TextBodyInput => {
  const scale = a.autoFitScale;
  const paragraphs: ParaInput[] = a.paraData.map((para, pi): ParaInput => {
    const pieces: PieceInput[] = [];
    for (const run of para.runs) {
      // <a:br> marker.
      if (run.text === '\n') {
        pieces.push({
          ...breakPiece(),
          ...faceOf(a, run.fmt?.font ?? a.themeFace),
          sizePx: run.sizePt * scale * PX_PER_PT,
          bold: run.fmt?.bold ?? false,
          italic: run.fmt?.italic ?? false,
        });
        continue;
      }
      if (run.math) {
        pieces.push(mathPiece(a, run, run.math));
        continue;
      }
      let fmt = run.fmt;
      if (run.href) {
        const hlinkColor = a.theme ? normalizeHex(a.theme.hyperlink) : '#0563C1';
        fmt = {
          ...fmt,
          // The reference desktop app and LibreOffice override a hyperlink run's direct
          // solidFill with the theme hlink color — the explicit run color
          // does NOT win for a link run, so the theme color is unconditional.
          color: hlinkColor,
          underline: fmt?.underline ?? true,
        };
      }
      const face = faceOf(a, fmt?.font ?? a.themeFace);
      const sizePx = run.sizePt * scale * PX_PER_PT;
      const fillHex =
        fmt?.color !== undefined && fmt.color !== null
          ? resolveColor(fmt.color, a.theme, '#000000')
          : a.defaultColor;
      const baseline = fmt?.baseline ?? 0;
      const letterSpacingPx =
        fmt?.spc !== undefined && fmt.spc !== 0 ? (fmt.spc / 100) * PX_PER_PT : 0;
      // OOXML's kern is a 1/100-point size threshold. An omitted threshold
      // keeps the renderer's existing font-kerning default; zero explicitly
      // disables kerning.
      const kerning =
        fmt?.kern === undefined ? true : fmt.kern > 0 && sizePx / PX_PER_PT >= fmt.kern / 100;
      const cap = fmt?.cap;
      const caps = cap === 'all' || cap === 'small';
      const base: Omit<PieceInput, 'text' | 'isBreak'> = {
        ...face,
        sizePx,
        bold: fmt?.bold ?? false,
        italic: fmt?.italic ?? false,
        letterSpacingPx,
        kerning,
        fillHex,
        // A hyperlink's theme color replaces the run's own fill (see above).
        // A gradient outline also needs the SVG glyph layer, so its run's
        // solid fill travels there as a paint too.
        ...(hasPaintedTextFill(run)
          ? {
              fillPaint: fmt?.textFill
                ? textFillPaint(fmt.textFill, a.theme, fillHex)
                : () => ({ defs: '', fill: fillHex }),
            }
          : {}),
        ...(fmt?.underlineColor !== undefined && fmt.underlineColor !== null
          ? { underlineHex: resolveColor(fmt.underlineColor, a.theme, fillHex) }
          : {}),
        underline: underlineStyleOf(fmt),
        strike: strikeStyleOf(fmt),
        ...(fmt?.highlight
          ? { highlightHex: resolveColor(fmt.highlight, a.theme, '#FFFF00') }
          : {}),
        ...(fmt?.outline?.color
          ? {
              outlineHex: resolveColor(fmt.outline.color, a.theme, '#000000'),
              outlineWidthPx: (fmt.outline.widthEmu ?? 9525) / EMU_PER_PX,
            }
          : {}),
        ...(fmt?.outline?.fill && !run.href
          ? (() => {
              const fill = fmt.outline.fill;
              const first = fill.stops[0];
              return {
                outlineHex: first
                  ? (first.resolvedColor ?? resolveColor(first.color, a.theme, '#000000'))
                  : '#000000',
                outlinePaint: (box: TextBlockBounds) => {
                  const built = gradientDef(fill, a.theme, '', box);
                  return { defs: built.defs, fill: built.fillAttr };
                },
                outlineWidthPx: (fmt.outline.widthEmu ?? 9525) / EMU_PER_PX,
              };
            })()
          : {}),
        ...(fmt?.shadow
          ? {
              shadow: {
                ...fmt.shadow,
                ...(fmt.shadow.color
                  ? { color: resolveColor(fmt.shadow.color, a.theme, '#000000') }
                  : {}),
              },
            }
          : {}),
        ...(fmt?.glow
          ? {
              glow: {
                ...fmt.glow,
                color: resolveColor(fmt.glow.color, a.theme, '#FFFF00'),
              },
            }
          : {}),
        baseline,
        ...(fmt?.reflection
          ? {
              reflection: fmt.reflection,
            }
          : {}),
        ...(fmt?.innerShadow
          ? {
              innerShadow: {
                ...fmt.innerShadow,
                ...(fmt.innerShadow.color
                  ? { color: resolveColor(fmt.innerShadow.color, a.theme, '#000000') }
                  : {}),
              },
            }
          : {}),
        ...(a.bevel ? { bevel: a.bevel } : {}),
        href: run.href ?? null,
        ...(run.hrefTip !== undefined ? { hrefTip: run.hrefTip } : {}),
        ...(run.decimalSeparator !== undefined ? { decimalSeparator: run.decimalSeparator } : {}),
      };
      // A run's text can carry embedded '\n' only via <a:br>, already split
      // out above; still split defensively so any stray newline becomes a break.
      const segs = run.text.split('\n');
      segs.forEach((seg, i) => {
        const segText = caps ? seg.toUpperCase() : seg;
        const segPieces = (
          cap === 'small' ? smallCapsParts(seg, base) : [{ ...base, text: segText }]
        ).flatMap((piece) => eastAsianParts(piece, a.eastAsianFamily));
        if (a.vert === 'upright') {
          // wordArtVert stacks one grapheme per line (spaces become blank
          // rows). Reuse the calibrated horizontal engine with a break before
          // every glyph rather than rotating the run. The break goes BEFORE each
          // glyph (skipped only at the very start or right after an existing
          // break) so adjacent runs stack too — a trailing per-glyph break would
          // leave the last glyph of run N sharing a row with the first of run
          // N+1, diverging from the browser's text-orientation:upright path.
          for (const segPiece of segPieces) {
            for (const g of graphemesOf(segPiece.text)) {
              const last = pieces[pieces.length - 1];
              if (last !== undefined && !last.isBreak) pieces.push(breakPiece());
              pieces.push({ ...segPiece, text: g, isBreak: false });
            }
          }
        } else {
          for (const segPiece of segPieces) {
            pieces.push({ ...segPiece, isBreak: false });
          }
        }
        if (i < segs.length - 1) pieces.push(breakPiece());
      });
    }

    const marLpx =
      para.indent.leftEmu !== null
        ? (para.indent.leftEmu / EMU_PER_PX) * scale
        : para.level > 0
          ? para.level * 24 * PX_PER_PT * scale
          : 0;
    const marRpx = para.indent.rightEmu !== null ? (para.indent.rightEmu / EMU_PER_PX) * scale : 0;
    const firstIndentPx =
      para.indent.firstLineEmu !== null ? (para.indent.firstLineEmu / EMU_PER_PX) * scale : 0;
    const spcBefPx =
      para.spcBefPts !== null && para.spcBefPts > 0 ? para.spcBefPts * PX_PER_PT * scale : 0;
    const spcAftPx =
      para.spcAftPts !== null && para.spcAftPts > 0 ? para.spcAftPts * PX_PER_PT * scale : 0;
    const lineSpacing: ParaInput['lineSpacing'] =
      para.lineSpacing?.kind === 'pct'
        ? { kind: 'pct', value: para.lineSpacing.value }
        : para.lineSpacing?.kind === 'pts'
          ? { kind: 'pts', px: para.lineSpacing.value * PX_PER_PT * scale }
          : null;

    return {
      latinLineBreak: para.latinLineBreak,
      align: alignOf(para.align),
      tabStops: (para.tabStops ?? []).map((stop) => ({
        positionPx: (stop.positionEmu / EMU_PER_PX) * scale,
        alignment: stop.alignment,
      })),
      defaultTabSizePx: ((para.defaultTabSizeEmu ?? 914400) / EMU_PER_PX) * scale,
      marLpx,
      marRpx,
      firstIndentPx,
      spcBefPx,
      spcAftPx,
      lineSpacing,
      lineAdvanceScale: a.lineHeightScale,
      bullet: buildBullet(a, para, pi),
      pieces,
      fallbackSizePx: (para.emptySizePt ?? a.defaultPt) * scale * PX_PER_PT,
    };
  });

  const input: TextBodyInput = {
    boxXpx: a.innerX / EMU_PER_PX,
    boxYpx: a.innerY / EMU_PER_PX,
    boxWpx: a.innerW / EMU_PER_PX,
    boxHpx: a.innerH / EMU_PER_PX,
    anchor: a.anchor,
    anchorCentered: a.anchorCentered ?? false,
    wrap: a.wrap,
    paragraphs,
    vert: a.vert,
    columns: a.columns,
    ...(a.effectsOnly ? { effectsOnly: true } : {}),
    ...(a.effectKind ? { effectKind: a.effectKind } : {}),
  };
  return input;
};

const buildAndLayoutSvgText = (a: SvgTextArgs): string =>
  layoutTextSvg(buildSvgTextInput(a), a.measure);

// The desktop app sets equations in Cambria Math whatever the paragraph's font.
const MATH_FONT = 'Cambria Math';
// U+FFFC OBJECT REPLACEMENT CHARACTER: the text an inline equation stands in
// for when the engine and audit read a line's characters.
const INLINE_OBJECT = '\uFFFC';

const mathPiece = (
  a: SvgTextArgs,
  run: RunData,
  math: NonNullable<RunData['math']>,
): PieceInput => {
  const scale = a.autoFitScale;
  const sizePx = run.sizePt * scale * PX_PER_PT;
  const fillHex =
    run.fmt?.color !== undefined && run.fmt.color !== null
      ? resolveColor(run.fmt.color, a.theme, '#000000')
      : a.defaultColor;
  const face = faceOf(a, MATH_FONT);
  const box = layoutMath(
    math.nodes,
    math.display,
    {
      ...face,
      sizePx,
      fillHex,
      runStyle: (format) => ({
        ...(format.size !== undefined ? { sizePx: format.size * scale * PX_PER_PT } : {}),
        ...(format.color !== undefined && format.color !== null
          ? { fillHex: resolveColor(format.color, a.theme, fillHex) }
          : {}),
      }),
    },
    a.measure,
  );
  return {
    ...face,
    text: INLINE_OBJECT,
    sizePx,
    bold: false,
    italic: false,
    letterSpacingPx: 0,
    fillHex,
    underline: 'none',
    strike: false,
    baseline: 0,
    href: null,
    isBreak: false,
    inlineBox: box,
  };
};

const hasMath = (para: ParaData): boolean => para.runs.some((run) => run.math !== undefined);

const breakPiece = (): PieceInput => ({
  text: '',
  family: '',
  sizePx: 0,
  bold: false,
  italic: false,
  letterSpacingPx: 0,
  fillHex: '#000000',
  underline: 'none',
  strike: false,
  baseline: 0,
  href: null,
  isBreak: true,
});

const buildBullet = (a: SvgTextArgs, para: ParaData, pi: number): BulletInput | null => {
  const explicitChar =
    para.bulletStyle !== null && typeof para.bulletStyle === 'object' && 'char' in para.bulletStyle
      ? para.bulletStyle.char
      : null;
  const numberLabel = a.numberLabels[pi] ?? null;
  const showBullet =
    para.bulletStyle === 'bullet' ||
    explicitChar !== null ||
    numberLabel !== null ||
    para.bulletIsPicture;
  if (!showBullet) return null;
  // Picture bullet with resolved bytes → render the image; otherwise the
  // "■" glyph stands in (bytes unavailable, e.g. inherited buBlip).
  const char = para.bulletIsPicture ? '■' : (numberLabel ?? explicitChar ?? '•');
  // An un-sized bullet (no buSzPct/buSzPts in the cascade) is 100% of the
  // paragraph's FIRST RUN size, not the placeholder default — a 32pt run gets a
  // 32pt bullet even on an 18pt-default body. Fall back to defaultPt only for an
  // empty paragraph (break-only) where there is no run size.
  const firstRunPt = para.runs.find((r) => r.text !== '\n' && r.text !== '')?.sizePt ?? a.defaultPt;
  const baseSizePx = firstRunPt * PX_PER_PT * a.autoFitScale;
  const sizePx =
    para.bulletDetail.sizePct !== null
      ? baseSizePx * para.bulletDetail.sizePct
      : para.bulletDetail.sizePts !== null
        ? para.bulletDetail.sizePts * PX_PER_PT * a.autoFitScale
        : baseSizePx;
  const fillHex = bulletFillOf(para, a.theme, a.defaultColor);
  const bulletFont = para.bulletDetail.fontFollowText
    ? (para.runs.find((r) => r.text !== '\n' && r.text !== '')?.fmt?.font ?? DEFAULT_BULLET_FONT)
    : (para.bulletDetail.font ?? DEFAULT_BULLET_FONT);
  return {
    text: char,
    ...faceOf(a, bulletFont),
    sizePx,
    fillHex,
    ...(para.bulletImageHref ? { imageHref: para.bulletImageHref } : {}),
  };
};

// A bullet with no `<a:buClr>` anywhere in the cascade takes the colour of the
// paragraph's FIRST RUN, the same rule an un-sized bullet already follows for
// its size. Falling back to the body default instead paints the marker black on
// a deck whose runs carry their own light colour, which is what a dark-themed
// agenda slide with `<a:buAutoNum>` looks like when the numbers go missing.
const bulletFillOf = (
  para: ParaData,
  theme: PresentationTheme | null,
  defaultColor: string,
): string => {
  if (para.bulletDetail.color) return resolveColor(para.bulletDetail.color, theme, '#000000');
  const firstRun = para.runs.find((r) => r.text !== '\n' && r.text !== '');
  const runColor = firstRun?.fmt?.color;
  return runColor === undefined || runColor === null
    ? defaultColor
    : resolveColor(runColor, theme, defaultColor);
};

// Preset geometry text rectangle (ECMA-376 `<a:rect>`), as fractions of w/h.
// The render-path-independent half of a shape's text body: the resolved
// paragraph/run model, the effective bodyPr cascade, the inner text rect, and
// the final autofit factor. Extracted from renderTextBody so the audit API
// (`auditTextLayout`) measures with EXACTLY the pipeline the renderer draws
// with — any drift between the two would make the audit lie about the preview.
export interface TextBodyModel {
  readonly paraData: readonly ParaData[];
  readonly numberLabels: ReadonlyArray<string | null>;
  readonly authoredAutofit: ReturnType<typeof getShapeTextAutoFitParams>;
  /** Final autofit factor: the baked `fontScale`, the bare-normAutofit shrink
   *  search result, or the foreignObject-only heuristic. SVG-semantics callers
   *  (the fidelity path, the audit) must apply it only when `authoredAutofit`
   *  is set — see the render path's `svgScale`. */
  readonly autoFitScale: number;
  readonly lineHeightScale: number;
  readonly defaultPt: number;
  readonly themeFace: string | null;
  readonly effectiveDefaultFont: string;
  readonly effectiveBody: ReturnType<typeof getShapeBodyPrEffective>;
  readonly anchor: 'top' | 'center' | 'bottom';
  readonly anchorOffset: { readonly x: number; readonly y: number };
  /** Inner text rect in EMU (preset-geometry text rect + insets applied). */
  readonly innerX: number;
  readonly innerY: number;
  readonly innerW: number;
  readonly innerH: number;
  readonly svgTextRect: (v: VerticalLayout) => { x: number; y: number; w: number; h: number };
}

// Returns null when the shape has no text body worth laying out (no
// paragraphs, no run text, or a degenerate inner rect).
export const resolveTextBodyModel = (
  pres: PresentationData,
  shape: SlideShapeData,
  bounds: { x: number; y: number; w: number; h: number },
  theme: PresentationTheme | null,
  phType: string | null,
  measure: TextMeasurer,
  defaultColor: string,
  useSvgTextRect = false,
  resolveFamily: (family: string | null) => string = substituteFamily,
  eastAsianFamily?: string,
): TextBodyModel | null => {
  let paragraphCount: number;
  try {
    paragraphCount = getShapeParagraphCount(shape);
  } catch {
    return null;
  }
  if (paragraphCount === 0) return null;

  const defaultPt = placeholderDefaultPt(phType);
  // Theme font stack — `<a:fontScheme><a:majorFont>` is the title face,
  // `<a:minorFont>` is the body face. Use the major face for title /
  // ctrTitle placeholders, minor for everything else. Falls through to
  // DEFAULT_FONT so missing themes still render with our generic stack.
  const themeFonts = getPresentationFonts(pres);
  const isTitlePlaceholder = phType === 'title' || phType === 'ctrTitle';
  const themeFace = isTitlePlaceholder
    ? (themeFonts?.majorLatin ?? null)
    : (themeFonts?.minorLatin ?? null);
  const effectiveDefaultFont = escapeXml(browserFontFamily(themeFace));
  // Effective body-property cascade — anchor, wrap, vert, margins all
  // inherit from the layout / master placeholder when the slide doesn't
  // override them.
  let effectiveBody: ReturnType<typeof getShapeBodyPrEffective>;
  try {
    effectiveBody = getShapeBodyPrEffective(pres, shape);
  } catch {
    effectiveBody = {
      anchor: getShapeTextAnchor(shape),
      anchorCentered: null,
      autoFit: getShapeTextAutoFit(shape),
      autoFitParams: getShapeTextAutoFitParams(shape),
      columns: getShapeTextColumns(shape),
      wrap: null,
      vert: getShapeTextDirection(shape),
      upright: null,
      margins: getShapeTextMargins(shape) ?? { left: null, top: null, right: null, bottom: null },
    };
  }
  // An unstated anchor is the top and an unstated alignment the left, for an
  // autoshape too: the shapes the reference desktop app inserts state their centring.
  const anchor = effectiveBody.anchor ?? 'top';
  const margins = effectiveBody.margins;
  const lIns = margins.left ?? DEFAULT_INSET_X;
  const tIns = margins.top ?? DEFAULT_INSET_Y;
  const rIns = margins.right ?? DEFAULT_INSET_X;
  const bIns = margins.bottom ?? DEFAULT_INSET_Y;

  const {
    x: innerX,
    y: innerY,
    w: innerW,
    h: innerH,
  } = resolveTextBodyRect(
    bounds,
    { left: lIns, top: tIns, right: rIns, bottom: bIns },
    shapeTextRect(shape, bounds),
  );
  if (innerW <= 0 || innerH <= 0) return null;

  // The pure-SVG engine rotates the horizontal layout axes, so vertical text
  // uses the inset-swapped rect that its glyphs are actually laid into. The
  // browser/foreignObject path keeps the authored inner rect because CSS
  // writing-mode rotates flow inside that box. Keep this choice explicit so
  // the static raster path does not inherit live-editor geometry.
  const svgTextRect = (v: VerticalLayout): { x: number; y: number; w: number; h: number } =>
    useSvgTextRect && v !== 'none' && v !== 'upright'
      ? {
          x: bounds.x + tIns,
          y: bounds.y + lIns,
          w: Math.max(0, bounds.w - tIns - bIns),
          h: Math.max(0, bounds.h - lIns - rIns),
        }
      : { x: innerX, y: innerY, w: innerW, h: innerH };

  // First pass — collect every run's text + format so we can both
  // (a) compute an autofit scale and (b) emit each run with the
  // adjusted size. RunData / ParaData are module-scoped (above) so the
  // pure-SVG path can consume the same resolved model.
  const paraData: ParaData[] = [];
  let hasAnyText = false;
  // The reference desktop app rounds a shrunk size to whole points. The scale is
  // applied when the text is laid out, so take it back out here.
  const savedScale = effectiveBody.autoFitParams?.fontScale ?? 1;
  const shrunkSize = (pt: number): number =>
    savedScale === 1 ? pt : Math.max(1, Math.round(pt * savedScale)) / savedScale;
  for (let p = 0; p < paragraphCount; p++) {
    // Resolve paragraph properties through the layout/master cascade so
    // placeholders inherit their default alignment / line-spacing / indent
    // without each slide having to repeat them. Fall back to the literal
    // readers if the cascade throws (very defensive — should never happen).
    let effective: ReturnType<typeof getParagraphPropertiesEffective>;
    try {
      effective = getParagraphPropertiesEffective(pres, shape, p);
    } catch {
      effective = {
        align: getParagraphAlignment(shape, p),
        level: getParagraphLevel(shape, p),
        marL: null,
        marR: null,
        indent: null,
        lineSpacing: null,
        spcBefPts: null,
        spcAftPts: null,
        spcBefPct: null,
        spcAftPct: null,
        rtl: null,
        bullet: null,
      };
    }
    const align = effective.align ?? 'left';
    const level = effective.level;
    // The literal slide-level bullet wins; otherwise the cascade supplies the
    // inherited one (master bodyStyle authors "•" for body placeholders).
    const bulletStyle = getParagraphBullet(shape, p) ?? effective.bullet;
    const bulletDetail: ParagraphBulletDetail = effective.bulletDetail ?? {
      ...getParagraphBulletStyle(pres, shape, p),
      colorFollowText: false,
      sizeFollowText: false,
      fontFollowText: false,
    };
    let bulletIsPicture = false;
    try {
      bulletIsPicture = isParagraphBulletPicture(shape, p);
    } catch {}
    let bulletImageHref: string | null = null;
    if (bulletIsPicture) {
      try {
        const bytes = getParagraphBulletImageBytes(shape, p);
        if (bytes) bulletImageHref = bytesToDataUrl(bytes);
      } catch {}
    }
    const lineSpacing: ReturnType<typeof getParagraphLineSpacing> = effective.lineSpacing;
    let spcBefPts: number | null = effective.spcBefPts;
    let spcAftPts: number | null = effective.spcAftPts;
    const indent: ReturnType<typeof getParagraphIndent> = {
      leftEmu: effective.marL,
      rightEmu: effective.marR,
      firstLineEmu: effective.indent,
    };
    // Literal pPr values override the cascade so any per-slide override
    // wins on this paragraph.
    try {
      const spacing = getParagraphSpacing(shape, p);
      if (spacing.beforePts !== null) spcBefPts = spacing.beforePts;
      if (spacing.afterPts !== null) spcAftPts = spacing.afterPts;
    } catch {}
    try {
      const lit = getParagraphIndent(shape, p);
      if (lit.leftEmu !== null) indent.leftEmu = lit.leftEmu;
      if (lit.rightEmu !== null) indent.rightEmu = lit.rightEmu;
      if (lit.firstLineEmu !== null) indent.firstLineEmu = lit.firstLineEmu;
    } catch {}
    const runs: RunData[] = [];
    // Walk the paragraph's inline elements — runs, field placeholders,
    // and explicit line breaks — in document order. The strict
    // <a:r>-only `getShapeRunCount` would silently skip footer / date /
    // slide-number fields, which is exactly what real templates emit.
    let elements: ReadonlyArray<ReturnType<typeof getShapeParagraphElements>[number]> = [];
    try {
      elements = getShapeParagraphElements(shape, p);
    } catch {
      elements = [];
    }
    const languages = elements.length ? getParagraphElementLanguages(shape, p) : [];
    let rIdx = 0;
    let fieldIndex = 0;
    let breakIndex = 0;
    for (const [elementIndex, el] of elements.entries()) {
      if (el.kind === 'br') {
        const fmt = getShapeRunFormatEffective(pres, shape, p, { breakIndex: breakIndex++ });
        runs.push({ text: '\n', fmt, sizePt: fmt.size ?? defaultPt });
        continue;
      }
      if (el.kind === 'math') {
        // `<a14:m>` has no run properties: the equation takes the paragraph's
        // effective format, and each math run may override it.
        const fmt = getShapeRunFormatEffective(pres, shape, p, null);
        if (el.text) hasAnyText = true;
        runs.push({
          text: el.text,
          fmt,
          sizePt: fmt.size ?? defaultPt,
          math: { display: el.display, nodes: el.math },
        });
        continue;
      }
      // A `slidenum` field shows the slide's own number, which the reference desktop app
      // recomputes on open; the cached `<a:t>` is whatever it last wrote, and
      // is empty for a field the deck just gained. Every other field type
      // keeps its cached text — `datetime` in particular has thirteen
      // locale-dependent variants that a preview should not guess at.
      const txt = el.kind === 'fld' && el.type === 'slidenum' ? activeSlideNumber : el.text;
      let fmt: ReadTextFormat | null = el.format;
      let href: string | undefined;
      let hrefTip: string | undefined;
      if (el.kind === 'r') {
        try {
          fmt = getShapeRunFormatEffective(pres, shape, p, rIdx);
        } catch {
          fmt = getShapeRunFormat(shape, p, rIdx);
        }
        try {
          href = getShapeRunHyperlink(shape, p, rIdx) ?? undefined;
          // Per-run slide-jump actions (`<a:hlinkClick action=
          // "ppaction://hlinksldjump"/>`) resolve to an in-page anchor.
          // Fall back to them only when no external URL was authored.
          if (!href) {
            const act = getShapeRunClickAction(shape, p, rIdx);
            href = clickActionHref(pres, act);
          }
          if (href) hrefTip = getShapeRunHyperlinkTooltip(shape, p, rIdx) ?? undefined;
        } catch {
          href = undefined;
        }
        rIdx++;
      } else {
        fmt = getShapeRunFormatEffective(pres, shape, p, { fieldIndex: fieldIndex++ });
      }
      const sizePt = shrunkSize(fmt?.size ?? defaultPt);
      if (txt) hasAnyText = true;
      runs.push({
        text: txt,
        fmt,
        sizePt,
        ...decimalSeparatorField(languages[elementIndex]),
        ...(href !== undefined ? { href } : {}),
        ...(hrefTip !== undefined ? { hrefTip } : {}),
      });
    }
    const spacing = paragraphSpacingPts(
      { ...effective, spcBefPts, spcAftPts },
      p,
      paragraphCount,
      runs.find((run) => run.text !== '\n' && run.text !== '')?.sizePt ?? defaultPt,
    );
    paraData.push({
      ...(runs.length === 0
        ? { emptySizePt: getShapeRunFormatEffective(pres, shape, p, null).size ?? defaultPt }
        : {}),
      latinLineBreak: effective.latinLineBreak,
      tabStops: effective.tabStops,
      defaultTabSizeEmu: effective.defaultTabSizeEmu,
      align,
      level,
      bulletStyle,
      bulletDetail,
      bulletIsPicture,
      bulletImageHref,
      runs,
      lineSpacing,
      ...spacing,
      indent,
    });
  }
  if (!hasAnyText) return null;

  // Prefer the *authored* autofit factor when the reference desktop app already
  // computed one (`<a:normAutofit fontScale=…/>`). That's the same
  // multiplier the reference desktop app applies on-screen, so honouring it is what
  // brings the rendered size into 1:1 agreement with the deck.
  //
  // No estimation happens for shapes WITHOUT `<a:normAutofit>`: the reference desktop app
  // never shrinks those — `<a:noAutofit>` (and no autofit at all) simply
  // overflows the box, and `<a:spAutoFit>` grows the box instead of the text.
  // An earlier heuristic shrank such shapes to fit their authored box, which
  // rendered template placeholders (size inherited from layout/master, box
  // sized by the template author) at up to 0.4× of their size in the reference desktop app.
  const authoredAutofit = effectiveBody.autoFitParams;
  let autoFitScale = authoredAutofit?.fontScale ?? 1;
  const lineHeightScale = 1 - (authoredAutofit?.lnSpcReduction ?? 0);

  const numberLabels = paragraphNumberLabels(paraData);

  // A bare `<a:normAutofit/>` (no baked `fontScale`, so it defaults to 1) means
  // "shrink text to fit the box" — the reference desktop app computes that reduction at display
  // time. Compute it ONCE here, before either render path runs, so the
  // foreignObject (browser) and pure-SVG (server) paths shrink by the SAME
  // factor: the server==browser parity this preview maintains. An explicit baked
  // fontScale (autoFitScale !== 1) is honoured unchanged; noAutofit / spAutoFit
  // yield no authoredAutofit and never shrink here. The shrink is measured with
  // the SVG layout engine (our only real line-breaker); the foreignObject path
  // then reuses the resulting scale rather than computing its own.
  // The reference desktop app on Mac opens placeholders with an inherited bare normAutofit at
  // their authored size (for example the two-line title in 01-title-only).
  // Inheritance exposes the editing policy, but is not a saved shrink request.
  // Keep inherited baked scales above; estimate only a shape-local request.
  if (authoredAutofit && autoFitScale === 1 && getShapeTextAutoFit(shape) === 'normal') {
    const fitVert = verticalLayoutOf(effectiveBody.vert ?? getShapeTextDirection(shape));
    const fitCols = effectiveBody.columns;
    const fitColumns: ColumnLayout | null =
      fitVert === 'none' && fitCols && fitCols.count >= 2
        ? {
            count: fitCols.count,
            gapPx: fitCols.gapEmu !== undefined ? fitCols.gapEmu / EMU_PER_PX : 0,
          }
        : null;
    // Measure against the same inner rect the SVG path renders into.
    // For cw90/cw270 the engine swaps the layout axes, so
    // the measured `requiredH` (stacking dimension) fills the box WIDTH, not its
    // height — compare against the rect's w there, its h otherwise.
    const fitRect = svgTextRect(fitVert);
    const fitRotated = fitVert === 'cw90' || fitVert === 'cw270';
    const fitBoxPx = (fitRotated ? fitRect.w : fitRect.h) / EMU_PER_PX;
    const fitArgsBase: Omit<SvgTextArgs, 'autoFitScale'> = {
      pres,
      shape,
      theme,
      paraData,
      numberLabels,
      lineHeightScale,
      defaultPt,
      themeFace,
      defaultColor,
      anchor: anchor === 'center' || anchor === 'bottom' ? anchor : 'top',
      anchorCentered: effectiveBody.anchorCentered ?? false,
      wrap: effectiveBody.wrap !== 'none',
      innerX: fitRect.x,
      innerY: fitRect.y,
      innerW: fitRect.w,
      innerH: fitRect.h,
      measure,
      vert: fitVert,
      columns: fitColumns,
      resolveFamily,
      ...(eastAsianFamily === undefined ? {} : { eastAsianFamily }),
    };
    let s = 1;
    while (s > AUTOFIT_FLOOR) {
      if (
        measureTextBodyHeight(buildSvgTextInput({ ...fitArgsBase, autoFitScale: s }), measure) <=
        fitBoxPx
      )
        break;
      s -= AUTOFIT_STEP;
    }
    autoFitScale = Math.max(AUTOFIT_FLOOR, s);
  }

  let anchorOffset = { x: 0, y: 0 };
  if (effectiveBody.anchorCentered) {
    const vert = verticalLayoutOf(effectiveBody.vert ?? getShapeTextDirection(shape));
    const rect = svgTextRect(vert);
    const cols = effectiveBody.columns;
    const input = buildSvgTextInput({
      pres,
      shape,
      theme,
      paraData,
      numberLabels,
      lineHeightScale,
      defaultPt,
      themeFace,
      defaultColor,
      anchor,
      anchorCentered: true,
      wrap: effectiveBody.wrap !== 'none',
      innerX: rect.x,
      innerY: rect.y,
      innerW: rect.w,
      innerH: rect.h,
      measure,
      vert,
      autoFitScale,
      resolveFamily,
      ...(eastAsianFamily === undefined ? {} : { eastAsianFamily }),
      columns:
        vert === 'none' && cols && cols.count >= 2
          ? { count: cols.count, gapPx: cols.gapEmu !== undefined ? cols.gapEmu / EMU_PER_PX : 0 }
          : null,
    });
    const { anchorShift } = layoutCore(input, measure);
    anchorOffset =
      vert === 'cw90'
        ? { x: 0, y: anchorShift }
        : vert === 'cw270'
          ? { x: 0, y: -anchorShift }
          : { x: anchorShift, y: 0 };
  }

  return {
    paraData,
    numberLabels,
    authoredAutofit,
    anchorOffset,
    autoFitScale,
    lineHeightScale,
    defaultPt,
    themeFace,
    effectiveDefaultFont,
    effectiveBody,
    anchor,
    innerX,
    innerY,
    innerW,
    innerH,
    svgTextRect,
  };
};

const renderHtmlParagraphs = (
  paraData: ReadonlyArray<ParaData>,
  numberLabels: ReadonlyArray<string | null>,
  theme: PresentationTheme | null,
  autoFitScale: number,
  defaultPt: number,
  defaultColor: string,
  wrap = true,
  lineHeightScale = 1,
): string[] => {
  // Second pass — emit runs with scaled sizes.
  const paragraphs: string[] = [];
  for (let pi = 0; pi < paraData.length; pi++) {
    const para = paraData[pi]!;
    const runHtmls = para.runs.map((run, runIndex) => {
      // Per-run hyperlinks render the text in the theme's hyperlink
      // color (with underline) and wrap the span in an <a href> so the
      // preview is clickable.
      let runFmt = run.fmt;
      if (run.href) {
        const hlinkColor = theme ? normalizeHex(theme.hyperlink) : '#0563C1';
        const { textFill: _linkFill, outline: linkOutline, ...linkFmt } = runFmt ?? {};
        // The SVG paint layer skips links, so a gradient outline falls back
        // to its first stop as a solid HTML text stroke.
        const { fill: outlineFill, ...solidOutline } = linkOutline ?? {};
        const outlineColor = outlineFill?.stops[0]?.color ?? solidOutline.color;
        runFmt = {
          ...linkFmt,
          ...(linkOutline
            ? {
                outline: {
                  ...solidOutline,
                  ...(outlineColor !== undefined ? { color: outlineColor } : {}),
                },
              }
            : {}),
          // Theme hlink color overrides a hyperlink run's direct fill (see
          // the SVG path above) — match the reference desktop app and LibreOffice.
          color: hlinkColor,
          underline: runFmt?.underline ?? true,
        };
      }
      const span = renderRun(
        run.text,
        runFmt,
        theme,
        run.sizePt * autoFitScale,
        defaultColor,
        run.fmt?.size === undefined,
        run.text === '\n' && /[^\n]$/.test(para.runs[runIndex - 1]?.text ?? ''),
        para.lineSpacing?.kind === 'pct'
          ? cssLineHeight(para.lineSpacing.value * lineHeightScale)
          : para.lineSpacing?.kind === 'pts'
            ? '0'
            : cssLineHeight(lineHeightScale),
      );
      const href = run.href ? safeLinkHref(run.href) : undefined;
      if (!href) return span;
      const isInPage = href.startsWith('#');
      const targetAttrs = isInPage ? '' : ' target="_blank" rel="noopener noreferrer"';
      const titleAttr = run.hrefTip ? ` title="${escapeXml(run.hrefTip)}"` : '';
      return `<a href="${escapeXml(href)}"${targetAttrs}${titleAttr} style="color:inherit;text-decoration:inherit">${span}</a>`;
    });
    // <a:lnSpc> — paragraph line spacing. spcPct multiplies, spcPts
    // sets a fixed point value. CSS line-height accepts both forms;
    // we project pts to px at the run's authored size.
    const firstRunPt =
      para.runs.find((run) => run.text !== '\n' && run.text !== '')?.sizePt ?? defaultPt;
    let lineHeightCss = para.emptySizePt !== undefined ? `line-height:${LINE_HEIGHT}` : '';
    if (para.lineSpacing?.kind === 'pct') {
      lineHeightCss = `line-height:${cssLineHeight(para.lineSpacing.value * lineHeightScale)}`;
    } else if (para.lineSpacing?.kind === 'pts') {
      lineHeightCss = `line-height:${(para.lineSpacing.value * PX_PER_PT * autoFitScale).toFixed(2)}px`;
    }
    // <a:spcBef> / <a:spcAft> map to CSS margin-top / margin-bottom.
    const marginTopCss =
      para.spcBefPts !== null && para.spcBefPts > 0
        ? `margin-top:${(para.spcBefPts * PX_PER_PT * autoFitScale).toFixed(2)}px`
        : '';
    const marginBottomCss =
      para.spcAftPts !== null && para.spcAftPts > 0
        ? `margin-bottom:${(para.spcAftPts * PX_PER_PT * autoFitScale).toFixed(2)}px`
        : '';
    // <a:pPr marL marR indent> → CSS inline-start / inline-end padding and
    // text-indent. Authored indents override the level-based default
    // so paragraphs with explicit marL don't get doubled.
    const leftPx =
      para.indent.leftEmu !== null
        ? (para.indent.leftEmu / EMU_PER_PX) * autoFitScale
        : para.level > 0
          ? para.level * 24 * PX_PER_PT * autoFitScale
          : 0;
    const rightPx =
      para.indent.rightEmu !== null ? (para.indent.rightEmu / EMU_PER_PX) * autoFitScale : 0;
    const firstLinePx =
      para.indent.firstLineEmu !== null
        ? (para.indent.firstLineEmu / EMU_PER_PX) * autoFitScale
        : 0;
    const pStyles: string[] = [
      'margin:0',
      // Fixed leading needs the first run's font strut to place its baseline.
      // Otherwise an inherited fallback must not enlarge smaller runs.
      para.lineSpacing?.kind === 'pts'
        ? `font-size:${(firstRunPt * PX_PER_PT * autoFitScale).toFixed(2)}px`
        : 'font-size:0',
      ...(para.lineSpacing?.kind === 'pts' && para.runs[0]?.fmt?.font
        ? fontFamilyStyles(para.runs[0].fmt.font)
        : []),
      ...(para.emptySizePt !== undefined
        ? [`font-size:${(para.emptySizePt * PX_PER_PT * autoFitScale).toFixed(2)}px`]
        : []),
      ...(para.runs.some((run) => run.text.includes('\t'))
        ? [
            `white-space:${wrap ? 'pre-wrap' : 'pre'}`,
            `tab-size:${(((para.defaultTabSizeEmu ?? 914400) / EMU_PER_PX) * autoFitScale).toFixed(2)}px`,
          ]
        : []),
      marginTopCss,
      marginBottomCss,
      'padding:0',
      `text-align:${ALIGNMENT_TO_CSS[para.align] ?? 'left'}`,
      ...(para.align === 'distribute'
        ? ['text-align-last:justify', 'text-justify:inter-character']
        : para.align === 'justify'
          ? ['text-justify:inter-word']
          : []),
      // Unwrapped text runs past both sides of its box, or one, by alignment.
      ...(wrap
        ? []
        : [
            'inline-size:max-content',
            `align-self:${para.align === 'center' ? 'center' : para.align === 'right' ? 'flex-end' : 'flex-start'}`,
          ]),
      lineHeightCss,
      // Logical sides keep indents along the line direction in vertical text.
      leftPx > 0 ? `padding-inline-start:${leftPx.toFixed(2)}px` : '',
      rightPx > 0 ? `padding-inline-end:${rightPx.toFixed(2)}px` : '',
      firstLinePx !== 0 ? `text-indent:${firstLinePx.toFixed(2)}px` : '',
    ].filter(Boolean);
    let prefix = '';
    const explicitChar =
      para.bulletStyle !== null &&
      typeof para.bulletStyle === 'object' &&
      'char' in para.bulletStyle
        ? para.bulletStyle.char
        : null;
    const numberLabel = numberLabels[pi];
    // The reference desktop app retains an empty paragraph's bullet settings but hides its
    // marker outside text editing. Match the SVG layout's empty-line behavior.
    const showBullet =
      para.runs.some((run) => run.text.length > 0) &&
      (para.bulletStyle === 'bullet' ||
        explicitChar !== null ||
        numberLabel !== null ||
        para.bulletIsPicture);
    // An un-sized bullet is 100% of the paragraph's first-run size (not the
    // placeholder default) — must match buildBullet on the SVG path so the
    // browser preview and the rasterized SVG agree.
    const firstRunBulletPt = firstRunPt;
    const baseBulletPx = firstRunBulletPt * PX_PER_PT * autoFitScale;
    // The marker fills the hanging indent, so the text starts at the margin, or
    // right behind a marker too wide for that. Its size never spreads the lines.
    const markerBox = `display:inline-block;min-inline-size:${Math.max(0, -firstLinePx).toFixed(2)}px;text-indent:0;text-align:start;text-align-last:start;line-height:0;white-space:pre`;
    if (showBullet && para.bulletImageHref) {
      // Picture bullet with resolved bytes — inline it as an <img> sized
      // to the bullet's font box so it sits where the glyph would.
      const bulletPx =
        para.bulletDetail.sizePct !== null
          ? baseBulletPx * para.bulletDetail.sizePct
          : para.bulletDetail.sizePts !== null
            ? para.bulletDetail.sizePts * PX_PER_PT * autoFitScale
            : baseBulletPx;
      const imgStyles = [
        `width:${bulletPx.toFixed(2)}px`,
        `height:${bulletPx.toFixed(2)}px`,
        'vertical-align:baseline',
      ];
      prefix = `<span style="${markerBox}"><img src="${para.bulletImageHref}" alt="" style="${imgStyles.join(';')}"/></span>`;
    } else if (showBullet) {
      // Picture bullet whose bytes are unavailable falls back to a filled
      // square so users see a distinct glyph rather than the round bullet.
      const char = para.bulletIsPicture ? '■' : (numberLabel ?? explicitChar ?? '•');
      // Bullet style overrides: color, size %, fixed pt size, font face.
      const bulletStyles: string[] = [markerBox];
      bulletStyles.push(`color:${bulletFillOf(para, theme, defaultColor)}`);
      if (para.bulletDetail.sizePct !== null) {
        // Keep HTML preview sizing identical to the SVG path. A percentage
        // bullet is relative to the first run's size, not the paragraph's
        // inherited browser font size.
        bulletStyles.push(`font-size:${(baseBulletPx * para.bulletDetail.sizePct).toFixed(2)}px`);
      } else if (para.bulletDetail.sizePts !== null) {
        bulletStyles.push(
          `font-size:${(para.bulletDetail.sizePts * PX_PER_PT * autoFitScale).toFixed(2)}px`,
        );
      } else {
        // No authored size → the first-run size, matching the SVG path.
        bulletStyles.push(`font-size:${baseBulletPx.toFixed(2)}px`);
      }
      const bulletFont = para.bulletDetail.fontFollowText
        ? (para.runs.find((r) => r.text !== '\n' && r.text !== '')?.fmt?.font ??
          DEFAULT_BULLET_FONT)
        : (para.bulletDetail.font ?? DEFAULT_BULLET_FONT);
      bulletStyles.push(...fontFamilyStyles(bulletFont));
      prefix = `<span style="${bulletStyles.join(';')}">${escapeXml(char)}</span>`;
    }
    // The index is the one `<p:bldP build="p">` counts in: a paragraph build
    // reveals `<a:p>` number N, and a player needs to find it in either text
    // path without re-reading the deck.
    paragraphs.push(
      `<p data-pptx-paragraph="${pi}" style="${pStyles.join(';')}">${prefix}${runHtmls.join('') || '&#8203;'}</p>`,
    );
  }

  return paragraphs;
};

const renderTextBody = (
  pres: PresentationData,
  shape: SlideShapeData,
  bounds: { x: number; y: number; w: number; h: number },
  theme: PresentationTheme | null,
  phType: string | null,
  ctx: LayoutCtx,
  output: 'body' | 'effects' = 'body',
): string => {
  const model = resolveTextBodyModel(
    pres,
    shape,
    bounds,
    theme,
    phType,
    ctx.measure,
    activeDeckTextColor,
    ctx.mode === 'svg' && output === 'body',
    ctx.resolveFamily,
    ctx.eastAsianFamily,
  );
  if (model === null) return '';
  const bevel = textBevelOf(getShapeText3D(shape));
  const {
    paraData,
    numberLabels,
    authoredAutofit,
    autoFitScale,
    defaultPt,
    themeFace,
    effectiveDefaultFont,
    effectiveBody,
    anchor,
    innerX,
    innerY,
    innerW,
    innerH,
    svgTextRect,
  } = model;

  // Fallback color for runs with no authored color — the deck's body-text color
  // (master bodyStyle), not the `tx1` token, which an inverted map paints white.
  // Bullets fall back through it too, so it has to be in hand before the loop.
  const defaultColor = activeDeckTextColor;

  const paragraphs = renderHtmlParagraphs(
    paraData,
    numberLabels,
    theme,
    autoFitScale,
    defaultPt,
    defaultColor,
    effectiveBody.wrap !== 'none',
    model.lineHeightScale,
  );

  const justify = ANCHOR_TO_CSS[anchor] ?? 'flex-start';

  // Pure-SVG text path (browser-free rasterization). Rebuild the px-native
  // layout model from the already-resolved paraData and hand it to the engine,
  // matching the foreignObject path's vertical-text and multi-column handling so
  // server-side rendering agrees with the browser (W1).
  const customTabs = paraData.some(
    (para) => para.tabStops?.length && para.runs.some((run) => run.text.includes('\t')),
  );
  // CSS tab-size only represents a repeating interval, not authored positions
  // or right/center/decimal alignment. Use the shared layout for these bodies,
  // and for equations, which only the SVG engine draws.
  const warp = getShapeTextWarp(shape);
  const warped = warp !== null && isDrawableWarp(warp, paraData.length);
  if (ctx.mode === 'svg' || customTabs || warped || paraData.some(hasMath)) {
    const svgLineScale = 1 - (authoredAutofit?.lnSpcReduction ?? 0);
    const svgVert = verticalLayoutOf(effectiveBody.vert ?? getShapeTextDirection(shape));
    // numCol only applies to horizontal text — see the engine's combination note.
    const svgCols = effectiveBody.columns;
    const svgColumns: ColumnLayout | null =
      svgVert === 'none' && svgCols && svgCols.count >= 2
        ? {
            count: svgCols.count,
            // The reference desktop app on Mac uses zero spacing when spcCol is absent.
            gapPx: svgCols.gapEmu !== undefined ? svgCols.gapEmu / EMU_PER_PX : 0,
          }
        : null;
    // Pure SVG uses its axis-swapped rectangle for vertical text; the
    // foreignObject path keeps the authored inner rectangle for live editing.
    const { x: vInnerX, y: vInnerY, w: vInnerW, h: vInnerH } = svgTextRect(svgVert);
    if (vInnerW <= 0 || vInnerH <= 0) return '';
    const svgArgsBase: Omit<SvgTextArgs, 'autoFitScale'> = {
      pres,
      shape,
      theme,
      paraData,
      numberLabels,
      lineHeightScale: svgLineScale,
      defaultPt,
      themeFace,
      defaultColor,
      anchor: anchor === 'center' || anchor === 'bottom' ? anchor : 'top',
      anchorCentered: effectiveBody.anchorCentered ?? false,
      wrap: effectiveBody.wrap !== 'none',
      innerX: vInnerX,
      innerY: vInnerY,
      innerW: vInnerW,
      innerH: vInnerH,
      measure: ctx.mode === 'svg' ? ctx.measure : (browserTextMeasurer() ?? ctx.measure),
      ...(ctx.mode === 'foreignObject' ? BROWSER_FAMILIES : svgFamilies(ctx)),
      vert: svgVert,
      columns: svgColumns,
      bevel,
    };
    if (warped) {
      if (output === 'effects') return '';
      return warpedTextSvg(
        buildSvgTextInput({ ...svgArgsBase, autoFitScale }),
        warp,
        {
          x: bounds.x / EMU_PER_PX,
          y: bounds.y / EMU_PER_PX,
          w: bounds.w / EMU_PER_PX,
          h: bounds.h / EMU_PER_PX,
        },
        svgArgsBase.measure,
      );
    }
    if (output === 'effects') {
      const effectArgs: SvgTextArgs = {
        ...svgArgsBase,
        autoFitScale: authoredAutofit ? autoFitScale : 1,
        effectsOnly: true,
        ...BROWSER_FAMILIES,
      };
      const effects = [
        paraData.some((para) => para.runs.some((run) => run.fmt?.reflection != null))
          ? buildAndLayoutSvgText({ ...effectArgs, effectKind: 'reflection' })
          : '',
        paraData.some((para) => para.runs.some(hasPaintedTextFill))
          ? buildAndLayoutSvgText({ ...effectArgs, effectKind: 'fill' })
          : '',
        bevel ? buildAndLayoutSvgText({ ...effectArgs, effectKind: 'bevel' }) : '',
        paraData.some((para) => para.runs.some((run) => run.fmt?.innerShadow != null))
          ? buildAndLayoutSvgText({ ...effectArgs, effectKind: 'innerShadow' })
          : '',
      ].join('');
      const bodyRotDegSvg = getShapeTextBodyRotationDeg(shape);
      if (bodyRotDegSvg !== null && bodyRotDegSvg !== 0) {
        const pivotX = vInnerX + vInnerW / 2;
        const pivotY = vInnerY + vInnerH / 2;
        return `<g transform="rotate(${bodyRotDegSvg} ${E(pivotX)} ${E(pivotY)})">${effects}</g>`;
      }
      return effects;
    }
    // Autofit scale is decided once above (shared with the foreignObject path):
    // for any authored autofit — a baked `fontScale` or the bare-normAutofit
    // shrink — `autoFitScale` already holds the final factor. The `!authoredAutofit`
    // CSS-overflow heuristic is foreignObject-only by design (LibreOffice does not
    // shrink non-autofit text), so the SVG fidelity path stays at 1 there.
    const svgScale = authoredAutofit ? autoFitScale : 1;
    const svgInner = buildAndLayoutSvgText({ ...svgArgsBase, autoFitScale: svgScale });
    const bodyRotDegSvg = getShapeTextBodyRotationDeg(shape);
    if (bodyRotDegSvg !== null && bodyRotDegSvg !== 0) {
      const pivotX = vInnerX + vInnerW / 2;
      const pivotY = vInnerY + vInnerH / 2;
      return `<g transform="rotate(${bodyRotDegSvg} ${E(pivotX)} ${E(pivotY)})">${svgInner}</g>`;
    }
    return svgInner;
  }

  // B3 — vertical text. <a:bodyPr vert="…"/> controls glyph orientation
  // and line direction. The CSS writing-mode property is the right
  // primitive for the common cases (East-Asian, Mongolian, vert);
  // wordArtVert / wordArtVertRtl stack characters without rotation
  // which writing-mode also covers via "vertical-lr".
  const vert = effectiveBody.vert ?? getShapeTextDirection(shape);
  const vertical = verticalTextStyle(vert);
  const writingMode = vertical.declarations;
  const extraTransform = vertical.transform ? `;transform:${vertical.transform}` : '';
  // B4 — multi-column text bodies. `<a:bodyPr numCol="N" spcCol="EMU"/>`
  // splits the text body into N equal columns separated by `spcCol`.
  // They fill one after another, down to the bottom of the box.
  const columns = textColumnsStyle(effectiveBody.columns);
  const vertStyles = writingMode ? `;${writingMode}${extraTransform}` : '';
  // `<a:bodyPr wrap="none"/>` forces a single line (no word-wrap).
  // Default (`'square'` or absent) wraps on word boundaries via
  // `word-break:break-word`.
  const wrapStyle = effectiveBody.wrap === 'none' ? 'white-space:nowrap' : 'word-break:break-word';
  // foreignObject's `overflow="visible"` attribute (not CSS) is what
  // actually keeps it from clipping content past its width/height.
  // Without this, the surrounding SVG viewport silently crops any text
  // that overshoots — exactly the title-tops-cut-off symptom users
  // hit when the autofit scale wasn't enough.
  const content = columns
    ? `<div style="${columns};column-fill:auto;max-height:100%">${paragraphs.join('')}</div>`
    : paragraphs.join('');
  const offsetStyle = `translate:${model.anchorOffset.x}px ${model.anchorOffset.y}px;`;
  const body = `<div xmlns="http://www.w3.org/1999/xhtml" style="display:flex;flex-direction:column;justify-content:${justify};width:100%;height:100%;box-sizing:border-box;overflow:visible;font-family:${effectiveDefaultFont};color:${defaultColor};${NO_AUTOSPACE}${offsetStyle}${wrapStyle}${vertStyles}">${content}</div>`;
  const foreign = `<foreignObject x="${E(innerX)}" y="${E(innerY)}" width="${E(innerW)}" height="${E(innerH)}" overflow="visible">${body}</foreignObject>`;
  // Keep the editable browser text in foreignObject, but paint character
  // effects in a sibling SVG layer. Mirroring an HTML inline box changes
  // line metrics and reflects unstyled runs, so the deterministic layout
  // engine emits only the affected glyph groups here.
  const hasCharacterEffect =
    bevel !== null ||
    paraData.some((para) =>
      para.runs.some(
        (run) =>
          (run.fmt?.reflection !== undefined && run.fmt.reflection !== null) ||
          (run.fmt?.innerShadow !== undefined && run.fmt.innerShadow !== null) ||
          hasPaintedTextFill(run),
      ),
    );
  let reflectionOverlay = '';
  let fillOverlay = '';
  let innerShadowOverlay = '';
  let bevelOverlay = '';
  if (hasCharacterEffect) {
    const svgVert = verticalLayoutOf(effectiveBody.vert ?? getShapeTextDirection(shape));
    const { x: rX, y: rY, w: rW, h: rH } = svgTextRect(svgVert);
    const effectArgs: SvgTextArgs = {
      pres,
      shape,
      theme,
      paraData,
      numberLabels,
      autoFitScale: authoredAutofit ? autoFitScale : 1,
      lineHeightScale: 1 - (authoredAutofit?.lnSpcReduction ?? 0),
      defaultPt,
      themeFace,
      defaultColor,
      anchor: anchor === 'center' || anchor === 'bottom' ? anchor : 'top',
      anchorCentered: effectiveBody.anchorCentered ?? false,
      wrap: effectiveBody.wrap !== 'none',
      innerX: rX,
      innerY: rY,
      innerW: rW,
      innerH: rH,
      measure: browserTextMeasurer() ?? ctx.measure,
      vert: svgVert,
      columns: null,
      effectsOnly: true,
      ...BROWSER_FAMILIES,
      bevel,
    };
    const hasCharacterReflection = paraData.some((para) =>
      para.runs.some((run) => run.fmt?.reflection !== undefined && run.fmt.reflection !== null),
    );
    const hasCharacterInnerShadow = paraData.some((para) =>
      para.runs.some((run) => run.fmt?.innerShadow !== undefined && run.fmt.innerShadow !== null),
    );
    if (hasCharacterReflection) {
      reflectionOverlay = buildAndLayoutSvgText({ ...effectArgs, effectKind: 'reflection' });
    }
    if (paraData.some((para) => para.runs.some(hasPaintedTextFill))) {
      fillOverlay = buildAndLayoutSvgText({ ...effectArgs, effectKind: 'fill' });
    }
    if (bevel) {
      bevelOverlay = buildAndLayoutSvgText({ ...effectArgs, effectKind: 'bevel' });
    }
    if (hasCharacterInnerShadow) {
      innerShadowOverlay = buildAndLayoutSvgText({ ...effectArgs, effectKind: 'innerShadow' });
    }
  }
  // <a:bodyPr rot="N"/> rotates the text body around its own center
  // (the reference desktop app pivots on the shape's text-anchor midpoint). Wrap the
  // foreignObject in a transform-aware <g> so the surrounding shape
  // geometry stays put.
  const bodyRotDeg = getShapeTextBodyRotationDeg(shape);
  if (bodyRotDeg !== null && bodyRotDeg !== 0) {
    const pivotX = innerX + innerW / 2;
    const pivotY = innerY + innerH / 2;
    const content =
      output === 'effects'
        ? `${reflectionOverlay}${fillOverlay}${bevelOverlay}${innerShadowOverlay}`
        : `${reflectionOverlay}${foreign}${fillOverlay}${bevelOverlay}${innerShadowOverlay}`;
    return `<g transform="rotate(${bodyRotDeg} ${E(pivotX)} ${E(pivotY)})">${content}</g>`;
  }
  return output === 'effects'
    ? reflectionOverlay + fillOverlay + bevelOverlay + innerShadowOverlay
    : reflectionOverlay + foreign + fillOverlay + bevelOverlay + innerShadowOverlay;
};

/**
 * Paint only character reflection/inner-shadow effects for an editable text
 * body. The caller supplies the local bounds of the editable box in EMUs. For
 * a table, `cell` selects a zero-based row/column and bounds describe that cell.
 * Body rotation and vertical text handling remain canonical here; the editor only
 * supplies the outer shape/group transform around this SVG.
 */
export const renderTextEffectsSvg = (
  pres: PresentationData,
  slide: SlideData,
  shape: SlideShapeData,
  bounds: { w: number; h: number },
  opts: Pick<RenderSlideOptions, 'measureText'> & { cell?: { row: number; col: number } } = {},
): string => {
  if (opts.cell)
    return renderTableCellEffectsSvgInternal(pres, slide, shape, opts.cell, bounds, opts);
  activeColorMap = getEffectiveColorMap(slide);
  activeDeckTextColor = resolveDeckBodyTextColor(slide) ?? '#000000';
  const theme = getPresentationTheme(pres);
  const localBounds = { x: 0, y: 0, w: bounds.w, h: bounds.h };
  const ctx: LayoutCtx = {
    group: null,
    groupReflected: false,
    mode: 'foreignObject',
    measure: opts.measureText ?? browserTextMeasurer() ?? defaultMeasurer,
    resolveFamily: substituteFamily,
    eastAsianFamily: undefined,
    ownShapes: true,
    background: { id: '', width: localBounds.w / EMU_PER_PX, height: localBounds.h / EMU_PER_PX },
    inverseGroupTransform: '',
  };
  const body = renderTextBody(
    pres,
    shape,
    localBounds,
    theme,
    getShapePlaceholderType(shape),
    ctx,
    'effects',
  );
  if (!body) return '';
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${E(localBounds.w)} ${E(localBounds.h)}" width="100%" height="100%" overflow="visible" aria-hidden="true"${LINEAR_TEXT}>${body}</svg>`;
};

/** Paint only character effects for an editable table cell. */
const renderTableCellEffectsSvgInternal = (
  pres: PresentationData,
  slide: SlideData,
  shape: SlideShapeData,
  cellPosition: { row: number; col: number },
  bounds: { w: number; h: number },
  opts: Pick<RenderSlideOptions, 'measureText'> = {},
): string => {
  activeColorMap = getEffectiveColorMap(slide);
  activeDeckTextColor = resolveDeckBodyTextColor(slide) ?? '#000000';
  const cell = getTableCells(shape)[cellPosition.row]?.[cellPosition.col];
  if (!cell) return '';
  const paragraphs = getTableCellParagraphs(cell);
  const theme = getPresentationTheme(pres);
  const margins = getTableCellMargins(cell);
  const anchor = getTableCellAnchor(cell) ?? 'top';
  const localBounds = { x: 0, y: 0, w: bounds.w, h: bounds.h };
  const ctx: LayoutCtx = {
    group: null,
    groupReflected: false,
    mode: 'foreignObject',
    measure: opts.measureText ?? browserTextMeasurer() ?? defaultMeasurer,
    resolveFamily: substituteFamily,
    eastAsianFamily: undefined,
    ownShapes: true,
    background: { id: '', width: localBounds.w / EMU_PER_PX, height: localBounds.h / EMU_PER_PX },
    inverseGroupTransform: '',
  };
  const body = renderTableCellText(
    cell,
    paragraphs,
    0,
    0,
    localBounds.w,
    localBounds.h,
    activeDeckTextColor,
    pres,
    shape,
    theme,
    getPresentationFonts(pres)?.minorLatin ?? null,
    ctx,
    anchor,
    margins,
    true,
  );
  if (!body) return '';
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${E(localBounds.w)} ${E(localBounds.h)}" width="100%" height="100%" overflow="visible" aria-hidden="true"${LINEAR_TEXT}>${body}</svg>`;
};

// ---------------------------------------------------------------------------
// Per-shape geometry rendering.

// EMU → CSS px coordinate. We project the whole slide onto a 96-DPI grid
// so the SVG numbers are friendly to the browser's HTML/CSS layer
// (which kicks in inside `<foreignObject>`).
const E = (n: number): string => (n / EMU_PER_PX).toFixed(2);

// ---------------------------------------------------------------------------
// Chart rendering. We don't ship a real chart engine — the goal is just
// enough visual fidelity that a column / line / pie chart in the deck
// looks like a chart in the preview. Axes, gridlines, data-label
// styling, secondary axes, and chart styles are intentionally skipped.

// CSS px helpers that operate directly in CSS-px space (the chart math
// uses plain numbers without EMU conversion).
const px = (n: number): string => n.toFixed(2);

const accentSequence = (theme: PresentationTheme | null): string[] => {
  const fallbacks = ['#5B9BD5', '#ED7D31', '#A5A5A5', '#FFC000', '#4472C4', '#70AD47'];
  if (!theme) return fallbacks;
  const hexes = [
    theme.accent1,
    theme.accent2,
    theme.accent3,
    theme.accent4,
    theme.accent5,
    theme.accent6,
  ]
    .map((c) => normalizeHex(c))
    .filter((c): c is string => /^#[0-9A-Fa-f]{6}$/.test(c));
  return hexes.length > 0 ? hexes : fallbacks;
};

// Chart text sizes, colour and strokes of a chart that authors none and has no
// `<c:style>` part, measured from the reference desktop app: 10 pt theme body
// text in black (titles bold), 0.75 pt black axes and gridlines, 2.25 pt series
// lines and 7 pt markers.
const DEFAULT_CHART_TEXT_PT = 10;
const DEFAULT_CHART_COLOR = '#000000';
const DEFAULT_CHART_STROKE_PX = 0.75 * PX_PER_PT;
const DEFAULT_SERIES_LINE_PX = 2.25 * PX_PER_PT;
const DEFAULT_MARKER_PT = 7;

// Line box of the bundled sans substitute (Carlito: win ascent 0.952 em,
// descent 0.269 em): where a label's baseline sits from its box edges.
const LABEL_ASCENT_RATIO = 0.952;
const LABEL_DESCENT_RATIO = 0.269;
const LABEL_LINE_RATIO = LABEL_ASCENT_RATIO + LABEL_DESCENT_RATIO;
// The East Asian faces the reference desktop app substitutes have a taller line box.
const CJK_LABEL_LINE_RATIO = 1.665;

const FULLWIDTH_CHAR_PATTERN =
  /[\u1100-\u115F\u2E80-\u303E\u3041-\u33FF\u3400-\u4DBF\u4E00-\u9FFF\uA000-\uA4CF\uAC00-\uD7A3\uF900-\uFAFF\uFE30-\uFE4F\uFF00-\uFF60\uFFE0-\uFFE6]/u;

const chartFontPx = (style: ChartTextStyle | undefined): number =>
  (style?.sizePt ?? DEFAULT_CHART_TEXT_PT) * PX_PER_PT;

const chartLinePx = (style: ChartTextStyle | undefined, texts: ReadonlyArray<string>): number =>
  chartFontPx(style) *
  (texts.some((text) => FULLWIDTH_CHAR_PATTERN.test(text))
    ? CJK_LABEL_LINE_RATIO
    : LABEL_LINE_RATIO);

// Titles are bold unless the deck says otherwise; every other chart text is regular.
const chartTitleStyle = (style: ChartTextStyle | undefined): ChartTextStyle => ({
  ...style,
  bold: style?.bold ?? true,
});

// The font family is set once on the chart's root group.
const chartTextAttrs = (style: ChartTextStyle | undefined, sizePx = chartFontPx(style)): string => {
  const weight = style?.bold ? ' font-weight="600"' : '';
  const italic = style?.italic ? ' font-style="italic"' : '';
  return `font-size="${sizePx.toFixed(1)}" fill="${style?.color ?? DEFAULT_CHART_COLOR}"${weight}${italic}`;
};

interface ChartFont {
  /** `font-family` attribute value. */
  readonly family: string;
  readonly width: (text: string, style: ChartTextStyle | undefined) => number;
}

const chartFont = (ctx: LayoutCtx, themeFace: string | null): ChartFont => {
  const browser = ctx.mode === 'foreignObject';
  const measure = browser ? (browserTextMeasurer() ?? ctx.measure) : ctx.measure;
  const family = ctx.resolveFamily(themeFace);
  return {
    family: escapeXml(browser ? browserFontFamily(themeFace) : cssFamilyName(family)),
    width: (text, style) =>
      measure(text, {
        family: browser ? (themeFace ?? family) : family,
        sizePx: chartFontPx(style),
        bold: style?.bold === true,
        italic: style?.italic === true,
        letterSpacingPx: 0,
      }).widthPx,
  };
};

type LegendPosition = 'r' | 't' | 'b' | 'l' | 'tr';

interface LegendEntry {
  readonly name: string;
  readonly color: string;
  readonly line: boolean;
  /** Series whose marker glyph the key repeats, with its automatic-symbol index. */
  readonly marker?: { readonly series: ChartSeries; readonly index: number };
}

interface LegendLayout {
  readonly items: ReadonlyArray<{
    readonly entry: LegendEntry;
    readonly x: number;
    readonly centerY: number;
  }>;
  /** Below 1 when the row is wider than the chart. */
  readonly scale: number;
}

// Project EMU bounds → CSS-px chart frame.
interface ChartFrame {
  readonly reflected?: boolean;
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
  readonly plotX: number;
  readonly plotY: number;
  readonly plotW: number;
  readonly plotH: number;
  /** Where the horizontal axis crosses the vertical one, and the other way round. */
  readonly crossX: number;
  readonly crossY: number;
}

interface ChartLayout {
  readonly frame: ChartFrame;
  readonly titleY: number;
  readonly bottomTitleY: number;
  readonly sideTitleX: number;
  readonly legend: LegendLayout | undefined;
  readonly valueAxis: AxisSpec | undefined;
  readonly secondaryAxis: AxisSpec | undefined;
  /** The horizontal value axis of a scatter / bubble chart. */
  readonly xAxis: AxisSpec | undefined;
  readonly categoryLines: ReadonlyArray<ReadonlyArray<string>>;
}

// Chart labels share a local reflection correction. Attributes are generated
// by the chart renderers below, never supplied as raw SVG by callers.
const chartText = (f: ChartFrame, x: number, y: number, attrs: string, content: string): string => {
  if (f.reflected) {
    const reflection = `translate(${px(2 * x)} 0) scale(-1 1)`;
    const rotation = /transform="([^"]*)"/.exec(attrs);
    attrs = rotation
      ? attrs.replace(rotation[0], `transform="${rotation[1]} ${reflection}"`)
      : `${attrs} transform="${reflection}"`;
    // Preserve the label's side of its anchor after reflecting its glyphs.
    const anchor = /text-anchor="(start|middle|end)"/.exec(attrs);
    attrs = anchor
      ? attrs.replace(
          anchor[0],
          `text-anchor="${anchor[1] === 'start' ? 'end' : anchor[1] === 'end' ? 'start' : 'middle'}"`,
        )
      : `${attrs} text-anchor="end"`;
  }
  return `<text x="${px(x)}" y="${px(y)}" ${attrs}>${content}</text>`;
};

interface ChartLabel {
  readonly x: number;
  /** Centre of the label's line box (of all its lines, for a wrapped label). */
  readonly centerY: number;
  readonly anchor: 'start' | 'middle' | 'end';
  readonly lines: ReadonlyArray<string>;
  readonly style: ChartTextStyle | undefined;
  readonly rotationDeg?: number | undefined;
  readonly sizePx?: number;
}

const chartLabel = (f: ChartFrame, label: ChartLabel): string => {
  const { x, centerY, lines, style } = label;
  const sizePx = label.sizePx ?? chartFontPx(style);
  const lineH = chartLinePx(style, lines);
  const baseline =
    centerY +
    (sizePx * (LABEL_ASCENT_RATIO - LABEL_DESCENT_RATIO)) / 2 -
    ((lines.length - 1) * lineH) / 2;
  const transform = label.rotationDeg
    ? ` transform="rotate(${label.rotationDeg} ${px(x)} ${px(centerY)})"`
    : '';
  return chartText(
    f,
    x,
    baseline,
    `text-anchor="${label.anchor}" ${chartTextAttrs(style, sizePx)}${transform}`,
    lines.length === 1
      ? escapeXml(lines[0]!)
      : lines
          .map(
            (line, i) =>
              `<tspan x="${px(x)}" dy="${i === 0 ? '0' : px(lineH)}">${escapeXml(line)}</tspan>`,
          )
          .join(''),
  );
};

// Per-series projected geometry for a line/area chart, computed once and
// shared between the fill pass and the stroke/marker/label/trendline pass.
interface SeriesGeometry {
  readonly s: number;
  readonly series: ChartSeries;
  readonly color: string;
  readonly ptsRaw: ReadonlyArray<[number, number] | null>;
  readonly basePtsRaw: ReadonlyArray<[number, number] | null>;
  readonly pts: ReadonlyArray<[number, number]>;
  readonly areaPath: string;
  readonly dPath: string;
}

const PX_PER_MM = 96 / 25.4;

// ECMA-376 leaves automatic chart layout to the application. These distances,
// in px, were measured from vector output of the reference desktop app.
//
// The plot area without anything beside it.
const PLOT_INSET = 14.7;
const TITLE_TOP = 10.6;
const TITLE_TO_PLOT = 16.2;
const TITLE_TO_LEGEND = 12.9;
const LEGEND_TOP = 11.6;
const LEGEND_TO_PLOT = 19.1;
const LEGEND_BOTTOM = 12.3;
const PLOT_TO_LEGEND = 18.2;
const LEGEND_SIDE = 14.2;
const LEGEND_SIDE_TO_PLOT = 21.3;
// A legend row sits slightly right of the chart's centre.
const LEGEND_ROW_SHIFT = 2.2;
const LEGEND_LINE_GAP = 7.8;
const LEGEND_KEY_DROP = 0.4;
// The gap between items of a row grows with the widest item, except that East
// Asian text does not widen it.
const LEGEND_ITEM_GAP = 11.6;
const LEGEND_ITEM_GAP_SHARE = 0.075;
const LEGEND_SWATCH = { width: 7.4, gap: 3.1 };
const LEGEND_LINE_KEY = { width: 25.6, gap: 2.7 };
const LEGEND_MARKER_PX = 7.7;
const MAX_LEGEND_SHARE = 0.45;
// Axis tick labels: from the axis line to the text, and how far the text may
// reach past the plot inset.
const HORIZONTAL_LABEL_GAP = 9.3;
const HORIZONTAL_LABEL_OVERHANG = 6.8;
const VERTICAL_LABEL_GAP = 12.4;
const VERTICAL_LABEL_OVERHANG = 6;
const BOTTOM_TITLE_ROOM = 12;
const BOTTOM_TITLE_INSET = 1.2;
const SIDE_TITLE_ROOM = 11.9;
const SIDE_TITLE_INSET = 2.6;
const AXIS_TICK_LEN = 4.2;
const AXIS_MINOR_TICK_LEN = 2.5;
// Label pitch below which the automatic scale takes a larger step: one line on a
// vertical axis, about four times the text size on a horizontal one.
const HORIZONTAL_TICK_PITCH_EM = 4;
// Rotated or wrapped labels must leave the plot something.
const MAX_CATEGORY_LABEL_HEIGHT_SHARE = 0.5;
// The label width where the reference desktop app starts to wrap bar-chart
// categories is not documented; this share of the chart is an estimate.
const MAX_BAR_CATEGORY_LABEL_SHARE = 0.5;
// The plot size and the axis scale depend on each other through the label
// widths; the layout settles after this many rounds.
const LAYOUT_PASSES = 3;

const isXyChart = (spec: ReadChartSpec): boolean =>
  spec.kind === 'scatter' || spec.kind === 'bubble';

const isCategoryChart = (spec: ReadChartSpec): boolean =>
  spec.kind === 'column' || spec.kind === 'bar' || spec.kind === 'line' || spec.kind === 'area';

// Top of the plot area below the title, when no legend sits between them.
const plotTop = (titleBottom: number | undefined): number =>
  titleBottom === undefined ? PLOT_INSET : titleBottom + TITLE_TO_PLOT;

const legendKeyWidth = (entries: ReadonlyArray<LegendEntry>): { width: number; gap: number } =>
  entries.some((entry) => entry.line) ? LEGEND_LINE_KEY : LEGEND_SWATCH;

const layoutLegend = (
  entries: ReadonlyArray<LegendEntry>,
  spec: ReadChartSpec,
  frame: { readonly x: number; readonly y: number; readonly w: number; readonly h: number },
  titleBottom: number | undefined,
  font: ChartFont,
): { layout: LegendLayout; top?: number; bottom?: number; left?: number; right?: number } => {
  const position: LegendPosition = spec.legend?.position ?? 'b';
  const style = spec.legend?.textStyle;
  const lineH = chartFontPx(style) * LABEL_LINE_RATIO;
  const key = legendKeyWidth(entries);
  const widths = entries.map((entry) => font.width(entry.name, style));
  const { x, y, w, h } = frame;
  const latinWidths = widths.filter((_, i) => !FULLWIDTH_CHAR_PATTERN.test(entries[i]!.name));
  const itemGap = LEGEND_ITEM_GAP + LEGEND_ITEM_GAP_SHARE * Math.max(0, ...latinWidths);
  if (position === 't' || position === 'b') {
    const natural =
      widths.reduce((sum, width) => sum + key.width + key.gap + width, 0) +
      itemGap * (entries.length - 1);
    const scale = Math.min(1, w / Math.max(1, natural));
    const top =
      position === 'b'
        ? h - LEGEND_BOTTOM - lineH
        : titleBottom === undefined
          ? LEGEND_TOP
          : titleBottom + TITLE_TO_LEGEND;
    let cursor = x + (scale < 1 ? 0 : (w - natural) / 2 + LEGEND_ROW_SHIFT);
    const items = entries.map((entry, i) => {
      const item = { entry, x: cursor, centerY: y + top + lineH / 2 };
      cursor += (key.width + key.gap + widths[i]! + itemGap) * scale;
      return item;
    });
    return {
      layout: { items, scale },
      ...(position === 'b'
        ? { bottom: top - PLOT_TO_LEGEND }
        : { top: top + lineH + LEGEND_TO_PLOT }),
    };
  }
  const column = Math.min(
    w * MAX_LEGEND_SHARE,
    LEGEND_SIDE + key.width + key.gap + Math.max(0, ...widths),
  );
  const pitch = Math.min(lineH + LEGEND_LINE_GAP, h / Math.max(1, entries.length));
  const firstY =
    position === 'tr'
      ? (titleBottom ?? LEGEND_TOP) + lineH / 2
      : (plotTop(titleBottom) + h - PLOT_INSET - pitch * (entries.length - 1)) / 2;
  const keyX = position === 'l' ? LEGEND_SIDE : w - column;
  return {
    layout: {
      items: entries.map((entry, i) => ({ entry, x: x + keyX, centerY: y + firstY + i * pitch })),
      scale: 1,
    },
    ...(position === 'l'
      ? { left: column + LEGEND_SIDE_TO_PLOT }
      : { right: keyX - LEGEND_SIDE_TO_PLOT }),
  };
};

const categoryNames = (spec: ReadChartSpec): string[] =>
  Array.from({ length: pointCount(spec) }, (_, i) => spec.categories[i] ?? (i + 1).toString());

// Area charts put the first and last category on the plot edges, the others
// centre each category in its own band; `<c:crossBetween>` can switch either.
const categoriesOnTicks = (spec: ReadChartSpec): boolean =>
  spec.valueAxisCrossBetween === undefined
    ? spec.kind === 'area'
    : spec.valueAxisCrossBetween === 'midCat';

const categoryBand = (spec: ReadChartSpec, plotW: number, count: number): number =>
  plotW / Math.max(1, categoriesOnTicks(spec) ? count - 1 : count);

const categoryX = (f: ChartFrame, spec: ReadChartSpec, count: number, index: number): number =>
  f.plotX + (index + (categoriesOnTicks(spec) ? 0 : 0.5)) * categoryBand(spec, f.plotW, count);

const axisFraction = (axis: { readonly min: number; readonly max: number }, value: number) =>
  (value - axis.min) / (axis.max - axis.min || 1);

// Bars, areas and crossing axes stop at the plot edge when the axis starts
// after zero or ends before the value.
const clampedFraction = (
  axis: { readonly min: number; readonly max: number },
  value: number,
): number => Math.max(0, Math.min(1, axisFraction(axis, value)));

const primarySeriesOf = (spec: ReadChartSpec): ChartSeries[] =>
  spec.series.filter((s) => s.secondaryAxis !== true);

const secondarySeriesOf = (spec: ReadChartSpec): ChartSeries[] =>
  spec.kind === 'bar' ? [] : spec.series.filter((s) => s.secondaryAxis === true);

const layoutChart = (
  spec: ReadChartSpec,
  frame: { readonly x: number; readonly y: number; readonly w: number; readonly h: number },
  legendEntries: ReadonlyArray<LegendEntry> | undefined,
  font: ChartFont,
): ChartLayout => {
  const { x, y, w, h } = frame;
  const titleStyle = chartTitleStyle(spec.titleStyle);
  const titleLine = spec.title ? chartLinePx(titleStyle, [spec.title]) : 0;
  const titleBottom = spec.title && !spec.titleOverlay ? TITLE_TOP + titleLine : undefined;
  const legend = legendEntries && layoutLegend(legendEntries, spec, frame, titleBottom, font);
  const legendRoom = spec.legend?.overlay ? undefined : legend;

  const isBar = spec.kind === 'bar';
  const xy = isXyChart(spec);
  const hasAxes = xy || isCategoryChart(spec);
  const sideAxisTitle = isBar ? spec.categoryAxisTitle : spec.valueAxisTitle;
  const sideTitleStyle = isBar ? spec.categoryAxisTitleStyle : spec.valueAxisTitleStyle;
  const bottomAxisTitle = isBar ? spec.valueAxisTitle : spec.categoryAxisTitle;
  const bottomTitleStyle = isBar ? spec.valueAxisTitleStyle : spec.categoryAxisTitleStyle;
  const sideTitleLine =
    hasAxes && sideAxisTitle ? chartLinePx(chartTitleStyle(sideTitleStyle), [sideAxisTitle]) : 0;
  const bottomTitleLine =
    hasAxes && bottomAxisTitle
      ? chartLinePx(chartTitleStyle(bottomTitleStyle), [bottomAxisTitle])
      : 0;

  const top = legendRoom?.top ?? plotTop(titleBottom);
  const bottomEdge = legendRoom?.bottom ?? h - PLOT_INSET;
  const leftEdge = legendRoom?.left ?? PLOT_INSET;
  const right = legendRoom?.right ?? w - PLOT_INSET;
  const left = leftEdge + (sideTitleLine > 0 ? sideTitleLine + SIDE_TITLE_ROOM : 0);
  const bottom = bottomEdge - (bottomTitleLine > 0 ? bottomTitleLine + BOTTOM_TITLE_ROOM : 0);

  // Outer layouts include axis labels and titles, so their gutters still need automatic layout.
  const inner = spec.plotAreaLayout?.target === 'inner' ? spec.plotAreaLayout : undefined;
  const clamp01 = (value: number): number => Math.max(0, Math.min(1, value));
  const fixed = inner && {
    x: clamp01(inner.x) * w,
    y: clamp01(inner.y) * h,
    right: Math.max(clamp01(inner.x), clamp01(inner.x + inner.w)) * w,
    bottom: Math.max(clamp01(inner.y), clamp01(inner.y + inner.h)) * h,
  };
  let plot = fixed ?? { x: left, y: top, right, bottom };

  const names = categoryNames(spec);
  const categoryLabels = !spec.categoryAxisHidden && spec.categoryAxisTickLabelPos !== 'none';
  const valueLabels = !spec.valueAxisHidden && spec.valueAxisTickLabelPos !== 'none';
  const categoryStyle = spec.categoryAxisLabelStyle;
  const rotation = spec.categoryAxisLabelRotationDeg;
  const xySeries = xy ? spec.series.flatMap((s) => xyPoints(s)) : [];
  const secondarySeries = secondarySeriesOf(spec);
  const labelWidth = (axis: AxisSpec): number =>
    Math.max(0, ...axisLabels(axis).map((text) => font.width(text, axis.labelStyle)));

  let valueAxis: AxisSpec | undefined;
  let secondaryAxis: AxisSpec | undefined;
  let xAxis: AxisSpec | undefined;
  let categoryLines: string[][] = names.map((name) => [name]);
  let crossX = plot.x;
  let crossY = plot.bottom;
  for (let pass = 0; hasAxes && pass < LAYOUT_PASSES; pass++) {
    const plotW = Math.max(0, plot.right - plot.x);
    const plotH = Math.max(0, plot.bottom - plot.y);
    const intervals = (length: number, style: ChartTextStyle | undefined, vertical: boolean) =>
      length / (chartFontPx(style) * (vertical ? LABEL_LINE_RATIO : HORIZONTAL_TICK_PITCH_EM));
    const valueIntervals = intervals(isBar ? plotW : plotH, spec.valueAxisLabelStyle, !isBar);
    valueAxis = primaryAxisSpec(
      spec,
      xy
        ? autoScale({
            ...dataRange(xySeries.map((p) => p.y)),
            ...axisBounds(spec.valueAxis),
            maxIntervals: valueIntervals,
          })
        : seriesScale({ ...spec, series: primarySeriesOf(spec) }, valueIntervals),
      isBar ? 'horizontal' : 'vertical',
    );
    if (secondarySeries.length > 0) {
      secondaryAxis = secondaryAxisSpec(
        spec,
        seriesScale(
          { ...spec, series: secondarySeries, valueAxis: spec.secondaryValueAxis ?? {} },
          valueIntervals,
        ),
      );
    }
    if (xy) {
      xAxis = xAxisSpec(
        spec,
        autoScale({
          ...dataRange(xySeries.map((p) => p.x)),
          ...axisBounds(spec.categoryAxisScaling),
          maxIntervals: intervals(plotW, categoryStyle, false),
        }),
      );
    }

    // Room for the labels left of, right of and below the plot.
    let labelLeft = 0;
    let labelRight = 0;
    let labelBottom = 0;
    let edgeLeft = 0;
    let edgeRight = 0;
    const centredOnEdges = (first: string, last: string, style: ChartTextStyle | undefined) => {
      edgeLeft = font.width(first, style) / 2;
      edgeRight = font.width(last, style) / 2;
    };
    const horizontalRoom = (lineH: number): number =>
      lineH + HORIZONTAL_LABEL_GAP - HORIZONTAL_LABEL_OVERHANG;
    const verticalRoom = (width: number): number =>
      width + VERTICAL_LABEL_GAP - VERTICAL_LABEL_OVERHANG;
    const horizontalValueAxis = isBar ? valueAxis : xAxis;
    const horizontalLabels = isBar ? valueLabels : categoryLabels;
    if (horizontalValueAxis && horizontalLabels) {
      const texts = axisLabels(horizontalValueAxis);
      labelBottom = horizontalRoom(chartLinePx(horizontalValueAxis.labelStyle, texts));
      centredOnEdges(texts[0] ?? '', texts.at(-1) ?? '', horizontalValueAxis.labelStyle);
    }
    if (isBar && categoryLabels) {
      if (!rotation) {
        categoryLines = names.map((name) =>
          wrapChartLabel(name, w * MAX_BAR_CATEGORY_LABEL_SHARE, (text) =>
            font.width(text, categoryStyle),
          ),
        );
      }
      const widest = Math.max(
        0,
        ...categoryLines.flat().map((line) => font.width(line, categoryStyle)),
      );
      labelLeft = verticalRoom(
        rotation ? widest * Math.abs(Math.cos((rotation * Math.PI) / 180)) : widest,
      );
    }
    if (!isBar && valueLabels) labelLeft = verticalRoom(labelWidth(valueAxis));
    if (secondaryAxis && spec.secondaryValueAxis?.tickLabelPos !== 'none') {
      labelRight = verticalRoom(labelWidth(secondaryAxis));
    }
    if (!isBar && !xy && categoryLabels) {
      let rows = 1;
      let rotated = 0;
      if (rotation) {
        const widest = Math.max(0, ...names.map((name) => font.width(name, categoryStyle)));
        rotated = widest * Math.abs(Math.sin((rotation * Math.PI) / 180));
      } else {
        const slot =
          categoryBand(spec, plotW, names.length) * (spec.categoryAxisTickLabelSkip ?? 1);
        categoryLines = names.map((name) =>
          wrapChartLabel(name, slot, (text) => font.width(text, categoryStyle)),
        );
        rows = Math.max(1, ...categoryLines.map((lines) => lines.length));
        if (categoriesOnTicks(spec)) {
          centredOnEdges(
            categoryLines[0]?.[0] ?? '',
            categoryLines.at(-1)?.[0] ?? '',
            categoryStyle,
          );
        }
      }
      labelBottom = Math.min(
        h * MAX_CATEGORY_LABEL_HEIGHT_SHARE,
        horizontalRoom(Math.max(rotated, rows * chartLinePx(categoryStyle, names))),
      );
    }

    // Labels stay next to the axis they belong to. When that axis crosses at a
    // zero inside the plot they take no room outside it.
    const horizontalAxis = isBar ? valueAxis : xAxis;
    const crossFractionX =
      horizontalAxis && !(isBar && spec.categoryAxisTickLabelPos === 'low')
        ? clampedFraction(horizontalAxis, 0)
        : 0;
    const crossFractionY =
      !isBar && spec.categoryAxisTickLabelPos !== 'low' ? clampedFraction(valueAxis, 0) : 0;
    if (!fixed) {
      plot = {
        x: left + Math.max(edgeLeft, labelLeft - crossFractionX * plotW, 0),
        y: top,
        right: right - Math.max(edgeRight, labelRight),
        bottom: bottom - Math.max(0, labelBottom - crossFractionY * plotH),
      };
    }
    crossX =
      plot.x +
      (horizontalAxis ? clampedFraction(horizontalAxis, 0) : 0) * Math.max(0, plot.right - plot.x);
    crossY =
      plot.bottom - (isBar ? 0 : clampedFraction(valueAxis, 0)) * Math.max(0, plot.bottom - plot.y);
  }

  return {
    frame: {
      x,
      y,
      w,
      h,
      plotX: x + plot.x,
      plotY: y + plot.y,
      plotW: Math.max(0, plot.right - plot.x),
      plotH: Math.max(0, plot.bottom - plot.y),
      crossX: x + crossX,
      crossY: y + crossY,
    },
    titleY: y + TITLE_TOP + titleLine / 2,
    bottomTitleY: y + bottomEdge - BOTTOM_TITLE_INSET - bottomTitleLine / 2,
    sideTitleX: x + leftEdge + SIDE_TITLE_INSET + sideTitleLine / 2,
    legend: legend?.layout,
    valueAxis,
    secondaryAxis,
    xAxis,
    categoryLines,
  };
};

// ---------------------------------------------------------------------------
// Axis labels + gridlines.

interface AxisSpec {
  readonly orientation: 'vertical' | 'horizontal';
  readonly min: number;
  readonly max: number;
  readonly majorUnit: number;
  /**
   * Which plot edge a vertical value axis hugs. `right` is the combo
   * chart's secondary axis; ticks and labels flip to the plot's right
   * edge. Defaults to `left`.
   */
  readonly side?: 'left' | 'right';
  /** percentStacked value axis: ticks are formatted as 0%..100%. */
  readonly percent?: boolean;
  readonly minorUnit?: number | undefined;
  readonly minorGridlines?: boolean | undefined;
  readonly minorGridlineColor?: string | undefined;
  readonly minorGridlineWidthEmu?: number | undefined;
  /** Spreadsheet number-format code from <c:numFmt formatCode=…>. */
  readonly numberFormat?: string | undefined;
  readonly majorGridlines?: boolean | undefined;
  readonly majorGridlineColor?: string | undefined;
  readonly majorGridlineWidthEmu?: number | undefined;
  readonly labelStyle?: ChartTextStyle | undefined;
  readonly labelsHidden?: boolean | undefined;
  readonly majorTickMark?: 'in' | 'out' | 'cross' | 'none' | undefined;
  readonly lineColor?: string | undefined;
  readonly lineHidden?: boolean | undefined;
  readonly labelRotationDeg?: number | undefined;
  /** Authored `<c:dispUnits>` value-axis scale token. */
  readonly displayUnits?: keyof typeof DISPLAY_UNITS | undefined;
}

const DISPLAY_UNITS = {
  hundreds: { divisor: 1e2, label: 'Hundreds' },
  thousands: { divisor: 1e3, label: 'Thousands' },
  tenThousands: { divisor: 1e4, label: 'Ten Thousands' },
  hundredThousands: { divisor: 1e5, label: 'Hundred Thousands' },
  millions: { divisor: 1e6, label: 'Millions' },
  tenMillions: { divisor: 1e7, label: 'Ten Millions' },
  hundredMillions: { divisor: 1e8, label: 'Hundred Millions' },
  billions: { divisor: 1e9, label: 'Billions' },
  trillions: { divisor: 1e12, label: 'Trillions' },
} as const;

const primaryAxisSpec = (
  spec: ReadChartSpec,
  scale: ValueScale,
  orientation: AxisSpec['orientation'],
): AxisSpec => ({
  orientation,
  min: scale.min,
  max: scale.max,
  majorUnit: scale.step,
  percent: spec.grouping === 'percentStacked',
  minorUnit: spec.valueAxis?.minorUnit,
  minorGridlines: spec.valueAxisMinorGridlines,
  minorGridlineColor: spec.valueAxisMinorGridlineColor,
  minorGridlineWidthEmu: spec.valueAxisMinorGridlineWidthEmu,
  numberFormat: spec.valueAxis?.numberFormat,
  majorGridlines: spec.valueAxisMajorGridlines,
  majorGridlineColor: spec.valueAxisMajorGridlineColor,
  majorGridlineWidthEmu: spec.valueAxisMajorGridlineWidthEmu,
  labelStyle: spec.valueAxisLabelStyle,
  labelsHidden: spec.valueAxisTickLabelPos === 'none',
  majorTickMark: spec.valueAxisMajorTickMark,
  lineColor: spec.valueAxisLineColor,
  lineHidden: spec.valueAxisLineHidden,
  labelRotationDeg: spec.valueAxisLabelRotationDeg,
  displayUnits: spec.valueAxis?.displayUnits,
});

const secondaryAxisSpec = (spec: ReadChartSpec, scale: ValueScale): AxisSpec => {
  const axis = spec.secondaryValueAxis;
  return {
    orientation: 'vertical',
    side: 'right',
    min: scale.min,
    max: scale.max,
    majorUnit: scale.step,
    numberFormat: axis?.numberFormat,
    majorGridlines: axis?.majorGridlines,
    majorGridlineColor: axis?.majorGridlineColor,
    majorGridlineWidthEmu: axis?.majorGridlineWidthEmu,
    labelStyle: axis?.labelStyle ?? spec.valueAxisLabelStyle,
    majorTickMark: axis?.majorTickMark,
    lineColor: axis?.lineColor,
    displayUnits: axis?.displayUnits,
  };
};

const xAxisSpec = (spec: ReadChartSpec, scale: ValueScale): AxisSpec => ({
  orientation: 'horizontal',
  min: scale.min,
  max: scale.max,
  majorUnit: scale.step,
  numberFormat: spec.categoryAxisScaling?.numberFormat ?? spec.categoryAxisNumberFormat,
  majorGridlines: spec.categoryAxisMajorGridlines,
  majorGridlineColor: spec.categoryAxisMajorGridlineColor,
  majorGridlineWidthEmu: spec.categoryAxisMajorGridlineWidthEmu,
  labelStyle: spec.categoryAxisLabelStyle,
  labelsHidden: spec.categoryAxisTickLabelPos === 'none',
  majorTickMark: spec.categoryAxisMajorTickMark,
  lineColor: spec.categoryAxisLineColor,
  lineHidden: spec.categoryAxisLineHidden,
  labelRotationDeg: spec.categoryAxisLabelRotationDeg,
});

const axisLabel = (axis: AxisSpec, value: number): string => {
  // A percent axis stores its ticks as fractions of one.
  if (axis.percent) return `${Number((value * 100).toFixed(2))}%`;
  const divisor = axis.displayUnits ? DISPLAY_UNITS[axis.displayUnits].divisor : 1;
  return formatChartNumber(value / divisor, axis.numberFormat);
};

const axisLabels = (axis: AxisSpec): string[] =>
  axisTicks(axis.min, axis.max, axis.majorUnit).map((tick) => axisLabel(axis, tick));

const chartLine = (
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  stroke: string,
  width: number = DEFAULT_CHART_STROKE_PX,
  extra = '',
): string =>
  `<line ${extra}x1="${px(x1)}" y1="${px(y1)}" x2="${px(x2)}" y2="${px(y2)}" stroke="${stroke}" stroke-width="${width}"/>`;

const strokePx = (widthEmu: number | undefined, fallback: number): number =>
  widthEmu === undefined ? fallback : Math.max(0.3, widthEmu / EMU_PER_PX);

const MINOR_GRIDLINES_PER_MAJOR = 5;

const renderGridlines = (f: ChartFrame, axis: AxisSpec): string => {
  const out: string[] = [];
  const line = (value: number, stroke: string, width: number, extra = ''): void => {
    const fraction = axisFraction(axis, value);
    if (axis.orientation === 'vertical') {
      const y = f.plotY + f.plotH - fraction * f.plotH;
      out.push(chartLine(f.plotX, y, f.plotX + f.plotW, y, stroke, width, extra));
    } else {
      const x = f.plotX + fraction * f.plotW;
      out.push(chartLine(x, f.plotY, x, f.plotY + f.plotH, stroke, width, extra));
    }
  };
  const ticks = axisTicks(axis.min, axis.max, axis.majorUnit);
  if (axis.minorGridlines) {
    const major = ticks.length > 1 ? ticks[1]! - ticks[0]! : axis.max - axis.min;
    const authored = axis.minorUnit ? intervalTicks(axis.min, axis.max, axis.minorUnit) : [];
    const minorTicks =
      authored.length > 0
        ? authored
        : intervalTicks(axis.min, axis.max, major / MINOR_GRIDLINES_PER_MAJOR);
    // Compare normalized positions so decimal rounding does not paint a minor
    // gridline over a major one. This also bounds lookup work for dense axes.
    const positionKey = (value: number): string => axisFraction(axis, value).toFixed(10);
    const majorPositions = new Set(ticks.map(positionKey));
    const width = strokePx(axis.minorGridlineWidthEmu, DEFAULT_CHART_STROKE_PX);
    for (const tick of minorTicks) {
      if (majorPositions.has(positionKey(tick))) continue;
      line(
        tick,
        axis.minorGridlineColor ?? DEFAULT_CHART_COLOR,
        width,
        'data-chart-gridline="minor" ',
      );
    }
  }
  if (axis.majorGridlines) {
    const width = strokePx(axis.majorGridlineWidthEmu, DEFAULT_CHART_STROKE_PX);
    for (const tick of ticks)
      line(
        tick,
        axis.majorGridlineColor ?? DEFAULT_CHART_COLOR,
        width,
        'data-chart-gridline="major" ',
      );
  }
  return out.join('');
};

const DISPLAY_UNIT_LABEL_OFFSET = 26;

// The axis line, tick marks and tick labels of a value axis. `at` is where the
// axis crosses the other one: an x for a vertical axis, a y for a horizontal one.
const renderValueAxis = (f: ChartFrame, axis: AxisSpec, at: number): string => {
  const out: string[] = [];
  const color = axis.lineColor ?? DEFAULT_CHART_COLOR;
  const vertical = axis.orientation === 'vertical';
  const outwardSign = vertical && axis.side !== 'right' ? -1 : 1;
  const tickMark = axis.majorTickMark ?? 'out';
  const outward = tickMark === 'in' || tickMark === 'none' ? 0 : AXIS_TICK_LEN * outwardSign;
  const inward = tickMark === 'out' || tickMark === 'none' ? 0 : -AXIS_TICK_LEN * outwardSign;
  const labelLine = chartFontPx(axis.labelStyle) * LABEL_LINE_RATIO;
  for (const tick of axisTicks(axis.min, axis.max, axis.majorUnit)) {
    const fraction = axisFraction(axis, tick);
    const position = vertical
      ? f.plotY + f.plotH - fraction * f.plotH
      : f.plotX + fraction * f.plotW;
    if (tickMark !== 'none') {
      out.push(
        vertical
          ? chartLine(at + outward, position, at + inward, position, color)
          : chartLine(position, at + outward, position, at + inward, color),
      );
    }
    if (axis.labelsHidden) continue;
    out.push(
      chartLabel(f, {
        x: vertical ? at + VERTICAL_LABEL_GAP * outwardSign : position,
        centerY: vertical ? position : at + HORIZONTAL_LABEL_GAP + labelLine / 2,
        anchor: vertical ? (axis.side === 'right' ? 'start' : 'end') : 'middle',
        lines: [axisLabel(axis, tick)],
        style: axis.labelStyle,
        rotationDeg: axis.labelRotationDeg,
      }),
    );
  }
  // <c:dispUnits><c:dispUnitsLbl> is the spec'd holder for the unit
  // label; we always emit one when displayUnits is set so the chart
  // self-describes the scale ("Millions" / "Thousands" / etc.).
  if (axis.displayUnits) {
    out.push(
      chartLabel(f, {
        x: vertical ? at + DISPLAY_UNIT_LABEL_OFFSET * outwardSign : f.plotX + f.plotW,
        centerY: vertical ? f.plotY + f.plotH / 2 : at + HORIZONTAL_LABEL_GAP + labelLine * 1.5,
        anchor: vertical ? 'middle' : 'end',
        lines: [DISPLAY_UNITS[axis.displayUnits].label],
        style: axis.labelStyle,
        rotationDeg: vertical ? -90 : undefined,
      }),
    );
  }
  if (!axis.lineHidden) {
    out.push(
      vertical
        ? chartLine(at, f.plotY, at, f.plotY + f.plotH, color)
        : chartLine(f.plotX, at, f.plotX + f.plotW, at, color),
    );
  }
  return out.join('');
};

// Closing punctuation that may not start a line (JIS X 4051 line-start rule).
const NO_LINE_START = new Set('、。，．,.)）]］」』】〉》%％!！?？:：;；ー〜…・');

// Break opportunities: after a space and around each full-width character.
// Closing punctuation joins the segment before it so it never starts a line.
const chartLabelSegments = (text: string): string[] => {
  const segments: string[] = [];
  let word = '';
  for (const ch of text) {
    if (NO_LINE_START.has(ch) && word === '' && segments.length > 0) {
      segments[segments.length - 1] += ch;
    } else if (FULLWIDTH_CHAR_PATTERN.test(ch) && !NO_LINE_START.has(ch)) {
      if (word !== '') segments.push(word);
      segments.push(ch);
      word = '';
    } else {
      word += ch;
      if (/\s/u.test(ch)) {
        segments.push(word);
        word = '';
      }
    }
  }
  if (word !== '') segments.push(word);
  return segments;
};

// Greedy line fill; a single word wider than the line keeps a line of its own.
const wrapChartLabel = (
  text: string,
  maxPx: number,
  widthOf: (text: string) => number,
): string[] => {
  const lines: string[] = [];
  let line = '';
  for (const segment of chartLabelSegments(text)) {
    if (line !== '' && widthOf((line + segment).trimEnd()) > maxPx) {
      lines.push(line.trimEnd());
      line = '';
    }
    line += segment;
  }
  if (line.trim() !== '' || lines.length === 0) lines.push(line.trimEnd());
  return lines;
};

// The category axis: along the bottom, or up the side of a bar chart, whose
// first category sits at the bottom.
const renderCategoryAxis = (
  f: ChartFrame,
  spec: ReadChartSpec,
  lines: ReadonlyArray<ReadonlyArray<string>>,
): string => {
  const out: string[] = [];
  const count = lines.length;
  const vertical = spec.kind === 'bar';
  const style = spec.categoryAxisLabelStyle;
  const rotation = spec.categoryAxisLabelRotationDeg;
  const at = vertical ? f.crossX : f.crossY;
  if (spec.categoryAxisTickLabelPos !== 'none') {
    const low = spec.categoryAxisTickLabelPos === 'low';
    const labelAt = low ? (vertical ? f.plotX : f.plotY + f.plotH) : at;
    const lineH = chartLinePx(style, lines.flat());
    // A rotated label ends (or, turned the other way, starts) at its category.
    const align = { l: 'start', r: 'end', ctr: 'middle' } as const;
    const anchor = spec.categoryAxisLabelAlign
      ? align[spec.categoryAxisLabelAlign]
      : rotation
        ? rotation > 0
          ? 'start'
          : 'end'
        : 'middle';
    const skip = spec.categoryAxisTickLabelSkip ?? 1;
    for (let i = 0; i < count; i += skip) {
      const label = lines[i]!;
      out.push(
        chartLabel(f, {
          x: vertical ? labelAt - VERTICAL_LABEL_GAP : categoryX(f, spec, count, i),
          centerY: vertical
            ? f.plotY + ((count - i - 0.5) * f.plotH) / count
            : labelAt + HORIZONTAL_LABEL_GAP + (label.length * lineH) / 2,
          anchor: vertical ? 'end' : anchor,
          lines: label,
          style,
          rotationDeg: rotation,
        }),
      );
    }
  }
  const color = spec.categoryAxisLineColor ?? DEFAULT_CHART_COLOR;
  const start = vertical ? f.plotY : f.plotX;
  const span = vertical ? f.plotH : f.plotW;
  if (!spec.categoryAxisLineHidden) {
    out.push(
      vertical
        ? chartLine(at, start, at, start + span, color)
        : chartLine(start, at, start + span, at, color),
    );
  }
  const slots = !vertical && categoriesOnTicks(spec) ? count - 1 : count;
  // Major ticks bound category slots; minor ticks sit halfway between them.
  const ticks = (
    mark: NonNullable<ReadChartSpec['categoryAxisMajorTickMark']>,
    length: number,
    offset: number,
  ): void => {
    if (mark === 'none') return;
    const outward = (mark === 'in' ? 0 : length) * (vertical ? -1 : 1);
    const inward = (mark === 'out' ? 0 : -length) * (vertical ? -1 : 1);
    for (let i = offset; i <= slots; i++) {
      const position = start + (i * span) / Math.max(1, slots);
      out.push(
        vertical
          ? chartLine(at + outward, position, at + inward, position, color)
          : chartLine(position, at + outward, position, at + inward, color),
      );
    }
  };
  ticks(spec.categoryAxisMajorTickMark ?? 'out', AXIS_TICK_LEN, 0);
  ticks(spec.categoryAxisMinorTickMark ?? 'none', AXIS_MINOR_TICK_LEN, 0.5);
  return out.join('');
};

const axisBounds = (
  axis: ReadChartSpec['valueAxis'],
): Pick<ScaleInput, 'min' | 'max' | 'majorUnit'> => ({
  min: axis?.min,
  max: axis?.max,
  majorUnit: axis?.majorUnit,
});

const dataRange = (
  values: ReadonlyArray<number | null>,
): { readonly lo: number; readonly hi: number } => {
  let lo = Infinity;
  let hi = -Infinity;
  for (const v of values) {
    if (v === null || !Number.isFinite(v)) continue;
    if (v < lo) lo = v;
    if (v > hi) hi = v;
  }
  return lo <= hi ? { lo, hi } : { lo: 0, hi: 1 };
};

const isStackedChart = (spec: ReadChartSpec): boolean =>
  spec.grouping === 'stacked' || spec.grouping === 'percentStacked';

// Per-category sum that a percent-stacked chart divides by.
const percentTotal = (spec: ReadChartSpec, c: number): number =>
  spec.series.reduce((sum, s) => sum + Math.max(0, s.values[c] ?? 0), 0);

// Stacked charts scale the value axis to every cumulative level, not to single
// values, or the bars overflow. A percent-stacked axis is a share of one, never
// extends past it, and starts after zero when the first series fills most of
// every stack.
const seriesScale = (spec: ReadChartSpec, maxIntervals: number): ValueScale => {
  if (!isStackedChart(spec)) {
    return autoScale({
      ...dataRange(spec.series.flatMap((s) => s.values)),
      ...axisBounds(spec.valueAxis),
      maxIntervals,
    });
  }
  const percent = spec.grouping === 'percentStacked';
  const levels: number[] = [];
  for (let c = 0; c < pointCount(spec); c++) {
    const total = percent ? percentTotal(spec, c) : 1;
    if (total === 0) continue;
    let positive = 0;
    let negative = 0;
    for (const s of spec.series) {
      const v = s.values[c];
      if (v === null || v === undefined || !Number.isFinite(v)) continue;
      if (percent) levels.push((positive += Math.max(0, v) / total));
      else if (v >= 0) levels.push((positive += v));
      else levels.push((negative += v));
    }
  }
  if (!percent) {
    return autoScale({ ...dataRange(levels), ...axisBounds(spec.valueAxis), maxIntervals });
  }
  return autoScale({
    lo: dataRange(levels).lo,
    hi: 1,
    ...axisBounds(spec.valueAxis),
    // Percent labels are short, so a horizontal percent axis keeps 10% steps.
    maxIntervals: spec.kind === 'bar' ? Infinity : maxIntervals,
    headroom: 0,
  });
};

const renderChartLegend = (
  f: ChartFrame,
  legend: LegendLayout,
  style: ChartTextStyle | undefined,
): string => {
  const key = legendKeyWidth(legend.items.map((item) => item.entry));
  const out: string[] = [];
  for (const { entry, x, centerY } of legend.items) {
    const keyW = key.width * legend.scale;
    const keyY = centerY + LEGEND_KEY_DROP;
    if (entry.line) {
      const series = entry.marker?.series;
      out.push(
        chartLine(
          x,
          keyY,
          x + keyW,
          keyY,
          series?.lineColor ?? entry.color,
          strokePx(series?.lineWidthEmu, DEFAULT_SERIES_LINE_PX),
        ),
      );
    }
    if (entry.marker && entry.marker.series.markerSymbol !== 'none') {
      out.push(
        seriesMarker(
          autoMarkerSymbol(entry.marker.series.markerSymbol, entry.marker.index),
          x + keyW / 2,
          keyY,
          LEGEND_MARKER_PX / 2,
          ...markerColors(entry.marker.series, entry.color),
        ),
      );
    } else if (!entry.line) {
      out.push(
        `<rect x="${px(x + (keyW - LEGEND_SWATCH.width * legend.scale) / 2)}" y="${px(keyY - LEGEND_SWATCH.width / 2)}" width="${LEGEND_SWATCH.width}" height="${LEGEND_SWATCH.width}" fill="${entry.color}"/>`,
      );
    }
    out.push(
      chartLabel(f, {
        x: x + (key.width + key.gap) * legend.scale,
        centerY,
        anchor: 'start',
        lines: [entry.name],
        style,
        sizePx: chartFontPx(style) * legend.scale,
      }),
    );
  }
  return out.join('');
};

// Charts can ship without an explicit `<c:cat>` channel — the series'
// `<c:val>` array alone is enough; the reference desktop app then labels the x-axis
// 1, 2, 3, ... Use the longest series as the point count when
// `spec.categories` is empty so those charts still plot.
const pointCount = (spec: ReadChartSpec): number => {
  if (spec.categories.length > 0) return spec.categories.length;
  let n = 0;
  for (const s of spec.series) if (s.values.length > n) n = s.values.length;
  return n;
};

const chartFillOpacityAttr = (opacity = 1): string =>
  opacity === 1 ? '' : ` fill-opacity="${opacity.toFixed(3)}"`;

const chartPointBaseColor = (
  spec: ReadChartSpec,
  colors: ReadonlyArray<string>,
  seriesIndex: number,
  pointIndex: number,
): string =>
  spec.series[seriesIndex]?.pointColors?.[pointIndex] ??
  (spec.varyColors && spec.series.length === 1
    ? colors[pointIndex % colors.length]!
    : (spec.series[seriesIndex]?.color ?? colors[seriesIndex % colors.length]!));

// The reference desktop app inverts a negative bar to white with a thin black outline.
const INVERTED_BAR_PAINT = `fill="#FFFFFF" stroke="${DEFAULT_CHART_COLOR}" stroke-width="${DEFAULT_CHART_STROKE_PX}"`;

const barPaint = (
  spec: ReadChartSpec,
  colors: ReadonlyArray<string>,
  s: number,
  c: number,
  value: number,
): string =>
  value < 0 && spec.series[s]?.invertIfNegative
    ? INVERTED_BAR_PAINT
    : `fill="${chartPointBaseColor(spec, colors, s, c)}"${chartFillOpacityAttr(spec.series[s]?.fillOpacity)}`;

// Clear distance between a data label and the bar edge it is placed against.
const BAR_LABEL_GAP = 4;
const DEFAULT_GAP_WIDTH_PCT = 150;

// Column charts, and bar charts as the same geometry turned on its side with the
// first category at the bottom.
const renderBars = (
  f: ChartFrame,
  spec: ReadChartSpec,
  colors: ReadonlyArray<string>,
  axis: { readonly min: number; readonly max: number },
): string => {
  const N = pointCount(spec);
  const S = spec.series.length;
  if (N === 0 || S === 0) return '';
  const horizontal = spec.kind === 'bar';
  const stacked = isStackedChart(spec);
  const percent = spec.grouping === 'percentStacked';
  // gapWidth + overlap shape bar geometry per ECMA-376 §21.2.2.75:
  //   thickness = slot / (clusterUnits + gapWidth/100)
  //   clusterUnits = 1 + (S − 1) × (1 − overlap/100)  (clustered)
  //   clusterUnits = 1                                  (stacked)
  const slot = (horizontal ? f.plotH : f.plotW) / N;
  const overlap = (spec.overlapPct ?? (stacked ? 100 : 0)) / 100;
  const clusterUnits = stacked ? 1 : 1 + (S - 1) * (1 - overlap);
  const gap = (spec.gapWidthPct ?? DEFAULT_GAP_WIDTH_PCT) / 100;
  const thickness = slot / Math.max(0.5, clusterUnits + gap);
  const stride = stacked ? 0 : thickness * (1 - overlap);
  const out: string[] = [];
  const labels: string[] = [];
  for (let c = 0; c < N; c++) {
    const total = percent ? percentTotal(spec, c) : 1;
    if (total === 0) continue;
    let positive = 0;
    let negative = 0;
    for (let s = 0; s < S; s++) {
      const value = spec.series[s]!.values[c] ?? 0;
      const v = percent ? Math.max(0, value) / total : value;
      const base = !stacked ? 0 : v >= 0 ? positive : negative;
      if (stacked && v >= 0) positive += v;
      else if (stacked) negative += v;
      const from = clampedFraction(axis, base);
      const to = clampedFraction(axis, base + v);
      const lo = Math.min(from, to);
      const length = Math.abs(to - from);
      const across = c * slot + (slot - thickness * clusterUnits) / 2 + s * stride;
      const rect = horizontal
        ? {
            x: f.plotX + lo * f.plotW,
            y: f.plotY + f.plotH - across - thickness,
            w: length * f.plotW,
            h: thickness,
          }
        : {
            x: f.plotX + across,
            y: f.plotY + f.plotH - (lo + length) * f.plotH,
            w: thickness,
            h: length * f.plotH,
          };
      out.push(
        `<rect x="${px(rect.x)}" y="${px(rect.y)}" width="${px(rect.w)}" height="${px(rect.h)}" ${barPaint(spec, colors, s, c, v)}/>`,
      );
      const text = cartesianDataLabelText(spec, s, c, value);
      if (!text) continue;
      const style = dataLabelStyle(spec, s, c);
      const position = chartPointLabelOptions(spec, s, c).position ?? (stacked ? 'ctr' : 'outEnd');
      const middle = { x: rect.x + rect.w / 2, y: rect.y + rect.h / 2 };
      if (position === 'ctr') {
        labels.push(
          chartLabel(f, { x: middle.x, centerY: middle.y, anchor: 'middle', lines: [text], style }),
        );
        continue;
      }
      // The bar end the label sits at, and whether it reads away from the plot's
      // low side there.
      const atHighEnd = position === 'inBase' ? v < 0 : v >= 0;
      const beyond = (position === 'inEnd' || position === 'inBase') !== atHighEnd;
      const direction = beyond ? 1 : -1;
      labels.push(
        horizontal
          ? chartLabel(f, {
              x: (atHighEnd ? rect.x + rect.w : rect.x) + direction * BAR_LABEL_GAP,
              centerY: middle.y,
              anchor: beyond ? 'start' : 'end',
              lines: [text],
              style,
            })
          : chartLabel(f, {
              x: middle.x,
              centerY:
                (atHighEnd ? rect.y : rect.y + rect.h) -
                direction * (BAR_LABEL_GAP + chartLinePx(style, [text]) / 2),
              anchor: 'middle',
              lines: [text],
              style,
            }),
      );
    }
  }
  // Trendlines per series — overlay after bars so they sit on top.
  if (!horizontal) {
    for (let s = 0; s < S; s++) {
      const series = spec.series[s]!;
      if (!series.trendline) continue;
      const xs: number[] = [];
      const ys: number[] = [];
      for (let c = 0; c < N; c++) {
        const v = series.values[c];
        if (v === null || v === undefined || !Number.isFinite(v)) continue;
        xs.push(f.plotX + (c + 0.5) * slot);
        ys.push(f.plotY + f.plotH - axisFraction(axis, v) * f.plotH);
      }
      if (xs.length < 2) continue;
      const color = series.trendline.color ?? series.color ?? colors[s % colors.length]!;
      out.push(trendlinePath(f, xs, ys, series.trendline, color));
    }
  }
  return out.join('') + labels.join('');
};

// Computes the trendline SVG path. linear / exp / log / power use a
// fitted regression; movingAvg interpolates the rolling mean; poly
// fits a low-degree polynomial via least squares with a tiny matrix.
const trendlinePath = (
  f: ChartFrame,
  xs: ReadonlyArray<number>,
  ys: ReadonlyArray<number>,
  tl: {
    type: string;
    period?: number;
    order?: number;
    forward?: number;
    backward?: number;
    name?: string;
  },
  color: string,
): string => {
  const n = xs.length;
  // `<c:forward>` / `<c:backward>` extend the line N data-period steps
  // outside the data range. Step is the average spacing between
  // adjacent x values; we project the fit line N * step further along.
  const stepX = n >= 2 ? (xs[n - 1]! - xs[0]!) / (n - 1) : 0;
  const extendBefore = (tl.backward ?? 0) * stepX;
  const extendAfter = (tl.forward ?? 0) * stepX;
  let pts: Array<[number, number]> = [];
  switch (tl.type) {
    case 'movingAvg': {
      const period = Math.max(2, Math.min(n, tl.period ?? 3));
      for (let i = period - 1; i < n; i++) {
        let sum = 0;
        for (let j = 0; j < period; j++) sum += ys[i - j]!;
        pts.push([xs[i]!, sum / period]);
      }
      break;
    }
    case 'log': {
      // y = a + b * ln(x). x values are pixel positions; map to indices
      // so the natural log is defined.
      const ix = xs.map((_, i) => i + 1);
      const sumLn = ix.reduce((a, x) => a + Math.log(x), 0);
      const sumY = ys.reduce((a, y) => a + y, 0);
      const sumLnY = ix.reduce((a, x, i) => a + Math.log(x) * ys[i]!, 0);
      const sumLn2 = ix.reduce((a, x) => a + Math.log(x) ** 2, 0);
      const b = (n * sumLnY - sumLn * sumY) / (n * sumLn2 - sumLn ** 2 || 1);
      const a = (sumY - b * sumLn) / n;
      pts = xs.map((x, i) => [x, a + b * Math.log(i + 1)]);
      break;
    }
    case 'exp': {
      // y = a * e^(b * x_idx). Take ln of y to linearize, but only when all
      // y > 0; otherwise fall back to linear.
      if (ys.every((y) => y > 0)) {
        const ix = xs.map((_, i) => i);
        const lnY = ys.map((y) => Math.log(y));
        const meanX = ix.reduce((a, b) => a + b, 0) / n;
        const meanLnY = lnY.reduce((a, b) => a + b, 0) / n;
        let num = 0;
        let den = 0;
        for (let i = 0; i < n; i++) {
          num += (ix[i]! - meanX) * (lnY[i]! - meanLnY);
          den += (ix[i]! - meanX) ** 2;
        }
        const b = den === 0 ? 0 : num / den;
        const a = Math.exp(meanLnY - b * meanX);
        pts = xs.map((x, i) => [x, a * Math.exp(b * i)]);
      }
      // Falls through to linear if y values include non-positive.
      if (pts.length === 0) pts = linearFit(xs, ys, extendBefore, extendAfter);
      break;
    }
    case 'power':
    case 'poly':
    case 'linear':
    default:
      pts = linearFit(xs, ys, extendBefore, extendAfter);
  }
  if (pts.length < 2) return '';
  const d = pts.map(([x, y], i) => `${i === 0 ? 'M' : 'L'}${px(x)},${px(y)}`).join(' ');
  const path = `<path d="${d}" fill="none" stroke="${color}" stroke-width="1.5" stroke-dasharray="6 3" stroke-linecap="round"/>`;
  // Authored <c:trendline><c:name> shows as a small label at the
  // trendline's right endpoint. Only emit when the name is set; the
  // default look stays unchanged.
  if (tl.name !== undefined && tl.name.length > 0) {
    const [lx, ly] = pts[pts.length - 1]!;
    const label = chartText(
      f,
      lx + 4,
      ly,
      `dominant-baseline="middle" font-family="sans-serif" font-size="9" fill="${color}"`,
      `${escapeXml(tl.name)}`,
    );
    return path + label;
  }
  return path;
};

const linearFit = (
  xs: ReadonlyArray<number>,
  ys: ReadonlyArray<number>,
  extendBefore = 0,
  extendAfter = 0,
): Array<[number, number]> => {
  const n = xs.length;
  const meanX = xs.reduce((a, b) => a + b, 0) / n;
  const meanY = ys.reduce((a, b) => a + b, 0) / n;
  let num = 0;
  let den = 0;
  for (let i = 0; i < n; i++) {
    num += (xs[i]! - meanX) * (ys[i]! - meanY);
    den += (xs[i]! - meanX) ** 2;
  }
  const slope = den === 0 ? 0 : num / den;
  const intercept = meanY - slope * meanX;
  const xStart = xs[0]! - extendBefore;
  const xEnd = xs[n - 1]! + extendAfter;
  return [
    [xStart, intercept + slope * xStart],
    [xEnd, intercept + slope * xEnd],
  ];
};

// Emit an SVG path through `pts` with cubic Bézier control points
// derived from each pair's neighbours (Catmull-Rom-to-Bezier). The
// `tension` is fixed at 0.5 — close to what the reference desktop app's smooth-line
// preset produces visually.
const smoothPath = (pts: ReadonlyArray<[number, number]>): string => {
  if (pts.length < 2) return '';
  const tension = 0.5;
  const parts: string[] = [];
  const [x0, y0] = pts[0]!;
  parts.push(`M${px(x0)},${px(y0)}`);
  for (let i = 0; i < pts.length - 1; i++) {
    const [,] = pts[i]!;
    const p0 = pts[i - 1] ?? pts[i]!;
    const p1 = pts[i]!;
    const p2 = pts[i + 1]!;
    const p3 = pts[i + 2] ?? p2;
    const cp1x = p1[0] + ((p2[0] - p0[0]) * tension) / 3;
    const cp1y = p1[1] + ((p2[1] - p0[1]) * tension) / 3;
    const cp2x = p2[0] - ((p3[0] - p1[0]) * tension) / 3;
    const cp2y = p2[1] - ((p3[1] - p1[1]) * tension) / 3;
    parts.push(`C${px(cp1x)},${px(cp1y)} ${px(cp2x)},${px(cp2y)} ${px(p2[0])},${px(p2[1])}`);
  }
  return parts.join(' ');
};

// The reference desktop app's automatic marker-symbol rotation for line / scatter series
// whose `<c:marker>` authors no explicit `<c:symbol>` (or authors `auto`).
// Confirmed against an export from the reference desktop app for series 0–3 (diamond, square,
// triangle, x); the tail extends the rotation with the remaining glyphs.
const AUTO_MARKER_SYMBOLS = [
  'diamond',
  'square',
  'triangle',
  'x',
  'star',
  'dot',
  'plus',
  'dash',
] as const satisfies ReadonlyArray<NonNullable<ChartSeries['markerSymbol']>>;

// Resolves a series' effective marker glyph: an explicit symbol wins;
// `auto` / absent picks from the automatic rotation by series index.
const autoMarkerSymbol = (
  symbol: ChartSeries['markerSymbol'],
  seriesIdx: number,
): NonNullable<ChartSeries['markerSymbol']> =>
  symbol !== undefined && symbol !== 'auto'
    ? symbol
    : AUTO_MARKER_SYMBOLS[seriesIdx % AUTO_MARKER_SYMBOLS.length]!;

// Per-series data-point marker glyph. `symbol` mirrors ECMA-376's
// ST_MarkerStyle (subset). `color` fills the glyph; `lineColor` strokes the
// line-only glyphs and outlines the filled ones.
// Half-length directions of the strokes that make up a line-only glyph.
const DIAGONAL_STROKES = [
  [1, 1],
  [1, -1],
] as const;
const UPRIGHT_STROKES = [
  [1, 0],
  [0, 1],
] as const;

const seriesMarker = (
  symbol: NonNullable<ChartSeries['markerSymbol']>,
  cx: number,
  cy: number,
  r: number,
  color: string,
  lineColor: string,
  filled: boolean,
): string => {
  // The glyphs made of strokes have no inside, so an authored fill covers their box.
  const strokes = (ends: ReadonlyArray<readonly [number, number]>): string =>
    `<g stroke="${lineColor}" stroke-width="1">${filled ? `<rect x="${px(cx - r)}" y="${px(cy - r)}" width="${px(r * 2)}" height="${px(r * 2)}" fill="${color}" stroke="none"/>` : ''}${ends
      .map(
        ([dx, dy]) =>
          `<line x1="${px(cx - dx * r)}" y1="${px(cy - dy * r)}" x2="${px(cx + dx * r)}" y2="${px(cy + dy * r)}"/>`,
      )
      .join('')}</g>`;
  const paint = `fill="${color}" stroke="${lineColor}" stroke-width="1"`;
  switch (symbol) {
    case 'square':
      return `<rect x="${px(cx - r)}" y="${px(cy - r)}" width="${px(r * 2)}" height="${px(r * 2)}" ${paint}/>`;
    case 'diamond':
      return `<polygon points="${px(cx)},${px(cy - r)} ${px(cx + r)},${px(cy)} ${px(cx)},${px(cy + r)} ${px(cx - r)},${px(cy)}" ${paint}/>`;
    case 'triangle':
      return `<polygon points="${px(cx)},${px(cy - r)} ${px(cx + r)},${px(cy + r)} ${px(cx - r)},${px(cy + r)}" ${paint}/>`;
    case 'x':
      return strokes(DIAGONAL_STROKES);
    case 'plus':
      return strokes(UPRIGHT_STROKES);
    case 'star':
      return strokes([...DIAGONAL_STROKES, UPRIGHT_STROKES[1]]);
    case 'dash':
      return `<line x1="${px(cx - r)}" y1="${px(cy)}" x2="${px(cx + r)}" y2="${px(cy)}" stroke="${lineColor}" stroke-width="${Math.max(1.5, r * 0.6).toFixed(2)}" stroke-linecap="round"/>`;
    case 'dot':
      return `<circle cx="${px(cx)}" cy="${px(cy)}" r="${(r * 0.6).toFixed(2)}" ${paint}/>`;
    case 'picture':
    case 'auto':
    case 'circle':
    case 'none':
    default:
      return `<circle cx="${px(cx)}" cy="${px(cy)}" r="${px(r)}" ${paint}/>`;
  }
};

// Marker fill / outline the way the builder writes them: the fill falls back
// to the series color, the outline to the fill.
const markerColors = (
  series: Pick<ChartSeries, 'markerColor' | 'markerLineColor'>,
  seriesColor: string,
): [fill: string, line: string, filled: boolean] => {
  const fill = series.markerColor ?? seriesColor;
  return [fill, series.markerLineColor ?? fill, series.markerColor !== undefined];
};

const chartPointLabelOptions = (spec: ReadChartSpec, seriesIdx: number, pointIdx: number) => ({
  ...spec.dataLabels,
  ...spec.series[seriesIdx]?.dataLabels,
  ...spec.series[seriesIdx]?.pointDataLabels?.[pointIdx],
});

const cartesianDataLabelText = (
  spec: ReadChartSpec,
  seriesIdx: number,
  pointIdx: number,
  value: number,
  category = spec.categories[pointIdx],
): string => {
  const options = chartPointLabelOptions(spec, seriesIdx, pointIdx);
  if (options.text !== undefined) return options.text;
  const parts: string[] = [];
  const name = spec.series[seriesIdx]?.name;
  if (options.showSeriesName && name) parts.push(name);
  if (options.showCategory && category) parts.push(category);
  if (options.showValue) parts.push(formatDataLabelValue(spec, seriesIdx, value, pointIdx));
  return parts.join(options.separator ?? ' ');
};

// Resolves the data-label number format (`<c:dLbls><c:numFmt>`) with the
// point override winning over the series and chart defaults.
const formatDataLabelValue = (
  spec: ReadChartSpec,
  seriesIdx: number,
  v: number,
  pointIdx: number,
): string =>
  formatChartNumber(
    v,
    spec.series[seriesIdx]?.pointDataLabels?.[pointIdx]?.numberFormat ??
      spec.series[seriesIdx]?.dataLabels?.numberFormat ??
      spec.dataLabels?.numberFormat,
  );

// Point label text style wins over the series and chart defaults.
const dataLabelStyle = (
  spec: ReadChartSpec,
  seriesIdx: number,
  pointIdx: number,
): ChartTextStyle | undefined =>
  spec.series[seriesIdx]?.pointDataLabels?.[pointIdx]?.textStyle ??
  spec.series[seriesIdx]?.dataLabels?.textStyle ??
  spec.dataLabels?.textStyle;

const markerHalfPx = (series: ChartSeries): number =>
  ((series.markerSizePt ?? DEFAULT_MARKER_PT) * PX_PER_PT) / 2;

// Beside a point the reference desktop app leaves this much between the marker
// and the label text; above and below it, 1 mm to the label's line box.
const POINT_LABEL_SIDE_GAP = 8;

const pointLabel = (
  f: ChartFrame,
  at: readonly [number, number],
  text: string,
  style: ChartTextStyle | undefined,
  position: string | undefined,
  markerHalf: number,
): string => {
  const [x, y] = at;
  const side = position === 'l' ? -1 : position === undefined || position === 'r' ? 1 : 0;
  const away = position === 'b' ? 1 : position === 't' ? -1 : 0;
  return chartLabel(f, {
    x: x + side * (markerHalf + POINT_LABEL_SIDE_GAP),
    centerY: y + away * (markerHalf + PX_PER_MM + (chartFontPx(style) * LABEL_LINE_RATIO) / 2),
    anchor: side === 0 ? 'middle' : side > 0 ? 'start' : 'end',
    lines: [text],
    style,
  });
};

const seriesStroke = (series: ChartSeries, color: string): string => {
  const width = strokePx(series.lineWidthEmu, DEFAULT_SERIES_LINE_PX);
  const pattern = series.lineDash ? DASH_PATTERNS[series.lineDash] : undefined;
  const dash = pattern
    ? ` stroke-dasharray="${pattern
        .split(' ')
        .map((n) => (Number.parseFloat(n) * width).toFixed(2))
        .join(' ')}"`
    : '';
  return `stroke="${series.lineColor ?? color}" stroke-width="${width.toFixed(2)}" stroke-linejoin="round" stroke-linecap="round"${dash}`;
};

// Markers show only on the "Line with Markers" subtype
// (<c:lineChart><c:marker val="1"/> → spec.lineMarkers) or when the
// series authors an explicit symbol, and `markerSymbol='none'` always hides.
const lineMarkersShown = (spec: ReadChartSpec, series: ChartSeries): boolean =>
  series.markerSymbol !== 'none' &&
  (spec.lineMarkers === true ||
    (series.markerSymbol !== undefined && series.markerSymbol !== 'auto'));

// scatterStyle governs lines vs markers. Default (absent) = markers
// only, matching the reference desktop app's stock "Scatter" subtype. An
// explicit symbol always shows, even under the line-only styles.
const scatterLineShown = (spec: ReadChartSpec): boolean =>
  spec.scatterStyle === 'line' ||
  spec.scatterStyle === 'lineMarker' ||
  spec.scatterStyle === 'smooth' ||
  spec.scatterStyle === 'smoothMarker';

const scatterMarkersShown = (spec: ReadChartSpec, series: ChartSeries): boolean =>
  series.markerSymbol !== 'none' &&
  (spec.scatterStyle === undefined ||
    spec.scatterStyle === 'marker' ||
    spec.scatterStyle === 'lineMarker' ||
    spec.scatterStyle === 'smoothMarker' ||
    (series.markerSymbol !== undefined && series.markerSymbol !== 'auto'));

const renderLineChart = (
  f: ChartFrame,
  spec: ReadChartSpec,
  colors: ReadonlyArray<string>,
  fill: boolean,
  axis: { readonly min: number; readonly max: number },
): string => {
  const N = pointCount(spec);
  if (N === 0 || spec.series.length === 0) return '';
  const isStacked = isStackedChart(spec);
  const isPercent = spec.grouping === 'percentStacked';
  const xAt = (c: number): number => categoryX(f, spec, N, c);
  const yAt = (v: number): number =>
    f.plotY + f.plotH - (fill ? clampedFraction(axis, v) : axisFraction(axis, v)) * f.plotH;
  const baseY = f.crossY;
  const out: string[] = [];
  // Track cumulative values per category for stacked rendering. Each
  // series's projected y is the cumulative sum's y.
  const accumulated: number[] = Array.from({ length: N }, () => 0);
  const perSeries: SeriesGeometry[] = [];
  for (let s = 0; s < spec.series.length; s++) {
    const series = spec.series[s];
    if (!series) continue;
    const color = series.color ?? colors[s % colors.length]!;
    // dispBlanksAs: 'gap' (default) leaves nulls out; 'zero' substitutes
    // them with 0; 'span' connects the surrounding points across the gap.
    const dba = spec.dispBlanksAs ?? 'gap';
    type Pt = [number, number] | null;
    const ptsRaw: Pt[] = [];
    const basePtsRaw: Pt[] = [];
    for (let c = 0; c < N; c++) {
      const xp = xAt(c);
      const rawV = series.values[c];
      const isNullish = rawV === null || rawV === undefined || !Number.isFinite(rawV);
      let v: number;
      if (isNullish) {
        if (dba === 'zero') v = 0;
        else {
          ptsRaw.push(null);
          basePtsRaw.push(null);
          continue;
        }
      } else {
        v = rawV as number;
      }
      const baseAt = accumulated[c] ?? 0;
      if (isPercent) {
        const total = percentTotal(spec, c);
        v = total === 0 ? 0 : Math.max(0, v) / total;
      }
      const top = isStacked ? baseAt + v : v;
      ptsRaw.push([xp, yAt(top)]);
      basePtsRaw.push([xp, isStacked && fill ? yAt(baseAt) : baseY]);
      if (isStacked) accumulated[c] = top;
    }

    const pts = ptsRaw.filter((p): p is [number, number] => p !== null);
    const basePts = basePtsRaw.filter((p): p is [number, number] => p !== null);
    // Split before smoothing so control points cannot bridge a missing value.
    const segments: Array<Array<[number, number]>> = [];
    let segment: Array<[number, number]> = [];
    for (const point of ptsRaw) {
      if (point !== null) segment.push(point);
      else if (dba === 'gap' && segment.length > 0) {
        segments.push(segment);
        segment = [];
      }
    }
    if (segment.length > 0) segments.push(segment);
    const paths = segments.map((points) =>
      series.smooth && points.length > 2
        ? smoothPath(points)
        : points.map(([x, y], i) => `${i === 0 ? 'M' : 'L'}${px(x)},${px(y)}`).join(' '),
    );
    const dPath = paths.join(' ');
    let offset = 0;
    // Close each area against its own baseline, including stacked baselines.
    const areaPath = fill
      ? segments
          .map((points, i) => {
            const back = basePts
              .slice(offset, offset + points.length)
              .reverse()
              .map(([x, y]) => `L${px(x)},${px(y)}`)
              .join(' ');
            offset += points.length;
            return `${paths[i]} ${back} Z`;
          })
          .join(' ')
      : '';
    perSeries.push({ s, series, color, ptsRaw, basePtsRaw, pts, areaPath, dPath });
  }

  // The reference desktop app paints areas in authored order without an outline,
  // so a later series covers an earlier one.
  if (fill) {
    for (const { series, color, areaPath, dPath } of perSeries) {
      out.push(
        `<path d="${areaPath}" fill="${color}"${chartFillOpacityAttr(series.fillOpacity)} stroke="none"/>`,
      );
      if (series.lineColor !== undefined) {
        out.push(`<path d="${dPath}" fill="none" ${seriesStroke(series, color)}/>`);
      }
    }
  }
  for (const { s, series, color, ptsRaw, basePtsRaw, pts, dPath } of perSeries) {
    if (!fill) out.push(`<path d="${dPath}" fill="none" ${seriesStroke(series, color)}/>`);
    const markerHalf = !fill && lineMarkersShown(spec, series) ? markerHalfPx(series) : 0;
    if (markerHalf > 0) {
      const symbol = autoMarkerSymbol(series.markerSymbol, s);
      for (const [xp, yp] of pts) {
        out.push(seriesMarker(symbol, xp, yp, markerHalf, ...markerColors(series, color)));
      }
    }
    // Resolve each point independently so imported point labels can override
    // the series visibility, text and placement.
    for (let c = 0; c < N; c++) {
      const p = ptsRaw[c];
      const v = series.values[c];
      if (p == null || v == null || !Number.isFinite(v)) continue;
      const labelText = cartesianDataLabelText(spec, s, c, v);
      if (!labelText) continue;
      const position = chartPointLabelOptions(spec, s, c).position;
      const style = dataLabelStyle(spec, s, c);
      // An area label sits halfway up the area.
      const base = basePtsRaw[c];
      out.push(
        fill && position === undefined && base != null
          ? pointLabel(f, [p[0], (p[1] + base[1]) / 2], labelText, style, 'ctr', 0)
          : pointLabel(f, p, labelText, style, position, markerHalf),
      );
    }
    // Trendline overlay per series (only meaningful on the clustered
    // layout — stacked already shows the cumulative shape).
    if (!isStacked && series.trendline && pts.length >= 2) {
      out.push(
        trendlinePath(
          f,
          pts.map((p) => p[0]),
          pts.map((p) => p[1]),
          series.trendline,
          series.trendline.color ?? color,
        ),
      );
    }
  }

  // Drop lines + hi-low lines. Drop lines go from each data point of
  // the first series down to the value-axis baseline. Hi-low lines
  // span the highest and lowest series values at each category.
  if (!isStacked && (spec.dropLines || spec.hiLowLines) && spec.series.length > 0) {
    for (let c = 0; c < N; c++) {
      const xp = xAt(c);
      if (spec.dropLines) {
        const firstVal = spec.series[0]?.values[c];
        if (firstVal !== null && firstVal !== undefined && Number.isFinite(firstVal)) {
          const yp = yAt(firstVal);
          out.push(
            `<line x1="${px(xp)}" y1="${px(yp)}" x2="${px(xp)}" y2="${px(baseY)}" stroke="#9CA3AF" stroke-width="0.5" stroke-dasharray="2 2"/>`,
          );
        }
      }
      if (spec.hiLowLines) {
        let hiV = -Infinity;
        let loV = Infinity;
        for (const s of spec.series) {
          const v = s.values[c];
          if (v === null || v === undefined || !Number.isFinite(v)) continue;
          if (v > hiV) hiV = v;
          if (v < loV) loV = v;
        }
        if (hiV > loV) {
          const yHi = yAt(hiV);
          const yLo = yAt(loV);
          out.push(
            `<line x1="${px(xp)}" y1="${px(yHi)}" x2="${px(xp)}" y2="${px(yLo)}" stroke="#4B5563" stroke-width="1"/>`,
          );
        }
      }
    }
  }
  return out.join('');
};

// With data labels the reference desktop app draws the pie at this share of the
// size it has without them, and keeps each label this far inside the rim.
const LABELLED_PIE_SHARE = 0.861;
const PIE_LABEL_GAP = 6;
const DEFAULT_HOLE_SIZE_PCT = 50;

const renderPieChart = (
  f: ChartFrame,
  spec: ReadChartSpec,
  colors: ReadonlyArray<string>,
  font: ChartFont,
): string => {
  const doughnut = spec.kind === 'doughnut';
  const series = spec.series[0];
  if (!series) return '';
  const values = series.values.map((v) => Math.max(0, v ?? 0));
  const total = values.reduce((a, b) => a + b, 0);
  if (total === 0) return '';
  const labelTexts = values.map((v, i) => pieLabelText(spec, i, v, total));
  const radius =
    (Math.min(f.plotW, f.plotH) / 2) * (labelTexts.some(Boolean) ? LABELLED_PIE_SHARE : 1);
  const cx = f.plotX + f.plotW / 2;
  const cy = f.plotY + f.plotH / 2;
  const innerR = doughnut ? radius * ((spec.holeSizePct ?? DEFAULT_HOLE_SIZE_PCT) / 100) : 0;
  const stroke =
    series.lineColor === undefined
      ? 'stroke="none"'
      : `stroke="${series.lineColor}" stroke-width="${strokePx(series.lineWidthEmu, DEFAULT_CHART_STROKE_PX)}"`;
  // <c:firstSliceAng> rotates the start position clockwise from 12
  // o'clock. SVG angles run clockwise from the +x axis, so we
  // start at -π/2 (12 o'clock) and add the user-authored degrees.
  let acc = -Math.PI / 2 + ((spec.firstSliceAngleDeg ?? 0) * Math.PI) / 180;
  const out: string[] = [];
  const labels: string[] = [];
  for (let i = 0; i < values.length; i++) {
    const angle = (values[i]! / total) * 2 * Math.PI;
    const start = acc;
    const end = acc + angle;
    acc = end;
    // <c:dPt><c:explosion val="N"/> shoves the slice outward along the
    // mid-angle by N% of the radius (the reference desktop app clamps to a sane max
    // around 400, but in practice authors stay 0–60).
    const mid = (start + end) / 2;
    const offset = ((series.pointExplosions?.[i] ?? 0) / 100) * radius;
    const sx = cx + Math.cos(mid) * offset;
    const sy = cy + Math.sin(mid) * offset;
    const at = (r: number, a: number): string =>
      `${px(sx + r * Math.cos(a))},${px(sy + r * Math.sin(a))}`;
    const arc = (r: number, a: number, sweep: 0 | 1): string =>
      `A${px(r)},${px(r)} 0 ${angle > Math.PI ? 1 : 0} ${sweep} ${at(r, a)}`;
    // An arc cannot end where it starts, so a slice filling the whole pie is
    // drawn as two halves.
    const whole = angle > 2 * Math.PI - 1e-6;
    const half = (r: number, a: number, sweep: 0 | 1): string =>
      `A${px(r)},${px(r)} 0 1 ${sweep} ${at(r, a)}`;
    const d = whole
      ? `M${at(radius, start)} ${half(radius, mid, 1)} ${half(radius, start, 1)} Z${
          doughnut
            ? ` M${at(innerR, start)} ${half(innerR, mid, 0)} ${half(innerR, start, 0)} Z`
            : ''
        }`
      : doughnut
        ? `M${at(radius, start)} ${arc(radius, end, 1)} L${at(innerR, end)} ${arc(innerR, start, 0)} Z`
        : `M${px(sx)},${px(sy)} L${at(radius, start)} ${arc(radius, end, 1)} Z`;
    // Per-slice color: <c:dPt> override wins, then series.color, then
    // accent palette fallback.
    const color = series.pointColors?.[i] ?? series.color ?? colors[i % colors.length]!;
    out.push(`<path d="${d}" fill="${color}" ${stroke}/>`);

    const text = labelTexts[i];
    if (!text) continue;
    const style = dataLabelStyle(spec, 0, i);
    const position = chartPointLabelOptions(spec, 0, i).position;
    // How far the label's box reaches from its centre along the slice direction.
    const reach =
      (Math.abs(Math.cos(mid)) * font.width(text, style) +
        Math.abs(Math.sin(mid)) * chartFontPx(style) * LABEL_LINE_RATIO) /
      2;
    const labelR =
      position === 'outEnd'
        ? radius + PIE_LABEL_GAP + reach
        : doughnut
          ? (radius + innerR) / 2
          : position === 'ctr'
            ? radius / 2
            : radius - PIE_LABEL_GAP - reach;
    labels.push(
      chartLabel(f, {
        x: sx + labelR * Math.cos(mid),
        centerY: sy + labelR * Math.sin(mid),
        anchor: 'middle',
        lines: [text],
        style,
      }),
    );
  }
  return out.join('') + labels.join('');
};

// The reference desktop app and LibreOffice order a pie/doughnut label as category, then
// value, then percent (e.g. "Web — 48%"), not the reverse.
const pieLabelText = (spec: ReadChartSpec, i: number, value: number, total: number): string => {
  const options = chartPointLabelOptions(spec, 0, i);
  if (options.text !== undefined) return options.text;
  const parts = [cartesianDataLabelText(spec, 0, i, value)];
  if (options.showPercent) parts.push(`${((value / total) * 100).toFixed(0)}%`);
  return parts.filter(Boolean).join(options.separator ?? ' ');
};

// ---------------------------------------------------------------------------
// Scatter / radar / bubble plotters. Scatter and bubble plot xy(z) tuples
// against two value axes; radar is polar.

// Pairs a scatter / bubble series' x-channel (`xValues`, or the 1-based
// index when absent) with its y-channel (`values`) and bubble size,
// dropping points whose x or y is null / non-finite (the reference desktop app skips
// those too).
interface XyPoint {
  readonly index: number;
  readonly x: number;
  readonly y: number;
  readonly size: number;
}

const xyPoints = (series: ChartSeries): XyPoint[] => {
  const hasX = series.xValues !== undefined && series.xValues.length > 0;
  const n = Math.max(series.xValues?.length ?? 0, series.values.length);
  const out: XyPoint[] = [];
  for (let i = 0; i < n; i++) {
    let x: number;
    if (hasX) {
      const xv = series.xValues![i];
      if (xv === null || xv === undefined || !Number.isFinite(xv)) continue;
      x = xv;
    } else {
      x = i + 1;
    }
    const y = series.values[i];
    if (y === null || y === undefined || !Number.isFinite(y)) continue;
    const sz = series.bubbleSizes?.[i];
    out.push({ index: i, x, y, size: sz != null && Number.isFinite(sz) ? sz : 0 });
  }
  return out;
};

type AxisRange = { readonly min: number; readonly max: number };

const renderScatterChart = (
  f: ChartFrame,
  spec: ReadChartSpec,
  colors: ReadonlyArray<string>,
  xAxis: AxisRange,
  yAxis: AxisRange,
): string => {
  const out: string[] = [];
  const smooth = spec.scatterStyle === 'smooth' || spec.scatterStyle === 'smoothMarker';
  for (let s = 0; s < spec.series.length; s++) {
    const series = spec.series[s]!;
    const points = xyPoints(series);
    if (points.length === 0) continue;
    const color = series.color ?? colors[s % colors.length]!;
    const proj = points.map((p): [number, number] => [
      f.plotX + axisFraction(xAxis, p.x) * f.plotW,
      f.plotY + f.plotH - axisFraction(yAxis, p.y) * f.plotH,
    ]);
    if (scatterLineShown(spec) && proj.length >= 2) {
      const d =
        smooth && proj.length > 2
          ? smoothPath(proj)
          : proj.map(([xp, yp], i) => `${i === 0 ? 'M' : 'L'}${px(xp)},${px(yp)}`).join(' ');
      out.push(`<path d="${d}" fill="none" ${seriesStroke(series, color)}/>`);
    }
    const markerHalf = scatterMarkersShown(spec, series) ? markerHalfPx(series) : 0;
    if (markerHalf > 0) {
      const glyph = autoMarkerSymbol(series.markerSymbol, s);
      for (const [xp, yp] of proj) {
        out.push(seriesMarker(glyph, xp, yp, markerHalf, ...markerColors(series, color)));
      }
    }
    points.forEach((point, i) => {
      // The "category" of an xy point is its x value.
      const text = cartesianDataLabelText(
        spec,
        s,
        point.index,
        point.y,
        formatChartNumber(point.x, undefined),
      );
      if (!text) return;
      const position = chartPointLabelOptions(spec, s, point.index).position;
      const style = dataLabelStyle(spec, s, point.index);
      out.push(pointLabel(f, proj[i]!, text, style, position, markerHalf));
    });
  }
  return out.join('');
};

const renderBubbleChart = (
  f: ChartFrame,
  spec: ReadChartSpec,
  colors: ReadonlyArray<string>,
  xAxis: AxisRange,
  yAxis: AxisRange,
): string => {
  const perSeries = spec.series.map((s) => xyPoints(s));
  const maxSize = Math.max(0, ...perSeries.flatMap((pts) => pts.map((p) => p.size)));
  const out: string[] = [];
  // The largest bubble's diameter is bubbleScale% (default 25%) of the
  // plot's smaller dimension. Per-point radius scales with sqrt(size) for
  // the default area mode (sizeRepresents='area'), linearly for 'width'.
  const scaleFraction = spec.bubbleScale !== undefined ? spec.bubbleScale / 100 : 0.25;
  const maxRadiusPx = Math.max(2, scaleFraction * Math.min(f.plotW, f.plotH) * 0.5);
  const areaMode = (spec.bubbleSizeRepresents ?? 'area') === 'area';
  const radiusFor = (size: number): number => {
    if (maxSize <= 0 || size <= 0) return Math.max(1.5, maxRadiusPx * 0.15);
    const frac = areaMode ? Math.sqrt(size / maxSize) : size / maxSize;
    return Math.max(1.5, maxRadiusPx * frac);
  };
  for (let s = 0; s < spec.series.length; s++) {
    const color = spec.series[s]!.color ?? colors[s % colors.length]!;
    for (const p of perSeries[s]!) {
      const cx = f.plotX + axisFraction(xAxis, p.x) * f.plotW;
      const cy = f.plotY + f.plotH - axisFraction(yAxis, p.y) * f.plotH;
      out.push(
        `<circle cx="${px(cx)}" cy="${px(cy)}" r="${radiusFor(p.size).toFixed(2)}" fill="${color}" fill-opacity="0.55" stroke="${color}" stroke-width="0.75"/>`,
      );
    }
  }
  return out.join('');
};

// How much less than a label line a radar's rim stays inside the plot area, and
// the room from the rim to a category
// label, from the top spoke to its value labels, and from a point to its data
// label, as the reference desktop app lays them out.
const RADAR_RIM_OVERHANG = 2.8;
const RADAR_CATEGORY_GAP = 4.8;
const RADAR_VALUE_LABEL_GAP = 13.7;
const RADAR_DATA_LABEL_OFFSET = 19.5;
// A spoke this close to vertical centres its category label on itself.
const RADAR_VERTICAL_SPOKE_COS = 0.05;

const renderRadarChart = (
  f: ChartFrame,
  spec: ReadChartSpec,
  colors: ReadonlyArray<string>,
  font: ChartFont,
): string => {
  const N = pointCount(spec);
  if (N === 0 || spec.series.length === 0) return '';
  const cx = f.plotX + f.plotW / 2;
  const cy = f.plotY + f.plotH / 2;
  const names = categoryNames(spec);
  const categoryStyle = spec.categoryAxisLabelStyle;
  const spokes = names.map((name, i) => {
    const angle = -Math.PI / 2 + (i * 2 * Math.PI) / N;
    return { name, cos: Math.cos(angle), sin: Math.sin(angle) };
  });
  const rimInset = chartLinePx(categoryStyle, names) - RADAR_RIM_OVERHANG;
  // The rim also has to leave the labels beside it inside the plot area.
  const sideRoom = spokes
    .filter((spoke) => Math.abs(spoke.cos) >= RADAR_VERTICAL_SPOKE_COS)
    .map(
      (spoke) =>
        (f.plotW / 2 - RADAR_CATEGORY_GAP - font.width(spoke.name, categoryStyle)) /
        Math.abs(spoke.cos),
    );
  const R = Math.max(4, Math.min(Math.min(f.plotW, f.plotH) / 2 - rimInset, ...sideRoom));
  // Unlike the other kinds, a radar axis has no headroom beyond the data.
  const scale = autoScale({
    ...dataRange(spec.series.flatMap((s) => s.values)),
    ...axisBounds(spec.valueAxis),
    maxIntervals: R / (chartFontPx(spec.valueAxisLabelStyle) * LABEL_LINE_RATIO),
    headroom: 0,
  });
  const axis = primaryAxisSpec(spec, scale, 'vertical');
  const pointAt = (i: number, value: number, extra = 0): [number, number] => {
    const radius = axisFraction(axis, value) * R + extra;
    return [cx + radius * spokes[i]!.cos, cy + radius * spokes[i]!.sin];
  };
  const out: string[] = [];
  const color = axis.lineColor ?? DEFAULT_CHART_COLOR;
  const marks = !spec.valueAxisHidden && !axis.lineHidden && axis.majorTickMark !== 'none';
  for (const tick of axisTicks(axis.min, axis.max, axis.majorUnit)) {
    if (tick > axis.min) {
      if (axis.majorGridlines) {
        const ring = spokes.map((_, i) => pointAt(i, tick).map(px).join(',')).join(' ');
        out.push(
          `<polygon points="${ring}" fill="none" stroke="${axis.majorGridlineColor ?? DEFAULT_CHART_COLOR}" stroke-width="${strokePx(axis.majorGridlineWidthEmu, DEFAULT_CHART_STROKE_PX)}"/>`,
        );
      }
      if (marks) {
        spokes.forEach((spoke, i) => {
          const [x, y] = pointAt(i, tick);
          out.push(
            chartLine(x, y, x + AXIS_TICK_LEN * spoke.sin, y - AXIS_TICK_LEN * spoke.cos, color),
          );
        });
      }
    }
    if (!spec.valueAxisHidden && !axis.labelsHidden) {
      out.push(
        chartLabel(f, {
          x: cx - RADAR_VALUE_LABEL_GAP,
          centerY: pointAt(0, tick)[1],
          anchor: 'end',
          lines: [axisLabel(axis, tick)],
          style: axis.labelStyle,
        }),
      );
    }
  }
  if (!spec.categoryAxisHidden && spec.categoryAxisTickLabelPos !== 'none') {
    spokes.forEach((spoke, i) => {
      const [x, y] = pointAt(i, axis.max, RADAR_CATEGORY_GAP);
      const vertical = Math.abs(spoke.cos) < RADAR_VERTICAL_SPOKE_COS;
      const halfLine = (chartFontPx(categoryStyle) * LABEL_LINE_RATIO) / 2;
      out.push(
        chartLabel(f, {
          x,
          centerY: vertical ? y + Math.sign(spoke.sin) * halfLine : y,
          anchor: vertical ? 'middle' : spoke.cos > 0 ? 'start' : 'end',
          lines: [spoke.name],
          style: categoryStyle,
        }),
      );
    });
  }
  // Series polygons (closed). 'filled' fills the polygon at reduced
  // opacity; 'marker' draws a point glyph at each vertex.
  const filled = spec.radarStyle === 'filled';
  const labels: string[] = [];
  for (let s = 0; s < spec.series.length; s++) {
    const series = spec.series[s]!;
    const seriesColor = series.color ?? colors[s % colors.length]!;
    const proj: Array<[number, number]> = [];
    for (let i = 0; i < N; i++) {
      const v = series.values[i];
      if (v === null || v === undefined || !Number.isFinite(v)) continue;
      proj.push(pointAt(i, v));
      const text = cartesianDataLabelText(spec, s, i, v);
      if (!text) continue;
      const [x, centerY] = pointAt(i, v, RADAR_DATA_LABEL_OFFSET);
      labels.push(
        chartLabel(f, {
          x,
          centerY,
          anchor: 'middle',
          lines: [text],
          style: dataLabelStyle(spec, s, i),
        }),
      );
    }
    if (proj.length < 2) continue;
    const points = proj.map(([xp, yp]) => `${px(xp)},${px(yp)}`).join(' ');
    out.push(
      `<polygon points="${points}" fill="${filled ? seriesColor : 'none'}"${filled ? ' fill-opacity="0.3"' : ''} ${seriesStroke(series, seriesColor)}/>`,
    );
    if (spec.radarStyle === 'marker' && series.markerSymbol !== 'none') {
      const glyph = autoMarkerSymbol(series.markerSymbol, s);
      for (const [xp, yp] of proj) {
        out.push(
          seriesMarker(glyph, xp, yp, markerHalfPx(series), ...markerColors(series, seriesColor)),
        );
      }
    }
  }
  return out.join('') + labels.join('');
};

const chartLegendEntries = (spec: ReadChartSpec, colors: ReadonlyArray<string>): LegendEntry[] => {
  // `<c:legendEntry><c:delete val="1"/>` hides specific series indices
  // from the legend — typically trendline series.
  const hidden = new Set(spec.legend?.hiddenIndices ?? []);
  const paletteColor = (i: number): string => colors[i % colors.length] ?? '#888';
  const entries: LegendEntry[] =
    spec.kind === 'pie' || spec.kind === 'doughnut'
      ? spec.categories.map((name, i) => ({
          name,
          color: spec.series[0]?.pointColors?.[i] ?? spec.series[0]?.color ?? paletteColor(i),
          line: false,
        }))
      : spec.series.map((series, index) => {
          const kind = series.chartKind ?? spec.kind;
          const line =
            kind === 'line' ||
            (kind === 'radar' && spec.radarStyle !== 'filled') ||
            (kind === 'scatter' && scatterLineShown(spec));
          // A key repeats the marker glyph only when the chart plots it.
          const marked =
            (kind === 'line' && lineMarkersShown(spec, series)) ||
            (kind === 'scatter' && scatterMarkersShown(spec, series)) ||
            (kind === 'radar' && spec.radarStyle === 'marker');
          return {
            name: series.name || `Series ${index + 1}`,
            color: series.color ?? paletteColor(index),
            line,
            ...(marked || line
              ? { marker: { series: marked ? series : { ...series, markerSymbol: 'none' }, index } }
              : {}),
          };
        });
  return entries.filter((_, i) => !hidden.has(i));
};

const renderChart = (
  shape: SlideShapeData,
  x: number,
  y: number,
  w: number,
  h: number,
  transform: string,
  theme: PresentationTheme | null,
  themeFace: string | null,
  ctx: LayoutCtx,
): string | null => {
  let spec: ReadChartSpec | null = null;
  try {
    spec = getShapeChartSpec(shape);
  } catch {
    return null;
  }
  if (!spec) return null;
  // There is no candlestick or surface plotter: a stock chart draws as its
  // [open,] high / low / close lines and a surface as columns, which keeps
  // the data legible instead of dropping the chart.
  if (spec.kind === 'stock') spec = { ...spec, kind: 'line' };
  else if (spec.kind === 'surface') spec = { ...spec, kind: 'column' };
  const colors = accentSequence(theme);
  const font = chartFont(ctx, themeFace);
  // No `<c:legend>` in the chart XML means no legend — the reference desktop app and
  // LibreOffice both render none. An authored legend with `position: null`
  // (`<c:delete/>`-style) is also hidden.
  const legendEntries =
    spec.legend !== undefined && spec.legend.position !== null
      ? chartLegendEntries(spec, colors)
      : undefined;
  const flip = getShapeFlip(shape);
  const layout = layoutChart(
    spec,
    { x: x / EMU_PER_PX, y: y / EMU_PER_PX, w: w / EMU_PER_PX, h: h / EMU_PER_PX },
    legendEntries,
    font,
  );
  const f: ChartFrame = {
    reflected: ctx.groupReflected !== Boolean(flip && flip.horizontal !== flip.vertical),
    ...layout.frame,
  };

  const { valueAxis, secondaryAxis, xAxis } = layout;
  let gridlines = '';
  let axes = '';
  let plot = '';
  if (valueAxis) {
    const secondaryShown = spec.secondaryValueAxis?.tickLabelPos !== 'none';
    if (!spec.valueAxisHidden) {
      gridlines += renderGridlines(f, valueAxis);
      const at = spec.kind === 'bar' ? f.plotY + f.plotH : xAxis ? f.crossX : f.plotX;
      axes += renderValueAxis(f, valueAxis, at);
    }
    if (secondaryAxis && secondaryShown) {
      gridlines += renderGridlines(f, secondaryAxis);
      axes += renderValueAxis(f, secondaryAxis, f.plotX + f.plotW);
    }
    if (!spec.categoryAxisHidden) {
      if (xAxis) {
        gridlines += renderGridlines(f, xAxis);
        axes += renderValueAxis(f, xAxis, f.crossY);
      } else if (layout.categoryLines.length > 0) {
        axes += renderCategoryAxis(f, spec, layout.categoryLines);
      }
    }
  }

  if (valueAxis && xAxis) {
    plot =
      spec.kind === 'bubble'
        ? renderBubbleChart(f, spec, colors, xAxis, valueAxis)
        : renderScatterChart(f, spec, colors, xAxis, valueAxis);
  } else if (valueAxis) {
    // A combo chart overrides the kind or the axis per series. Its series are
    // plotted in groups; palette colors are fixed by the original index first,
    // because a group re-indexes its series. A bar chart's horizontal value
    // axis has no meaningful geometry for an overlay.
    const isBar = spec.kind === 'bar';
    const groups = new Map<
      string,
      { kind: ChartKind; secondary: boolean; series: ChartSeries[] }
    >();
    spec.series.forEach((series, i) => {
      const kind = isBar ? 'bar' : (series.chartKind ?? spec.kind);
      const secondary = !isBar && series.secondaryAxis === true;
      const key = `${kind}|${secondary}`;
      const colored = { ...series, color: series.color ?? colors[i % colors.length] ?? '#888' };
      const group = groups.get(key);
      if (group) group.series.push(colored);
      else groups.set(key, { kind, secondary, series: [colored] });
    });
    // Bars first, then line/area overlays; the secondary axis on top.
    const paintOrder = (g: { kind: ChartKind; secondary: boolean }): number =>
      (g.secondary ? 2 : 0) + (g.kind === 'line' || g.kind === 'area' ? 1 : 0);
    // Varied point colors apply to series without a color of their own, so a
    // single group keeps its series as authored.
    const single = groups.size === 1;
    for (const group of [...groups.values()].sort((a, b) => paintOrder(a) - paintOrder(b))) {
      const groupSpec = single ? spec : { ...spec, series: group.series };
      const axis = (group.secondary ? secondaryAxis : undefined) ?? valueAxis;
      plot +=
        group.kind === 'line' || group.kind === 'area'
          ? renderLineChart(f, groupSpec, colors, group.kind === 'area', axis)
          : renderBars(f, groupSpec, colors, axis);
    }
  } else if (spec.kind === 'pie' || spec.kind === 'doughnut') {
    plot = renderPieChart(f, spec, colors, font);
  } else if (spec.kind === 'radar') {
    plot = renderRadarChart(f, spec, colors, font);
  } else {
    // stock / surface were mapped to a drawable kind above, and 3-D
    // variants read as their flat kind; truly unmodeled kinds (resolved
    // to `null` spec) are handled earlier. Anything left falls back.
    return null;
  }

  // When no series has a value, draw a hint label so an empty chart isn't
  // indistinguishable from a working one whose data we failed to read.
  const empty = !spec.series.some((s) => s.values.some((v) => v !== null && Number.isFinite(v)));
  const emptyHint = empty
    ? chartLabel(f, {
        x: f.plotX + f.plotW / 2,
        centerY: f.plotY + f.plotH / 2,
        anchor: 'middle',
        lines: [`chart (${spec.kind}) — no data`],
        style: { color: '#9CA3AF' },
      })
    : '';

  // Axis titles — the title of the vertical axis is rotated -90° to read along
  // its tick stack; the horizontal axis's title sits below its labels. Authored
  // <c:title><c:tx><c:rich><a:bodyPr rot> overrides both. A bar chart's value
  // axis runs along the bottom, so its two titles trade places.
  const axisTitle = (
    title: string | undefined,
    style: ChartTextStyle | undefined,
    rotationDeg: number | undefined,
    side: boolean,
  ): string =>
    title && valueAxis !== undefined
      ? chartLabel(f, {
          x: side ? layout.sideTitleX : f.plotX + f.plotW / 2,
          centerY: side ? f.plotY + f.plotH / 2 : layout.bottomTitleY,
          anchor: 'middle',
          lines: [title],
          style: chartTitleStyle(style),
          rotationDeg: rotationDeg ?? (side ? -90 : 0),
        })
      : '';
  const isBar = spec.kind === 'bar';
  // Lines and markers cover the axes; bars and areas leave them on top.
  const axesOnTop = spec.kind === 'column' || spec.kind === 'bar' || spec.kind === 'area';
  return [
    `<g${transform} font-family="${font.family}">`,
    // Chart-area backdrop honors <c:chartSpace><c:spPr><a:solidFill> /
    // <a:ln>. plot-area gets its own tinted rect + border when
    // <c:plotArea><c:spPr> authors them. The reference desktop app draws no chart-area
    // border unless the chartSpace authors an <a:ln>, so the default is
    // `none` — an invented light-gray frame is the most visible single
    // divergence from the reference desktop app's actual rendering.
    `<rect x="${px(f.x)}" y="${px(f.y)}" width="${px(f.w)}" height="${px(f.h)}" fill="${spec.chartAreaFill ?? '#FFFFFF'}" stroke="${spec.chartAreaStrokeColor ?? 'none'}" stroke-width="0.6"${spec.roundedCorners ? ' rx="6" ry="6"' : ''}/>`,
    spec.plotAreaFill || spec.plotAreaStrokeColor
      ? `<rect x="${px(f.plotX)}" y="${px(f.plotY)}" width="${px(f.plotW)}" height="${px(f.plotH)}" fill="${spec.plotAreaFill ?? 'none'}" stroke="${spec.plotAreaStrokeColor ?? 'none'}" stroke-width="0.6"/>`
      : '',
    spec.title
      ? chartLabel(f, {
          x: f.x + f.w / 2,
          centerY: layout.titleY,
          anchor: 'middle',
          lines: [spec.title],
          style: chartTitleStyle(spec.titleStyle),
        })
      : '',
    gridlines,
    axesOnTop ? '' : axes,
    axisTitle(
      spec.valueAxisTitle,
      spec.valueAxisTitleStyle,
      spec.valueAxisTitleRotationDeg,
      !isBar,
    ),
    axisTitle(
      spec.categoryAxisTitle,
      spec.categoryAxisTitleStyle,
      spec.categoryAxisTitleRotationDeg,
      isBar,
    ),
    plot,
    axesOnTop ? axes : '',
    emptyHint,
    layout.legend ? renderChartLegend(f, layout.legend, spec.legend?.textStyle) : '',
    '</g>',
  ].join('');
};

// ---------------------------------------------------------------------------
// Table rendering. Draws the grid, cell fills, banded rows, header row, merged
// cells, and per-run cell text. Cell text reuses the same layout building
// blocks as shape text (buildAndLayoutSvgText / renderRun), so it inherits
// per-run size / bold / italic / color / font, paragraph alignment, line
// wrapping, and the svg ↔ foreignObject split for free.

// Builds the per-paragraph layout model the shared text engine consumes from a
// cell's structured paragraphs and shared DrawingML paragraph properties. A run's effective point
// size resolves through the run, paragraph, and table-style cascade. Cells with
// no authored size fall back to the reference desktop app's default for a new table (18 pt).
const cellParaData = (
  paragraphs: ReadonlyArray<TableCellParagraph>,
  cell: Parameters<typeof getTableCellParagraphs>[0],
  pres: PresentationData,
): { paraData: ParaData[]; hasText: boolean } => {
  let hasText = false;
  const paraData = paragraphs.map((para, index): ParaData => {
    const properties = getParagraphPropertiesEffective(pres, cell, index);
    const bulletIsPicture = isParagraphBulletPicture(cell, index);
    const bulletImageBytes = bulletIsPicture ? getParagraphBulletImageBytes(cell, index) : null;
    const runs: RunData[] = [];
    const languages = getParagraphElementLanguages(cell, index);
    let rIdx = 0;
    let fieldIndex = 0;
    let breakIndex = 0;
    for (const [elementIndex, el] of para.elements.entries()) {
      if (el.kind === 'br') {
        const fmt = getTableCellRunFormatEffective(pres, cell, index, { breakIndex: breakIndex++ });
        runs.push({ text: '\n', fmt, sizePt: fmt.size ?? DEFAULT_BODY_PT });
        continue;
      }
      if (el.kind === 'math') {
        const fmt = getTableCellRunFormatEffective(pres, cell, index, null);
        if (el.text.trim()) hasText = true;
        runs.push({
          text: el.text,
          fmt,
          sizePt: fmt.size ?? DEFAULT_BODY_PT,
          math: { display: el.display, nodes: el.math },
        });
        continue;
      }
      if (el.text.trim()) hasText = true;
      const href = el.clickAction ? clickActionHref(pres, el.clickAction) : null;
      // Table-cell readers expose the literal run format. Resolve the same
      // paragraph/body defaults as the reference desktop app applies before rendering so
      // `pPr/defRPr` and `lstStyle` also affect SVG and foreignObject text.
      const fmt = getTableCellRunFormatEffective(
        pres,
        cell,
        index,
        el.kind === 'r' ? rIdx++ : { fieldIndex: fieldIndex++ },
      );
      runs.push({
        text: el.text,
        fmt,
        sizePt: fmt?.size ?? DEFAULT_BODY_PT,
        ...decimalSeparatorField(languages[elementIndex]),
        ...(href ? { href, ...(el.tooltip !== undefined ? { hrefTip: el.tooltip } : {}) } : {}),
      });
    }
    return {
      ...(runs.length === 0
        ? {
            emptySizePt:
              getTableCellRunFormatEffective(pres, cell, index, null).size ?? DEFAULT_BODY_PT,
          }
        : {}),
      latinLineBreak: properties.latinLineBreak,
      tabStops: properties.tabStops,
      defaultTabSizeEmu: properties.defaultTabSizeEmu,
      align: properties.align ?? 'left',
      level: properties.level,
      bulletStyle: properties.bullet,
      bulletDetail: properties.bulletDetail ?? {
        ...getParagraphBulletStyle(pres, cell, index),
        colorFollowText: false,
        sizeFollowText: false,
        fontFollowText: false,
      },
      bulletIsPicture,
      bulletImageHref: bulletImageBytes ? bytesToDataUrl(bulletImageBytes) : null,
      runs,
      lineSpacing: properties.lineSpacing,
      ...paragraphSpacingPts(
        properties,
        index,
        paragraphs.length,
        runs.find((run) => run.text !== '\n' && run.text !== '')?.sizePt ?? DEFAULT_BODY_PT,
      ),
      indent: {
        leftEmu: properties.marL,
        rightEmu: properties.marR,
        firstLineEmu: properties.indent,
      },
    };
  });
  return { paraData, hasText };
};

const renderTableCellText = (
  cell: Parameters<typeof getTableCellParagraphs>[0],
  paragraphs: ReadonlyArray<TableCellParagraph>,
  cx: number,
  cy: number,
  cw: number,
  ch: number,
  color: string,
  pres: PresentationData,
  shape: SlideShapeData,
  theme: PresentationTheme | null,
  themeFace: string | null,
  ctx: LayoutCtx,
  vAnchor: 'top' | 'center' | 'bottom',
  margins: {
    left: number | null;
    right: number | null;
    top: number | null;
    bottom: number | null;
  },
  effectsOnly = false,
): string => {
  const { paraData, hasText } = cellParaData(paragraphs, cell, pres);
  if (!hasText) return '';
  const numberLabels = paragraphNumberLabels(paraData);
  // CT_TableCellProperties defaults: 0.1 inch horizontally, 0.05 vertically.
  const padL = (margins.left ?? 91440) / EMU_PER_PX;
  const padR = (margins.right ?? 91440) / EMU_PER_PX;
  const padT = (margins.top ?? 45720) / EMU_PER_PX;
  const padB = (margins.bottom ?? 45720) / EMU_PER_PX;
  const innerX = cx + padL;
  const innerY = cy + padT;
  const innerW = Math.max(0, cw - padL - padR);
  const innerH = Math.max(0, ch - padT - padB);
  if (innerW <= 0 || innerH <= 0) return '';

  // Pure-SVG path: hand the layout model to the same engine shape text uses so
  // a browser-free rasterizer gets wrapped, per-run-styled lines. The engine
  // works in EMU (it divides by EMU_PER_PX internally), so project the px box
  // back to EMU.
  const customTabs = paraData.some(
    (para) => para.tabStops?.length && para.runs.some((run) => run.text.includes('\t')),
  );
  const svgArgs: SvgTextArgs = {
    pres,
    shape,
    theme,
    paraData,
    numberLabels,
    autoFitScale: 1,
    lineHeightScale: 1,
    defaultPt: DEFAULT_BODY_PT,
    themeFace,
    defaultColor: color,
    anchor: vAnchor,
    wrap: true,
    innerX: innerX * EMU_PER_PX,
    innerY: innerY * EMU_PER_PX,
    innerW: innerW * EMU_PER_PX,
    innerH: innerH * EMU_PER_PX,
    measure: ctx.mode === 'svg' ? ctx.measure : (browserTextMeasurer() ?? ctx.measure),
    ...(ctx.mode === 'foreignObject' ? BROWSER_FAMILIES : svgFamilies(ctx)),
    vert: verticalLayoutOf(getTableCellTextDirection(cell)),
    columns: null,
    ...(effectsOnly ? { effectsOnly: true } : {}),
    bevel: textBevelOf(getTableCellText3D(cell)),
  };
  // Gradient and pattern runs are painted by an SVG glyph layer over the HTML.
  const fillOverlay = (): string =>
    paraData.some((para) => para.runs.some(hasPaintedTextFill))
      ? buildAndLayoutSvgText({ ...svgArgs, effectsOnly: true, effectKind: 'fill' })
      : '';
  // The bevel shades whatever painted the glyphs, so it sits above the fill.
  const bevelOverlay = (): string =>
    svgArgs.bevel
      ? buildAndLayoutSvgText({ ...svgArgs, effectsOnly: true, effectKind: 'bevel' })
      : '';
  if (ctx.mode === 'svg' || customTabs || effectsOnly || paraData.some(hasMath)) {
    if (effectsOnly) {
      const reflection = paraData.some((para) =>
        para.runs.some((run) => run.fmt?.reflection != null),
      )
        ? buildAndLayoutSvgText({ ...svgArgs, effectKind: 'reflection' })
        : '';
      const innerShadow = paraData.some((para) =>
        para.runs.some((run) => run.fmt?.innerShadow != null),
      )
        ? buildAndLayoutSvgText({ ...svgArgs, effectKind: 'innerShadow' })
        : '';
      return reflection + fillOverlay() + bevelOverlay() + innerShadow;
    }
    return buildAndLayoutSvgText(svgArgs);
  }

  const vertical = verticalTextStyle(getTableCellTextDirection(cell));
  const directionStyle = `${vertical.declarations}${vertical.transform ? `;transform:${vertical.transform}` : ''}`;

  // foreignObject path (browser preview): one <p> per paragraph, each run
  // rendered through renderRun so the browser lays the styled text out.
  const justify = vAnchor === 'top' ? 'flex-start' : vAnchor === 'bottom' ? 'flex-end' : 'center';
  const familyFont = escapeXml(browserFontFamily(themeFace));
  const body = renderHtmlParagraphs(paraData, numberLabels, theme, 1, DEFAULT_BODY_PT, color).join(
    '',
  );
  return `<foreignObject x="${px(innerX)}" y="${px(innerY)}" width="${px(innerW)}" height="${px(innerH)}"><div xmlns="http://www.w3.org/1999/xhtml" style="display:flex;flex-direction:column;justify-content:${justify};width:100%;height:100%;box-sizing:border-box;overflow:hidden;line-height:${LINE_HEIGHT};font-family:${familyFont};color:${color};${NO_AUTOSPACE}word-break:break-word;${directionStyle}">${body}</div></foreignObject>${fillOverlay()}${bevelOverlay()}`;
};

// The reference desktop app (Mac 16.113) does not blend a two-stop linear table background at
// a constant rate. Its exports of Themed Style 2 (theme fill style 3: two
// stops, `lin ang="16200000" scaled="0"`) over all six accents follow the
// straight sRGB line between the stops, but the first stop's weight is
// (1 − offset)^1.85 rather than 1 − offset: the end stop's color holds through
// the header row and the blend steepens toward the start stop. With the
// gradient spanning the table frame this matches every sampled pixel within
// 2 levels; a constant rate is up to 21 levels darker in the middle rows, and
// blending in linear light is wrong too (the channels then move at different
// rates, which the reference desktop app's do not). The cause is not known. Themed Style 1's
// three-stop background, in the same exports, is blended at a constant rate,
// so only two-stop linear backgrounds get the curve.
const TWO_STOP_TABLE_GRADIENT_EXPONENT = 1.85;
// Enough stops that the piecewise-linear SVG gradient stays within 0.1 level
// of the curve.
const TWO_STOP_TABLE_GRADIENT_SAMPLES = 16;

const twoStopTableGradient = (
  grad: ReadGradientFill,
  theme: PresentationTheme | null,
): ReadGradientFill => {
  if (grad.path !== undefined || grad.stops.length !== 2) return grad;
  const [start, end] = [...grad.stops].sort((a, b) => a.offset - b.offset);
  if (!start || !end || end.offset <= start.offset) return grad;
  const span = end.offset - start.offset;
  const colorOf = (stop: ReadGradientStop): string =>
    stop.resolvedColor ?? resolveColor(stop.color, theme, '#E5E7EB');
  const startColor = colorOf(start);
  const endColor = colorOf(end);
  const stops = Array.from({ length: TWO_STOP_TABLE_GRADIENT_SAMPLES + 1 }, (_, i) => {
    const along = i / TWO_STOP_TABLE_GRADIENT_SAMPLES;
    const startWeight = (1 - along) ** TWO_STOP_TABLE_GRADIENT_EXPONENT;
    const color = mixHex(startColor, endColor, startWeight);
    const opacity =
      start.opacity === undefined && end.opacity === undefined
        ? undefined
        : (start.opacity ?? 1) * startWeight + (end.opacity ?? 1) * (1 - startWeight);
    return {
      offset: start.offset + along * span,
      color,
      resolvedColor: color,
      ...(opacity === undefined ? {} : { opacity }),
    };
  });
  return { ...grad, stops };
};

const renderTable = (
  shape: SlideShapeData,
  pres: PresentationData,
  x: number,
  y: number,
  w: number,
  h: number,
  transform: string,
  theme: PresentationTheme | null,
  ctx: LayoutCtx,
): string | null => {
  let dims: { rows: number; cols: number };
  let widths: ReadonlyArray<number>;
  let heights: ReadonlyArray<number>;
  let cells: ReadonlyArray<ReadonlyArray<unknown>>;
  try {
    dims = getTableDimensions(shape);
    widths = getTableColumnWidths(shape);
    heights = getTableRowHeights(shape);
    cells = getTableCells(shape);
  } catch {
    return null;
  }
  if (dims.rows === 0 || dims.cols === 0) return null;

  const flip = getShapeFlip(shape);
  const textReflected = ctx.groupReflected !== Boolean(flip && flip.horizontal !== flip.vertical);

  const xPx = x / EMU_PER_PX;
  const yPx = y / EMU_PER_PX;
  const widthsPx = widths.map((w0) => w0 / EMU_PER_PX);
  const heightsPx = heights.map((h0) => h0 / EMU_PER_PX);
  // If the declared widths / heights don't fill the table bounds (or
  // overflow them), scale them so the rendered grid matches the shape's
  // outer rect. Without scaling, narrow tables would render at the
  // declared cell widths but readers expect the bounding box.
  const wSum = widthsPx.reduce((a, b) => a + b, 0);
  const hSum = heightsPx.reduce((a, b) => a + b, 0);
  const wScale = wSum > 0 ? w / EMU_PER_PX / wSum : 1;
  const hScale = hSum > 0 ? h / EMU_PER_PX / hSum : 1;
  const colXs: number[] = [xPx];
  for (let c = 0; c < widthsPx.length; c++) {
    colXs.push((colXs[c] ?? xPx) + (widthsPx[c] ?? 0) * wScale);
  }
  const rowYs: number[] = [yPx];
  for (let r = 0; r < heightsPx.length; r++) {
    rowYs.push((rowYs[r] ?? yPx) + (heightsPx[r] ?? 0) * hScale);
  }

  // Fallback for cells with no authored color — the deck's body-text color
  // (an inverted map would paint the `tx1` token white-on-white).
  const textColor = activeDeckTextColor;
  // Default table-cell face is the theme's body (minor) font, the same default
  // the reference desktop app applies when a cell run carries no explicit typeface.
  const tableThemeFace = getPresentationFonts(pres)?.minorLatin ?? null;
  const out: string[] = [];
  out.push(`<g${transform}>`);
  // The table background (`a:tblPr` fill or the style's `a:tblBg`) shows
  // through every cell without a fill of its own — the reference desktop app's Themed Styles
  // paint their theme gradient this way.
  const background = getTableBackgroundEffective(pres, shape);
  const tableW = (colXs[dims.cols] ?? xPx) - xPx;
  const tableH = (rowYs[dims.rows] ?? yPx) - yPx;
  if (background?.fill.kind === 'solid') {
    const opacity =
      background.fillOpacity !== undefined && background.fillOpacity < 1
        ? ` fill-opacity="${background.fillOpacity.toFixed(3)}"`
        : '';
    out.push(
      `<rect x="${px(xPx)}" y="${px(yPx)}" width="${px(tableW)}" height="${px(tableH)}" fill="${resolveColor(background.fill.color, theme, '#FFFFFF')}"${opacity}/>`,
    );
  } else if (background?.gradient) {
    const built = gradientDef(twoStopTableGradient(background.gradient, theme), theme);
    out.push(
      `${built.defs}<rect x="${px(xPx)}" y="${px(yPx)}" width="${px(tableW)}" height="${px(tableH)}" fill="${built.fillAttr}"/>`,
    );
  }
  const borderEdges: string[] = [];
  const borderEdgeCandidates = new Map<string, { index: number; width: number }>();
  for (let r = 0; r < dims.rows; r++) {
    for (let c = 0; c < dims.cols; c++) {
      const cell = cells[r]?.[c];
      if (!cell) continue;
      const typedCell = cell as Parameters<typeof getTableCellSpan>[0];
      const span = getTableCellSpan(typedCell);
      // Skip cells absorbed by a horizontal or vertical merge — their
      // visual area is painted by the cell that owns the span.
      if (span.hMerge || span.vMerge) continue;
      const cx = colXs[c] ?? xPx;
      const cy = rowYs[r] ?? yPx;
      const endCol = Math.min(dims.cols, c + span.gridSpan);
      const endRow = Math.min(dims.rows, r + span.rowSpan);
      const cw = (colXs[endCol] ?? cx) - cx;
      const ch = (rowYs[endRow] ?? cy) - cy;
      const appearance = getTableCellAppearanceEffective(pres, typedCell);
      const fill = appearance.fill;
      let resolvedFill: string;
      if (fill.kind === 'solid') {
        resolvedFill = resolveColor(fill.color, theme, '#FFFFFF');
      } else if (fill.kind === 'none') {
        resolvedFill = 'none';
      } else if (fill.kind !== 'inherit') {
        // Unsupported table-style gradients/patterns/images remain
        // transparent until the preview can rasterize those paints.
        resolvedFill = 'none';
      } else {
        resolvedFill = 'none';
      }
      const cellTextColor = textColor;
      // Themed and Light styles band with translucent accents over the
      // table background.
      const fillOpacity =
        fill.kind === 'solid' && appearance.fillOpacity !== undefined && appearance.fillOpacity < 1
          ? ` fill-opacity="${appearance.fillOpacity.toFixed(3)}"`
          : '';
      out.push(
        `<g data-pptx-cell="${r},${c}"><rect x="${px(cx)}" y="${px(cy)}" width="${px(cw)}" height="${px(ch)}" fill="${resolvedFill}"${fillOpacity}/>`,
      );
      // Draw borders after the fills so they sit on top. Shared edges can
      // receive two candidates; preserve the visually strongest line. Equal
      // widths retain document order, while more involved OOXML precedence is
      // a known limitation of the preview renderer.
      const borders = appearance.borders;
      // Project the OOXML `<a:prstDash>` token onto an SVG stroke-dasharray.
      // Scaled by the border's width so the dash visually matches the reference desktop app.
      const dashAttr = (dash: string | null | undefined, widthPx: number): string => {
        if (!dash || dash === 'solid') return '';
        const dashes = lineDash(dash, widthPx, null);
        return dashes === null ? '' : ` stroke-dasharray="${dashes.array}"`;
      };
      const edge = (
        side: keyof Pick<typeof borders, 'left' | 'right' | 'top' | 'bottom'>,
        x1: number,
        y1: number,
        x2: number,
        y2: number,
      ): void => {
        const b = borders[side];
        if (!b) return;
        const key = `${Math.round(Math.min(x1, x2) * 100)},${Math.round(Math.min(y1, y2) * 100)},${Math.round(Math.max(x1, x2) * 100)},${Math.round(Math.max(y1, y2) * 100)}`;
        const sw = b.widthEmu ? Math.max(0.4, b.widthEmu / EMU_PER_PX) : 0.5;
        const col = b.color ?? '#9CA3AF';
        const line = `<line x1="${px(x1)}" y1="${px(y1)}" x2="${px(x2)}" y2="${px(y2)}" stroke="${col}" stroke-width="${px(sw)}"${dashAttr(b.dash, sw)}/>`;
        const existing = borderEdgeCandidates.get(key);
        if (existing) {
          if (sw <= existing.width) return;
          borderEdges[existing.index] = line;
          existing.width = sw;
          return;
        }
        borderEdgeCandidates.set(key, { index: borderEdges.length, width: sw });
        borderEdges.push(line);
      };
      edge('left', cx, cy, cx, cy + ch);
      edge('right', cx + cw, cy, cx + cw, cy + ch);
      edge('top', cx, cy, cx + cw, cy);
      edge('bottom', cx, cy + ch, cx + cw, cy + ch);
      if (borders.tlToBr) {
        const sw = borders.tlToBr.widthEmu
          ? Math.max(0.4, borders.tlToBr.widthEmu / EMU_PER_PX)
          : 0.5;
        borderEdges.push(
          `<line x1="${px(cx)}" y1="${px(cy)}" x2="${px(cx + cw)}" y2="${px(cy + ch)}" stroke="${borders.tlToBr.color ?? '#9CA3AF'}" stroke-width="${px(sw)}"${dashAttr(borders.tlToBr.dash, sw)}/>`,
        );
      }
      if (borders.blToTr) {
        const sw = borders.blToTr.widthEmu
          ? Math.max(0.4, borders.blToTr.widthEmu / EMU_PER_PX)
          : 0.5;
        borderEdges.push(
          `<line x1="${px(cx)}" y1="${px(cy + ch)}" x2="${px(cx + cw)}" y2="${px(cy)}" stroke="${borders.blToTr.color ?? '#9CA3AF'}" stroke-width="${px(sw)}"${dashAttr(borders.blToTr.dash, sw)}/>`,
        );
      }
      const cellParagraphs = getTableCellParagraphs(
        cell as Parameters<typeof getTableCellParagraphs>[0],
      );
      // ECMA-376 default cell anchor is top ('t'), which is what the reference desktop app and
      // LibreOffice render when `<a:tcPr anchor>` is absent.
      const vAnchor = getTableCellAnchor(typedCell) ?? 'top';
      const cellMargins = getTableCellMargins(typedCell);
      const cellText = renderTableCellText(
        typedCell,
        cellParagraphs,
        cx,
        cy,
        cw,
        ch,
        cellTextColor,
        pres,
        shape,
        theme,
        tableThemeFace,
        ctx,
        vAnchor,
        cellMargins,
      );
      // The table transform moves cells and their borders. Cancel reflection
      // around each cell's center so glyphs retain their reading direction,
      // including when a parent group contributes another reflection.
      out.push(
        textReflected && cellText
          ? `<g transform="translate(${px(2 * cx + cw)} 0) scale(-1 1)">${cellText}</g>`
          : cellText,
        '</g>',
      );
    }
  }
  out.push(borderEdges.join(''));
  out.push('</g>');
  return out.join('');
};

interface ArcCubic {
  readonly c1x: number;
  readonly c1y: number;
  readonly c2x: number;
  readonly c2y: number;
  readonly ex: number;
  readonly ey: number;
}

/**
 * Converts an OOXML `<a:arcTo>` (center-parameterized: start at the pen
 * point, angle `stAng`, sweep `swAng`, both in 60000ths of a degree, on a
 * `wR`×`hR` axis-aligned ellipse) into cubic-Bézier segments in the path's
 * own coordinate space.
 *
 * We approximate with cubics rather than emit an SVG `A` arc because the
 * endpoint-parameterized `A` command can't represent a sweep ≥ 360° (full
 * ellipses appear in custom geometry) and forces large-arc / sweep flag
 * bookkeeping for the signed `swAng`; splitting into ≤ 90° cubic segments
 * sidesteps both and stays accurate.
 */
const arcToCubicSegments = (
  startX: number,
  startY: number,
  wR: number,
  hR: number,
  stAng: number,
  swAng: number,
): ArcCubic[] => {
  const toRad = (a: number): number => (a / 60_000) * (Math.PI / 180);
  // `stAng` / `swAng` are visual angles: the direction of the ray from the
  // ellipse's center, not the parametric angle of the point on it. They only
  // coincide on a circle, so an elliptical arc (a cloud's puffs, a moon's
  // crescent) has to be converted. The offset between the two is continuous
  // and under a quarter turn, so the sweep keeps its direction and turns.
  const parametric = (visual: number): number => {
    const offset = Math.atan2(wR * Math.sin(visual), hR * Math.cos(visual)) - visual;
    return visual + Math.atan2(Math.sin(offset), Math.cos(offset));
  };
  const st = parametric(toRad(stAng));
  const sw = parametric(toRad(stAng + swAng)) - st;
  // Place the ellipse center so the current pen point lies on it at `st`.
  const cx = startX - wR * Math.cos(st);
  const cy = startY - hR * Math.sin(st);
  const segCount = Math.max(1, Math.ceil(Math.abs(sw) / (Math.PI / 2)));
  const delta = sw / segCount;
  // Tangent-based control-handle length for a circular-arc cubic, applied
  // per-axis so it works for the anisotropic (wR ≠ hR) ellipse.
  const k = (4 / 3) * Math.tan(delta / 4);
  const segs: ArcCubic[] = [];
  let a0 = st;
  for (let i = 0; i < segCount; i++) {
    const a1 = a0 + delta;
    const cos0 = Math.cos(a0);
    const sin0 = Math.sin(a0);
    const cos1 = Math.cos(a1);
    const sin1 = Math.sin(a1);
    const p1x = cx + wR * cos1;
    const p1y = cy + hR * sin1;
    segs.push({
      c1x: cx + wR * cos0 - k * wR * sin0,
      c1y: cy + hR * sin0 + k * hR * cos0,
      c2x: p1x + k * wR * sin1,
      c2y: p1y - k * hR * cos1,
      ex: p1x,
      ey: p1y,
    });
    a0 = a1;
  }
  return segs;
};

/**
 * The SVG path data of one evaluated {@link GeomPath}, scaling its coordinate
 * space (its own `w`/`h`, or the shape extents when those are absent) onto
 * the shape's slide box `(x, y, w, h)` in EMU. `''` when nothing is drawable.
 */
const geometryPathData = (path: GeomPath, x: number, y: number, w: number, h: number): string => {
  const cw = path.w ?? w;
  const ch = path.h ?? h;
  // A path's own zero-extent coordinate space can't be scaled. A flat shape
  // (a horizontal or vertical line) has nothing to scale on that axis.
  if (path.w === 0 || path.h === 0) return '';
  const sx = cw === 0 ? 1 : w / cw;
  const sy = ch === 0 ? 1 : h / ch;
  const fx = (gx: number): string => ((x + gx * sx) / EMU_PER_PX).toFixed(2);
  const fy = (gy: number): string => ((y + gy * sy) / EMU_PER_PX).toFixed(2);
  const pt = (gx: number, gy: number): string => `${fx(gx)},${fy(gy)}`;

  let curX = 0;
  let curY = 0;
  let startX = 0;
  let startY = 0;
  const d: string[] = [];
  for (const cmd of path.commands) {
    switch (cmd.kind) {
      case 'moveTo':
        curX = cmd.pt.x;
        curY = cmd.pt.y;
        startX = curX;
        startY = curY;
        d.push(`M${pt(curX, curY)}`);
        break;
      case 'lnTo':
        curX = cmd.pt.x;
        curY = cmd.pt.y;
        d.push(`L${pt(curX, curY)}`);
        break;
      case 'quadBezTo':
        d.push(`Q${pt(cmd.pts[0].x, cmd.pts[0].y)} ${pt(cmd.pts[1].x, cmd.pts[1].y)}`);
        curX = cmd.pts[1].x;
        curY = cmd.pts[1].y;
        break;
      case 'cubicBezTo':
        d.push(
          `C${pt(cmd.pts[0].x, cmd.pts[0].y)} ${pt(cmd.pts[1].x, cmd.pts[1].y)} ${pt(cmd.pts[2].x, cmd.pts[2].y)}`,
        );
        curX = cmd.pts[2].x;
        curY = cmd.pts[2].y;
        break;
      case 'arcTo': {
        const segs = arcToCubicSegments(curX, curY, cmd.wR, cmd.hR, cmd.stAng, cmd.swAng);
        for (const s of segs) {
          d.push(`C${pt(s.c1x, s.c1y)} ${pt(s.c2x, s.c2y)} ${pt(s.ex, s.ey)}`);
        }
        const last = segs[segs.length - 1];
        if (last) {
          curX = last.ex;
          curY = last.ey;
        }
        break;
      }
      case 'close':
        d.push('Z');
        curX = startX;
        curY = startY;
        break;
    }
  }
  return d.join(' ');
};

// `ST_PathFillMode` shades a path's fill without naming a color: a cube's
// lit top and shaded side, a curved arrow's underside. A translucent black or
// white wash over the fill does that for every fill kind (solid, gradient,
// pattern, picture) alike; the strengths follow the reference desktop app's rendering.
const PATH_SHADE: Readonly<Record<Exclude<PathFillMode, 'none' | 'norm'>, string>> = {
  darken: 'fill="#000" fill-opacity="0.4"',
  darkenLess: 'fill="#000" fill-opacity="0.2"',
  lighten: 'fill="#fff" fill-opacity="0.4"',
  lightenLess: 'fill="#fff" fill-opacity="0.2"',
};

// How far a sketched outline strays from the true geometry, as a fraction of
// the shape's size. The reference desktop app generates its hand-drawn path itself and does
// not document the algorithm; these only approximate how far each style
// wanders.
const SKETCH_AMPLITUDE: Record<LineSketch, number> = {
  curved: 0.008,
  freehand: 0.014,
  scribble: 0.022,
};
// Straight edges are split into wobbles about this fraction of the shape long.
const SKETCH_STEP = 0.12;

// mulberry32: a small seeded PRNG, so a sketched shape draws the same wobble
// on every render.
const seededRandom = (seed: number): (() => number) => {
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let t = state;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4_294_967_296;
  };
};

/**
 * An approximation of a sketched outline (`ask:lineSketchStyleProps`): every
 * edge of `geom` is redrawn as a seeded hand-drawn wobble. Only used for a
 * preset geometry the writer left crisp; sketches the reference desktop app wrote already
 * carry their hand-drawn path as custom geometry.
 */
const sketchGeometry = (
  geom: CustomGeometry,
  sketch: LineSketch,
  w: number,
  h: number,
  seed: number,
): CustomGeometry => {
  const random = seededRandom(seed);
  const jitter = (amp: number): number => (random() * 2 - 1) * amp;
  const paths = geom.paths.map((path): GeomPath => {
    const cw = path.w ?? w;
    const ch = path.h ?? h;
    const size = Math.max(Math.min(cw, ch), Math.max(cw, ch) / 4);
    const amp = SKETCH_AMPLITUDE[sketch] * size;
    const step = SKETCH_STEP * Math.max(cw, ch);
    const nudge = (pt: GeomPoint): GeomPoint => ({ x: pt.x + jitter(amp), y: pt.y + jitter(amp) });
    const commands: GeomCommand[] = [];
    let curX = 0;
    let curY = 0;
    let startX = 0;
    let startY = 0;
    const wobbleTo = (x: number, y: number): void => {
      const dx = x - curX;
      const dy = y - curY;
      const len = Math.hypot(dx, dy);
      const count = step > 0 ? Math.max(1, Math.round(len / step)) : 1;
      // Unit normal of the edge; the wobble bends each piece sideways.
      const nx = len > 0 ? -dy / len : 0;
      const ny = len > 0 ? dx / len : 0;
      let px = curX;
      let py = curY;
      for (let i = 1; i <= count; i++) {
        const last = i === count;
        const ex = curX + (dx * i) / count + (last ? 0 : jitter(amp / 2));
        const ey = curY + (dy * i) / count + (last ? 0 : jitter(amp / 2));
        const bend = jitter(amp);
        const control = { x: (px + ex) / 2 + nx * bend, y: (py + ey) / 2 + ny * bend };
        commands.push({ kind: 'quadBezTo', pts: [control, { x: ex, y: ey }] });
        px = ex;
        py = ey;
      }
      curX = x;
      curY = y;
    };
    for (const cmd of path.commands) {
      switch (cmd.kind) {
        case 'moveTo':
          curX = cmd.pt.x;
          curY = cmd.pt.y;
          startX = curX;
          startY = curY;
          commands.push(cmd);
          break;
        case 'lnTo':
          wobbleTo(cmd.pt.x, cmd.pt.y);
          break;
        case 'quadBezTo':
          commands.push({ kind: 'quadBezTo', pts: [nudge(cmd.pts[0]), cmd.pts[1]] });
          curX = cmd.pts[1].x;
          curY = cmd.pts[1].y;
          break;
        case 'cubicBezTo':
          commands.push({
            kind: 'cubicBezTo',
            pts: [nudge(cmd.pts[0]), nudge(cmd.pts[1]), cmd.pts[2]],
          });
          curX = cmd.pts[2].x;
          curY = cmd.pts[2].y;
          break;
        case 'arcTo':
          for (const s of arcToCubicSegments(curX, curY, cmd.wR, cmd.hR, cmd.stAng, cmd.swAng)) {
            commands.push({
              kind: 'cubicBezTo',
              pts: [
                nudge({ x: s.c1x, y: s.c1y }),
                nudge({ x: s.c2x, y: s.c2y }),
                { x: s.ex, y: s.ey },
              ],
            });
            curX = s.ex;
            curY = s.ey;
          }
          break;
        case 'close':
          // The closing edge is a straight line too, so it wobbles as well.
          if (curX !== startX || curY !== startY) wobbleTo(startX, startY);
          commands.push(cmd);
          curX = startX;
          curY = startY;
          break;
      }
    }
    return { ...path, commands };
  });
  return { ...geom, paths };
};

/**
 * Renders an evaluated {@link CustomGeometry} (a `<a:custGeom>` or a preset
 * from `getPresetGeometry`) as `<path>`s in the shape's slide box. Returns
 * `''` when nothing drawable remains, so the caller can fall back to the
 * labelled rect.
 *
 * Per-path `fill="none"` paints stroke-only; `stroke="0"` paints
 * fill-only — mirroring `ST_PathFillMode` / the path `stroke` flag.
 */
const customGeometryToSvg = (
  geom: CustomGeometry,
  x: number,
  y: number,
  w: number,
  h: number,
  { fill, fillAttrs: fillExtra, stroke, strokeWidth, strokeAttrs: strokeExtra, line }: PaintResult,
): string => {
  const out: string[] = [];
  for (const path of geom.paths) {
    const d = geometryPathData(path, x, y, w, h);
    if (d === '') continue;
    const filled = path.fill !== 'none' && fill !== 'none';
    const strokeAttrs = path.stroke
      ? ` stroke="${stroke}" stroke-width="${E(strokeWidth)}"${strokeExtra ? ` ${strokeExtra}` : ''}`
      : ' stroke="none"';
    const shade = filled && path.fill !== 'norm' ? PATH_SHADE[path.fill] : null;
    if (shade !== null || line !== null) {
      // Fill, then the shade, then the outline on top of both.
      if (filled)
        out.push(`<path d="${d}" fill="${fill}"${fillExtra} stroke="none" fill-rule="evenodd"/>`);
      if (shade !== null) out.push(`<path d="${d}" ${shade} stroke="none" fill-rule="evenodd"/>`);
      if (path.stroke)
        out.push(
          line !== null
            ? strokePathSvg(d, line, mintId)
            : `<path d="${d}" fill="none"${strokeAttrs}/>`,
        );
      continue;
    }
    const fillAttrs = filled ? `fill="${fill}"${fillExtra}` : 'fill="none"';
    out.push(`<path d="${d}" ${fillAttrs}${strokeAttrs} fill-rule="evenodd"/>`);
  }
  return out.join('');
};

const renderShapeContent = (
  shape: SlideShapeData,
  pres: PresentationData,
  theme: PresentationTheme | null,
  ctx: LayoutCtx,
): string => {
  // Use the inheriting resolver: shape → layout → master. Slide
  // placeholders routinely defer geometry to the master, so the literal
  // `getShapeBounds` returns null for them and the preview would hide
  // every title / body / footer slot.
  const authored = getShapeBoundsResolved(pres, shape);
  if (!authored) return '';
  const rotation = getShapeRotation(shape);
  const bounds = placeInGroup(authored, rotation, ctx.group);
  const { x, y, w, h } = bounds;
  const kind = getShapeKind(shape);
  // Connectors (lines) are legitimately zero-height when horizontal or
  // zero-width when vertical — only a true point (both zero) is degenerate.
  // Every other shape with no area is invisible, so skip it.
  if (kind === 'connector' ? w <= 0 && h <= 0 : w <= 0 || h <= 0) return '';

  const fill = getShapeFillEffective(pres, shape);
  const stroke = getShapeStrokeEffective(pres, shape);
  const flip = getShapeFlip(shape) ?? { horizontal: false, vertical: false };
  const phType = getShapePlaceholderType(shape);
  const cx = x + w / 2;
  const cy = y + h / 2;

  // Build the transform string. Rotation around the shape's centre,
  // then flips around the same point if set.
  const transforms: string[] = [];
  if (rotation !== 0) transforms.push(`rotate(${rotation} ${E(cx)} ${E(cy)})`);
  if (flip.horizontal) transforms.push(`translate(${E(2 * cx)} 0) scale(-1 1)`);
  if (flip.vertical) transforms.push(`translate(0 ${E(2 * cy)}) scale(1 -1)`);
  const transform = transforms.length > 0 ? ` transform="${transforms.join(' ')}"` : '';
  // Text follows the shape's ROTATION but not its flips — the reference desktop app mirrors a
  // shape's geometry on flip while keeping its text upright and readable.
  // flip.vertical alone (or combined with flip.horizontal) still needs an
  // extra half-turn to keep the label right-reading-up, though: flipping a
  // shape top-to-bottom turns its (unflipped) text upside down, so the reference desktop app
  // adds 180° to the text's rotation specifically for a vertical flip.
  // flip.horizontal never needs this — mirroring left-right keeps reading
  // direction (and text-upright-ness) unchanged. Verified against real
  // LibreOffice output across rotation × {none, flipH, flipV, both}.
  const upright =
    rotation !== 0 && kind === 'shape' && getShapeBodyPrEffective(pres, shape).upright === true;
  const textRotation = upright ? 0 : (flip.vertical ? rotation + 180 : rotation) % 360;
  const textTransforms: string[] = [];
  if (textRotation !== 0) textTransforms.push(`rotate(${textRotation} ${E(cx)} ${E(cy)})`);
  // Cancel ancestor reflection in the text's local axes, before its rotation.
  // This preserves the transformed center and baseline direction, including
  // the half-turn introduced by a vertical group flip. Two reflections cancel
  // naturally, even when intervening groups have their own rotations.
  if (ctx.groupReflected) textTransforms.push(`translate(${E(2 * cx)} 0) scale(-1 1)`);
  const textTransform = textTransforms.length > 0 ? ` transform="${textTransforms.join(' ')}"` : '';

  const textOverlay =
    kind === 'shape' || kind === 'graphicFrame'
      ? renderTextBody(
          pres,
          shape,
          upright ? uprightTextBox(bounds, rotation) : bounds,
          theme,
          phType,
          ctx,
        )
      : '';

  if (kind === 'picture') {
    return renderPicture(
      shape,
      pres,
      x,
      y,
      w,
      h,
      transform,
      textOverlay,
      getShapeImageBytes(shape),
      getShapeImageFormat(shape),
      paint(shape, fill, stroke, theme, false, bounds, pres),
    );
  }

  // Shapes with an image fill (`<p:sp>` + `<a:blipFill>` instead of a
  // solid / gradient / pattern). The reference desktop app's "Insert Picture from
  // File" and several third-party tools emit pictures this way rather
  // than as top-level `<p:pic>`.
  if (kind === 'shape' && fill.kind === 'image') {
    return renderPicture(
      shape,
      pres,
      x,
      y,
      w,
      h,
      transform,
      textOverlay,
      getShapeImageFillBytes(shape),
      getShapeImageFormat(shape),
      paint(shape, fill, stroke, theme, false, bounds, pres),
    );
  }

  if (kind === 'connector') {
    const p = paint(shape, { kind: 'none' }, stroke, theme, false, bounds, pres);
    const geometry =
      getPresetGeometry(
        getShapePreset(shape) ?? 'line',
        { w: emu(w), h: emu(h) },
        getShapeAdjustValues(shape),
      ) ?? getPresetGeometry('line', { w: emu(w), h: emu(h) }, {});
    if (geometry === null) return '';
    return `${p.defs}<g${transform}>${customGeometryToSvg(geometry, x, y, w, h, p)}</g>`;
  }

  if (kind === 'group') {
    const xform = getGroupTransform(shape);
    const children = getGroupChildren(shape);
    if (children.length === 0) return '';
    const inverse: string[] = [];
    if (flip.vertical) inverse.push(`translate(0 ${E(2 * cy)}) scale(1 -1)`);
    if (flip.horizontal) inverse.push(`translate(${E(2 * cx)} 0) scale(-1 1)`);
    if (rotation !== 0) inverse.push(`rotate(${-rotation} ${E(cx)} ${E(cy)})`);
    const childCtx: LayoutCtx = {
      ...ctx,
      inverseGroupTransform: `${inverse.join(' ')} ${ctx.inverseGroupTransform}`,
      groupReflected: ctx.groupReflected !== (flip.horizontal !== flip.vertical),
      group: xform ? { outer: bounds, inner: xform.inner } : ctx.group,
    };
    const childrenSvg = children.map((c) => renderShape(c, pres, theme, childCtx)).join('');
    return `<g${transform}>${childrenSvg}</g>`;
  }

  const p = paint(shape, fill, stroke, theme, phType !== null, bounds, pres);
  if (fill.kind === 'background') {
    ctx.background.id ||= mintId();
    const id = mintId();
    // Background paint stays in slide coordinates even as the shape and its
    // ancestor groups rotate, reflect or scale around it.
    const inverse: string[] = [];
    if (flip.vertical) inverse.push(`translate(0 ${E(2 * cy)}) scale(1 -1)`);
    if (flip.horizontal) inverse.push(`translate(${E(2 * cx)} 0) scale(-1 1)`);
    if (rotation !== 0) inverse.push(`rotate(${-rotation} ${E(cx)} ${E(cy)})`);
    inverse.push(ctx.inverseGroupTransform);
    p.fill = `url(#${id})`;
    p.fillAttrs = '';
    p.defs += `<defs><pattern id="${id}" patternUnits="userSpaceOnUse" width="${ctx.background.width}" height="${ctx.background.height}" patternTransform="${inverse.join(' ')}"><use href="#${ctx.background.id}" xlink:href="#${ctx.background.id}"/></pattern></defs>`;
  }

  if (kind === 'graphicFrame') {
    // Charts and tables get real renders. SmartArt and the
    // graphicFrame variants @office-kit/pptx doesn't model fall through to a
    // labelled placeholder.
    if (isChartShape(shape)) {
      const chartSvg = renderChart(
        shape,
        x,
        y,
        w,
        h,
        transform,
        theme,
        getPresentationFonts(pres)?.minorLatin ?? null,
        ctx,
      );
      if (chartSvg) return chartSvg;
    }
    if (isTableShape(shape)) {
      const tableSvg = renderTable(shape, pres, x, y, w, h, transform, theme, ctx);
      if (tableSvg) return tableSvg;
    }
    let label = 'graphicFrame';
    try {
      if (isChartShape(shape)) {
        // `isChartShape` was true but renderChart returned null —
        // @office-kit/pptx couldn't model this chart kind. scatter / radar /
        // bubble now render; what's left here is stock / surface / 3D /
        // of-pie, which the reader still folds or drops.
        label = 'chart (unsupported kind)';
      } else if (isTableShape(shape)) {
        const t = getTableDimensions(shape);
        label = `table (${t.rows}×${t.cols})`;
      }
    } catch {
      // Fall through with the generic label.
    }
    const gfFallbackKind = label.startsWith('chart') ? 'chart' : 'graphicFrame';
    return `<g data-pptx-fallback="${gfFallbackKind}"${transform}><rect x="${E(x)}" y="${E(y)}" width="${E(w)}" height="${E(h)}" fill="${p.fill === 'none' ? '#F9FAFB' : p.fill}" stroke="#9CA3AF" stroke-width="${E(9_525)}" stroke-dasharray="${E(50_000)},${E(30_000)}"/>${renderPicturePlaceholderLabel(x, y, w, h, label)}${textOverlay}</g>`;
  }

  // kind === 'shape'
  const rawPreset = getShapePreset(shape);
  const preset = rawPreset ?? 'rect';

  const fa = p.fillAttrs;
  const sa = p.strokeAttrs ? ` ${p.strokeAttrs}` : '';
  // Custom geometry (<a:custGeom>) overrides the preset path entirely.
  // getShapePreset returns null for it, so only the no-preset case probes.
  const customGeom = rawPreset === null ? getShapeCustomGeometry(shape) : null;
  let geomSvg = customGeom !== null ? customGeometryToSvg(customGeom, x, y, w, h, p) : '';
  // No preset and no rendered custom geometry means either a custGeom that
  // failed to evaluate (a true fallback — marked) or no geometry at all
  // (placeholders inherit theirs from the layout, which is almost always a
  // rect — correct, not marked). The string probe distinguishes the two
  // because getShapeCustomGeometry returns null for both malformed custGeom
  // and absent custGeom.
  const isCustGeom =
    geomSvg === '' && rawPreset === null && getShapeXmlString(shape).includes('custGeom');

  const sketch = rawPreset !== null ? getShapeStrokeSketch(shape) : null;
  if (geomSvg !== '') {
    // geomSvg already holds the rendered custom geometry.
  } else if (sketch !== null && p.stroke !== 'none') {
    const geometry = getPresetGeometry(
      preset,
      { w: emu(w), h: emu(h) },
      getShapeAdjustValues(shape),
    );
    if (geometry !== null) {
      geomSvg = customGeometryToSvg(
        sketchGeometry(geometry, sketch, w, h, getShapeId(shape)),
        x,
        y,
        w,
        h,
        p,
      );
    }
  }
  if (geomSvg !== '') {
    // geomSvg already holds the rendered geometry.
  } else if (preset === 'rect' && p.line === null) {
    geomSvg = `<rect x="${E(x)}" y="${E(y)}" width="${E(w)}" height="${E(h)}" fill="${p.fill}"${fa} stroke="${p.stroke}" stroke-width="${E(p.strokeWidth)}"${sa}/>`;
  } else {
    const geometry = getPresetGeometry(
      preset,
      { w: emu(w), h: emu(h) },
      getShapeAdjustValues(shape),
    );
    if (geometry !== null) geomSvg = customGeometryToSvg(geometry, x, y, w, h, p);
    if (geomSvg === '') {
      // A preset name ECMA-376 does not define — fall back to a rectangle,
      // tagged with the name. The `<title>` shows on hover; the
      // `data-pptx-preset` attribute is for DevTools inspection.
      geomSvg = `<rect x="${E(x)}" y="${E(y)}" width="${E(w)}" height="${E(h)}" fill="${p.fill}"${fa} stroke="${p.stroke}" stroke-width="${E(p.strokeWidth)}"${sa} data-pptx-preset="${escapeXml(preset)}"><title>${escapeXml(`preset: ${preset}`)}</title></rect>`;
    }
  }

  // Effects (`<a:effectLst>`): outerShdw / innerShdw / glow / softEdge
  // / reflection / blur. Build a single SVG <filter> chain so multiple
  // effects compose the way the reference desktop app composes them.
  const fx = buildEffectsFilter(pres, shape);
  const filterAttr = fx ? ` filter="url(#${fx.id})"` : '';
  let fxDefs = fx ? fx.defs : '';
  // Reflection can't live in the `<filter>` chain (SVG has no flip-and-fade
  // primitive), so it's a duplicated, vertically mirrored copy of the raw
  // geometry masked by an opacity gradient — built from the un-filtered
  // geometry markup before the filter wraps it.
  const reflection = buildReflection(pres, shape, geomSvg, { x, y, w, h });
  // Apply the filter to the geometry only — text overlays use foreignObject
  // and react badly to feGaussianBlur (DOM gets rasterized).
  geomSvg = `<g${filterAttr}>${geomSvg}</g>`;
  if (reflection) {
    // Paint the reflection behind the shape; it sits below the bottom edge
    // so they don't overlap, but keeping it first matches the reference desktop app's z-order.
    geomSvg = reflection.svg + geomSvg;
    fxDefs += reflection.defs;
  }

  // Expose the shape's authored name as a data attribute so DevTools /
  // Selenium / a11y inspections can identify a shape without having to
  // parse SVG geometry. The alt-title / alt-description feed
  // `aria-label` so screen readers announce decks the same way
  // the reference desktop app's Accessibility Inspector reports them.
  const shapeName = (() => {
    try {
      return getShapeName(shape);
    } catch {
      return null;
    }
  })();
  const altTitle = (() => {
    try {
      return getShapeAltTitle(shape);
    } catch {
      return null;
    }
  })();
  const altDesc = (() => {
    try {
      return getShapeDescription(shape);
    } catch {
      return null;
    }
  })();
  const a11yLabel = altTitle ?? altDesc ?? null;
  const nameAttr = shapeName ? ` data-pptx-shape-name="${escapeXml(shapeName)}"` : '';
  const ariaAttr = a11yLabel ? ` role="img" aria-label="${escapeXml(a11yLabel)}"` : '';
  // Geometry carries rotation + flips; text carries rotation only so it stays
  // upright when the shape is flipped (matching the reference desktop app).
  const placedText = textOverlay ? `<g${textTransform}>${textOverlay}</g>` : '';
  const custGeomAttr = isCustGeom ? ' data-pptx-fallback="custGeom"' : '';
  const inner = `${p.defs}${fxDefs}<g${nameAttr}${ariaAttr}${custGeomAttr}><g${transform}>${geomSvg}</g>${placedText}</g>`;
  return inner;
};

// All object kinds use the same link wrapper, including pictures, connectors,
// charts and tables. Run links remain scoped to their rendered text.
const renderShape = (
  shape: SlideShapeData,
  pres: PresentationData,
  theme: PresentationTheme | null,
  ctx: LayoutCtx,
): string => {
  if (isShapeHidden(shape)) return '';
  const inner = renderShapeContent(shape, pres, theme, ctx);
  if (!inner) return inner;
  const href = clickActionHref(pres, getShapeClickAction(shape));
  const tooltip = href === undefined ? null : getShapeHyperlinkTooltip(shape);
  const titleEl = tooltip ? `<title>${escapeXml(tooltip)}</title>` : '';
  const targetAttrs =
    href === undefined || href.startsWith('#') ? '' : ' target="_blank" rel="noopener noreferrer"';
  const linked =
    href === undefined
      ? inner
      : `<a href="${escapeXml(href)}"${targetAttrs}>${titleEl}${inner}</a>`;
  return wrapWithShapeId(shape, linked, ctx);
};

/**
 * Names the object the slide's animation timing would target, so a player can
 * find it without knowing how the shape was drawn. One wrapper per object,
 * whatever its kind — a group carries its own id and its children theirs, so a
 * build on a group child is reachable inside a group that is animated itself.
 *
 * The id is the shape's `<p:cNvPr id>`, which is what `<p:spTgt spid>` names.
 * A deck may repeat one (nothing in the schema forbids it), and the attribute
 * repeats with it rather than inventing a unique number the timing could not
 * refer to.
 */
const wrapWithShapeId = (shape: SlideShapeData, svg: string, ctx: LayoutCtx): string => {
  if (!ctx.ownShapes) return svg;
  const id = (() => {
    try {
      return getShapeId(shape);
    } catch {
      return null;
    }
  })();
  return id === null ? svg : `<g data-pptx-shape-id="${id}">${svg}</g>`;
};

// ---------------------------------------------------------------------------
// Effects → SVG filter.

interface EffectsResult {
  readonly id: string;
  readonly defs: string;
}

interface ReflectionResult {
  readonly svg: string;
  readonly defs: string;
}

// Builds the reflection: a vertically mirrored copy of the shape's raw
// geometry placed below its bottom edge, faded by a vertical opacity mask.
// The reference desktop app encodes the mirror as a negative `sy`; `stA`/`endA` give the
// alpha at the near (contact) and far edges, `dist` the gap below the shape.
const buildReflection = (
  pres: PresentationData,
  shape: SlideShapeData,
  geomRaw: string,
  box: { x: number; y: number; w: number; h: number },
): ReflectionResult | null => {
  let effects: readonly ReturnType<typeof getShapeEffects>[number][];
  try {
    effects = getShapeEffectsEffective(pres, shape);
  } catch {
    return null;
  }
  const refl = effects.find((e) => e.kind === 'reflection');
  if (!refl || refl.kind !== 'reflection') return null;

  // Honor the authored vertical scale (signed: negative = the flip);
  // default to a full-height mirror when the deck omits `sy`, since a
  // reflection with no flip isn't a reflection.
  const f = refl.scaleY ?? -1;
  const startA = refl.startOpacity ?? 1;
  const endA = refl.opacity ?? 0;
  // stA / endA hold at stPos / endPos (fractions of the reflection's height
  // from the contact edge); past endPos the reflection keeps endA.
  const startPos = refl.startPosition ?? 0;
  const endPos = Math.max(startPos, refl.endPosition ?? 1);
  // Geometry coords are emitted in px (see `E`), so the transform math
  // works in px too: contact edge at the shape's bottom, gap pushed down.
  const contactPx = (box.y + box.h) / EMU_PER_PX;
  const distPx = refl.distEmu / EMU_PER_PX;
  // scale(1,f) about y=contactPx, then translate the whole thing down by dist.
  const transform = `translate(0 ${(distPx + contactPx * (1 - f)).toFixed(2)}) scale(1 ${f})`;

  const maskId = mintId();
  const gradId = mintId();
  // The mask lives in the copy's own coordinates, before the mirror: there
  // the contact edge is the bottom (y=1) of the bounding box when the copy is
  // flipped. White luminance × stop-opacity becomes the alpha.
  const [y1, y2] = f < 0 ? [1, 0] : [0, 1];
  const defs =
    `<defs><linearGradient id="${gradId}" x1="0" y1="${y1}" x2="0" y2="${y2}">` +
    `<stop offset="${startPos.toFixed(3)}" stop-color="#fff" stop-opacity="${startA.toFixed(3)}"/>` +
    `<stop offset="${endPos.toFixed(3)}" stop-color="#fff" stop-opacity="${endA.toFixed(3)}"/>` +
    `</linearGradient>` +
    `<mask id="${maskId}" maskContentUnits="objectBoundingBox">` +
    `<rect width="1" height="1" fill="url(#${gradId})"/></mask></defs>`;
  const svg = `<g transform="${transform}" mask="url(#${maskId})" data-pptx-reflection="1">${geomRaw}</g>`;
  return { svg, defs };
};

const buildEffectsFilter = (
  pres: PresentationData,
  shape: SlideShapeData,
): EffectsResult | null => {
  let effects: readonly ReturnType<typeof getShapeEffects>[number][];
  try {
    effects = getShapeEffectsEffective(pres, shape);
  } catch {
    return null;
  }
  if (effects.length === 0) return null;

  const id = mintId();
  const primitives: string[] = [];
  // Chain primitives by passing each result as `in` to the next merge.
  // The shape's original alpha + RGB live in SourceGraphic / SourceAlpha.
  const layers: string[] = [];
  const innerShadows: string[] = [];

  for (const e of effects) {
    if (e.kind === 'outerShdw') {
      // dist + angle → dx, dy in EMU → px.
      const rad = (e.angleDeg * Math.PI) / 180;
      const dx = (e.distEmu * Math.cos(rad)) / EMU_PER_PX;
      const dy = (e.distEmu * Math.sin(rad)) / EMU_PER_PX;
      const blurPx = e.blurEmu / EMU_PER_PX / 2;
      const opacity = e.opacity ?? 1;
      const color = e.color || '#000000';
      // feDropShadow handles the whole shadow primitive in one go.
      const out = `shdwOut${primitives.length}`;
      primitives.push(
        `<feDropShadow dx="${dx.toFixed(2)}" dy="${dy.toFixed(2)}" stdDeviation="${blurPx.toFixed(2)}" flood-color="${color}" flood-opacity="${opacity.toFixed(3)}" result="${out}"/>`,
      );
      layers.push(out);
    } else if (e.kind === 'innerShdw') {
      // SVG has no innerShadow primitive — synthesize via:
      //   inset = (sourceAlpha offset, blurred) - sourceAlpha (inverted)
      // and re-flood with the shadow color.
      const rad = (e.angleDeg * Math.PI) / 180;
      const dx = (e.distEmu * Math.cos(rad)) / EMU_PER_PX;
      const dy = (e.distEmu * Math.sin(rad)) / EMU_PER_PX;
      const blurPx = e.blurEmu / EMU_PER_PX / 2;
      const color = e.color || '#000000';
      const opacity = e.opacity ?? 1;
      const i = primitives.length;
      primitives.push(
        `<feGaussianBlur in="SourceAlpha" stdDeviation="${blurPx.toFixed(2)}" result="innerBlur${i}"/>`,
        `<feOffset in="innerBlur${i}" dx="${dx.toFixed(2)}" dy="${dy.toFixed(2)}" result="innerOff${i}"/>`,
        `<feComposite in="innerOff${i}" in2="SourceAlpha" operator="arithmetic" k2="-1" k3="1" result="innerMask${i}"/>`,
        `<feFlood flood-color="${color}" flood-opacity="${opacity.toFixed(3)}" result="innerCol${i}"/>`,
        `<feComposite in="innerCol${i}" in2="innerMask${i}" operator="in" result="innerOut${i}"/>`,
      );
      innerShadows.push(`innerOut${i}`);
    } else if (e.kind === 'glow') {
      // The reference desktop app and LibreOffice keep the glow color near-opaque for most of
      // the `rad` reach and feather only at the outer edge. Compositing flood
      // 'in' a single wide Gaussian caps peak alpha at ~0.5 and over-diffuses,
      // so decouple the saturated band (a large dilation) from the feather (a
      // small blur): dilate by half the full reach, then blur lightly.
      const radiusPx = e.radiusEmu / EMU_PER_PX;
      const dilatePx = radiusPx * 0.5;
      const featherPx = radiusPx * 0.3;
      const color = e.color || '#FFFFFF';
      const opacity = e.opacity ?? 1;
      const i = primitives.length;
      primitives.push(
        `<feMorphology in="SourceAlpha" operator="dilate" radius="${dilatePx.toFixed(2)}" result="glowExp${i}"/>`,
        `<feGaussianBlur in="glowExp${i}" stdDeviation="${featherPx.toFixed(2)}" result="glowBlur${i}"/>`,
        `<feFlood flood-color="${color}" flood-opacity="${opacity.toFixed(3)}" result="glowCol${i}"/>`,
        `<feComposite in="glowCol${i}" in2="glowBlur${i}" operator="in" result="glowOut${i}"/>`,
      );
      layers.push(`glowOut${i}`);
    } else if (e.kind === 'softEdge') {
      // Soft edge fades the shape's outline inward over `rad` while its
      // content stays sharp: shrink the alpha by half the radius, feather it
      // across the rest, and keep the source only where that mask allows.
      const radiusPx = e.radiusEmu / EMU_PER_PX;
      const i = primitives.length;
      primitives.push(
        `<feMorphology in="SourceAlpha" operator="erode" radius="${(radiusPx / 2).toFixed(2)}" result="softCore${i}"/>`,
        `<feGaussianBlur in="softCore${i}" stdDeviation="${(radiusPx / 4).toFixed(2)}" result="softMask${i}"/>`,
        `<feComposite in="SourceGraphic" in2="softMask${i}" operator="in" result="softOut${i}"/>`,
      );
      // softEdge replaces the source; we drop earlier layers and the
      // unmodified source is no longer painted on top.
      layers.length = 0;
      layers.push(`softOut${i}`);
    } else if (e.kind === 'blur') {
      const blurPx = e.radiusEmu / EMU_PER_PX / 2;
      const i = primitives.length;
      primitives.push(
        `<feGaussianBlur in="SourceGraphic" stdDeviation="${blurPx.toFixed(2)}" result="blurOut${i}"/>`,
      );
      layers.length = 0;
      layers.push(`blurOut${i}`);
    }
    // Reflection is handled outside the filter chain (see buildReflection):
    // SVG `<filter>` has no flip-and-fade primitive.
  }

  // Compose outer effects, the source, then the inner shadows.
  if (layers.length === 0 && innerShadows.length === 0) return null;

  // Paint the source over outer shadows/glows. softEdge/blur replaced the
  // source so we don't double-paint.
  const replacedSource = effects.some((e) => e.kind === 'softEdge' || e.kind === 'blur');
  const mergeChildren = layers.map((l) => `<feMergeNode in="${l}"/>`).join('');
  const sourceMerge = replacedSource ? '' : '<feMergeNode in="SourceGraphic"/>';
  // An inner shadow darkens the source itself; painting it behind an opaque
  // SourceGraphic makes it disappear. Outer shadows and glows stay behind.
  const innerMerge = innerShadows.map((layer) => `<feMergeNode in="${layer}"/>`).join('');
  primitives.push(`<feMerge>${mergeChildren}${sourceMerge}${innerMerge}</feMerge>`);

  const defs = `<defs><filter id="${id}" x="-25%" y="-25%" width="150%" height="150%">${primitives.join('')}</filter></defs>`;
  return { id, defs };
};

// ---------------------------------------------------------------------------
// Slide composition.

// getSlideShapes / getSlideLayoutShapes / getSlideMasterShapes flatten group
// descendants into the returned list (document order: each group is followed
// immediately by its descendants), while renderShape already recurses into
// groups and draws every child with the group transform applied. Rendering
// the flat list verbatim would therefore paint each group child a second
// time, untransformed — visibly offset whenever the group's chOff differs
// from its off. Walk the flat list and skip each group's descendants.
//
// The decoration readers (layout / master) additionally drop placeholder
// shapes from their flat list, so placeholder descendants must not be
// counted when skipping.
const flattenedDescendantCount = (group: SlideShapeData, dropPlaceholders: boolean): number => {
  let count = 0;
  for (const child of getGroupChildren(group)) {
    if (!dropPlaceholders || !isShapePlaceholder(child)) count += 1;
    if (getShapeKind(child) === 'group') {
      count += flattenedDescendantCount(child, dropPlaceholders);
    }
  }
  return count;
};

const topLevelShapes = (
  shapes: ReadonlyArray<SlideShapeData>,
  opts: { dropPlaceholders: boolean },
): SlideShapeData[] => {
  const out: SlideShapeData[] = [];
  let skip = 0;
  for (const shape of shapes) {
    if (skip > 0) {
      skip -= 1;
      continue;
    }
    out.push(shape);
    if (getShapeKind(shape) === 'group') {
      skip = flattenedDescendantCount(shape, opts.dropPlaceholders);
    }
  }
  return out;
};

// What `renderSurface` draws: a slide over its layout and master, or a layout
// (or, with `master`, the master behind it) on its own.
type Surface =
  | { readonly slide: SlideData; readonly layout: SlideLayoutData | null; readonly master: false }
  | { readonly slide: null; readonly layout: SlideLayoutData; readonly master: boolean };

export const renderSlideSvg = (
  pres: PresentationData,
  slide: SlideData,
  opts: RenderSlideOptions = {},
): string => renderSurface(pres, { slide, layout: getSlideLayout(slide), master: false }, opts);

/**
 * Draws a slide layout — or, with `master`, its slide master — the way
 * the reference desktop app's Slide Master view shows it behind the placeholders: the
 * background and the decorative (non-placeholder) shapes of the master and,
 * for a layout, of the layout itself. A layout that hides background graphics
 * leaves the master's shapes out. Placeholders are not drawn; an editor draws
 * them with their prompt text over this.
 */
export const renderSlideLayoutSvg = (
  pres: PresentationData,
  layout: SlideLayoutData,
  opts: RenderSlideOptions & { readonly master?: boolean } = {},
): string => renderSurface(pres, { slide: null, layout, master: opts.master ?? false }, opts);

const renderSurface = (
  pres: PresentationData,
  surface: Surface,
  opts: RenderSlideOptions,
): string => {
  const { slide, master } = surface;
  const size = getSlideSize(pres) ?? DEFAULT_SIZE;
  const W = size.width as number;
  const H = size.height as number;
  const theme = getPresentationTheme(pres);
  activeColorMap = getEffectiveColorMap(slide ?? surface.layout);
  activeDeckTextColor = resolveDeckBodyTextColor(slide ?? surface.layout) ?? '#000000';
  const position = slide ? getSlides(pres).indexOf(slide) : 0;
  // A template has no number of its own; the reference desktop app shows ‹#› there.
  const isTemplate =
    slide !== null &&
    surface.layout !== null &&
    [getSlideLayoutPartName(surface.layout), getSlideMasterPartName(surface.layout)].includes(
      getSlidePartName(slide),
    );
  activeSlideNumber = isTemplate
    ? '‹#›'
    : String(getPresentationFirstSlideNumber(pres) + Math.max(0, position));
  const ctx: LayoutCtx = {
    group: null,
    groupReflected: false,
    mode: opts.textLayout ?? 'foreignObject',
    measure: opts.measureText ?? defaultMeasurer,
    // The host's mapping is svg-only, so foreignObject output (including its
    // autofit, measured with the SVG engine) never depends on it.
    resolveFamily:
      opts.textLayout === 'svg' ? (opts.resolveFamily ?? substituteFamily) : substituteFamily,
    eastAsianFamily: opts.textLayout === 'svg' ? opts.eastAsianFamily : undefined,
    ownShapes: true,
    background: { id: '', width: W / EMU_PER_PX, height: H / EMU_PER_PX },
    inverseGroupTransform: '',
  };

  let bg: ReturnType<typeof getSlideBackground> = slide
    ? getSlideBackground(slide)
    : { kind: 'inherit' };
  // B10 — when the slide reports inherit, walk to the layout; when the
  // layout also inherits, walk one more step to the master. Real brand
  // templates put the actual background fill on the master only.
  if (bg.kind === 'inherit') {
    const layout = surface.layout;
    if (layout) {
      const layoutBg: ReturnType<typeof getSlideBackground> = master
        ? { kind: 'inherit' }
        : getSlideLayoutBackground(layout);
      if (layoutBg.kind !== 'inherit') {
        bg = layoutBg;
      } else {
        const masterBg = getSlideMasterBackground(pres, layout);
        if (masterBg.kind !== 'inherit') bg = masterBg;
      }
    }
  }
  let bgColor = '#FFFFFF';
  const bgOpacity = bg.kind === 'solid' ? bg.opacity : undefined;
  const bgOpacityAttr = bgOpacity === undefined ? '' : ` fill-opacity="${bgOpacity}"`;
  let bgGradient = '';
  let bgGradientDefs = '';
  if (bg.kind === 'solid') {
    bgColor = resolveColor(bg.color, theme, '#FFFFFF');
  } else if (bg.kind === 'gradient') {
    // B11 — gradient slide backgrounds. Use the same projector as
    // shape fills so radial / rect / shape paths all behave.
    // Walk slide → layout → master for the actual gradient definition.
    let grad = slide ? getSlideBackgroundGradientFill(slide) : null;
    if (!grad) {
      const layout = surface.layout;
      if (layout) {
        grad = master ? null : getSlideLayoutBackgroundGradientFill(layout);
        if (!grad) grad = getSlideMasterBackgroundGradientFill(pres, layout);
      }
    }
    if (grad) {
      const built = gradientDef(grad, theme);
      bgGradientDefs = built.defs;
      bgGradient = `<rect width="${E(W)}" height="${E(H)}" fill="${built.fillAttr}"/>`;
    }
  } else if (bg.kind === 'pattern') {
    let pat = slide ? getSlideBackgroundPatternFill(pres, slide) : null;
    if (!pat) {
      const layout = surface.layout;
      if (layout) {
        pat = master ? null : getSlideLayoutBackgroundPatternFill(pres, layout);
        if (!pat) pat = getSlideMasterBackgroundPatternFill(pres, layout);
      }
    }
    if (pat) {
      const built = patternDef(pat);
      bgGradientDefs += built.defs;
      bgGradient = `<rect width="${E(W)}" height="${E(H)}" fill="${built.fillAttr}"/>`;
    }
  } else if (theme && bg.kind === 'inherit') {
    bgColor = normalizeHex(theme.light1);
  }

  // Slide background image (`<p:bgPr><a:blipFill>`). Paint it above the
  // solid bg-color rect so the bytes show through; shapes still draw
  // on top of the image.
  let bgImage = '';
  if (bg.kind === 'image') {
    let bytes = slide ? getSlideBackgroundImageBytes(slide) : null;
    if (!bytes && pres) {
      const layout = surface.layout;
      if (layout) {
        bytes = master ? null : getSlideLayoutBackgroundImageBytes(pres, layout);
        if (!bytes) bytes = getSlideMasterBackgroundImageBytes(pres, layout);
      }
    }
    if (bytes) {
      const fmt = detectImageFormatLocal(bytes);
      const mime = fmt ? (imageMime[fmt] ?? 'image/png') : 'image/png';
      const dataUrl = `data:${mime};base64,${u8ToBase64(bytes)}`;
      const layout = slide ? getSlideBackgroundImageFillLayout(slide) : null;
      const crop = slide ? getSlideBackgroundImageCrop(slide) : null;
      const cropLeft = crop?.left ?? 0,
        cropTop = crop?.top ?? 0;
      const cropRight = crop?.right ?? 0,
        cropBottom = crop?.bottom ?? 0;
      const opacity = (slide && getSlideBackgroundImageOpacity(slide)) ?? 1;
      const intrinsic =
        layout?.mode === 'tile' && slide ? getSlideBackgroundImageIntrinsicSize(slide) : null;
      if (layout?.mode === 'tile' && intrinsic) {
        const pattern = imageTilePattern(
          dataUrl,
          layout,
          intrinsic,
          0,
          0,
          W,
          H,
          cropLeft,
          cropTop,
          cropRight,
          cropBottom,
        );
        bgImage = `${pattern.defs}<rect width="${E(W)}" height="${E(H)}" fill="${pattern.fill}" opacity="${opacity}"/>`;
      } else {
        const stretch = layout?.mode === 'stretch' ? layout : null;
        const left = stretch?.left ?? 0;
        const top = stretch?.top ?? 0;
        const width = Math.max(0, W * (1 - left - (stretch?.right ?? 0)));
        const height = Math.max(0, H * (1 - top - (stretch?.bottom ?? 0)));
        const sourceWidth = 1 - cropLeft - cropRight;
        const sourceHeight = 1 - cropTop - cropBottom;
        const imageWidth = sourceWidth > 0 ? width / sourceWidth : 0;
        const imageHeight = sourceHeight > 0 ? height / sourceHeight : 0;
        const clipId = mintId();
        const sourceClipId = mintId();
        bgImage = `<defs><clipPath id="${clipId}"><rect width="${E(W)}" height="${E(H)}"/></clipPath><clipPath id="${sourceClipId}"><rect x="${E(W * left)}" y="${E(H * top)}" width="${E(width)}" height="${E(height)}"/></clipPath></defs><g clip-path="url(#${clipId})"><g clip-path="url(#${sourceClipId})"><image opacity="${opacity}" x="${E(W * left - imageWidth * cropLeft)}" y="${E(H * top - imageHeight * cropTop)}" width="${E(imageWidth)}" height="${E(imageHeight)}" href="${dataUrl}" xlink:href="${dataUrl}" preserveAspectRatio="none"/></g></g>`;
      }
    }
  }

  // Layout-level non-placeholder shapes — corner bars, divider lines,
  // template logos as solid rects. Painted *before* slide shapes so
  // slide content stays on top.
  // Template decoration: the non-placeholder shapes on the slide master and
  // its layout (corner bars, divider lines, logos, watermark text). Render them
  // through the full `renderShape` pipeline — master behind layout, both behind
  // the slide's own content — so logos (pictures), text and real geometry all
  // appear. Picture bytes resolve because the shapes are bound to their part.
  let layoutBgShapes = '';
  const layoutForBg = surface.layout;
  const paintBackground = opts.background ?? true;
  if (paintBackground && layoutForBg && !(slide && isSlideBackgroundGraphicsHidden(slide))) {
    try {
      // A layout or master opened as a slide draws its own shapes as content.
      const own = slide ? getSlidePartName(slide) : null;
      const isMaster = own !== null && own === getSlideMasterPartName(layoutForBg);
      const isLayout = own !== null && own === getSlideLayoutPartName(layoutForBg);
      const masterShapes = topLevelShapes(
        isMaster || (!master && isSlideLayoutBackgroundGraphicsHidden(layoutForBg))
          ? []
          : getSlideMasterShapes(pres, layoutForBg),
        {
          dropPlaceholders: true,
        },
      );
      const layoutShapes = topLevelShapes(
        master || isMaster || isLayout ? [] : getSlideLayoutShapes(pres, layoutForBg),
        { dropPlaceholders: true },
      );
      // Drawn as background: these come from the layout and the master, whose
      // shape ids mean nothing to this slide's timing.
      const bgCtx: LayoutCtx = { ...ctx, ownShapes: false };
      layoutBgShapes = [...masterShapes, ...layoutShapes]
        .map((s) => renderShape(s, pres, theme, bgCtx))
        .join('');
    } catch {
      layoutBgShapes = '';
    }
  }

  const shapesSvg = topLevelShapes(slide ? getSlideShapes(slide) : [], { dropPlaceholders: false })
    .map((s) => renderShape(s, pres, theme, ctx))
    .join('');

  const backgroundSvg = `${bgOpacity === undefined ? '' : `<rect width="${E(W)}" height="${E(H)}" fill="#FFFFFF"/>`}<rect width="${E(W)}" height="${E(H)}" fill="${bgColor}"${bgOpacityAttr}/>${bgGradient}${bgImage}`;

  return [
    `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" viewBox="0 0 ${E(W)} ${E(H)}" preserveAspectRatio="xMidYMid meet"${ctx.mode === 'foreignObject' ? LINEAR_TEXT : ''}>`,
    bgGradientDefs,
    // A shape with a background fill still references the definition when the
    // surface itself is left transparent.
    ctx.background.id
      ? `<defs><g id="${ctx.background.id}">${backgroundSvg}</g></defs>${paintBackground ? `<use href="#${ctx.background.id}" xlink:href="#${ctx.background.id}"/>` : ''}`
      : paintBackground
        ? backgroundSvg
        : '',
    layoutBgShapes,
    shapesSvg,
    '</svg>',
  ].join('');
};

// Minimal magic-byte sniffer covering the formats we already know how
// to MIME-type. Used for slide background images, which @office-kit/pptx
// returns as raw bytes without exposing the format.
const detectImageFormatLocal = (bytes: Uint8Array): string | null => {
  if (bytes.length < 4) return null;
  if (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47)
    return 'png';
  if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) return 'jpeg';
  if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) return 'gif';
  if (bytes[0] === 0x42 && bytes[1] === 0x4d) return 'bmp';
  if (
    bytes.length >= 12 &&
    bytes[0] === 0x52 &&
    bytes[1] === 0x49 &&
    bytes[2] === 0x46 &&
    bytes[3] === 0x46 &&
    bytes[8] === 0x57 &&
    bytes[9] === 0x45 &&
    bytes[10] === 0x42 &&
    bytes[11] === 0x50
  )
    return 'webp';
  return null;
};
