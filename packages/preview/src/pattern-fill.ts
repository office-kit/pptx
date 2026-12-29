// `<a:pattFill>` presets (ECMA-376 §20.1.10.49 ST_PresetPatternVal) as SVG.
//
// The specification names the presets but does not draw them. These are the
// 8 × 8 tiles the reference desktop app paints, read back from its own output:
// one tile dot is one point, and the tiling starts at the slide's corner, so
// two touching shapes continue one another's pattern.

/** Eight rows of eight dots, one hex byte per row, leftmost dot in the high bit. */
const TILES: Readonly<Record<string, string>> = {
  pct5: '8000000008000000',
  pct10: '8000080080000800',
  pct20: '8800220088002200',
  pct25: '8822882288228822',
  pct30: 'aa44aa11aa44aa11',
  pct40: 'aa55aa51aa55aa15',
  pct50: 'aa55aa55aa55aa55',
  pct60: 'ee55bb55ee55bb55',
  pct70: '77dd77dd77dd77dd',
  pct75: '77ffddff77ffddff',
  pct80: 'effffeffeffffeff',
  pct90: 'fffffff7ffffff7f',
  horz: 'ff00000000000000',
  vert: '8080808080808080',
  ltHorz: 'ff000000ff000000',
  ltVert: '8888888888888888',
  dkHorz: 'ffff0000ffff0000',
  dkVert: 'cccccccccccccccc',
  narHorz: 'ff00ff00ff00ff00',
  narVert: '5555555555555555',
  dashHorz: 'f00000000f000000',
  dashVert: '8080808008080808',
  cross: 'ff80808080808080',
  ltDnDiag: '8844221188442211',
  ltUpDiag: '1122448811224488',
  dkDnDiag: 'cc663399cc663399',
  dkUpDiag: '3366cc993366cc99',
  wdDnDiag: 'c1e070381c0e0783',
  wdUpDiag: '83070e1c3870e0c1',
  dashDnDiag: '0000884422110000',
  dashUpDiag: '0000112244880000',
  smCheck: '9966669999666699',
  lgCheck: 'f0f0f0f00f0f0f0f',
  smGrid: 'ff888888ff888888',
  lgGrid: 'ff80808080808080',
  dotGrid: 'aa00800080008000',
  smConfetti: '8008400210012004',
  lgConfetti: 'b130031bd8c00c8d',
  horzBrick: 'ff808080ff080808',
  diagBrick: '0102040818244281',
  solidDmnd: '10387cfe7c381000',
  openDmnd: '8244281028448201',
  dotDmnd: '8000220008002200',
  plaid: 'aa55aa55f0f0f0f0',
  sphere: '77898f8f7798f8f8',
  weave: '8854224588142251',
  divot: '0010081000800180',
  shingle: '038448300c020101',
  wave: '001825c0001825c0',
  trellis: 'ff66ff99ff66ff99',
  zigZag: '8142241881422418',
};

const TILE_DOTS = 8;

// The three wide diagonals are smooth lines rather than dots. Each runs one
// tile past the edge so its neighbours' halves meet at the corners.
const DIAGONALS: Readonly<Record<string, string>> = {
  dnDiag: 'M-8 -8L16 16M0 -8L16 8M-8 0L8 16',
  upDiag: 'M-8 16L16 -8M-8 8L8 -8M0 16L16 0',
  diagCross: 'M-8 -8L16 16M0 -8L16 8M-8 0L8 16M-8 16L16 -8M-8 8L8 -8M0 16L16 0',
};
// CSS px per point.
const DOT_PX = 96 / 72;

// Horizontal runs of dots, so the path has no seams between neighbours.
const tilePath = (tile: string): string => {
  let d = '';
  for (let y = 0; y < TILE_DOTS; y++) {
    const row = Number.parseInt(tile.slice(y * 2, y * 2 + 2), 16);
    for (let x = 0; x < TILE_DOTS; x++) {
      if ((row & (0x80 >> x)) === 0) continue;
      const start = x;
      while (x + 1 < TILE_DOTS && (row & (0x80 >> (x + 1))) !== 0) x++;
      d += `M${start} ${y}h${x + 1 - start}v1h${start - x - 1}z`;
    }
  }
  return d;
};

/** An SVG `<pattern>` for a preset; an unknown preset name paints as `pct50`. */
export const presetPatternSvg = (
  id: string,
  preset: string,
  foreground: string,
  background: string,
): string => {
  const diagonal = DIAGONALS[preset];
  const path =
    diagonal === undefined
      ? `<path d="${tilePath(TILES[preset] ?? TILES.pct50!)}" fill="${foreground}"/>`
      : `<path d="${diagonal}" fill="none" stroke="${foreground}" stroke-width="1.5"/>`;
  return (
    `<pattern id="${id}" patternUnits="userSpaceOnUse" width="${TILE_DOTS}" height="${TILE_DOTS}" patternTransform="scale(${DOT_PX.toFixed(5)})">` +
    `<rect width="${TILE_DOTS}" height="${TILE_DOTS}" fill="${background}"/>${path}</pattern>`
  );
};
