// Charts, text warps and custom tabs are placed from measured text widths. A web
// font that arrives after the first render changes those widths, so whatever
// renders a slide reads `fontLoads()` to run again once it has.

let loads = $state(0);

export const fontLoads = (): number => loads;

/** Counts font loads until the returned function is called. */
export function watchFontLoads(): () => void {
  const count = () => {
    loads++;
  };
  document.fonts.addEventListener('loadingdone', count);
  return () => document.fonts.removeEventListener('loadingdone', count);
}
