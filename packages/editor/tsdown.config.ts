import { readFile } from 'node:fs/promises';
import { transform } from 'esbuild';
import { compile, compileModule } from 'svelte/compiler';
import { defineConfig, type Rolldown } from 'tsdown';

// The editor is written in Svelte but ships as plain JavaScript: components are
// compiled here and the Svelte runtime is bundled (it is a devDependency), so a
// host page needs no framework. Component styles are injected at mount into the
// editor's shadow root (`css: 'injected'`).
//
// Styles end up in string literals, which the host's minifier leaves alone, so
// they are minified here.
const minifyCss = async (css: string) =>
  (await transform(css, { loader: 'css', minify: true })).code.trim();

const INJECTED_CSS = /(const \$\$css = \{\s*hash: '[^']*',\s*code: )'(?:[^'\\]|\\.)*'/;

const svelte: Rolldown.Plugin = {
  name: 'svelte',
  async load(id) {
    if (id.endsWith('.svelte')) {
      const source = await readFile(id, 'utf8');
      const { js } = compile(source, {
        filename: id,
        generate: 'client',
        css: 'injected',
        // No `window.__svelte` version registry on the host's page.
        discloseVersion: false,
      });
      const { css } = compile(source, { filename: id, generate: 'client', css: 'external' });
      if (!css) return { code: js.code, moduleType: 'js' };
      if (!INJECTED_CSS.test(js.code)) throw new Error(`No injected styles found in ${id}`);
      const styles = JSON.stringify(await minifyCss(css.code));
      return {
        code: js.code.replace(INJECTED_CSS, (_, before: string) => before + styles),
        moduleType: 'js',
      };
    }
    if (id.endsWith('.svelte.ts')) {
      const source = await transform(await readFile(id, 'utf8'), { loader: 'ts' });
      const { js } = compileModule(source.code, {
        filename: id,
        generate: 'client',
        discloseVersion: false,
      });
      return { code: js.code, moduleType: 'js' };
    }
    if (id.endsWith('.css?inline')) {
      const css = await readFile(id.slice(0, -'?inline'.length), 'utf8');
      return { code: `export default ${JSON.stringify(await minifyCss(css))};`, moduleType: 'js' };
    }
    return null;
  },
};

export default defineConfig({
  entry: {
    index: 'src/index.ts',
    merge: 'src/merge.ts',
    headless: 'src/headless.ts',
    internal: 'src/internal.ts',
    'internal/animation-player': 'src/internal-animation-player.ts',
  },
  format: ['esm'],
  target: 'es2022',
  platform: 'browser',
  // Without `production`, Svelte's development checks stay in: they are switched
  // by a runtime test no minifier can fold.
  inputOptions: { resolve: { conditionNames: ['browser', 'production', 'import', 'default'] } },
  plugins: [svelte],
  deps: { neverBundle: [/^@office-kit\//], onlyBundle: ['svelte', 'esm-env', 'clsx'] },
  dts: { generator: 'oxc' },
  sourcemap: true,
  clean: true,
});
