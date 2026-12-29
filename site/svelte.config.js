import adapter from '@sveltejs/adapter-static';
import { vitePreprocess } from '@sveltejs/vite-plugin-svelte';
import { mdsvex, escapeSvelte } from 'mdsvex';
import { createHighlighter } from 'shiki';

const theme = 'github-dark';
const langs = ['ts', 'tsx', 'js', 'json', 'sh', 'bash', 'xml', 'svelte', 'html'];

const highlighter = await createHighlighter({ themes: [theme], langs });

/** @type {import('mdsvex').MdsvexOptions} */
const mdsvexOptions = {
  extensions: ['.svx', '.md'],
  highlight: {
    highlighter: async (code, lang = 'text') => {
      const safeLang = langs.includes(lang) ? lang : 'text';
      const html = escapeSvelte(highlighter.codeToHtml(code, { lang: safeLang, theme }));
      return `{@html \`${html}\`}`;
    },
  },
};

// BASE_PATH lets the same build run locally (=''), on a GitHub user page
// or custom domain (=''), or on a project page (e.g. '/pptx'). Set
// it in CI for GitHub Actions deploys.
const basePath = process.env.BASE_PATH ?? '';

/** @type {import('@sveltejs/kit').Config} */
const config = {
  extensions: ['.svelte', '.svx', '.md'],
  preprocess: [vitePreprocess(), mdsvex(mdsvexOptions)],
  kit: {
    adapter: adapter({ fallback: '404.html' }),
    prerender: { entries: ['*'] },
    paths: { base: basePath, relative: true },
    alias: {
      // @office-kit/pptx ships a single public entry plus a Node convenience subpath.
      '@office-kit/pptx': '../src/index.ts',
      '@office-kit/pptx/node': '../src/node.ts',
      // The preview renderer lives in a companion workspace package; alias to
      // its source so the playground hot-reloads without a build step — and
      // so CI can build the site without first building the package's dist.
      // Aliases match by prefix, so a subpath comes before its package.
      '@office-kit/pptx-preview/fonts.css': '../packages/preview/fonts.css',
      '@office-kit/pptx-preview': '../packages/preview/src/index.ts',
      // Same for the TSX DSL the REPL evaluates.
      '@office-kit/pptx-dsl/jsx-runtime': '../packages/dsl/src/jsx-runtime.ts',
      '@office-kit/pptx-dsl': '../packages/dsl/src/index.ts',
      '@office-kit/pptx-editor': '../packages/editor/src/index.ts',
    },
  },
  vitePlugin: {
    // The editor renders in a shadow root, which page stylesheets do not reach;
    // its components inject their styles there, as its package build does.
    dynamicCompileOptions: ({ filename }) =>
      filename.includes('/packages/editor/src/') ? { css: 'injected' } : undefined,
  },
};

export default config;
