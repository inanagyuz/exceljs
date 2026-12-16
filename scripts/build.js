const fs = require('fs/promises');
const path = require('path');
const {build} = require('esbuild');

async function bundle(bare, minify) {
  const name = `exceljs${bare ? '.bare' : ''}${minify ? '.min' : ''}`;
  await build({
    entryPoints: [bare ? 'lib/exceljs.bare.js' : 'lib/exceljs.browser.js'],
    outfile: `dist/${name}.js`,
    bundle: true,
    platform: 'browser',
    target: 'es2020',
    minify,
    sourcemap: true,
    format: 'iife',
    globalName: 'ExcelJS',
    banner: {js: '(function(root, factory) {\n' +
      '  if (typeof module === "object" && module.exports) module.exports = factory();\n' +
      '  else if (typeof define === "function" && define.amd) define([], factory);\n' +
      '  else root.ExcelJS = factory();\n' +
      '})(globalThis, function() {'},
    footer: {js: 'return ExcelJS; });'},
    define: {global: 'globalThis'},
    inject: [path.resolve('scripts/browser-globals.mjs')],
    alias: {
      crypto: './scripts/browser-crypto.js',
      stream: 'readable-stream',
      fs: './scripts/browser-fs.js',
    },
  });
}

async function main() {
  await fs.mkdir('dist/es5', {recursive: true});
  await fs.copyFile('LICENSE', 'dist/LICENSE');
  // Keep the old entry point working on supported Node versions.
  await fs.writeFile('dist/es5/index.js', "module.exports = require('../../excel');\n");
  await Promise.all([bundle(false, false), bundle(false, true), bundle(true, false), bundle(true, true)]);
}

main();
