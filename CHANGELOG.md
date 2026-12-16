# Changelog

## 4.5.0

- Start the maintained `@inanagyuz/exceljs` fork from ExcelJS 4.4.0 and upstream changes through `5bed18b`. Change the package name in imports to migrate.
- Use fflate for document and streaming XLSX archives and native crypto for UUIDs. Remove archiver, unzipper, jszip and their transitive dependencies.
- Require Node.js 20 or later. Build the four browser bundles and source maps with esbuild. Keep `dist/es5` as a compatibility entry point without transpiling the source tree.
- Run lint, workbook tests, TypeScript checks and browser builds on Node.js 20 and 22.
