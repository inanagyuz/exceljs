# Changelog

## 4.5.2

- Reject invalid and duplicate table names before adding a table (exceljs#2675) (exceljs#2843).
- Preserve line breaks in table column headers (exceljs#2134).
- Read table columns with nested formulas and keep absent table filters absent on save (exceljs#1240).
- Skip unsupported table filters and sort settings when reading workbooks (exceljs#2972).
- Preserve sheet-scoped defined names alongside identical names in other scopes (exceljs#1497) (exceljs#393).
- Write multiple print areas as one defined name per sheet and read all its ranges (exceljs#2590).
- Preserve formulas in numeric and date validations instead of coercing them to numbers or dates (exceljs#2191).
- Supply default data bar thresholds and color and link extended rules only when needed (exceljs#3015).
- Map CSV rows in header order when header parsing is enabled (exceljs#1695).
- Detach non-extensible cell styles before assigning a format or other style property (exceljs#1454).
- Update merged ranges and their master cells when inserting or duplicating rows above them (exceljs#2317).
- Preserve individual merged cell borders when copying a worksheet model (exceljs#1648).
- Load unresolved shared string references as empty cells (exceljs#2220).
- Read notes from the comments subdirectory and tolerate missing comment or VML parts (exceljs#2797).
- Write note drawings before background images in both worksheet writers (exceljs#2771).
- Accept HTML line breaks in Excel VML text boxes (exceljs#1958).
- Read Strict Open XML ISO dates and cached date formula results in both readers (exceljs#2695).
- Preserve URL fragments stored as worksheet hyperlink locations (exceljs#1084).
- Read date-formatted numbers and numeric formula results with cached styles even when styles follow the worksheet in the ZIP (exceljs#1430).
- Keep distinct rich text values separate in the streaming writer's shared strings (exceljs#2267).
- Expose row page breaks after the streaming reader finishes a worksheet (exceljs#2249).
- Support `addRows` and style inheritance from uncommitted rows in the streaming writer (exceljs#1277).
- Document when to start consuming a `PassThrough` used by the streaming writer (exceljs#2200).
- Use native Node.js streams and temporary directories for worksheet buffering. Remove `tmp` and keep `readable-stream` only for browser builds and tests.
- Write outline settings before page setup to prevent Excel repairs when fitting a sheet to a page (exceljs#1348).
- Skip missing or unsupported drawings when loading worksheet data (exceljs#2591).
- Convert fractional image coordinates to EMUs using column widths and row heights (exceljs#894).
- Allow either outline summary option to be set independently in TypeScript (exceljs#1351).
- Keep cell style assignments local after loading a workbook (exceljs#879).
- Read rows and append data to tables loaded from XLSX files (exceljs#1062, exceljs#2124, exceljs#2297).
- Clarify how to enable first and even page headers and footers (exceljs#1325).
- Preserve explicit `editAs: undefined` for images that move and resize with cells (exceljs#1455).
- TypeScript: `CellHyperlinkValue.text` may be a `CellRichTextValue`, as it is at runtime. Code that treats it as a plain string may need a type check (exceljs#1988).
- TypeScript: accept plain `{col, row}` anchors for image `tl`/`br` in `Worksheet.addImage` (exceljs#1747).
- TypeScript: add `Worksheet.dataValidations` and the `DataValidations` interface (exceljs#2818).
- TypeScript: add `Range.forEachAddress` (exceljs#1681).
- TypeScript: type streaming reader iterators as `AsyncIterableIterator`, so builds without the `es2018.asyncgenerator` lib work (exceljs#1361).

## 4.5.1

- Accept `ArrayBuffer` and typed array input created in another JavaScript realm (jsdom, iframes, workers) in `xlsx.load()`. 4.5.0 rejected it.
- Publish from GitHub Actions with npm trusted publishing when a `v*` tag is pushed.

## 4.5.0

- Start the maintained `@agyuz/exceljs` fork from ExcelJS 4.4.0 and upstream changes through `5bed18b`. Change the package name in imports to migrate.
- Use fflate for document and streaming XLSX archives and native crypto for UUIDs. Remove archiver, unzipper, jszip and their transitive dependencies.
- Require Node.js 20 or later. Build the four browser bundles and source maps with esbuild. Keep `dist/es5` as a compatibility entry point without transpiling the source tree.
- Run lint, workbook tests, TypeScript checks and browser builds on Node.js 20 and 22.
