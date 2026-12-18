# xlsx-cell-patcher

[![npm version](https://img.shields.io/npm/v/xlsx-cell-patcher.svg)](https://www.npmjs.com/package/xlsx-cell-patcher)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](./LICENSE)

Patch specific cells inside an `.xlsx` workbook with `jszip` without re-serializing `styles.xml`, `sharedStrings.xml`, drawings, conditional formatting, dropdown validations, or sheet protection.

Runs in both Node.js and the browser with a single runtime dependency (`jszip`).

> **Try it live in the browser (no file uploads):** Extracted from [**SheetShield**](https://getsheetshield.com/?utm_source=github&utm_medium=readme&utm_campaign=xlsx-cell-patcher), a browser-local workbench for filling out enterprise Excel security questionnaires (CAIQ, SIG, custom vendor `.xlsx` sheets) from your own `.md`/`.txt`/`.pdf` policy docs while keeping every formula, dropdown, and style byte-for-byte intact.

## Why this exists

If you parse a complex enterprise `.xlsx` file (like a CSA CAIQ or SIG security questionnaire with thousands of merged cells, cross-sheet dropdowns, logos, and `COUNTIF` summary tabs) through a general-purpose spreadsheet library and write it back out, Microsoft Excel often throws a recovery popup or quietly drops validations and styling.

An `.xlsx` file is a ZIP archive of XML parts. When you only need to write text into specific cells, patching only the target `<c>` elements inside `xl/worksheets/sheet*.xml` leaves the rest of the archive untouched.

## What it does

- Replaces or inserts target `<c>` cells as ECMA-376 `inlineStr` while keeping each cell's original `s="..."` style index.
- Keeps `<row>` elements and `<c>` cells in strict ascending order so Excel does not reject the XML.
- Leaves `xl/styles.xml`, `xl/sharedStrings.xml`, merged cells, drawings, conditional formatting, and `<sheetProtection>` byte-for-byte untouched.
- Parses and enforces three Excel list dropdown types before writing: inline lists (`"Yes,No,Partial,N/A"`), direct cross-sheet ranges (`<dataValidation>` and Excel 2010+ `<x14:dataValidation>`), and workbook `<definedNames>` aliases.
- Protects formula cells (`<f>`) from accidental overwrites by default and sets `fullCalcOnLoad="1"` on `<calcPr>` so summary dashboards recalculate when Excel opens the file.

## Usage

```bash
npm install xlsx-cell-patcher
```

```ts
import { readFileSync, writeFileSync } from 'node:fs';
import { inspectWorkbook, patchWorkbookCells } from 'xlsx-cell-patcher';

const input = new Uint8Array(readFileSync('questionnaire.xlsx'));

// Inspect sheets, formulas, sheet protection, and allowed dropdown choices
const info = await inspectWorkbook(input);
console.log(info.getDropdownForCell('Questionnaire', 'D5'));
// -> ['Yes', 'No', 'Partial', 'N/A']

// Patch only target cells in place
const result = await patchWorkbookCells(
  input,
  [
    { sheetName: 'Questionnaire', cellRef: 'D5', value: 'Yes' },
    { sheetName: 'Questionnaire', cellRef: 'F5', value: 'FIDO2 hardware MFA enforced for all prod access.' },
  ],
  {
    enforceDropdowns: true,
    protectFormulas: true,
  },
);

writeFileSync('questionnaire-patched.xlsx', result.buffer);
console.log('Patched cells:', result.appliedCount);
console.log('Skipped formula cells:', result.skippedFormulaRefs);
```

## API

### `inspectWorkbook(buffer: Uint8Array | ArrayBuffer)`

Reads sheet names, cell values, style IDs, formula flags, `<sheetProtection>` status, and resolved list dropdowns across all sheets (including `<x14:dataValidations>` and workbook `<definedNames>`).

Returns a `WorkbookInspection` object with:
- `sheets`: array of `SheetSummary` objects
- `getSheet(name)`: lookup a worksheet by name
- `getDropdownForCell(sheetName, cellRef)`: returns `string[] | null` of allowed dropdown values for a cell

### `patchWorkbookCells(buffer, edits, options?)`

Applies an array of `{ sheetName, cellRef, value }` edits and returns `{ buffer, appliedCount, skippedFormulaRefs, sheetsModified }`.

Options:
- `enforceDropdowns` (default `true`): throws an error if a non-empty value is not in the cell's resolved dropdown list. Empty string `""` is always allowed so cells can be cleared.
- `protectFormulas` (default `true`): skips any target cell containing an `<f>` formula tag and reports it in `skippedFormulaRefs`.

## Running tests

```bash
npm install
npm test
```

The test suite generates multi-tab `.xlsx` workbooks in memory and verifies SHA-256 preservation on `styles.xml`, inline and cross-sheet dropdown enforcement, Excel 2010+ `<x14:dataValidations>`, workbook `<definedNames>` dropdowns, `<sheetProtection>` preservation, formula cell protection, `fullCalcOnLoad="1"`, and strict row/column XML ordering.

## Current limitations

- Standard unencrypted `.xlsx` files only. Password-to-open encrypted workbooks (OLE encrypted streams) and macro-enabled `.xlsm` workbooks are not supported yet.
- Dropdown resolution handles list validations (`type="list"`). Dynamic Excel formulas inside validation lists (such as `INDIRECT(...)` or `OFFSET(...)`) return `null` and fall back to free-text entry.

## Built for SheetShield

I extracted this patcher from [SheetShield](https://getsheetshield.com/?utm_source=readme&utm_medium=referral&utm_campaign=xlsx-cell-patcher), a browser-local workbench for filling out enterprise Excel security questionnaires from your own `.md`/`.txt`/`.pdf` policy docs without uploading files to a server. Try the interactive demo directly at [getsheetshield.com](https://getsheetshield.com/?utm_source=readme&utm_medium=referral&utm_campaign=xlsx-cell-patcher).

## License

MIT
