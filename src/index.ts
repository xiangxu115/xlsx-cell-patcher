import JSZip from 'jszip';

export interface CellSnapshot {
  ref: string;
  col: number;
  row: number;
  value: string;
  styleId: string | null;
  isFormula: boolean;
}

export interface DataValidationRule {
  sqrefs: string[];
  formula: string;
  allowedValues: string[] | null;
}

export interface SheetSummary {
  name: string;
  path: string;
  rowCount: number;
  cells: Map<string, CellSnapshot>;
  validations: DataValidationRule[];
  isProtected: boolean;
}

export interface WorkbookInspection {
  sheets: SheetSummary[];
  getSheet(name: string): SheetSummary | undefined;
  getDropdownForCell(sheetName: string, cellRef: string): string[] | null;
}

export interface CellEdit {
  sheetName: string;
  cellRef: string;
  value: string;
}

export interface PatchOptions {
  /** Reject values that violate an existing Excel list dropdown (empty string "" is always allowed for human review). */
  enforceDropdowns?: boolean;
  /** Prevent accidentally overwriting formula cells like =IF(...) or =COUNTIF(...). Default: true. */
  protectFormulas?: boolean;
}

export interface PatchResult {
  buffer: Uint8Array;
  appliedCount: number;
  skippedFormulaRefs: string[];
  sheetsModified: string[];
}

export function colToIndex(col: string): number {
  let n = 0;
  const upper = col.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    n = n * 26 + (upper.charCodeAt(i) - 64);
  }
  return n;
}

export function indexToCol(index: number): string {
  let n = index;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

export function parseCellRef(ref: string): { col: number; row: number; colLetters: string } {
  const m = /^([A-Za-z]+)(\d+)$/.exec(ref.trim());
  if (!m) throw new Error(`Invalid Excel cell reference: "${ref}"`);
  return { col: colToIndex(m[1]), row: Number(m[2]), colLetters: m[1].toUpperCase() };
}

/** Strip XML 1.0 illegal control characters and escape XML entities cleanly. */
export function escapeXmlText(text: string): string {
  // eslint-disable-next-line no-control-regex
  const clean = text.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, '');
  return clean
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

export function unescapeXmlText(text: string): string {
  return text
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec) => String.fromCodePoint(Number(dec)))
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&');
}

function getAttr(tag: string, name: string): string | null {
  const m = new RegExp(`\\b${name}="([^"]*)"`).exec(tag);
  return m ? unescapeXmlText(m[1]) : null;
}

function extractTextNodes(fragment: string): string {
  const parts: string[] = [];
  const re = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(fragment)) !== null) {
    parts.push(unescapeXmlText(m[1]));
  }
  return parts.join('');
}

function parseSharedStrings(xml: string | null): string[] {
  if (!xml) return [];
  const strings: string[] = [];
  const re = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml)) !== null) {
    strings.push(extractTextNodes(m[1]));
  }
  return strings;
}

function parseWorkbookSheets(workbookXml: string, relsXml: string): Array<{ name: string; path: string }> {
  const relMap = new Map<string, string>();
  const relRe = /<Relationship\b[^>]*>/g;
  let m: RegExpExecArray | null;
  while ((m = relRe.exec(relsXml)) !== null) {
    const id = getAttr(m[0], 'Id');
    const target = getAttr(m[0], 'Target');
    if (id && target) {
      const normalized = target.startsWith('/xl/')
        ? target.slice(1)
        : target.startsWith('xl/')
          ? target
          : `xl/${target.replace(/^\.?\//, '')}`;
      relMap.set(id, normalized);
    }
  }

  const sheets: Array<{ name: string; path: string }> = [];
  const sheetRe = /<sheet\b[^>]*>/g;
  while ((m = sheetRe.exec(workbookXml)) !== null) {
    const name = getAttr(m[0], 'name');
    const rId = getAttr(m[0], 'r:id');
    const path = rId ? relMap.get(rId) : null;
    if (name && path) sheets.push({ name, path });
  }
  return sheets;
}

function parseSheetCells(sheetXml: string, sharedStrings: string[]): { cells: Map<string, CellSnapshot>; rowCount: number } {
  const cells = new Map<string, CellSnapshot>();
  let rowCount = 0;

  // Match self-closing <c .../> OR paired <c ...>...</c>
  const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  let m: RegExpExecArray | null;
  while ((m = cellRe.exec(sheetXml)) !== null) {
    const attrs = m[1];
    const body = m[2] ?? '';
    const ref = getAttr(`<c ${attrs}>`, 'r');
    if (!ref) continue;
    const { col, row } = parseCellRef(ref);
    if (row > rowCount) rowCount = row;

    const type = getAttr(`<c ${attrs}>`, 't');
    const styleId = getAttr(`<c ${attrs}>`, 's');
    const isFormula = /<f\b/.test(body);

    let value = '';
    if (type === 's') {
      const vMatch = /<v>(\d+)<\/v>/.exec(body);
      if (vMatch) value = sharedStrings[Number(vMatch[1])] ?? '';
    } else if (type === 'inlineStr') {
      value = extractTextNodes(body);
    } else {
      const vMatch = /<v>([\s\S]*?)<\/v>/.exec(body);
      if (vMatch) value = unescapeXmlText(vMatch[1]);
    }

    cells.set(ref.toUpperCase(), {
      ref: ref.toUpperCase(),
      col,
      row,
      value,
      styleId,
      isFormula,
    });
  }
  return { cells, rowCount };
}

function cellInSqref(cellRef: string, sqref: string): boolean {
  const target = parseCellRef(cellRef);
  const parts = sqref.split(':');
  if (parts.length === 1) {
    const p = parseCellRef(parts[0]);
    return p.col === target.col && p.row === target.row;
  }
  if (parts.length === 2) {
    const a = parseCellRef(parts[0]);
    const b = parseCellRef(parts[1]);
    return (
      target.col >= Math.min(a.col, b.col) &&
      target.col <= Math.max(a.col, b.col) &&
      target.row >= Math.min(a.row, b.row) &&
      target.row <= Math.max(a.row, b.row)
    );
  }
  return false;
}

function parseRawValidations(sheetXml: string): Array<{ sqrefs: string[]; formula: string }> {
  const rules: Array<{ sqrefs: string[]; formula: string }> = [];

  // Standard OOXML <dataValidation type="list" sqref="D5:D34"><formula1>...</formula1></dataValidation>
  const stdRe = /<dataValidation\b([^>]*)>([\s\S]*?)<\/dataValidation>/g;
  let m: RegExpExecArray | null;
  while ((m = stdRe.exec(sheetXml)) !== null) {
    const attrs = `<dataValidation ${m[1]}>`;
    if (getAttr(attrs, 'type') !== 'list') continue;
    const sqrefRaw = getAttr(attrs, 'sqref') ?? '';
    const f1 = /<formula1>([\s\S]*?)<\/formula1>/.exec(m[2]);
    if (sqrefRaw && f1) {
      rules.push({
        sqrefs: sqrefRaw.trim().split(/\s+/).filter(Boolean),
        formula: unescapeXmlText(f1[1]).trim(),
      });
    }
  }

  // Excel 2010+ cross-sheet <x14:dataValidation type="list">...<x14:formula1><xm:f>...</xm:f></x14:formula1><xm:sqref>...</xm:sqref>
  const x14Re = /<x14:dataValidation\b([^>]*)>([\s\S]*?)<\/x14:dataValidation>/g;
  while ((m = x14Re.exec(sheetXml)) !== null) {
    const attrs = `<x14:dataValidation ${m[1]}>`;
    if (getAttr(attrs, 'type') !== 'list') continue;
    const f1 = /<xm:f>([\s\S]*?)<\/xm:f>/.exec(m[2]);
    const sq = /<xm:sqref>([\s\S]*?)<\/xm:sqref>/.exec(m[2]);
    if (f1 && sq) {
      rules.push({
        sqrefs: unescapeXmlText(sq[1]).trim().split(/\s+/).filter(Boolean),
        formula: unescapeXmlText(f1[1]).trim(),
      });
    }
  }

  return rules;
}

function parseDefinedNames(workbookXml: string): Map<string, string> {
  const names = new Map<string, string>();
  const re = /<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(workbookXml)) !== null) {
    const attrs = `<definedName ${m[1]}>`;
    const name = getAttr(attrs, 'name')?.trim();
    const formula = unescapeXmlText(m[2]).trim();
    if (name && formula && !name.startsWith('_xlnm.')) {
      names.set(name.toLowerCase(), formula);
    }
  }
  return names;
}

function resolveDropdownFormula(
  formula: string,
  currentSheetName: string,
  sheetMap: Map<string, SheetSummary>,
  definedNames: Map<string, string>,
  depth = 0,
): string[] | null {
  if (depth > 3) return null;
  const trimmed = formula.replace(/^=/, '').trim();

  // Case 1: Inline quoted list: "Yes,No,Partial,N/A"
  if (trimmed.startsWith('"') && trimmed.endsWith('"')) {
    return trimmed
      .slice(1, -1)
      .split(',')
      .map((s) => s.trim())
      .filter(Boolean);
  }

  // Case 2: Cell range reference, e.g. 'Dropdowns'!$A$2:$A$5 or $A$2:$A$5
  const refMatch = /^(?:(?:'([^']+)'|([^!']+))!)?\$?([A-Za-z]+)\$?(\d+)(?::\$?([A-Za-z]+)\$?(\d+))?$/.exec(trimmed);
  if (!refMatch) {
    // Case 3: Workbook <definedName> alias, e.g. AnswerChoices -> 'Dropdowns'!$A$2:$A$5
    const namedFormula = definedNames.get(trimmed.toLowerCase());
    if (namedFormula) {
      return resolveDropdownFormula(namedFormula, currentSheetName, sheetMap, definedNames, depth + 1);
    }
    return null;
  }

  const targetSheetName = refMatch[1] || refMatch[2] || currentSheetName;
  const targetSheet = sheetMap.get(targetSheetName);
  if (!targetSheet) return null;

  const c1 = colToIndex(refMatch[3]);
  const r1 = Number(refMatch[4]);
  const c2 = refMatch[5] ? colToIndex(refMatch[5]) : c1;
  const r2 = refMatch[6] ? Number(refMatch[6]) : r1;

  const values: string[] = [];
  for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
    for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
      const ref = `${indexToCol(c)}${r}`;
      const val = targetSheet.cells.get(ref)?.value?.trim();
      if (val) values.push(val);
    }
  }
  return values.length ? values : null;
}

export async function inspectWorkbook(buffer: Uint8Array | ArrayBuffer): Promise<WorkbookInspection> {
  const zip = await JSZip.loadAsync(buffer);
  const workbookXml = await zip.file('xl/workbook.xml')?.async('string');
  const relsXml = await zip.file('xl/_rels/workbook.xml.rels')?.async('string');
  if (!workbookXml || !relsXml) {
    throw new Error('Not a valid .xlsx workbook (missing xl/workbook.xml or relationships).');
  }

  const sharedStringsXml = (await zip.file('xl/sharedStrings.xml')?.async('string')) ?? null;
  const sharedStrings = parseSharedStrings(sharedStringsXml);
  const sheetRefs = parseWorkbookSheets(workbookXml, relsXml);
  const definedNames = parseDefinedNames(workbookXml);

  const rawValidationBySheet = new Map<string, Array<{ sqrefs: string[]; formula: string }>>();
  const sheets: SheetSummary[] = [];
  const sheetMap = new Map<string, SheetSummary>();

  for (const s of sheetRefs) {
    const sheetXml = await zip.file(s.path)?.async('string');
    if (!sheetXml) continue;
    const { cells, rowCount } = parseSheetCells(sheetXml, sharedStrings);
    rawValidationBySheet.set(s.name, parseRawValidations(sheetXml));
    const summary: SheetSummary = {
      name: s.name,
      path: s.path,
      rowCount,
      cells,
      validations: [],
      isProtected: /<sheetProtection\b/.test(sheetXml),
    };
    sheets.push(summary);
    sheetMap.set(s.name, summary);
  }

  // Second pass: resolve cross-sheet & defined-name dropdown references now that all sheets are loaded
  for (const sheet of sheets) {
    const raw = rawValidationBySheet.get(sheet.name) ?? [];
    sheet.validations = raw.map((rule) => ({
      sqrefs: rule.sqrefs,
      formula: rule.formula,
      allowedValues: resolveDropdownFormula(rule.formula, sheet.name, sheetMap, definedNames),
    }));
  }

  return {
    sheets,
    getSheet(name: string) {
      return sheetMap.get(name);
    },
    getDropdownForCell(sheetName: string, cellRef: string): string[] | null {
      const sheet = sheetMap.get(sheetName);
      if (!sheet) return null;
      for (const rule of sheet.validations) {
        if (rule.allowedValues && rule.sqrefs.some((sq) => cellInSqref(cellRef, sq))) {
          return rule.allowedValues;
        }
      }
      return null;
    },
  };
}

function buildInlineCellXml(ref: string, value: string, styleId: string | null): string {
  const sAttr = styleId !== null ? ` s="${styleId}"` : '';
  if (value === '') {
    return `<c r="${ref}"${sAttr}/>`;
  }
  return `<c r="${ref}"${sAttr} t="inlineStr"><is><t xml:space="preserve">${escapeXmlText(value)}</t></is></c>`;
}

/**
 * Surgically patches target cells inside a single worksheet XML string while preserving
 * all styles, merges, validations, conditional formatting, drawings, and untouched rows byte-for-byte.
 */
function patchWorksheetXml(
  sheetXml: string,
  editsByRow: Map<number, Array<{ ref: string; col: number; value: string }>>,
): string {
  const sheetDataMatch = /(<sheetData\b[^>]*>)([\s\S]*?)(<\/sheetData>)/.exec(sheetXml);
  if (!sheetDataMatch) throw new Error('Worksheet XML is missing <sheetData>.');

  const openTag = sheetDataMatch[1];
  const inner = sheetDataMatch[2];
  const closeTag = sheetDataMatch[3];

  // Parse existing <row ...>...</row> or <row .../> blocks preserving exact raw strings
  const rowTokenRe = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
  const rows: Array<{ rowNum: number; raw: string; attrs: string; body: string }> = [];
  let m: RegExpExecArray | null;
  while ((m = rowTokenRe.exec(inner)) !== null) {
    const attrs = m[1];
    const body = m[2] ?? '';
    const rAttr = getAttr(`<row ${attrs}>`, 'r');
    const rowNum = rAttr ? Number(rAttr) : rows.length + 1;
    rows.push({ rowNum, raw: m[0], attrs, body });
  }

  const rowMap = new Map<number, number>();
  rows.forEach((r, idx) => rowMap.set(r.rowNum, idx));

  for (const [rowNum, rowEdits] of editsByRow.entries()) {
    const existingIdx = rowMap.get(rowNum);
    if (existingIdx === undefined) {
      // Insert new row cleanly with sorted cells
      const sorted = [...rowEdits].sort((a, b) => a.col - b.col);
      const cellsXml = sorted.map((e) => buildInlineCellXml(e.ref, e.value, null)).join('');
      const newRaw = `<row r="${rowNum}">${cellsXml}</row>`;
      rows.push({ rowNum, raw: newRaw, attrs: ` r="${rowNum}"`, body: cellsXml });
      continue;
    }

    const rowObj = rows[existingIdx];
    const cellTokenRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    const cells: Array<{ col: number; ref: string; raw: string; styleId: string | null }> = [];
    let cm: RegExpExecArray | null;
    while ((cm = cellTokenRe.exec(rowObj.body)) !== null) {
      const cAttrs = cm[1];
      const ref = getAttr(`<c ${cAttrs}>`, 'r');
      if (!ref) continue;
      const { col } = parseCellRef(ref);
      const styleId = getAttr(`<c ${cAttrs}>`, 's');
      cells.push({ col, ref: ref.toUpperCase(), raw: cm[0], styleId });
    }

    const cellIdxByCol = new Map<number, number>();
    cells.forEach((c, idx) => cellIdxByCol.set(c.col, idx));

    for (const edit of rowEdits) {
      const existingCellIdx = cellIdxByCol.get(edit.col);
      if (existingCellIdx !== undefined) {
        const prev = cells[existingCellIdx];
        prev.raw = buildInlineCellXml(edit.ref, edit.value, prev.styleId);
      } else {
        cells.push({
          col: edit.col,
          ref: edit.ref,
          raw: buildInlineCellXml(edit.ref, edit.value, null),
          styleId: null,
        });
      }
    }

    // OOXML requires ascending column order inside <row>
    cells.sort((a, b) => a.col - b.col);
    rowObj.body = cells.map((c) => c.raw).join('');
    rowObj.raw = `<row${rowObj.attrs}>${rowObj.body}</row>`;
  }

  // OOXML requires ascending row order inside <sheetData>
  rows.sort((a, b) => a.rowNum - b.rowNum);
  const rebuiltSheetData = `${openTag}${rows.map((r) => r.raw).join('')}${closeTag}`;
  return sheetXml.slice(0, sheetDataMatch.index) + rebuiltSheetData + sheetXml.slice(sheetDataMatch.index + sheetDataMatch[0].length);
}

/** Ensures Excel recalculates dependent dashboard formulas (e.g., COUNTIF) when opening the patched file. */
function enableFullCalcOnLoad(workbookXml: string): string {
  if (/<calcPr\b[^>]*\bfullCalcOnLoad="/.test(workbookXml)) {
    return workbookXml.replace(/(<calcPr\b[^>]*\bfullCalcOnLoad=")[^"]*(")/, '$11$2');
  }
  if (/<calcPr\b[^>]*\/>/.test(workbookXml)) {
    return workbookXml.replace(/<calcPr\b([^>]*?)\/>/, '<calcPr$1 fullCalcOnLoad="1"/>');
  }
  if (/<\/workbook>/.test(workbookXml)) {
    return workbookXml.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
  }
  return workbookXml;
}

export async function patchWorkbookCells(
  buffer: Uint8Array | ArrayBuffer,
  edits: ReadonlyArray<CellEdit>,
  options: PatchOptions = {},
): Promise<PatchResult> {
  const enforceDropdowns = options.enforceDropdowns ?? true;
  const protectFormulas = options.protectFormulas ?? true;

  const inspection = await inspectWorkbook(buffer);
  const zip = await JSZip.loadAsync(buffer);

  const grouped = new Map<string, Map<number, Array<{ ref: string; col: number; value: string }>>>();
  const skippedFormulaRefs: string[] = [];
  let appliedCount = 0;

  for (const edit of edits) {
    const sheet = inspection.getSheet(edit.sheetName);
    if (!sheet) throw new Error(`Worksheet not found: "${edit.sheetName}"`);

    const parsed = parseCellRef(edit.cellRef);
    const normRef = `${parsed.colLetters}${parsed.row}`;
    const existing = sheet.cells.get(normRef);

    if (protectFormulas && existing?.isFormula) {
      skippedFormulaRefs.push(`${edit.sheetName}!${normRef}`);
      continue;
    }

    if (enforceDropdowns && edit.value !== '') {
      const allowed = inspection.getDropdownForCell(edit.sheetName, normRef);
      if (allowed && !allowed.includes(edit.value)) {
        throw new Error(
          `Value "${edit.value}" is not allowed in dropdown cell ${edit.sheetName}!${normRef}. Allowed: [${allowed.join(', ')}]`,
        );
      }
    }

    let rowMap = grouped.get(sheet.path);
    if (!rowMap) {
      rowMap = new Map();
      grouped.set(sheet.path, rowMap);
    }
    let rowEdits = rowMap.get(parsed.row);
    if (!rowEdits) {
      rowEdits = [];
      rowMap.set(parsed.row, rowEdits);
    }
    rowEdits.push({ ref: normRef, col: parsed.col, value: edit.value });
    appliedCount += 1;
  }

  const sheetsModified: string[] = [];
  for (const [sheetPath, editsByRow] of grouped.entries()) {
    const sheetXml = await zip.file(sheetPath)?.async('string');
    if (!sheetXml) throw new Error(`Missing worksheet XML in archive: ${sheetPath}`);
    const patched = patchWorksheetXml(sheetXml, editsByRow);
    zip.file(sheetPath, patched);
    sheetsModified.push(sheetPath);
  }

  if (appliedCount > 0) {
    const wbXml = await zip.file('xl/workbook.xml')?.async('string');
    if (wbXml) {
      zip.file('xl/workbook.xml', enableFullCalcOnLoad(wbXml));
    }
  }

  const outBuffer = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  return {
    buffer: outBuffer,
    appliedCount,
    skippedFormulaRefs,
    sheetsModified,
  };
}
