import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import test from 'node:test';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { inspectWorkbook, patchWorkbookCells } from '../dist/index.js';

function sha256(str) {
  return crypto.createHash('sha256').update(str, 'utf8').digest('hex');
}

async function buildEnterpriseFixture() {
  const wb = new ExcelJS.Workbook();

  const dash = wb.addWorksheet('Summary Dashboard');
  dash.getCell('A1').value = 'Security Questionnaire Completion';
  dash.mergeCells('A1:C1');
  dash.getCell('A4').value = 'Answered Yes';
  dash.getCell('B4').value = { formula: 'COUNTIF(Questionnaire!D5:D8,"Yes")', result: 0 };

  const q = wb.addWorksheet('Questionnaire');
  q.getCell('A1').value = 'Enterprise InfoSec Review';
  q.mergeCells('A1:G1');
  q.getRow(4).values = ['ID', 'Domain', 'Question', 'Answer', 'Risk Tier', 'Notes', 'Status'];

  const sampleQuestions = [
    ['IAM-01', 'IAM', 'Is phishing-resistant MFA enforced for production access?'],
    ['IAM-02', 'IAM', 'Do you support SAML 2.0 or OIDC SSO?'],
    ['CRY-01', 'Crypto', 'Is customer data encrypted at rest with AES-256?'],
    ['INC-01', 'IR', 'Do you notify customers within 72 hours of a breach?'],
  ];

  sampleQuestions.forEach(([id, domain, text], idx) => {
    const r = 5 + idx;
    q.getCell(`A${r}`).value = id;
    q.getCell(`B${r}`).value = domain;
    q.getCell(`C${r}`).value = text;
    q.getCell(`D${r}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFBE6' } };
    q.getCell(`D${r}`).dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['"Yes,No,Partial,N/A"'],
    };
    q.getCell(`E${r}`).dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['Dropdowns!$A$2:$A$5'],
    };
    q.getCell(`G${r}`).value = { formula: `IF(D${r}="","Pending","Answered")`, result: 'Pending' };
  });

  const dd = wb.addWorksheet('Dropdowns');
  dd.getCell('A1').value = 'Risk Tier';
  ['Low', 'Medium', 'High', 'Critical'].forEach((tier, i) => {
    dd.getCell(`A${2 + i}`).value = tier;
  });

  const arrBuf = await wb.xlsx.writeBuffer();
  return new Uint8Array(arrBuf);
}

test('1. Preserves styles.xml byte-for-byte, enforces inline & cross-sheet dropdowns, protects formulas, and sets fullCalcOnLoad', async () => {
  const original = await buildEnterpriseFixture();
  const origZip = await JSZip.loadAsync(original);
  const origStylesHash = sha256(await origZip.file('xl/styles.xml').async('string'));

  const inspected = await inspectWorkbook(original);
  assert.deepEqual(inspected.getDropdownForCell('Questionnaire', 'D5'), ['Yes', 'No', 'Partial', 'N/A']);
  assert.deepEqual(inspected.getDropdownForCell('Questionnaire', 'E5'), ['Low', 'Medium', 'High', 'Critical']);

  await assert.rejects(
    () => patchWorkbookCells(original, [{ sheetName: 'Questionnaire', cellRef: 'D5', value: 'Maybe' }]),
    /not allowed in dropdown cell/,
  );

  const patched = await patchWorkbookCells(original, [
    { sheetName: 'Questionnaire', cellRef: 'D5', value: 'Yes' },
    { sheetName: 'Questionnaire', cellRef: 'E5', value: 'Low' },
    { sheetName: 'Questionnaire', cellRef: 'F5', value: 'FIDO2 enforced <all> & "prod" \'envs\'.' },
    { sheetName: 'Questionnaire', cellRef: 'G5', value: 'Attempt to overwrite formula' },
  ]);

  assert.equal(patched.appliedCount, 3);
  assert.deepEqual(patched.skippedFormulaRefs, ['Questionnaire!G5']);

  const outZip = await JSZip.loadAsync(patched.buffer);
  assert.equal(sha256(await outZip.file('xl/styles.xml').async('string')), origStylesHash);
  const wbXml = await outZip.file('xl/workbook.xml').async('string');
  assert.match(wbXml, /fullCalcOnLoad="1"/);

  const verifyWb = new ExcelJS.Workbook();
  await verifyWb.xlsx.load(Buffer.from(patched.buffer));
  const ws = verifyWb.getWorksheet('Questionnaire');
  assert.equal(ws.getCell('D5').value, 'Yes');
  assert.equal(ws.getCell('E5').value, 'Low');
  assert.equal(ws.getCell('F5').value, 'FIDO2 enforced <all> & "prod" \'envs\'.');
  assert.equal(ws.getCell('D5').fill?.fgColor?.argb, 'FFFFFBE6');
  assert.equal(ws.getCell('G5').formula, 'IF(D5="","Pending","Answered")');
});

test('2. Parses, enforces, and preserves Excel 2010+ x14:dataValidations cross-sheet dropdowns', async () => {
  const base = await buildEnterpriseFixture();
  const zip = await JSZip.loadAsync(base);
  const sheet2 = await zip.file('xl/worksheets/sheet2.xml').async('string');
  const x14Block =
    '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
    '<x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
    '<x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Dropdowns!$A$2:$A$5</xm:f></x14:formula1><xm:sqref>F5:F8</xm:sqref></x14:dataValidation>' +
    '</x14:dataValidations></ext></extLst>';
  zip.file('xl/worksheets/sheet2.xml', sheet2.replace('</worksheet>', `${x14Block}</worksheet>`));
  const x14Wb = await zip.generateAsync({ type: 'uint8array' });

  const inspected = await inspectWorkbook(x14Wb);
  assert.deepEqual(inspected.getDropdownForCell('Questionnaire', 'F5'), ['Low', 'Medium', 'High', 'Critical']);

  await assert.rejects(
    () => patchWorkbookCells(x14Wb, [{ sheetName: 'Questionnaire', cellRef: 'F5', value: 'Invalid' }]),
    /not allowed in dropdown cell/,
  );

  const patched = await patchWorkbookCells(x14Wb, [{ sheetName: 'Questionnaire', cellRef: 'F5', value: 'High' }]);
  const outZip = await JSZip.loadAsync(patched.buffer);
  const outSheet2 = await outZip.file('xl/worksheets/sheet2.xml').async('string');
  assert.ok(outSheet2.includes(x14Block));
});

test('3. Resolves workbook <definedNames> dropdowns and preserves <sheetProtection> byte-for-byte', async () => {
  const base = await buildEnterpriseFixture();
  const zip = await JSZip.loadAsync(base);

  const wbXml = await zip.file('xl/workbook.xml').async('string');
  const definedNamesXml = '<definedNames><definedName name="RiskTierList">Dropdowns!$A$2:$A$5</definedName></definedNames>';
  zip.file('xl/workbook.xml', wbXml.replace('</sheets>', `</sheets>${definedNamesXml}`));

  const sheet2 = await zip.file('xl/worksheets/sheet2.xml').async('string');
  const protectionTag = '<sheetProtection sheet="1" objects="1" scenarios="1" password="ABCD"/>';
  zip.file(
    'xl/worksheets/sheet2.xml',
    sheet2
      .replace('<formula1>Dropdowns!$A$2:$A$5</formula1>', '<formula1>RiskTierList</formula1>')
      .replace('</sheetData>', `</sheetData>${protectionTag}`),
  );

  const namedWb = await zip.generateAsync({ type: 'uint8array' });
  const inspected = await inspectWorkbook(namedWb);
  assert.equal(inspected.getSheet('Questionnaire')?.isProtected, true);
  assert.deepEqual(inspected.getDropdownForCell('Questionnaire', 'E5'), ['Low', 'Medium', 'High', 'Critical']);

  await assert.rejects(
    () => patchWorkbookCells(namedWb, [{ sheetName: 'Questionnaire', cellRef: 'E5', value: 'Bogus' }]),
    /not allowed in dropdown cell/,
  );

  const patched = await patchWorkbookCells(namedWb, [{ sheetName: 'Questionnaire', cellRef: 'E5', value: 'Critical' }]);
  const outZip = await JSZip.loadAsync(patched.buffer);
  assert.ok((await outZip.file('xl/worksheets/sheet2.xml').async('string')).includes(protectionTag));
  assert.ok((await outZip.file('xl/workbook.xml').async('string')).includes(definedNamesXml));
});

test('4. Maintains ascending row and column order when inserting new cells and rows', async () => {
  const base = await buildEnterpriseFixture();
  const patched = await patchWorkbookCells(base, [
    { sheetName: 'Questionnaire', cellRef: 'F6', value: 'Inserted between E6 and G6' },
    { sheetName: 'Questionnaire', cellRef: 'D12', value: 'Yes' },
  ]);

  const outZip = await JSZip.loadAsync(patched.buffer);
  const sheet2 = await outZip.file('xl/worksheets/sheet2.xml').async('string');
  const row6Match = /<row\b[^>]*\br="6"[^>]*>([\s\S]*?)<\/row>/.exec(sheet2);
  assert.ok(row6Match, 'Row 6 should exist');
  const colsInRow6 = [...row6Match[1].matchAll(/<c\b[^>]*\br="([A-Z]+)6"/g)].map((m) => m[1]);
  assert.deepEqual(colsInRow6, ['A', 'B', 'C', 'D', 'F', 'G']);

  const rowNums = [...sheet2.matchAll(/<row\b[^>]*\br="(\d+)"/g)].map((m) => Number(m[1]));
  const sorted = [...rowNums].sort((a, b) => a - b);
  assert.deepEqual(rowNums, sorted, 'Rows inside <sheetData> must stay strictly ascending');
});
