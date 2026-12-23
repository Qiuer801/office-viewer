import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { parseDocx, parseLegacyDoc } from '../src/parsers/word';
import {
  createExcelWorkbook,
  ExcelWorkbook,
  SheetTooLargeError,
} from '../src/parsers/excel';
import { getLabels } from '../src/shared/labels';
import { buildOfficeDiffText } from '../src/diff/officeDiffText';

const root = path.resolve(__dirname, '..');
const sample = (name: string) => path.join(root, 'sample', name);

async function testWord(): Promise<void> {
  const bytes = fs.readFileSync(sample('demo.docx'));
  const result = await parseDocx(bytes);

  assert.match(result.html, /<h1[^>]*>Office Viewer 示例文档<\/h1>/);
  assert.match(result.html, /<table>/);
  assert.match(result.html, /data:image\/png;base64,/);
  assert.match(result.html, /href="https:\/\/example\.com\/office-viewer"/);
  assert.match(result.html, /<strong>标题、正文<\/strong>/);
  assert.match(result.html, /<em>加粗、斜体、下划线<\/em>/);
  assert.deepEqual(result.notices, []);

  // word-extractor can also read .docx; this validates our legacy fallback's
  // paragraph rendering path even without a binary .doc fixture.
  const legacy = await parseLegacyDoc(bytes, 'legacy-notice');
  assert.ok(legacy.html.includes('Office Viewer 示例文档'));
  assert.ok(legacy.notices.includes('legacy-notice'));

  const binaryDoc = fs.readFileSync(path.join(root, 'test', 'fixtures', 'legacy-sample.doc'));
  const binaryResult = await parseLegacyDoc(binaryDoc, 'legacy-notice');
  assert.match(binaryResult.html, /Hello World/);
  assert.match(binaryResult.html, /<p>/);
  assert.deepEqual(binaryResult.notices, ['legacy-notice']);
  console.log('✓ Word parsing');
}

function testExcel(): void {
  const wb = createExcelWorkbook(fs.readFileSync(sample('demo.xlsx')), 'zh');
  assert.deepEqual(
    wb.sheets.map((sheet) => sheet.name),
    ['销售概览', '函数示例', '空表'],
  );
  assert.deepEqual(
    wb.sheets.map((sheet) => sheet.index),
    [0, 1, 3],
  );

  const overview = wb.getSheetData(0);
  assert.equal(overview.startRow, 0);
  assert.equal(overview.startCol, 0);
  assert.equal(overview.colCount, 7);
  assert.equal(overview.rowCount, 25);
  assert.ok(overview.merges.some((m) => m.r === 0 && m.c === 0 && m.cs === 7));
  assert.ok(overview.merges.some((m) => m.r === 20 && m.c === 0 && m.cs === 2));

  const row = (r: number) => overview.rows.find((item) => item.r === r)?.cells;
  assert.equal(row(0)?.[0]?.v, '2026 年第三季度销售概览');
  assert.equal(row(2)?.[0]?.v, '区域');
  assert.equal(row(3)?.[2]?.v, '128');
  assert.equal(row(3)?.[3]?.t, 'n');
  assert.equal(row(3)?.[4]?.f, 'C4*D4');
  assert.ok(row(3)?.[4]?.v);
  assert.equal(row(3)?.[5]?.t, 'd');
  assert.equal(row(3)?.[5]?.v, '2026-08-05');
  assert.equal(row(3)?.[6]?.t, 'b');
  assert.equal(Object.keys(row(18) ?? {}).length, 7);
  assert.equal(row(19), undefined); // blank rows are omitted from the payload
  assert.equal(row(20)?.[0]?.v, '合计');
  assert.equal(row(20)?.[2]?.f, 'SUM(C4:C19)');
  assert.equal(row(20)?.[4]?.f, 'SUM(E4:E19)');
  const siteRow = overview.rows.find((item) => item.cells[0]?.v === '公司官网');
  assert.ok(siteRow);
  assert.equal(siteRow?.cells[0]?.l, 'https://example.com/office-viewer');
  const longRow = overview.rows.find((item) => item.cells[0]?.v.startsWith('超长文本'));
  assert.ok(longRow);
  assert.ok((longRow?.cells[0]?.v.length ?? 0) > 30);

  const functions = wb.getSheetData(1);
  assert.ok(functions.merges.some((m) => m.r === 7 && m.c === 1 && m.rs === 2 && m.cs === 2));
  const functionRows = (r: number) => functions.rows.find((item) => item.r === r)?.cells;
  assert.equal(functionRows(3)?.[1]?.t, 'b');
  assert.equal(functionRows(3)?.[1]?.v, 'TRUE');
  assert.equal(functionRows(4)?.[1]?.t, 'e');
  assert.equal(functionRows(4)?.[1]?.v, '#DIV/0!');
  assert.equal(functionRows(5)?.[1]?.f, 'B2*2');
  assert.equal(functionRows(5)?.[1]?.v, '2,469.00');
  assert.equal(functionRows(6)?.[1]?.l, 'https://sheetjs.com/');
  assert.equal(functionRows(7)?.[1]?.v, '这个单元格跨越 B8:C9');

  const emptyMeta = wb.sheets.find((sheet) => sheet.name === '空表');
  assert.ok(emptyMeta?.empty);
  const empty = wb.getSheetData(3);
  assert.equal(empty.rowCount, 0);
  assert.equal(empty.colCount, 0);

  const wide = createExcelWorkbook(fs.readFileSync(sample('wide.xlsx')), 'zh');
  assert.equal(wide.sheets[0].colCount, 200);
  assert.equal(wide.sheets[0].totalColumnCount, 205);
  const wideData = wide.getSheetData(0);
  assert.equal(wideData.colCount, 200);
  assert.equal(wideData.colWidths.length, 200);
  assert.equal(wideData.totalColumnCount, 205);
  assert.ok(wideData.rows.every((item) => Object.keys(item.cells).every((key) => Number(key) < 200)));

  const legacy = createExcelWorkbook(fs.readFileSync(sample('legacy.xls')), 'zh');
  assert.equal(legacy.sheets[0].name, '旧版数据');
  assert.equal(legacy.getSheetData(0).rows[2]?.cells?.[2]?.v, '1200');

  const largeBytes = fs.readFileSync(sample('large.xlsx'));
  const large = createExcelWorkbook(largeBytes, 'zh');
  assert.equal(large.sheets[0].rowCount, 40001);
  assert.equal(large.sheets[0].colCount, 6);
  assert.throws(
    () => large.getSheetData(0),
    (error: unknown) => {
      assert.ok(error instanceof SheetTooLargeError);
      assert.equal(error.cellCount, 240006);
      const labels = getLabels('zh');
      const message = large.formatTooLargeMessage(error);
      assert.ok(message.includes('200,000'));
      assert.ok(message.includes('超限工作表'));
      assert.ok(labels.sheetTooLarge.includes('{count}'));
      return true;
    },
  );

  // Ensure an exported workbook object can be traversed without private access.
  assert.ok(wb instanceof ExcelWorkbook);
  console.log('✓ Excel parsing');
}

async function testDiffText(): Promise<void> {
  const labels = getLabels('zh');

  const docx = await buildOfficeDiffText(
    fs.readFileSync(sample('demo.docx')),
    'docx',
    'zh',
    labels,
  );
  assert.match(docx, /^# Office Viewer 示例文档$/m);
  assert.match(docx, /^- 支持 \.docx 的完整富文本内容转换。$/m);
  assert.match(docx, /^\| 模块 \| 负责人 \| 当前进度 \| 状态 \|$/m);
  assert.match(docx, /\[image sha1:[0-9a-f]{10}\]/);
  assert.match(docx, /https:\/\/example\.com\/office-viewer/);
  assert.doesNotMatch(docx, /base64/);

  const docxV2 = await buildOfficeDiffText(
    fs.readFileSync(sample('demo-v2.docx')),
    'docx',
    'zh',
    labels,
  );
  assert.match(docxV2, /^# Office Viewer 示例文档（v2 修订）$/m);
  assert.match(docxV2, /^本段为 v2 新增内容，用于验证 Git HEAD 与工作区之间的差异。$/m);
  assert.notEqual(docx, docxV2);

  const legacyDoc = await buildOfficeDiffText(
    fs.readFileSync(path.join(root, 'test', 'fixtures', 'legacy-sample.doc')),
    'doc',
    'zh',
    labels,
  );
  assert.match(legacyDoc, /^Hello World$/m);

  const xlsx = await buildOfficeDiffText(
    fs.readFileSync(sample('demo.xlsx')),
    'xlsx',
    'zh',
    labels,
  );
  assert.match(xlsx, /^## 工作表：销售概览$/m);
  assert.match(xlsx, /^E4 \| 51,072\.00 \[=\w+4\*\w+4\]$/m);
  assert.match(xlsx, /^## 工作表：隐藏数据（隐藏）$/m);
  assert.match(xlsx, /^## 工作表：空表\n（空工作表）$/m);
  assert.match(xlsx, /^A24 \| 公司官网 <https:\/\/example\.com\/office-viewer>$/m);
  assert.match(xlsx, /^A25 \| 超长文本示例/m);
  assert.match(xlsx, /^F4 \| 2026-08-05$/m);
  assert.match(xlsx, /^G4 \| FALSE$/m);

  const xlsxV2 = await buildOfficeDiffText(
    fs.readFileSync(sample('demo-v2.xlsx')),
    'xlsx',
    'zh',
    labels,
  );
  assert.match(xlsxV2, /^A1 \| 2026 年第三季度销售概览（v2 修订）$/m);
  assert.match(xlsxV2, /^A26 \| 新增记录：用于验证 Git Diff 功能$/m);

  const wide = await buildOfficeDiffText(
    fs.readFileSync(sample('wide.xlsx')),
    'xlsx',
    'zh',
    labels,
  );
  assert.match(wide, /（仅比较前 200 列，共 205 列）/);

  const large = await buildOfficeDiffText(
    fs.readFileSync(sample('large.xlsx')),
    'xlsx',
    'zh',
    labels,
  );
  assert.match(large, /未比较该工作表/);

  const xls = await buildOfficeDiffText(
    fs.readFileSync(sample('legacy.xls')),
    'xls',
    'zh',
    labels,
  );
  assert.match(xls, /^## 工作表：旧版数据$/m);
  assert.match(xls, /^C3 \| 1200$/m);

  const english = await buildOfficeDiffText(
    fs.readFileSync(sample('demo.xlsx')),
    'xlsx',
    'en',
    getLabels('en'),
  );
  assert.match(english, /^## Sheet: 销售概览$/m);
  assert.match(english, /^## Sheet: 隐藏数据 \(hidden\)$/m);
  console.log('✓ Office semantic diff text');
}

async function main(): Promise<void> {
  await testWord();
  testExcel();
  await testDiffText();
  console.log('All parser checks passed.');
}

void main();
