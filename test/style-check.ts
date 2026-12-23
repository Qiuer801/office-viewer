import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { computeNativeDiff } from '../src/diff/nativeDiff';
import { getLabels } from '../src/shared/labels';

const root = path.resolve(__dirname, '..');
const fixture = (name: string) => path.join(root, 'test', 'fixtures', name);

async function testWordStyleDiff(): Promise<void> {
  const labels = getLabels('zh');
  const diff = await computeNativeDiff(
    fs.readFileSync(fixture('word-style-base.docx')),
    fs.readFileSync(fixture('word-style-changed.docx')),
    'docx',
    'zh',
    labels,
  );
  assert.equal(diff.original.kind, 'word');
  assert.equal(diff.modified.kind, 'word');
  assert.equal(diff.modified.total, 12);
  assert.deepEqual(
    diff.original.changes.map((change) => change.index),
    Array.from({ length: 12 }, (_, index) => index + 1),
  );
  assert.deepEqual(
    diff.modified.changes.map((change) => change.index),
    Array.from({ length: 12 }, (_, index) => index + 1),
  );
  assert.ok(diff.modified.changes.every((change) => change.kind === 'changed'));

  const same = await computeNativeDiff(
    fs.readFileSync(fixture('word-style-base.docx')),
    fs.readFileSync(fixture('word-style-base.docx')),
    'docx',
    'zh',
    labels,
  );
  assert.equal(same.modified.total, 0);

  const styled = await computeNativeDiff(
    fs.readFileSync(fixture('word-style-defs-base.docx')),
    fs.readFileSync(fixture('word-style-defs-changed.docx')),
    'docx',
    'zh',
    labels,
  );
  assert.equal(styled.modified.total, 3);
  assert.deepEqual(
    styled.modified.kind === 'word'
      ? styled.modified.changes.map((change) => change.index)
      : [],
    [1, 2, 3],
  );

  const themeColor = await computeNativeDiff(
    fs.readFileSync(fixture('word-theme-base.docx')),
    fs.readFileSync(fixture('word-theme-color-changed.docx')),
    'docx',
    'zh',
    labels,
  );
  assert.equal(themeColor.modified.total, 1);
  assert.deepEqual(
    themeColor.modified.kind === 'word'
      ? themeColor.modified.changes.map((change) => change.index)
      : [],
    [0],
  );

  const themeFont = await computeNativeDiff(
    fs.readFileSync(fixture('word-theme-base.docx')),
    fs.readFileSync(fixture('word-theme-font-changed.docx')),
    'docx',
    'zh',
    labels,
  );
  assert.equal(themeFont.modified.total, 1);
  assert.deepEqual(
    themeFont.modified.kind === 'word'
      ? themeFont.modified.changes.map((change) => change.index)
      : [],
    [1],
  );
  console.log('✓ Word formatting comparison');
}

async function testExcelStyleDiff(): Promise<void> {
  const labels = getLabels('zh');
  const diff = await computeNativeDiff(
    fs.readFileSync(fixture('excel-style-base.xlsx')),
    fs.readFileSync(fixture('excel-style-changed.xlsx')),
    'xlsx',
    'zh',
    labels,
  );
  assert.equal(diff.original.kind, 'excel');
  assert.equal(diff.modified.kind, 'excel');
  assert.equal(diff.modified.total, 9);
  const sheet = diff.modified.sheets.find((entry) => entry.name === '样式对比');
  assert.ok(sheet);
  assert.equal(sheet.status, 'changed');
  const expectedCells = [
    ...Array.from({ length: 8 }, (_, column) => `0:${column}`),
    '1:2',
  ];
  assert.deepEqual(
    sheet.cells.map((cell) => `${cell.r}:${cell.c}`).sort(),
    expectedCells.sort(),
  );

  const originalSheet = diff.original.sheets.find((entry) => entry.name === '样式对比');
  assert.ok(originalSheet);
  assert.deepEqual(
    originalSheet.cells.map((cell) => `${cell.r}:${cell.c}`).sort(),
    expectedCells.sort(),
  );

  const same = await computeNativeDiff(
    fs.readFileSync(fixture('excel-style-base.xlsx')),
    fs.readFileSync(fixture('excel-style-base.xlsx')),
    'xlsx',
    'zh',
    labels,
  );
  assert.equal(same.modified.total, 0);

  const inherited = await computeNativeDiff(
    fs.readFileSync(fixture('excel-style-rowcol-base.xlsx')),
    fs.readFileSync(fixture('excel-style-rowcol-changed.xlsx')),
    'xlsx',
    'zh',
    labels,
  );
  assert.equal(inherited.modified.total, 2);
  assert.equal(inherited.modified.kind, 'excel');
  const inheritedSheet = inherited.modified.sheets.find(
    (entry) => entry.name === 'RowColumnStyles',
  );
  assert.ok(inheritedSheet);
  assert.deepEqual(
    inheritedSheet.cells.map((cell) => `${cell.r}:${cell.c}`).sort(),
    ['0:0', '1:1'],
  );

  const theme = await computeNativeDiff(
    fs.readFileSync(fixture('excel-theme-base.xlsx')),
    fs.readFileSync(fixture('excel-theme-changed.xlsx')),
    'xlsx',
    'zh',
    labels,
  );
  assert.equal(theme.modified.total, 2);
  assert.equal(theme.modified.kind, 'excel');
  const themeSheet = theme.modified.sheets.find(
    (entry) => entry.name === 'ThemeColors',
  );
  assert.ok(themeSheet);
  assert.deepEqual(
    themeSheet.cells.map((cell) => `${cell.r}:${cell.c}`).sort(),
    ['0:0', '0:1'],
  );
  console.log('✓ Excel formatting comparison');
}

async function main(): Promise<void> {
  await testWordStyleDiff();
  await testExcelStyleDiff();
  console.log('All style checks passed.');
}

void main();
