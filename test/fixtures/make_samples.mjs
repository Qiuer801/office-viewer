import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import * as XLSX from 'xlsx';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(__dirname, '..', '..');
const sampleDir = path.join(root, 'sample');
fs.mkdirSync(sampleDir, { recursive: true });

const n = (v, z) => ({ t: 'n', v, z });
const s = (v) => ({ t: 's', v });
const b = (v) => ({ t: 'b', v });
const d = (v, z = 'yyyy-mm-dd') => ({ t: 'd', v, z });
const f = (v, formula, z = '#,##0.00') => ({ t: 'n', v, f: formula, z });

function addHyperlink(sheet, address, target, tooltip) {
  const cell = sheet[address];
  if (cell) {
    cell.l = { Target: target, Tooltip: tooltip };
  }
}

function makeDemoWorkbook() {
  const wb = XLSX.utils.book_new();

  const overview = [
    [s('2026 年第三季度销售概览'), '', '', '', '', '', ''],
    ['', '', '', '', '', '', ''],
    [s('区域'), s('产品'), s('销量'), s('单价'), s('销售额'), s('统计日期'), s('达标')],
  ];

  const regions = ['华东', '华南', '华北', '西南'];
  const products = [
    ['Office 预览器', 128, 399],
    ['报表助手', 86, 299],
    ['协作空间', 54, 599],
    ['文档转换器', 73, 199],
  ];

  let row = 4;
  const firstDataRow = row;
  for (let i = 0; i < 16; i += 1) {
    const region = regions[i % regions.length];
    const [product, baseUnits, price] = products[(i + Math.floor(i / 4)) % products.length];
    const units = baseUnits + i * 3;
    const amount = units * price;
    overview.push([
      s(region),
      s(product),
      n(units, '#,##0'),
      n(price, '#,##0.00'),
      f(amount, `C${row}*D${row}`),
      d(new Date(2026, 7 + (i % 2), 5 + i)),
      b(i % 3 !== 0),
    ]);
    row += 1;
  }
  const lastDataRow = row - 1;
  overview.push(['', '', '', '', '', '', '']);
  overview.push([
    s('合计'),
    '',
    { t: 'n', v: 0, f: `SUM(C${firstDataRow}:C${lastDataRow})`, z: '#,##0' },
    '',
    { t: 'n', v: 0, f: `SUM(E${firstDataRow}:E${lastDataRow})`, z: '#,##0.00' },
    '',
    '',
  ]);
  const totalRowNumber = overview.length;
  overview[overview.length - 1][2].v = 0;
  overview[overview.length - 1][4].v = 0;

  // Compute cached formula values so the sample reflects what Excel would save.
  const sumUnits = [];
  const sumAmount = [];
  for (let i = 0; i < 16; i += 1) {
    const r = firstDataRow + i - 1;
    sumUnits.push(overview[r][2].v);
    sumAmount.push(overview[r][4].v);
  }
  overview[overview.length - 1][2].v = sumUnits.reduce((a, c) => a + c, 0);
  overview[overview.length - 1][4].v = sumAmount.reduce((a, c) => a + c, 0);

  overview.push(['', '', '', '', '', '', '']);
  overview.push([s('备注：数据为演示样例，销售额自动按销量 × 单价计算。'), '', '', '', '', '', '']);
  overview.push([s('公司官网'), '', '', '', '', '', '']);
  overview.push([s('超长文本示例：这是一段用于测试单元格宽度截断与悬停提示的较长说明，内容不应撑破表格。'), '', '', '', '', '', '']);

  const sheet = XLSX.utils.aoa_to_sheet(overview, { cellDates: true });
  sheet['!merges'] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 6 } },
    { s: { r: totalRowNumber - 1, c: 0 }, e: { r: totalRowNumber - 1, c: 1 } },
  ];
  sheet['!cols'] = [
    { wch: 10 },
    { wch: 16 },
    { wch: 9 },
    { wch: 12 },
    { wch: 15 },
    { wch: 13 },
    { wch: 8 },
  ];
  sheet['!rows'] = [];
  const siteRowNumber = overview.findIndex(
    (row) => row[0] && row[0].t === 's' && row[0].v === '公司官网',
  ) + 1;
  addHyperlink(
    sheet,
    `A${siteRowNumber}`,
    'https://example.com/office-viewer',
    'Office Viewer 示例主页',
  );
  XLSX.utils.book_append_sheet(wb, sheet, '销售概览');

  const functions = XLSX.utils.aoa_to_sheet(
    [
      [s('类型'), s('示例值'), s('说明'), s('更多')],
      [s('数字'), n(1234.5, '#,##0.00'), s('右对齐，保留格式'), ''],
      [s('日期'), d(new Date(2026, 8, 23)), s('日期格式'), ''],
      [s('布尔值'), b(true), s('居中显示'), ''],
      [s('错误值'), { t: 'e', v: 7 }, s('#DIV/0!'), ''],
      [s('公式'), f(2469, 'B2*2'), s('选中后在上方查看公式'), ''],
      [s('超链接'), s('SheetJS 官网'), s('点击可打开'), ''],
      [s('合并单元格'), s('这个单元格跨越 B8:C9'), '', ''],
    ],
    { cellDates: true },
  );
  functions['!merges'] = [{ s: { r: 7, c: 1 }, e: { r: 8, c: 2 } }];
  functions['!cols'] = [{ wch: 14 }, { wch: 22 }, { wch: 30 }, { wch: 16 }];
  addHyperlink(functions, 'B7', 'https://sheetjs.com/', 'SheetJS');
  XLSX.utils.book_append_sheet(wb, functions, '函数示例');

  const hidden = XLSX.utils.aoa_to_sheet([
    [s('隐藏工作表')],
    [s('这里的数据不应当出现在默认预览中。')],
  ]);
  XLSX.utils.book_append_sheet(wb, hidden, '隐藏数据');

  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([]), '空表');

  const veryHidden = XLSX.utils.aoa_to_sheet([
    [s('深度隐藏工作表')],
    [s('This sheet is very hidden.')],
  ]);
  XLSX.utils.book_append_sheet(wb, veryHidden, '深度隐藏');

  wb.Workbook = {
    Sheets: [
      { Hidden: 0 },
      { Hidden: 0 },
      { Hidden: 1 },
      { Hidden: 0 },
      { Hidden: 2 },
    ],
  };

  return wb;
}

function makeWideWorkbook() {
  const wb = XLSX.utils.book_new();
  const rows = [];
  const header = [];
  for (let c = 0; c < 205; c += 1) {
    header.push(s(`列 ${c + 1}`));
  }
  rows.push(header);
  for (let r = 1; r <= 5; r += 1) {
    const row = [];
    for (let c = 1; c <= 205; c += 1) {
      row.push(n(r * 100 + c));
    }
    rows.push(row);
  }
  const sheet = XLSX.utils.aoa_to_sheet(rows);
  sheet['!cols'] = Array.from({ length: 205 }, () => ({ wch: 12 }));
  XLSX.utils.book_append_sheet(wb, sheet, '宽表');
  return wb;
}

function makeLargeWorkbook() {
  const wb = XLSX.utils.book_new();
  const rows = [['A', 'B', 'C', 'D', 'E', 'F']];
  for (let r = 1; r <= 40000; r += 1) {
    rows.push([r, r * 2, r * 3, r * 4, r * 5, r * 6]);
  }
  const sheet = XLSX.utils.aoa_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, sheet, '超限工作表');
  return wb;
}

function makeTallWorkbook() {
  const wb = XLSX.utils.book_new();
  const rows = [
    [s('行号'), s('名称'), s('数值'), s('合并区域'), s('列 E'), s('列 F'), s('状态')],
  ];
  for (let i = 1; i <= 5000; i += 1) {
    if (i === 2500) {
      rows.push([
        s(`第 ${i + 1} 行`),
        s('合并区域起始行'),
        n(i * 10, '#,##0'),
        s('合并区域 D2501:F2502'),
        '',
        '',
        b(true),
      ]);
    } else if (i === 2501) {
      rows.push([s(`第 ${i + 1} 行`), s('被合并区域覆盖'), n(i * 10, '#,##0'), '', '', '', b(false)]);
    } else {
      rows.push([
        s(`第 ${i + 1} 行`),
        s(`数据 ${i + 1}`),
        n(i * 10, '#,##0'),
        '',
        '',
        '',
        b(i % 2 === 0),
      ]);
    }
  }
  const sheet = XLSX.utils.aoa_to_sheet(rows);
  sheet['!merges'] = [{ s: { r: 2500, c: 3 }, e: { r: 2501, c: 5 } }];
  sheet['!cols'] = [12, 22, 12, 26, 10, 10, 10].map((wch) => ({ wch }));
  XLSX.utils.book_append_sheet(wb, sheet, '长表');

  const offset = XLSX.utils.aoa_to_sheet(
    [
      [s('项目'), s('数量'), s('金额')],
      [s('需求分析'), n(12, '#,##0'), n(3600, '#,##0.00')],
      [s('界面设计'), n(8, '#,##0'), n(4800, '#,##0.00')],
      [s('功能开发'), n(26, '#,##0'), n(20800, '#,##0.00')],
    ],
    { origin: 'C5' },
  );
  offset['!cols'] = [null, null, { wch: 16 }, { wch: 10 }, { wch: 12 }];
  XLSX.utils.book_append_sheet(wb, offset, '偏移起点');
  return wb;
}

function write(wb, fileName, bookType) {
  const target = path.join(sampleDir, fileName);
  XLSX.writeFile(wb, target, { bookType, cellDates: true });
  console.log(`wrote ${target} (${fs.statSync(target).size} bytes)`);
}

write(makeDemoWorkbook(), 'demo.xlsx', 'xlsx');

// Second revision of the demo workbook for Git diff tests.
{
  const v2 = XLSX.read(fs.readFileSync(path.join(sampleDir, 'demo.xlsx')), {
    type: 'buffer',
    cellStyles: true,
    cellNF: true,
    cellText: true,
    cellDates: true,
  });
  const overview = v2.Sheets['销售概览'];
  overview.A1 = { t: 's', v: '2026 年第三季度销售概览（v2 修订）' };
  overview.A26 = { t: 's', v: '新增记录：用于验证 Git Diff 功能' };
  overview['!ref'] = 'A1:G26';
  const target = path.join(sampleDir, 'demo-v2.xlsx');
  XLSX.writeFile(v2, target, { cellStyles: true });
  console.log(`wrote ${target} (${fs.statSync(target).size} bytes)`);
}

write(makeWideWorkbook(), 'wide.xlsx', 'xlsx');
write(makeTallWorkbook(), 'tall.xlsx', 'xlsx');

const legacyWb = XLSX.utils.book_new();
const legacySheet = XLSX.utils.aoa_to_sheet([
  [s('旧版 Excel 工作簿 (.xls)')],
  [s('区域'), s('数量'), s('金额')],
  [s('华东'), n(12), n(1200)],
  [s('华南'), n(8), n(800)],
]);
XLSX.utils.book_append_sheet(legacyWb, legacySheet, '旧版数据');
write(legacyWb, 'legacy.xls', 'biff8');

if (process.argv.includes('--large')) {
  // Kept behind a flag: this file is intentionally over the preview cell cap.
  write(makeLargeWorkbook(), 'large.xlsx', 'xlsx');
}
