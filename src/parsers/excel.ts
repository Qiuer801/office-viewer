import * as XLSX from 'xlsx';
import { formatLabel, getLabels } from '../shared/labels';
import {
  CellData,
  CellKind,
  Labels,
  Locale,
  MergeData,
  RowData,
  SheetData,
  SheetMeta,
} from '../shared/types';

/** Hard ceiling on non-empty cells transferred to the webview per sheet. */
export const MAX_NON_EMPTY_CELLS = 200_000;
/** Columns beyond this limit are not rendered (keeps the virtual table usable). */
export const MAX_PREVIEW_COLUMNS = 200;

const MIN_COL_WIDTH = 56;
const MAX_COL_WIDTH = 420;
const DEFAULT_MIN_WIDTH = 64;
const WIDTH_PER_CHAR = 7.2;
const CELL_PADDING = 16;

interface SheetBounds {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
  cellCount: number;
}

interface ParsedSheet {
  meta: SheetMeta;
  bounds: SheetBounds | null;
}

/**
 * Wraps a parsed SheetJS workbook and serves compact, preview-ready sheet data
 * on demand. One instance lives per open editor session.
 */
export class ExcelWorkbook {
  readonly sheets: SheetMeta[];
  /** Every worksheet, including hidden ones. Used by Git diff. */
  readonly allSheets: SheetMeta[];

  private readonly sheetInfo = new Map<number, ParsedSheet>();

  constructor(
    private readonly workbook: XLSX.WorkBook,
    private readonly labels: Labels,
  ) {
    const parsed: ParsedSheet[] = [];

    workbook.SheetNames.forEach((name, index) => {
      const sheet = workbook.Sheets[name];
      if (!sheet) {
        return;
      }

      const bounds = computeBounds(sheet);
      const hidden = isHiddenSheet(workbook, index);
      const totalColumnCount = bounds ? bounds.endCol - bounds.startCol + 1 : 0;
      const colCount = Math.min(totalColumnCount, MAX_PREVIEW_COLUMNS);

      const meta: SheetMeta = {
        index,
        name,
        hidden,
        empty: !bounds,
        startRow: bounds?.startRow ?? 0,
        startCol: bounds?.startCol ?? 0,
        rowCount: bounds ? bounds.endRow - bounds.startRow + 1 : 0,
        colCount,
        totalColumnCount,
      };

      parsed.push({ meta, bounds });
    });

    this.allSheets = parsed.map((entry) => entry.meta);

    const visible = parsed.filter((entry) => !entry.meta.hidden);
    const shown = visible.length > 0 ? visible : parsed;
    this.sheets = shown.map((entry) => entry.meta);

    // Hidden sheets stay addressable for diffing, while the webview only ever
    // requests the indices listed in `sheets`.
    for (const entry of parsed) {
      this.sheetInfo.set(entry.meta.index, entry);
    }
  }

  getSheetData(index: number): SheetData {
    const info = this.sheetInfo.get(index);
    if (!info) {
      throw new Error(`Worksheet index ${index} is not available.`);
    }

    if (!info.bounds) {
      return {
        name: info.meta.name,
        startRow: 0,
        startCol: 0,
        rowCount: 0,
        colCount: 0,
        colWidths: [],
        rows: [],
        merges: [],
      };
    }

    const bounds = info.bounds;
    if (bounds.cellCount > MAX_NON_EMPTY_CELLS) {
      throw new SheetTooLargeError(info.meta.name, bounds.cellCount);
    }

    const sheet = this.workbook.Sheets[info.meta.name];
    if (!sheet) {
      throw new Error(`Worksheet “${info.meta.name}” is not available.`);
    }

    const startRow = bounds.startRow;
    const startCol = bounds.startCol;
    const rowCount = bounds.endRow - bounds.startRow + 1;
    const totalColumns = bounds.endCol - bounds.startCol + 1;
    const colCount = Math.min(totalColumns, MAX_PREVIEW_COLUMNS);
    const lastCol = startCol + colCount - 1;
    const lastRow = bounds.endRow;

    const rowsByIndex = new Map<number, Record<number, CellData>>();
    const charWidths = new Array<number>(colCount).fill(0);

    for (const key of Object.keys(sheet)) {
      if (key.startsWith('!')) {
        continue;
      }

      const cell = sheet[key] as XLSX.CellObject | undefined;
      if (!cell || !isMeaningfulCell(cell)) {
        continue;
      }

      const address = decodeAddress(key);
      if (!address) {
        continue;
      }
      if (
        address.r < startRow ||
        address.r > lastRow ||
        address.c < startCol ||
        address.c > lastCol
      ) {
        continue;
      }

      const r = address.r - startRow;
      const c = address.c - startCol;
      const data = toCellData(cell);

      let row = rowsByIndex.get(r);
      if (!row) {
        row = {};
        rowsByIndex.set(r, row);
      }
      row[c] = data;

      const width = longestLineWidth(data.v);
      if (width > charWidths[c]) {
        charWidths[c] = width;
      }
    }

    const rows: RowData[] = Array.from(rowsByIndex.entries())
      .sort((a, b) => a[0] - b[0])
      .map(([r, cells]) => ({ r, cells }));

    const merges = collectMerges(
      sheet['!merges'],
      startRow,
      startCol,
      rowCount,
      colCount,
    );

    const colWidths = computeColumnWidths(sheet['!cols'], startCol, colCount, charWidths);

    const data: SheetData = {
      name: info.meta.name,
      startRow,
      startCol,
      rowCount,
      colCount,
      colWidths,
      rows,
      merges,
    };

    if (totalColumns > colCount) {
      data.totalColumnCount = totalColumns;
    }

    return data;
  }

  formatTooLargeMessage(error: SheetTooLargeError): string {
    return formatLabel(this.labels.sheetTooLarge, {
      sheet: error.sheetName,
      count: error.cellCount.toLocaleString(),
      limit: MAX_NON_EMPTY_CELLS.toLocaleString(),
    });
  }
}

export class SheetTooLargeError extends Error {
  constructor(
    readonly sheetName: string,
    readonly cellCount: number,
  ) {
    super(`Sheet “${sheetName}” has ${cellCount} non-empty cells.`);
    this.name = 'SheetTooLargeError';
  }
}

export function readWorkbook(data: Uint8Array): XLSX.WorkBook {
  return XLSX.read(Buffer.from(data), {
    type: 'buffer',
    cellDates: true,
    cellNF: true,
    cellText: true,
    cellStyles: true,
    dense: false,
  });
}

export function createExcelWorkbook(
  data: Uint8Array,
  locale: Locale,
): ExcelWorkbook {
  const workbook = readWorkbook(data);
  return new ExcelWorkbook(workbook, getLabels(locale));
}

function isHiddenSheet(workbook: XLSX.WorkBook, index: number): boolean {
  const state = workbook.Workbook?.Sheets?.[index];
  return state?.Hidden === 1 || state?.Hidden === 2;
}

function isMeaningfulCell(cell: XLSX.CellObject): boolean {
  if (cell.f) {
    return true;
  }
  if (cell.v === undefined || cell.v === null) {
    return false;
  }
  if (cell.t === 'z') {
    return false;
  }
  if (cell.t === 's' && cell.v === '') {
    return false;
  }
  return true;
}

function decodeAddress(key: string): XLSX.CellAddress | undefined {
  try {
    const address = XLSX.utils.decode_cell(key);
    if (address.r < 0 || address.c < 0) {
      return undefined;
    }
    return address;
  } catch {
    return undefined;
  }
}

function computeBounds(sheet: XLSX.WorkSheet): SheetBounds | null {
  let startRow = Infinity;
  let startCol = Infinity;
  let endRow = -1;
  let endCol = -1;
  let cellCount = 0;

  for (const key of Object.keys(sheet)) {
    if (key.startsWith('!')) {
      continue;
    }
    const cell = sheet[key] as XLSX.CellObject | undefined;
    if (!cell || !isMeaningfulCell(cell)) {
      continue;
    }
    const address = decodeAddress(key);
    if (!address) {
      continue;
    }
    startRow = Math.min(startRow, address.r);
    startCol = Math.min(startCol, address.c);
    endRow = Math.max(endRow, address.r);
    endCol = Math.max(endCol, address.c);
    cellCount += 1;
  }

  if (cellCount === 0) {
    return null;
  }

  // Include merged areas that start inside the populated range so that row and
  // column spans render faithfully, even when the merged area extends into
  // otherwise empty cells. Leading/trailing empty regions stay trimmed.
  for (const merge of sheet['!merges'] ?? []) {
    if (
      merge.s.r >= startRow &&
      merge.s.c >= startCol &&
      merge.s.r <= endRow &&
      merge.s.c <= endCol
    ) {
      endRow = Math.max(endRow, merge.e.r);
      endCol = Math.max(endCol, merge.e.c);
    }
  }

  return { startRow, startCol, endRow, endCol, cellCount };
}

function toCellData(cell: XLSX.CellObject): CellData {
  const t = normalizeType(cell.t);
  const value = formatCellValue(cell, t);
  const data: CellData = { v: value, t };

  if (cell.f) {
    data.f = String(cell.f);
  }

  const target = cell.l?.Target;
  if (typeof target === 'string' && isSafeExternalLink(target)) {
    data.l = target;
  }

  return data;
}

function normalizeType(type: string | undefined): CellKind {
  switch (type) {
    case 'n':
    case 's':
    case 'b':
    case 'd':
    case 'e':
      return type;
    default:
      return 'z';
  }
}

function formatCellValue(cell: XLSX.CellObject, type: CellKind): string {
  if (cell.w !== undefined) {
    return String(cell.w);
  }

  if (type === 'b') {
    return cell.v ? 'TRUE' : 'FALSE';
  }
  if (type === 'e') {
    return cell.v === undefined ? '#ERROR!' : String(cell.v);
  }
  if (type === 'd') {
    return formatDate(cell.v);
  }
  if (cell.v === undefined || cell.v === null) {
    return '';
  }
  if (type === 's') {
    return String(cell.v);
  }
  return String(cell.v);
}

function formatDate(value: unknown): string {
  if (!(value instanceof Date) || Number.isNaN(value.getTime())) {
    return value === undefined ? '' : String(value);
  }

  const pad = (n: number) => String(n).padStart(2, '0');
  const date = `${value.getFullYear()}-${pad(value.getMonth() + 1)}-${pad(value.getDate())}`;
  const hasTime =
    value.getHours() !== 0 ||
    value.getMinutes() !== 0 ||
    value.getSeconds() !== 0 ||
    value.getMilliseconds() !== 0;

  return hasTime
    ? `${date} ${pad(value.getHours())}:${pad(value.getMinutes())}:${pad(value.getSeconds())}`
    : date;
}

export function isSafeExternalLink(target: string): boolean {
  try {
    const url = new URL(target);
    return url.protocol === 'http:' || url.protocol === 'https:' || url.protocol === 'mailto:';
  } catch {
    return false;
  }
}

/** Approximate display width in "characters", counting CJK characters as two. */
function longestLineWidth(value: string): number {
  let longest = 0;
  for (const line of value.split(/\r?\n/)) {
    let width = 0;
    for (const char of line) {
      const code = char.codePointAt(0) ?? 0;
      width += code >= 0x2e80 ? 2 : 1;
    }
    if (width > longest) {
      longest = width;
    }
  }
  return Math.min(longest, 60);
}

function computeColumnWidths(
  colInfo: XLSX.ColInfo[] | undefined,
  startCol: number,
  colCount: number,
  charWidths: number[],
): number[] {
  const widths: number[] = [];

  for (let c = 0; c < colCount; c += 1) {
    const info = colInfo?.[startCol + c];
    let width: number | undefined;

    if (info) {
      if (typeof info.wpx === 'number' && info.wpx > 0) {
        width = info.wpx;
      } else if (typeof info.wch === 'number' && info.wch > 0) {
        width = info.wch * WIDTH_PER_CHAR + 5;
      } else if (typeof info.width === 'number' && info.width > 0) {
        width = info.width * WIDTH_PER_CHAR + 5;
      }
    }

    if (width === undefined) {
      width = Math.max(DEFAULT_MIN_WIDTH, charWidths[c] * WIDTH_PER_CHAR + CELL_PADDING);
    }

    widths.push(Math.round(Math.min(MAX_COL_WIDTH, Math.max(MIN_COL_WIDTH, width))));
  }

  return widths;
}

function collectMerges(
  merges: XLSX.Range[] | undefined,
  startRow: number,
  startCol: number,
  rowCount: number,
  colCount: number,
): MergeData[] {
  if (!merges || merges.length === 0) {
    return [];
  }

  const endRow = startRow + rowCount - 1;
  const endCol = startCol + colCount - 1;
  const result: MergeData[] = [];

  for (const merge of merges) {
    const top = Math.max(merge.s.r, startRow);
    const left = Math.max(merge.s.c, startCol);
    const bottom = Math.min(merge.e.r, endRow);
    const right = Math.min(merge.e.c, endCol);

    if (top > bottom || left > right) {
      continue;
    }

    const rs = bottom - top + 1;
    const cs = right - left + 1;
    if (rs <= 1 && cs <= 1) {
      continue;
    }

    result.push({
      r: top - startRow,
      c: left - startCol,
      rs,
      cs,
    });
  }

  return result;
}
