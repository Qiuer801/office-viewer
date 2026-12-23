import {
  createExcelWorkbook,
  ExcelWorkbook,
  MAX_NON_EMPTY_CELLS,
  SheetTooLargeError,
} from '../parsers/excel';
import { parseDocxForDiff, parseLegacyDoc } from '../parsers/word';
import { formatLabel } from '../shared/labels';
import { Labels, Locale, OfficeFormat, SheetData } from '../shared/types';
import { cellAddress } from './cellAddress';
import { wordHtmlToText } from './wordText';

/**
 * Converts an Office file into a stable, human-readable text representation
 * suitable for line and word diffing in VS Code's native diff editor.
 * An empty buffer represents a file that does not exist on that side and maps
 * to an empty document.
 */
export async function buildOfficeDiffText(
  buffer: Buffer,
  format: OfficeFormat,
  locale: Locale,
  labels: Labels,
): Promise<string> {
  if (buffer.length === 0) {
    return '';
  }

  if (format === 'docx') {
    return wordHtmlToText(await parseDocxForDiff(buffer));
  }

  if (format === 'doc') {
    const parsed = await parseLegacyDoc(buffer, labels.legacyDocNotice);
    return wordHtmlToText(parsed.html);
  }

  const workbook = createExcelWorkbook(buffer, locale);
  return excelWorkbookToDiffText(workbook, labels);
}

export function excelWorkbookToDiffText(workbook: ExcelWorkbook, labels: Labels): string {
  const lines: string[] = [];

  for (const meta of workbook.allSheets) {
    let header = formatLabel(labels.diffSheetHeader, { name: meta.name });
    if (meta.hidden) {
      header += labels.diffHiddenSheet;
    }
    lines.push(header);

    if (meta.empty) {
      lines.push(labels.diffEmptySheet);
      continue;
    }

    let sheet: SheetData;
    try {
      sheet = workbook.getSheetData(meta.index);
    } catch (error) {
      if (error instanceof SheetTooLargeError) {
        lines.push(
          formatLabel(labels.diffSheetTooLarge, {
            count: error.cellCount.toLocaleString(),
            limit: MAX_NON_EMPTY_CELLS.toLocaleString(),
          }),
        );
        continue;
      }
      throw error;
    }

    if (sheet.totalColumnCount && sheet.totalColumnCount > sheet.colCount) {
      lines.push(
        formatLabel(labels.diffTruncatedColumns, {
          shown: sheet.colCount,
          total: sheet.totalColumnCount,
        }),
      );
    }

    for (const row of sheet.rows) {
      const columns = Object.keys(row.cells)
        .map((key) => Number(key))
        .sort((a, b) => a - b);

      for (const column of columns) {
        const cell = row.cells[column];
        if (!cell) {
          continue;
        }
        const address = cellAddress(sheet.startRow + row.r, sheet.startCol + column);
        lines.push(`${address} | ${formatCellForDiff(cell)}`);
      }
    }
  }

  return lines.join('\n');
}

function formatCellForDiff(cell: { v: string; f?: string; l?: string }): string {
  const value = cell.v.replace(/\t/g, ' ').replace(/\r?\n/g, '\\n');
  let result = value;
  if (cell.f) {
    result += ` [=${cell.f.replace(/\r?\n/g, ' ').replace(/\t/g, ' ')}]`;
  }
  if (cell.l) {
    result += ` <${cell.l}>`;
  }
  return result;
}
