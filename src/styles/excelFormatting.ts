import type JSZip from 'jszip';
import { OfficeFormat } from '../shared/types';
import {
  applyColorTint,
  attr,
  child,
  childElements,
  descendants,
  EXCEL_THEME_COLOR_KEYS,
  loadZip,
  localName,
  normalizeFontName,
  normalizeHexColor,
  OFFICE_RELATIONSHIP_NS,
  OfficeTheme,
  parseXml,
  readOfficeTheme,
  readZipText,
  resolveZipTarget,
  SPREADSHEET_NS,
  themeTypeface,
} from './ooxml';

interface StyleTable {
  signatures: string[];
}

interface ColumnStyle {
  start: number;
  end: number;
  style: number;
}

const STYLE_NS = SPREADSHEET_NS;

/** Cell-level formatting facts needed for comparison (not for rendering). */
export async function readExcelFormatting(
  buffer: Buffer,
  format: OfficeFormat,
): Promise<ExcelFormattingWorkbook | undefined> {
  if (format !== 'xlsx' && format !== 'xlsm') {
    return undefined;
  }

  const zip = await loadZip(buffer);
  const theme = await readOfficeTheme(zip, 'xl/theme/theme1.xml');
  const stylesXml = await readZipText(zip, 'xl/styles.xml');
  const styleTable = stylesXml
    ? parseStyles(stylesXml, theme)
    : defaultStyleTable(theme);
  const sheetPaths = await readSheetPaths(zip);
  if (!sheetPaths) {
    return undefined;
  }
  return new ExcelFormattingWorkbook(zip, styleTable, sheetPaths);
}

export class ExcelFormattingWorkbook {
  private readonly sheetCache = new Map<
    string,
    Promise<ExcelSheetFormat | undefined>
  >();

  constructor(
    private readonly zip: JSZip,
    private readonly styles: StyleTable,
    private readonly sheetPaths: Map<string, string>,
  ) {}

  async sheet(name: string): Promise<ExcelSheetFormat | undefined> {
    let pending = this.sheetCache.get(name);
    if (!pending) {
      pending = this.readSheet(name);
      this.sheetCache.set(name, pending);
    }
    return pending;
  }

  private async readSheet(name: string): Promise<ExcelSheetFormat | undefined> {
    const zipPath = this.sheetPaths.get(name);
    if (!zipPath) {
      return undefined;
    }
    const xml = await readZipText(this.zip, zipPath);
    if (!xml) {
      return undefined;
    }

    const root = parseXml(xml).documentElement;
    if (!root) {
      return undefined;
    }

    const columnStyles: ColumnStyle[] = [];
    const columns = descendants(root, STYLE_NS, 'cols')[0];
    if (columns) {
      for (const column of childElements(columns)) {
        if (localName(column) !== 'col') {
          continue;
        }
        const styleText = attr(column, 'style');
        if (styleText === undefined) {
          continue;
        }
        const style = Number(styleText);
        const start = Number(attr(column, 'min'));
        const end = Number(attr(column, 'max'));
        if (
          Number.isInteger(style) &&
          Number.isInteger(start) &&
          Number.isInteger(end) &&
          start >= 1 &&
          end >= start
        ) {
          columnStyles.push({ start: start - 1, end: end - 1, style });
        }
      }
    }

    const cellStyles = new Map<string, number>();
    const rowStyles = new Map<number, number>();
    const rowElements = descendants(root, STYLE_NS, 'row');
    let fallbackRow = 0;
    for (const row of rowElements) {
      const rowText = attr(row, 'r');
      const rowIndex = rowText !== undefined ? Number(rowText) - 1 : fallbackRow;
      fallbackRow = rowIndex + 1;
      if (!Number.isInteger(rowIndex) || rowIndex < 0) {
        continue;
      }
      const rowStyleText = attr(row, 's');
      const customFormat = attr(row, 'customFormat');
      if (
        rowStyleText !== undefined &&
        customFormat !== '0' &&
        customFormat !== 'false'
      ) {
        const rowStyle = Number(rowStyleText);
        if (Number.isInteger(rowStyle)) {
          rowStyles.set(rowIndex, rowStyle);
        }
      }

      for (const cellElement of childElements(row)) {
        if (localName(cellElement) !== 'c') {
          continue;
        }
        const styleText = attr(cellElement, 's');
        const ref = attr(cellElement, 'r');
        if (styleText === undefined || !ref) {
          continue;
        }
        const address = decodeCellRef(ref);
        const style = Number(styleText);
        if (address && Number.isInteger(style)) {
          cellStyles.set(`${address.r}:${address.c}`, style);
        }
      }
    }

    return new ExcelSheetFormat(
      this.styles.signatures,
      cellStyles,
      rowStyles,
      columnStyles,
    );
  }
}

export class ExcelSheetFormat {
  constructor(
    private readonly styleSignatures: string[],
    private readonly cellStyles: Map<string, number>,
    private readonly rowStyles: Map<number, number>,
    private readonly columnStyles: ColumnStyle[],
  ) {}

  explicitCells(): Array<{ r: number; c: number }> {
    const result: Array<{ r: number; c: number }> = [];
    for (const key of this.cellStyles.keys()) {
      const [r, c] = key.split(':').map(Number);
      if (Number.isInteger(r) && Number.isInteger(c)) {
        result.push({ r, c });
      }
    }
    return result;
  }

  styleAt(row: number, column: number): string {
    const cellStyle = this.cellStyles.get(`${row}:${column}`);
    if (cellStyle !== undefined) {
      return this.styleName(cellStyle);
    }

    const rowStyle = this.rowStyles.get(row);
    if (rowStyle !== undefined) {
      return this.styleName(rowStyle);
    }

    for (const range of this.columnStyles) {
      if (column >= range.start && column <= range.end) {
        return this.styleName(range.style);
      }
    }

    return this.styleName(0);
  }

  private styleName(index: number): string {
    return this.styleSignatures[index] ?? this.styleSignatures[0] ?? '';
  }
}

function parseStyles(xml: string, theme: OfficeTheme | undefined): StyleTable {
  const root = parseXml(xml).documentElement;
  if (!root) {
    return defaultStyleTable(theme);
  }

  const fontsEl = descendants(root, STYLE_NS, 'fonts')[0];
  const fonts = fontsEl
    ? childElements(fontsEl)
        .filter((element) => localName(element) === 'font')
        .map((font) => fontSignature(font, theme))
    : [];

  const fillsEl = descendants(root, STYLE_NS, 'fills')[0];
  const fills = fillsEl
    ? childElements(fillsEl)
        .filter((element) => localName(element) === 'fill')
        .map((fill) => fillSignature(fill, theme))
    : [];

  const xfsEl = descendants(root, STYLE_NS, 'cellXfs')[0];
  const xfs = xfsEl
    ? childElements(xfsEl).filter((element) => localName(element) === 'xf')
    : [];

  if (xfs.length === 0) {
    return defaultStyleTable(theme, fonts[0], fills[0]);
  }

  const signatures = xfs.map((xf) => {
    const fontId = Number(attr(xf, 'fontId') ?? '0');
    const fillId = Number(attr(xf, 'fillId') ?? '0');
    const font = fonts[fontId] ?? fonts[0] ?? fontSignature(undefined, theme);
    const fill = fills[fillId] ?? fills[0] ?? 'none';
    return `font:${font};fill:${fill}`;
  });
  return { signatures };
}

function defaultStyleTable(
  theme: OfficeTheme | undefined,
  font?: string,
  fill?: string,
): StyleTable {
  return {
    signatures: [
      `font:${font ?? fontSignature(undefined, theme)};fill:${fill ?? 'none'}`,
    ],
  };
}

function fontSignature(
  element: Element | undefined,
  theme: OfficeTheme | undefined,
): string {
  const nameElement = element ? child(element, STYLE_NS, 'name') : undefined;
  const schemeElement = element ? child(element, STYLE_NS, 'scheme') : undefined;
  let name = normalizeFontName(nameElement ? attr(nameElement, 'val') : undefined);
  const scheme = schemeElement ? attr(schemeElement, 'val') : undefined;
  if (scheme === 'major' || scheme === 'minor') {
    name =
      themeTypeface(theme, scheme, 'latin') ??
      themeTypeface(theme, scheme, 'eastAsia') ??
      name;
  }
  if (!name) {
    name = themeTypeface(theme, 'minor', 'latin');
  }

  const sizeElement = element ? child(element, STYLE_NS, 'sz') : undefined;
  const sizeText = sizeElement ? attr(sizeElement, 'val') : undefined;
  const size = normalizeNumberText(sizeText ?? '11');
  const bold = flag(element, 'b');
  const italic = flag(element, 'i');
  const underline = underlineValue(element);
  const strike = flag(element, 'strike');
  const colorElement = element ? child(element, STYLE_NS, 'color') : undefined;
  const color = resolveSpreadsheetColor(colorElement, theme, '000000');

  return [
    name ?? '',
    size,
    bold ? 'b' : '',
    italic ? 'i' : '',
    underline,
    strike ? 's' : '',
    color ?? '000000',
  ].join('|');
}

function fillSignature(
  element: Element | undefined,
  theme: OfficeTheme | undefined,
): string {
  if (!element) {
    return 'none';
  }
  const pattern = child(element, STYLE_NS, 'patternFill');
  if (pattern) {
    const patternType = attr(pattern, 'patternType') ?? 'none';
    if (patternType === 'none' || patternType === 'gray125') {
      return 'none';
    }
    const fg = resolveSpreadsheetColor(
      child(pattern, STYLE_NS, 'fgColor'),
      theme,
      undefined,
    );
    const bg = resolveSpreadsheetColor(
      child(pattern, STYLE_NS, 'bgColor'),
      theme,
      undefined,
    );
    if (patternType === 'solid') {
      return `solid:${fg ?? bg ?? 'none'}`;
    }
    return `pattern:${patternType}:${fg ?? ''}:${bg ?? ''}`;
  }

  const gradient = child(element, STYLE_NS, 'gradientFill');
  if (gradient) {
    const stops: string[] = [];
    for (const stop of descendants(gradient, STYLE_NS, 'stop')) {
      const position = attr(stop, 'position') ?? '';
      const color = resolveSpreadsheetColor(
        child(stop, STYLE_NS, 'color'),
        theme,
        '',
      );
      stops.push(`${position}=${color ?? ''}`);
    }
    const degree = attr(gradient, 'degree') ?? '';
    return `gradient:${degree}:${stops.join(',')}`;
  }

  return 'none';
}

function resolveSpreadsheetColor(
  colorElement: Element | undefined,
  theme: OfficeTheme | undefined,
  fallback: string | undefined,
): string | undefined {
  if (!colorElement) {
    return fallback;
  }

  const tintAttr = attr(colorElement, 'tint');
  const tint = tintAttr !== undefined ? Number(tintAttr) : 0;

  const themeIndexText = attr(colorElement, 'theme');
  if (themeIndexText !== undefined) {
    const themeIndex = Number(themeIndexText);
    if (Number.isInteger(themeIndex)) {
      const key = EXCEL_THEME_COLOR_KEYS[themeIndex];
      const base = key ? theme?.colors.get(key) : undefined;
      if (base) {
        return applyColorTint(base, Number.isFinite(tint) ? tint : 0);
      }
      return `theme:${themeIndex}:${tintAttr ?? '0'}`;
    }
  }

  const rgb = normalizeHexColor(attr(colorElement, 'rgb'));
  if (rgb) {
    return applyColorTint(rgb, Number.isFinite(tint) ? tint : 0);
  }

  const indexed = attr(colorElement, 'indexed');
  if (indexed !== undefined) {
    return `indexed:${indexed}`;
  }

  return fallback;
}

function flag(element: Element | undefined, name: string): boolean {
  if (!element) {
    return false;
  }
  const node = child(element, STYLE_NS, name);
  if (!node) {
    return false;
  }
  const value = attr(node, 'val');
  return value !== '0' && value !== 'false';
}

function underlineValue(element: Element | undefined): string {
  if (!element) {
    return '';
  }
  const underline = child(element, STYLE_NS, 'u');
  if (!underline) {
    return '';
  }
  const value = attr(underline, 'val') ?? 'single';
  return value === 'none' ? '' : value;
}

function normalizeNumberText(value: string): string {
  const number = Number(value);
  return Number.isFinite(number) ? String(number) : value.trim();
}

async function readSheetPaths(zip: JSZip): Promise<Map<string, string> | undefined> {
  const workbookXml = await readZipText(zip, 'xl/workbook.xml');
  if (!workbookXml) {
    return undefined;
  }

  const root = parseXml(workbookXml).documentElement;
  if (!root) {
    return undefined;
  }
  const sheetsEl = descendants(root, STYLE_NS, 'sheets')[0];
  if (!sheetsEl) {
    return undefined;
  }

  const relsXml = await readZipText(zip, 'xl/_rels/workbook.xml.rels');
  const targets = new Map<string, string>();
  if (relsXml) {
    const relsRoot = parseXml(relsXml).documentElement;
    if (relsRoot) {
      for (const rel of descendants(relsRoot, '*', 'Relationship')) {
        const id = attr(rel, 'Id');
        const target = attr(rel, 'Target');
        if (id && target) {
          targets.set(id, target);
        }
      }
    }
  }

  const paths = new Map<string, string>();
  let index = 0;
  for (const sheet of childElements(sheetsEl)) {
    if (localName(sheet) !== 'sheet') {
      continue;
    }
    const name = attr(sheet, 'name');
    if (!name) {
      index += 1;
      continue;
    }
    const relationId =
      attr(sheet, 'r:id') ??
      sheet.getAttributeNS(OFFICE_RELATIONSHIP_NS, 'id') ??
      undefined;
    const target = relationId ? targets.get(relationId) : undefined;
    const zipPath = target
      ? resolveZipTarget('xl', target)
      : `xl/worksheets/sheet${index + 1}.xml`;
    if (zip.file(zipPath)) {
      paths.set(name, zipPath);
    }
    index += 1;
  }

  return paths.size > 0 ? paths : undefined;
}

function decodeCellRef(reference: string): { r: number; c: number } | undefined {
  const match = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(reference.trim());
  if (!match) {
    return undefined;
  }
  let column = 0;
  for (const char of match[1].toUpperCase()) {
    column = column * 26 + char.charCodeAt(0) - 64;
  }
  const row = Number(match[2]) - 1;
  if (!Number.isInteger(row) || row < 0 || column < 1) {
    return undefined;
  }
  return { r: row, c: column - 1 };
}
