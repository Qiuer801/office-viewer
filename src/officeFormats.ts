import * as path from 'path';
import * as vscode from 'vscode';
import { OfficeFormat } from './shared/types';

export const VIEW_TYPE = 'officeViewer.preview';

const WORD_FORMATS: readonly OfficeFormat[] = ['docx', 'doc'];
const EXCEL_FORMATS: readonly OfficeFormat[] = ['xlsx', 'xlsm', 'xlsb', 'xls'];

const EXTENSION_TO_FORMAT: Record<string, OfficeFormat> = {
  '.docx': 'docx',
  '.doc': 'doc',
  '.xlsx': 'xlsx',
  '.xlsm': 'xlsm',
  '.xlsb': 'xlsb',
  '.xls': 'xls',
};

export function getFormatForUri(uri: vscode.Uri): OfficeFormat | undefined {
  return EXTENSION_TO_FORMAT[path.extname(uri.fsPath).toLowerCase()];
}

export function isWordFormat(format: OfficeFormat): boolean {
  return WORD_FORMATS.includes(format);
}

export function isExcelFormat(format: OfficeFormat): boolean {
  return EXCEL_FORMATS.includes(format);
}
