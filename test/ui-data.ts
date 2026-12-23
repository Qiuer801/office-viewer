import fs from 'node:fs';
import { computeNativeDiff } from '../src/diff/nativeDiff';
import { createExcelWorkbook, SheetTooLargeError } from '../src/parsers/excel';
import { parseDocx, parseLegacyDoc } from '../src/parsers/word';
import { formatLabel, getLabels } from '../src/shared/labels';

export { SheetTooLargeError, formatLabel, getLabels };

export async function loadDocx(filePath: string) {
  return parseDocx(fs.readFileSync(filePath));
}

export async function loadLegacyDoc(filePath: string) {
  return parseLegacyDoc(fs.readFileSync(filePath), getLabels('zh').legacyDocNotice);
}

export function openExcel(filePath: string, locale: 'zh' | 'en' = 'zh') {
  return createExcelWorkbook(fs.readFileSync(filePath), locale);
}

export async function nativeDiff(
  originalPath: string,
  modifiedPath: string,
  format: 'docx' | 'doc' | 'xlsx' | 'xlsm' | 'xlsb' | 'xls',
  locale: 'zh' | 'en' = 'zh',
) {
  return computeNativeDiff(
    fs.readFileSync(originalPath),
    fs.readFileSync(modifiedPath),
    format,
    locale,
    getLabels(locale),
  );
}
