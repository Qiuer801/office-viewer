import { diffArrays } from 'diff';
import { NodeType, HTMLElement, parse } from 'node-html-parser';
import { createExcelWorkbook, ExcelWorkbook } from '../parsers/excel';
import { parseDocxForDiff, parseLegacyDoc } from '../parsers/word';
import {
  ExcelSheetFormat,
  readExcelFormatting,
} from '../styles/excelFormatting';
import {
  extractWordMarkerIds,
  prepareWordDiffFormatting,
  stripWordMarkers,
  WordDiffFormatting,
} from '../styles/wordFormatting';
import {
  DiffChangeKind,
  ExcelDiffPayload,
  ExcelDiffSheet,
  Labels,
  Locale,
  OfficeFormat,
  SheetData,
  SheetMeta,
  WordDiffPayload,
} from '../shared/types';
import { wordHtmlToText } from './wordText';

export interface NativeDiffResult {
  original: WordDiffPayload | ExcelDiffPayload;
  modified: WordDiffPayload | ExcelDiffPayload;
}

interface WordBlock {
  tag: string;
  signature: string;
}

interface SheetCell {
  r: number;
  c: number;
  cell: SheetData['rows'][number]['cells'][number];
  style?: string;
}

interface DiffSheetState {
  status: DiffChangeKind | 'unchanged';
  originalCells: Array<{ r: number; c: number; kind: DiffChangeKind }>;
  modifiedCells: Array<{ r: number; c: number; kind: DiffChangeKind }>;
}

/**
 * Computes presentation-level change data for a comparison of two Office
 * files. The result is sent to two custom editor previews that VS Code has
 * placed side by side for a diff.
 */
export async function computeNativeDiff(
  originalBytes: Buffer,
  modifiedBytes: Buffer,
  format: OfficeFormat,
  locale: Locale,
  labels: Labels,
): Promise<NativeDiffResult> {
  if (format === 'docx') {
    // Only attach formatting signatures when both sides can be annotated;
    // otherwise one side would look like every block changed.
    const [originalPrepared, modifiedPrepared] = await Promise.all([
      prepareWordDiffFormatting(originalBytes).catch(() => undefined),
      prepareWordDiffFormatting(modifiedBytes).catch(() => undefined),
    ]);
    const formatting =
      originalPrepared && modifiedPrepared ? { originalPrepared, modifiedPrepared } : undefined;
    const original = await wordBlocks(
      originalBytes,
      format,
      labels,
      formatting?.originalPrepared,
    );
    const modified = await wordBlocks(
      modifiedBytes,
      format,
      labels,
      formatting?.modifiedPrepared,
    );
    return diffWordBlocks(original.blocks, original.parent, modified.blocks, modified.parent);
  }
  if (format === 'doc') {
    const original = await wordBlocks(originalBytes, format, labels);
    const modified = await wordBlocks(modifiedBytes, format, labels);
    return diffWordBlocks(original.blocks, original.parent, modified.blocks, modified.parent);
  }

  return diffWorkbooks(originalBytes, modifiedBytes, format, locale);
}

async function wordBlocks(
  buffer: Buffer,
  format: 'docx' | 'doc',
  labels: Labels,
  preparedFormatting?: WordDiffFormatting,
): Promise<{ blocks: WordBlock[]; parent: 'content' | 'legacy' }> {
  let html: string;
  let parent: 'content' | 'legacy' = 'content';
  let root: HTMLElement;

  if (format === 'docx') {
    html = await parseDocxForDiff(preparedFormatting?.buffer ?? buffer);
    root = parse(html);
  } else {
    html = (await parseLegacyDoc(buffer, labels.legacyDocNotice)).html;
    root = parse(html);
    const legacyContainer = root.childNodes.find(
      (node): node is HTMLElement =>
        node.nodeType === NodeType.ELEMENT_NODE &&
        (node as HTMLElement).classList.contains('legacy-doc'),
    );
    if (legacyContainer) {
      parent = 'legacy';
      root = legacyContainer;
    }
  }

  const blocks: WordBlock[] = [];
  for (const node of root.childNodes) {
    if (node.nodeType !== NodeType.ELEMENT_NODE) {
      continue;
    }
    const element = node as HTMLElement;
    const rawHtml = element.outerHTML;
    const formatSignatures = preparedFormatting
      ? extractWordMarkerIds(rawHtml)
          .map((id) => preparedFormatting.signatures.get(id))
          .filter((signature): signature is string => Boolean(signature))
      : [];
    blocks.push({
      tag: element.tagName.toLowerCase(),
      signature:
        wordHtmlToText(preparedFormatting ? stripWordMarkers(rawHtml) : rawHtml) +
        (formatSignatures.length > 0
          ? `\n\u001fov-format:${formatSignatures.join('\u001e')}`
          : ''),
    });
  }

  return { blocks, parent };
}

function diffWordBlocks(
  originalBlocks: WordBlock[],
  originalParent: 'content' | 'legacy',
  modifiedBlocks: WordBlock[],
  modifiedParent: 'content' | 'legacy',
): NativeDiffResult {
  const parts = diffArrays(
    originalBlocks.map((block) => block.signature),
    modifiedBlocks.map((block) => block.signature),
  );

  const originalStatus = new Array<DiffChangeKind | 'unchanged'>(originalBlocks.length).fill(
    'unchanged',
  );
  const modifiedStatus = new Array<DiffChangeKind | 'unchanged'>(modifiedBlocks.length).fill(
    'unchanged',
  );

  let originalIndex = 0;
  let modifiedIndex = 0;

  for (let partIndex = 0; partIndex < parts.length; partIndex += 1) {
    const part = parts[partIndex];
    const count = part.value.length;

    if (!part.added && !part.removed) {
      originalIndex += count;
      modifiedIndex += count;
      continue;
    }

    if (part.removed) {
      const next = parts[partIndex + 1];
      if (next?.added) {
        const addedCount = next.value.length;
        let paired = 0;
        while (
          paired < count &&
          paired < addedCount &&
          originalBlocks[originalIndex + paired].tag ===
            modifiedBlocks[modifiedIndex + paired].tag
        ) {
          originalStatus[originalIndex + paired] = 'changed';
          modifiedStatus[modifiedIndex + paired] = 'changed';
          paired += 1;
        }
        for (let offset = paired; offset < count; offset += 1) {
          originalStatus[originalIndex + offset] = 'removed';
        }
        for (let offset = paired; offset < addedCount; offset += 1) {
          modifiedStatus[modifiedIndex + offset] = 'added';
        }
        originalIndex += count;
        modifiedIndex += addedCount;
        partIndex += 1;
      } else {
        for (let offset = 0; offset < count; offset += 1) {
          originalStatus[originalIndex + offset] = 'removed';
        }
        originalIndex += count;
      }
    } else {
      for (let offset = 0; offset < count; offset += 1) {
        modifiedStatus[modifiedIndex + offset] = 'added';
      }
      modifiedIndex += count;
    }
  }

  const originalChanges = originalStatus.flatMap((status, index) =>
    status === 'removed' || status === 'changed' ? [{ index, kind: status }] : [],
  );
  const modifiedChanges = modifiedStatus.flatMap((status, index) =>
    status === 'added' || status === 'changed' ? [{ index, kind: status }] : [],
  );

  const removedCount = originalStatus.filter((status) => status === 'removed').length;
  const addedCount = modifiedStatus.filter((status) => status === 'added').length;
  const changedCount = originalStatus.filter((status) => status === 'changed').length;
  const total = removedCount + addedCount + changedCount;

  const original: WordDiffPayload = {
    type: 'nativeDiff',
    kind: 'word',
    side: 'original',
    total,
    blockParent: originalParent,
    blockCount: originalBlocks.length,
    changes: originalChanges,
  };
  const modified: WordDiffPayload = {
    type: 'nativeDiff',
    kind: 'word',
    side: 'modified',
    total,
    blockParent: modifiedParent,
    blockCount: modifiedBlocks.length,
    changes: modifiedChanges,
  };

  return { original, modified };
}

async function diffWorkbooks(
  originalBytes: Buffer,
  modifiedBytes: Buffer,
  format: OfficeFormat,
  locale: Locale,
): Promise<NativeDiffResult> {
  const originalWorkbook = createExcelWorkbook(originalBytes, locale);
  const modifiedWorkbook = createExcelWorkbook(modifiedBytes, locale);
  const [originalFormatting, modifiedFormatting] = await Promise.all([
    readExcelFormatting(originalBytes, format).catch(() => undefined),
    readExcelFormatting(modifiedBytes, format).catch(() => undefined),
  ]);

  const originalMetas = new Map(originalWorkbook.allSheets.map((meta) => [meta.name, meta]));
  const modifiedMetas = new Map(modifiedWorkbook.allSheets.map((meta) => [meta.name, meta]));

  const names: string[] = [];
  for (const meta of originalWorkbook.allSheets) {
    names.push(meta.name);
  }
  for (const meta of modifiedWorkbook.allSheets) {
    if (!originalMetas.has(meta.name)) {
      names.push(meta.name);
    }
  }

  const states = new Map<string, DiffSheetState>();
  let total = 0;

  for (const name of names) {
    const originalMeta = originalMetas.get(name);
    const modifiedMeta = modifiedMetas.get(name);

    if (!originalMeta || !modifiedMeta) {
      const existingMeta = (originalMeta ?? modifiedMeta) as SheetMeta;
      const workbook = originalMeta ? originalWorkbook : modifiedWorkbook;
      const formatting = originalMeta ? originalFormatting : modifiedFormatting;
      const sheetFormat = formatting ? await formatting.sheet(existingMeta.name) : undefined;
      const cells =
        collectSheetCells(workbook, existingMeta, sheetFormat)?.cells ?? new Map();
      const cellDiffs = Array.from(cells.values()).map((cell) => ({
        r: cell.r,
        c: cell.c,
        kind: (originalMeta ? 'removed' : 'added') as DiffChangeKind,
      }));
      total += Math.max(1, cellDiffs.length);
      states.set(name, {
        status: originalMeta ? 'removed' : 'added',
        originalCells: originalMeta ? cellDiffs : [],
        modifiedCells: modifiedMeta ? cellDiffs : [],
      });
      continue;
    }

    let [originalSheetFormat, modifiedSheetFormat] = await Promise.all([
      originalFormatting?.sheet(name),
      modifiedFormatting?.sheet(name),
    ]);
    if (!originalSheetFormat || !modifiedSheetFormat) {
      originalSheetFormat = undefined;
      modifiedSheetFormat = undefined;
    }
    const originalCells = collectSheetCells(
      originalWorkbook,
      originalMeta,
      originalSheetFormat,
    );
    const modifiedCells = collectSheetCells(
      modifiedWorkbook,
      modifiedMeta,
      modifiedSheetFormat,
    );

    if (!originalCells || !modifiedCells) {
      // The sheet is too large for the comparison cap; skip its cell diff.
      states.set(name, { status: 'unchanged', originalCells: [], modifiedCells: [] });
      continue;
    }

    const originalHighlight: DiffSheetState['originalCells'] = [];
    const modifiedHighlight: DiffSheetState['modifiedCells'] = [];
    const keys = new Set([...originalCells.cells.keys(), ...modifiedCells.cells.keys()]);

    for (const key of keys) {
      const oldCell = originalCells.cells.get(key);
      const newCell = modifiedCells.cells.get(key);

      if (oldCell && !newCell) {
        originalHighlight.push({ r: oldCell.r, c: oldCell.c, kind: 'removed' });
      } else if (!oldCell && newCell) {
        modifiedHighlight.push({ r: newCell.r, c: newCell.c, kind: 'added' });
      } else if (oldCell && newCell && !sameCell(oldCell, newCell)) {
        originalHighlight.push({ r: oldCell.r, c: oldCell.c, kind: 'changed' });
        modifiedHighlight.push({ r: newCell.r, c: newCell.c, kind: 'changed' });
      }
    }

    // Blank cells can carry table colours too. Compare their effective styles
    // inside the bounds visible in both previews, without double-counting cells
    // that were already part of the content diff.
    if (originalSheetFormat && modifiedSheetFormat) {
      const bounds = intersectBounds(originalMeta, modifiedMeta);
      if (bounds) {
        const styledKeys = new Set<string>();
        for (const cell of [
          ...originalSheetFormat.explicitCells(),
          ...modifiedSheetFormat.explicitCells(),
        ]) {
          if (
            cell.r < bounds.startRow ||
            cell.r > bounds.endRow ||
            cell.c < bounds.startCol ||
            cell.c > bounds.endCol
          ) {
            continue;
          }
          const key = `${cell.r}:${cell.c}`;
          if (keys.has(key) || styledKeys.has(key)) {
            continue;
          }
          styledKeys.add(key);
          if (
            originalSheetFormat.styleAt(cell.r, cell.c) !==
            modifiedSheetFormat.styleAt(cell.r, cell.c)
          ) {
            originalHighlight.push({ r: cell.r, c: cell.c, kind: 'changed' });
            modifiedHighlight.push({ r: cell.r, c: cell.c, kind: 'changed' });
          }
        }
      }
    }

    originalHighlight.sort(compareCoordinates);
    modifiedHighlight.sort(compareCoordinates);

    const hiddenChanged = originalMeta.hidden !== modifiedMeta.hidden;
    total +=
      originalHighlight.length +
      modifiedHighlight.filter((cell) => cell.kind === 'added').length +
      (hiddenChanged ? 1 : 0);
    states.set(name, {
      status:
        originalHighlight.length > 0 || modifiedHighlight.length > 0 || hiddenChanged
          ? 'changed'
          : 'unchanged',
      originalCells: originalHighlight,
      modifiedCells: modifiedHighlight,
    });
  }

  const originalSheets: ExcelDiffSheet[] = originalWorkbook.allSheets.map((meta) => {
    const state = states.get(meta.name);
    return {
      name: meta.name,
      status: state?.status ?? 'unchanged',
      cells: state?.originalCells ?? [],
    };
  });
  const modifiedSheets: ExcelDiffSheet[] = modifiedWorkbook.allSheets.map((meta) => {
    const state = states.get(meta.name);
    return {
      name: meta.name,
      status: state?.status ?? 'unchanged',
      cells: state?.modifiedCells ?? [],
    };
  });

  const original: ExcelDiffPayload = {
    type: 'nativeDiff',
    kind: 'excel',
    side: 'original',
    total,
    sheets: originalSheets,
  };
  const modified: ExcelDiffPayload = {
    type: 'nativeDiff',
    kind: 'excel',
    side: 'modified',
    total,
    sheets: modifiedSheets,
  };

  return { original, modified };
}

function collectSheetCells(
  workbook: ExcelWorkbook,
  meta: SheetMeta,
  formatting?: ExcelSheetFormat,
): { cells: Map<string, SheetCell> } | undefined {
  if (meta.empty) {
    return { cells: new Map() };
  }

  let data: SheetData;
  try {
    data = workbook.getSheetData(meta.index);
  } catch {
    return undefined;
  }

  const cells = new Map<string, SheetCell>();
  for (const row of data.rows) {
    const absoluteRow = data.startRow + row.r;
    for (const [columnKey, cell] of Object.entries(row.cells)) {
      const absoluteColumn = data.startCol + Number(columnKey);
      cells.set(`${absoluteRow}:${absoluteColumn}`, {
        r: absoluteRow,
        c: absoluteColumn,
        cell,
        style: formatting?.styleAt(absoluteRow, absoluteColumn),
      });
    }
  }
  return { cells };
}

function sameCell(
  oldCell: SheetCell,
  newCell: SheetCell,
): boolean {
  return (
    oldCell.cell.v === newCell.cell.v &&
    oldCell.cell.t === newCell.cell.t &&
    oldCell.cell.f === newCell.cell.f &&
    oldCell.cell.l === newCell.cell.l &&
    oldCell.style === newCell.style
  );
}

function compareCoordinates(
  a: { r: number; c: number },
  b: { r: number; c: number },
): number {
  return a.r - b.r || a.c - b.c;
}

function intersectBounds(
  original: SheetMeta,
  modified: SheetMeta,
): { startRow: number; endRow: number; startCol: number; endCol: number } | undefined {
  if (original.rowCount === 0 || modified.rowCount === 0) {
    return undefined;
  }
  if (original.colCount === 0 || modified.colCount === 0) {
    return undefined;
  }
  const startRow = Math.max(original.startRow, modified.startRow);
  const endRow = Math.min(
    original.startRow + original.rowCount - 1,
    modified.startRow + modified.rowCount - 1,
  );
  const startCol = Math.max(original.startCol, modified.startCol);
  const endCol = Math.min(
    original.startCol + original.colCount - 1,
    modified.startCol + modified.colCount - 1,
  );
  if (startRow > endRow || startCol > endCol) {
    return undefined;
  }
  return { startRow, endRow, startCol, endCol };
}
