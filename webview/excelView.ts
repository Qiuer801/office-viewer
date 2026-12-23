import { icons } from './icons';
import {
  hideState,
  renderEmptyState,
  renderErrorState,
  renderLoadingState,
} from './stateView';
import {
  CellData,
  DiffChangeKind,
  ExcelDiffPayload,
  HostToWebviewMessage,
  Labels,
  MergeData,
  OfficeInfo,
  PreviewTheme,
  ScrollSyncMessage,
  SheetData,
  SheetMeta,
  SheetSyncMessage,
  WebviewToHostMessage,
} from '../src/shared/types';
import {
  applyVersionAccent,
  applyPreviewTheme,
  cellAddress,
  clamp,
  columnName,
  detectHostTheme,
  escapeHtml,
  formatBytes,
  formatTemplate,
} from './util';

type WorkbookMessage = Extract<HostToWebviewMessage, { type: 'workbook' }>;
type SheetMessage = Extract<HostToWebviewMessage, { type: 'sheet' }>;

const ROW_HEIGHT = 28;
const HEADER_HEIGHT = 30;
const ROW_HEADER_WIDTH = 52;
const OVERSCAN_ROWS = 8;
const MAX_MERGE_RENDER_ROWS = 400;
const MIN_ZOOM = 0.5;
const MAX_ZOOM = 2;
const ZOOM_STEP = 0.1;

interface GridPoint {
  r: number;
  c: number;
}

export class ExcelView {
  private readonly labels: Labels;
  private readonly gridScroll: HTMLElement;
  private readonly sheetTable: HTMLTableElement;
  private readonly sheetCols: HTMLElement;
  private readonly sheetHead: HTMLElement;
  private readonly sheetBody: HTMLElement;
  private readonly gridState: HTMLElement;
  private readonly sheetTabs: HTMLElement;
  private readonly sheetRange: HTMLElement;
  private readonly sheetNotice: HTMLElement;
  private readonly cellAddressEl: HTMLElement;
  private readonly formulaText: HTMLElement;
  private readonly copyButton: HTMLButtonElement;
  private readonly sheetCountMeta: HTMLElement;
  private readonly sheetCountSep: HTMLElement;
  private readonly diffBadge: HTMLElement;
  private readonly themeButton: HTMLButtonElement;
  private readonly zoomLabel: HTMLElement;
  private readonly zoomInButton: HTMLButtonElement;
  private readonly zoomOutButton: HTMLButtonElement;

  private theme: PreviewTheme;
  private gridZoom = 1;
  private sheets: SheetMeta[] = [];
  private activeIndex = -1;
  private readonly cache = new Map<number, SheetData>();
  private readonly errors = new Map<number, string>();
  private readonly pending = new Set<number>();
  private readonly selections = new Map<number, GridPoint>();
  private selected: GridPoint | null = null;
  private currentData: SheetData | undefined;
  private rowsMap = new Map<number, Record<number, CellData>>();
  private merges: MergeData[] = [];
  private mergeStarts = new Map<number, MergeData>();
  private windowStart = -1;
  private windowEnd = -1;
  private workbookNotices: string[] = [];
  private resizeObserver: ResizeObserver | undefined;
  private rafId = 0;
  private scrollSyncRafId = 0;
  private remoteSyncUntil = 0;
  private pendingRemoteScroll: ScrollSyncMessage | undefined;
  private copyTimer: number | undefined;
  private disposed = false;
  private diffSheets = new Map<string, Map<string, DiffChangeKind>>();
  private diffSheetNames = new Set<string>();
  private diffRowKinds = new Map<string, Map<number, DiffChangeKind>>();
  private diffColKinds = new Map<string, Map<number, DiffChangeKind>>();
  private pendingReveal = false;

  constructor(
    root: HTMLElement,
    info: OfficeInfo,
    private readonly post: (message: WebviewToHostMessage) => void,
  ) {
    this.labels = info.labels;
    this.theme = info.theme ?? detectHostTheme();
    root.innerHTML = this.renderShell(info);
    applyVersionAccent(root, info.versionAccent);

    this.gridScroll = requireElement(root, 'gridScroll');
    this.sheetTable = requireElement<HTMLTableElement>(root, 'sheetTable');
    this.sheetCols = requireElement(root, 'sheetCols');
    this.sheetHead = requireElement(root, 'sheetHead');
    this.sheetBody = requireElement(root, 'sheetBody');
    this.gridState = requireElement(root, 'gridState');
    this.sheetTabs = requireElement(root, 'sheetTabs');
    this.sheetRange = requireElement(root, 'sheetRange');
    this.sheetNotice = requireElement(root, 'sheetNotice');
    this.cellAddressEl = requireElement(root, 'cellAddress');
    this.formulaText = requireElement(root, 'formulaText');
    this.copyButton = requireElement<HTMLButtonElement>(root, 'copyBtn');
    this.sheetCountMeta = requireElement(root, 'sheetCountMeta');
    this.sheetCountSep = requireElement(root, 'sheetCountSep');
    this.diffBadge = requireElement(root, 'diffBadge');
    this.themeButton = requireElement<HTMLButtonElement>(root, 'themeBtn');
    this.zoomLabel = requireElement(root, 'zoomLabel');
    this.zoomInButton = requireElement<HTMLButtonElement>(root, 'zoomInBtn');
    this.zoomOutButton = requireElement<HTMLButtonElement>(root, 'zoomOutBtn');

    this.bindToolbar();
    this.bindFormulaBar();
    this.bindGrid();
    this.bindTabs();
    this.setTheme(this.theme);
    this.applyZoom(this.gridZoom, false);

    this.showInitialLoading();

    if (typeof ResizeObserver !== 'undefined') {
      this.resizeObserver = new ResizeObserver(() => {
        this.scheduleUpdateRows();
      });
      this.resizeObserver.observe(this.gridScroll);
    }
  }

  dispose(): void {
    if (this.disposed) {
      return;
    }
    this.disposed = true;
    this.resizeObserver?.disconnect();
    if (this.rafId !== 0) {
      cancelAnimationFrame(this.rafId);
      this.rafId = 0;
    }
    if (this.scrollSyncRafId !== 0) {
      cancelAnimationFrame(this.scrollSyncRafId);
      this.scrollSyncRafId = 0;
    }
    this.pendingRemoteScroll = undefined;
    if (this.copyTimer !== undefined) {
      window.clearTimeout(this.copyTimer);
      this.copyTimer = undefined;
    }
  }

  onWorkbook(message: WorkbookMessage): void {
    this.sheets = message.sheets;
    this.workbookNotices = message.notices ?? [];

    const count = this.sheets.length;
    this.sheetCountMeta.textContent = formatTemplate(
      count === 1 ? this.labels.sheetCountOne : this.labels.sheetCountMany,
      { count },
    );
    this.sheetCountMeta.hidden = false;
    this.sheetCountSep.hidden = false;

    this.renderTabs();

    if (count === 0) {
      this.sheetTable.hidden = true;
      this.sheetRange.hidden = true;
      renderEmptyState(this.gridState, this.labels.emptyWorkbook, this.labels, {
        onOpenDefault: () => this.post({ type: 'openWithDefault' }),
        onRetry: () => this.reload(),
      });
      return;
    }

    this.selectSheet(this.sheets[0].index);
  }

  onSheet(message: SheetMessage): void {
    this.pending.delete(message.index);
    this.errors.delete(message.index);
    this.cache.set(message.index, message.data);

    if (this.activeIndex !== message.index || this.disposed) {
      return;
    }

    if (message.data.rowCount === 0 || message.data.colCount === 0) {
      this.showEmptySheet();
      return;
    }

    this.renderData(message.data);
  }

  onSheetError(index: number, message: string): void {
    this.pending.delete(index);
    this.errors.set(index, message);

    if (this.activeIndex === index && !this.disposed) {
      this.showSheetError(index, message);
    }
  }

  showError(message: string, detail?: string): void {
    this.currentData = undefined;
    this.sheetTable.hidden = true;
    this.sheetRange.hidden = true;
    renderErrorState(this.gridState, message, detail, this.labels, {
      onOpenDefault: () => this.post({ type: 'openWithDefault' }),
      onRetry: () => this.reload(),
    });
  }

  applyDiff(message: ExcelDiffPayload): void {
    if (message.reveal) {
      this.pendingReveal = true;
    }
    this.diffSheets = new Map();
    this.diffSheetNames = new Set();
    this.diffRowKinds = new Map();
    this.diffColKinds = new Map();

    for (const sheet of message.sheets) {
      const cells = new Map<string, DiffChangeKind>();
      const rowKinds = new Map<number, DiffChangeKind>();
      const colKinds = new Map<number, DiffChangeKind>();
      for (const cell of sheet.cells) {
        cells.set(`${cell.r}:${cell.c}`, cell.kind);
        rowKinds.set(cell.r, combineDiffKind(rowKinds.get(cell.r), cell.kind));
        colKinds.set(cell.c, combineDiffKind(colKinds.get(cell.c), cell.kind));
      }
      if (cells.size > 0) {
        this.diffSheets.set(sheet.name, cells);
        this.diffRowKinds.set(sheet.name, rowKinds);
        this.diffColKinds.set(sheet.name, colKinds);
      }
      if (cells.size > 0 || sheet.status !== 'unchanged') {
        this.diffSheetNames.add(sheet.name);
      }
    }

    if (message.total > 0) {
      const sideLabel =
        message.side === 'original' ? this.labels.diffOriginalSide : this.labels.diffModifiedSide;
      this.diffBadge.textContent =
        message.badge ??
        `${sideLabel} · ${formatTemplate(this.labels.diffChanges, {
          count: message.total,
        })}`;
      this.diffBadge.hidden = false;
    } else {
      this.diffBadge.hidden = true;
    }

    this.renderTabs();
    if (this.currentData) {
      this.renderHeader(this.currentData);
      this.windowStart = -1;
      this.windowEnd = -1;
      this.updateRows(true);
      if (this.pendingReveal) {
        this.revealFirstDiff();
      }
    }
  }

  applyScrollSync(message: ScrollSyncMessage): void {
    if (message.kind !== 'excel' || this.disposed) {
      return;
    }

    const activeName = this.activeSheetName();
    if (!activeName) {
      return;
    }
    if (message.sheetName && message.sheetName !== activeName) {
      return;
    }
    if (!this.currentData || this.currentData.name !== activeName) {
      this.pendingRemoteScroll = message;
      return;
    }

    this.pendingRemoteScroll = undefined;
    this.applyRemoteScrollPosition(message);
  }

  applySheetSync(message: SheetSyncMessage): void {
    if (message.kind !== 'excel' || this.disposed) {
      return;
    }

    const meta = this.sheets.find((sheet) => sheet.name === message.sheetName);
    if (!meta || meta.index === this.activeIndex) {
      return;
    }

    this.pendingRemoteScroll = undefined;
    this.remoteSyncUntil = performance.now() + 140;
    this.selectSheet(meta.index);
  }

  private reload(): void {
    this.showInitialLoading();
    this.post({ type: 'reload' });
  }

  private renderShell(info: OfficeInfo): string {
    const { labels } = this;
    const size = formatBytes(info.size);
    const sizePart = size
      ? `<span class="meta-sep meta-optional-sep">·</span><span class="meta-optional">${escapeHtml(size)}</span>`
      : '';
    const openDefaultHidden = info.canOpenWithDefault ? '' : ' hidden';
    const versionBadge = info.versionLabel
      ? `<span class="version-badge" id="versionBadge" title="${escapeHtml(
          info.versionDetail ?? info.versionLabel,
        )}">${escapeHtml(info.versionLabel)}</span>`
      : '<span class="version-badge" id="versionBadge" hidden></span>';

    return `
      <div class="app xlsx-app">
        <header class="toolbar">
          <div class="file-id">
            <span class="file-badge excel" aria-hidden="true">X</span>
            <div class="file-text">
              <div class="file-name" title="${escapeHtml(info.fileName)}">${escapeHtml(info.fileName)}</div>
              <div class="file-meta">
                <span>${escapeHtml(labels.excelWorkbook)}</span>
                <span class="meta-sep meta-optional-sep" id="sheetCountSep" hidden>·</span>
                <span class="meta-optional" id="sheetCountMeta" hidden></span>
                ${sizePart}
                <span class="meta-sep">·</span>
                <span class="pill">${escapeHtml(labels.readOnly)}</span>
              </div>
            </div>
            ${versionBadge}
            <span class="diff-badge" id="diffBadge" hidden></span>
          </div>
          <div class="toolbar-spacer"></div>
          <div class="toolbar-group">
            <button type="button" id="themeBtn" class="icon-btn theme-btn" title="${escapeHtml(labels.themeToDark)}" aria-label="${escapeHtml(labels.themeToDark)}">${icons.moon}</button>
            <div class="toolbar-group zoom-group">
              <button type="button" id="zoomOutBtn" class="icon-btn" title="${escapeHtml(labels.zoomOut)}" aria-label="${escapeHtml(labels.zoomOut)}">${icons.zoomOut}</button>
              <span id="zoomLabel" class="zoom-label" aria-live="polite">100%</span>
              <button type="button" id="zoomInBtn" class="icon-btn" title="${escapeHtml(labels.zoomIn)}" aria-label="${escapeHtml(labels.zoomIn)}">${icons.zoomIn}</button>
            </div>
            <span class="toolbar-divider" aria-hidden="true"></span>
            <button type="button" id="reloadBtn" class="icon-btn" title="${escapeHtml(labels.reload)}" aria-label="${escapeHtml(labels.reload)}">${icons.reload}</button>
            <button type="button" id="openDefaultBtn" class="btn" title="${escapeHtml(labels.openExternal)}" aria-label="${escapeHtml(labels.openExternal)}"${openDefaultHidden}>
              ${icons.external}<span class="btn-label">${escapeHtml(labels.openExternal)}</span>
            </button>
          </div>
        </header>
        <div class="xlsx-body">
          <div class="formula-bar">
            <span class="cell-address" id="cellAddress" aria-live="polite"></span>
            <span class="fx-label" aria-hidden="true">fx</span>
            <span class="formula-text" id="formulaText"></span>
            <button type="button" id="copyBtn" class="icon-btn copy-btn" title="${escapeHtml(labels.copyValue)}" aria-label="${escapeHtml(labels.copyValue)}" disabled>${icons.copy}</button>
          </div>
          <div class="sheet-notice" id="sheetNotice" hidden></div>
          <div class="grid-wrap">
            <div class="grid-scroll" id="gridScroll" tabindex="0">
              <table class="sheet-table" id="sheetTable" hidden>
                <colgroup id="sheetCols"></colgroup>
                <thead id="sheetHead"></thead>
                <tbody id="sheetBody"></tbody>
              </table>
            </div>
            <div class="grid-state" id="gridState" aria-live="polite"></div>
          </div>
          <footer class="sheet-footer">
            <div class="sheet-tabs" id="sheetTabs" role="tablist" aria-label="${escapeHtml(labels.sheetTabsLabel)}"></div>
            <div class="sheet-range" id="sheetRange" hidden></div>
          </footer>
        </div>
      </div>`;
  }

  private bindToolbar(): void {
    this.themeButton.addEventListener('click', () => {
      this.post({ type: 'setTheme', theme: this.theme === 'dark' ? 'light' : 'dark' });
    });
    this.zoomInButton.addEventListener('click', () => {
      this.applyZoom(this.gridZoom + ZOOM_STEP, true);
    });
    this.zoomOutButton.addEventListener('click', () => {
      this.applyZoom(this.gridZoom - ZOOM_STEP, true);
    });
    requireElement<HTMLButtonElement>(this.gridScroll.ownerDocument, 'reloadBtn').addEventListener(
      'click',
      () => this.reload(),
    );
    requireElement<HTMLButtonElement>(
      this.gridScroll.ownerDocument,
      'openDefaultBtn',
    ).addEventListener('click', () => {
      this.post({ type: 'openWithDefault' });
    });
  }

  setTheme(theme: PreviewTheme): void {
    this.theme = theme;
    applyPreviewTheme(theme);
    const target = theme === 'dark' ? 'light' : 'dark';
    const label = target === 'dark' ? this.labels.themeToDark : this.labels.themeToLight;
    this.themeButton.innerHTML = target === 'dark' ? icons.moon : icons.sun;
    this.themeButton.title = label;
    this.themeButton.setAttribute('aria-label', label);
  }

  private applyZoom(zoom: number, preserveScroll: boolean): void {
    const previous = this.gridZoom;
    const next = clamp(zoom, MIN_ZOOM, MAX_ZOOM);
    this.gridZoom = next;
    this.sheetTable.style.setProperty('zoom', next.toFixed(3));
    this.zoomLabel.textContent = `${Math.round(next * 100)}%`;
    this.zoomInButton.disabled = next >= MAX_ZOOM - 0.001;
    this.zoomOutButton.disabled = next <= MIN_ZOOM + 0.001;

    if (!preserveScroll || Math.abs(next - previous) < 0.0001 || !this.currentData) {
      return;
    }

    // Preserve the same top-left sheet content while scaling. Keep this local:
    // another comparison pane may use a different zoom level.
    const ratio = next / previous;
    this.remoteSyncUntil = performance.now() + 140;
    this.gridScroll.scrollTop *= ratio;
    this.gridScroll.scrollLeft *= ratio;
    this.windowStart = -1;
    this.windowEnd = -1;
    this.updateRows(true);
  }

  private bindFormulaBar(): void {
    this.copyButton.addEventListener('click', () => {
      void this.copySelected();
    });
  }

  private bindGrid(): void {
    this.gridScroll.addEventListener(
      'scroll',
      () => {
        this.scheduleUpdateRows();
        this.scheduleScrollSync();
      },
      { passive: true },
    );

    this.sheetBody.addEventListener('click', (event) => {
      const target = event.target as Element | null;
      if (!target) {
        return;
      }

      const link = target.closest<HTMLElement>('.cell-link');
      if (link) {
        const url = link.dataset.href;
        if (url) {
          event.preventDefault();
          this.post({ type: 'openExternal', url });
        }
        return;
      }

      const cell = target.closest<HTMLTableCellElement>('td.cell');
      if (!cell || !this.sheetBody.contains(cell)) {
        return;
      }
      const r = Number(cell.dataset.r);
      const c = Number(cell.dataset.c);
      if (Number.isInteger(r) && Number.isInteger(c)) {
        this.selectCell(r, c);
      }
    });
  }

  private bindTabs(): void {
    this.sheetTabs.addEventListener('click', (event) => {
      const target = event.target as Element | null;
      const tab = target?.closest<HTMLButtonElement>('.sheet-tab');
      if (!tab) {
        return;
      }
      const index = Number(tab.dataset.index);
      if (Number.isInteger(index)) {
        const previous = this.activeIndex;
        this.selectSheet(index);
        if (this.activeIndex !== previous) {
          const sheetName = this.activeSheetName();
          if (sheetName) {
            this.post({ type: 'syncSheet', kind: 'excel', sheetName });
          }
        }
      }
    });

    this.sheetTabs.addEventListener(
      'wheel',
      (event) => {
        if (Math.abs(event.deltaY) > Math.abs(event.deltaX)) {
          this.sheetTabs.scrollLeft += event.deltaY;
          event.preventDefault();
        }
      },
      { passive: false },
    );
  }

  private selectSheet(index: number, force = false): void {
    if (!force && index === this.activeIndex) {
      return;
    }

    const meta = this.sheets.find((sheet) => sheet.index === index);
    if (!meta) {
      return;
    }

    if (this.activeIndex !== index) {
      this.pendingRemoteScroll = undefined;
    }
    this.remoteSyncUntil = performance.now() + 140;
    this.activeIndex = index;
    this.currentData = undefined;
    this.rowsMap = new Map();
    this.merges = [];
    this.mergeStarts = new Map();
    this.windowStart = -1;
    this.windowEnd = -1;
    this.sheetTable.hidden = true;
    this.sheetTable.removeAttribute('aria-label');
    this.sheetCols.replaceChildren();
    this.sheetHead.replaceChildren();
    this.sheetBody.replaceChildren();
    this.gridScroll.scrollTop = 0;
    this.gridScroll.scrollLeft = 0;
    this.sheetRange.hidden = true;
    this.sheetRange.textContent = '';
    this.selected = this.selections.get(index) ?? null;
    this.updateSheetNotice(undefined);
    this.resetCopyButton();
    this.updateFormulaBar();
    this.renderTabs();

    if (meta.empty) {
      this.showEmptySheet();
      return;
    }

    const error = this.errors.get(index);
    if (error !== undefined) {
      this.showSheetError(index, error);
      return;
    }

    const cached = this.cache.get(index);
    if (cached) {
      if (cached.rowCount === 0 || cached.colCount === 0) {
        this.showEmptySheet();
      } else {
        this.renderData(cached);
      }
      return;
    }

    this.showSheetLoading();
    if (!this.pending.has(index)) {
      this.pending.add(index);
      this.post({ type: 'getSheet', index });
    }
  }

  private renderTabs(): void {
    this.sheetTabs.innerHTML = this.sheets
      .map((sheet) => {
        const active = sheet.index === this.activeIndex;
        const changed = this.diffSheetNames.has(sheet.name);
        return `<button type="button" role="tab" class="sheet-tab${active ? ' active' : ''}${changed ? ' has-diff' : ''}" data-index="${sheet.index}" aria-selected="${active}" title="${escapeHtml(sheet.name)}">${escapeHtml(sheet.name)}</button>`;
      })
      .join('');

    const activeTab = this.sheetTabs.querySelector<HTMLElement>('.sheet-tab.active');
    activeTab?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }

  private showInitialLoading(): void {
    this.currentData = undefined;
    this.sheetTable.hidden = true;
    renderLoadingState(this.gridState, this.labels.loading);
  }

  private showSheetLoading(): void {
    this.currentData = undefined;
    this.sheetTable.hidden = true;
    this.sheetRange.hidden = true;
    renderLoadingState(this.gridState, this.labels.sheetLoading);
  }

  private showEmptySheet(): void {
    this.currentData = undefined;
    this.sheetTable.hidden = true;
    this.sheetRange.hidden = true;
    this.updateSheetNotice(undefined);
    renderEmptyState(this.gridState, this.labels.emptySheet, this.labels);
  }

  private showSheetError(index: number, message: string): void {
    this.currentData = undefined;
    this.sheetTable.hidden = true;
    this.sheetRange.hidden = true;
    renderErrorState(this.gridState, message, undefined, this.labels, {
      onOpenDefault: () => this.post({ type: 'openWithDefault' }),
      onRetry: () => {
        this.errors.delete(index);
        this.selectSheet(index, true);
      },
    });
  }

  private renderData(data: SheetData): void {
    this.currentData = data;
    this.rowsMap = new Map();
    for (const row of data.rows) {
      if (row && Number.isInteger(row.r) && row.cells) {
        this.rowsMap.set(row.r, row.cells);
      }
    }

    this.merges = [];
    this.mergeStarts = new Map();
    for (const merge of data.merges ?? []) {
      if (
        !merge ||
        merge.rs < 1 ||
        merge.cs < 1 ||
        merge.r < 0 ||
        merge.c < 0 ||
        merge.r + merge.rs > data.rowCount ||
        merge.c + merge.cs > data.colCount
      ) {
        continue;
      }
      if (merge.rs === 1 && merge.cs === 1) {
        continue;
      }
      this.merges.push(merge);
      this.mergeStarts.set(merge.r * data.colCount + merge.c, merge);
    }

    if (
      this.selected &&
      (this.selected.r >= data.rowCount || this.selected.c >= data.colCount)
    ) {
      this.selected = null;
      this.selections.delete(this.activeIndex);
    }

    this.renderHeader(data);
    this.sheetTable.hidden = false;
    hideState(this.gridState);
    this.remoteSyncUntil = performance.now() + 140;
    this.gridScroll.scrollTop = 0;
    this.gridScroll.scrollLeft = 0;
    this.windowStart = -1;
    this.windowEnd = -1;
    this.updateSheetNotice(data);
    this.updateRangeLabel(data);
    this.updateFormulaBar();
    this.updateRows(true);
    this.sheetTable.setAttribute(
      'aria-label',
      `${data.name} — ${cellAddress(data.startRow, data.startCol)}:${cellAddress(
        data.startRow + data.rowCount - 1,
        data.startCol + data.colCount - 1,
      )}`,
    );
    this.applyPendingRemoteScroll(data.name);
    if (this.pendingReveal) {
      this.revealFirstDiff();
    }
  }

  private revealFirstDiff(): void {
    this.pendingReveal = false;
    const data = this.currentData;
    if (!data || this.disposed) {
      return;
    }
    const diff = this.diffSheets.get(data.name);
    if (!diff || diff.size === 0) {
      return;
    }

    let target: { r: number; c: number } | undefined;
    for (const key of diff.keys()) {
      const [row, column] = key.split(':').map(Number);
      if (!Number.isInteger(row) || !Number.isInteger(column)) {
        continue;
      }
      const r = row - data.startRow;
      const c = column - data.startCol;
      if (r < 0 || c < 0 || r >= data.rowCount || c >= data.colCount) {
        continue;
      }
      if (!target || r < target.r || (r === target.r && c < target.c)) {
        target = { r, c };
      }
    }
    if (!target) {
      return;
    }

    const widths = data.colWidths.slice(0, data.colCount).map((width) => {
      const safe = Number.isFinite(width) ? Math.max(1, Math.round(width)) : 90;
      return safe;
    });
    while (widths.length < data.colCount) {
      widths.push(90);
    }
    let left = 0;
    for (let c = 0; c < target.c; c += 1) {
      left += widths[c] ?? 90;
    }
    const columnWidth = widths[target.c] ?? 90;

    const scale = this.gridZoom;
    const scaledRowHeaderWidth = ROW_HEADER_WIDTH * scale;
    const scaledRowHeight = ROW_HEIGHT * scale;
    const scaledHeaderHeight = HEADER_HEIGHT * scale;
    const usableWidth = Math.max(1, this.gridScroll.clientWidth - scaledRowHeaderWidth);
    const targetLeft =
      left * scale -
      Math.max(0, (usableWidth - columnWidth * scale) / 2);
    const targetTop =
      target.r * scaledRowHeight -
      Math.max(0, (this.gridScroll.clientHeight - scaledHeaderHeight - scaledRowHeight) / 2);
    const maxTop = Math.max(0, this.gridScroll.scrollHeight - this.gridScroll.clientHeight);
    const maxLeft = Math.max(0, this.gridScroll.scrollWidth - this.gridScroll.clientWidth);

    // The reveal is a local action and should propagate to the other version
    // panes through the normal scroll synchronization.
    this.remoteSyncUntil = 0;
    this.gridScroll.scrollTop = Math.min(Math.max(0, targetTop), maxTop);
    this.gridScroll.scrollLeft = Math.min(Math.max(0, targetLeft), maxLeft);
    this.updateRows(true);
  }

  private renderHeader(data: SheetData): void {
    const colKinds = this.diffColKinds.get(data.name);
    const widths = data.colWidths.slice(0, data.colCount).map((width) => {
      const safe = Number.isFinite(width) ? Math.max(1, Math.round(width)) : 90;
      return safe;
    });
    while (widths.length < data.colCount) {
      widths.push(90);
    }

    const totalWidth = ROW_HEADER_WIDTH + widths.reduce((sum, width) => sum + width, 0);
    this.sheetTable.style.width = `${totalWidth}px`;
    this.sheetCols.innerHTML =
      `<col style="width:${ROW_HEADER_WIDTH}px">` +
      widths.map((width) => `<col style="width:${width}px">`).join('');

    const selected = this.selected;
    const cells: string[] = [
      `<th class="corner" aria-hidden="true"></th>`,
    ];

    for (let c = 0; c < data.colCount; c += 1) {
      const label = columnName(data.startCol + c);
      const active = selected && selected.c === c ? ' active' : '';
      const diffKind = colKinds?.get(data.startCol + c);
      const diffClass = diffKind ? ` diff-${diffKind}` : '';
      cells.push(
        `<th class="col-head${active}${diffClass}" scope="col" data-c="${c}" title="${label}">${label}</th>`,
      );
    }

    this.sheetHead.innerHTML = `<tr style="height:${HEADER_HEIGHT}px">${cells.join('')}</tr>`;
  }

  private activeSheetName(): string | undefined {
    return this.sheets.find((sheet) => sheet.index === this.activeIndex)?.name;
  }

  private scheduleScrollSync(): void {
    if (this.disposed || this.scrollSyncRafId !== 0) {
      return;
    }
    this.scrollSyncRafId = requestAnimationFrame(() => {
      this.scrollSyncRafId = 0;
      if (this.disposed || performance.now() < this.remoteSyncUntil) {
        return;
      }

      const sheetName = this.activeSheetName();
      if (!sheetName) {
        return;
      }
      const maxTop = Math.max(0, this.gridScroll.scrollHeight - this.gridScroll.clientHeight);
      const maxLeft = Math.max(0, this.gridScroll.scrollWidth - this.gridScroll.clientWidth);
      this.post({
        type: 'syncScroll',
        kind: 'excel',
        top: this.gridScroll.scrollTop,
        left: this.gridScroll.scrollLeft,
        ratioTop: maxTop > 0 ? clamp(this.gridScroll.scrollTop / maxTop, 0, 1) : 0,
        ratioLeft: maxLeft > 0 ? clamp(this.gridScroll.scrollLeft / maxLeft, 0, 1) : 0,
        sheetName,
        zoom: this.gridZoom,
      });
    });
  }

  private applyRemoteScrollPosition(message: ScrollSyncMessage): void {
    this.remoteSyncUntil = performance.now() + 140;
    const maxTop = Math.max(0, this.gridScroll.scrollHeight - this.gridScroll.clientHeight);
    const maxLeft = Math.max(0, this.gridScroll.scrollWidth - this.gridScroll.clientWidth);
    const senderZoom =
      message.zoom !== undefined && Number.isFinite(message.zoom) && message.zoom > 0
        ? message.zoom
        : this.gridZoom;
    const scale = this.gridZoom / senderZoom;
    const top = clamp((Number.isFinite(message.top) ? message.top : 0) * scale, 0, maxTop);
    const left = clamp((Number.isFinite(message.left) ? message.left : 0) * scale, 0, maxLeft);
    this.gridScroll.scrollTop = top;
    this.gridScroll.scrollLeft = left;
    this.scheduleUpdateRows();
  }

  private applyPendingRemoteScroll(sheetName: string): void {
    const pending = this.pendingRemoteScroll;
    if (!pending) {
      return;
    }
    if (pending.sheetName && pending.sheetName !== sheetName) {
      return;
    }
    this.pendingRemoteScroll = undefined;
    this.applyRemoteScrollPosition(pending);
  }

  private updateRows(force = false): void {
    const data = this.currentData;
    if (!data || data.rowCount === 0 || this.disposed) {
      return;
    }

    const scale = this.gridZoom;
    const rowHeight = ROW_HEIGHT * scale;
    const headerHeight = HEADER_HEIGHT * scale;
    const scrollTop = this.gridScroll.scrollTop;
    const viewportHeight = this.gridScroll.clientHeight;
    let start = clamp(
      Math.floor((scrollTop - headerHeight) / rowHeight) - OVERSCAN_ROWS,
      0,
      data.rowCount - 1,
    );
    let end = clamp(
      Math.floor((scrollTop + viewportHeight - headerHeight) / rowHeight) + OVERSCAN_ROWS,
      0,
      data.rowCount - 1,
    );

    if (this.merges.length > 0) {
      const expanded = this.expandForMerges(start, end);
      start = expanded.start;
      end = expanded.end;
    }

    if (!force && start === this.windowStart && end === this.windowEnd) {
      return;
    }

    this.windowStart = start;
    this.windowEnd = end;
    this.renderBodyRows(data, start, end);
  }

  private expandForMerges(start: number, end: number): { start: number; end: number } {
    let changed = true;
    let passes = 0;

    while (changed && passes < 32) {
      changed = false;
      passes += 1;

      for (const merge of this.merges) {
        const mergeEnd = merge.r + merge.rs - 1;
        if (merge.r > end || mergeEnd < start) {
          continue;
        }
        const nextStart = Math.min(start, merge.r);
        const nextEnd = Math.max(end, mergeEnd);
        if (nextEnd - nextStart + 1 > MAX_MERGE_RENDER_ROWS) {
          continue;
        }
        if (nextStart !== start) {
          start = nextStart;
          changed = true;
        }
        if (nextEnd !== end) {
          end = nextEnd;
          changed = true;
        }
      }
    }

    return { start, end };
  }

  private renderBodyRows(data: SheetData, start: number, end: number): void {
    const rowKinds = this.diffRowKinds.get(data.name);
    const html: string[] = [];
    if (start > 0) {
      html.push(this.renderSpacerRow(start * ROW_HEIGHT, data.colCount));
    }

    // Cells covered by row spans that start within the rendered window.
    const covered = new Map<number, Map<number, number>>();
    for (const merge of this.merges) {
      if (merge.rs <= 1 || merge.r < start || merge.r > end) {
        continue;
      }
      const mergeEnd = merge.r + merge.rs - 1;
      const from = merge.r + 1;
      const to = Math.min(end, mergeEnd);
      for (let r = from; r <= to; r += 1) {
        let intervals = covered.get(r);
        if (!intervals) {
          intervals = new Map();
          covered.set(r, intervals);
        }
        intervals.set(merge.c, merge.c + merge.cs - 1);
      }
    }

    const selected = this.selected;
    for (let r = start; r <= end; r += 1) {
      const cells = this.rowsMap.get(r);
      const intervals = covered.get(r);
      const actualRow = data.startRow + r + 1;
      const rowHeadActive = selected && selected.r === r ? ' active' : '';
      const rowDiffKind = rowKinds?.get(data.startRow + r);
      const rowDiffClass = rowDiffKind ? ` diff-${rowDiffKind}` : '';
      let row = `<tr style="height:${ROW_HEIGHT}px"><th class="row-head${rowHeadActive}${rowDiffClass}" scope="row" data-r="${r}">${actualRow}</th>`;
      let c = 0;

      while (c < data.colCount) {
        const coveredEnd = intervals?.get(c);
        if (coveredEnd !== undefined) {
          c = coveredEnd + 1;
          continue;
        }
        const merge = this.mergeStarts.get(r * data.colCount + c);
        row += this.renderCell(r, c, cells?.[c], merge);
        c += merge ? merge.cs : 1;
      }

      row += '</tr>';
      html.push(row);
    }

    if (end < data.rowCount - 1) {
      html.push(this.renderSpacerRow((data.rowCount - 1 - end) * ROW_HEIGHT, data.colCount));
    }

    this.sheetBody.innerHTML = html.join('');
  }

  private renderSpacerRow(height: number, colCount: number): string {
    const safeHeight = Math.max(0, Math.round(height));
    return `<tr class="spacer-row" aria-hidden="true" style="height:${safeHeight}px"><td colspan="${colCount + 1}" style="height:${safeHeight}px"></td></tr>`;
  }

  private renderCell(
    r: number,
    c: number,
    cell: CellData | undefined,
    merge: MergeData | undefined,
  ): string {
    const isSelected = this.selected && this.selected.r === r && this.selected.c === c;
    const classes = ['cell'];
    if (cell) {
      classes.push(typeClass(cell.t));
    } else {
      classes.push('empty');
    }
    if (isSelected) {
      classes.push('selected');
    }
    if (this.currentData) {
      const key = `${this.currentData.startRow + r}:${this.currentData.startCol + c}`;
      const diffKind = this.diffSheets.get(this.currentData.name)?.get(key);
      if (diffKind) {
        classes.push(`diff-${diffKind}`);
      }
    }

    let spans = '';
    if (merge) {
      if (merge.cs > 1) {
        spans += ` colspan="${merge.cs}"`;
      }
      if (merge.rs > 1) {
        spans += ` rowspan="${merge.rs}"`;
      }
    }

    const blocked = merge ? ' cell-merged' : '';
    const displayValue = (cell?.v ?? '').replace(/\r?\n/g, ' ');
    let content: string;
    let title = displayValue;

    if (cell?.l) {
      const label = displayValue || cell.l;
      content = `<span class="cell-link" data-href="${escapeHtml(cell.l)}">${escapeHtml(label)}</span>`;
      title = cell.l;
    } else {
      content = escapeHtml(displayValue);
    }

    return `<td class="${classes.join(' ')}${blocked}" data-r="${r}" data-c="${c}"${spans} title="${escapeHtml(title)}">${content}</td>`;
  }

  private selectCell(r: number, c: number): void {
    this.selected = { r, c };
    this.selections.set(this.activeIndex, { r, c });
    this.resetCopyButton();

    this.sheetBody
      .querySelectorAll('.cell.selected')
      .forEach((element) => element.classList.remove('selected'));
    this.sheetBody
      .querySelectorAll('.row-head.active')
      .forEach((element) => element.classList.remove('active'));
    this.sheetHead
      .querySelectorAll('.col-head.active')
      .forEach((element) => element.classList.remove('active'));

    this.sheetBody
      .querySelector<HTMLElement>(`td.cell[data-r="${r}"][data-c="${c}"]`)
      ?.classList.add('selected');
    this.sheetBody
      .querySelector<HTMLElement>(`.row-head[data-r="${r}"]`)
      ?.classList.add('active');
    this.sheetHead
      .querySelector<HTMLElement>(`.col-head[data-c="${c}"]`)
      ?.classList.add('active');

    this.updateFormulaBar();
  }

  private selectedCell(): CellData | undefined {
    if (!this.selected) {
      return undefined;
    }
    return this.rowsMap.get(this.selected.r)?.[this.selected.c];
  }

  private updateFormulaBar(): void {
    const data = this.currentData;
    if (!data || !this.selected) {
      this.cellAddressEl.textContent = '';
      this.formulaText.textContent = this.labels.cellHint;
      this.formulaText.classList.add('hint');
      this.formulaText.classList.remove('formula');
      this.copyButton.disabled = true;
      return;
    }

    const { r, c } = this.selected;
    this.cellAddressEl.textContent = cellAddress(data.startRow + r, data.startCol + c);
    const cell = this.selectedCell();

    if (!cell) {
      this.formulaText.textContent = '';
      this.formulaText.classList.remove('hint', 'formula');
      this.copyButton.disabled = true;
      return;
    }

    this.formulaText.textContent = cell.f ? `=${cell.f}` : cell.v;
    this.formulaText.classList.toggle('hint', cell.v === '' && !cell.f);
    this.formulaText.classList.toggle('formula', Boolean(cell.f));
    this.copyButton.disabled = false;
  }

  private updateSheetNotice(data: SheetData | undefined): void {
    const notices = [...this.workbookNotices];
    if (data && data.totalColumnCount && data.totalColumnCount > data.colCount) {
      notices.push(
        formatTemplate(this.labels.truncatedColumns, {
          shown: data.colCount,
          total: data.totalColumnCount,
        }),
      );
    }

    if (notices.length === 0) {
      this.sheetNotice.hidden = true;
      this.sheetNotice.replaceChildren();
      return;
    }

    this.sheetNotice.textContent = notices.join('  ');
    this.sheetNotice.hidden = false;
  }

  private updateRangeLabel(data: SheetData): void {
    if (data.rowCount === 0 || data.colCount === 0) {
      this.sheetRange.hidden = true;
      return;
    }
    const lastRow = data.startRow + data.rowCount - 1;
    const lastCol = data.startCol + data.colCount - 1;
    this.sheetRange.textContent = `${cellAddress(data.startRow, data.startCol)}:${cellAddress(lastRow, lastCol)}`;
    this.sheetRange.title = this.sheetRange.textContent;
    this.sheetRange.hidden = false;
  }

  private resetCopyButton(): void {
    if (this.copyTimer !== undefined) {
      window.clearTimeout(this.copyTimer);
      this.copyTimer = undefined;
    }
    this.copyButton.innerHTML = icons.copy;
    this.copyButton.title = this.labels.copyValue;
    this.copyButton.setAttribute('aria-label', this.labels.copyValue);
  }

  private async copySelected(): Promise<void> {
    const cell = this.selectedCell();
    if (!cell) {
      return;
    }

    let copied = false;
    try {
      if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(cell.v);
        copied = true;
      }
    } catch {
      copied = false;
    }

    if (!copied) {
      this.post({ type: 'copyText', text: cell.v });
    }

    this.copyButton.innerHTML = icons.check;
    this.copyButton.title = this.labels.copied;
    this.copyButton.setAttribute('aria-label', this.labels.copied);
    if (this.copyTimer !== undefined) {
      window.clearTimeout(this.copyTimer);
    }
    this.copyTimer = window.setTimeout(() => {
      this.copyTimer = undefined;
      if (!this.disposed) {
        this.resetCopyButton();
      }
    }, 1400);
  }

  private scheduleUpdateRows(): void {
    if (this.rafId !== 0 || !this.currentData || this.disposed) {
      return;
    }
    this.rafId = requestAnimationFrame(() => {
      this.rafId = 0;
      this.updateRows();
    });
  }
}

function requireElement<T extends HTMLElement = HTMLElement>(
  root: ParentNode,
  id: string,
): T {
  const element = root.querySelector<T>(`#${id}`);
  if (!element) {
    throw new Error(`Missing webview element #${id}`);
  }
  return element;
}

function combineDiffKind(
  current: DiffChangeKind | undefined,
  next: DiffChangeKind,
): DiffChangeKind {
  if (!current || current === next) {
    return next;
  }
  return 'changed';
}

function typeClass(type: string): string {
  switch (type) {
    case 'n':
    case 'd':
      return 'num';
    case 'b':
      return 'bool';
    case 'e':
      return 'err';
    default:
      return 'str';
  }
}
