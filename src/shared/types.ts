export type OfficeKind = 'word' | 'excel';
export type OfficeFormat = 'docx' | 'doc' | 'xlsx' | 'xlsm' | 'xlsb' | 'xls';
export type Locale = 'zh' | 'en';
export type PreviewTheme = 'light' | 'dark';

export interface Labels {
  loading: string;
  wordDoc: string;
  excelWorkbook: string;
  readOnly: string;
  reload: string;
  themeToLight: string;
  themeToDark: string;
  openExternal: string;
  zoomIn: string;
  zoomOut: string;
  fitWidth: string;
  outline: string;
  close: string;
  errorTitle: string;
  technicalDetails: string;
  retry: string;
  sheetCountOne: string;
  sheetCountMany: string;
  sheetTabAria: string;
  sheetTabsLabel: string;
  sheetLoading: string;
  emptySheet: string;
  emptyDocument: string;
  emptyWorkbook: string;
  cellHint: string;
  copyValue: string;
  copied: string;
  copyFailed: string;
  legacyDocNotice: string;
  truncatedColumns: string;
  sheetTooLarge: string;
  parseErrorWord: string;
  parseErrorExcel: string;
  readError: string;
  unsupportedFile: string;
  legacyDocEmpty: string;
  emptyFile: string;
  openExternalFailed: string;
  noActiveOfficeFile: string;
  passwordTitle: string;
  passwordPrompt: string;
  passwordPlaceholder: string;
  passwordEmpty: string;
  passwordRetryPrompt: string;
  passwordCancelled: string;
  passwordFailed: string;
  gitDiffTitle: string;
  gitDiffProgress: string;
  gitDiffNoChanges: string;
  gitDiffBaseMissing: string;
  gitDiffPasswordPrompt: string;
  diffOriginalSide: string;
  diffModifiedSide: string;
  gitNotFound: string;
  gitNotRepository: string;
  gitNoHead: string;
  gitDiffFailed: string;
  gitLocalOnly: string;
  gitWorktreeSide: string;
  diffSheetHeader: string;
  diffHiddenSheet: string;
  diffEmptySheet: string;
  diffTruncatedColumns: string;
  diffSheetTooLarge: string;
  diffChanges: string;
  versionPickerTitle: string;
  versionPickerPlaceholder: string;
  versionLocalGroup: string;
  versionHistoryGroup: string;
  versionWorkingTree: string;
  versionWorkingTreeDetail: string;
  versionIndex: string;
  versionIndexDetail: string;
  versionSelectTooFew: string;
  versionSelectTooMany: string;
  versionNoHistory: string;
  versionOpening: string;
  versionOpenFailed: string;
  versionBase: string;
  diffComparedToBase: string;
}

export interface OfficeInfo {
  fileName: string;
  format: OfficeFormat;
  kind: OfficeKind;
  size: number;
  locale: Locale;
  labels: Labels;
  /** False for virtual documents such as the left side of a Git diff. */
  canOpenWithDefault: boolean;
  /** Short label shown when this editor displays a specific Git version. */
  versionLabel?: string;
  /** Tooltip for the version label. */
  versionDetail?: string;
  /** Accent color used for version-specific badges and diff markers. */
  versionAccent?: string;
  /** Current global preview theme. */
  theme?: PreviewTheme;
}

export type CellKind = 'n' | 's' | 'b' | 'd' | 'e' | 'z';

export interface CellData {
  /** Text shown in the cell (formatted for numbers/dates). */
  v: string;
  /** SheetJS cell type, used for alignment and styling. */
  t: CellKind;
  /** Formula without the leading "=". */
  f?: string;
  /** External hyperlink target, when present. */
  l?: string;
}

export interface RowData {
  /** Row offset relative to the sheet's first displayed row. */
  r: number;
  cells: Record<number, CellData>;
}

export interface MergeData {
  /** Row offset relative to the sheet's first displayed row. */
  r: number;
  /** Column offset relative to the sheet's first displayed column. */
  c: number;
  rs: number;
  cs: number;
}

export interface SheetData {
  name: string;
  /** Zero-based row index (in the original worksheet) of the first displayed row. */
  startRow: number;
  /** Zero-based column index of the first displayed column. */
  startCol: number;
  rowCount: number;
  colCount: number;
  colWidths: number[];
  rows: RowData[];
  merges: MergeData[];
  /** Set when the sheet is wider than the preview column cap. */
  totalColumnCount?: number;
}

export interface SheetMeta {
  index: number;
  name: string;
  hidden: boolean;
  empty: boolean;
  startRow: number;
  startCol: number;
  rowCount: number;
  colCount: number;
  totalColumnCount: number;
}

export type DiffSide = 'original' | 'modified';
export type DiffChangeKind = 'added' | 'removed' | 'changed';

export interface WordDiffBlock {
  index: number;
  kind: DiffChangeKind;
}

export interface WordDiffPayload {
  type: 'nativeDiff';
  kind: 'word';
  side: DiffSide;
  total: number;
  blockParent: 'content' | 'legacy';
  blockCount: number;
  changes: WordDiffBlock[];
  /** Optional preformatted badge text for non-pairwise comparisons. */
  badge?: string;
  /** Ask the view to scroll the first difference into view. */
  reveal?: boolean;
}

export interface ExcelDiffCell {
  /** Absolute zero-based row index in the worksheet. */
  r: number;
  /** Absolute zero-based column index in the worksheet. */
  c: number;
  kind: DiffChangeKind;
}

export interface ExcelDiffSheet {
  name: string;
  status: DiffChangeKind | 'unchanged';
  cells: ExcelDiffCell[];
}

export interface ExcelDiffPayload {
  type: 'nativeDiff';
  kind: 'excel';
  side: DiffSide;
  total: number;
  sheets: ExcelDiffSheet[];
  /** Optional preformatted badge text for non-pairwise comparisons. */
  badge?: string;
  /** Ask the view to scroll the first difference into view. */
  reveal?: boolean;
}

export type NativeDiffPayload = WordDiffPayload | ExcelDiffPayload;

export interface ScrollSyncMessage {
  type: 'syncScroll';
  kind: 'word' | 'excel';
  top: number;
  left: number;
  ratioTop: number;
  ratioLeft: number;
  /** Excel only: limits synchronization to the sheet currently being viewed. */
  sheetName?: string;
  /** Excel only: zoom level scale of the sender, used to align scroll position. */
  zoom?: number;
}

export interface SheetSyncMessage {
  type: 'syncSheet';
  kind: 'excel';
  sheetName: string;
}

export type DiffSyncMessage = ScrollSyncMessage | SheetSyncMessage;

export type HostToWebviewMessage =
  | { type: 'meta'; info: OfficeInfo }
  | { type: 'word'; html: string; notices: string[] }
  | { type: 'workbook'; sheets: SheetMeta[]; notices: string[] }
  | { type: 'sheet'; index: number; data: SheetData }
  | { type: 'sheetError'; index: number; message: string }
  | NativeDiffPayload
  | ScrollSyncMessage
  | SheetSyncMessage
  | { type: 'theme'; theme: PreviewTheme }
  | { type: 'error'; message: string; detail?: string };

export type WebviewToHostMessage =
  | { type: 'ready' }
  | { type: 'reload' }
  | { type: 'getSheet'; index: number }
  | { type: 'openExternal'; url: string }
  | { type: 'openWithDefault' }
  | { type: 'copyText'; text: string }
  | { type: 'setTheme'; theme: PreviewTheme }
  | ScrollSyncMessage
  | SheetSyncMessage;
