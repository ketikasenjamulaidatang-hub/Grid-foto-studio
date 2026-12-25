export interface AssetProfile {
  key: string;
  label: string;
  defaultSheet: string;
  keywords: Record<string, string[]>;
  defaultCols: Record<string, string>;
  isCustom?: boolean;
}

export interface ColumnGroup {
  id: string;
  idCol: number; // 1-based column index
  portCol?: number; // optional 1-based port column index (e.g. NAMA PORT / PORT 1 / P1)
  headerAssetId?: string; // ODC/ODP ID detected in the header above this photo column
  headerAssetIdRef?: string; // cell reference of the header ODC/ODP ID (e.g. "E2")
  startRow?: number; // optional vertical section start row override
  endRow?: number; // optional vertical section end row override
  columns: Record<string, string>; // category or slot label -> column letter (e.g. "E")
}

export interface MergedRangeInfo {
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
  ref: string;
}

export interface SheetPreviewCell {
  value: string;
  isFormula?: boolean;
  isMergedStart?: boolean;
  mergeRef?: string;
}

export interface HeaderCodeSlot {
  id: string;
  headerRow: number;
  headerCol: number;
  headerCellRef: string;
  code: string;
  photoRow: number;
  photoCol: number;
  photoColLetter: string;
}

export interface SheetConfig {
  name: string;
  enabled: boolean;
  isTestcom?: boolean;
  isOpmSheet?: boolean;
  profileKey: string;
  headerRow: number;
  startRow: number;
  maxRow: number;
  maxCol: number;
  groups: ColumnGroup[];
  merges: MergedRangeInfo[];
  previewRows: SheetPreviewCell[][]; // first ~18 rows, up to ~18 cols
  detectedIdCount: number;
  formulaCount: number;
  headerCodeOffsetRows: number; // rows below header cell where photo sits (default 1)
  headerSlots: HeaderCodeSlot[];
  colWidths: Record<number, number>;
  rowHeights: Record<number, number>;
  defaultColWidth: number;
  defaultRowHeight: number;
}

export interface IndexedPhoto {
  id: string;
  file: File;
  name: string;
  stem: string;
  stemLower: string;
  parentRel: string;
  parentLower: string;
  parentSegsLower: string[];
  parentSegsNorm: string[];
  mtime: number;
  sizeBytes: number;
  ext: string;
  objectUrl: string;
  isHeic?: boolean;
}

export type FitMode = 'STRETCH' | 'FIT' | 'FILL';
export type InputMode = 'BATCH' | 'MANUAL';
export type MatchMode = 'HEADER_CODE' | 'CATEGORY';

export interface ProcessSettings {
  mode: InputMode;
  matchMode: MatchMode;
  manualIdsRaw: string;
  fitMode: FitMode;
  quality: number; // 40..95
  maxKb: number; // 15..500
  padPx: number; // 0..24
  dpiScale: number; // 0.5..2.0
  autoRotateExif: boolean;
  preserveUnmatched: boolean;
}

export interface CellBoxInfo {
  anchorRow0: number;
  anchorCol0: number;
  endRow1: number; // 1-based exclusive bottom edge row index (for TwoCellAnchor)
  endCol1: number; // 1-based exclusive right edge col index (for TwoCellAnchor)
  anchorCell: string;
  boxW: number;
  boxH: number;
  totalW: number;
  totalH: number;
  mergeRef?: string;
}

export type MatchSource = 'auto' | 'manual' | 'missing' | 'error';

export interface CellMatchResult {
  sheetName: string;
  row: number;
  poleId: string;
  idCol: number;
  category: string;
  colLetter: string;
  box: CellBoxInfo;
  photo: IndexedPhoto | null;
  source: MatchSource;
  reason: string;
  idScore?: number;
  kwScore?: number;
  fitOverride?: FitMode;
  errorMessage?: string;
}

export interface RowMatchResult {
  key: string;
  sheetName: string;
  row: number;
  poleId: string;
  idCol: number;
  groupId: string;
  cells: Record<string, CellMatchResult>;
  orderedCategories: string[];
  isManualRow?: boolean;
}

export interface LogEntry {
  id: string;
  level: 'INFO' | 'MATCH' | 'MANUAL' | 'MISS' | 'ERR' | 'DONE';
  message: string;
  timestamp: string;
}

export type AppTab = 'workspace' | 'mapping' | 'profiles' | 'python';
