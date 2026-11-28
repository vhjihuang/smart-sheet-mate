export interface SheetPreviewCellStyle {
  bold?: boolean;
  italic?: boolean;
  fontSize?: number;
  fontFamily?: string;
  color?: string;
  backgroundColor?: string;
  horizontal?: "left" | "center" | "right";
  vertical?: "top" | "middle" | "bottom";
  wrapText?: boolean;
  border?: boolean;
}

export interface SheetPreviewCell {
  text: string;
  numeric: boolean;
  style?: SheetPreviewCellStyle;
  changed?: "value" | "appended";
}

export interface SheetPreviewMerge {
  startRow: number;
  startColumn: number;
  endRow: number;
  endColumn: number;
}

export interface SheetPreviewSnapshot {
  sheetName: string;
  rowCount: number;
  columnCount: number;
  rows: Array<Array<SheetPreviewCell | null>>;
  merges: SheetPreviewMerge[];
  columnWidths: number[];
  rowHeights?: number[];
  headerRows?: { startRow: number; endRow: number };
  truncated: boolean;
  changedCellCount?: number;
  firstChangedRow?: number | null;
}

export interface SheetPreviewResult {
  ok: boolean;
  error?: string;
  snapshot?: SheetPreviewSnapshot;
  message?: string;
  writtenCellCount?: number;
  appendedRowCount?: number;
}
