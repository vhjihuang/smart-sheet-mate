/** 只读表格预览：行列均为 0-based，文本已按单元格格式转成可展示字符串 */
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
  /** 模板单元格样式；.xlsx 读取完整样式，.xls 仅能读取填充与少量字体信息 */
  style?: SheetPreviewCellStyle;
  /** 相对于工作副本的变化：value=改值/填入，appended=新增行 */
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
  /** 模板行高（磅），0-based */
  rowHeights?: number[];
  /** 模板表头行范围，0-based；用于兜底表头样式 */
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
