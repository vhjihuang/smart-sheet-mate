/**
 * 只读整表预览：在临时副本上执行一次匹配写入，再把结果读成可渲染的网格。
 *
 * - 不触碰工作副本与原表；
 * - 写入被阻断时回退展示当前工作副本，并返回阻断原因；
 * - 还原值、合并结构、列宽行高与模板样式（.xlsx 完整，.xls 以填充和结构为主）。
 */
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import ExcelJS from "exceljs";
import * as XLSX from "xlsx";
import type {
  SheetPreviewCell,
  SheetPreviewCellStyle,
  SheetPreviewSnapshot,
  SheetPreviewResult,
} from "../../shared/sheetPreview";
import type { MatchContext, MatchResolutionMap } from "../../shared/studentMatch";
import { applyMatchResolutions } from "./matchWriteService";
import type { WorkspaceInfo } from "./workspaceService";

const MAX_ROWS = 300;
const MAX_COLUMNS = 40;
const DEFAULT_COLUMN_WIDTH = 100;

interface SheetStyleGrid {
  styles: Array<Array<SheetPreviewCellStyle | undefined>>;
  rowHeights: number[];
}

const toHexColor = (argb?: string): string | undefined => {
  if (!argb) return undefined;
  const hex = argb.replace(/^#/, "").slice(-6).toLowerCase();
  return /^[0-9a-f]{6}$/i.test(hex) ? `#${hex}` : undefined;
};

const compactStyle = (style: SheetPreviewCellStyle): SheetPreviewCellStyle | undefined => {
  const entries = Object.entries(style).filter(([, value]) => value !== undefined && value !== false);
  return entries.length ? (Object.fromEntries(entries) as SheetPreviewCellStyle) : undefined;
};

/** .xls 读不到 ExcelJS 样式，只能使用 SheetJS 解析出的填充与少量字体信息 */
const legacyCellStyle = (cell: XLSX.CellObject | undefined): SheetPreviewCellStyle | undefined => {
  const raw = (cell as unknown as { s?: Record<string, unknown> } | undefined)?.s;
  if (!raw) return undefined;
  const fill = (raw.fill ?? raw) as { patternType?: string; fgColor?: { rgb?: string } };
  const font = raw.font as {
    bold?: boolean;
    sz?: number;
    name?: string;
    color?: { rgb?: string };
  } | undefined;
  return compactStyle({
    backgroundColor: fill.patternType === "solid" ? toHexColor(fill.fgColor?.rgb) : undefined,
    bold: font?.bold || undefined,
    fontSize: font?.sz,
    fontFamily: font?.name,
    color: toHexColor(font?.color?.rgb),
  });
};

const excelCellStyle = (cell: ExcelJS.Cell): SheetPreviewCellStyle | undefined => {
  const fill = cell.fill as unknown as {
    type?: string;
    pattern?: string;
    fgColor?: { argb?: string };
  };
  const alignment = cell.alignment as unknown as {
    horizontal?: string;
    vertical?: string;
    wrapText?: boolean;
  } | undefined;
  const border = cell.border as unknown as Record<string, { style?: string } | undefined> | undefined;
  const horizontal = alignment?.horizontal === "center" || alignment?.horizontal === "right"
    ? alignment.horizontal
    : alignment?.horizontal === "left" ? "left" : undefined;
  const vertical = alignment?.vertical === "middle" || alignment?.vertical === "top"
    || alignment?.vertical === "bottom"
    ? alignment.vertical
    : alignment?.vertical === "center" ? "middle" : undefined;
  return compactStyle({
    bold: cell.font?.bold || undefined,
    italic: cell.font?.italic || undefined,
    fontSize: cell.font?.size,
    fontFamily: cell.font?.name,
    color: toHexColor(cell.font?.color?.argb),
    backgroundColor: fill?.type === "pattern" && fill.pattern === "solid"
      ? toHexColor(fill.fgColor?.argb)
      : undefined,
    horizontal,
    vertical,
    wrapText: alignment?.wrapText,
    border: Boolean(border && Object.values(border).some((side) => side?.style)),
  });
};

/** .xlsx 用 ExcelJS 读取完整样式；.xls 返回 null，由调用方使用 legacyCellStyle */
const readStyleGrid = async (
  filePath: string,
  sheetIndex: number,
  rowCount: number,
  columnCount: number,
): Promise<SheetStyleGrid | null> => {
  if (path.extname(filePath).toLowerCase() !== ".xlsx") return null;
  try {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(filePath);
    const sheet = workbook.worksheets[Math.max(0, sheetIndex - 1)] ?? workbook.worksheets[0];
    if (!sheet) return null;
    const styles = Array.from({ length: rowCount }, (_, row) => Array.from(
      { length: columnCount },
      (_, column) => excelCellStyle(sheet.getCell(row + 1, column + 1)),
    ));
    const rowHeights = Array.from(
      { length: rowCount },
      (_, row) => sheet.getRow(row + 1).height ?? 0,
    );
    return { styles, rowHeights };
  } catch {
    return null;
  }
};

/** 与写入前的工作副本对比，标记本次会变化或新增的单元格 */
const markChanges = (
  after: SheetPreviewSnapshot,
  before: SheetPreviewSnapshot,
): SheetPreviewSnapshot => {
  let changedCellCount = 0;
  let firstChangedRow: number | null = null;
  const rows = after.rows.map((cells, rowIndex) => cells.map((cell, columnIndex) => {
    if (!cell) return null;
    const beforeCell = before.rows[rowIndex]?.[columnIndex] ?? null;
    const appended = rowIndex >= before.rowCount && cell.text.trim() !== "";
    const differs = (beforeCell?.text ?? "") !== cell.text;
    if (!appended && !differs) return cell;
    changedCellCount += 1;
    if (firstChangedRow == null) firstChangedRow = rowIndex;
    return { ...cell, changed: appended ? "appended" as const : "value" as const };
  }));
  return { ...after, rows, changedCellCount, firstChangedRow };
};

const cellText = (
  cell: XLSX.CellObject | undefined,
  style?: SheetPreviewCellStyle,
): SheetPreviewCell | null => {
  if (!cell) return null;
  if (cell.v == null && cell.f == null) return null;
  if (cell.v == null && cell.f) {
    return { text: `=${cell.f}`, numeric: false, ...(style ? { style } : {}) };
  }
  const numeric = typeof cell.v === "number";
  let text = cell.w;
  if (text == null) {
    try {
      text = XLSX.utils.format_cell(cell);
    } catch {
      text = String(cell.v ?? "");
    }
  }
  return { text: text ?? "", numeric, ...(style ? { style } : {}) };
};

const readSheetSnapshot = async (
  filePath: string,
  sheetIndex: number,
  headerRows?: { startRow: number; endRow: number },
): Promise<SheetPreviewSnapshot> => {
  // cellStyles 让 SheetJS 读出 .xls 的填充色，否则旧版模板的列底色在预览里会全部丢失
  const workbook = XLSX.readFile(filePath, { cellNF: true, cellStyles: true, sheetStubs: true });
  const sheetName = workbook.SheetNames[Math.max(0, sheetIndex - 1)]
    ?? workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  if (!sheet?.["!ref"]) {
    return {
      sheetName,
      rowCount: 0,
      columnCount: 0,
      rows: [],
      merges: [],
      columnWidths: [],
      rowHeights: [],
      ...(headerRows ? { headerRows } : {}),
      truncated: false,
    };
  }

  const range = XLSX.utils.decode_range(sheet["!ref"]);
  const rowCount = Math.min(range.e.r + 1, MAX_ROWS);
  const columnCount = Math.min(range.e.c + 1, MAX_COLUMNS);
  const styleGrid = await readStyleGrid(filePath, sheetIndex, rowCount, columnCount);
  const rows: Array<Array<SheetPreviewCell | null>> = [];
  for (let row = 0; row < rowCount; row += 1) {
    const cells: Array<SheetPreviewCell | null> = [];
    for (let column = 0; column < columnCount; column += 1) {
      const address = XLSX.utils.encode_cell({ r: row, c: column });
      const cell = sheet[address];
      const style = styleGrid?.styles[row]?.[column] ?? legacyCellStyle(cell);
      cells.push(cellText(cell, style));
    }
    rows.push(cells);
  }

  const rowHeights = Array.from({ length: rowCount }, (_, row) => (
    styleGrid?.rowHeights[row] || sheet["!rows"]?.[row]?.hpt || 0
  ));

  const merges = (sheet["!merges"] ?? [])
    .map((merge) => ({
      startRow: merge.s.r,
      startColumn: merge.s.c,
      endRow: Math.min(merge.e.r, rowCount - 1),
      endColumn: Math.min(merge.e.c, columnCount - 1),
    }))
    .filter((merge) => (
      merge.startRow < rowCount
      && merge.startColumn < columnCount
      && merge.endRow >= merge.startRow
      && merge.endColumn >= merge.startColumn
    ));

  // 合并区域内的单元格不参与内容宽度估算，避免跨列表头的长标题把首列撑宽
  const mergedCells = new Set<string>();
  merges.forEach((merge) => {
    for (let row = merge.startRow; row <= merge.endRow; row += 1) {
      for (let column = merge.startColumn; column <= merge.endColumn; column += 1) {
        mergedCells.add(`${row}-${column}`);
      }
    }
  });
  const dataStartRow = headerRows ? headerRows.endRow + 1 : 0;

  const columnWidths = Array.from({ length: columnCount }, (_, index) => {
    const info = sheet["!cols"]?.[index];
    const templateWidth = info?.wpx ?? (info?.wch ? Math.round(info.wch * 7) : undefined);
    // 模板给了列宽就以模板为准，不再被长地址或表头文本二次撑宽
    if (templateWidth && templateWidth > 0) return Math.max(40, templateWidth);

    // 没有模板列宽时才按数据行估算：跳过表头行与合并单元格，并限制最大宽度
    let maxUnits = 0;
    rows.forEach((cells, row) => {
      if (row < dataStartRow) return;
      if (mergedCells.has(`${row}-${index}`)) return;
      const text = cells[index]?.text ?? "";
      if (!text) return;
      const units = [...text].reduce(
        (sum, char) => sum + (/[\u3000-\u9fff\uff00-\uffef]/.test(char) ? 2 : 1),
        0,
      );
      maxUnits = Math.max(maxUnits, units);
    });
    if (maxUnits === 0) return DEFAULT_COLUMN_WIDTH;
    return Math.min(320, Math.max(64, maxUnits * 7 + 24));
  });

  return {
    sheetName,
    rowCount,
    columnCount,
    rows,
    merges,
    columnWidths,
    rowHeights,
    ...(headerRows ? { headerRows } : {}),
    truncated: range.e.r + 1 > rowCount || range.e.c + 1 > columnCount,
  };
};

export const previewWorkingCopyWithResolutions = async (
  workspace: WorkspaceInfo,
  context: MatchContext,
  resolutions: MatchResolutionMap,
): Promise<SheetPreviewResult> => {
  const tempDir = await fs.mkdtemp(path.join(os.tmpdir(), "ssm-sheet-preview-"));
  const extension = path.extname(workspace.workingCopyPath) || ".xlsx";
  const tempCopy = path.join(tempDir, `working-copy${extension}`);
  const sheetIndex = context.input.targetSheetIndex ?? 1;

  await fs.copyFile(workspace.workingCopyPath, tempCopy);
  const headerStart = Number(context.input.targetHeaderStartRow);
  const headerEnd = Number(context.input.targetHeaderEndRow);
  const headerRows = Number.isInteger(headerStart) && Number.isInteger(headerEnd) && headerEnd >= headerStart
    ? { startRow: headerStart - 1, endRow: headerEnd - 1 }
    : undefined;
  const before = await readSheetSnapshot(workspace.workingCopyPath, sheetIndex, headerRows);
  const tempWorkspace: WorkspaceInfo = {
    ...workspace,
    dir: tempDir,
    workingCopyPath: tempCopy,
  };

  try {
    const applied = await applyMatchResolutions(tempWorkspace, context, resolutions);
    const after = await readSheetSnapshot(tempCopy, sheetIndex, headerRows);
    const snapshot = markChanges(after, before);
    if (!applied.ok) {
      return {
        ok: true,
        snapshot,
        message: applied.error ?? "当前匹配结果无法写入，以下为未修改的工作副本",
      };
    }
    return {
      ok: true,
      snapshot,
      message: applied.message,
      writtenCellCount: applied.writtenCellCount,
      appendedRowCount: applied.appendedRowCount,
    };
  } finally {
    await fs.rm(tempDir, { recursive: true, force: true });
  }
};
