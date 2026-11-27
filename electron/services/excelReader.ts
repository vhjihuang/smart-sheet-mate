import { app, BrowserWindow, dialog } from 'electron';
import * as XLSX from 'xlsx';
import * as fs from 'fs';
import * as path from 'path';

// ══════════════════════════════════════════
// 类型定义
// ══════════════════════════════════════════

interface MergeRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

type ColWidths = number[];

interface TemplateCell {
  D: string;
  I: number;
}

interface TemplateRow {
  I: number;
  R: TemplateCell[];
}

interface TemplateLoadResult {
  LoadStatus: number;
  FilePath: string;
  Message: string;
  Template?: {
    Code: string;
    FilePath: string;
    Sheets: {
      SheetName: string;
      Count_Columns: number;
      Count_Lines: number;
      Rows: TemplateRow[];
      Merges?: MergeRange[];
      ColWidths?: ColWidths;
    }[];
  };
}

// ══════════════════════════════════════════
// 合并单元格处理
// ══════════════════════════════════════════

/**
 * 处理 Excel 合并单元格：将合并区域的左上角值填充到所有子单元格
 * 教师的上级模板经常使用合并单元格作为多级表头
 */
function processMergedCells(ws: XLSX.WorkSheet): void {
  const merges = ws['!merges'] || [];

  for (const merge of merges) {
    const originAddr = XLSX.utils.encode_cell(merge.s);
    const originCell = ws[originAddr];
    const originValue = originCell?.v ?? '';
    const originType = originCell?.t ?? 's';

    for (let r = merge.s.r; r <= merge.e.r; r++) {
      for (let c = merge.s.c; c <= merge.e.c; c++) {
        if (r === merge.s.r && c === merge.s.c) continue; // 跳过原始单元格
        const addr = XLSX.utils.encode_cell({ r, c });
        ws[addr] = { v: originValue, t: originType };
      }
    }
  }
}

/**
 * 提取合并单元格范围，过滤掉超出预览行数限制的项
 * 避免前端渲染时 merges 引用不存在的行索引
 */
function extractMerges(ws: XLSX.WorkSheet, rowLimit: number): MergeRange[] {
  const merges = ws['!merges'] || [];
  return merges
    .filter((m) => m.e.r < rowLimit)
    .map((m) => ({
      startRow: m.s.r,
      startCol: m.s.c,
      endRow: m.e.r,
      endCol: m.e.c,
    }));
}

/**
 * 提取列宽（像素），来自 SheetJS 的 !cols 字段
 * 缺失或非数字的项返回 0，由前端兜底（均分或按内容自适应）
 */
function extractColWidths(ws: XLSX.WorkSheet, colCount: number): ColWidths {
  const cols = ws['!cols'] || [];
  const widths: ColWidths = [];
  for (let i = 0; i < colCount; i += 1) {
    const wpx = cols[i]?.wpx;
    widths.push(typeof wpx === 'number' && wpx > 0 ? Math.round(wpx) : 0);
  }
  return widths;
}

// ══════════════════════════════════════════
// 源文件流水线
// ══════════════════════════════════════════

/**
 * S1: 选择源文件（只选路径，不读数据）
 */
export async function selectSourceFile(win: BrowserWindow): Promise<{
  SelectStatus: number;
  FilePath?: string;
  Message?: string;
}> {
  try {
    const result = await dialog.showOpenDialog(win, {
      title: '选择源数据文件',
      defaultPath: app.getPath('documents'),
      filters: [
        { name: 'Excel 文件', extensions: ['xls', 'xlsx'] },
        { name: 'CSV 文件', extensions: ['csv'] },
        { name: '所有文件', extensions: ['*'] },
      ],
      properties: ['openFile'],
    });

    if (result.canceled || !result.filePaths.length) {
      // 用户取消 ≠ 错误，静默返回
      return { SelectStatus: 0, Message: '' };
    }

    const filePath = result.filePaths[0];

    // 检查文件是否可访问
    try {
      await fs.promises.access(filePath, fs.constants.R_OK);
    } catch {
      return { SelectStatus: 0, Message: '文件不存在或无法访问' };
    }

    return { SelectStatus: 1, FilePath: filePath };
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : '未知错误';
    return { SelectStatus: 0, Message: `选择文件失败: ${message}` };
  }
}

// ══════════════════════════════════════════
// 模板流水线（独立于源文件）
// ══════════════════════════════════════════

/**
 * T1: 上传并加载模板文件（选择 + 读取一步完成）
 * 返回格式与原 Go 后端 TemplateResponse 兼容
 */
export async function loadTemplateFile(win: BrowserWindow): Promise<TemplateLoadResult> {
  try {
    const result = await dialog.showOpenDialog(win, {
      title: '选择目标模板文件',
      defaultPath: app.getPath('documents'),
      filters: [
        { name: 'Excel 文件', extensions: ['xls', 'xlsx'] },
        { name: '所有文件', extensions: ['*'] },
      ],
      properties: ['openFile'],
    });

    if (result.canceled || !result.filePaths.length) {
      return { LoadStatus: 0, FilePath: '', Message: '' };
    }

    const filePath = result.filePaths[0];

    const extension = path.extname(filePath).toLowerCase();
    if (extension !== '.xls' && extension !== '.xlsx') {
      return {
        LoadStatus: 0,
        FilePath: filePath,
        Message: '模板格式不支持，请选择 .xls 或 .xlsx 文件',
      };
    }

    // 检查文件可访问
    try {
      await fs.promises.access(filePath, fs.constants.R_OK);
    } catch {
      return { LoadStatus: 0, FilePath: filePath, Message: '模板文件不存在或无法访问' };
    }

    const wb = XLSX.readFile(filePath, {
      cellDates: true,
      cellNF: true,
    });

    if (!wb.SheetNames || wb.SheetNames.length === 0) {
      return { LoadStatus: 0, FilePath: filePath, Message: '模板文件为空' };
    }

    const templateSheets = wb.SheetNames.map((sheetName) => {
      const ws = wb.Sheets[sheetName];
      if (!ws) {
        return {
          SheetName: sheetName,
          Count_Columns: 0,
          Count_Lines: 0,
          Rows: [],
          Merges: [],
        };
      }

      processMergedCells(ws);

      const rawRows = XLSX.utils.sheet_to_json<string[]>(ws, {
        header: 1,
        raw: false,
        defval: '',
      });

      const colCount = rawRows.reduce((max, row) => Math.max(max, row.length), 0);
      const templateRows: TemplateRow[] = rawRows.map((row, rowIndex) => ({
        I: rowIndex,
        R: row.map((cell, colIndex) => ({
          D: cell == null ? '' : String(cell),
          I: colIndex,
        })),
      }));

      // 模板预览也保留合并信息，便于前端还原视觉
      const rowLimit = Math.min(rawRows.length, 1000);
      const merges = extractMerges(ws, rowLimit);
      const colWidths = extractColWidths(ws, colCount);

      return {
        SheetName: sheetName,
        Count_Columns: colCount,
        Count_Lines: rawRows.length,
        Rows: templateRows,
        Merges: merges,
        ColWidths: colWidths,
      };
    });

    const hasAnySheetData = templateSheets.some((sheet) => sheet.Rows.length > 0);
    if (!hasAnySheetData) {
      return { LoadStatus: 0, FilePath: filePath, Message: '模板没有可用数据' };
    }

    return {
      LoadStatus: 1,
      FilePath: filePath,
      Message: '模板加载成功',
      Template: {
        Code: wb.SheetNames[0],
        FilePath: filePath,
        Sheets: templateSheets,
      },
    };
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : '';
    if (msg.includes('password') || msg.includes('encrypt')) {
      return { LoadStatus: 0, FilePath: '', Message: '不支持加密的模板文件' };
    }
    return { LoadStatus: 0, FilePath: '', Message: `模板加载失败: ${msg}` };
  }
}
