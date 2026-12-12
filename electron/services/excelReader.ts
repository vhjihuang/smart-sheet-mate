import { app, BrowserWindow, dialog } from 'electron';
import * as XLSX from 'xlsx';
import * as fs from 'fs';
import * as path from 'path';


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


function processMergedCells(ws: XLSX.WorkSheet): void {
  const merges = ws['!merges'] || [];

  for (const merge of merges) {
    const originAddr = XLSX.utils.encode_cell(merge.s);
    const originCell = ws[originAddr];
    const originValue = originCell?.v ?? '';
    const originType = originCell?.t ?? 's';

    for (let r = merge.s.r; r <= merge.e.r; r++) {
      for (let c = merge.s.c; c <= merge.e.c; c++) {
        if (r === merge.s.r && c === merge.s.c) continue;
        const addr = XLSX.utils.encode_cell({ r, c });
        const copiedCell: XLSX.CellObject = { v: originValue, t: originType };
        if (originCell?.w !== undefined) copiedCell.w = originCell.w;
        if (originCell?.z !== undefined) copiedCell.z = originCell.z;
        ws[addr] = copiedCell;
      }
    }
  }
}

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

function extractColWidths(ws: XLSX.WorkSheet, colCount: number): ColWidths {
  const cols = ws['!cols'] || [];
  const widths: ColWidths = [];
  for (let i = 0; i < colCount; i += 1) {
    const wpx = cols[i]?.wpx;
    widths.push(typeof wpx === 'number' && wpx > 0 ? Math.round(wpx) : 0);
  }
  return widths;
}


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
      return { SelectStatus: 0, Message: '' };
    }

    const filePath = result.filePaths[0];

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
    const loadErrorMessage = err instanceof Error ? err.message : '';
    if (loadErrorMessage.includes('password') || loadErrorMessage.includes('encrypt')) {
      return { LoadStatus: 0, FilePath: '', Message: '不支持加密的模板文件' };
    }
    return { LoadStatus: 0, FilePath: '', Message: `模板加载失败: ${loadErrorMessage}` };
  }
}
