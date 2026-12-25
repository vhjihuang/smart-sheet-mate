import { app, BrowserWindow, dialog, type FileFilter } from 'electron';
import * as fs from 'fs';
import * as path from 'path';

export interface SourceSelectResult {
  SelectStatus: number;
  FilePath?: string;
  Message?: string;
}

export interface TemplateLoadResult {
  LoadStatus: number;
  FilePath: string;
  Message: string;
}

interface PickFileOptions {
  title: string;
  filters: FileFilter[];
  allowedExtensions?: string[];
  unsupportedExtensionMessage?: string;
  unreadableMessage: string;
  errorPrefix: string;
}

type PickFileOutcome =
  | { ok: true; filePath: string }
  | { ok: false; filePath: string; message: string };

async function pickReadableFile(
  win: BrowserWindow,
  options: PickFileOptions,
): Promise<PickFileOutcome> {
  try {
    const result = await dialog.showOpenDialog(win, {
      title: options.title,
      defaultPath: app.getPath('documents'),
      filters: options.filters,
      properties: ['openFile'],
    });
    if (result.canceled || !result.filePaths.length) {
      return { ok: false, filePath: '', message: '' };
    }

    const filePath = result.filePaths[0];
    if (options.allowedExtensions) {
      const extension = path.extname(filePath).toLowerCase();
      if (!options.allowedExtensions.includes(extension)) {
        return {
          ok: false,
          filePath,
          message: options.unsupportedExtensionMessage ?? '文件格式不支持',
        };
      }
    }

    try {
      await fs.promises.access(filePath, fs.constants.R_OK);
    } catch {
      return { ok: false, filePath, message: options.unreadableMessage };
    }

    return { ok: true, filePath };
  } catch (error: unknown) {
    const message = error instanceof Error ? error.message : '未知错误';
    return { ok: false, filePath: '', message: `${options.errorPrefix}: ${message}` };
  }
}

export async function selectSourceFile(win: BrowserWindow): Promise<SourceSelectResult> {
  const outcome = await pickReadableFile(win, {
    title: '选择源数据文件',
    filters: [
      { name: 'Excel 文件', extensions: ['xls', 'xlsx'] },
      { name: 'CSV 文件', extensions: ['csv'] },
      { name: '所有文件', extensions: ['*'] },
    ],
    unreadableMessage: '文件不存在或无法访问',
    errorPrefix: '选择文件失败',
  });
  return outcome.ok
    ? { SelectStatus: 1, FilePath: outcome.filePath }
    : { SelectStatus: 0, Message: outcome.message };
}

export async function loadTemplateFile(win: BrowserWindow): Promise<TemplateLoadResult> {
  const outcome = await pickReadableFile(win, {
    title: '选择目标模板文件',
    filters: [
      { name: 'Excel 文件', extensions: ['xls', 'xlsx'] },
      { name: '所有文件', extensions: ['*'] },
    ],
    allowedExtensions: ['.xls', '.xlsx'],
    unsupportedExtensionMessage: '模板格式不支持，请选择 .xls 或 .xlsx 文件',
    unreadableMessage: '模板文件不存在或无法访问',
    errorPrefix: '模板选择失败',
  });
  return outcome.ok
    ? { LoadStatus: 1, FilePath: outcome.filePath, Message: '模板已选择' }
    : { LoadStatus: 0, FilePath: outcome.filePath, Message: outcome.message };
}
