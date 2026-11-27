/**
 * 工作副本导出与恢复。
 *
 * 导出只复制工作副本，不重新解释数据；复制前后都校验文件可读且字节一致。
 * 恢复会先备份当前工作副本，避免用户误操作后无法回退。
 */
import * as fs from "node:fs/promises";
import * as path from "node:path";
import { createHash } from "node:crypto";
import * as XLSX from "xlsx";
import type { WorkspaceInfo } from "./workspaceService";
import type {
  WorkingCopyBackup,
  WorkingCopyExportResult,
  WorkingCopyRestoreResult,
} from "../../shared/studentMatch";

const BACKUP_PREFIX = "working-copy.backup-";
const SAFETY_PREFIX = "working-copy.before-restore-";
/** 每个任务最多保留的备份数量，避免长期使用后无限增长。 */
const MAX_BACKUPS = 20;

const verifyReadable = async (filePath: string): Promise<void> => {
  const buffer = await fs.readFile(filePath);
  const workbook = XLSX.read(buffer, { type: "buffer" });
  if (!workbook.SheetNames.length) throw new Error("文件没有可读取的工作表");
};

const sha256 = (buffer: Buffer): string => createHash("sha256").update(buffer).digest("hex");

const isBackupName = (fileName: string, extension: string): boolean => (
  (fileName.startsWith(BACKUP_PREFIX) || fileName.startsWith(SAFETY_PREFIX))
  && fileName.toLowerCase().endsWith(extension)
);

export const listWorkingCopyBackups = async (
  workspace: WorkspaceInfo,
): Promise<WorkingCopyBackup[]> => {
  const extension = path.extname(workspace.workingCopyPath).toLowerCase();
  let files: string[];
  try {
    files = await fs.readdir(workspace.dir);
  } catch {
    return [];
  }

  const entries = await Promise.all(files
    .filter((file) => isBackupName(file, extension))
    .map(async (file) => {
      const filePath = path.join(workspace.dir, file);
      const stat = await fs.stat(filePath).catch(() => null);
      if (!stat) return null;
      return {
        path: filePath,
        fileName: file,
        createdAt: new Date(stat.mtimeMs).toISOString(),
        sizeBytes: stat.size,
        kind: file.startsWith(BACKUP_PREFIX) ? "apply" as const : "before_restore" as const,
      };
    }));

  return entries
    .filter((entry): entry is WorkingCopyBackup => entry != null)
    .sort((a, b) => b.createdAt.localeCompare(a.createdAt));
};

/** 删除超出保留数量的旧备份；最新备份永远保留。 */
export const pruneWorkingCopyBackups = async (
  workspace: WorkspaceInfo,
  keep = MAX_BACKUPS,
): Promise<number> => {
  const backups = await listWorkingCopyBackups(workspace);
  if (backups.length <= keep) return 0;
  const removable = backups.slice(keep);
  let removed = 0;
  for (const backup of removable) {
    try {
      await fs.rm(backup.path, { force: true });
      removed += 1;
    } catch {
      // 单个备份删除失败不影响后续写入
    }
  }
  return removed;
};

export const exportWorkingCopy = async (
  workspace: WorkspaceInfo,
  outputPath: string,
): Promise<WorkingCopyExportResult> => {
  const resolvedOutput = path.resolve(outputPath);
  const protectedPaths = new Set([
    path.resolve(workspace.targetPath),
    path.resolve(workspace.sourcePath),
    path.resolve(workspace.workingCopyPath),
  ].filter(Boolean));

  if (protectedPaths.has(resolvedOutput)) {
    return { ok: false, error: "不能覆盖源文件、目标原表或工作副本，请选择其他位置" };
  }

  try {
    await verifyReadable(workspace.workingCopyPath);
    const sourceBuffer = await fs.readFile(workspace.workingCopyPath);
    const targetHashBefore = workspace.targetPath
      ? sha256(await fs.readFile(workspace.targetPath))
      : "";

    await fs.copyFile(workspace.workingCopyPath, resolvedOutput);
    const outputBuffer = await fs.readFile(resolvedOutput);
    if (!sourceBuffer.equals(outputBuffer)) {
      return { ok: false, error: "导出文件校验失败，写入内容与工作副本不一致" };
    }

    const targetHashAfter = workspace.targetPath
      ? sha256(await fs.readFile(workspace.targetPath))
      : "";
    if (targetHashBefore !== targetHashAfter) {
      return { ok: false, error: "目标原表在导出期间发生变化，请重新检查任务" };
    }

    return {
      ok: true,
      outputPath: resolvedOutput,
      message: `已导出工作副本：${path.basename(resolvedOutput)}`,
    };
  } catch (error) {
    const code = (error as NodeJS.ErrnoException)?.code;
    if (code === "EACCES" || code === "EPERM") {
      return {
        ok: false,
        error: `没有权限写入「${path.dirname(resolvedOutput)}」。若该目录在桌面或文稿下，请先在“系统设置 → 隐私与安全性 → 文件与文件夹”里允许本应用访问，或改为导出到“下载”目录；文件已在 Excel/WPS 中打开时请先关闭`,
      };
    }
    if (code === "EBUSY") {
      return {
        ok: false,
        error: "导出文件正被其他程序占用，请关闭 Excel/WPS 后重试",
      };
    }
    if (code === "ENOENT") {
      return {
        ok: false,
        error: "所选目录不存在，请重新选择导出位置",
      };
    }
    return {
      ok: false,
      error: `导出失败：${error instanceof Error ? error.message : String(error)}`,
    };
  }
};

export const restoreBackup = async (
  workspace: WorkspaceInfo,
  backupPath: string,
): Promise<WorkingCopyRestoreResult> => {
  const resolved = path.resolve(backupPath);
  const extension = path.extname(workspace.workingCopyPath).toLowerCase();
  const fileName = path.basename(resolved);

  if (path.dirname(resolved) !== path.resolve(workspace.dir) || !isBackupName(fileName, extension)) {
    return { ok: false, error: "备份文件不在当前任务工作区，已拒绝恢复" };
  }

  try {
    await verifyReadable(resolved);
  } catch {
    return { ok: false, error: "备份文件无法读取，已拒绝恢复" };
  }

  const safetyBackupPath = path.join(
    workspace.dir,
    `${SAFETY_PREFIX}${Date.now()}${extension}`,
  );

  try {
    await fs.copyFile(workspace.workingCopyPath, safetyBackupPath);
    await fs.copyFile(resolved, workspace.workingCopyPath);
    await verifyReadable(workspace.workingCopyPath);
    await pruneWorkingCopyBackups(workspace).catch(() => undefined);
    return {
      ok: true,
      restoredFrom: resolved,
      safetyBackupPath,
      message: `已恢复备份：${fileName}；当前状态也已另存备份`,
    };
  } catch (error) {
    // 恢复失败时把恢复前的状态再放回去
    await fs.copyFile(safetyBackupPath, workspace.workingCopyPath).catch(() => undefined);
    return {
      ok: false,
      error: `恢复失败：${error instanceof Error ? error.message : String(error)}`,
      safetyBackupPath,
    };
  }
};

export const restoreLatestBackup = async (
  workspace: WorkspaceInfo,
): Promise<WorkingCopyRestoreResult> => {
  const backups = await listWorkingCopyBackups(workspace);
  const latest = backups.find((backup) => backup.kind === "apply");
  if (!latest) return { ok: false, error: "没有可恢复的备份" };
  return restoreBackup(workspace, latest.path);
};
