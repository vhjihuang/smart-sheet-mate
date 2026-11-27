/**
 * 工作副本写入日志：用于在进程崩溃后判断是否需要回滚。
 *
 * 写入工作副本前先落一份 pending-write.json，记录本次操作要标记的行和写入前备份。
 * - 崩溃发生在写入之后、处理结果保存之前：备份仍在，回滚工作副本；
 * - 崩溃发生在处理结果保存之后、日志清理之前：按 appliedAt 判断已完成，保留文件。
 */
import * as fs from "node:fs/promises";
import * as path from "node:path";
import type { WorkspaceInfo } from "./workspaceService";
import { restoreBackup } from "./workingCopyService";
import type { MatchResolutionMap } from "../../shared/studentMatch";

export const PENDING_WRITE_FILE = "pending-write.json";

export interface PendingWriteJournal {
  operationId: string;
  backupPath: string;
  sourceRows: number[];
  startedAt: string;
}

export interface PendingWriteRecovery {
  recovered: boolean;
  action?: "kept" | "rolled_back";
  error?: string;
}

const journalPath = (workspace: WorkspaceInfo): string => (
  path.join(workspace.dir, PENDING_WRITE_FILE)
);

const resolutionsPath = (workspace: WorkspaceInfo): string => (
  path.join(workspace.dir, "match-resolutions.json")
);

const writeJsonAtomic = async (filePath: string, value: unknown): Promise<void> => {
  const tempPath = `${filePath}.tmp`;
  await fs.writeFile(tempPath, `${JSON.stringify(value, null, 2)}\n`, "utf8");
  await fs.rename(tempPath, filePath);
};

export const writePendingWrite = async (
  workspace: WorkspaceInfo,
  journal: PendingWriteJournal,
): Promise<void> => {
  await writeJsonAtomic(journalPath(workspace), journal);
};

export const readPendingWrite = async (
  workspace: WorkspaceInfo,
): Promise<PendingWriteJournal | null> => {
  try {
    const raw = await fs.readFile(journalPath(workspace), "utf8");
    const parsed = JSON.parse(raw) as PendingWriteJournal;
    if (!parsed || typeof parsed.backupPath !== "string" || !Array.isArray(parsed.sourceRows)) {
      return null;
    }
    return parsed;
  } catch {
    return null;
  }
};

export const clearPendingWrite = async (workspace: WorkspaceInfo): Promise<void> => {
  await fs.rm(journalPath(workspace), { force: true });
};

const readResolutions = async (workspace: WorkspaceInfo): Promise<MatchResolutionMap> => {
  try {
    const raw = await fs.readFile(resolutionsPath(workspace), "utf8");
    return JSON.parse(raw) as MatchResolutionMap;
  } catch {
    return {};
  }
};

const resetAppliedRows = async (
  workspace: WorkspaceInfo,
  sourceRows: number[],
): Promise<void> => {
  const resolutions = await readResolutions(workspace);
  let changed = false;
  for (const sourceRow of sourceRows) {
    const record = resolutions[String(sourceRow)];
    if (!record || (!record.appliedAt && record.appliedTargetRow === undefined)) continue;
    resolutions[String(sourceRow)] = {
      ...record,
      appliedAt: undefined,
      appliedTargetRow: undefined,
    };
    changed = true;
  }
  if (changed) await writeJsonAtomic(resolutionsPath(workspace), resolutions);
};

/** 应用前检查遗留日志；返回 recovered=false 表示没有待恢复操作。 */
export const recoverPendingWrite = async (
  workspace: WorkspaceInfo,
): Promise<PendingWriteRecovery> => {
  const journal = await readPendingWrite(workspace);
  if (!journal) return { recovered: false };

  const resolutions = await readResolutions(workspace);
  const finished = journal.sourceRows.length > 0
    && journal.sourceRows.every((sourceRow) => Boolean(resolutions[String(sourceRow)]?.appliedAt));

  if (finished || journal.sourceRows.length === 0) {
    await clearPendingWrite(workspace);
    return { recovered: true, action: "kept" };
  }

  const restored = await restoreBackup(workspace, journal.backupPath);
  if (!restored.ok) {
    return { recovered: true, error: restored.error ?? "工作副本回滚失败" };
  }

  // 文件已回滚，之前未保存成功的 appliedAt 也要撤销，允许重新应用
  await resetAppliedRows(workspace, journal.sourceRows);
  await clearPendingWrite(workspace);
  return { recovered: true, action: "rolled_back" };
};
