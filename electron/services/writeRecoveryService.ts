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
  operationId: string,
): Promise<void> => {
  const resolutions = await readResolutions(workspace);
  let changed = false;
  for (const sourceRow of sourceRows) {
    const record = resolutions[String(sourceRow)];
    if (!record || (!record.appliedAt && record.appliedTargetRow === undefined)) continue;
    const sameOperation = !record.appliedOperationId || record.appliedOperationId === operationId;
    if (!sameOperation) continue;
    resolutions[String(sourceRow)] = {
      ...record,
      appliedAt: undefined,
      appliedOperationId: undefined,
      appliedTargetRow: undefined,
    };
    changed = true;
  }
  if (changed) await writeJsonAtomic(resolutionsPath(workspace), resolutions);
};

export const recoverPendingWrite = async (
  workspace: WorkspaceInfo,
): Promise<PendingWriteRecovery> => {
  const journal = await readPendingWrite(workspace);
  if (!journal) return { recovered: false };

  const resolutions = await readResolutions(workspace);
  const finished = journal.sourceRows.length > 0
    && journal.sourceRows.every((sourceRow) => {
      const record = resolutions[String(sourceRow)];
      if (!record?.appliedAt) return false;
      if (record.appliedOperationId) return record.appliedOperationId === journal.operationId;
      return true;
    });

  if (finished || journal.sourceRows.length === 0) {
    await clearPendingWrite(workspace);
    return { recovered: true, action: "kept" };
  }

  const restored = await restoreBackup(workspace, journal.backupPath);
  if (!restored.ok) {
    return { recovered: true, error: restored.error ?? "工作副本回滚失败" };
  }

  await resetAppliedRows(workspace, journal.sourceRows, journal.operationId);
  await clearPendingWrite(workspace);
  return { recovered: true, action: "rolled_back" };
};
