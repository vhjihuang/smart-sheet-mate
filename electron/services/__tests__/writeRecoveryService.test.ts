import { afterEach, beforeEach, describe, expect, it } from "vitest";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import ExcelJS from "exceljs";
import { WorkspaceService, type WorkspaceInfo } from "../workspaceService";
import {
  PENDING_WRITE_FILE,
  readPendingWrite,
  recoverPendingWrite,
  writePendingWrite,
} from "../writeRecoveryService";

let tempDirectory: string;
let workspace: WorkspaceInfo;

const createWorkbook = async (filePath: string, value: string): Promise<void> => {
  const book = new ExcelJS.Workbook();
  book.addWorksheet("Sheet1").getCell("A1").value = value;
  await book.xlsx.writeFile(filePath);
};

const writeCell = async (filePath: string, value: string): Promise<void> => {
  const book = new ExcelJS.Workbook();
  await book.xlsx.readFile(filePath);
  book.worksheets[0].getCell("A1").value = value;
  await book.xlsx.writeFile(filePath);
};

const readCell = async (filePath: string): Promise<string> => {
  const book = new ExcelJS.Workbook();
  await book.xlsx.readFile(filePath);
  return String(book.worksheets[0].getCell("A1").value ?? "");
};

const writeResolutions = async (value: unknown): Promise<void> => {
  await fs.writeFile(
    path.join(workspace.dir, "match-resolutions.json"),
    JSON.stringify(value, null, 2),
    "utf8",
  );
};

const readResolutions = async (): Promise<Record<string, { appliedAt?: string }>> => {
  const raw = await fs.readFile(path.join(workspace.dir, "match-resolutions.json"), "utf8");
  return JSON.parse(raw) as Record<string, { appliedAt?: string }>;
};

beforeEach(async () => {
  tempDirectory = await fs.mkdtemp(path.join(os.tmpdir(), "ssm-write-recovery-"));
  const sourcePath = path.join(tempDirectory, "source.xlsx");
  const targetPath = path.join(tempDirectory, "target.xlsx");
  await createWorkbook(sourcePath, "源文件");
  await createWorkbook(targetPath, "目标原表");
  const service = new WorkspaceService(path.join(tempDirectory, "workspaces"));
  workspace = await service.ensure("task-1", sourcePath, targetPath);
});

afterEach(async () => {
  await fs.rm(tempDirectory, { recursive: true, force: true });
});

describe("writeRecoveryService", () => {
  it("处理结果未落盘时回滚工作副本并清理日志", async () => {
    const backupPath = path.join(workspace.dir, "working-copy.backup-1000.xlsx");
    await createWorkbook(backupPath, "备份值");
    await writeCell(workspace.workingCopyPath, "半写入");
    await writeResolutions({
      "2": { sourceRow: 2, action: "new", updatedAt: "2026-01-01T00:00:00.000Z" },
    });
    await writePendingWrite(workspace, {
      operationId: "op-1",
      backupPath,
      sourceRows: [2],
      startedAt: "2026-01-01T00:00:00.000Z",
    });

    const result = await recoverPendingWrite(workspace);

    expect(result).toEqual({ recovered: true, action: "rolled_back" });
    expect(await readCell(workspace.workingCopyPath)).toBe("备份值");
    expect(await readPendingWrite(workspace)).toBeNull();
    expect((await readResolutions())["2"].appliedAt).toBeUndefined();
  });

  it("处理结果已落盘时保留文件，只清理日志", async () => {
    const backupPath = path.join(workspace.dir, "working-copy.backup-1000.xlsx");
    await createWorkbook(backupPath, "备份值");
    await writeCell(workspace.workingCopyPath, "已完成写入");
    await writeResolutions({
      "2": {
        sourceRow: 2,
        action: "new",
        updatedAt: "2026-01-01T00:00:00.000Z",
        appliedAt: "2026-01-01T00:01:00.000Z",
      },
    });
    await writePendingWrite(workspace, {
      operationId: "op-2",
      backupPath,
      sourceRows: [2],
      startedAt: "2026-01-01T00:00:00.000Z",
    });

    const result = await recoverPendingWrite(workspace);

    expect(result).toEqual({ recovered: true, action: "kept" });
    expect(await readCell(workspace.workingCopyPath)).toBe("已完成写入");
    expect(await readPendingWrite(workspace)).toBeNull();
  });

  it("没有日志时不执行恢复", async () => {
    const result = await recoverPendingWrite(workspace);
    expect(result).toEqual({ recovered: false });
    await expect(fs.access(path.join(workspace.dir, PENDING_WRITE_FILE))).rejects.toThrow();
  });
});
