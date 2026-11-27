import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import ExcelJS from "exceljs";
import { WorkspaceService, type WorkspaceInfo } from "../workspaceService";
import {
  exportWorkingCopy,
  listWorkingCopyBackups,
  pruneWorkingCopyBackups,
  restoreBackup,
  restoreLatestBackup,
} from "../workingCopyService";

const copyFileMock = vi.hoisted(() => ({ failAt: 0, calls: 0 }));

// 只替换 copyFile，其余 fs 能力保持真实，用于模拟恢复中途的写入失败
vi.mock("node:fs/promises", async (importOriginal) => {
  const actual = await importOriginal<typeof import("node:fs/promises")>();
  return {
    ...actual,
    default: actual,
    copyFile: async (...args: Parameters<typeof actual.copyFile>) => {
      copyFileMock.calls += 1;
      if (copyFileMock.failAt > 0 && copyFileMock.calls === copyFileMock.failAt) {
        throw new Error("模拟写入失败");
      }
      return actual.copyFile(...args);
    },
  };
});

let tmp: string;
let workspace: WorkspaceInfo;

const createWorkbook = async (filePath: string, value: string): Promise<void> => {
  const book = new ExcelJS.Workbook();
  book.addWorksheet("Sheet1").getCell("A1").value = value;
  await book.xlsx.writeFile(filePath);
};

const readCell = async (filePath: string, row = 1, column = 1): Promise<string> => {
  const book = new ExcelJS.Workbook();
  await book.xlsx.readFile(filePath);
  return String(book.worksheets[0].getCell(row, column).value ?? "");
};

const writeCell = async (filePath: string, value: string): Promise<void> => {
  const book = new ExcelJS.Workbook();
  await book.xlsx.readFile(filePath);
  book.worksheets[0].getCell("A1").value = value;
  await book.xlsx.writeFile(filePath);
};

beforeEach(async () => {
  tmp = await fs.mkdtemp(path.join(os.tmpdir(), "ssm-working-copy-"));
  const sourcePath = path.join(tmp, "source.xlsx");
  const targetPath = path.join(tmp, "target.xlsx");
  await createWorkbook(sourcePath, "源文件");
  await createWorkbook(targetPath, "目标原表");

  const service = new WorkspaceService(path.join(tmp, "workspaces"));
  workspace = await service.ensure("task-1", sourcePath, targetPath);
});

afterEach(async () => {
  await fs.rm(tmp, { recursive: true, force: true });
});

describe("workingCopyService", () => {
  it("导出工作副本并保持目标原表不变", async () => {
    await writeCell(workspace.workingCopyPath, "已更新");
    const outputPath = path.join(tmp, "导出.xlsx");

    const result = await exportWorkingCopy(workspace, outputPath);

    expect(result.ok).toBe(true);
    expect(await readCell(outputPath)).toBe("已更新");
    expect(await readCell(workspace.targetPath)).toBe("目标原表");
    expect(await readCell(workspace.targetOriginalPath)).toBe("目标原表");
  });

  it("拒绝覆盖源文件、目标原表或工作副本", async () => {
    const targetResult = await exportWorkingCopy(workspace, workspace.targetPath);
    expect(targetResult.ok).toBe(false);

    const sourceResult = await exportWorkingCopy(workspace, workspace.sourcePath);
    expect(sourceResult.ok).toBe(false);

    const workingResult = await exportWorkingCopy(workspace, workspace.workingCopyPath);
    expect(workingResult.ok).toBe(false);
  });

  it("恢复最近一次备份，并保留恢复前状态", async () => {
    const backupPath = path.join(workspace.dir, "working-copy.backup-1000.xlsx");
    await fs.copyFile(workspace.targetOriginalPath, backupPath);
    await writeCell(workspace.workingCopyPath, "被修改");

    const result = await restoreLatestBackup(workspace);

    expect(result.ok).toBe(true);
    expect(result.restoredFrom).toBe(backupPath);
    expect(await readCell(workspace.workingCopyPath)).toBe("目标原表");
    expect(result.safetyBackupPath && await readCell(result.safetyBackupPath)).toBe("被修改");
  });

  it("没有备份时给出明确错误", async () => {
    const result = await restoreLatestBackup(workspace);
    expect(result.ok).toBe(false);
    expect(result.error).toContain("没有可恢复的备份");
  });

  it("列出备份并可恢复指定的一次", async () => {
    const first = path.join(workspace.dir, "working-copy.backup-1000.xlsx");
    const second = path.join(workspace.dir, "working-copy.backup-2000.xlsx");
    await createWorkbook(first, "备份一");
    await createWorkbook(second, "备份二");
    await fs.utimes(first, new Date(1000), new Date(1000));
    await fs.utimes(second, new Date(2000), new Date(2000));

    const backups = await listWorkingCopyBackups(workspace);
    expect(backups.map((backup) => backup.fileName)).toEqual([
      "working-copy.backup-2000.xlsx",
      "working-copy.backup-1000.xlsx",
    ]);

    const result = await restoreBackup(workspace, first);
    expect(result.ok).toBe(true);
    expect(await readCell(workspace.workingCopyPath)).toBe("备份一");
  });

  it("拒绝恢复工作区外的文件", async () => {
    const outside = path.join(tmp, "working-copy.backup-outside.xlsx");
    await createWorkbook(outside, "外部文件");

    const result = await restoreBackup(workspace, outside);
    expect(result.ok).toBe(false);
    expect(result.error).toContain("不在当前任务工作区");
  });

  it("备份文件不可读时拒绝恢复", async () => {
    const missing = path.join(workspace.dir, "working-copy.backup-9000.xlsx");

    const result = await restoreBackup(workspace, missing);

    expect(result.ok).toBe(false);
    expect(result.error).toContain("备份文件无法读取");
  });

  it("恢复中途失败时回滚，当前工作副本保持不变", async () => {
    const backupPath = path.join(workspace.dir, "working-copy.backup-3000.xlsx");
    await createWorkbook(backupPath, "备份内容");
    await writeCell(workspace.workingCopyPath, "当前内容");

    // 第 1 次：工作副本 → 安全备份；第 2 次：备份 → 工作副本，模拟此处失败
    copyFileMock.calls = 0;
    copyFileMock.failAt = 2;

    const result = await restoreBackup(workspace, backupPath);
    copyFileMock.failAt = 0;

    expect(result.ok).toBe(false);
    expect(result.error).toContain("恢复失败");
    expect(await readCell(workspace.workingCopyPath)).toBe("当前内容");
  });

  it("清理备份时保留最新的若干个", async () => {
    for (let index = 1; index <= 5; index += 1) {
      const backupPath = path.join(workspace.dir, `working-copy.backup-${index}000.xlsx`);
      await createWorkbook(backupPath, `备份${index}`);
      await fs.utimes(backupPath, new Date(index * 1000), new Date(index * 1000));
    }

    const removed = await pruneWorkingCopyBackups(workspace, 3);

    expect(removed).toBe(2);
    expect((await listWorkingCopyBackups(workspace)).map((backup) => backup.fileName)).toEqual([
      "working-copy.backup-5000.xlsx",
      "working-copy.backup-4000.xlsx",
      "working-copy.backup-3000.xlsx",
    ]);
  });
});
