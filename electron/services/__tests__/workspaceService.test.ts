import { afterEach, beforeEach, describe, expect, it } from "vitest";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import ExcelJS from "exceljs";
import { WorkspaceService } from "../workspaceService";

let tempDirectory: string;
let service: WorkspaceService;
let sourcePath: string;
let targetPath: string;

const createWorkbook = async (filePath: string, value: string): Promise<void> => {
  const book = new ExcelJS.Workbook();
  book.addWorksheet("Sheet1").getCell("A1").value = value;
  await book.xlsx.writeFile(filePath);
};

const readCell = async (filePath: string): Promise<string> => {
  const book = new ExcelJS.Workbook();
  await book.xlsx.readFile(filePath);
  return String(book.worksheets[0].getCell("A1").value ?? "");
};

beforeEach(async () => {
  tempDirectory = await fs.mkdtemp(path.join(os.tmpdir(), "ssm-workspace-"));
  service = new WorkspaceService(path.join(tempDirectory, "workspaces"));
  sourcePath = path.join(tempDirectory, "source.xlsx");
  targetPath = path.join(tempDirectory, "target.xlsx");
  await createWorkbook(sourcePath, "源文件");
  await createWorkbook(targetPath, "目标原表");
});

afterEach(async () => {
  await fs.rm(tempDirectory, { recursive: true, force: true });
});

describe("WorkspaceService", () => {
  it("创建工作区并复制源文件、目标原表和工作副本", async () => {
    const workspaceInfo = await service.ensure("task-1", sourcePath, targetPath);

    expect(await readCell(workspaceInfo.sourceCopyPath)).toBe("源文件");
    expect(await readCell(workspaceInfo.targetOriginalPath)).toBe("目标原表");
    expect(await readCell(workspaceInfo.workingCopyPath)).toBe("目标原表");
    expect(await readCell(targetPath)).toBe("目标原表");

    const manifest = JSON.parse(await fs.readFile(path.join(workspaceInfo.dir, "task.json"), "utf8"));
    expect(manifest.taskId).toBe("task-1");
    expect(manifest.workingCopyPath).toBe(workspaceInfo.workingCopyPath);

    expect(await fs.readFile(path.join(workspaceInfo.dir, "execution.jsonl"), "utf8")).toBe("");
    expect(JSON.parse(await fs.readFile(path.join(workspaceInfo.dir, "validation.json"), "utf8"))).toEqual({});
  });

  it("写入工作副本不会修改目标原表，重复 ensure 也不会覆盖工作副本", async () => {
    const workspaceInfo = await service.ensure("task-1", sourcePath, targetPath);

    const workingBook = new ExcelJS.Workbook();
    await workingBook.xlsx.readFile(workspaceInfo.workingCopyPath);
    workingBook.worksheets[0].getCell("A1").value = "已更新";
    await workingBook.xlsx.writeFile(workspaceInfo.workingCopyPath);

    await service.ensure("task-1", sourcePath, targetPath);

    expect(await readCell(workspaceInfo.workingCopyPath)).toBe("已更新");
    expect(await readCell(workspaceInfo.targetOriginalPath)).toBe("目标原表");
    expect(await readCell(targetPath)).toBe("目标原表");
  });

  it("目标文件变化时会重建工作副本", async () => {
    const workspaceInfo = await service.ensure("task-1", sourcePath, targetPath);
    const nextTarget = path.join(tempDirectory, "target-v2.xlsx");
    await createWorkbook(nextTarget, "目标原表V2");

    await service.ensure("task-1", sourcePath, nextTarget);

    expect(await readCell(workspaceInfo.workingCopyPath)).toBe("目标原表V2");
  });

  it("能保存并读取匹配预览", async () => {
    await service.ensure("task-1", sourcePath, targetPath);
    await service.writeMatchPreview("task-1", { summary: { matchedCount: 2 } });

    await expect(service.readMatchPreview<{ summary: { matchedCount: number } }>("task-1"))
      .resolves.toMatchObject({ summary: { matchedCount: 2 } });
  });

  it("能保存并读取人工匹配处理结果", async () => {
    await service.ensure("task-1", sourcePath, targetPath);
    await service.writeMatchResolutions("task-1", {
      "2": { sourceRow: 2, action: "choose", targetRow: 4, updatedAt: "2026-01-01T00:00:00.000Z" },
    });

    const resolutions = await service.readMatchResolutions("task-1");
    expect(resolutions["2"]).toMatchObject({ action: "choose", targetRow: 4 });
  });

  it("拒绝包含路径穿越字符的任务标识", async () => {
    await expect(service.ensure("../escape", sourcePath, targetPath)).rejects.toThrow("无效的任务标识");
    await expect(service.remove("../escape")).rejects.toThrow("无效的任务标识");
    await expect(service.read("../escape")).resolves.toBeNull();
  });
});
