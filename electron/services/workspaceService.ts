/**
 * 任务工作区：每个任务一份目录，所有写入只落在 working-copy。
 *
 * 目录内固定包含：
 * - source.*            源文件副本
 * - target-original.*   目标原表副本（只读参照）
 * - working-copy.*      实际写入对象
 * - task.json           文件元数据
 * - execution.jsonl     预留执行流水
 * - validation.json     预留校验结果
 */
import * as fs from "node:fs/promises";
import * as path from "node:path";
import type { MatchContext, MatchResolutionMap } from "../../shared/studentMatch";

export interface WorkspaceInfo {
  taskId: string;
  dir: string;
  sourcePath: string;
  targetPath: string;
  sourceCopyPath: string;
  targetOriginalPath: string;
  workingCopyPath: string;
  createdAt: string;
  updatedAt: string;
}

const exists = async (filePath: string): Promise<boolean> => {
  try {
    await fs.access(filePath);
    return true;
  } catch {
    return false;
  }
};

const extensionOf = (filePath: string): string => path.extname(filePath).toLowerCase() || ".xlsx";

export class WorkspaceService {
  constructor(private readonly baseDir: string) {}

  /** 首次创建或补齐缺失的工作区文件；已存在的 working-copy 不会被覆盖。 */
  async ensure(taskId: string, sourcePath: string, targetPath: string): Promise<WorkspaceInfo> {
    const dir = path.join(this.baseDir, taskId);
    await fs.mkdir(dir, { recursive: true });
    const existing = await this.read(taskId);
    const timestamp = new Date().toISOString();
    const targetExtension = extensionOf(targetPath || "target.xlsx");
    const sourceExtension = extensionOf(sourcePath || "source.xlsx");
    const info: WorkspaceInfo = {
      taskId,
      dir,
      sourcePath,
      targetPath,
      sourceCopyPath: path.join(dir, `source${sourceExtension}`),
      targetOriginalPath: path.join(dir, `target-original${targetExtension}`),
      workingCopyPath: path.join(dir, `working-copy${targetExtension}`),
      createdAt: existing?.createdAt ?? timestamp,
      updatedAt: timestamp,
    };

    const targetChanged = Boolean(existing && existing.targetPath !== targetPath);
    const sourceChanged = Boolean(existing && existing.sourcePath !== sourcePath);
    if (sourcePath && (!(await exists(info.sourceCopyPath)) || sourceChanged)) {
      await fs.copyFile(sourcePath, info.sourceCopyPath);
    }
    if (targetPath) {
      if (!(await exists(info.targetOriginalPath)) || targetChanged) {
        await fs.copyFile(targetPath, info.targetOriginalPath);
      }
      if (!(await exists(info.workingCopyPath)) || targetChanged) {
        await fs.copyFile(targetPath, info.workingCopyPath);
      }
    }

    const executionPath = path.join(dir, "execution.jsonl");
    const validationPath = path.join(dir, "validation.json");
    if (!(await exists(executionPath))) await fs.writeFile(executionPath, "", "utf8");
    if (!(await exists(validationPath))) await fs.writeFile(validationPath, "{}\n", "utf8");

    await fs.writeFile(path.join(dir, "task.json"), `${JSON.stringify(info, null, 2)}\n`, "utf8");
    return info;
  }

  async read(taskId: string): Promise<WorkspaceInfo | null> {
    try {
      const raw = await fs.readFile(path.join(this.baseDir, taskId, "task.json"), "utf8");
      return JSON.parse(raw) as WorkspaceInfo;
    } catch {
      return null;
    }
  }

  /** 删除整个任务工作区（工作副本、备份、匹配结果都在这里）。 */
  async remove(taskId: string): Promise<void> {
    await fs.rm(path.join(this.baseDir, taskId), { recursive: true, force: true });
  }

  /** 启动恢复时遍历所有任务工作区；没有 task.json 的目录会被跳过。 */
  async listTaskIds(): Promise<string[]> {
    try {
      const entries = await fs.readdir(this.baseDir, { withFileTypes: true });
      return entries.filter((entry) => entry.isDirectory()).map((entry) => entry.name);
    } catch {
      return [];
    }
  }

  async writeMatchPreview(taskId: string, data: unknown): Promise<string> {
    const filePath = path.join(this.baseDir, taskId, "match-preview.json");
    await fs.mkdir(path.dirname(filePath), { recursive: true });
    await fs.writeFile(filePath, `${JSON.stringify(data, null, 2)}\n`, "utf8");
    return filePath;
  }

  async readMatchPreview<T>(taskId: string): Promise<T | null> {
    try {
      const raw = await fs.readFile(path.join(this.baseDir, taskId, "match-preview.json"), "utf8");
      return JSON.parse(raw) as T;
    } catch {
      return null;
    }
  }

  async readMatchResolutions(taskId: string): Promise<MatchResolutionMap> {
    try {
      const raw = await fs.readFile(path.join(this.baseDir, taskId, "match-resolutions.json"), "utf8");
      return JSON.parse(raw) as MatchResolutionMap;
    } catch {
      return {};
    }
  }

  async writeMatchResolutions(taskId: string, resolutions: MatchResolutionMap): Promise<string> {
    const filePath = path.join(this.baseDir, taskId, "match-resolutions.json");
    await fs.mkdir(path.dirname(filePath), { recursive: true });
    await fs.writeFile(filePath, `${JSON.stringify(resolutions, null, 2)}\n`, "utf8");
    return filePath;
  }

  async writeMatchContext(taskId: string, context: MatchContext): Promise<string> {
    const filePath = path.join(this.baseDir, taskId, "match-context.json");
    await fs.mkdir(path.dirname(filePath), { recursive: true });
    await fs.writeFile(filePath, `${JSON.stringify(context, null, 2)}\n`, "utf8");
    return filePath;
  }

  async readMatchContext(taskId: string): Promise<MatchContext | null> {
    try {
      const raw = await fs.readFile(path.join(this.baseDir, taskId, "match-context.json"), "utf8");
      return JSON.parse(raw) as MatchContext;
    } catch {
      return null;
    }
  }
}
