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

const SAFE_TASK_ID_PATTERN = /^[A-Za-z0-9._-]+$/;

const resolveTaskDirectory = (baseDir: string, taskId: string): string => {
  if (!taskId || taskId === "." || taskId === ".." || !SAFE_TASK_ID_PATTERN.test(taskId)) {
    throw new Error(`无效的任务标识：${taskId}`);
  }
  const resolvedBase = path.resolve(baseDir);
  const resolvedTarget = path.resolve(resolvedBase, taskId);
  if (!resolvedTarget.startsWith(`${resolvedBase}${path.sep}`)) {
    throw new Error(`任务工作区路径越界：${taskId}`);
  }
  return resolvedTarget;
};

export class WorkspaceService {
  constructor(private readonly baseDir: string) {}

  async ensure(taskId: string, sourcePath: string, targetPath: string): Promise<WorkspaceInfo> {
    const dir = resolveTaskDirectory(this.baseDir, taskId);
    await fs.mkdir(dir, { recursive: true });
    const existing = await this.read(taskId);
    const timestamp = new Date().toISOString();
    const targetExtension = extensionOf(targetPath || "target.xlsx");
    const sourceExtension = extensionOf(sourcePath || "source.xlsx");
    const workspaceInfo: WorkspaceInfo = {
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
    if (sourcePath && (!(await exists(workspaceInfo.sourceCopyPath)) || sourceChanged)) {
      await fs.copyFile(sourcePath, workspaceInfo.sourceCopyPath);
    }
    if (targetPath) {
      if (!(await exists(workspaceInfo.targetOriginalPath)) || targetChanged) {
        await fs.copyFile(targetPath, workspaceInfo.targetOriginalPath);
      }
      if (!(await exists(workspaceInfo.workingCopyPath)) || targetChanged) {
        await fs.copyFile(targetPath, workspaceInfo.workingCopyPath);
      }
    }

    const executionPath = path.join(dir, "execution.jsonl");
    const validationPath = path.join(dir, "validation.json");
    if (!(await exists(executionPath))) await fs.writeFile(executionPath, "", "utf8");
    if (!(await exists(validationPath))) await fs.writeFile(validationPath, "{}\n", "utf8");

    await fs.writeFile(path.join(dir, "task.json"), `${JSON.stringify(workspaceInfo, null, 2)}\n`, "utf8");
    return workspaceInfo;
  }

  async read(taskId: string): Promise<WorkspaceInfo | null> {
    try {
      const dir = resolveTaskDirectory(this.baseDir, taskId);
      const raw = await fs.readFile(path.join(dir, "task.json"), "utf8");
      return JSON.parse(raw) as WorkspaceInfo;
    } catch {
      return null;
    }
  }

  async remove(taskId: string): Promise<void> {
    const dir = resolveTaskDirectory(this.baseDir, taskId);
    await fs.rm(dir, { recursive: true, force: true });
  }

  async listTaskIds(): Promise<string[]> {
    try {
      const entries = await fs.readdir(this.baseDir, { withFileTypes: true });
      return entries.filter((entry) => entry.isDirectory()).map((entry) => entry.name);
    } catch {
      return [];
    }
  }

  async writeMatchPreview(taskId: string, data: unknown): Promise<string> {
    const dir = resolveTaskDirectory(this.baseDir, taskId);
    const filePath = path.join(dir, "match-preview.json");
    await fs.mkdir(path.dirname(filePath), { recursive: true });
    await fs.writeFile(filePath, `${JSON.stringify(data, null, 2)}\n`, "utf8");
    return filePath;
  }

  async readMatchPreview<T>(taskId: string): Promise<T | null> {
    try {
      const dir = resolveTaskDirectory(this.baseDir, taskId);
      const raw = await fs.readFile(path.join(dir, "match-preview.json"), "utf8");
      return JSON.parse(raw) as T;
    } catch {
      return null;
    }
  }

  async readMatchResolutions(taskId: string): Promise<MatchResolutionMap> {
    try {
      const dir = resolveTaskDirectory(this.baseDir, taskId);
      const raw = await fs.readFile(path.join(dir, "match-resolutions.json"), "utf8");
      return JSON.parse(raw) as MatchResolutionMap;
    } catch {
      return {};
    }
  }

  async writeMatchResolutions(taskId: string, resolutions: MatchResolutionMap): Promise<string> {
    const dir = resolveTaskDirectory(this.baseDir, taskId);
    const filePath = path.join(dir, "match-resolutions.json");
    await fs.mkdir(path.dirname(filePath), { recursive: true });
    await fs.writeFile(filePath, `${JSON.stringify(resolutions, null, 2)}\n`, "utf8");
    return filePath;
  }

  async writeMatchContext(taskId: string, context: MatchContext): Promise<string> {
    const dir = resolveTaskDirectory(this.baseDir, taskId);
    const filePath = path.join(dir, "match-context.json");
    await fs.mkdir(path.dirname(filePath), { recursive: true });
    await fs.writeFile(filePath, `${JSON.stringify(context, null, 2)}\n`, "utf8");
    return filePath;
  }

  async readMatchContext(taskId: string): Promise<MatchContext | null> {
    try {
      const dir = resolveTaskDirectory(this.baseDir, taskId);
      const raw = await fs.readFile(path.join(dir, "match-context.json"), "utf8");
      return JSON.parse(raw) as MatchContext;
    } catch {
      return null;
    }
  }
}
