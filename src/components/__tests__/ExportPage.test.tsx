import { fireEvent, render, screen, waitFor } from "@testing-library/react";
import { beforeEach, describe, expect, it, vi } from "vitest";
import { ExportPage } from "@/components/ExportPage";
import type { TaskDetailView, TaskIssueView, WorkspaceInfoView, WorkingCopyBackup } from "@/types";

const taskDetail: TaskDetailView = {
  task: {
    id: "task-1",
    status: "WAITING_FOR_USER",
    sourcePath: "/data/source.xlsx",
    targetPath: "/data/target.xlsx",
    workingPath: "/workspace/working.xlsx",
    outputPath: "/data/output.xlsx",
    createdAt: "2026-01-01T00:00:00.000Z",
    updatedAt: "2026-01-01T00:00:00.000Z",
    errorMessage: null,
  },
  issues: [],
  audit: [{
    id: "audit-1",
    taskId: "task-1",
    actor: "user",
    action: "match.applied",
    detailsJson: null,
    createdAt: "2026-01-01T00:00:00.000Z",
  }],
  executions: [],
};

const workspace: WorkspaceInfoView = {
  taskId: "task-1",
  dir: "/workspace",
  sourcePath: "/data/source.xlsx",
  targetPath: "/data/target.xlsx",
  sourceCopyPath: "/workspace/source.xlsx",
  targetOriginalPath: "/workspace/target-original.xlsx",
  workingCopyPath: "/workspace/working-copy.xlsx",
  createdAt: "2026-01-01T00:00:00.000Z",
  updatedAt: "2026-01-01T00:00:00.000Z",
};

const backups: WorkingCopyBackup[] = [{
  path: "/workspace/working-copy.backup-1.xlsx",
  fileName: "working-copy.backup-1.xlsx",
  createdAt: "2026-01-01T00:00:00.000Z",
  sizeBytes: 1024,
  kind: "apply",
}];

const openIssue: TaskIssueView = {
  id: "issue-1",
  taskId: "task-1",
  type: "export",
  severity: "warning",
  locationJson: null,
  description: "源表缺少学号列",
  suggestedActionsJson: null,
  status: "open",
  resolutionJson: null,
  createdAt: "2026-01-01T00:00:00.000Z",
  resolvedAt: null,
};

const createAPI = (): Record<string, ReturnType<typeof vi.fn>> => ({
  Task_Detail: vi.fn().mockResolvedValue(taskDetail),
  Task_Workspace: vi.fn().mockResolvedValue(workspace),
  Task_ListWorkingCopyBackups: vi.fn().mockResolvedValue(backups),
  Task_ExportWorkingCopy: vi.fn().mockResolvedValue({ ok: true, message: "已导出工作副本" }),
  Task_RestoreWorkingCopy: vi.fn().mockResolvedValue({ ok: true, message: "已恢复备份" }),
  Task_ResolveIssue: vi.fn().mockResolvedValue({ ok: true }),
  Task_OpenOutput: vi.fn().mockResolvedValue({ ok: true }),
});

let api: Record<string, ReturnType<typeof vi.fn>>;

beforeEach(() => {
  api = createAPI();
  Object.defineProperty(window, "electronAPI", {
    configurable: true,
    value: api,
  });
});

describe("ExportPage", () => {
  it("展示工作副本、导出结果和备份", async () => {
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    expect(await screen.findByText("导出与备份")).toBeTruthy();
    expect(screen.getByText("/workspace/working-copy.xlsx")).toBeTruthy();
    expect(screen.getByText("/data/output.xlsx")).toBeTruthy();
    expect(screen.getByText("match.applied")).toBeTruthy();
    expect(screen.getByRole("combobox")).toBeTruthy();
  });

  it("点击导出会调用工作副本导出接口并提示成功", async () => {
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    await screen.findByText("导出与备份");
    fireEvent.click(screen.getByRole("button", { name: /导出工作副本/ }));

    await waitFor(() => {
      expect(window.electronAPI?.Task_ExportWorkingCopy).toHaveBeenCalledWith({ taskId: "task-1" });
    });
    expect(await screen.findByText("已导出工作副本")).toBeTruthy();
  });

  it("导出成功后可打开文件或定位到文件夹", async () => {
    api.Task_ExportWorkingCopy.mockResolvedValue({
      ok: true,
      message: "已导出工作副本",
      outputPath: "/data/导出结果.xlsx",
    });
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    await screen.findByText("导出与备份");
    fireEvent.click(screen.getByRole("button", { name: /导出工作副本/ }));
    fireEvent.click(await screen.findByRole("button", { name: "打开文件" }));
    fireEvent.click(screen.getByRole("button", { name: "打开所在文件夹" }));

    await waitFor(() => {
      expect(api.Task_OpenOutput).toHaveBeenCalledWith({ filePath: "/data/导出结果.xlsx", reveal: false });
      expect(api.Task_OpenOutput).toHaveBeenCalledWith({ filePath: "/data/导出结果.xlsx", reveal: true });
    });
  });

  it("没有选中任务时提示先打开任务", () => {
    render(<ExportPage taskId={null} onBack={() => {}} onOpenMatch={() => {}} />);

    expect(screen.getByText("请先从任务列表打开一个任务")).toBeTruthy();
    expect(api.Task_Detail).not.toHaveBeenCalled();
  });

  it("存在待处理问题时展示并支持标记已处理", async () => {
    api.Task_Detail.mockResolvedValue({ ...taskDetail, issues: [openIssue] });
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    expect(await screen.findByText("待处理问题")).toBeTruthy();
    expect(screen.getByText(/源表缺少学号列/)).toBeTruthy();

    fireEvent.click(screen.getByRole("button", { name: "标记已处理" }));

    await waitFor(() => {
      expect(window.electronAPI?.Task_ResolveIssue).toHaveBeenCalledWith({
        taskId: "task-1",
        issueId: "issue-1",
      });
    });
    expect(await screen.findByText("已标记为处理完成")).toBeTruthy();
  });

  // 回归：导出成功会把旧 issue 置为 resolved，此时页面不应再显示“待处理问题”
  it("问题全部已处理时不再展示待处理问题区块", async () => {
    api.Task_Detail.mockResolvedValue({
      ...taskDetail,
      issues: [{ ...openIssue, status: "resolved", resolvedAt: "2026-01-02T00:00:00.000Z" }],
    });
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    expect(await screen.findByText("导出与备份")).toBeTruthy();
    expect(screen.queryByText("待处理问题")).toBeNull();
    expect(screen.queryByText(/源表缺少学号列/)).toBeNull();
    expect(screen.queryByRole("button", { name: "标记已处理" })).toBeNull();
  });

  it("没有备份和操作记录时展示空状态", async () => {
    api.Task_Detail.mockResolvedValue({ ...taskDetail, audit: [] });
    api.Task_ListWorkingCopyBackups.mockResolvedValue([]);
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    expect(await screen.findByText("还没有备份。应用处理结果后会自动生成。")).toBeTruthy();
    expect(screen.getByText("还没有操作记录")).toBeTruthy();
    expect(screen.queryByRole("combobox")).toBeNull();
  });

  it("导出失败时展示错误信息", async () => {
    api.Task_ExportWorkingCopy.mockResolvedValue({ ok: false, error: "磁盘空间不足" });
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    await screen.findByText("导出与备份");
    fireEvent.click(screen.getByRole("button", { name: /导出工作副本/ }));

    expect(await screen.findByText("磁盘空间不足")).toBeTruthy();
    expect(screen.queryByText("已导出工作副本")).toBeNull();
  });

  it("用户取消导出时不提示成功", async () => {
    api.Task_ExportWorkingCopy.mockResolvedValue({ ok: false, canceled: true });
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    await screen.findByText("导出与备份");
    fireEvent.click(screen.getByRole("button", { name: /导出工作副本/ }));

    await waitFor(() => {
      expect(api.Task_ExportWorkingCopy).toHaveBeenCalledTimes(1);
    });
    expect(screen.queryByText("已导出工作副本")).toBeNull();
  });

  it("加载任务详情失败时展示错误", async () => {
    api.Task_Detail.mockRejectedValue(new Error("读取任务失败"));
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    expect(await screen.findByText("读取任务失败")).toBeTruthy();
  });

  it("确认后恢复所选备份", async () => {
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    await screen.findByText("导出与备份");
    fireEvent.click(screen.getByRole("button", { name: "恢复所选" }));
    fireEvent.click(await screen.findByRole("button", { name: "恢复" }));

    await waitFor(() => {
      expect(window.electronAPI?.Task_RestoreWorkingCopy).toHaveBeenCalledWith({
        taskId: "task-1",
        backupPath: "/workspace/working-copy.backup-1.xlsx",
      });
    });
    expect(await screen.findByText("已恢复备份")).toBeTruthy();
  });

  it("取消确认时不恢复备份", async () => {
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    await screen.findByText("导出与备份");
    fireEvent.click(screen.getByRole("button", { name: "恢复所选" }));
    fireEvent.click(await screen.findByRole("button", { name: "取消" }));

    expect(api.Task_RestoreWorkingCopy).not.toHaveBeenCalled();
  });

  it("点击刷新会重新加载任务详情", async () => {
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    await screen.findByText("导出与备份");
    expect(api.Task_Detail).toHaveBeenCalledTimes(1);
    fireEvent.click(screen.getByRole("button", { name: /刷新/ }));

    await waitFor(() => {
      expect(api.Task_Detail).toHaveBeenCalledTimes(2);
    });
  });

  it("切换备份下拉后按所选路径恢复", async () => {
    const secondBackup: WorkingCopyBackup = {
      path: "/workspace/working-copy.backup-2.xlsx",
      fileName: "working-copy.backup-2.xlsx",
      createdAt: "2026-01-02T00:00:00.000Z",
      sizeBytes: 2048,
      kind: "before_restore",
    };
    api.Task_ListWorkingCopyBackups.mockResolvedValue([...backups, secondBackup]);
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    await screen.findByText("导出与备份");
    fireEvent.change(screen.getByRole("combobox"), { target: { value: secondBackup.path } });
    fireEvent.click(screen.getByRole("button", { name: "恢复所选" }));
    fireEvent.click(await screen.findByRole("button", { name: "恢复" }));

    await waitFor(() => {
      expect(api.Task_RestoreWorkingCopy).toHaveBeenCalledWith({
        taskId: "task-1",
        backupPath: secondBackup.path,
      });
    });
  });

  it("导出接口异常时展示错误", async () => {
    api.Task_ExportWorkingCopy.mockRejectedValue(new Error("导出进程崩溃"));
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    await screen.findByText("导出与备份");
    fireEvent.click(screen.getByRole("button", { name: /导出工作副本/ }));

    expect(await screen.findByText("导出进程崩溃")).toBeTruthy();
  });

  it("恢复失败时展示错误信息", async () => {
    api.Task_RestoreWorkingCopy.mockResolvedValue({ ok: false, error: "备份已损坏" });
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    await screen.findByText("导出与备份");
    fireEvent.click(screen.getByRole("button", { name: "恢复所选" }));
    fireEvent.click(await screen.findByRole("button", { name: "恢复" }));

    expect(await screen.findByText("备份已损坏")).toBeTruthy();
  });

  it("恢复接口异常时展示错误", async () => {
    api.Task_RestoreWorkingCopy.mockRejectedValue(new Error("恢复接口异常"));
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    await screen.findByText("导出与备份");
    fireEvent.click(screen.getByRole("button", { name: "恢复所选" }));
    fireEvent.click(await screen.findByRole("button", { name: "恢复" }));

    expect(await screen.findByText("恢复接口异常")).toBeTruthy();
  });

  it("标记已处理失败时展示错误信息", async () => {
    api.Task_Detail.mockResolvedValue({ ...taskDetail, issues: [openIssue] });
    api.Task_ResolveIssue.mockResolvedValue({ ok: false, error: "问题已被其他操作关闭" });
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    await screen.findByText("待处理问题");
    fireEvent.click(screen.getByRole("button", { name: "标记已处理" }));

    expect(await screen.findByText("问题已被其他操作关闭")).toBeTruthy();
  });

  it("标记已处理接口异常时展示错误", async () => {
    api.Task_Detail.mockResolvedValue({ ...taskDetail, issues: [openIssue] });
    api.Task_ResolveIssue.mockRejectedValue(new Error("标记接口异常"));
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    await screen.findByText("待处理问题");
    fireEvent.click(screen.getByRole("button", { name: "标记已处理" }));

    expect(await screen.findByText("标记接口异常")).toBeTruthy();
  });

  it("从未导出时展示未生成文案", async () => {
    api.Task_Detail.mockResolvedValue({
      ...taskDetail,
      task: { ...taskDetail.task, outputPath: null },
    });
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    expect(await screen.findByText("导出文件：未生成")).toBeTruthy();
    expect(screen.getByText("未导出")).toBeTruthy();
  });

  it("时间缺失或非法时按原值展示", async () => {
    api.Task_Detail.mockResolvedValue({
      ...taskDetail,
      audit: [
        { ...taskDetail.audit[0], id: "audit-empty", action: "空时间", createdAt: "" },
        { ...taskDetail.audit[0], id: "audit-bad", action: "非法时间", createdAt: "not-a-date" },
      ],
    });
    render(<ExportPage taskId="task-1" onBack={() => {}} onOpenMatch={() => {}} />);

    expect(await screen.findByText("空时间")).toBeTruthy();
    expect(screen.getByText("- · user")).toBeTruthy();
    expect(screen.getByText("not-a-date · user")).toBeTruthy();
  });
});
