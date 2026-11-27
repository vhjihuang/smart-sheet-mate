import { fireEvent, render, screen, waitFor } from "@testing-library/react";
import { beforeEach, describe, expect, it, vi } from "vitest";
import { TaskListPage } from "@/components/TaskListPage";
import type { TaskView } from "@/types";

const tasks: TaskView[] = [
  {
    id: "task-1",
    status: "WAITING_FOR_USER",
    sourcePath: "/data/source.xlsx",
    targetPath: "/data/target.xlsx",
    workingPath: "/workspace/working.xlsx",
    outputPath: null,
    createdAt: "2026-01-01T00:00:00.000Z",
    updatedAt: "2026-01-01T00:00:00.000Z",
    errorMessage: null,
  },
  {
    id: "task-2",
    status: "EXPORTED",
    sourcePath: "/data/source2.xlsx",
    targetPath: "/data/target2.xlsx",
    workingPath: "/workspace/working2.xlsx",
    outputPath: "/data/output2.xlsx",
    createdAt: "2026-01-02T00:00:00.000Z",
    updatedAt: "2026-01-02T00:00:00.000Z",
    errorMessage: null,
  },
];

beforeEach(() => {
  Object.defineProperty(window, "electronAPI", {
    configurable: true,
    value: {
      Task_List: vi.fn().mockResolvedValue(tasks),
      Task_Delete: vi.fn().mockResolvedValue({ ok: true }),
    },
  });
});

const renderPage = (onOpenTask = vi.fn(), onTaskDeleted?: (taskId: string) => void) => render(
  <TaskListPage
    refreshKey={0}
    onNewTask={() => {}}
    onOpenTask={onOpenTask}
    onOpenMatch={() => {}}
    onOpenExport={() => {}}
    onTaskDeleted={onTaskDeleted}
  />,
);

describe("TaskListPage", () => {
  it("用文件名展示任务并支持打开工作台", async () => {
    const onOpenTask = vi.fn();
    renderPage(onOpenTask);

    expect(await screen.findByText("source.xlsx")).toBeTruthy();
    expect(screen.getByText("等待你处理")).toBeTruthy();
    fireEvent.click(screen.getAllByRole("button", { name: /工作台/ })[0]);
    expect(onOpenTask).toHaveBeenCalledWith("task-1");
  });

  it("可以按状态筛选", async () => {
    renderPage();

    expect(await screen.findByText("source2.xlsx")).toBeTruthy();
    fireEvent.change(screen.getByLabelText("按状态筛选"), { target: { value: "exported" } });
    expect(screen.queryByText("source.xlsx")).toBeNull();
    expect(screen.getByText("source2.xlsx")).toBeTruthy();
  });

  it("搜索支持中文状态文案", async () => {
    renderPage();

    expect(await screen.findByText("source.xlsx")).toBeTruthy();
    fireEvent.change(screen.getByLabelText("搜索任务"), { target: { value: "等待你处理" } });
    expect(screen.getByText("source.xlsx")).toBeTruthy();
    expect(screen.queryByText("source2.xlsx")).toBeNull();
  });

  it("失败任务显示继续处理入口", async () => {
    const failed: TaskView = { ...tasks[0], id: "task-3", status: "FAILED" };
    vi.mocked(window.electronAPI!.Task_List!).mockResolvedValueOnce([failed]);

    renderPage();

    expect(await screen.findByRole("button", { name: /继续处理/ })).toBeTruthy();
  });

  it("确认后删除任务并从列表移除", async () => {
    const onTaskDeleted = vi.fn();
    renderPage(vi.fn(), onTaskDeleted);

    expect(await screen.findByText("source.xlsx")).toBeTruthy();
    fireEvent.click(screen.getAllByLabelText("更多操作")[0]);
    fireEvent.click(screen.getAllByRole("button", { name: "删除任务" })[0]);
    expect(await screen.findByText("删除任务？")).toBeTruthy();
    fireEvent.click(screen.getByRole("button", { name: "删除" }));

    expect(window.electronAPI?.Task_Delete).toHaveBeenCalledWith({ taskId: "task-1" });
    await waitFor(() => expect(onTaskDeleted).toHaveBeenCalledWith("task-1"));
    expect(screen.queryByText("source.xlsx")).toBeNull();
  });
});
