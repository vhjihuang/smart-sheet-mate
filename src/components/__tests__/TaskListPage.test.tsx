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

describe("TaskListPage", () => {
  it("展示任务并支持打开工作台", async () => {
    const onOpenTask = vi.fn();
    render(
      <TaskListPage
        refreshKey={0}
        onNewTask={() => {}}
        onOpenTask={onOpenTask}
        onOpenMatch={() => {}}
        onOpenExport={() => {}}
      />,
    );

    expect(await screen.findByText("task-1")).toBeTruthy();
    expect(screen.getByText("等待人工")).toBeTruthy();
    fireEvent.click(screen.getAllByRole("button", { name: /工作台/ })[0]);
    expect(onOpenTask).toHaveBeenCalledWith("task-1");
  });

  it("可以按状态筛选", async () => {
    render(
      <TaskListPage
        refreshKey={0}
        onNewTask={() => {}}
        onOpenTask={() => {}}
        onOpenMatch={() => {}}
        onOpenExport={() => {}}
      />,
    );

    expect(await screen.findByText("task-2")).toBeTruthy();
    fireEvent.change(screen.getByDisplayValue("全部状态"), { target: { value: "exported" } });
    expect(screen.queryByText("task-1")).toBeNull();
    expect(screen.getByText("task-2")).toBeTruthy();
  });

  it("确认后删除任务并从列表移除", async () => {
    vi.spyOn(window, "confirm").mockReturnValue(true);
    const onTaskDeleted = vi.fn();
    render(
      <TaskListPage
        refreshKey={0}
        onNewTask={() => {}}
        onOpenTask={() => {}}
        onOpenMatch={() => {}}
        onOpenExport={() => {}}
        onTaskDeleted={onTaskDeleted}
      />,
    );

    expect(await screen.findByText("task-1")).toBeTruthy();
    fireEvent.click(screen.getAllByRole("button", { name: /删除/ })[0]);

    expect(window.electronAPI?.Task_Delete).toHaveBeenCalledWith({ taskId: "task-1" });
    await waitFor(() => expect(onTaskDeleted).toHaveBeenCalledWith("task-1"));
    expect(screen.queryByText("task-1")).toBeNull();
  });
});
