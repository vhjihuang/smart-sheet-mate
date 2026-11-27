import { act, fireEvent, render, screen, waitFor, within } from "@testing-library/react";
import { beforeEach, describe, expect, it, vi } from "vitest";
import { AppShell } from "@/components/AppShell";
import type { MatchSummary, TaskView } from "@/types";

const taskA: TaskView = {
  id: "aaaaaaaa-1111-4111-8111-111111111111",
  status: "WAITING_FOR_REVIEW",
  sourcePath: "/a/source.xlsx",
  targetPath: "/a/target.xlsx",
  workingPath: "/a/working.xlsx",
  outputPath: null,
  createdAt: "2026-01-01T00:00:00.000Z",
  updatedAt: "2026-01-01T00:00:00.000Z",
  errorMessage: null,
};

const taskB: TaskView = {
  id: "bbbbbbbb-2222-4222-8222-222222222222",
  status: "WAITING_FOR_EXPORT",
  sourcePath: "/b/source.xlsx",
  targetPath: "/b/target.xlsx",
  workingPath: "/b/working.xlsx",
  outputPath: null,
  createdAt: "2026-01-02T00:00:00.000Z",
  updatedAt: "2026-01-02T00:00:00.000Z",
  errorMessage: null,
};

const matchInput = {
  sourcePath: "/a/source.xlsx",
  templatePath: "/a/target.xlsx",
  sourceSheetIndex: 1,
  sourceHeaderStartRow: 1,
  sourceHeaderEndRow: 1,
  sourceDataStartRow: 2,
  templateSheetIndex: 1,
  templateHeaderStartRow: 1,
  templateHeaderEndRow: 1,
  templateDataStartRow: 2,
  keys: [{
    id: "key-id",
    fields: [{ sourceId: "src-0", targetColId: "col-0", kind: "unique_id" as const, label: "学号" }],
  }],
};

const summary: MatchSummary = {
  sourceRowCount: 1,
  targetRowCount: 1,
  matchedCount: 1,
  ambiguousCount: 0,
  missingCount: 0,
  conflictCount: 0,
  targetOnlyCount: 0,
  autoMergeAllowed: true,
  autoApplyAllowed: true,
  conflictCheckComplete: true,
  uncheckedMappingCount: 0,
  keyUniqueInSource: true,
  keyUniqueInTarget: true,
  containsUniqueIdentifier: true,
  coverage: 1,
};

let eventHandler: ((event: unknown) => void) | undefined;

beforeEach(() => {
  let seq = 0;
  Object.defineProperty(globalThis.crypto, "randomUUID", {
    configurable: true,
    value: () => `test-id-${++seq}`,
  });
  eventHandler = undefined;
  Object.defineProperty(window, "electronAPI", {
    configurable: true,
    value: {
      Task_List: vi.fn().mockResolvedValue([taskA, taskB]),
      Task_Get: vi.fn().mockImplementation(({ taskId }: { taskId: string }) => (
        Promise.resolve(taskId === taskA.id ? taskA : taskB)
      )),
      Task_ListMessages: vi.fn().mockResolvedValue([]),
      Task_GetMatchContext: vi.fn().mockResolvedValue(null),
      Task_Detail: vi.fn().mockResolvedValue(null),
      Task_Workspace: vi.fn().mockResolvedValue(null),
      Task_ListWorkingCopyBackups: vi.fn().mockResolvedValue([]),
      Chat_OnEvent: vi.fn((callback: (event: unknown) => void) => {
        eventHandler = callback;
        return vi.fn();
      }),
      Student_PreviewMatchDetail: vi.fn().mockResolvedValue(undefined),
      Student_GetMatchResolutions: vi.fn().mockResolvedValue({}),
    },
  });
});

describe("AppShell", () => {
  it("切换任务后不复用上一任务的匹配请求", async () => {
    render(<AppShell />);

    const rows = await screen.findAllByRole("row");
    const rowA = rows[1];
    expect(rowA).not.toBeNull();
    fireEvent.click(within(rowA as HTMLElement).getByRole("button", { name: /工作台/ }));
    await screen.findByPlaceholderText("描述要做的事，Enter 发送，Shift+Enter 换行");

    // 模拟工作台里匹配工具产生的结果，让「处理匹配」入口出现
    act(() => eventHandler?.({ type: "tool-call", toolName: "preview_student_match", input: matchInput }));
    act(() => eventHandler?.({
      type: "tool-result",
      toolName: "preview_student_match",
      output: { ok: true, summary },
    }));

    fireEvent.click(await screen.findByRole("button", { name: "处理匹配" }));
    await waitFor(() => {
      expect(window.electronAPI?.Student_PreviewMatchDetail).toHaveBeenCalledWith(
        expect.objectContaining({
          taskId: taskA.id,
          input: expect.objectContaining({ sourcePath: taskA.sourcePath }),
        }),
      );
    });

    // 从任务列表打开另一个任务的导出页，再进入匹配页
    fireEvent.click(screen.getByRole("button", { name: "任务列表" }));
    const rowsAfterSwitch = await screen.findAllByRole("row");
    const rowB = rowsAfterSwitch[2];
    expect(rowB).not.toBeNull();
    fireEvent.click(within(rowB as HTMLElement).getByRole("button", { name: /导出/ }));
    await screen.findByRole("heading", { name: "导出与备份" });

    fireEvent.click(within(screen.getByRole("navigation")).getByRole("button", { name: "匹配纠正" }));

    await waitFor(() => {
      expect(window.electronAPI?.Task_GetMatchContext).toHaveBeenCalledWith({ taskId: taskB.id });
    });
    expect(await screen.findByText("该任务还没有匹配结果，请先在工作台运行学生匹配")).toBeTruthy();
    // 旧请求没有被复用：A 的预览只发生过一次，且没有拿 B 的 taskId 再预览
    expect(window.electronAPI?.Student_PreviewMatchDetail).toHaveBeenCalledTimes(1);
  });
});
