import { act, fireEvent, render, screen, waitFor } from "@testing-library/react";
import { beforeEach, describe, expect, it, vi } from "vitest";
import { MatchCorrectionPage } from "@/components/MatchCorrectionPage";
import type { SheetPreviewSnapshot } from "../../../shared/sheetPreview";
import type {
  MatchInputBase,
  MatchKeyPlan,
  MatchPreviewDetail,
  MatchRowDetail,
  MatchSummary,
} from "@/types";

const input: MatchInputBase = {
  sourcePath: "/source.xlsx",
  targetPath: "/target.xlsx",
  sourceSheetIndex: 1,
  sourceHeaderStartRow: 1,
  sourceHeaderEndRow: 1,
  sourceDataStartRow: 2,
  targetSheetIndex: 1,
  targetHeaderStartRow: 1,
  targetHeaderEndRow: 1,
  targetDataStartRow: 2,
};

const keys: MatchKeyPlan[] = [{
  id: "key-id",
  fields: [{ sourceId: "src-0", targetColId: "col-0", kind: "unique_id", label: "学号" }],
}];

const preview: MatchPreviewDetail = {
  summary: {
    sourceRowCount: 1,
    targetRowCount: 0,
    matchedCount: 0,
    ambiguousCount: 0,
    missingCount: 1,
    conflictCount: 0,
    targetOnlyCount: 0,
    autoMergeAllowed: true,
    autoApplyAllowed: false,
    conflictCheckComplete: true,
    uncheckedMappingCount: 0,
    keyUniqueInSource: true,
    keyUniqueInTarget: true,
    containsUniqueIdentifier: true,
    coverage: 0,
  },
  rows: [{
    sourceRow: 2,
    targetRows: [],
    status: "missing",
    keyMasked: "**",
    reasons: ["NO_TARGET_MATCH"],
    sourceValues: [{ label: "姓名", value: "张三" }],
    candidates: [],
  }],
  issues: [{ code: "NO_TARGET_MATCH", count: 1 }],
  sourceColumns: ["姓名"],
  targetColumns: ["姓名"],
};

const summary: MatchSummary = {
  sourceRowCount: 1,
  targetRowCount: 0,
  matchedCount: 0,
  ambiguousCount: 0,
  missingCount: 1,
  conflictCount: 0,
  targetOnlyCount: 0,
  autoMergeAllowed: true,
  autoApplyAllowed: false,
  conflictCheckComplete: true,
  uncheckedMappingCount: 0,
  keyUniqueInSource: true,
  keyUniqueInTarget: true,
  containsUniqueIdentifier: true,
  coverage: 0,
};

const mappings = [{ targetColId: "col-0", targetName: "姓名", sourceId: "src-0" }];

const makePreview = (rows: MatchRowDetail[], extra: Partial<MatchPreviewDetail> = {}): MatchPreviewDetail => ({
  summary,
  rows,
  issues: [],
  sourceColumns: ["姓名"],
  targetColumns: ["姓名"],
  mappings,
  ...extra,
});

const matchedRow: MatchRowDetail = {
  sourceRow: 2,
  targetRows: [3],
  status: "matched",
  keyMasked: "张*",
  reasons: [],
  sourceValues: [{ label: "姓名", value: "张三" }],
  candidates: [],
};

const ambiguousRow: MatchRowDetail = {
  sourceRow: 5,
  targetRows: [7, 8],
  status: "ambiguous",
  keyMasked: "李*",
  reasons: ["DUPLICATE_TARGET_KEY"],
  sourceValues: [{ label: "姓名", value: "李四" }],
  candidates: [
    { targetRow: 7, values: [{ label: "姓名", value: "李四" }], valuesByColId: { "col-0": "李四" } },
    { targetRow: 8, values: [{ label: "姓名", value: "李四" }], valuesByColId: { "col-0": "李四" } },
  ],
};

const conflictRow: MatchRowDetail = {
  sourceRow: 6,
  targetRows: [9],
  status: "conflict",
  keyMasked: "王*",
  reasons: ["TARGET_VALUE_CONFLICT:班级"],
  sourceValues: [{ label: "姓名", value: "王五" }],
  candidates: [
    { targetRow: 9, values: [{ label: "姓名", value: "王五" }], valuesByColId: { "col-0": "王五" } },
  ],
};

const missingRow = (sourceRow: number): MatchRowDetail => ({
  sourceRow,
  targetRows: [],
  status: "missing",
  keyMasked: "**",
  reasons: ["NO_TARGET_MATCH"],
  sourceValues: [{ label: "姓名", value: `学生${sourceRow}` }],
  candidates: [],
});

const ambiguousWithoutCandidate: MatchRowDetail = {
  ...ambiguousRow,
  sourceRow: 9,
  targetRows: [],
  candidates: [],
};

const previewSnapshot: SheetPreviewSnapshot = {
  sheetName: "学生名单",
  rowCount: 1,
  columnCount: 1,
  rows: [[{ text: "张三", numeric: false }]],
  merges: [],
  columnWidths: [80],
  truncated: false,
};

const secondBackup = {
  path: "/workspaces/task-1/working-copy.backup-2.xlsx",
  fileName: "working-copy.backup-2.xlsx",
  createdAt: "2026-01-02T00:00:00.000Z",
  sizeBytes: 2048,
  kind: "before_restore" as const,
};

const createAPI = (): Record<string, ReturnType<typeof vi.fn>> => ({
  Student_PreviewMatchDetail: vi.fn().mockResolvedValue(preview),
  Student_GetMatchResolutions: vi.fn().mockResolvedValue({}),
  Student_SaveMatchResolution: vi.fn().mockResolvedValue({
    ok: true,
    resolutions: {
      "2": { sourceRow: 2, action: "new", updatedAt: "2026-01-01T00:00:00.000Z" },
    },
  }),
  Student_ApplyResolutions: vi.fn().mockResolvedValue({ ok: true, message: "已写入工作副本" }),
  Student_PreviewWorkingCopy: vi.fn().mockResolvedValue({ ok: true, message: "预览已生成", snapshot: null }),
  Task_GetMatchContext: vi.fn().mockResolvedValue(null),
  Task_ListWorkingCopyBackups: vi.fn().mockResolvedValue([{
    path: "/workspaces/task-1/working-copy.backup-1.xlsx",
    fileName: "working-copy.backup-1.xlsx",
    createdAt: "2026-01-01T00:00:00.000Z",
    sizeBytes: 1024,
    kind: "apply",
  }]),
  Task_RestoreWorkingCopy: vi.fn().mockResolvedValue({ ok: true, resolutions: {} }),
  Task_ExportWorkingCopy: vi.fn().mockResolvedValue({ ok: true, message: "已导出工作副本" }),
});

let api: Record<string, ReturnType<typeof vi.fn>>;

beforeEach(() => {
  api = createAPI();
  Object.defineProperty(window, "electronAPI", {
    configurable: true,
    value: api,
  });
});

describe("MatchCorrectionPage", () => {
  it("加载并展示待处理的匹配行", async () => {
    render(
      <MatchCorrectionPage
        open
        taskId="task-1"
        request={{ input, keys }}
        onClose={() => {}}
      />,
    );

    expect(await screen.findByText("源第 2 行")).toBeTruthy();
    expect(screen.getByText("张三")).toBeTruthy();
    expect(screen.getByText("目标表中没有匹配学生")).toBeTruthy();
  });

  it("人工选择后把处理结果写回任务", async () => {
    render(
      <MatchCorrectionPage
        open
        taskId="task-1"
        request={{ input, keys }}
        onClose={() => {}}
      />,
    );

    const button = await screen.findByRole("button", { name: "标记为新学生" });
    fireEvent.click(button);

    await waitFor(() => {
      expect(window.electronAPI?.Student_SaveMatchResolution).toHaveBeenCalledWith({
        taskId: "task-1",
        resolution: { sourceRow: 2, action: "new", targetRow: undefined },
      });
    });
  });

  it("关闭时不渲染页面", () => {
    render(
      <MatchCorrectionPage
        open={false}
        taskId="task-1"
        request={{ input, keys }}
        onClose={() => {}}
      />,
    );

    expect(screen.queryByText("核对学生匹配")).toBeNull();
  });

  it("可以选择并恢复指定备份", async () => {
    const confirmSpy = vi.spyOn(window, "confirm").mockReturnValue(true);
    render(
      <MatchCorrectionPage
        open
        taskId="task-1"
        request={{ input, keys }}
        onClose={() => {}}
      />,
    );

    expect(await screen.findByText("可恢复备份")).toBeTruthy();
    fireEvent.click(screen.getByRole("button", { name: "恢复所选" }));

    await waitFor(() => {
      expect(window.electronAPI?.Task_RestoreWorkingCopy).toHaveBeenCalledWith({
        taskId: "task-1",
        backupPath: "/workspaces/task-1/working-copy.backup-1.xlsx",
      });
    });
    confirmSpy.mockRestore();
  });

  it("页面模式下显示返回按钮而不是关闭按钮", async () => {
    render(
      <MatchCorrectionPage
        mode="page"
        taskId="task-1"
        request={{ input, keys }}
        onClose={() => {}}
      />,
    );

    expect(await screen.findByText("核对学生匹配")).toBeTruthy();
    expect(screen.getByRole("button", { name: "返回" })).toBeTruthy();
    expect(screen.queryByRole("button", { name: "关闭" })).toBeNull();
    expect(screen.queryByRole("dialog")).toBeNull();
  });

  it("没有请求时自动加载任务匹配上下文", async () => {
    api.Task_GetMatchContext.mockResolvedValue({ input, keys, mappings, savedAt: "2026-01-01T00:00:00.000Z" });
    render(<MatchCorrectionPage open taskId="task-1" request={null} onClose={() => {}} />);

    expect(await screen.findByText("源第 2 行")).toBeTruthy();
    expect(api.Student_PreviewMatchDetail).toHaveBeenCalledWith({
      taskId: "task-1",
      input,
      keys,
      mappings,
    });
  });

  it("任务没有匹配上下文时提示先运行匹配", async () => {
    render(<MatchCorrectionPage open taskId="task-1" request={null} onClose={() => {}} />);

    expect(await screen.findByText("该任务还没有匹配结果，请先在工作台运行学生匹配")).toBeTruthy();
  });

  it("匹配结果加载失败时展示错误信息", async () => {
    api.Student_PreviewMatchDetail.mockRejectedValue(new Error("匹配服务不可用"));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    expect(await screen.findByText("匹配服务不可用")).toBeTruthy();
  });

  it("歧义行默认选中首个候选并可确认匹配", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([ambiguousRow]));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    expect(await screen.findByText("源第 5 行")).toBeTruthy();
    fireEvent.click(screen.getByRole("button", { name: "确认匹配" }));

    await waitFor(() => {
      expect(window.electronAPI?.Student_SaveMatchResolution).toHaveBeenCalledWith({
        taskId: "task-1",
        resolution: { sourceRow: 5, action: "choose", targetRow: 7 },
      });
    });
  });

  it("冲突行可以使用源值更新", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([conflictRow]));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    expect(await screen.findByText("值冲突")).toBeTruthy();
    fireEvent.click(screen.getByRole("button", { name: "使用源值更新" }));

    await waitFor(() => {
      expect(window.electronAPI?.Student_SaveMatchResolution).toHaveBeenCalledWith({
        taskId: "task-1",
        resolution: { sourceRow: 6, action: "confirm", targetRow: 9 },
      });
    });
  });

  it("冲突行可以保留目标值", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([conflictRow]));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("源第 6 行");
    fireEvent.click(screen.getByRole("button", { name: "保留目标值" }));

    await waitFor(() => {
      expect(window.electronAPI?.Student_SaveMatchResolution).toHaveBeenCalledWith({
        taskId: "task-1",
        resolution: { sourceRow: 6, action: "keep_target", targetRow: undefined },
      });
    });
  });

  it("可以忽略某一行", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([missingRow(3)]));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("源第 3 行");
    fireEvent.click(screen.getByRole("button", { name: "忽略" }));

    await waitFor(() => {
      expect(window.electronAPI?.Student_SaveMatchResolution).toHaveBeenCalledWith({
        taskId: "task-1",
        resolution: { sourceRow: 3, action: "ignore", targetRow: undefined },
      });
    });
  });

  it("可以把所有未匹配行批量标为新学生", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([missingRow(3), missingRow(4)]));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    expect(await screen.findByText("源第 3 行")).toBeTruthy();
    fireEvent.click(screen.getByRole("button", { name: "未匹配行全部标为新学生" }));

    await waitFor(() => {
      expect(api.Student_SaveMatchResolution).toHaveBeenCalledTimes(2);
    });
  });

  it("筛选按钮控制可见行", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([matchedRow, missingRow(3)]));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    expect(await screen.findByText("源第 3 行")).toBeTruthy();
    expect(screen.queryByText("源第 2 行")).toBeNull();

    fireEvent.click(screen.getByRole("button", { name: "已处理" }));
    expect(await screen.findByText("源第 2 行")).toBeTruthy();
    expect(screen.queryByText("源第 3 行")).toBeNull();

    fireEvent.click(screen.getByRole("button", { name: "全部" }));
    expect(screen.getByText("源第 2 行")).toBeTruthy();
    expect(screen.getByText("源第 3 行")).toBeTruthy();
  });

  it("没有可见行时按筛选展示不同空状态", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([]));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    expect(await screen.findByText("没有需要处理的行")).toBeTruthy();

    fireEvent.click(screen.getByRole("button", { name: "全部" }));
    expect(await screen.findByText("当前筛选下没有记录")).toBeTruthy();
  });

  it("展示源数据核对警告", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(
      makePreview([missingRow(3)], { warnings: ["身份证格式不合法，无法生成生日"] }),
    );
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    expect(await screen.findByText("1 处源数据需要核对")).toBeTruthy();
    expect(screen.getByText("身份证格式不合法，无法生成生日")).toBeTruthy();
  });

  it("应用处理结果后展示写入摘要", async () => {
    const onTaskChanged = vi.fn();
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([matchedRow]));
    api.Student_ApplyResolutions.mockResolvedValue({
      ok: true,
      message: "已写入 2 行",
      backupPath: "/workspace/working-copy.backup-1.xlsx",
      issues: ["单元格已有值"],
    });
    render(
      <MatchCorrectionPage
        open
        taskId="task-1"
        request={{ input, keys }}
        onClose={() => {}}
        onTaskChanged={onTaskChanged}
      />,
    );

    await screen.findByText("没有需要处理的行");
    fireEvent.click(screen.getByRole("button", { name: "应用处理结果" }));

    expect(await screen.findByText("已写入 2 行")).toBeTruthy();
    expect(screen.getByText("已保留备份")).toBeTruthy();
    expect(screen.getByText("跳过 1 个已有值单元格")).toBeTruthy();
    expect(onTaskChanged).toHaveBeenCalledTimes(1);
  });

  it("应用失败时展示错误信息", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([matchedRow]));
    api.Student_ApplyResolutions.mockResolvedValue({ ok: false, error: "工作副本被占用" });
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("没有需要处理的行");
    fireEvent.click(screen.getByRole("button", { name: "应用处理结果" }));

    expect(await screen.findByText("工作副本被占用")).toBeTruthy();
  });

  it("未应用处理结果前不能导出工作副本", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([matchedRow]));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("没有需要处理的行");
    expect(screen.getByRole("button", { name: /导出工作副本/ })).toBeDisabled();

    fireEvent.click(screen.getByRole("button", { name: "应用处理结果" }));
    await screen.findByText("已写入工作副本");
    const exportButton = screen.getByRole("button", { name: /导出工作副本/ });
    expect(exportButton).toBeEnabled();

    fireEvent.click(exportButton);
    await waitFor(() => {
      expect(window.electronAPI?.Task_ExportWorkingCopy).toHaveBeenCalledWith({ taskId: "task-1" });
    });
  });

  it("点击预览表格会读取工作副本快照", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([matchedRow]));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("没有需要处理的行");
    fireEvent.click(screen.getByRole("button", { name: "预览表格" }));

    await waitFor(() => {
      expect(window.electronAPI?.Student_PreviewWorkingCopy).toHaveBeenCalledWith({ taskId: "task-1" });
    });
    expect(await screen.findByText("表格只读预览")).toBeTruthy();
    expect(screen.getByText("预览已生成")).toBeTruthy();
  });

  it("选择目标行后可以保存人工改值", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([ambiguousRow]));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("源第 5 行");
    fireEvent.click(screen.getAllByRole("radio")[1]);
    fireEvent.click(screen.getByRole("button", { name: "人工改值" }));

    const inputBox = await screen.findByPlaceholderText("当前：李四");
    fireEvent.change(inputBox, { target: { value: "李四改" } });
    fireEvent.click(screen.getByRole("button", { name: "保存改值" }));

    await waitFor(() => {
      expect(window.electronAPI?.Student_SaveMatchResolution).toHaveBeenCalledWith({
        taskId: "task-1",
        resolution: {
          sourceRow: 5,
          action: "choose",
          targetRow: 8,
          cellOverrides: { "col-0": "李四改" },
        },
      });
    });
  });

  it("歧义行未选择目标行时不允许保存人工改值", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([ambiguousRow]));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("源第 5 行");
    fireEvent.click(screen.getByRole("button", { name: "人工改值" }));
    fireEvent.click(screen.getByRole("button", { name: "保存改值" }));

    expect(await screen.findByText("这一行有多个候选，请先选定目标行，再保存人工改值")).toBeTruthy();
    expect(api.Student_SaveMatchResolution).not.toHaveBeenCalled();
  });

  it("已保存的处理结果显示目标行与人工改值标记", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([{ ...ambiguousRow, sourceRow: 7 }]));
    api.Student_GetMatchResolutions.mockResolvedValue({
      "7": {
        sourceRow: 7,
        action: "choose",
        targetRow: 3,
        cellOverrides: { "col-0": "张三" },
        appliedAt: "2026-01-02T00:00:00.000Z",
        updatedAt: "2026-01-02T00:00:00.000Z",
      },
    });
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    fireEvent.click(await screen.findByRole("button", { name: "已处理" }));
    expect(await screen.findByText(/^已选择目标学生 · 目标第 3 行 · 人工改值 1 处 · 已写入$/)).toBeTruthy();
  });

  it("读取匹配上下文异常时提示先运行匹配", async () => {
    api.Task_GetMatchContext.mockRejectedValue(new Error("上下文读取失败"));
    render(<MatchCorrectionPage open taskId="task-1" request={null} onClose={() => {}} />);

    expect(await screen.findByText("该任务还没有匹配结果，请先在工作台运行学生匹配")).toBeTruthy();
  });

  it("匹配结果为空时提示无法加载", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(undefined);
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    expect(await screen.findByText("无法加载匹配结果")).toBeTruthy();
  });

  it("备份列表读取失败时不展示备份区", async () => {
    api.Task_ListWorkingCopyBackups.mockRejectedValue(new Error("备份目录不可读"));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("源第 2 行");
    expect(screen.queryByText("可恢复备份")).toBeNull();
  });

  it("保存处理结果失败时展示错误", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([missingRow(3)]));
    api.Student_SaveMatchResolution.mockResolvedValue({ ok: false, error: "保存处理结果失败" });
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("源第 3 行");
    fireEvent.click(screen.getByRole("button", { name: "标记为新学生" }));

    expect(await screen.findByText("保存处理结果失败")).toBeTruthy();
  });

  it("保存处理结果异常时展示错误", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([missingRow(3)]));
    api.Student_SaveMatchResolution.mockRejectedValue(new Error("保存接口异常"));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("源第 3 行");
    fireEvent.click(screen.getByRole("button", { name: "标记为新学生" }));

    expect(await screen.findByText("保存接口异常")).toBeTruthy();
  });

  it("应用接口没有返回结果时提示写入失败", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([matchedRow]));
    api.Student_ApplyResolutions.mockResolvedValue(undefined);
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("没有需要处理的行");
    fireEvent.click(screen.getByRole("button", { name: "应用处理结果" }));

    expect(await screen.findByText("写入失败：没有返回结果")).toBeTruthy();
  });

  it("应用接口异常时展示错误", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([matchedRow]));
    api.Student_ApplyResolutions.mockRejectedValue(new Error("应用接口异常"));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("没有需要处理的行");
    fireEvent.click(screen.getByRole("button", { name: "应用处理结果" }));

    expect(await screen.findByText("应用接口异常")).toBeTruthy();
  });

  it("预览失败时在弹窗中展示错误", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([matchedRow]));
    api.Student_PreviewWorkingCopy.mockResolvedValue({ ok: false, error: "预览失败" });
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("没有需要处理的行");
    fireEvent.click(screen.getByRole("button", { name: "预览表格" }));

    expect(await screen.findByText("预览失败")).toBeTruthy();
  });

  it("预览接口异常时在弹窗中展示错误", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([matchedRow]));
    api.Student_PreviewWorkingCopy.mockRejectedValue(new Error("预览服务异常"));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("没有需要处理的行");
    fireEvent.click(screen.getByRole("button", { name: "预览表格" }));

    expect(await screen.findByText("预览服务异常")).toBeTruthy();
  });

  it("人工改值保存失败时展示错误", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([ambiguousRow]));
    api.Student_SaveMatchResolution.mockResolvedValue({ ok: false, error: "改值保存失败" });
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("源第 5 行");
    fireEvent.click(screen.getAllByRole("radio")[1]);
    fireEvent.click(screen.getByRole("button", { name: "人工改值" }));
    fireEvent.click(await screen.findByRole("button", { name: "保存改值" }));

    expect(await screen.findByText("改值保存失败")).toBeTruthy();
  });

  it("人工改值保存异常时展示错误", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([ambiguousRow]));
    api.Student_SaveMatchResolution.mockRejectedValue(new Error("改值接口异常"));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("源第 5 行");
    fireEvent.click(screen.getAllByRole("radio")[1]);
    fireEvent.click(screen.getByRole("button", { name: "人工改值" }));
    fireEvent.click(await screen.findByRole("button", { name: "保存改值" }));

    expect(await screen.findByText("改值接口异常")).toBeTruthy();
  });

  it("歧义行没有候选时提示无法保存人工改值", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([ambiguousWithoutCandidate]));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("源第 9 行");
    fireEvent.click(screen.getByRole("button", { name: "人工改值" }));
    fireEvent.click(await screen.findByRole("button", { name: "保存改值" }));

    expect(screen.getByText("这一行没有可用的目标候选，无法保存人工改值")).toBeTruthy();
    expect(api.Student_SaveMatchResolution).not.toHaveBeenCalled();
  });

  it("歧义行只有一个候选时提示先选定目标行", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([{
      ...ambiguousRow,
      sourceRow: 8,
      targetRows: [7],
      candidates: [ambiguousRow.candidates[0]],
    }]));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("源第 8 行");
    fireEvent.click(screen.getByRole("button", { name: "人工改值" }));
    fireEvent.click(await screen.findByRole("button", { name: "保存改值" }));

    expect(screen.getByText("请先选定目标行，再保存人工改值")).toBeTruthy();
    expect(api.Student_SaveMatchResolution).not.toHaveBeenCalled();
  });

  it("取消人工改值会关闭编辑器", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([ambiguousRow]));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("源第 5 行");
    fireEvent.click(screen.getByRole("button", { name: "人工改值" }));
    expect(await screen.findByPlaceholderText("当前：李四")).toBeTruthy();

    fireEvent.click(screen.getByRole("button", { name: "取消" }));
    expect(screen.queryByPlaceholderText("当前：李四")).toBeNull();
  });

  it("应用后刷新已打开的预览快照", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([matchedRow]));
    api.Student_PreviewWorkingCopy
      .mockResolvedValueOnce({ ok: true, message: "预览已生成", snapshot: previewSnapshot })
      .mockResolvedValueOnce({ ok: true, message: "应用后已刷新", snapshot: previewSnapshot });
    api.Student_ApplyResolutions.mockResolvedValue({
      ok: true,
      message: "已写入工作副本",
      resolutions: {
        "2": {
          sourceRow: 2,
          action: "confirm",
          targetRow: 3,
          appliedAt: "2026-01-02T00:00:00.000Z",
          updatedAt: "2026-01-02T00:00:00.000Z",
        },
      },
    });
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("没有需要处理的行");
    fireEvent.click(screen.getByRole("button", { name: "预览表格" }));
    expect(await screen.findByText("预览已生成")).toBeTruthy();

    // 预览弹窗会把页面内容置为 aria-hidden，需要显式包含隐藏节点
    fireEvent.click(screen.getByRole("button", { name: "应用处理结果", hidden: true }));

    expect(await screen.findByText("应用后已刷新")).toBeTruthy();
    expect(api.Student_PreviewWorkingCopy).toHaveBeenCalledTimes(2);
  });

  it("切换备份下拉后恢复所选备份", async () => {
    api.Task_ListWorkingCopyBackups.mockResolvedValue([
      {
        path: "/workspaces/task-1/working-copy.backup-1.xlsx",
        fileName: "working-copy.backup-1.xlsx",
        createdAt: "2026-01-01T00:00:00.000Z",
        sizeBytes: 1024,
        kind: "apply",
      },
      secondBackup,
    ]);
    const confirmSpy = vi.spyOn(window, "confirm").mockReturnValue(true);
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("可恢复备份");
    fireEvent.change(screen.getByRole("combobox"), { target: { value: secondBackup.path } });
    fireEvent.click(screen.getByRole("button", { name: "恢复所选" }));

    await waitFor(() => {
      expect(api.Task_RestoreWorkingCopy).toHaveBeenCalledWith({
        taskId: "task-1",
        backupPath: secondBackup.path,
      });
    });
    confirmSpy.mockRestore();
  });

  it("恢复失败时展示错误信息", async () => {
    const confirmSpy = vi.spyOn(window, "confirm").mockReturnValue(true);
    api.Task_RestoreWorkingCopy.mockResolvedValue({ ok: false, error: "备份已损坏" });
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("可恢复备份");
    fireEvent.click(screen.getByRole("button", { name: "恢复所选" }));

    expect(await screen.findByText("备份已损坏")).toBeTruthy();
    confirmSpy.mockRestore();
  });

  it("恢复接口异常时展示错误", async () => {
    const confirmSpy = vi.spyOn(window, "confirm").mockReturnValue(true);
    api.Task_RestoreWorkingCopy.mockRejectedValue(new Error("恢复接口异常"));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("可恢复备份");
    fireEvent.click(screen.getByRole("button", { name: "恢复所选" }));

    expect(await screen.findByText("恢复接口异常")).toBeTruthy();
    confirmSpy.mockRestore();
  });

  it("处理结果变更通知会刷新已保存结果", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([ambiguousRow]));
    let listener: ((payload: unknown) => void) | undefined;
    const unsubscribe = vi.fn();
    api.Student_OnResolutionsChanged = vi.fn((callback: (payload: unknown) => void) => {
      listener = callback;
      return unsubscribe;
    });
    api.Student_GetMatchResolutions
      .mockResolvedValueOnce({})
      .mockResolvedValue({
        "5": {
          sourceRow: 5,
          action: "ignore",
          updatedAt: "2026-01-02T00:00:00.000Z",
        },
      });
    const { unmount } = render(
      <MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />,
    );

    await screen.findByText("源第 5 行");
    act(() => listener?.({ taskId: "task-1" }));

    await waitFor(() => {
      expect(api.Student_GetMatchResolutions).toHaveBeenCalledTimes(2);
    });
    fireEvent.click(screen.getByRole("button", { name: "全部" }));
    expect(await screen.findByText("已忽略")).toBeTruthy();

    // 其他任务的通知不触发刷新
    act(() => listener?.({ taskId: "task-2" }));
    expect(api.Student_GetMatchResolutions).toHaveBeenCalledTimes(2);

    unmount();
    expect(unsubscribe).toHaveBeenCalledTimes(1);
  });

  it("按 Escape 关闭页面", async () => {
    const onClose = vi.fn();
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={onClose} />);

    await screen.findByText("源第 2 行");
    fireEvent.keyDown(window, { key: "Enter" });
    expect(onClose).not.toHaveBeenCalled();

    fireEvent.keyDown(window, { key: "Escape" });
    expect(onClose).toHaveBeenCalledTimes(1);
  });

  it("按状态筛选只显示冲突行", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([conflictRow, missingRow(3)]));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("源第 3 行");
    fireEvent.click(screen.getByRole("button", { name: "冲突" }));

    expect(await screen.findByText("源第 6 行")).toBeTruthy();
    expect(screen.queryByText("源第 3 行")).toBeNull();
  });

  it("批量标记中途失败会停止并提示", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([missingRow(3), missingRow(4)]));
    api.Student_SaveMatchResolution.mockResolvedValue({ ok: false, error: "批量保存失败" });
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("源第 3 行");
    fireEvent.click(screen.getByRole("button", { name: "未匹配行全部标为新学生" }));

    expect(await screen.findByText("批量保存失败")).toBeTruthy();
    expect(api.Student_SaveMatchResolution).toHaveBeenCalledTimes(1);
  });

  it("取消确认时不恢复备份", async () => {
    const confirmSpy = vi.spyOn(window, "confirm").mockReturnValue(false);
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("可恢复备份");
    fireEvent.click(screen.getByRole("button", { name: "恢复所选" }));

    expect(api.Task_RestoreWorkingCopy).not.toHaveBeenCalled();
    confirmSpy.mockRestore();
  });

  it("用户取消导出时不提示成功", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([matchedRow]));
    api.Task_ExportWorkingCopy.mockResolvedValue({ ok: false, canceled: true });
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("没有需要处理的行");
    fireEvent.click(screen.getByRole("button", { name: "应用处理结果" }));
    await screen.findByText("已写入工作副本");

    fireEvent.click(screen.getByRole("button", { name: /导出工作副本/ }));

    await waitFor(() => {
      expect(api.Task_ExportWorkingCopy).toHaveBeenCalledTimes(1);
    });
    expect(screen.queryByText("已导出工作副本")).toBeNull();
  });

  it("导出工作副本失败时展示错误", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([matchedRow]));
    api.Task_ExportWorkingCopy.mockResolvedValue({ ok: false, error: "导出失败" });
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("没有需要处理的行");
    fireEvent.click(screen.getByRole("button", { name: "应用处理结果" }));
    await screen.findByText("已写入工作副本");

    fireEvent.click(screen.getByRole("button", { name: /导出工作副本/ }));

    expect(await screen.findByText("导出失败")).toBeTruthy();
  });

  it("导出工作副本异常时展示错误", async () => {
    api.Student_PreviewMatchDetail.mockResolvedValue(makePreview([matchedRow]));
    api.Task_ExportWorkingCopy.mockRejectedValue(new Error("导出接口异常"));
    render(<MatchCorrectionPage open taskId="task-1" request={{ input, keys }} onClose={() => {}} />);

    await screen.findByText("没有需要处理的行");
    fireEvent.click(screen.getByRole("button", { name: "应用处理结果" }));
    await screen.findByText("已写入工作副本");

    fireEvent.click(screen.getByRole("button", { name: /导出工作副本/ }));

    expect(await screen.findByText("导出接口异常")).toBeTruthy();
  });
});
