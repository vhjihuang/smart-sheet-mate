import { fireEvent, render, screen } from "@testing-library/react";
import { describe, expect, it, vi } from "vitest";
import { ExportPlanDialog } from "@/components/ExportPlanDialog";
import type { ExportPlan } from "@/types";

const blockedPlan: ExportPlan = {
  sourceSheetName: "学生数据",
  sourceHeaderStartRow: 1,
  sourceHeaderEndRow: 1,
  sourceDataStartRow: 2,
  sourceDataRowCount: 2,
  sourceSkippedRowCount: 0,
  sourceReviewRowCount: 0,
  sourceSkippedRows: [],
  sourceReviewRows: [],
  templateSheetName: "数据填报",
  templateHeaderStartRow: 3,
  templateHeaderEndRow: 3,
  writeStartRow: 4,
  writeEndRow: 5,
  templateSafeCapacity: 1,
  templateLastSafeRow: 4,
  capacityLimitingColumns: ["A"],
  mappedColumnCount: 3,
  writeTypeSummary: {
    textCellCount: 5,
    numericCellCount: 1,
    warningCellCount: 0,
  },
  columnFormats: [{
    column: "A",
    targetName: "姓名",
    inspectedCellCount: 2,
    mixed: true,
    unknownCellCount: 0,
    variants: [
      {
        formatKind: "text",
        formatCode: "@",
        styleSource: "cell",
        cellCount: 1,
        locations: ["A4"],
      },
      {
        formatKind: "number",
        formatCode: "0",
        styleSource: "row",
        cellCount: 1,
        locations: ["A5"],
      },
    ],
  }],
  workbookSheetCount: 3,
  preservedSheets: [
    { name: "填表说明", state: "visible" },
    { name: "汇总校验", state: "hidden" },
  ],
  occupiedMappedCells: ["A5"],
  overwriteAuthorized: false,
  compatibility: {
    status: "blocked",
    summary: {
      formulaCount: 3,
      mergeCount: 2,
      dataValidationCount: 1,
      conditionalFormattingCount: 1,
      tableCount: 0,
      chartCount: 0,
      imageCount: 0,
      externalLinkCount: 0,
      pivotTableCount: 0,
      embeddedObjectCount: 0,
      hiddenSheetCount: 1,
      protectedSheetCount: 0,
      targetSheetProtected: false,
      hasWorkbookProtection: false,
      hasDigitalSignature: false,
      hasMacros: false,
      activeXControlCount: 0,
    },
  },
  planToken: "plan-token",
  issues: [{
    code: "TARGET_CELLS_NOT_EMPTY",
    level: "error",
    message: "预计写入区域有 1 个目标单元格已有内容，继续将造成覆盖。",
    locations: ["A5"],
  }],
  canExport: false,
};

describe("ExportPlanDialog", () => {
  it("展示兼容性资产和阻断原因，阻断时不提供导出按钮", () => {
    render(
      <ExportPlanDialog
        open
        plan={blockedPlan}
        onOpenChange={vi.fn()}
        onExport={vi.fn()}
      />,
    );

    expect(screen.getByText("模板兼容性体检")).toBeInTheDocument();
    expect(screen.getByText("存在不可安全修改的结构")).toBeInTheDocument();
    expect(screen.getByText("公式 3")).toBeInTheDocument();
    expect(screen.getByText("数据验证 1")).toBeInTheDocument();
    expect(screen.getAllByText("A5", { exact: false }).length).toBeGreaterThan(0);
    expect(screen.getByText("从第 4 行起可安全写入 1 行，至第 4 行")).toBeInTheDocument();
    expect(screen.getByText("容量受 A 列限制")).toBeInTheDocument();
    expect(screen.getByText("列级格式体检")).toBeInTheDocument();
    expect(screen.getByText("A 列 · 姓名")).toBeInTheDocument();
    expect(screen.getByText("2 个预留单元格 · 格式不一致")).toBeInTheDocument();
    expect(screen.getByText("A4", { exact: false })).toBeInTheDocument();
    expect(screen.getAllByText("A5", { exact: false }).length).toBeGreaterThan(0);
    expect(screen.queryByRole("button", { name: "确认并导出" })).not.toBeInTheDocument();
  });

  it("阻断覆盖时必须先勾选确认才能授权覆盖", () => {
    const onAuthorizeOverwrite = vi.fn();
    render(
      <ExportPlanDialog
        open
        plan={blockedPlan}
        onOpenChange={vi.fn()}
        onExport={vi.fn()}
        onAuthorizeOverwrite={onAuthorizeOverwrite}
      />,
    );

    const authorizeButton = screen.getByRole("button", { name: "授权覆盖并重新检查" });
    expect(authorizeButton).toBeDisabled();

    fireEvent.click(screen.getByRole("checkbox"));
    expect(authorizeButton).toBeEnabled();

    fireEvent.click(authorizeButton);
    expect(onAuthorizeOverwrite).toHaveBeenCalledTimes(1);
  });
});
