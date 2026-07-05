import { render, screen } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { describe, expect, it, vi } from "vitest";
import { SourceConfigBox } from "@/components/SourceConfigBox";
import { TemplateConfigBox } from "@/components/TemplateConfigBox";
import type { ExcelRow } from "@/types";

const sourceRows: ExcelRow[] = [
  { Index: 0, DataList: ["姓名", "身份证号"] },
  { Index: 1, DataList: ["张三", "440101200001011234"] },
  { Index: 2, DataList: ["李四", "440101200001011235"] },
];

describe("config boxes interactive row selection", () => {
  it("源文件配置应支持通过预览点击微调数据起始行", async () => {
    const user = userEvent.setup();
    const onSetDataRowStart = vi.fn();

    render(
      <SourceConfigBox
        isSheetLoaded
        loading={false}
        filePath="/tmp/source.xlsx"
        sheets={[{ SheetName: "Sheet1" }]}
        currentSheetIndex={0}
        rows={sourceRows}
        rowRoles={["header", "data", "data"]}
        headerRowStart={0}
        headerRowEnd={0}
        isHeaderConfirmed={false}
        recommendationHints={[]}
        recommendationConfidence="medium"
        onImport={() => {}}
        onLoadFile={() => {}}
        onSheetChange={() => {}}
        onSetHeaderRowStart={() => {}}
        onSetHeaderRowEnd={() => {}}
        dataRowStart={1}
        onSetDataRowStart={onSetDataRowStart}
        onConfirmHeader={() => {}}
        onSkipHeader={() => {}}
      />,
    );

    await user.click(screen.getByRole("button", { name: "高级调整" }));
    await user.click(screen.getByRole("button", { name: "调整数据起始" }));
    await user.click(screen.getByRole("button", { name: "源文件第 3 行" }));

    expect(onSetDataRowStart).toHaveBeenCalledWith(2);
  });

  it("模板配置应支持通过预览点击微调表头终点", async () => {
    const user = userEvent.setup();
    const onSetTemplateHeaderRowEnd = vi.fn();

    render(
      <TemplateConfigBox
        templateSheets={[{ SheetName: "模板1" }]}
        currentTemplateSheetIndex={0}
        templateRows={sourceRows}
        rowRoles={["header", "data", "data"]}
        loading={false}
        templatePath="/tmp/template.xlsx"
        isTemplateHeaderConfirmed={false}
        recommendationHints={[]}
        recommendationConfidence="medium"
        templateHeaderRowStart={0}
        templateHeaderRowEnd={0}
        onUploadTemplate={() => {}}
        onTemplateSheetChange={() => {}}
        onSetTemplateHeaderRowStart={() => {}}
        onSetTemplateHeaderRowEnd={onSetTemplateHeaderRowEnd}
        onConfirmTemplateHeader={() => {}}
      />,
    );

    await user.click(screen.getByRole("button", { name: "高级调整" }));
    await user.click(screen.getByRole("button", { name: "调整表头终点" }));
    await user.click(screen.getByRole("button", { name: "模板第 2 行" }));

    expect(onSetTemplateHeaderRowEnd).toHaveBeenCalledWith(1);
  });
});
