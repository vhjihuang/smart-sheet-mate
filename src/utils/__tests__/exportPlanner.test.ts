// @vitest-environment node

import { afterAll, beforeAll, describe, expect, it } from "vitest";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import { buildMinimalCellWrites, inspectExportPlan } from "../../../electron/services/exportPlanner";
import { buildExportRules } from "../../../electron/services/exportRequest";
import type { ExportPayload } from "../../../electron/services/exportPlanner";

const tempRoot = path.join(os.tmpdir(), `smart-sheet-mate-plan-${Date.now()}`);
const sourcePath = path.join(tempRoot, "source.xlsx");
const templatePath = path.join(tempRoot, "template.xlsx");
const signedTemplatePath = path.join(tempRoot, "signed-template.xlsx");
const blankXlsTemplatePath = path.resolve(
  "fixtures/template-corpus/real-2026-summary/template-blank.xls",
);
const partialXlsTemplatePath = path.resolve(
  "fixtures/template-corpus/real-2026-summary/template-partial.xls",
);
const registrationXlsTemplatePath = path.resolve(
  "fixtures/template-corpus/real-2025-registration/template-blank.xls",
);
const basicEducationLedgerPath = path.resolve(
  "fixtures/template-corpus/real-2025-basic-education-ledger/template.xlsx",
);

const payloadFor = (templateFilePath = templatePath): ExportPayload => ({
  SourcePath: sourcePath,
  TemplatePath: templateFilePath,
  SourceHeaderRows: { Start: 0, End: 0 },
  DataRowStart: 1,
  TemplateHeaderRows: { Start: 0, End: 0 },
  TemplateDataRowStart: 1,
  CurrentSheetIndex: 0,
  TemplateSheetIndex: 0,
  TransformRules: [
    {
      targetColId: "col-0",
      targetName: "姓名",
      mappings: [{
        id: "mapping-1",
        sourceId: "src-0",
        sourceLabel: "姓名",
        steps: [],
      }],
      slotConfig: { type: "JOIN", separator: "" },
      forceText: false,
    },
  ],
});

const xlsPayloadFor = (
  templateFilePath = blankXlsTemplatePath,
  targetColumn = 2,
): ExportPayload => ({
  ...payloadFor(templateFilePath),
  TemplateHeaderRows: { Start: 2, End: 2 },
  TemplateDataRowStart: 3,
  TransformRules: [{
    ...payloadFor().TransformRules[0],
    targetColId: `col-${targetColumn}`,
  }],
});

const registrationPayloadFor = (targetColumn = 5): ExportPayload => ({
  ...xlsPayloadFor(registrationXlsTemplatePath, targetColumn),
  TemplateHeaderRows: { Start: 4, End: 4 },
  TemplateDataRowStart: 5,
});

const basicEducationLedgerPayload = (): ExportPayload => ({
  ...payloadFor(basicEducationLedgerPath),
  TemplateHeaderRows: { Start: 1, End: 1 },
  TemplateDataRowStart: 3,
  TemplateSheetIndex: 1,
  TransformRules: Array.from({ length: 27 }, (_, index) => ({
    targetColId: `col-${index + 1}`,
    targetName: `目标字段${index + 1}`,
    mappings: [{
      id: `mapping-${index + 1}`,
      sourceId: `src-${index}`,
      sourceLabel: `源字段${index + 1}`,
      steps: [],
    }],
    slotConfig: { type: "JOIN" as const, separator: "" },
    forceText: true,
  })),
});

const writeSource = async () => {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet("源数据");
  worksheet.getCell("A1").value = "姓名";
  worksheet.getCell("A2").value = "张三";
  worksheet.getCell("A3").value = "李四";
  await workbook.xlsx.writeFile(sourcePath);
};

const writeSourceRows = async (rows: string[][]) => {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet("源数据");
  rows.forEach((row, rowIndex) => {
    row.forEach((value, columnIndex) => {
      worksheet.getCell(rowIndex + 1, columnIndex + 1).value = value;
    });
  });
  await workbook.xlsx.writeFile(sourcePath);
};

const writeTemplate = async (configure?: (workbook: ExcelJS.Workbook) => void | Promise<void>) => {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet("数据填报");
  worksheet.getCell("A1").value = "姓名";
  worksheet.getCell("A2").numFmt = "@";
  worksheet.getCell("A3").numFmt = "@";
  workbook.addWorksheet("填表说明");
  await configure?.(workbook);
  await workbook.xlsx.writeFile(templatePath);
};

describe("导出填入计划", () => {
  beforeAll(async () => {
    await fs.mkdir(tempRoot, { recursive: true });
    await writeSource();
  });

  afterAll(async () => {
    await fs.rm(tempRoot, { recursive: true, force: true });
  });

  it("安全空白模板应生成写入范围和其他工作表信息", async () => {
    await writeTemplate();

    const result = await inspectExportPlan(payloadFor());

    expect(result.Status).toBe(1);
    expect(result.Plan?.canExport).toBe(true);
    expect(result.Plan?.compatibility.status).toBe("compatible");
    expect(result.Plan?.compatibility.summary.hasWorkbookProtection).toBe(false);
    expect(result.Plan?.writeStartRow).toBe(2);
    expect(result.Plan?.writeEndRow).toBe(3);
    expect(result.Plan?.templateSafeCapacity).toBe(2);
    expect(result.Plan?.templateLastSafeRow).toBe(3);
    expect(result.Plan?.capacityLimitingColumns).toEqual(["A"]);
    expect(result.Plan?.preservedSheets.map((sheet) => sheet.name)).toEqual(["填表说明"]);
  });

  it("BIFF8 空白模板应直接检查原文件并允许写入预留单元格", async () => {
    const result = await inspectExportPlan(xlsPayloadFor());

    expect(result.Status).toBe(1);
    expect(result.Plan?.canExport).toBe(true);
    expect(result.Plan?.templateSheetName).toBe("Sheet1");
    expect(result.Plan?.writeStartRow).toBe(4);
    expect(result.Plan?.writeEndRow).toBe(5);
    expect(result.Plan?.templateSafeCapacity).toBe(66);
    expect(result.Plan?.templateLastSafeRow).toBe(69);
    expect(result.Plan?.capacityLimitingColumns).toEqual(["C"]);
    expect(result.Plan?.writeTypeSummary).toEqual({
      textCellCount: 2,
      numericCellCount: 0,
      warningCellCount: 0,
    });
    expect(result.Plan?.issues).not.toEqual(expect.arrayContaining([
      expect.objectContaining({ code: "UNSAFE_TEMPLATE_FORMAT" }),
    ]));
  });

  it("BIFF8 部分填充模板应阻断已有内容覆盖", async () => {
    const result = await inspectExportPlan(xlsPayloadFor(partialXlsTemplatePath));

    expect(result.Plan?.canExport).toBe(false);
    expect(result.Plan?.templateSafeCapacity).toBe(0);
    expect(result.Plan?.templateLastSafeRow).toBe(3);
    expect(result.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "TARGET_CELLS_NOT_EMPTY",
        locations: expect.arrayContaining(["C4", "C5"]),
      }),
    ]));
  });

  it("BIFF8 部分填充模板调整到下一空行后应显示追加容量", async () => {
    const result = await inspectExportPlan({
      ...xlsPayloadFor(partialXlsTemplatePath),
      TemplateDataRowStart: 8,
    });

    expect(result.Plan?.canExport).toBe(true);
    expect(result.Plan?.writeStartRow).toBe(9);
    expect(result.Plan?.writeEndRow).toBe(10);
    expect(result.Plan?.templateSafeCapacity).toBe(61);
    expect(result.Plan?.templateLastSafeRow).toBe(69);
    expect(result.Plan?.capacityLimitingColumns).toEqual(["C"]);
  });

  it("BIFF8 容量应按实际映射列计算而不是只看使用范围", async () => {
    await writeSourceRows([
      ["姓名"],
      ...Array.from({ length: 16 }, (_, index) => [`测试${index + 1}`]),
    ]);

    try {
      const result = await inspectExportPlan(xlsPayloadFor(blankXlsTemplatePath, 0));

      expect(result.Plan?.canExport).toBe(true);
      expect(result.Plan?.writeEndRow).toBe(19);
      expect(result.Plan?.templateSafeCapacity).toBe(15);
      expect(result.Plan?.templateLastSafeRow).toBe(18);
      expect(result.Plan?.capacityLimitingColumns).toEqual(["A"]);
      expect(result.Plan?.issues).toEqual(expect.arrayContaining([
        expect.objectContaining({
          code: "MISSING_RESERVED_CELLS_IN_EXISTING_ROWS",
          level: "warning",
          locations: expect.arrayContaining(["A19"]),
        }),
      ]));
      expect(result.Plan?.issues).not.toEqual(expect.arrayContaining([
        expect.objectContaining({ code: "RESERVED_ROWS_INSUFFICIENT" }),
      ]));
    } finally {
      await writeSource();
    }
  });

  it("第二个 BIFF8 模板应使用自己的数据起始行和逐列容量", async () => {
    const allowed = await inspectExportPlan(registrationPayloadFor());
    expect(allowed.Plan?.canExport).toBe(true);
    expect(allowed.Plan?.writeStartRow).toBe(6);
    expect(allowed.Plan?.writeEndRow).toBe(7);
    expect(allowed.Plan?.templateSafeCapacity).toBe(66);
    expect(allowed.Plan?.templateLastSafeRow).toBe(71);
    expect(allowed.Plan?.capacityLimitingColumns).toEqual(["F"]);

    await writeSourceRows([
      ["姓名"],
      ...Array.from({ length: 16 }, (_, index) => [`测试${index + 1}`]),
    ]);
    try {
      const blocked = await inspectExportPlan(registrationPayloadFor(0));
      expect(blocked.Plan?.canExport).toBe(true);
      expect(blocked.Plan?.writeEndRow).toBe(21);
      expect(blocked.Plan?.templateSafeCapacity).toBe(15);
      expect(blocked.Plan?.templateLastSafeRow).toBe(20);
      expect(blocked.Plan?.capacityLimitingColumns).toEqual(["A"]);
      expect(blocked.Plan?.issues).toEqual(expect.arrayContaining([
        expect.objectContaining({
          code: "MISSING_RESERVED_CELLS_IN_EXISTING_ROWS",
          level: "warning",
          locations: expect.arrayContaining(["A21"]),
        }),
      ]));
    } finally {
      await writeSource();
    }
  });

  it("模板数据起始行应与表头结束行独立，并纳入计划指纹", async () => {
    await writeTemplate((workbook) => {
      const worksheet = workbook.worksheets[0];
      worksheet.getCell("A2").value = "此行填写说明，不是数据区";
      worksheet.getCell("A4").numFmt = "@";
      worksheet.getCell("A5").numFmt = "@";
    });
    const defaultPayload = payloadFor();
    const adjustedPayload = {
      ...payloadFor(),
      TemplateDataRowStart: 3,
    };

    const before = await inspectExportPlan(defaultPayload);
    const after = await inspectExportPlan(adjustedPayload);

    expect(before.Plan?.canExport).toBe(false);
    expect(after.Plan?.canExport).toBe(true);
    expect(after.Plan?.writeStartRow).toBe(4);
    expect(after.Plan?.writeEndRow).toBe(5);
    expect(after.Plan?.planToken).not.toBe(before.Plan?.planToken);
  });

  it("计划使用完整行清单，跳过空行和重复表头但保留疑似说明行", async () => {
    await writeSourceRows([
      ["姓名"],
      ["张三"],
      [""],
      ["姓名"],
      ["说明：请核对名单"],
      ["李四"],
    ]);
    await writeTemplate((workbook) => {
      workbook.worksheets[0].getCell("A4").numFmt = "@";
    });

    try {
      const result = await inspectExportPlan(payloadFor());

      expect(result.Plan?.sourceDataRowCount).toBe(3);
      expect(result.Plan?.sourceSkippedRowCount).toBe(2);
      expect(result.Plan?.sourceSkippedRows).toEqual([
        { rowNumber: 3, reason: "blank" },
        { rowNumber: 4, reason: "repeated-header" },
      ]);
      expect(result.Plan?.sourceReviewRows).toEqual([
        { rowNumber: 5, reason: "possible-note" },
      ]);
      expect(result.Plan?.issues).toEqual(expect.arrayContaining([
        expect.objectContaining({ code: "POSSIBLE_SOURCE_NOTES_INCLUDED", level: "warning" }),
      ]));
    } finally {
      await writeSource();
    }
  });

  it("源文件内容变化时计划指纹必须变化", async () => {
    await writeTemplate();
    const before = await inspectExportPlan(payloadFor());
    await writeSourceRows([
      ["姓名"],
      ["张三"],
      ["王五"],
    ]);

    try {
      const after = await inspectExportPlan(payloadFor());
      expect(after.Plan?.planToken).not.toBe(before.Plan?.planToken);
    } finally {
      await writeSource();
    }
  });

  it("目标区域已有内容时应阻断导出", async () => {
    await writeTemplate((workbook) => {
      workbook.worksheets[0].getCell("A3").value = "填表说明";
    });

    const result = await inspectExportPlan(payloadFor());

    expect(result.Plan?.canExport).toBe(false);
    expect(result.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "TARGET_CELLS_NOT_EMPTY",
        level: "error",
        locations: expect.arrayContaining(["A3"]),
      }),
    ]));
  });

  it("目标区域已有内容时默认阻断，用户授权后降级为警告并纳入计划指纹", async () => {
    await writeTemplate((workbook) => {
      workbook.worksheets[0].getCell("A3").value = "填表说明";
    });

    const blocked = await inspectExportPlan(payloadFor());
    const authorized = await inspectExportPlan({ ...payloadFor(), OverwriteAuthorized: true });

    expect(blocked.Plan?.canExport).toBe(false);
    expect(blocked.Plan?.overwriteAuthorized).toBe(false);
    expect(blocked.Plan?.occupiedMappedCells).toEqual(["A3"]);
    expect(blocked.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({ code: "TARGET_CELLS_NOT_EMPTY", level: "error" }),
    ]));

    expect(authorized.Plan?.canExport).toBe(true);
    expect(authorized.Plan?.overwriteAuthorized).toBe(true);
    expect(authorized.Plan?.occupiedMappedCells).toEqual(["A3"]);
    expect(authorized.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "TARGET_CELLS_OVERWRITE_AUTHORIZED",
        level: "warning",
        locations: ["A3"],
      }),
    ]));
    expect(authorized.Plan?.planToken).not.toBe(blocked.Plan?.planToken);
  });

  it("行已存在但缺少目标单元格时应降级为警告", async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("数据填报");
    worksheet.getCell("A1").value = "姓名";
    worksheet.getCell("A2").numFmt = "@";
    worksheet.getCell("B3").value = { formula: "1+1" };
    workbook.addWorksheet("填表说明");
    await workbook.xlsx.writeFile(templatePath);

    const result = await inspectExportPlan(payloadFor());

    expect(result.Plan?.canExport).toBe(true);
    expect(result.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "MISSING_RESERVED_CELLS_IN_EXISTING_ROWS",
        level: "warning",
        locations: ["A3"],
      }),
    ]));
    expect(result.Plan?.issues).not.toEqual(expect.arrayContaining([
      expect.objectContaining({ code: "RESERVED_ROWS_INSUFFICIENT" }),
    ]));
  });

  it("缺少的行不在末尾时仍应阻断导出", async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("数据填报");
    worksheet.getCell("A1").value = "姓名";
    worksheet.getCell("A2").numFmt = "@";
    worksheet.getCell("A5").value = "页脚";
    workbook.addWorksheet("填表说明");
    await workbook.xlsx.writeFile(templatePath);

    const result = await inspectExportPlan(payloadFor());

    expect(result.Plan?.canExport).toBe(false);
    expect(result.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "RESERVED_ROWS_INSUFFICIENT",
        level: "error",
        locations: ["A3"],
      }),
    ]));
  });

  it("映射目标本身是公式时仍应阻断覆盖", async () => {
    await writeTemplate((workbook) => {
      workbook.worksheets[0].getCell("A2").value = { formula: "ROW()" };
    });

    const result = await inspectExportPlan(payloadFor());

    expect(result.Plan?.canExport).toBe(false);
    expect(result.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "TARGET_CELLS_NOT_EMPTY",
        locations: expect.arrayContaining(["A2"]),
      }),
    ]));
  });

  it("写入区域与合并单元格冲突时应阻断导出", async () => {
    await writeTemplate((workbook) => {
      workbook.worksheets[0].mergeCells("A2:B2");
    });

    const result = await inspectExportPlan(payloadFor());

    expect(result.Plan?.canExport).toBe(false);
    expect(result.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "MERGED_RANGE_CONFLICT",
        locations: expect.arrayContaining(["A2:B2"]),
      }),
    ]));
  });

  it("目标工作表受保护时应阻断，避免绕过模板权限", async () => {
    await writeTemplate(async (workbook) => {
      await workbook.worksheets[0].protect("template-password", {});
    });

    const result = await inspectExportPlan(payloadFor());

    expect(result.Plan?.canExport).toBe(false);
    expect(result.Plan?.compatibility.status).toBe("blocked");
    expect(result.Plan?.compatibility.summary.targetSheetProtected).toBe(true);
    expect(result.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "TARGET_SHEET_PROTECTED",
        level: "error",
      }),
    ]));
  });

  it("模板含数字签名组件时应阻断，避免生成失效签名", async () => {
    await writeTemplate();
    const zip = await JSZip.loadAsync(await fs.readFile(templatePath));
    zip.file("_xmlsignatures/sig1.xml", "<Signature>test-only</Signature>");
    await fs.writeFile(signedTemplatePath, await zip.generateAsync({ type: "nodebuffer" }));

    const result = await inspectExportPlan(payloadFor(signedTemplatePath));

    expect(result.Plan?.canExport).toBe(false);
    expect(result.Plan?.compatibility.summary.hasDigitalSignature).toBe(true);
    expect(result.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "DIGITAL_SIGNATURE_INVALIDATED",
        level: "error",
      }),
    ]));
  });

  it("模板含公式时应允许导出，并说明公式将原样保留", async () => {
    await writeTemplate((workbook) => {
      workbook.worksheets[1].getCell("A1").value = { formula: "COUNTA('数据填报'!A2:A3)" };
    });

    const result = await inspectExportPlan(payloadFor());

    expect(result.Plan?.canExport).toBe(true);
    expect(result.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "FORMULAS_PRESERVED",
        level: "warning",
        locations: expect.arrayContaining(["填表说明!A1"]),
      }),
    ]));
  });

  it("计划应展示基于模板格式得出的写入类型和日期降级风险", async () => {
    await writeTemplate((workbook) => {
      workbook.worksheets[0].getCell("A2").numFmt = "yyyy-mm-dd";
      workbook.worksheets[0].getCell("A3").numFmt = "yyyy-mm-dd";
    });

    const result = await inspectExportPlan(payloadFor());

    expect(result.Plan?.writeTypeSummary).toEqual({
      textCellCount: 2,
      numericCellCount: 0,
      warningCellCount: 2,
    });
    expect(result.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "DATE_VALUES_KEPT_AS_TEXT",
        level: "warning",
        locations: ["A2", "A3"],
      }),
    ]));
  });

  it("列级格式体检应覆盖映射列全部连续安全预留单元格", async () => {
    await writeTemplate((workbook) => {
      workbook.worksheets[0].getCell("A4").numFmt = "@";
    });

    const result = await inspectExportPlan(payloadFor());

    expect(result.Plan?.columnFormats).toEqual([expect.objectContaining({
      column: "A",
      targetName: "姓名",
      inspectedCellCount: 3,
      mixed: false,
      unknownCellCount: 0,
      variants: [expect.objectContaining({
        formatKind: "text",
        formatCode: "@",
        styleSource: "cell",
        cellCount: 3,
        locations: ["A2", "A3", "A4"],
      })],
    })]);
  });

  it("同一目标列格式不一致时应列出格式来源和差异地址", async () => {
    await writeTemplate((workbook) => {
      workbook.worksheets[0].getCell("A3").numFmt = "0.00";
    });

    const result = await inspectExportPlan(payloadFor());
    const format = result.Plan?.columnFormats[0];

    expect(format).toEqual(expect.objectContaining({
      column: "A",
      inspectedCellCount: 2,
      mixed: true,
      unknownCellCount: 0,
    }));
    expect(format?.variants).toEqual(expect.arrayContaining([
      expect.objectContaining({
        formatKind: "text",
        formatCode: "@",
        locations: ["A2"],
      }),
      expect.objectContaining({
        formatKind: "number",
        formatCode: "0.00",
        locations: ["A3"],
      }),
    ]));
    expect(result.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "MIXED_TEMPLATE_COLUMN_FORMATS",
        level: "warning",
        locations: ["A2", "A3"],
      }),
    ]));
  });

  it("无法解释的自定义格式不能无提示继续", async () => {
    await writeTemplate((workbook) => {
      workbook.worksheets[0].getCell("A2").numFmt = '"仅显示"';
      workbook.worksheets[0].getCell("A3").numFmt = '"仅显示"';
    });

    const result = await inspectExportPlan(payloadFor());

    expect(result.Plan?.canExport).toBe(true);
    expect(result.Plan?.columnFormats[0]).toEqual(expect.objectContaining({
      unknownCellCount: 2,
      variants: [expect.objectContaining({
        formatKind: "unknown",
        formatCode: '"仅显示"',
        locations: ["A2", "A3"],
      })],
    }));
    expect(result.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "UNKNOWN_TEMPLATE_CELL_FORMATS",
        level: "warning",
        locations: ["A2", "A3"],
      }),
    ]));
  });

  it("写入类型判断应使用转换后的最终值", async () => {
    await writeSourceRows([
      ["成绩"],
      [" 92.5 "],
      [" 10 "],
    ]);
    await writeTemplate((workbook) => {
      workbook.worksheets[0].getCell("A2").numFmt = "0.00";
      workbook.worksheets[0].getCell("A3").numFmt = "0.00";
    });

    try {
      const result = await inspectExportPlan({
        ...payloadFor(),
        TransformRules: [{
          ...payloadFor().TransformRules[0],
          targetName: "成绩",
          mappings: [{
            ...payloadFor().TransformRules[0].mappings[0],
            sourceLabel: "成绩",
            steps: [{ type: "TRIM", params: {} }],
          }],
        }],
      });

      expect(result.Plan?.writeTypeSummary).toEqual({
        textCellCount: 0,
        numericCellCount: 2,
        warningCellCount: 0,
      });
      expect(result.Plan?.issues).not.toEqual(expect.arrayContaining([
        expect.objectContaining({ code: "NUMERIC_FORMAT_VALUE_MISMATCH" }),
      ]));
    } finally {
      await writeSource();
    }
  });

  it("模板末尾缺少预留行时应追加，并复制上一行样式", async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("数据填报");
    worksheet.getCell("A1").value = "姓名";
    worksheet.getCell("A2").numFmt = "@";
    workbook.addWorksheet("填表说明");
    await workbook.xlsx.writeFile(templatePath);

    const result = await inspectExportPlan(payloadFor());

    expect(result.Plan?.canExport).toBe(true);
    expect(result.Plan?.templateSafeCapacity).toBe(2);
    expect(result.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "APPEND_ROWS_WITH_CLONED_STYLE",
        level: "warning",
        locations: expect.arrayContaining(["第 3 行"]),
      }),
    ]));
    expect(result.Plan?.issues).not.toEqual(expect.arrayContaining([
      expect.objectContaining({ code: "RESERVED_ROWS_INSUFFICIENT" }),
    ]));
  });

  it("写入行含未映射固定内容时应阻断，避免误用说明区域", async () => {
    await writeTemplate((workbook) => {
      workbook.worksheets[0].getCell("B3").value = "此处为说明";
    });

    const result = await inspectExportPlan(payloadFor());

    expect(result.Plan?.canExport).toBe(false);
    expect(result.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "STATIC_CONTENT_IN_WRITE_ROWS",
        level: "error",
        locations: expect.arrayContaining(["B3"]),
      }),
    ]));
  });

  it("完整连续的预填序号列应保留，不能阻断其他预留列写入", async () => {
    await writeSourceRows([
      Array.from({ length: 27 }, (_, index) => `源字段${index + 1}`),
      ...Array.from({ length: 67 }, (_, rowIndex) => (
        Array.from({ length: 27 }, (_, columnIndex) => `V${rowIndex + 1}-${columnIndex + 1}`)
      )),
    ]);

    try {
      const result = await inspectExportPlan(basicEducationLedgerPayload());

      expect(result.Plan?.canExport).toBe(true);
      expect(result.Plan?.templateSheetName).toBe("学生台账（基教）");
      expect(result.Plan?.writeStartRow).toBe(4);
      expect(result.Plan?.writeEndRow).toBe(70);
      expect(result.Plan?.templateSafeCapacity).toBe(67);
      expect(result.Plan?.issues).toEqual(expect.arrayContaining([
        expect.objectContaining({
          code: "PREFILLED_SEQUENCE_PRESERVED",
          level: "warning",
          message: expect.stringContaining("67 个连续预填序号"),
          locations: expect.arrayContaining(["A4", "A15"]),
        }),
      ]));
      expect(result.Plan?.issues).not.toEqual(expect.arrayContaining([
        expect.objectContaining({ code: "STATIC_CONTENT_IN_WRITE_ROWS" }),
      ]));
    } finally {
      await writeSource();
    }
  });

  it("序号列断号时仍应作为未映射固定内容阻断", async () => {
    await writeTemplate((workbook) => {
      const worksheet = workbook.worksheets[0];
      worksheet.getCell("A1").value = "序号";
      worksheet.getCell("B1").value = "姓名";
      worksheet.getCell("A2").value = 1;
      worksheet.getCell("A3").value = 3;
      worksheet.getCell("B2").numFmt = "@";
      worksheet.getCell("B3").numFmt = "@";
    });
    const result = await inspectExportPlan({
      ...payloadFor(),
      TransformRules: [{
        ...payloadFor().TransformRules[0],
        targetColId: "col-1",
      }],
    });

    expect(result.Plan?.canExport).toBe(false);
    expect(result.Plan?.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "STATIC_CONTENT_IN_WRITE_ROWS",
        level: "error",
        locations: expect.arrayContaining(["A2", "A3"]),
      }),
    ]));
  });
});

describe("固定值与序号映射", () => {
  it("没有源列也能写入固定值和 1..N 序号，并标记为可覆盖", () => {
    const rules = buildExportRules([
      { targetColId: "col-0", sequence: true },
      { targetColId: "col-1", value: "汉族" },
      { targetColId: "col-2", sourceId: "src-0" },
    ]);

    const writes = buildMinimalCellWrites([["张三"], ["李四"]], rules, 4, 4);

    expect(writes).toEqual([
      { row: 4, column: 1, value: "1", forceText: false, overwrite: true },
      { row: 4, column: 2, value: "汉族", forceText: false, overwrite: true },
      { row: 4, column: 3, value: "张三", forceText: false, overwrite: false },
      { row: 5, column: 1, value: "2", forceText: false, overwrite: true },
      { row: 5, column: 2, value: "汉族", forceText: false, overwrite: true },
      { row: 5, column: 3, value: "李四", forceText: false, overwrite: false },
    ]);
  });

  it("兼容 { op, value } 步骤写法，无法识别的步骤整条映射不写", () => {
    const rules = buildExportRules([
      {
        targetColId: "col-0",
        sourceId: "src-0",
        steps: [{ op: "PREFIX", value: "G" }] as never,
      },
      {
        targetColId: "col-1",
        sourceId: "src-0",
        steps: [{ op: "UNKNOWN_STEP" }] as never,
      },
    ]);

    const writes = buildMinimalCellWrites([["450881201111021717"]], rules, 1);

    expect(writes).toEqual([
      { row: 1, column: 1, value: "G450881201111021717", forceText: false, overwrite: false },
    ]);
  });
});
