import { createHash } from "node:crypto";
import { createRequire } from "node:module";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import { fileURLToPath } from "node:url";
import JSZip from "jszip";
import XLSX from "xlsx";

const require = createRequire(import.meta.url);
const scriptDir = path.dirname(fileURLToPath(import.meta.url));
const projectRoot = path.resolve(scriptDir, "..");
const corpusRoot = path.join(projectRoot, "fixtures/template-corpus");
const reportRoot = path.join(projectRoot, ".audit/s5-release-regression");
const manifest = JSON.parse(await fs.readFile(path.join(corpusRoot, "manifest.json"), "utf8"));
const PRODUCT_OFFICE_TARGET = {
  productTarget: "Windows 10/11 + WPS Office",
  application: "WPS Office",
};

const {
  buildMinimalCellWrites,
  computeExportPlanToken,
  inspectExportPlan,
} = require(path.join(
  projectRoot,
  "dist-electron/electron/services/exportPlanner.js",
));
const {
  exportMinimalXls,
  inspectMinimalXlsWriteTypes,
} = require(path.join(
  projectRoot,
  "dist-electron/electron/services/minimalXlsExporter.js",
));
const {
  exportMinimalXlsx,
  inspectMinimalXlsxWriteTypes,
} = require(path.join(
  projectRoot,
  "dist-electron/electron/services/minimalXlsxExporter.js",
));

const assert = (condition, message) => {
  if (!condition) throw new Error(message);
};

const columnName = (columnIndex) => {
  let value = columnIndex;
  let name = "";
  while (value > 0) {
    value -= 1;
    name = String.fromCharCode(65 + (value % 26)) + name;
    value = Math.floor(value / 26);
  }
  return name;
};

const mergeSnapshot = (workbook) => workbook.SheetNames.map((sheetName) => ({
  sheetName,
  merges: (workbook.Sheets[sheetName]["!merges"] ?? [])
    .map(XLSX.utils.encode_range)
    .sort(),
}));

const valuedCellSnapshot = (workbook, targetSheetIndex, excludedAddresses) => {
  const snapshot = [];
  workbook.SheetNames.forEach((sheetName, sheetIndex) => {
    const worksheet = workbook.Sheets[sheetName];
    Object.keys(worksheet)
      .filter((address) => !address.startsWith("!"))
      .sort()
      .forEach((address) => {
        if (sheetIndex === targetSheetIndex && excludedAddresses.has(address)) return;
        const cell = worksheet[address];
        if (!cell || (cell.v === undefined && cell.f === undefined)) return;
        snapshot.push({
          sheetName,
          address,
          type: cell.t ?? null,
          value: cell.v ?? null,
          formula: cell.f ?? null,
        });
      });
  });
  return snapshot;
};

const readWorkbook = (filePath) => XLSX.readFile(filePath, {
  raw: true,
  cellFormula: true,
  cellNF: true,
});

const writeSourceWorkbook = async (filePath, columns, rowCount, ordinalStart) => {
  const rows = [
    columns.map((column) => column.sourceHeader),
    ...Array.from({ length: rowCount }, (_, rowIndex) => (
      columns.map((column) => column.value(ordinalStart + rowIndex))
    )),
  ];
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), "源数据");
  XLSX.writeFile(workbook, filePath, { bookType: "xlsx" });
  return rows.slice(1).map((row) => row.map((value) => String(value ?? "")));
};

const buildRules = (columns) => columns.map((column, sourceIndex) => ({
  targetColId: `col-${column.targetIndex}`,
  targetName: column.targetName,
  mappings: [{
    id: `mapping-${sourceIndex}`,
    sourceId: `src-${sourceIndex}`,
    sourceLabel: column.sourceHeader,
    steps: [],
  }],
  slotConfig: { type: "JOIN", separator: "" },
  forceText: column.forceText,
}));

const payloadFor = (scenario, sourcePath, columns, templateDataRowStart) => ({
  SourcePath: sourcePath,
  TemplatePath: scenario.templatePath,
  SourceHeaderRows: { Start: 0, End: 0 },
  DataRowStart: 1,
  TemplateHeaderRows: {
    Start: scenario.templateHeaderRow - 1,
    End: scenario.templateHeaderRow - 1,
  },
  TemplateDataRowStart: templateDataRowStart,
  CurrentSheetIndex: 0,
  TemplateSheetIndex: scenario.targetSheetIndex,
  TransformRules: buildRules(columns),
});

const summaryValue = (targetIndex, ordinal) => {
  const values = {
    0: ordinal,
    1: `2024年级${ordinal}班`,
    2: `测试学生${ordinal}`,
    3: `9900002012010100${String(ordinal).padStart(2, "0")}`,
    4: ordinal % 2 === 0 ? "女" : "男",
    5: ordinal % 3 === 0 ? "壮族" : "汉族",
    6: `G9900002012010100${String(ordinal).padStart(2, "0")}`,
    7: `2012-${String(((ordinal - 1) % 12) + 1).padStart(2, "0")}-01`,
    8: 14,
    10: `测试省测试市示例路${ordinal}号`,
    11: `测试市测试区示例街${ordinal}号`,
    12: `测试家长${ordinal}`,
    13: `1900000${String(ordinal).padStart(4, "0")}`,
    14: "虚构测试数据",
  };
  return values[targetIndex];
};

const registrationValue = (targetIndex, ordinal) => {
  const values = {
    0: ordinal,
    1: "测试学校",
    2: "初中",
    3: "测试镇",
    4: `2024年级${ordinal}班`,
    5: `测试学生${ordinal}`,
    6: `9900002012010100${String(ordinal).padStart(2, "0")}`,
    7: ordinal % 2 === 0 ? "女" : "男",
    8: `测试省测试市示例路${ordinal}号`,
    9: `测试市测试区示例街${ordinal}号`,
    10: `测试家长${ordinal}`,
    11: `1900000${String(ordinal).padStart(4, "0")}`,
    12: `测试教师${ordinal}`,
    13: "虚构测试数据",
  };
  return values[targetIndex];
};

const makeSummaryColumns = (expected) => expected.columns
  .filter((column) => column.decision !== "do-not-write")
  .map((column) => {
    const targetIndex = XLSX.utils.decode_col(column.target);
    return {
      targetIndex,
      targetName: column.header || column.target,
      sourceHeader: column.sourceHeader || column.header || column.target,
      forceText: column.decision.includes("force-text"),
      value: (ordinal) => summaryValue(targetIndex, ordinal),
    };
  });

const makeRegistrationColumns = (expected) => expected.columns.map((column) => {
  const targetIndex = XLSX.utils.decode_col(column.target);
  return {
    targetIndex,
    targetName: column.header,
    sourceHeader: column.header,
    forceText: column.expectedType === "force-text",
    value: (ordinal) => registrationValue(targetIndex, ordinal),
  };
});

const makeLedgerColumns = (expected) => expected.sheet.fixedValues[1]
  .slice(1)
  .map((header, offset) => {
    const targetIndex = offset + 1;
    return {
      targetIndex,
      targetName: header,
      sourceHeader: header,
      forceText: true,
      value: (ordinal) => `虚构${ordinal}-${targetIndex}`,
    };
  });

const createScenarios = async () => {
  const scenarios = [];
  for (const entry of manifest.cases) {
    const expected = JSON.parse(await fs.readFile(path.join(corpusRoot, entry.expected), "utf8"));
    const templatePath = path.join(corpusRoot, entry.template);
    if (entry.id.startsWith("real-2026-summary")) {
      const partial = entry.scenario === "partial";
      scenarios.push({
        id: entry.id,
        format: "xls",
        templatePath,
        expected,
        targetSheetIndex: 0,
        targetSheetName: expected.sheet.name,
        templateHeaderRow: expected.sheet.headerRows.end,
        templateDataRowStart: partial
          ? expected.scenarios.partial.nextBlankRow - 1
          : expected.sheet.dataRows.start - 1,
        writeRowCount: partial
          ? expected.scenarios.partial.safeAppendCapacityForAllColumns
          : expected.scenarios.blank.safeCapacityForAllColumns,
        expectedSafeCapacity: partial
          ? expected.scenarios.partial.safeAppendCapacityForAllColumns
          : expected.scenarios.blank.safeCapacityForAllColumns,
        ordinalStart: partial ? expected.scenarios.partial.existingDataRows + 1 : 1,
        columns: makeSummaryColumns(expected),
        negativeChecks: [
          ...(partial ? [{
            name: "occupied-start-row",
            templateDataRowStart: expected.sheet.dataRows.start - 1,
            rowCount: 1,
            expectedIssue: "TARGET_CELLS_NOT_EMPTY",
          }] : []),
          {
            name: "reserved-capacity-exceeded",
            templateDataRowStart: partial
              ? expected.scenarios.partial.nextBlankRow - 1
              : expected.sheet.dataRows.start - 1,
            rowCount: (partial
              ? expected.scenarios.partial.safeAppendCapacityForAllColumns
              : expected.scenarios.blank.safeCapacityForAllColumns) + 1,
            expectedWarning: "MISSING_RESERVED_CELLS_IN_EXISTING_ROWS",
          },
        ],
      });
      continue;
    }
    if (entry.id.startsWith("real-2025-registration")) {
      const partial = entry.scenario === "partial";
      scenarios.push({
        id: entry.id,
        format: "xls",
        templatePath,
        expected,
        targetSheetIndex: 0,
        targetSheetName: expected.sheet.name,
        templateHeaderRow: expected.sheet.headerRows.end,
        templateDataRowStart: partial
          ? expected.scenarios.partial.nextBlankRow - 1
          : expected.sheet.dataRows.start - 1,
        writeRowCount: partial
          ? expected.scenarios.partial.safeAppendCapacityForAllColumns
          : expected.scenarios.blank.safeCapacityForAllColumns,
        expectedSafeCapacity: partial
          ? expected.scenarios.partial.safeAppendCapacityForAllColumns
          : expected.scenarios.blank.safeCapacityForAllColumns,
        ordinalStart: partial ? expected.scenarios.partial.existingDataRows + 1 : 1,
        columns: makeRegistrationColumns(expected),
        negativeChecks: [
          ...(partial ? [{
            name: "occupied-start-row",
            templateDataRowStart: expected.sheet.dataRows.start - 1,
            rowCount: 1,
            expectedIssue: "TARGET_CELLS_NOT_EMPTY",
          }] : []),
          {
            name: "reserved-capacity-exceeded",
            templateDataRowStart: partial
              ? expected.scenarios.partial.nextBlankRow - 1
              : expected.sheet.dataRows.start - 1,
            rowCount: (partial
              ? expected.scenarios.partial.safeAppendCapacityForAllColumns
              : expected.scenarios.blank.safeCapacityForAllColumns) + 1,
            expectedWarning: "MISSING_RESERVED_CELLS_IN_EXISTING_ROWS",
          },
        ],
      });
      continue;
    }
    const ledgerColumns = makeLedgerColumns(expected);
    scenarios.push({
      id: entry.id,
      format: "xlsx",
      templatePath,
      expected,
      targetSheetIndex: expected.workbook.correctTargetSheetIndex,
      targetSheetName: expected.workbook.correctTargetSheet,
      targetWorksheetEntry: "xl/worksheets/sheet2.xml",
      templateHeaderRow: expected.sheet.headerRows.end,
      templateDataRowStart: expected.sheet.dataRows.start - 1,
      writeRowCount: expected.sheet.dataRows.reservationByColumns["B:AB"].capacity,
      expectedSafeCapacity: expected.sheet.dataRows.reservationByColumns["B:AB"].capacity,
      ordinalStart: 1,
      columns: ledgerColumns,
      negativeChecks: [{
        name: "prefilled-sequence-overwrite",
        templateDataRowStart: expected.sheet.dataRows.start - 1,
        rowCount: 1,
        expectedIssue: "TARGET_CELLS_NOT_EMPTY",
        columns: [{
          targetIndex: 0,
          targetName: "序号",
          sourceHeader: "序号",
          forceText: false,
          value: () => 999,
        }],
      }],
    });
  }
  return scenarios;
};

const digest = (buffer) => createHash("sha256").update(buffer).digest("hex");

const inspectXlsxChanges = async (templatePath, outputPath, allowedEntries) => {
  const [beforeZip, afterZip] = await Promise.all([
    JSZip.loadAsync(await fs.readFile(templatePath)),
    JSZip.loadAsync(await fs.readFile(outputPath)),
  ]);
  const beforeNames = Object.keys(beforeZip.files).sort();
  const afterNames = Object.keys(afterZip.files).sort();
  assert(JSON.stringify(beforeNames) === JSON.stringify(afterNames), "OOXML 组件清单发生变化");
  const changedEntries = [];
  for (const entryName of beforeNames) {
    if (beforeZip.files[entryName].dir) continue;
    const [before, after] = await Promise.all([
      beforeZip.files[entryName].async("nodebuffer"),
      afterZip.files[entryName].async("nodebuffer"),
    ]);
    if (digest(before) !== digest(after)) changedEntries.push(entryName);
  }
  const unexpected = changedEntries.filter((entryName) => !allowedEntries.includes(entryName));
  assert(unexpected.length === 0, `OOXML 非目标组件发生变化：${unexpected.join("、")}`);
  return changedEntries;
};

const checkNegativePlan = async (scenario, check, tempRoot) => {
  const columns = check.columns ?? scenario.columns;
  const sourcePath = path.join(tempRoot, `${scenario.id}-${check.name}-source.xlsx`);
  await writeSourceWorkbook(sourcePath, columns, check.rowCount, scenario.ordinalStart);
  const response = await inspectExportPlan(payloadFor(
    scenario,
    sourcePath,
    columns,
    check.templateDataRowStart,
  ));
  assert(response.Status === 1 && response.Plan, `${check.name} 未生成可检查的计划`);
  const issueCodes = response.Plan.issues
    .filter((issue) => issue.level === "error")
    .map((issue) => issue.code);
  if (check.expectedWarning) {
    assert(response.Plan.canExport === true, `${check.name} 本应允许导出但计划阻断`);
    const warningCodes = response.Plan.issues
      .filter((issue) => issue.level === "warning")
      .map((issue) => issue.code);
    assert(
      warningCodes.includes(check.expectedWarning),
      `${check.name} 缺少警告 ${check.expectedWarning}，实际为 ${warningCodes.join("、")}`,
    );
    return {
      name: check.name,
      status: "passed",
      expectedWarning: check.expectedWarning,
      actualWarningCodes: warningCodes,
    };
  }
  assert(response.Plan.canExport === false, `${check.name} 本应阻断但计划允许导出`);
  assert(
    issueCodes.includes(check.expectedIssue),
    `${check.name} 缺少阻断 ${check.expectedIssue}，实际为 ${issueCodes.join("、")}`,
  );
  return {
    name: check.name,
    status: "passed",
    expectedIssue: check.expectedIssue,
    actualIssueCodes: issueCodes,
  };
};

const verifyFormulaCells = (scenario, outputWorkbook) => {
  const formulaCells = scenario.expected.preservation?.formulaCells ?? [];
  formulaCells.forEach(({ sheet, address, formula }) => {
    assert(outputWorkbook.Sheets[sheet], `输出缺少公式工作表 ${sheet}`);
    assert(
      outputWorkbook.Sheets[sheet][address]?.f === formula,
      `${sheet}!${address} 公式发生变化`,
    );
  });
  return formulaCells.length;
};

const runAllowedExport = async (scenario, tempRoot) => {
  const sourcePath = path.join(tempRoot, `${scenario.id}-source.xlsx`);
  const outputPath = path.join(tempRoot, `${scenario.id}-output.${scenario.format}`);
  const sourceRows = await writeSourceWorkbook(
    sourcePath,
    scenario.columns,
    scenario.writeRowCount,
    scenario.ordinalStart,
  );
  const payload = payloadFor(
    scenario,
    sourcePath,
    scenario.columns,
    scenario.templateDataRowStart,
  );
  const response = await inspectExportPlan(payload);
  assert(response.Status === 1 && response.Plan, "允许场景未生成填入计划");
  const plan = response.Plan;
  assert(plan.canExport, `允许场景被阻断：${plan.issues.map((issue) => issue.code).join("、")}`);
  assert(plan.templateSheetName === scenario.targetSheetName, "计划写入了错误的工作表");
  assert(plan.writeStartRow === scenario.templateDataRowStart + 1, "计划写入起始行错误");
  assert(plan.writeEndRow === plan.writeStartRow + scenario.writeRowCount - 1, "计划写入结束行错误");
  assert(plan.templateSafeCapacity === scenario.expectedSafeCapacity, "计划安全容量与标准答案不一致");
  assert(plan.mappedColumnCount === scenario.columns.length, "计划映射列数错误");

  const [sourceBuffer, templateBuffer] = await Promise.all([
    fs.readFile(sourcePath),
    fs.readFile(scenario.templatePath),
  ]);
  assert(
    plan.planToken === computeExportPlanToken(payload, sourceBuffer, templateBuffer),
    "计划指纹与当前文件或配置不一致",
  );

  const writes = buildMinimalCellWrites(
    sourceRows,
    payload.TransformRules,
    plan.writeStartRow,
  );
  const decisions = scenario.format === "xlsx"
    ? await inspectMinimalXlsxWriteTypes(
      scenario.templatePath,
      scenario.targetSheetIndex,
      writes,
      templateBuffer,
    )
    : await inspectMinimalXlsWriteTypes(
      scenario.templatePath,
      scenario.targetSheetIndex,
      writes,
      templateBuffer,
    );
  const decisionMap = new Map(decisions.map((decision) => [decision.address, decision]));
  const verification = scenario.format === "xlsx"
    ? await exportMinimalXlsx(
      scenario.templatePath,
      outputPath,
      scenario.targetSheetIndex,
      writes,
      templateBuffer,
    )
    : await exportMinimalXls(
      scenario.templatePath,
      outputPath,
      scenario.targetSheetIndex,
      writes,
      templateBuffer,
    );

  assert(verification.modifiedCellCount === writes.length, "生产导出器写入数量错误");
  const templateWorkbook = readWorkbook(scenario.templatePath);
  const outputWorkbook = readWorkbook(outputPath);
  assert(
    JSON.stringify(outputWorkbook.SheetNames) === JSON.stringify(templateWorkbook.SheetNames),
    "导出后工作表名称或顺序发生变化",
  );
  assert(
    JSON.stringify(mergeSnapshot(outputWorkbook)) === JSON.stringify(mergeSnapshot(templateWorkbook)),
    "导出后合并区域发生变化",
  );

  const excludedAddresses = new Set(writes.map(({ row, column }) => `${columnName(column)}${row}`));
  assert(
    JSON.stringify(valuedCellSnapshot(outputWorkbook, scenario.targetSheetIndex, excludedAddresses))
      === JSON.stringify(valuedCellSnapshot(
        templateWorkbook,
        scenario.targetSheetIndex,
        excludedAddresses,
      )),
    "导出后非目标已有内容发生变化",
  );

  const outputSheet = outputWorkbook.Sheets[outputWorkbook.SheetNames[scenario.targetSheetIndex]];
  writes.forEach((write) => {
    const address = `${columnName(write.column)}${write.row}`;
    const decision = decisionMap.get(address);
    const expectedValue = decision?.writeAs === "number" && decision.numberValue !== undefined
      ? Number(decision.numberValue)
      : write.value;
    const actualValue = outputSheet[address]?.v ?? "";
    assert(actualValue === expectedValue, `${address} 写入值错误`);
  });

  const outputBytes = await fs.readFile(outputPath);
  const magic = outputBytes.subarray(0, 8).toString("hex");
  if (scenario.format === "xlsx") {
    assert(magic.startsWith("504b"), "XLSX 输出不是 OOXML ZIP 容器");
  } else {
    assert(magic === "d0cf11e0a1b11ae1", "XLS 输出不是 OLE2/BIFF8 容器");
  }

  const changedEntries = scenario.format === "xlsx"
    ? await inspectXlsxChanges(scenario.templatePath, outputPath, [
      "xl/workbook.xml",
      scenario.targetWorksheetEntry,
    ])
    : [];
  const verifiedFormulaCount = verifyFormulaCells(scenario, outputWorkbook);
  const evidenceOutputPath = path.join(
    reportRoot,
    "outputs",
    `${scenario.id}-output.${scenario.format}`,
  );
  await fs.mkdir(path.dirname(evidenceOutputPath), { recursive: true });
  await fs.copyFile(outputPath, evidenceOutputPath);

  return {
    status: "passed",
    plan: {
      templateSheetName: plan.templateSheetName,
      writeStartRow: plan.writeStartRow,
      writeEndRow: plan.writeEndRow,
      sourceDataRowCount: plan.sourceDataRowCount,
      mappedColumnCount: plan.mappedColumnCount,
      templateSafeCapacity: plan.templateSafeCapacity,
      warningCodes: plan.issues
        .filter((issue) => issue.level === "warning")
        .map((issue) => issue.code),
    },
    export: {
      outputFormat: scenario.format,
      writtenCellCount: writes.length,
      verification,
      independentlyVerifiedFormulaCount: verifiedFormulaCount,
      changedOoxmlEntries: changedEntries,
      evidenceFile: path.relative(projectRoot, evidenceOutputPath),
    },
  };
};

const renderMarkdown = (report) => {
  const releaseStatusLabels = {
    passed: "通过",
    "automation-failed": "自动回归失败",
    "pending-target-office-check": "待确认并检查目标办公软件",
    "pending-office-open-check": "待办公软件打开检查",
    "office-evidence-invalid": "办公软件证据与当前输出不匹配",
  };
  const lines = [
    "# S5 多模板发布回归",
    "",
    `- 生成时间：${report.generatedAt}`,
    `- 自动回归：${report.automationStatus === "passed" ? "通过" : "失败"}`,
    `- S5 发布状态：${releaseStatusLabels[report.releaseStatus] ?? report.releaseStatus}`,
    `- 场景：${report.summary.passed}/${report.summary.total} 通过`,
    "",
    "| 场景 | 格式 | 计划与导出 | 阻断检查 | 写入单元格 | 结果 |",
    "| --- | --- | --- | --- | ---: | --- |",
  ];
  report.cases.forEach((item) => {
    const blocked = item.negativeChecks
      ?.map((check) => check.expectedIssue ?? `警告 ${check.expectedWarning}`)
      .join("、") || "-";
    lines.push(`| ${[
      item.id,
      item.format,
      item.allowedExport?.status ?? "-",
      blocked,
      item.allowedExport?.export?.writtenCellCount ?? 0,
      item.status === "passed" ? "通过" : `失败：${item.error}`,
    ].join(" | ")} |`);
  });
  lines.push("", "## 办公软件检查", "");
  if (report.officeCheck.verificationStatus === "passed") {
    lines.push(
      `- 环境：${report.officeCheck.application} ${report.officeCheck.applicationVersion}（${report.officeCheck.platform}）。`,
      `- 检查时间：${report.officeCheck.checkedAt}。`,
      "- `.xls`、`.xlsx` 代表输出均无修复提示打开；每份证据的输出 SHA-256 与本次回归产物一致。",
      ...report.officeCheck.representatives.map((item) => (
        `- ${item.format}：${item.resultSummary}`
      )),
      "",
    );
  } else {
    lines.push(
      `- 状态：${report.officeCheck.reason}`,
      "- 办公软件证据完成且与当前输出 SHA-256 匹配前，S5 不得标记为已验收。",
      "",
    );
  }
  return lines.join("\n");
};

await fs.mkdir(reportRoot, { recursive: true });
await Promise.all([
  fs.rm(path.join(reportRoot, "outputs"), { recursive: true, force: true }),
  fs.rm(path.join(reportRoot, "report.json"), { force: true }),
  fs.rm(path.join(reportRoot, "report.md"), { force: true }),
]);
const tempRoot = await fs.mkdtemp(path.join(os.tmpdir(), "smart-sheet-mate-s5-"));
const caseReports = [];

try {
  const scenarios = await createScenarios();
  for (const scenario of scenarios) {
    const item = {
      id: scenario.id,
      format: scenario.format,
      template: path.relative(projectRoot, scenario.templatePath),
      status: "passed",
      negativeChecks: [],
    };
    try {
      for (const check of scenario.negativeChecks) {
        item.negativeChecks.push(await checkNegativePlan(scenario, check, tempRoot));
      }
      item.allowedExport = await runAllowedExport(scenario, tempRoot);
    } catch (error) {
      item.status = "failed";
      item.error = error instanceof Error ? error.message : String(error);
    }
    caseReports.push(item);
  }
} finally {
  await fs.rm(tempRoot, { recursive: true, force: true });
}

const passed = caseReports.filter((item) => item.status === "passed").length;
const automationStatus = passed === caseReports.length ? "passed" : "failed";
const loadOfficeCheck = async () => {
  const checkPath = path.join(reportRoot, "office-evidence", "office-check.json");
  try {
    const check = JSON.parse(await fs.readFile(checkPath, "utf8"));
    assert(
      check.status === "passed" || check.status === "partial",
      "办公软件检查状态无效",
    );
    if (check.productTarget !== PRODUCT_OFFICE_TARGET.productTarget) {
      return {
        verificationStatus: "pending-target-office-check",
        reason: `尚未登记产品目标办公软件：${PRODUCT_OFFICE_TARGET.productTarget}。`,
      };
    }
    if (check.application !== PRODUCT_OFFICE_TARGET.application || !String(check.platform || "").startsWith("Windows")) {
      return {
        verificationStatus: "pending-target-office-check",
        reason: `当前证据不是 ${PRODUCT_OFFICE_TARGET.productTarget} 的检查结果。`,
      };
    }
    if (check.status === "partial") {
      return {
        verificationStatus: "pending-target-office-check",
        reason: "目标办公软件检查尚未完成。",
      };
    }
    assert(
      Array.isArray(check.representatives) && check.representatives.length >= 2,
      "办公软件检查缺少代表输出",
    );
    const representativeFormats = new Set(
      check.representatives.map((representative) => representative.format),
    );
    assert(
      representativeFormats.has(".xls") && representativeFormats.has(".xlsx"),
      "办公软件检查必须同时包含 .xls 和 .xlsx 代表输出",
    );
    for (const representative of check.representatives) {
      const outputPath = path.resolve(projectRoot, representative.outputFile);
      assert(
        outputPath.startsWith(`${reportRoot}${path.sep}`),
        `办公软件检查输出路径越界：${representative.outputFile}`,
      );
      assert(
        digest(await fs.readFile(outputPath)) === representative.sha256,
        `办公软件证据已过期：${representative.outputFile}`,
      );
      assert(
        representative.openedWithoutRepair === true,
        `办公软件未确认 ${representative.format} 无修复提示打开`,
      );
      assert(
        representative.structurePreserved === true,
        `办公软件未确认 ${representative.format} 结构保持`,
      );
      for (const evidenceFile of representative.evidenceFiles) {
        const evidencePath = path.resolve(projectRoot, evidenceFile);
        assert(
          evidencePath.startsWith(`${path.join(reportRoot, "office-evidence")}${path.sep}`),
          `办公软件证据路径越界：${evidenceFile}`,
        );
        await fs.access(evidencePath);
      }
    }
    return {
      ...check,
      verificationStatus: check.status === "passed" ? "passed" : "partial",
    };
  } catch (error) {
    if (error?.code === "ENOENT") {
      return {
        verificationStatus: "pending",
        reason: "尚未登记与当前输出绑定的真实办公软件检查。",
      };
    }
    return {
      verificationStatus: "failed",
      reason: error instanceof Error ? error.message : String(error),
    };
  }
};
const officeCheck = await loadOfficeCheck();
const report = {
  version: 1,
  generatedAt: new Date().toISOString(),
  contract: "docs/template-adaptation-contract.md",
  automationStatus,
  releaseStatus: automationStatus !== "passed"
    ? "automation-failed"
    : officeCheck.verificationStatus === "passed"
      ? "passed"
      : officeCheck.verificationStatus === "pending-target-office-check"
        ? "pending-target-office-check"
        : officeCheck.verificationStatus === "failed"
          ? "office-evidence-invalid"
          : "pending-office-open-check",
  officeCheck,
  summary: {
    total: caseReports.length,
    passed,
    failed: caseReports.length - passed,
  },
  cases: caseReports,
};

await fs.writeFile(
  path.join(reportRoot, "report.json"),
  `${JSON.stringify(report, null, 2)}\n`,
);
await fs.writeFile(path.join(reportRoot, "report.md"), renderMarkdown(report));

console.log(`S5 自动回归：${passed}/${caseReports.length} 个场景通过`);
console.log(`报告：${path.relative(projectRoot, path.join(reportRoot, "report.md"))}`);
if (report.automationStatus !== "passed") process.exitCode = 1;
