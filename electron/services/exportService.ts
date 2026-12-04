import * as fs from "node:fs/promises";
import * as path from "node:path";
import { createHash } from "node:crypto";
import { buildMinimalCellWrites, inspectExportPlan } from "./exportPlanner";
import { exportMinimalXls } from "./minimalXlsExporter";
import { exportMinimalXlsx } from "./minimalXlsxExporter";
import { buildExportPayload, loadSourceRows } from "./exportRequest";
import type { ExportPlanIssue, ExportRequest, ExportResult } from "../../shared/exportPlan";

const sha256 = (buffer: Buffer): string => createHash("sha256").update(buffer).digest("hex");

const fail = (error: string, issues?: ExportPlanIssue[]): ExportResult => ({ ok: false, error, issues });

const fileExists = async (filePath: string): Promise<boolean> => {
  try {
    await fs.access(filePath);
    return true;
  } catch {
    return false;
  }
};

export const executeExport = async (
  request: ExportRequest,
  outputPath: string,
): Promise<ExportResult> => {
  const payload = buildExportPayload(request);
  const { SourcePath, TemplatePath } = payload;

  if (!SourcePath || !TemplatePath) return fail("缺少源文件或模板文件");
  if (!outputPath) return fail("缺少导出位置");
  if (!payload.ConfirmedPlanToken) return fail("缺少计划凭证，请先让 AI 生成填入计划");
  if (!request.mappings?.length) return fail("缺少字段映射，至少需要一个映射");
  if (!(await fileExists(SourcePath))) return fail(`源文件不存在：${SourcePath}`);
  if (!(await fileExists(TemplatePath))) return fail(`模板文件不存在：${TemplatePath}`);

  const templateExtension = path.extname(TemplatePath).toLowerCase();
  if (templateExtension !== ".xls" && templateExtension !== ".xlsx") {
    return fail("模板格式不支持安全导出，请使用 .xls 或 .xlsx 模板");
  }
  if (path.extname(outputPath).toLowerCase() !== templateExtension) {
    return fail(`输出格式必须与模板一致，请使用 ${templateExtension} 扩展名`);
  }
  if (path.resolve(outputPath) === path.resolve(TemplatePath)) {
    return fail("为保护原模板，请选择其他导出位置");
  }
  if (path.resolve(outputPath) === path.resolve(SourcePath)) {
    return fail("为保护源文件，请选择其他导出位置");
  }

  const response = await inspectExportPlan(payload);
  if (response.Status !== 1 || !response.Plan) {
    return fail(response.Message || "填入计划检查失败");
  }
  const plan = response.Plan;
  if (!plan.canExport) {
    const blocking = plan.issues.filter((issue) => issue.level === "error");
    return {
      ok: false,
      error: "导出已停止：模板存在未处理的写入风险",
      issues: blocking,
    };
  }
  if (plan.planToken !== payload.ConfirmedPlanToken) {
    return fail("源文件、模板或映射已发生变化，计划已失效，请重新生成填入计划");
  }

  const validRules = payload.TransformRules.filter((rule) => rule.mappings?.length > 0);
  if (validRules.length === 0) return fail("没有有效的字段映射，未写入任何单元格");

  const loaded = await loadSourceRows(payload);
  if ("error" in loaded) return fail(loaded.error);
  if (loaded.rows.length === 0) return fail("源文件没有可写入的数据行");

  const writes = buildMinimalCellWrites(loaded.rows as string[][], validRules, plan.writeStartRow);
  const templateBuffer = await fs.readFile(TemplatePath);
  const allowAppendRows = plan.issues.some((issue) => issue.code === "APPEND_ROWS_WITH_CLONED_STYLE");
  const allowOverwrite = plan.overwriteAuthorized ? plan.occupiedMappedCells : [];

  const verification = templateExtension === ".xlsx"
    ? await exportMinimalXlsx(
      TemplatePath,
      outputPath,
      payload.TemplateSheetIndex,
      writes,
      templateBuffer,
      allowOverwrite,
      allowAppendRows,
    )
    : await exportMinimalXls(
      TemplatePath,
      outputPath,
      payload.TemplateSheetIndex,
      writes,
      templateBuffer,
      allowOverwrite,
      allowAppendRows,
    );

  const outputBuffer = await fs.readFile(outputPath);
  return {
    ok: true,
    outputPath,
    outputSha256: sha256(outputBuffer),
    templateSha256: sha256(templateBuffer),
    modifiedCellCount: verification.modifiedCellCount,
    overwrittenCells: allowOverwrite,
    verification,
    summary: `保真校验通过：写入 ${verification.modifiedCellCount} 个单元格${
      allowOverwrite.length > 0 ? `，其中覆盖 ${allowOverwrite.length} 个已有单元格` : ""
    }，核对 ${verification.verifiedFormulaCount} 个公式、${verification.preservedSheetCount} 个其他工作表和 ${verification.verifiedComponentCount} 个模板组件`,
  };
};
