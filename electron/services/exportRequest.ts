/**
 * 导出请求的公共组装层：
 * 计划检查（Agent 工具）与实际导出（用户触发）必须使用同一套参数归一化和取行逻辑，
 * 否则两份代码会算出不同的写入结果。
 */
import * as fs from "node:fs/promises";
import * as XLSX from "xlsx";
import type { ExportPayload, ExportTransformRule } from "./exportPlanner";
import type { ExportMapping, ExportRequest } from "../../shared/exportPlan";
import { selectSourceRows } from "../../shared/sourceRowSelection";
import { normalizeTransformSteps } from "../../shared/transform";

type ExportPayloadInput = Omit<ExportRequest, "planToken"> & { planToken?: string };

export const isNonEmptyRow = (row: unknown[]): boolean => (
  Array.isArray(row) && row.some((cell) => cell != null && String(cell).trim() !== "")
);

/** 把界面/AI 的 1-based 参数转成引擎 payload（0-based） */
export const buildExportPayload = (request: ExportPayloadInput): ExportPayload => ({
  SourcePath: String(request.sourcePath ?? ""),
  TemplatePath: String(request.templatePath ?? ""),
  SourceHeaderRows: {
    Start: Number(request.sourceHeaderStartRow) - 1,
    End: Number(request.sourceHeaderEndRow) - 1,
  },
  DataRowStart: Number(request.sourceDataStartRow) - 1,
  TemplateHeaderRows: {
    Start: Number(request.templateHeaderStartRow) - 1,
    End: Number(request.templateHeaderEndRow) - 1,
  },
  TemplateDataRowStart: Number(request.templateDataStartRow) - 1,
  CurrentSheetIndex: Number(request.sourceSheetIndex ?? 1) - 1,
  TemplateSheetIndex: Number(request.templateSheetIndex ?? 1) - 1,
  ConfirmedPlanToken: request.planToken,
  TransformRules: buildExportRules(request.mappings ?? []),
});

/** 把扁平映射列表按目标列聚合成引擎的 ExportTransformRule */
export const buildExportRules = (mappings: ExportMapping[]): ExportTransformRule[] => {
  const byTarget = new Map<string, ExportTransformRule["mappings"]>();
  for (const item of mappings) {
    if (!item?.targetColId) continue;
    // 固定值与序号不需要源列；其余映射仍要求 sourceId
    if (!item.sourceId && item.value == null && !item.sequence) continue;
    const steps = normalizeTransformSteps(item.steps);
    // 给了步骤但一个都无法识别时宁可不写，避免把原始值当成派生结果
    if (Array.isArray(item.steps) && item.steps.length > 0 && steps.length === 0) continue;
    const nodes = byTarget.get(item.targetColId) ?? [];
    nodes.push({
      id: item.id ?? `mapping-${item.targetColId}-${nodes.length}`,
      sourceId: item.sourceId ?? "",
      sourceLabel: item.sourceLabel ?? "",
      steps,
      forceText: Boolean(item.forceText),
      ...(item.value != null ? { value: item.value } : {}),
      ...(item.sequence ? { sequence: true } : {}),
    });
    byTarget.set(item.targetColId, nodes);
  }
  return [...byTarget.entries()].map(([targetColId, nodes]) => ({
    targetColId,
    targetName: mappings.find((item) => item?.targetColId === targetColId)?.targetName ?? targetColId,
    mappings: nodes,
    slotConfig: { type: "JOIN", separator: "" },
    forceText: nodes.some((node) => node.forceText),
  }));
};

/** 与导出引擎一致的源数据取行路径：raw:false → selectSourceRows → 过滤空行 */
export const loadSourceRows = async (
  payload: ExportPayload,
): Promise<{ rows: unknown[][] } | { error: string }> => {
  const buffer = await fs.readFile(payload.SourcePath);
  const workbook = XLSX.read(buffer, { type: "buffer", cellDates: true, raw: false });
  const sheetName = workbook.SheetNames[payload.CurrentSheetIndex ?? 0];
  if (!sheetName) {
    return { error: `源文件工作表 ${(payload.CurrentSheetIndex ?? 0) + 1} 不存在` };
  }
  const allRows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], {
    header: 1,
    raw: false,
    defval: "",
  }) as unknown[][];
  const selection = selectSourceRows(allRows as string[][], {
    dataRowStart: payload.DataRowStart,
    headerStart: payload.SourceHeaderRows.Start,
    headerEnd: payload.SourceHeaderRows.End,
  });
  const rows = selection.includedIndexes
    .map((index) => allRows[index])
    .filter((row): row is unknown[] => Array.isArray(row) && isNonEmptyRow(row));
  return { rows };
};
