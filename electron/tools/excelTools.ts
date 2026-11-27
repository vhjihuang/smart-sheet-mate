/**
 * Excel 工具层：应用内 Agent 调用引擎的唯一入口。
 *
 * 这里只做「参数校验 + 调引擎 + 组装结果」，不含任何界面与协议逻辑。
 * chatEngine 直接把这些函数挂给 AI SDK，工具定义与执行只此一份。
 */
import * as fs from "node:fs/promises";
import * as path from "node:path";
import * as XLSX from "xlsx";
import type { JSONSchema7 } from "ai";
import { inspectMatchKeys, previewStudentMatch } from "../services/matchingService";
import { inspectExportPlan } from "../services/exportPlanner";
import { inspectMinimalXlsTemplate } from "../services/minimalXlsExporter";
import { inspectMinimalXlsxTemplate } from "../services/minimalXlsxExporter";
import { buildExportPayload } from "../services/exportRequest";
import { applyHeaderDerivations, mergeHeaderDerivations, profileColumnsToMappings } from "../../shared/templateProfile";
import type { ExportMapping, ExportRequest } from "../../shared/exportPlan";
import type { TemplateProfileService } from "../services/templateProfileService";
import type { MatchInputBase, MatchKeyPlan } from "../../shared/studentMatch";
import { countSourceDataRows, detectSourceStructure } from "../../shared/sourceRowSelection";

// ──────────────────────────────────────────
// 公共类型
// ──────────────────────────────────────────

export interface ToolDefinition {
  name: string;
  description: string;
  inputSchema: JSONSchema7;
}

export type ToolResult = { ok: boolean } & Record<string, unknown>;

interface CommonSourceArgs {
  sourcePath?: string;
  sourceSheetIndex?: number;
  sourceHeaderStartRow?: number;
  sourceHeaderEndRow?: number;
  sourceDataStartRow?: number;
}

interface CommonTemplateArgs {
  templatePath?: string;
  templateSheetIndex?: number;
  templateHeaderStartRow?: number;
  templateHeaderEndRow?: number;
  templateDataStartRow?: number;
}

interface MappingArg extends ExportMapping {
  targetColId: string;
  sourceId?: string;
}

interface PlanArgs extends CommonSourceArgs, CommonTemplateArgs {
  mappings?: MappingArg[];
}

interface MatchArgs extends CommonSourceArgs, CommonTemplateArgs {
  keys?: MatchKeyPlan[];
  mappings?: MappingArg[];
}

interface SourceColumnShape {
  sourceId: string;
  colIndex: number;
  label: string;
}

// ──────────────────────────────────────────
// 通用工具
// ──────────────────────────────────────────

const fileExists = async (filePath: string): Promise<boolean> => {
  try {
    await fs.access(filePath);
    return true;
  } catch {
    return false;
  }
};

/** 脱敏：身份证、手机号、长数字串默认遮盖中段；尾部带 X 的身份证同样处理 */
const maskValue = (value: unknown): string => {
  const text = value == null ? "" : String(value);
  if (/^\d{17}[\dXx]$/.test(text)) return `${text.slice(0, 6)}****${text.slice(-4)}`;
  if (/^1\d{10}$/.test(text)) return `${text.slice(0, 3)}****${text.slice(-4)}`;
  if (/^\d{8,}$/.test(text)) return `${text.slice(0, 3)}****${text.slice(-2)}`;
  return text;
};

/** 读取模板/源文件的 Sheet 名列表（两种格式通用） */
const readSheetNames = (workbook: XLSX.WorkBook): string[] => (workbook.SheetNames ?? []).slice();

const loadWorkbookForPreview = (buffer: Buffer): XLSX.WorkBook => XLSX.read(buffer, {
  type: "buffer",
  cellDates: true,
  cellNF: true,
});

/** 与 excelReader.processMergedCells 等价：把合并区左上角值铺满整个区域 */
const fillMergedCells = (worksheet: XLSX.WorkSheet): void => {
  const merges = worksheet["!merges"] ?? [];
  for (const merge of merges) {
    const origin = worksheet[XLSX.utils.encode_cell(merge.s)];
    const value = origin?.v ?? "";
    const type = origin?.t ?? "s";
    for (let row = merge.s.r; row <= merge.e.r; row += 1) {
      for (let col = merge.s.c; col <= merge.e.c; col += 1) {
        if (row === merge.s.r && col === merge.s.c) continue;
        worksheet[XLSX.utils.encode_cell({ r: row, c: col })] = { v: value, t: type };
      }
    }
  }
};

const sheetRows = (worksheet: XLSX.WorkSheet): unknown[][] => XLSX.utils.sheet_to_json(worksheet, {
  header: 1,
  raw: false,
  defval: "",
}) as unknown[][];

/** 表头多行时按层级用 / 连接（与前端 parseTargetColumnsFromRows 的标签口径一致） */
const headerLabelPath = (headerRows: unknown[][], colIndex: number): string => {
  const parts: string[] = [];
  for (const row of headerRows) {
    const cell = row?.[colIndex];
    const text = cell == null ? "" : String(cell).trim();
    if (text && parts[parts.length - 1] !== text) parts.push(text);
  }
  return parts.join("/");
};

const EMPTY = (label: number): string => `列${label}`;

/**
 * 把工具入参归一化成导出请求。
 * 行号的 1-based → 0-based 转换统一在 exportRequest.buildExportPayload 里完成，
 * 保证计划检查和用户触发的导出走同一条路径。
 */
const toExportRequest = (args: PlanArgs): ExportRequest => ({
  sourcePath: String(args.sourcePath ?? ""),
  sourceSheetIndex: Number(args.sourceSheetIndex ?? 1),
  sourceHeaderStartRow: Number(args.sourceHeaderStartRow),
  sourceHeaderEndRow: Number(args.sourceHeaderEndRow),
  sourceDataStartRow: Number(args.sourceDataStartRow),
  templatePath: String(args.templatePath ?? ""),
  templateSheetIndex: Number(args.templateSheetIndex ?? 1),
  templateHeaderStartRow: Number(args.templateHeaderStartRow),
  templateHeaderEndRow: Number(args.templateHeaderEndRow),
  templateDataStartRow: Number(args.templateDataStartRow),
  mappings: (args.mappings ?? []).map((item) => ({
    id: item.id,
    targetColId: item.targetColId,
    targetName: item.targetName,
    sourceId: item.sourceId,
    sourceLabel: item.sourceLabel,
    value: item.value,
    sequence: item.sequence,
    forceText: item.forceText,
    steps: Array.isArray(item.steps) ? item.steps : undefined,
  })),
  planToken: "",
});

const fail = (message: string): ToolResult => ({ ok: false, error: message });

/** 档案服务由 main 进程注入，避免工具层直接依赖 electron。 */
let templateProfileService: TemplateProfileService | null = null;

export const configureTemplateProfileService = (service: TemplateProfileService | null): void => {
  templateProfileService = service;
};

// ──────────────────────────────────────────
// 工具实现
// ──────────────────────────────────────────

const getTemplateStructure = async (args: CommonTemplateArgs): Promise<ToolResult> => {
  const templatePath = String(args.templatePath ?? "");
  if (!templatePath) return fail("缺少 templatePath");
  if (!(await fileExists(templatePath))) return fail(`模板文件不存在：${templatePath}`);
  const extension = path.extname(templatePath).toLowerCase();
  if (extension !== ".xls" && extension !== ".xlsx") {
    return fail("模板格式不支持，请使用 .xls 或 .xlsx");
  }

  const sheetIndex = Number(args.templateSheetIndex ?? 1) - 1;
  const buffer = await fs.readFile(templatePath);
  const previewWorkbook = loadWorkbookForPreview(buffer);

  const inspection = extension === ".xls"
    ? await inspectMinimalXlsTemplate(templatePath, sheetIndex, buffer)
    : await inspectMinimalXlsxTemplate(templatePath, sheetIndex, buffer);

  // 目标列：有档案时直接复用确认过的语义；没有档案只给列名，不猜语义
  let targetColumns: Array<Record<string, unknown>> = [];
  let profile: { matched: boolean; updatedAt?: string } = { matched: false };
  let profileMappings: ExportMapping[] = [];
  const sheetName = previewWorkbook.SheetNames[sheetIndex];
  const worksheet = sheetName ? previewWorkbook.Sheets[sheetName] : undefined;
  if (worksheet) fillMergedCells(worksheet);
  const allRows: unknown[][] = worksheet ? sheetRows(worksheet) : [];
  // 没给表头行时自动检测，避免模型凭标题行猜错数据起点
  const detection = allRows.length ? detectSourceStructure(allRows as string[][]) : null;
  const explicitStart = args.templateHeaderStartRow;
  const explicitEnd = args.templateHeaderEndRow;
  const headerStart = Number.isInteger(explicitStart)
    ? Number(explicitStart)
    : detection?.headerStartRow;
  const headerEnd = Number.isInteger(explicitEnd)
    ? Math.max(Number(explicitStart ?? explicitEnd), Number(explicitEnd))
    : detection?.headerEndRow;
  const dataStartRow = Number.isInteger(args.templateDataStartRow)
    ? Number(args.templateDataStartRow)
    : detection?.dataStartRow ?? null;
  const headerWarnings: Array<Record<string, unknown>> = [];
  if (detection && Number.isInteger(explicitStart) && Number(explicitStart) !== detection.headerStartRow) {
    headerWarnings.push({
      code: "HEADER_ROW_LOOKS_WRONG",
      message: `指定的表头第 ${Number(explicitStart)} 行与检测到的第 ${detection.headerStartRow} 行不一致，后者更像真实表头。`,
      suggestedHeaderStartRow: detection.headerStartRow,
      suggestedHeaderEndRow: detection.headerEndRow,
      suggestedDataStartRow: detection.dataStartRow,
    });
  }
  if (
    detection
    && Number.isInteger(args.templateDataStartRow)
    && Number(args.templateDataStartRow) !== detection.dataStartRow
  ) {
    headerWarnings.push({
      code: "DATA_START_ROW_LOOKS_WRONG",
      message: `指定的数据起始行第 ${Number(args.templateDataStartRow)} 行与检测到的第 ${detection.dataStartRow} 行不一致。`,
      suggestedDataStartRow: detection.dataStartRow,
    });
  }
  if (Number.isInteger(headerStart) && Number.isInteger(headerEnd)) {
    const rows = allRows.slice(Math.max(0, Number(headerStart) - 1), Math.max(0, Number(headerEnd)));
    const columnCount = rows.reduce((max, row) => Math.max(max, row?.length ?? 0), 0);
    const headerNames = Array.from(
      { length: columnCount },
      (_, colIndex) => headerLabelPath(rows, colIndex) || EMPTY(colIndex + 1),
    );
    // 同名表头必须显式提示：只按列名映射会把值写到错误列
    const firstSeenHeader = new Map<string, number>();
    headerNames.forEach((name, colIndex) => {
      const key = name.trim();
      if (!key) return;
      const first = firstSeenHeader.get(key);
      if (first === undefined) {
        firstSeenHeader.set(key, colIndex);
        return;
      }
      headerWarnings.push({
        code: "DUPLICATE_HEADER_NAME",
        message: `第 ${first + 1} 列与第 ${colIndex + 1} 列的表头都是「${key}」，映射时必须按列位置区分，不能只按列名。`,
        targetName: key,
        columnIndexes: [first, colIndex],
      });
    });
    const stored = templateProfileService
      ? await templateProfileService.find({
        templatePath,
        sheetIndex,
        headerStartRow: Number(headerStart),
        headerEndRow: Number(headerEnd),
        dataStartRow: dataStartRow ?? Number(headerEnd) + 1,
      }).catch(() => null)
      : null;
    if (stored) {
      // 档案里被跳过的列若表头已写明派生规则/固定值，按表头补回映射
      const columns = applyHeaderDerivations(stored.columns);
      profile = { matched: true, updatedAt: stored.updatedAt };
      profileMappings = profileColumnsToMappings(columns);
      targetColumns = columns.map((column) => ({
        targetColId: column.targetColId,
        colIndex: column.colIndex,
        targetName: headerNames[column.colIndex] || column.targetName,
        action: column.action,
        mappings: column.mappings,
        ...(column.skipReason ? { skipReason: column.skipReason } : {}),
      }));
    } else {
      targetColumns = headerNames.map((targetName, colIndex) => ({
        targetColId: `col-${colIndex}`,
        colIndex,
        targetName,
      }));
    }
  }

  const existingRows = Array.isArray(inspection.existingRows) ? inspection.existingRows : [];
  const existingDataRows = dataStartRow === null
    ? null
    : existingRows.filter((rowNumber) => rowNumber >= dataStartRow);
  return {
    ok: true,
    templatePath,
    format: extension.slice(1),
    sheetNames: readSheetNames(previewWorkbook),
    templateSheetIndex: sheetIndex + 1,
    templateSheetName: inspection.sheetName,
    headerRows: Number.isInteger(headerStart) ? { start: headerStart, end: headerEnd } : null,
    headerDetection: detection
      ? {
        detectedHeaderStartRow: detection.headerStartRow,
        detectedHeaderEndRow: detection.headerEndRow,
        detectedDataStartRow: detection.dataStartRow,
      }
      : null,
    headerWarnings,
    targetColumns,
    profile,
    /** 档案命中时可直接交给 inspect_export_plan / preview_student_match 的映射 */
    profileMappings,
    preallocated: {
      existingRowCount: existingRows.length,
      existingDataRowCount: existingDataRows === null ? null : existingDataRows.length,
      dataStartRow,
      firstExistingRow: existingRows.length ? Math.min(...existingRows) : null,
      lastExistingRow: existingRows.length ? Math.max(...existingRows) : null,
      existingCellCount: (inspection.existingCells ?? []).length,
    },
    formulaLocations: (inspection.formulaLocations ?? []).slice(0, 50),
    compatibility: inspection.compatibilitySummary ?? null,
    note: [
      "行号均为 1-based。未传表头行时会自动检测。headerWarnings 非空时逐条处理：带 suggested 的按建议值修正；code 为 DUPLICATE_HEADER_NAME 时表示有多列同名，只能按列位置（col-N）区分，不能按列名映射。existingRowCount 是工作表 XML 中的行数（含表头）；判断学生行数应看 existingDataRowCount（仅统计 dataStartRow 及之后的行）。targetColumns 仅在提供或检测到表头行时返回。",
      profile.matched
        ? "该模板已有确认过的档案：直接使用 profileMappings 或 targetColumns[].mappings，不要重新猜列语义，也不要逐列确认。"
        : "该模板还没有档案：按表头与样例提出一次完整映射；本次导出或写入成功后程序会自动记住，下次不再询问。",
    ].join(""),
  };
};

const getSourceColumns = async (args: CommonSourceArgs & {
  sampleRowCount?: number;
  maskSamples?: boolean;
}): Promise<ToolResult> => {
  const sourcePath = String(args.sourcePath ?? "");
  if (!sourcePath) return fail("缺少 sourcePath");
  if (!(await fileExists(sourcePath))) return fail(`源文件不存在：${sourcePath}`);

  const sheetIndex = Number(args.sourceSheetIndex ?? 1) - 1;
  const buffer = await fs.readFile(sourcePath);
  const workbook = loadWorkbookForPreview(buffer);
  const sheetName = workbook.SheetNames[sheetIndex];
  if (!sheetName) return fail(`源文件工作表 ${sheetIndex + 1} 不存在`);

  const worksheet = workbook.Sheets[sheetName];
  fillMergedCells(worksheet);
  const rows = sheetRows(worksheet);

  const detection = detectSourceStructure(rows as string[][], {
    headerStartRow: Number.isInteger(args.sourceHeaderStartRow)
      ? Number(args.sourceHeaderStartRow)
      : undefined,
    dataStartRow: Number.isInteger(args.sourceDataStartRow)
      ? Number(args.sourceDataStartRow)
      : undefined,
  });
  const headerStart = detection.headerStartRow;
  const headerEnd = Number.isInteger(args.sourceHeaderEndRow)
    ? Math.max(headerStart, Number(args.sourceHeaderEndRow))
    : detection.headerEndRow;
  const headerRows = rows.slice(Math.max(0, headerStart - 1), Math.max(0, headerEnd));
  const columnCount = rows.reduce((max, row) => Math.max(max, row?.length ?? 0), 0);
  const dataStart = detection.dataStartRow;

  const columns: SourceColumnShape[] = Array.from({ length: columnCount }, (_, colIndex) => ({
    sourceId: `src-${colIndex}`,
    colIndex,
    label: headerLabelPath(headerRows, colIndex) || EMPTY(colIndex + 1),
  }));

  const sampleCount = Math.min(Number(args.sampleRowCount ?? 3), 10);
  const samples = rows
    .slice(Math.max(0, dataStart - 1), Math.max(0, dataStart - 1) + sampleCount)
    .map((row) => columns.map(({ colIndex }) => maskValue(row?.[colIndex] == null ? "" : String(row[colIndex]))));

  const headerWarnings: Array<Record<string, unknown>> = [];
  if (headerStart !== detection.detectedHeaderStartRow) {
    headerWarnings.push({
      code: "HEADER_ROW_LOOKS_WRONG",
      message: `指定的表头第 ${headerStart} 行与检测到的第 ${detection.detectedHeaderStartRow} 行不一致，后者更像真实表头。`,
      suggestedHeaderStartRow: detection.detectedHeaderStartRow,
      suggestedDataStartRow: detection.detectedDataStartRow,
    });
  }
  if (Number.isInteger(args.sourceDataStartRow) && Number(args.sourceDataStartRow) !== dataStart) {
    headerWarnings.push({
      code: "DATA_START_ROW_SKIPPED_NON_DATA",
      message: `指定的数据起始行第 ${args.sourceDataStartRow} 行是编号辅助行或汇总行，已自动跳过。`,
      suggestedDataStartRow: dataStart,
    });
  }

  const dataRowCount = countSourceDataRows(rows as string[][], dataStart);

  return {
    ok: true,
    sourcePath,
    sheetNames: readSheetNames(workbook),
    sourceSheetIndex: sheetIndex + 1,
    sourceSheetName: sheetName,
    totalRowCount: rows.length,
    headerRows: { start: headerStart, end: headerEnd },
    dataStartRow: dataStart,
    dataRowCount,
    columns,
    samples,
    samplesMasked: true,
    structure: {
      detectedHeaderStartRow: detection.detectedHeaderStartRow,
      detectedDataStartRow: detection.detectedDataStartRow,
      headerCandidates: detection.headerCandidates,
      skippedRows: detection.skippedRows,
      warnings: headerWarnings,
    },
    note: "行号为 1-based。dataRowCount 已排除空白行、编号辅助行和汇总行。样例默认已脱敏，仅用于辅助判断；写入值始终从文件读取，不依赖样例。",
  };
};

const inspectPlan = async (args: PlanArgs): Promise<ToolResult> => {
  const exportRequest = toExportRequest(args);
  const payload = buildExportPayload(exportRequest);
  const { SourcePath, TemplatePath } = payload;
  if (!SourcePath || !TemplatePath) return fail("缺少 sourcePath 或 templatePath");
  if (!(await fileExists(SourcePath))) return fail(`源文件不存在：${SourcePath}`);
  if (!(await fileExists(TemplatePath))) return fail(`模板文件不存在：${TemplatePath}`);
  if (!args.mappings?.length) return fail("缺少 mappings，至少需要一个字段映射");

  const response = await inspectExportPlan(payload);
  if (response.Status !== 1 || !response.Plan) {
    return fail(response.Message || "填入计划检查失败");
  }

  const plan = response.Plan;
  exportRequest.planToken = plan.planToken;
  const hasExistingData = plan.issues.some((issue) => issue.code === "TARGET_CELLS_NOT_EMPTY");
  return {
    ok: true,
    canExport: plan.canExport,
    planToken: plan.planToken,
    plan,
    // 界面确认导出时原样提交这份请求；Agent 不持有导出工具
    exportRequest,
    issues: plan.issues,
    ...(hasExistingData ? { nextAction: "use_match_correction" } : {}),
    summary: [
      `目标 Sheet：${plan.templateSheetName}`,
      `写入区间：第 ${plan.writeStartRow} 行 ~ 第 ${plan.writeEndRow} 行`,
      `安全容量：${plan.templateSafeCapacity} 行（最后安全行 ${plan.templateLastSafeRow}）`,
      `映射列数：${plan.mappedColumnCount}`,
      `源数据行：写入 ${plan.sourceDataRowCount} 行，跳过 ${plan.sourceSkippedRowCount} 行`,
    ],
    note: hasExistingData
      ? "目标表数据区已有内容：整段计划不适用，不要建议清空模板、另存空白表或手动加行。请改用 inspect_match_keys / preview_student_match，由用户在「处理匹配」页应用写入。"
      : "计划未通过（canExport=false）时先调整参数重新检查；计划通过后由用户在界面确认导出，你不能直接写文件。",
  };
};

// ──────────────────────────────────────────
// 学生匹配：AI 提出匹配键，程序做确定性校验
// ──────────────────────────────────────────

const toMatchInput = (args: MatchArgs): MatchInputBase => ({
  sourcePath: String(args.sourcePath ?? ""),
  targetPath: String(args.templatePath ?? ""),
  sourceSheetIndex: Number(args.sourceSheetIndex ?? 1),
  sourceHeaderStartRow: Number(args.sourceHeaderStartRow),
  sourceHeaderEndRow: Number(args.sourceHeaderEndRow),
  sourceDataStartRow: Number(args.sourceDataStartRow),
  targetSheetIndex: Number(args.templateSheetIndex ?? 1),
  targetHeaderStartRow: Number(args.templateHeaderStartRow),
  targetHeaderEndRow: Number(args.templateHeaderEndRow),
  targetDataStartRow: Number(args.templateDataStartRow),
});

type PreparedMatch = { error: string } | { input: MatchInputBase; keys: MatchKeyPlan[] };

const prepareMatch = async (args: MatchArgs): Promise<PreparedMatch> => {
  const input = toMatchInput(args);
  if (!input.sourcePath || !input.targetPath) return { error: "缺少 sourcePath 或 templatePath" };
  if (!(await fileExists(input.sourcePath))) return { error: `源文件不存在：${input.sourcePath}` };
  if (!(await fileExists(input.targetPath))) return { error: `模板文件不存在：${input.targetPath}` };

  const keys = (args.keys ?? []).map((key, index) => ({
    id: String(key.id ?? `key-${index + 1}`),
    reason: key.reason,
    fields: (key.fields ?? []).map((field) => ({
      sourceId: String(field.sourceId ?? ""),
      targetColId: String(field.targetColId ?? ""),
      label: field.label,
      kind: field.kind ?? "other",
    })),
  })).filter((key) => key.fields.length > 0);

  if (keys.length === 0) return { error: "缺少匹配键，keys 至少需要一组 fields" };
  return { input, keys };
};

const inspectMatchKeysTool = async (args: MatchArgs): Promise<ToolResult> => {
  const prepared = await prepareMatch(args);
  if ("error" in prepared) return fail(prepared.error);
  try {
    const inspection = await inspectMatchKeys(prepared.input, prepared.keys);
    return {
      ok: true,
      ...inspection,
      note: "统计只包含数量与覆盖率，不包含学生原始值。unique_id 字段用于判断能否自动合并；仅姓名等非唯一字段不会被判定为可自动合并。",
    };
  } catch (error) {
    return fail(error instanceof Error ? error.message : String(error));
  }
};

const previewStudentMatchTool = async (args: MatchArgs): Promise<ToolResult> => {
  const prepared = await prepareMatch(args);
  if ("error" in prepared) return fail(prepared.error);
  try {
    let mappings = args.mappings as ExportMapping[] | undefined;
    let mappingsFromProfile = false;
    const stored = templateProfileService
      ? await templateProfileService.find({
        templatePath: prepared.input.targetPath,
        sheetIndex: (prepared.input.targetSheetIndex ?? 1) - 1,
        headerStartRow: prepared.input.targetHeaderStartRow,
        headerEndRow: prepared.input.targetHeaderEndRow,
        dataStartRow: prepared.input.targetDataStartRow,
      }).catch(() => null)
      : null;
    if (!mappings || mappings.length === 0) {
      if (stored) {
        mappings = profileColumnsToMappings(applyHeaderDerivations(stored.columns));
        mappingsFromProfile = mappings.length > 0;
      }
    } else if (stored) {
      // 档案里表头已写明派生规则的列，即使模型漏写也要补进预览与应用
      mappings = mergeHeaderDerivations(stored.columns, mappings);
    }
    const preview = await previewStudentMatch(
      prepared.input,
      prepared.keys,
      mappings,
    );
    // 只把脱敏样例交给模型，完整匹配结果留在本机供界面处理
    const samples = preview.rows
      .filter((row) => row.status !== "matched")
      .slice(0, 3)
      .map((row) => ({
        status: row.status,
        sourceRow: row.sourceRow,
        targetRows: row.targetRows,
        keyMasked: row.keyMasked,
        reasons: row.reasons,
      }));
    return {
      ok: true,
      summary: preview.summary,
      issues: preview.issues,
      warnings: preview.warnings,
      samples,
      mappingsFromProfile,
      note: "完整匹配结果只保存在本机。存在 ambiguous 或 conflict 时必须由人处理；autoApplyAllowed=false 时不能自动更新已有学生。",
    };
  } catch (error) {
    return fail(error instanceof Error ? error.message : String(error));
  }
};

// ──────────────────────────────────────────
// 工具定义与分发
// ──────────────────────────────────────────

const MAPPING_SCHEMA: JSONSchema7 = {
  type: "array",
  description: "字段映射：普通列用 sourceId；固定值用 value；序号列用 sequence，后两者不需要 sourceId。",
  items: {
    type: "object",
    required: ["targetColId"],
    properties: {
      targetColId: { type: "string", description: '模板目标列 ID，如 "col-0"' },
      targetName: { type: "string", description: "目标列名称（可选，仅用于展示）" },
      sourceId: { type: "string", description: '源列 ID，如 "src-0"；固定值或序号列可省略' },
      sourceLabel: { type: "string", description: "源列名称（可选）" },
      value: { type: "string", description: '固定值：整列写入该值（如民族全部填「汉族」），不需要 sourceId' },
      sequence: { type: "boolean", description: "序号列：按目标数据区行号写入 1..N，不需要 sourceId" },
      forceText: { type: "boolean", description: "是否强制按文本写入（长编号、前导零必须为 true）" },
      steps: {
        type: "array",
        description: "转换步骤：按顺序执行，格式固定为 { type, params }",
        items: {
          type: "object",
          required: ["type"],
          properties: {
            type: {
              type: "string",
              enum: [
                "TRIM", "UPPER", "LOWER", "CROP", "REPLACE",
                "PREFIX", "SUFFIX", "DATE_FORMAT",
                "ID_BIRTHDATE", "ID_AGE", "SCORE_GRADE", "ID_MASK",
              ],
            },
            params: {
              type: "object",
              description: '参数，如 PREFIX 用 { text: "G" }，CROP 用 { start, length }，ID_AGE 不传',
            },
          },
        },
      },
    },
  },
};

const COMMON_SOURCE_PROPS = {
  sourcePath: { type: "string", description: "源数据文件绝对路径（.xls/.xlsx/.csv）；省略时使用当前任务的源文件" },
  sourceSheetIndex: { type: "integer", description: "源工作表序号，1-based，默认 1 即第一个 Sheet" },
  sourceHeaderStartRow: { type: "integer", description: "源表头起始行，1-based" },
  sourceHeaderEndRow: { type: "integer", description: "源表头结束行，1-based" },
  sourceDataStartRow: { type: "integer", description: "源数据起始行，1-based（表头之后的第一行）" },
} as const;

const COMMON_TEMPLATE_PROPS = {
  templatePath: { type: "string", description: "模板文件绝对路径（.xls/.xlsx）" },
  templateSheetIndex: { type: "integer", description: "模板目标工作表序号，1-based，默认 1" },
  templateHeaderStartRow: { type: "integer", description: "模板表头起始行，1-based" },
  templateHeaderEndRow: { type: "integer", description: "模板表头结束行，1-based" },
  templateDataStartRow: { type: "integer", description: "模板数据起始行，1-based（必须位于模板表头之后）" },
} as const;

const MATCH_KEYS_SCHEMA: JSONSchema7 = {
  type: "array",
  description: "候选匹配键。AI 根据实际列名、样例和唯一性统计提出；可给多组供比较。",
  items: {
    type: "object",
    required: ["id", "fields"],
    properties: {
      id: { type: "string", description: "匹配键 ID，如 key-id、key-name-class" },
      reason: { type: "string", description: "选择该匹配键的依据" },
      fields: {
        type: "array",
        description: "组成匹配键的字段，所有字段都相等才算同一学生",
        items: {
          type: "object",
          required: ["sourceId", "targetColId", "kind"],
          properties: {
            sourceId: { type: "string", description: '源列 ID，如 "src-3"' },
            targetColId: { type: "string", description: '目标列 ID，如 "col-2"' },
            label: { type: "string", description: "字段名称（可选，仅用于展示）" },
            kind: {
              type: "string",
              enum: ["unique_id", "name", "class", "other"],
              description: "字段语义；只有 unique_id 字段才可能允许自动合并",
            },
          },
        },
      },
    },
  },
};

export interface MatchCellEditInput {
  sourceRow: number;
  targetColId: string;
  value: string;
}

export interface MatchCellEditSuggestResult {
  ok: boolean;
  error?: string;
  markedRows?: number;
  details?: Array<{ sourceRow: number; targetColId: string; targetName: string }>;
  message?: string;
}

/** 行级人工改值的落盘能力由主进程注入：工具层只负责校验参数与转述结果。 */
let matchCellEditHandler: ((taskId: string, edits: MatchCellEditInput[]) => Promise<MatchCellEditSuggestResult>) | null = null;

export const configureMatchCellEditHandler = (
  handler: ((taskId: string, edits: MatchCellEditInput[]) => Promise<MatchCellEditSuggestResult>) | null,
): void => {
  matchCellEditHandler = handler;
};

const proposeMatchCellEdits = async (args: Record<string, unknown>): Promise<ToolResult> => {
  const taskId = String(args.taskId ?? "");
  if (!taskId) return fail("缺少任务上下文，无法标记人工改值");
  if (!matchCellEditHandler) return fail("人工改值服务未初始化");
  const edits = Array.isArray(args.edits) ? args.edits : [];
  if (edits.length === 0) return fail("至少提供一条修改");
  if (edits.length > 30) return fail("一次最多标记 30 条修改，请分批处理");
  const normalized: MatchCellEditInput[] = [];
  for (const item of edits) {
    const record = item as Record<string, unknown>;
    const sourceRow = Number(record.sourceRow);
    const targetColId = String(record.targetColId ?? "");
    const value = String(record.value ?? "").trim();
    if (!Number.isInteger(sourceRow) || sourceRow <= 0) return fail("sourceRow 必须是正整数行号");
    if (!/^col-\d+$/.test(targetColId)) return fail("targetColId 必须形如 col-3");
    if (!value) return fail("修改值不能为空；要撤销请让用户在匹配页清空");
    if (value.length > 500) return fail("修改值过长");
    normalized.push({ sourceRow, targetColId, value });
  }
  const result = await matchCellEditHandler(taskId, normalized);
  if (!result.ok) return fail(result.error ?? "标记人工改值失败");
  return {
    ok: true,
    markedRows: result.markedRows ?? 0,
    details: result.details ?? [],
    message: result.message ?? "已在「处理匹配」页标记为待确认的人工改值，尚未写入文件",
  };
};

export const TOOL_DEFINITIONS: ToolDefinition[] = [
  {
    name: "get_template_structure",
    description: "读取模板结构：Sheet 列表、目标 Sheet、预留区、公式位置、兼容性摘要；给出表头行时附带目标列清单。用于 AI 判断可写入区域，最终由人确认。所有行号为 1-based。",
    inputSchema: {
      type: "object",
      required: ["templatePath"],
      properties: {
        ...COMMON_TEMPLATE_PROPS,
      },
    },
  },
  {
    name: "get_source_columns",
    description: "读取源文件结构：Sheet 列表、候选表头范围、源列清单（src-N）和脱敏样例。用于 AI 判断源表头与数据起始行，最终由人确认。所有行号为 1-based。",
    inputSchema: {
      type: "object",
      required: [],
      properties: {
        ...COMMON_SOURCE_PROPS,
        sampleRowCount: { type: "integer", description: "返回的脱敏样例行数，默认 3，最大 10" },
      },
    },
  },
  {
    name: "inspect_export_plan",
    description: "生成填入计划（整段顺序填写模式，适用于空白预留区）：返回 canExport、issues、容量、写入区间、列格式汇总、planToken 和供界面导出用的 exportRequest。目标表数据区已有学生行时不要用它做更新，应改用匹配写入。计划通过后由用户在界面确认导出，你不能直接写文件。",
    inputSchema: {
      type: "object",
      required: [
        "templatePath", "mappings",
        "sourceHeaderStartRow", "sourceHeaderEndRow", "sourceDataStartRow",
        "templateHeaderStartRow", "templateHeaderEndRow", "templateDataStartRow",
      ],
      properties: {
        ...COMMON_SOURCE_PROPS,
        ...COMMON_TEMPLATE_PROPS,
        mappings: MAPPING_SCHEMA,
      },
    },
  },
  {
    name: "inspect_match_keys",
    description: "检查 AI 提出的学生匹配键：返回每个键在源表/目标表的非空数、唯一值、重复组、覆盖率，以及是否允许自动合并。不返回学生原始值。只有包含 unique_id 字段且两边都唯一的键才可能自动合并。",
    inputSchema: {
      type: "object",
      required: [
        "templatePath", "keys",
        "sourceHeaderStartRow", "sourceHeaderEndRow", "sourceDataStartRow",
        "templateHeaderStartRow", "templateHeaderEndRow", "templateDataStartRow",
      ],
      properties: {
        ...COMMON_SOURCE_PROPS,
        ...COMMON_TEMPLATE_PROPS,
        keys: MATCH_KEYS_SCHEMA,
      },
    },
  },
  {
    name: "preview_student_match",
    description: "按匹配键预览目标表中已有学生的匹配结果：返回 matched/ambiguous/missing/conflict 数量、问题计数和最多 3 条脱敏样例。不返回姓名或证件号。存在歧义或冲突时必须由人处理，autoApplyAllowed=false 时不能自动更新。预览后让用户到「处理匹配」页标记/确认并点「应用写入」，由该页把结果写入工作副本；不要再调用 inspect_export_plan 做整段填写。",
    inputSchema: {
      type: "object",
      required: [
        "templatePath", "keys",
        "sourceHeaderStartRow", "sourceHeaderEndRow", "sourceDataStartRow",
        "templateHeaderStartRow", "templateHeaderEndRow", "templateDataStartRow",
      ],
      properties: {
        ...COMMON_SOURCE_PROPS,
        ...COMMON_TEMPLATE_PROPS,
        keys: MATCH_KEYS_SCHEMA,
        mappings: MAPPING_SCHEMA,
      },
    },
  },
  {
    name: "propose_match_cell_edits",
    description: "当用户要求修改某个学生的具体字段（如“源第 12 行的电话改成 138xxx”）时使用：把这些修改保存为待确认的人工改值。只标记、不写文件，用户必须到「处理匹配」页点「应用写入」后才会生效。行列必须来自已生成的匹配预览；不要自己猜 targetColId。",
    inputSchema: {
      type: "object",
      required: ["edits"],
      properties: {
        edits: {
          type: "array",
          description: "逐条修改，最多 30 条",
          items: {
            type: "object",
            required: ["sourceRow", "targetColId", "value"],
            properties: {
              sourceRow: { type: "number", description: "源数据行号（1-based，与匹配页显示一致）" },
              targetColId: { type: "string", description: "目标列 id，例如 col-5" },
              value: { type: "string", description: "要写入的新值" },
            },
          },
        },
      },
    },
  },
];

type Handler = (args: Record<string, unknown>) => Promise<ToolResult>;

const HANDLERS: Record<string, Handler> = {
  get_template_structure: (args) => getTemplateStructure(args as CommonTemplateArgs),
  get_source_columns: (args) => getSourceColumns(args as CommonSourceArgs & {
    sampleRowCount?: number;
  }),
  inspect_export_plan: (args) => inspectPlan(args as PlanArgs),
  inspect_match_keys: (args) => inspectMatchKeysTool(args as MatchArgs),
  preview_student_match: (args) => previewStudentMatchTool(args as MatchArgs),
  propose_match_cell_edits: (args) => proposeMatchCellEdits(args),
};

export const runTool = async (
  name: string,
  args: Record<string, unknown> = {},
): Promise<ToolResult> => {
  const handler = HANDLERS[name];
  if (!handler) return fail(`未知工具：${name}`);
  try {
    return await handler(args);
  } catch (error) {
    return fail(error instanceof Error ? error.message : "工具执行失败");
  }
};
