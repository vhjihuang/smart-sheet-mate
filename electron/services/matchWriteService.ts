import * as fs from "node:fs/promises";
import * as path from "node:path";
import { createHash, randomUUID } from "node:crypto";
import ExcelJS from "exceljs";
import * as XLSX from "xlsx";
import { buildMinimalCellWrites, inspectExportPlan } from "./exportPlanner";
import type { MinimalCellWrite } from "./minimalXlsxExporter";
import { buildExportPayload, buildExportRules } from "./exportRequest";
import { exportMinimalXls, inspectMinimalXlsTemplate } from "./minimalXlsExporter";
import { exportMinimalXlsx } from "./minimalXlsxExporter";
import { loadMatchRows, previewStudentMatchDetail } from "./matchingService";
import { clearPendingWrite, writePendingWrite } from "./writeRecoveryService";
import { pruneWorkingCopyBackups } from "./workingCopyService";
import type { WorkspaceInfo } from "./workspaceService";
import type { ExportRequest } from "../../shared/exportPlan";
import type {
  MatchApplyResult,
  MatchContext,
  MatchResolution,
  MatchResolutionMap,
} from "../../shared/studentMatch";

const sha256 = (buffer: Buffer): string => createHash("sha256").update(buffer).digest("hex");

const fail = (error: string, issues?: string[]): MatchApplyResult => ({ ok: false, error, issues });

const withForceText = (write: MinimalCellWrite): MinimalCellWrite => ({
  ...write,
  forceText: write.forceText || /^\d{11,}$/.test(String(write.value ?? "").trim()),
});

const columnName = (column: number): string => {
  let name = "";
  let current = column;
  while (current > 0) {
    const remainder = (current - 1) % 26;
    name = String.fromCharCode(65 + remainder) + name;
    current = Math.floor((current - 1) / 26);
  }
  return name;
};

const alreadyApplied = (resolution: MatchResolution | undefined): boolean => Boolean(
  resolution?.appliedAt && resolution.updatedAt <= resolution.appliedAt,
);

const markApplied = (
  resolutions: MatchResolutionMap,
  sourceRow: number,
  action: MatchResolution["action"],
  operationId: string,
  targetRow?: number,
  appliedTargetRow?: number,
): void => {
  const current = resolutions[String(sourceRow)];
  const now = new Date().toISOString();
  resolutions[String(sourceRow)] = {
    ...(current ?? { sourceRow, action, targetRow, updatedAt: now }),
    appliedAt: now,
    appliedOperationId: operationId,
    ...(appliedTargetRow !== undefined ? { appliedTargetRow } : {}),
  };
};

export const findLastReservedRow = async (
  filePath: string,
  sheetIndex: number,
  mappedColumns: number[],
  startRow: number,
): Promise<number> => {
  if (mappedColumns.length === 0) return startRow - 1;
  const extension = path.extname(filePath).toLowerCase();

  if (extension === ".xlsx") {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(filePath);
    const sheet = workbook.worksheets[sheetIndex];
    if (!sheet) return startRow - 1;

    let last = startRow - 1;
    for (let row = startRow; row <= sheet.rowCount; row += 1) {
      const reserved = mappedColumns.every((column) => {
        const cell = sheet.getCell(row, column);
        const empty = cell.value === null || cell.value === undefined || String(cell.value).trim() === "";
        const hasBorder = Boolean(cell.border && Object.keys(cell.border).length > 0);
        return !cell.isMerged && empty && hasBorder;
      });
      if (!reserved) break;
      last = row;
    }
    return last;
  }

  if (extension === ".xls") {
    const bytes = await fs.readFile(filePath);
    const inspection = await inspectMinimalXlsTemplate(filePath, sheetIndex, bytes);
    const workbook = XLSX.read(bytes, { type: "buffer", sheetStubs: true });
    const sheet = workbook.Sheets[inspection.sheetName];
    if (!sheet) return startRow - 1;
    const existingCells = new Set(inspection.existingCells);
    const maxRow = Math.max(startRow - 1, ...inspection.existingRows);

    let last = startRow - 1;
    for (let row = startRow; row <= maxRow; row += 1) {
      const reserved = mappedColumns.every((column) => {
        const address = `${columnName(column)}${row}`;
        const cell = sheet[address];
        const empty = !cell || (cell.v == null && cell.f == null);
        return existingCells.has(address) && empty;
      });
      if (!reserved) break;
      last = row;
    }
    return last;
  }

  return startRow - 1;
};

export const applyMatchResolutions = async (
  workspace: WorkspaceInfo,
  context: MatchContext,
  resolutions: MatchResolutionMap,
): Promise<MatchApplyResult> => {
  const mappings = context.mappings ?? [];
  if (!mappings.length) {
    return fail("缺少字段映射：请先生成填入计划，再从「处理匹配」应用写入");
  }

  const input = { ...context.input, targetPath: workspace.workingCopyPath };
  const preview = await previewStudentMatchDetail(input, context.keys, mappings);

  const unresolved = preview.rows.filter(
    (row) => row.status !== "matched" && !resolutions[String(row.sourceRow)],
  );
  if (unresolved.length > 0) {
    return fail(`还有 ${unresolved.length} 行匹配结果未处理，请先在纠正页完成确认`);
  }

  const { sourceRows, targetRows } = await loadMatchRows(input);
  const sourceByRow = new Map(sourceRows.map((row) => [row.rowNumber, row.values]));
  const targetByRow = new Map(targetRows.map((row) => [row.rowNumber, row.values]));
  const rules = buildExportRules(mappings);
  const warnings = preview.warnings ?? [];
  const dataStartRow = Number(input.targetDataStartRow);
  const nextResolutions: MatchResolutionMap = { ...resolutions };

  const pendingNewRows = preview.rows.filter((row) => {
    const resolution = nextResolutions[String(row.sourceRow)];
    return resolution?.action === "new"
      && !resolution.appliedTargetRow
      && !alreadyApplied(resolution);
  });

  const lastExistingRow = targetRows.length > 0
    ? Math.max(...targetRows.map((row) => row.rowNumber))
    : Number(input.targetDataStartRow) - 1;

  let nextNewRow = 0;
  let allowAppendRows = false;
  if (pendingNewRows.length > 0) {
    const request: Omit<ExportRequest, "planToken"> = {
      sourcePath: input.sourcePath,
      templatePath: input.targetPath,
      sourceSheetIndex: input.sourceSheetIndex,
      sourceHeaderStartRow: input.sourceHeaderStartRow,
      sourceHeaderEndRow: input.sourceHeaderEndRow,
      sourceDataStartRow: input.sourceDataStartRow,
      templateSheetIndex: input.targetSheetIndex,
      templateHeaderStartRow: input.targetHeaderStartRow,
      templateHeaderEndRow: input.targetHeaderEndRow,
      templateDataStartRow: lastExistingRow + 1,
      mappings,
    };
    const response = await inspectExportPlan(buildExportPayload(request));
    if (response.Status !== 1 || !response.Plan) {
      return fail(response.Message || "无法计算新增行位置");
    }
    const plan = response.Plan;
    const isExistingContentIssue = (issue: { code: string; locations?: string[] }): boolean => {
      if (issue.code === "TARGET_CELLS_NOT_EMPTY" || issue.code === "RESERVED_ROWS_INSUFFICIENT") {
        return true;
      }
      if (issue.code === "STATIC_CONTENT_IN_WRITE_ROWS") {
        const rows = (issue.locations ?? [])
          .map((location) => Number(location.match(/(\d+)$/)?.[1] ?? 0))
          .filter((row) => row > 0);
        return rows.length > 0 && rows.every((row) => row <= lastExistingRow);
      }
      return false;
    };
    const blocking = plan.issues.filter(
      (issue) => issue.level === "error" && !isExistingContentIssue(issue),
    );
    if (blocking.length > 0) {
      return fail("模板存在未处理的写入风险，新增学生已停止", blocking.map((issue) => issue.message));
    }
    const mappedColumns = [...new Set(mappings
      .map((mapping) => Number(mapping.targetColId.match(/^col-(\d+)$/)?.[1] ?? -1) + 1)
      .filter((column) => column > 0))];
    const lastReservedRow = await findLastReservedRow(
      input.targetPath,
      (input.targetSheetIndex ?? 1) - 1,
      mappedColumns,
      lastExistingRow + 1,
    );
    const capacity = Math.max(0, lastReservedRow - lastExistingRow);
    if (pendingNewRows.length > capacity) {
      const extension = path.extname(workspace.workingCopyPath).toLowerCase();
      if (extension !== ".xlsx" && extension !== ".xls") {
        return fail(`模板预留行不足：需要新增 ${pendingNewRows.length} 行，剩余 ${capacity} 行`);
      }
      allowAppendRows = true;
    }
    nextNewRow = lastExistingRow + 1;
  }

  const operationId = randomUUID();
  const writes: MinimalCellWrite[] = [];
  const allowOverwrite = new Set<string>();
  const issues: string[] = [];
  const appliedSourceRows: number[] = [];
  const usedTargetRows = new Set<number>();
  let updatedRowCount = 0;
  let appendedRowCount = 0;
  let skippedCellCount = 0;

  const applyCellOverrides = (
    rowWrites: MinimalCellWrite[],
    targetRow: number,
    overrides: MatchResolution["cellOverrides"],
  ): void => {
    for (const [colId, rawValue] of Object.entries(overrides ?? {})) {
      const index = Number(String(colId).match(/^col-(\d+)$/)?.[1] ?? -1);
      const value = String(rawValue ?? "").trim();
      if (index < 0 || !value) continue;
      const column = index + 1;
      const existing = rowWrites.find((write) => write.column === column);
      if (existing) {
        existing.value = value;
        existing.overwrite = true;
        continue;
      }
      rowWrites.push({
        row: targetRow,
        column,
        value,
        forceText: /^\d{11,}$/.test(value),
        overwrite: true,
      });
    }
  };

  for (const row of preview.rows) {
    const resolution = nextResolutions[String(row.sourceRow)];
    if (resolution?.action === "ignore" || resolution?.action === "keep_target") continue;
    const reapply = alreadyApplied(resolution);

    const sourceValues = sourceByRow.get(row.sourceRow);
    if (!sourceValues) {
      issues.push(`源第 ${row.sourceRow} 行不存在，已跳过`);
      continue;
    }

    const action = resolution?.action ?? (row.status === "matched" ? "choose" : null);
    const targetRow = resolution?.targetRow ?? (row.status === "matched" ? row.targetRows[0] : undefined);
    if (!action) continue;

    if (action === "new") {
      if (reapply) continue;
      if (resolution?.appliedTargetRow) {
        const existingNewRow = resolution.appliedTargetRow;
        if (usedTargetRows.has(existingNewRow)) {
          return fail(`多个源行指向同一个目标第 ${existingNewRow} 行，请先在纠正页调整后再写入`);
        }
        usedTargetRows.add(existingNewRow);
        const existingValues = targetByRow.get(existingNewRow) ?? [];
        const rowWrites = buildMinimalCellWrites([sourceValues as string[]], rules, existingNewRow, dataStartRow);
        applyCellOverrides(rowWrites, existingNewRow, resolution.cellOverrides);
        let added = 0;
        for (const write of rowWrites) {
          const value = String(write.value ?? "");
          if (!value.trim()) continue;
          const current = String(existingValues[write.column - 1] ?? "").trim();
          if (current && current === value.trim()) {
            skippedCellCount += 1;
            continue;
          }
          if (current) allowOverwrite.add(`${columnName(write.column)}${existingNewRow}`);
          writes.push(withForceText({ ...write, value }));
          added += 1;
        }
        if (added > 0) {
          updatedRowCount += 1;
          markApplied(nextResolutions, row.sourceRow, action, operationId, existingNewRow, existingNewRow);
          appliedSourceRows.push(row.sourceRow);
        }
        continue;
      }
      if (!nextNewRow) return fail("无法计算新增行位置");
      if (usedTargetRows.has(nextNewRow)) {
        return fail(`多个源行指向同一个目标第 ${nextNewRow} 行，请先在纠正页调整后再写入`);
      }
      usedTargetRows.add(nextNewRow);
      const rowWrites = buildMinimalCellWrites([sourceValues as string[]], rules, nextNewRow, dataStartRow)
        .filter((write) => String(write.value ?? "").trim() !== "");
      applyCellOverrides(rowWrites, nextNewRow, resolution?.cellOverrides);
      writes.push(...rowWrites.map(withForceText));
      markApplied(nextResolutions, row.sourceRow, action, operationId, nextNewRow, nextNewRow);
      appliedSourceRows.push(row.sourceRow);
      appendedRowCount += 1;
      nextNewRow += 1;
      continue;
    }

    if (!targetRow || !targetByRow.has(targetRow)) {
      return fail(`源第 ${row.sourceRow} 行没有有效的目标行，已停止写入`);
    }
    if (usedTargetRows.has(targetRow)) {
      return fail(`多个源行指向同一个目标第 ${targetRow} 行，请先在纠正页调整后再写入`);
    }
    usedTargetRows.add(targetRow);

    const targetValues = targetByRow.get(targetRow) ?? [];
    const rowWrites = buildMinimalCellWrites([sourceValues as string[]], rules, targetRow, dataStartRow);
    applyCellOverrides(rowWrites, targetRow, resolution?.cellOverrides);
    let added = 0;
    for (const write of rowWrites) {
      const value = String(write.value ?? "");
      if (!value.trim()) continue;
      const current = String(targetValues[write.column - 1] ?? "").trim();
      if (current && current === value.trim()) {
        skippedCellCount += 1;
        continue;
      }
      if (action === "choose" && current && !write.overwrite) {
        skippedCellCount += 1;
        issues.push(`目标第 ${targetRow} 行第 ${write.column} 列已有值，已跳过`);
        continue;
      }
      if ((action === "confirm" || write.overwrite) && current) {
        allowOverwrite.add(`${columnName(write.column)}${targetRow}`);
      }
      writes.push(withForceText({ ...write, value }));
      added += 1;
    }
    if (added > 0) {
      updatedRowCount += 1;
      markApplied(nextResolutions, row.sourceRow, action, operationId, targetRow);
      appliedSourceRows.push(row.sourceRow);
    }
  }

  if (writes.length === 0) {
    return {
      ok: true,
      updatedRowCount: 0,
      appendedRowCount: 0,
      writtenCellCount: 0,
      skippedCellCount,
      message: `目标表与源表一致，无需改动；可以直接导出工作副本${warnings.length ? `；${warnings.length} 条数据需要人工核对` : ""}`,
      issues: issues.slice(0, 20),
      warnings: warnings.slice(0, 20),
      resolutions: nextResolutions,
    };
  }

  const extension = path.extname(workspace.workingCopyPath).toLowerCase();
  if (extension !== ".xls" && extension !== ".xlsx") {
    return fail("工作副本格式不支持写入");
  }
  const backupPath = path.join(workspace.dir, `working-copy.backup-${Date.now()}${extension}`);
  const tempPath = path.join(workspace.dir, `working-copy.tmp-${randomUUID()}${extension}`);
  const targetHashBefore = workspace.targetPath
    ? sha256(await fs.readFile(workspace.targetPath))
    : "";

  await fs.copyFile(workspace.workingCopyPath, backupPath);
  await pruneWorkingCopyBackups(workspace).catch(() => undefined);

  try {
    const templateBuffer = await fs.readFile(workspace.workingCopyPath);
    const sheetIndex = (input.targetSheetIndex ?? 1) - 1;
    const verification = extension === ".xlsx"
      ? await exportMinimalXlsx(
        workspace.workingCopyPath,
        tempPath,
        sheetIndex,
        writes,
        templateBuffer,
        [...allowOverwrite],
        allowAppendRows,
      )
      : await exportMinimalXls(
        workspace.workingCopyPath,
        tempPath,
        sheetIndex,
        writes,
        templateBuffer,
        [...allowOverwrite],
        allowAppendRows,
      );

    const targetHashAfter = workspace.targetPath
      ? sha256(await fs.readFile(workspace.targetPath))
      : "";
    if (targetHashBefore !== targetHashAfter) {
      throw new Error("目标原表在写入期间发生变化，已停止");
    }

    await writePendingWrite(workspace, {
      operationId,
      backupPath,
      sourceRows: appliedSourceRows,
      startedAt: new Date().toISOString(),
    });
    await fs.copyFile(tempPath, workspace.workingCopyPath);
    await fs.rm(tempPath, { force: true });

    return {
      ok: true,
      operationId,
      updatedRowCount,
      appendedRowCount,
      writtenCellCount: writes.length,
      skippedCellCount,
      backupPath,
      workingCopyPath: workspace.workingCopyPath,
      message: `已写入工作副本：更新 ${updatedRowCount} 行，新增 ${appendedRowCount} 行，写入 ${writes.length} 个单元格（校验 ${verification.modifiedCellCount} 个）${warnings.length ? `；${warnings.length} 条数据需要人工核对` : ""}`,
      issues: issues.slice(0, 20),
      warnings: warnings.slice(0, 20),
      resolutions: nextResolutions,
    };
  } catch (error) {
    await fs.copyFile(backupPath, workspace.workingCopyPath).catch(() => undefined);
    await fs.rm(tempPath, { force: true }).catch(() => undefined);
    await clearPendingWrite(workspace).catch(() => undefined);
    const message = error instanceof Error ? error.message : String(error);
    return {
      ok: false,
      error: `写入失败，已回滚工作副本：${message}`,
      backupPath,
      issues: issues.slice(0, 20),
      resolutions,
    };
  }
};
