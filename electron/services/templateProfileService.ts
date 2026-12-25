import * as fs from "node:fs/promises";
import * as path from "node:path";
import { createHash } from "node:crypto";
import * as XLSX from "xlsx";
import type { ExportMapping } from "../../shared/exportPlan";
import type {
  TemplateProfile,
  TemplateProfileColumn,
  TemplateProfileFingerprint,
} from "../../shared/templateProfile";

export interface TemplateProfileLookup {
  templatePath: string;
  sheetIndex?: number;
  headerStartRow?: number;
  headerEndRow?: number;
  dataStartRow?: number;
}

interface HeaderGrid {
  rows: unknown[][];
  fingerprint: TemplateProfileFingerprint;
}

const sha256 = (text: string): string => createHash("sha256").update(text).digest("hex");

const normalizeCell = (value: unknown): string => (value == null ? "" : String(value)).trim();

export const fillMergedCells = (worksheet: XLSX.WorkSheet): void => {
  const merges = worksheet["!merges"] ?? [];
  for (const merge of merges) {
    const origin = worksheet[XLSX.utils.encode_cell(merge.s)];
    const value = origin?.v ?? "";
    const type = origin?.t ?? "s";
    for (let row = merge.s.r; row <= merge.e.r; row += 1) {
      for (let col = merge.s.c; col <= merge.e.c; col += 1) {
        if (row === merge.s.r && col === merge.s.c) continue;
        const copiedCell: XLSX.CellObject = { v: value, t: type };
        if (origin?.w !== undefined) copiedCell.w = origin.w;
        if (origin?.z !== undefined) copiedCell.z = origin.z;
        worksheet[XLSX.utils.encode_cell({ r: row, c: col })] = copiedCell;
      }
    }
  }
};

const headerLabelPath = (rows: unknown[][], colIndex: number): string => {
  const parts: string[] = [];
  for (const row of rows) {
    const text = normalizeCell(row?.[colIndex]);
    if (text && parts[parts.length - 1] !== text) parts.push(text);
  }
  return parts.join("/");
};

const targetColIndex = (targetColId: string): number => {
  const match = String(targetColId ?? "").match(/^col-(\d+)$/);
  return match ? Number(match[1]) : -1;
};

const resolveSourceLabel = (
  mapping: ExportMapping,
  sourceHeaders?: string[],
): ExportMapping => {
  const cloned = structuredClone(mapping);
  if (cloned.sourceLabel || !cloned.sourceId || !sourceHeaders) return cloned;
  const match = cloned.sourceId.match(/^src-(\d+)$/);
  if (!match) return cloned;
  const label = sourceHeaders[Number(match[1])]?.trim();
  return label ? { ...cloned, sourceLabel: label } : cloned;
};

export class TemplateProfileService {
  constructor(private readonly baseDir: string) {}

  async readHeaderLabels(lookup: TemplateProfileLookup): Promise<string[]> {
    const { rows } = await this.readHeaderGrid(lookup);
    const columnCount = rows.reduce((max, row) => Math.max(max, row?.length ?? 0), 0);
    return Array.from({ length: columnCount }, (_, colIndex) => headerLabelPath(rows, colIndex));
  }

  async fingerprint(lookup: TemplateProfileLookup): Promise<TemplateProfileFingerprint> {
    return (await this.readHeaderGrid(lookup)).fingerprint;
  }

  async find(lookup: TemplateProfileLookup): Promise<TemplateProfile | null> {
    try {
      const { fingerprint } = await this.readHeaderGrid(lookup);
      return await this.readByFingerprint(fingerprint);
    } catch {
      return null;
    }
  }

  async saveFromMappings(
    lookup: TemplateProfileLookup,
    mappings: ExportMapping[],
    sourceHeaders?: string[],
  ): Promise<TemplateProfile> {
    const { rows, fingerprint } = await this.readHeaderGrid(lookup);
    const headerColumnCount = rows.reduce((max, row) => Math.max(max, row?.length ?? 0), 0);
    const mappedColumnCount = mappings.reduce(
      (max, mapping) => Math.max(max, targetColIndex(mapping.targetColId) + 1),
      0,
    );
    const columnCount = Math.max(headerColumnCount, mappedColumnCount);

    const grouped = new Map<string, ExportMapping[]>();
    for (const mapping of mappings) {
      const list = grouped.get(mapping.targetColId) ?? [];
      list.push(mapping);
      grouped.set(mapping.targetColId, list);
    }

    const columns: TemplateProfileColumn[] = Array.from({ length: columnCount }, (_, colIndex) => {
      const targetColId = `col-${colIndex}`;
      const targetName = headerLabelPath(rows, colIndex) || `列${colIndex + 1}`;
      const own = grouped.get(targetColId) ?? [];
      if (own.length === 0) {
        const hasHeader = rows.some((row) => normalizeCell(row?.[colIndex]) !== "");
        return {
          targetColId,
          colIndex,
          targetName,
          action: "skip",
          mappings: [],
          skipReason: hasHeader ? "本次未映射，保留模板原值" : "表头为空",
        };
      }
      const action = own.some(
        (mapping) => mapping.value != null
          || mapping.sequence
          || (Array.isArray(mapping.steps) && mapping.steps.length > 0),
      )
        ? "derive"
        : "map";
      return {
        targetColId,
        colIndex,
        targetName,
        action,
        mappings: own.map((mapping) => resolveSourceLabel(mapping, sourceHeaders)),
      };
    });

    const now = new Date().toISOString();
    const existing = await this.readByFingerprint(fingerprint);
    const profile: TemplateProfile = {
      version: 1,
      fingerprint,
      templateFileName: path.basename(lookup.templatePath),
      columns,
      createdAt: existing?.createdAt ?? now,
      updatedAt: now,
    };

    await fs.mkdir(this.baseDir, { recursive: true });
    await fs.writeFile(this.filePath(fingerprint), `${JSON.stringify(profile, null, 2)}\n`, "utf8");
    return profile;
  }

  private async readHeaderGrid(lookup: TemplateProfileLookup): Promise<HeaderGrid> {
    const sheetIndex = Number(lookup.sheetIndex ?? 0);
    const headerStartRow = Number(lookup.headerStartRow);
    const headerEndRow = Number(lookup.headerEndRow);
    if (
      !Number.isInteger(headerStartRow)
      || !Number.isInteger(headerEndRow)
      || headerStartRow < 1
      || headerEndRow < headerStartRow
    ) {
      throw new Error("模板表头行无效，无法生成档案指纹");
    }
    const requestedDataStart = Number(lookup.dataStartRow);
    const dataStartRow = Number.isInteger(requestedDataStart) && requestedDataStart > headerEndRow
      ? requestedDataStart
      : headerEndRow + 1;

    const buffer = await fs.readFile(lookup.templatePath);
    const workbook = XLSX.read(buffer, { type: "buffer", cellDates: true });
    const sheetName = workbook.SheetNames[sheetIndex];
    if (!sheetName) throw new Error(`模板工作表 ${sheetIndex + 1} 不存在`);
    const worksheet = workbook.Sheets[sheetName];
    fillMergedCells(worksheet);
    const allRows = XLSX.utils.sheet_to_json(worksheet, {
      header: 1,
      raw: false,
      defval: "",
    }) as unknown[][];
    const rows = allRows.slice(headerStartRow - 1, headerEndRow);
    const headerText = rows
      .map((row) => row.map(normalizeCell).join("\u0001"))
      .join("\u0002");

    return {
      rows,
      fingerprint: {
        sheetName,
        headerStartRow,
        headerEndRow,
        dataStartRow,
        headerHash: sha256(headerText),
      },
    };
  }

  private async readByFingerprint(
    fingerprint: TemplateProfileFingerprint,
  ): Promise<TemplateProfile | null> {
    try {
      const raw = await fs.readFile(this.filePath(fingerprint), "utf8");
      const profile = JSON.parse(raw) as TemplateProfile;
      if (profile?.version !== 1 || !Array.isArray(profile.columns)) return null;
      if (JSON.stringify(profile.fingerprint) !== JSON.stringify(fingerprint)) return null;
      return profile;
    } catch {
      return null;
    }
  }

  private filePath(fingerprint: TemplateProfileFingerprint): string {
    const key = sha256(JSON.stringify(fingerprint)).slice(0, 32);
    return path.join(this.baseDir, `${key}.json`);
  }
}
