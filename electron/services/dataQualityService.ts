import type { ExportMapping } from "../../shared/exportPlan";

interface SourceRowRef {
  rowNumber: number;
  values: unknown[];
}

const ID_PATTERN = /^\d{17}[\dXx]$/;
const LEGACY_ID_PATTERN = /^\d{15}$/;

const maskId = (value: string): string => {
  const trimmed = value.trim();
  if (trimmed.length > 10) return `${trimmed.slice(0, 6)}****${trimmed.slice(-4)}`;
  if (trimmed.length > 4) return `${trimmed.slice(0, 2)}****${trimmed.slice(-2)}`;
  return "****";
};

const maskName = (value: string): string => {
  const chars = [...value];
  if (chars.length <= 1) return value;
  if (chars.length === 2) return `${chars[0]}*`;
  return `${chars[0]}${"*".repeat(chars.length - 2)}${chars[chars.length - 1]}`;
};

const maskPhone = (value: string): string => {
  const digits = value.replace(/[\s-]+/g, "");
  if (digits.length >= 7) return `${digits.slice(0, 3)}****${digits.slice(-4)}`;
  if (digits.length > 2) return `${digits[0]}****${digits.slice(-1)}`;
  return "****";
};

const sourceIndexOf = (sourceId: string | undefined): number => {
  const match = sourceId?.match(/^src-(\d+)$/);
  return match ? Number(match[1]) : -1;
};

const targetIndexOf = (targetColId: string | undefined): number => {
  const match = targetColId?.match(/^col-(\d+)$/);
  return match ? Number(match[1]) : -1;
};

export const collectDataQualityWarnings = (
  mappings: ExportMapping[] | undefined,
  sourceRows: SourceRowRef[],
  sourceLabels: string[],
  targetLabels: string[] = [],
): string[] => {
  const list = mappings ?? [];
  const idIndexes = new Set<number>();
  const prefixIndexes = new Set<number>();
  const phoneIndexes = new Set<number>();

  for (const mapping of list) {
    const index = sourceIndexOf(mapping.sourceId);
    if (index < 0) continue;
    const steps = mapping.steps ?? [];
    const targetIndex = targetIndexOf(mapping.targetColId);
    const targetName = mapping.targetName ?? (targetIndex >= 0 ? targetLabels[targetIndex] ?? "" : "");
    if (steps.some((step) => step.type === "ID_BIRTHDATE" || step.type === "ID_AGE")) idIndexes.add(index);
    if (steps.some((step) => step.type === "PREFIX") && /学籍|学号/.test(targetName)) prefixIndexes.add(index);
    if (/电话|手机|联系方式/.test(targetName)) phoneIndexes.add(index);
  }

  const nameIndex = sourceLabels.findIndex((label) => String(label).includes("姓名"));
  const warnings: string[] = [];
  const idValues = new Map<string, Array<{ rowNumber: number; name: string }>>();

  for (const sourceRow of sourceRows) {
    const rawName = nameIndex >= 0 ? String(sourceRow.values[nameIndex] ?? "").trim() : "";
    const name = maskName(rawName);
    const who = `源第 ${sourceRow.rowNumber} 行${name ? `（${name}）` : ""}`;

    for (const index of idIndexes) {
      const value = String(sourceRow.values[index] ?? "").trim();
      if (!value) continue;
      if (!ID_PATTERN.test(value) && !LEGACY_ID_PATTERN.test(value)) {
        const prefixNote = prefixIndexes.has(index) ? "，学籍号也无法补全" : "";
        const reason = /^\d+$/.test(value)
          ? (value.length < 18
            ? `仅有 ${value.length} 位（标准 18 位，缺少 ${18 - value.length} 位）`
            : `有 ${value.length} 位（标准 18 位，多出 ${value.length - 18} 位）`)
          : "含非数字字符或末位不是 X";
        warnings.push(
          `${who}的身份证有误：“${maskId(value)}”${reason}，因此生日、年龄无法生成${prefixNote}；请核对源表该格后重新匹配`,
        );
        continue;
      }
      const bucket = idValues.get(value) ?? [];
      bucket.push({ rowNumber: sourceRow.rowNumber, name });
      idValues.set(value, bucket);
    }

    for (const index of phoneIndexes) {
      const raw = String(sourceRow.values[index] ?? "").trim();
      const value = raw.replace(/[\s-]/g, "");
      if (value && (value !== raw || !/^1\d{10}$/.test(value))) {
        const reason = value !== raw ? "含空格或横线" : `只有 ${value.length} 位`;
        warnings.push(
          `${who}的电话有误：“${maskPhone(value)}”${reason}，不是标准 11 位手机号；仍会按原值写入，但目标表可能无法通过校验，请核对源表该格`,
        );
      }
    }
  }

  for (const [value, rows] of idValues) {
    if (rows.length < 2) continue;
    const detail = rows.map((row) => `第 ${row.rowNumber} 行${row.name ? `（${row.name}）` : ""}`).join("、");
    warnings.push(
      `身份证“${maskId(value)}”在源表出现 ${rows.length} 次（${detail}），属于源数据重复：匹配会按同一人处理，可能把不同学生合并；请核对源表后删除重复行`,
    );
  }

  return warnings.slice(0, 30);
};
