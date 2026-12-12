export interface SharedTransformRule {
  min: number;
  grade: string;
}

export type SharedTransformType =
  | "TRIM"
  | "UPPER"
  | "LOWER"
  | "CROP"
  | "REPLACE"
  | "PREFIX"
  | "SUFFIX"
  | "DATE_FORMAT"
  | "ID_BIRTHDATE"
  | "ID_AGE"
  | "SCORE_GRADE"
  | "ID_MASK";

export interface EmptyTransformStep {
  type: "TRIM" | "UPPER" | "LOWER";
  params: Record<string, never>;
}

export interface CropTransformStep {
  type: "CROP";
  params: {
    start: number;
    length?: number;
  };
}

export interface ReplaceTransformStep {
  type: "REPLACE";
  params: {
    from: string;
    to?: string;
  };
}

export interface TextTransformStep {
  type: "PREFIX" | "SUFFIX";
  params: {
    text: string;
  };
}

export interface DateFormatTransformStep {
  type: "DATE_FORMAT";
  params: {
    toFormat?: string;
  };
}

export interface IdBirthdateTransformStep {
  type: "ID_BIRTHDATE";
  params: {
    toFormat?: string;
  };
}

export interface IdAgeTransformStep {
  type: "ID_AGE";
  params: {
    asOf?: string;
  };
}

export interface ScoreGradeTransformStep {
  type: "SCORE_GRADE";
  params: {
    rules: SharedTransformRule[];
  };
}

export interface IdMaskTransformStep {
  type: "ID_MASK";
  params: {
    keepStart?: number;
    keepEnd?: number;
  };
}

export type SharedTransformStep =
  | EmptyTransformStep
  | CropTransformStep
  | ReplaceTransformStep
  | TextTransformStep
  | DateFormatTransformStep
  | IdBirthdateTransformStep
  | IdAgeTransformStep
  | ScoreGradeTransformStep
  | IdMaskTransformStep;

const KNOWN_TRANSFORM_TYPES = new Set([
  "TRIM", "UPPER", "LOWER", "CROP", "REPLACE",
  "PREFIX", "SUFFIX", "DATE_FORMAT",
  "ID_BIRTHDATE", "ID_AGE", "SCORE_GRADE", "ID_MASK",
]);

export const normalizeTransformSteps = (steps: unknown): SharedTransformStep[] => {
  if (!Array.isArray(steps)) return [];
  const result: SharedTransformStep[] = [];
  for (const item of steps) {
    if (!item || typeof item !== "object") continue;
    const raw = item as Record<string, unknown>;
    const type = String(raw.type ?? raw.op ?? "").toUpperCase();
    if (!KNOWN_TRANSFORM_TYPES.has(type)) continue;
    const params = raw.params && typeof raw.params === "object"
      ? { ...(raw.params as Record<string, unknown>) }
      : {};
    for (const [key, value] of Object.entries(raw)) {
      if (key === "type" || key === "op" || key === "params") continue;
      if (params[key] === undefined) params[key] = value;
    }
    if ((type === "PREFIX" || type === "SUFFIX") && params.text === undefined && params.value !== undefined) {
      params.text = params.value;
    }
    result.push({ type, params } as SharedTransformStep);
  }
  return result;
};

export interface SharedSlotConfig {
  type: 'JOIN' | 'SUM' | 'CUSTOM';
  separator?: string;
}

export interface SharedMappingNode {
  id: string;
  sourceId: string;
  sourceLabel: string;
  value?: string;
  sequence?: boolean;
  steps: SharedTransformStep[];
  forceText?: boolean;
  children?: SharedMappingNode[];
}

export function applyStep(value: string | number | null | undefined, step: SharedTransformStep): string {
  const strValue = value === null || value === undefined ? "" : String(value);
  const originalValue = strValue;

  try {
    const params = (step.params ?? {}) as {
      start?: number;
      length?: number;
      from?: string;
      to?: string;
      text?: string;
      toFormat?: string;
      keepStart?: number;
      keepEnd?: number;
      asOf?: string;
      rules?: Array<{ min: number; max?: number; grade: string }>;
    };
    switch (step.type) {
      case "TRIM":
        return strValue.trim();

      case "UPPER":
        return strValue.toUpperCase();

      case "LOWER":
        return strValue.toLowerCase();

      case "CROP": {
        const start = params.start;
        const length = params.length ?? strValue.length;
        if (start == null || start < 0) return strValue;
        if (start >= strValue.length) return "";
        return strValue.substring(start, Math.min(strValue.length, start + length));
      }

      case "REPLACE": {
        const from = params.from;
        const to = params.to ?? "";
        if (!from) return strValue;
        return strValue.replaceAll(from, to);
      }

      case "PREFIX":
        return (params.text || "") + strValue;

      case "SUFFIX":
        return strValue + (params.text || "");

      case "ID_MASK": {
        const keepStart = Math.max(0, params.keepStart ?? 6);
        const keepEnd = Math.max(0, params.keepEnd ?? 4);
        if (strValue.length <= keepStart + keepEnd) return strValue;
        const masked = "*".repeat(Math.max(0, strValue.length - keepStart - keepEnd));
        const suffix = keepEnd > 0 ? strValue.slice(-keepEnd) : "";
        return strValue.slice(0, keepStart) + masked + suffix;
      }

      case "SCORE_GRADE": {
        const score = parseFloat(strValue);
        if (Number.isNaN(score)) return strValue;
        const rules = params.rules || [];
        const sorted = [...rules].sort((a, b) => b.min - a.min);
        for (const rule of sorted) {
          if (score >= rule.min) return rule.grade;
        }
        return strValue;
      }

      case "DATE_FORMAT": {
        const toFormat = params.toFormat || "YYYY-MM-DD";
        if (!strValue.trim()) return strValue;
        return applyDateFormat(strValue.trim(), toFormat);
      }

      case "ID_BIRTHDATE": {
        const id = strValue.trim().toUpperCase();
        let birth = "";
        if (/^\d{17}[\dX]$/.test(id)) {
          birth = id.slice(6, 14);
        } else if (/^\d{15}$/.test(id)) {
          birth = `19${id.slice(6, 12)}`;
        } else {
          return "";
        }
        return applyDateFormat(birth, params.toFormat || "YYYY-MM-DD");
      }

      case "ID_AGE": {
        const id = strValue.trim().toUpperCase();
        let birthYear = 0;
        let birthMonth = 0;
        if (/^\d{17}[\dX]$/.test(id)) {
          birthYear = Number(id.slice(6, 10));
          birthMonth = Number(id.slice(10, 12));
        } else if (/^\d{15}$/.test(id)) {
          birthYear = Number(`19${id.slice(6, 8)}`);
          birthMonth = Number(id.slice(8, 10));
        } else {
          return "";
        }
        if (birthYear < 1900 || birthMonth < 1 || birthMonth > 12) return "";
        const asOf = params.asOf?.match(/^(\d{4})-(\d{1,2})/);
        const now = new Date();
        const asOfYear = asOf ? Number(asOf[1]) : now.getFullYear();
        const asOfMonth = asOf ? Number(asOf[2]) : now.getMonth() + 1;
        const months = (asOfYear - birthYear) * 12 + (asOfMonth - birthMonth);
        if (months < 0) return "";
        return String(Math.floor(months / 12));
      }

      default:
        return strValue;
    }
  } catch {
    return originalValue;
  }
}

function buildValidLocalDate(
  year: number,
  month: number,
  day: number,
  hours = 0,
  minutes = 0,
  seconds = 0,
): Date | null {
  if (
    !Number.isInteger(year)
    || !Number.isInteger(month)
    || !Number.isInteger(day)
    || year < 1900
    || month < 1
    || month > 12
    || day < 1
    || day > 31
    || hours < 0
    || hours > 23
    || minutes < 0
    || minutes > 59
    || seconds < 0
    || seconds > 59
  ) {
    return null;
  }
  const candidate = new Date(year, month - 1, day, hours, minutes, seconds);
  if (
    Number.isNaN(candidate.getTime())
    || candidate.getFullYear() !== year
    || candidate.getMonth() !== month - 1
    || candidate.getDate() !== day
  ) {
    return null;
  }
  return candidate;
}

function applyDateFormat(value: string, toFormat: string): string {
  let date: Date | null = null;
  const serial = Number(value);
  const isFourDigitYear = value.length === 4 && serial >= 1900 && serial <= 2099;
  if (/^\d+$/.test(value) && value.length <= 5 && !isFourDigitYear) {
    const utcDate = new Date((parseInt(value, 10) - 25569) * 86400 * 1000);
    if (!Number.isNaN(utcDate.getTime())) {
      date = new Date(
        utcDate.getUTCFullYear(),
        utcDate.getUTCMonth(),
        utcDate.getUTCDate(),
        utcDate.getUTCHours(),
        utcDate.getUTCMinutes(),
        utcDate.getUTCSeconds(),
      );
    }
  }
  if (!date && /^\d{8}$/.test(value)) {
    date = buildValidLocalDate(
      parseInt(value.slice(0, 4), 10),
      parseInt(value.slice(4, 6), 10),
      parseInt(value.slice(6, 8), 10),
    );
  }
  if (!date) {
    const cnMatch = value.match(/^(\d{4})年(\d{1,2})月(\d{1,2})日?$/);
    if (cnMatch) {
      date = buildValidLocalDate(
        parseInt(cnMatch[1], 10),
        parseInt(cnMatch[2], 10),
        parseInt(cnMatch[3], 10),
      );
    }
  }
  if (!date) {
    const separatedMatch = value.match(
      /^(\d{4})[-./](\d{1,2})[-./](\d{1,2})(?:[T\s](\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?$/,
    );
    if (separatedMatch) {
      date = buildValidLocalDate(
        parseInt(separatedMatch[1], 10),
        parseInt(separatedMatch[2], 10),
        parseInt(separatedMatch[3], 10),
        separatedMatch[4] ? parseInt(separatedMatch[4], 10) : 0,
        separatedMatch[5] ? parseInt(separatedMatch[5], 10) : 0,
        separatedMatch[6] ? parseInt(separatedMatch[6], 10) : 0,
      );
    }
  }
  if (!date || Number.isNaN(date.getTime())) return value;

  const pad = (n: number) => String(n).padStart(2, "0");
  return toFormat
    .replaceAll("YYYY", String(date.getFullYear()))
    .replaceAll("YY", String(date.getFullYear()).slice(-2))
    .replaceAll("MM", pad(date.getMonth() + 1))
    .replaceAll("DD", pad(date.getDate()))
    .replaceAll("HH", pad(date.getHours()))
    .replaceAll("mm", pad(date.getMinutes()))
    .replaceAll("ss", pad(date.getSeconds()));
}

export function applyPipeline(value: string, steps: SharedTransformStep[]): string {
  let result = value ?? "";
  for (const step of steps) {
    result = applyStep(result, step);
  }
  return result;
}

export function aggregateValues(values: string[], config: SharedSlotConfig): string {
  if (config.type === "SUM") {
    const sum = values.reduce((acc, v) => acc + (parseFloat(v) || 0), 0);
    return String(Number.isInteger(sum) ? sum : sum.toFixed(2));
  }
  return values.join(config.separator ?? "");
}
