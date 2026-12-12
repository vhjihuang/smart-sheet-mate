import type { WorkingCopyBackup } from "@/types";

export const baseName = (filePath?: string | null, fallback = "未选择"): string => {
  if (!filePath) return fallback;
  const parts = filePath.split(/[\\/]/);
  return parts[parts.length - 1] || filePath;
};

export const formatTime = (value?: string | null): string => {
  if (!value) return "-";
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return value;
  return date.toLocaleString("zh-CN", {
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
  });
};

export const formatBackup = (backup: WorkingCopyBackup): string => (
  `${formatTime(backup.createdAt)} · ${backup.kind === "apply" ? "应用前" : "恢复前"}`
);
