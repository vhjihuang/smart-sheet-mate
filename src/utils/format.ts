import type { WorkingCopyBackup } from "@/types";

/** 路径只保留文件名，空路径给出统一占位 */
export const baseName = (filePath?: string | null): string => {
  if (!filePath) return "未生成";
  const parts = filePath.split(/[\\/]/);
  return parts[parts.length - 1] || filePath;
};

/** 统一时间格式，保留年份，避免跨年任务产生歧义 */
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
