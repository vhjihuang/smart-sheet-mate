export interface TaskStatusMeta {
  label: string;
  className: string;
}

/** 任务状态文案与配色的唯一来源，避免各页面各写一套导致文案漂移 */
export const TASK_STATUS_META: Record<string, TaskStatusMeta> = {
  CREATED: { label: "已创建", className: "bg-gray-100 text-gray-600" },
  FILES_SELECTED: { label: "已选文件", className: "bg-gray-100 text-gray-600" },
  ANALYZING: { label: "分析中", className: "bg-info-muted text-info" },
  PLANNING: { label: "生成计划", className: "bg-info-muted text-info" },
  EXECUTING: { label: "执行中", className: "bg-warning-muted text-warning" },
  VERIFYING: { label: "校验中", className: "bg-warning-muted text-warning" },
  WAITING_FOR_USER: { label: "等待你处理", className: "bg-warning-muted text-warning" },
  READY_FOR_REVIEW: { label: "待确认", className: "bg-action-muted text-action" },
  WAITING_FOR_EXPORT: { label: "待导出", className: "bg-action-muted text-action" },
  EXPORTED: { label: "已导出", className: "bg-success-muted text-success" },
  FAILED: { label: "失败", className: "bg-danger-muted text-danger" },
  CANCELLED: { label: "已取消", className: "bg-gray-100 text-gray-500" },
  INTERRUPTED: { label: "已中断", className: "bg-warning-muted text-warning" },
};

const FALLBACK_META: TaskStatusMeta = { label: "未知状态", className: "bg-gray-100 text-gray-600" };

export const taskStatusMeta = (status?: string | null): TaskStatusMeta => {
  if (!status) return { label: "加载中", className: "bg-gray-100 text-gray-600" };
  return TASK_STATUS_META[status] ?? { label: status, className: FALLBACK_META.className };
};
