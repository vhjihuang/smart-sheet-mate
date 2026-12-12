import { useState } from "react";
import { AlertTriangle, CheckCircle2, FileSpreadsheet, Layers3, ShieldAlert } from "lucide-react";
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
} from "@/components/ui/dialog";
import { Button } from "@/components/ui/button";
import type { ExportPlan, TemplateFeatureSummary } from "@/types";

interface ExportPlanDialogProps {
  open: boolean;
  plan: ExportPlan | null;
  confirmable?: boolean;
  authorizing?: boolean;
  exporting?: boolean;
  onOpenChange: (open: boolean) => void;
  onExport: () => void;
  onAuthorizeOverwrite?: () => void;
}

const formatSheetState = (state: string) => {
  if (state === "hidden") return "隐藏";
  if (state === "veryHidden") return "深度隐藏";
  return "可见";
};

const skipReasonLabel: Record<string, string> = {
  blank: "空行",
  "repeated-header": "重复表头",
  "numbering-helper": "编号辅助行",
  "summary-row": "汇总行",
  "possible-note": "疑似说明",
};

const formatKindLabel = (kind: ExportPlan["columnFormats"][number]["variants"][number]["formatKind"]) => ({
  general: "常规",
  text: "文本",
  number: "数字",
  percentage: "百分比",
  date: "日期/时间",
  unknown: "未知",
}[kind]);

const styleSourceLabel = (source: ExportPlan["columnFormats"][number]["variants"][number]["styleSource"]) => ({
  cell: "单元格样式",
  row: "行样式",
  column: "列样式",
  default: "默认样式",
}[source]);

const getFeatureLabels = (summary: TemplateFeatureSummary): string[] => {
  const features = [
    [summary.formulaCount, "公式"],
    [summary.mergeCount, "合并区域"],
    [summary.dataValidationCount, "数据验证"],
    [summary.conditionalFormattingCount, "条件格式"],
    [summary.tableCount, "表格"],
    [summary.chartCount, "图表"],
    [summary.imageCount, "图片"],
    [summary.externalLinkCount, "外部链接"],
    [summary.pivotTableCount, "透视表"],
    [summary.embeddedObjectCount, "嵌入对象"],
    [summary.hiddenSheetCount, "隐藏工作表"],
    [summary.protectedSheetCount, "受保护工作表"],
    [summary.activeXControlCount, "ActiveX"],
  ] as const;
  const labels = features
    .filter(([count]) => count > 0)
    .map(([count, label]) => `${label} ${count}`);
  if (summary.hasWorkbookProtection) labels.push("工作簿结构保护");
  if (summary.hasDigitalSignature) labels.push("数字签名");
  if (summary.hasMacros) labels.push("宏");
  return labels;
};

export const ExportPlanDialog = ({
  open,
  plan,
  confirmable = false,
  authorizing = false,
  exporting = false,
  onOpenChange,
  onExport,
  onAuthorizeOverwrite,
}: ExportPlanDialogProps) => {
  const [acknowledgedPlanToken, setAcknowledgedPlanToken] = useState<string | null>(null);
  if (!plan) return null;
  const overwriteAcknowledged = acknowledgedPlanToken === plan.planToken;

  const blockingIssues = plan.issues.filter((issue) => issue.level === "error");
  const warningIssues = plan.issues.filter((issue) => issue.level === "warning");
  const requiresOverwriteAuthorization = plan.issues.some(
    (issue) => issue.code === "TARGET_CELLS_NOT_EMPTY",
  );
  const featureLabels = getFeatureLabels(plan.compatibility.summary);
  const compatibilityText = plan.compatibility.status === "blocked"
    ? "存在不可安全修改的结构"
    : plan.compatibility.status === "review"
      ? "可导出，包含需复核结构"
      : "未发现特殊兼容性风险";

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="sm:max-w-xl rounded-2xl border border-gray-200 shadow-xl p-0 overflow-hidden bg-white">
        <div className={`h-1.5 w-full ${plan.canExport ? "bg-success" : "bg-danger"}`} />
        <div className="p-6">
          <DialogHeader className="mb-5">
            <div className="flex items-center gap-3">
              <div className={`p-2 rounded-xl ${plan.canExport ? "bg-success-muted" : "bg-danger-muted"}`}>
                {plan.canExport ? (
                  <CheckCircle2 size={20} className="text-success" />
                ) : (
                  <ShieldAlert size={20} className="text-danger" />
                )}
              </div>
              <div>
                <DialogTitle className="text-lg font-semibold text-gray-900 tracking-tight">
                  {plan.canExport ? "确认填入计划" : "这条计划写不进目标表"}
                </DialogTitle>
                <DialogDescription className="text-xs text-gray-500">
                  {plan.canExport
                    ? (confirmable ? "确认写入范围后，由你选择保存位置并导出" : "计划预览，导出前需要人工确认")
                    : "下面是阻断原因；已匹配的结果不受影响，可在「处理匹配」页导出"}
                </DialogDescription>
              </div>
            </div>
          </DialogHeader>

          <div className="space-y-3 max-h-[410px] overflow-y-auto pr-1">
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div className="rounded-xl border border-gray-200 bg-gray-50/60 p-3">
                <div className="flex items-center gap-2 text-[11px] font-semibold text-gray-500">
                  <FileSpreadsheet size={13} /> 源数据
                </div>
                <p className="mt-2 text-sm font-semibold text-gray-900 truncate" title={plan.sourceSheetName}>
                  {plan.sourceSheetName}
                </p>
                <p className="mt-1 text-xs text-gray-500">
                  第 {plan.sourceDataStartRow} 行起，共 {plan.sourceDataRowCount} 行
                </p>
                {plan.sourceSkippedRowCount > 0 && (
                  <p className="mt-1 text-[11px] text-gray-500">
                    已跳过 {plan.sourceSkippedRowCount} 行空行、重复表头或编号/汇总行
                  </p>
                )}
              </div>
              <div className="rounded-xl border border-gray-200 bg-gray-50/60 p-3">
                <div className="flex items-center gap-2 text-[11px] font-semibold text-gray-500">
                  <FileSpreadsheet size={13} /> 目标模板
                </div>
                <p className="mt-2 text-sm font-semibold text-gray-900 truncate" title={plan.templateSheetName}>
                  {plan.templateSheetName}
                </p>
                <p className="mt-1 text-xs text-gray-500">
                  写入第 {plan.writeStartRow} - {plan.writeEndRow} 行，{plan.mappedColumnCount} 列
                </p>
                <p className={`mt-1 text-[11px] font-medium ${
                  plan.templateSafeCapacity >= plan.sourceDataRowCount
                    ? "text-success"
                    : "text-danger"
                }`}>
                  {plan.templateSafeCapacity > 0
                    ? `从第 ${plan.writeStartRow} 行起可安全写入 ${plan.templateSafeCapacity} 行，至第 ${plan.templateLastSafeRow} 行${
                      plan.issues.some((issue) => issue.code === "APPEND_ROWS_WITH_CLONED_STYLE")
                        ? "（含末尾追加行）"
                        : ""
                    }`
                    : `第 ${plan.writeStartRow} 行起没有连续安全空行`}
                </p>
                {plan.capacityLimitingColumns.length > 0 && (
                  <p className="mt-1 text-[11px] text-gray-500">
                    容量受 {plan.capacityLimitingColumns.join("、")} 列限制
                  </p>
                )}
                <p className="mt-1 text-[11px] text-gray-500">
                  {plan.writeTypeSummary.numericCellCount} 个数值，{plan.writeTypeSummary.textCellCount} 个文本
                  {plan.writeTypeSummary.warningCellCount > 0
                    ? `，${plan.writeTypeSummary.warningCellCount} 个需核对`
                    : ""}
                </p>
              </div>
            </div>

            {plan.columnFormats.length > 0 && (
              <div className="rounded-xl border border-gray-200 bg-gray-50/60 p-3">
                <div className="flex items-center justify-between gap-3">
                  <p className="flex items-center gap-1.5 text-[11px] font-semibold text-gray-500">
                    <Layers3 size={12} /> 列级格式体检
                  </p>
                  <span className="text-[11px] text-gray-400">
                    已检查全部连续安全预留单元格
                  </span>
                </div>
                <div className="mt-2 space-y-2">
                  {plan.columnFormats.map((column) => (
                    <div key={column.column} className="rounded-lg bg-white p-2.5 ring-1 ring-gray-200">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <p className="text-xs font-medium text-gray-900">
                          {column.column} 列 · {column.targetName}
                        </p>
                        <span className={`text-[11px] font-medium ${
                          column.mixed || column.unknownCellCount > 0
                            ? "text-warning"
                            : "text-success"
                        }`}>
                          {column.inspectedCellCount} 个预留单元格
                          {column.mixed ? " · 格式不一致" : ""}
                          {column.unknownCellCount > 0 ? ` · ${column.unknownCellCount} 个未知` : ""}
                        </span>
                      </div>
                      <div className="mt-1.5 space-y-1">
                        {column.variants.map((variant) => (
                          <p
                            key={`${variant.formatKind}-${variant.formatCode}-${variant.styleSource}`}
                            className="text-[11px] leading-relaxed text-gray-500"
                          >
                            {formatKindLabel(variant.formatKind)}
                            {" · "}
                            {variant.formatCode || "未识别格式代码"}
                            {" · "}
                            {styleSourceLabel(variant.styleSource)}
                            {" · "}
                            {variant.cellCount} 个
                            {(column.mixed || variant.formatKind === "unknown") && variant.locations.length > 0
                              ? `（${variant.locations.join("、")}${variant.cellCount > variant.locations.length ? " 等" : ""}）`
                              : ""}
                          </p>
                        ))}
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            )}

            {plan.sourceSkippedRows.length > 0 && (
              <div className="rounded-xl border border-gray-200 bg-gray-50/60 p-3">
                <p className="text-[11px] font-semibold text-gray-500">
                  源数据选行结果
                </p>
                <p className="mt-1 text-xs leading-relaxed text-gray-600">
                  自动跳过：{plan.sourceSkippedRows.map(({ rowNumber, reason }) => (
                    `第 ${rowNumber} 行（${skipReasonLabel[reason] ?? reason}）`
                  )).join("、")}
                  {plan.sourceSkippedRowCount > plan.sourceSkippedRows.length ? " 等" : ""}
                </p>
              </div>
            )}

            {plan.preservedSheets.length > 0 && (
              <div className="rounded-xl border border-gray-200 bg-gray-50/60 p-3">
                <p className="text-[11px] font-semibold text-gray-500">
                  其他工作表（将一并保留）
                </p>
                <div className="mt-2 flex flex-wrap gap-1.5">
                  {plan.preservedSheets.map((sheet) => (
                    <span key={sheet.name} className="rounded-full bg-white px-2 py-1 text-xs text-gray-600 ring-1 ring-gray-200">
                      {sheet.name} · {formatSheetState(sheet.state)}
                    </span>
                  ))}
                </div>
              </div>
            )}

            <div className="rounded-xl border border-gray-200 bg-gray-50/60 p-3">
              <div className="flex items-center justify-between gap-3">
                <p className="flex items-center gap-1.5 text-[11px] font-semibold text-gray-500">
                  <Layers3 size={12} /> 模板兼容性体检
                </p>
                <span className={`text-[11px] font-medium ${
                  plan.compatibility.status === "blocked" ? "text-danger" : "text-success"
                }`}>
                  {compatibilityText}
                </span>
              </div>
              <div className="mt-2 flex flex-wrap gap-1.5">
                {featureLabels.length > 0 ? featureLabels.map((label) => (
                  <span key={label} className="rounded-full bg-white px-2 py-1 text-[11px] text-gray-600 ring-1 ring-gray-200">
                    {label}
                  </span>
                )) : (
                  <span className="text-xs text-gray-600">普通工作簿结构</span>
                )}
              </div>
            </div>

            {blockingIssues.length > 0 && (
              <div className="space-y-2">
                <p className="flex items-center gap-1.5 text-[11px] font-semibold text-danger">
                  <ShieldAlert size={12} /> 必须先处理
                </p>
                {blockingIssues.map((issue) => (
                  <div key={issue.code} className="rounded-xl border border-danger/20 bg-danger-muted p-3">
                    <p className="text-xs leading-relaxed text-gray-800 font-medium">{issue.message}</p>
                    {issue.locations && issue.locations.length > 0 && (
                      <p className="mt-1 text-[11px] text-gray-500 break-words">
                        位置：{issue.locations.join("、")}
                      </p>
                    )}
                  </div>
                ))}
              </div>
            )}

            {requiresOverwriteAuthorization && onAuthorizeOverwrite && (
              <div className="rounded-xl border border-warning/30 bg-warning-muted p-3">
                <p className="text-xs leading-relaxed text-gray-800 font-medium">
                  目标区域已有 {plan.occupiedMappedCells.length} 个单元格有内容。授权后，导出文件中的这些单元格将写入新值。原模板文件不会被修改。
                </p>
                <label className="mt-2 flex items-center gap-2 text-xs text-gray-700">
                  <input
                    type="checkbox"
                    checked={overwriteAcknowledged}
                    onChange={(event) => setAcknowledgedPlanToken(
                      event.target.checked ? plan.planToken : null,
                    )}
                  />
                  我确认覆盖这 {plan.occupiedMappedCells.length} 个单元格
                </label>
                <Button
                  className="mt-2 h-8 rounded-lg text-xs font-medium"
                  disabled={!overwriteAcknowledged || authorizing}
                  onClick={onAuthorizeOverwrite}
                >
                  {authorizing ? "正在重新检查" : "授权覆盖并重新检查"}
                </Button>
              </div>
            )}

            {warningIssues.length > 0 && (
              <div className="space-y-2">
                <p className="flex items-center gap-1.5 text-[11px] font-semibold text-warning">
                  <AlertTriangle size={12} /> 导出后请复核
                </p>
                {warningIssues.map((issue) => (
                  <div key={issue.code} className="rounded-xl border border-warning/20 bg-warning-muted p-3">
                    <p className="text-xs leading-relaxed text-gray-800 font-medium">{issue.message}</p>
                    {issue.locations && issue.locations.length > 0 && (
                      <p className="mt-1 text-[11px] text-gray-500 break-words">
                        位置：{issue.locations.join("、")}
                      </p>
                    )}
                  </div>
                ))}
              </div>
            )}

            {plan.canExport && plan.issues.length === 0 && (
              <div className="rounded-xl border border-success/20 bg-success-muted p-3 text-xs text-success">
                未发现目标区域覆盖或合并区域冲突，可以继续选择导出位置。
              </div>
            )}
          </div>

          <DialogFooter className="mt-6 flex flex-row gap-3 sm:justify-end">
            <Button
              variant="ghost"
              onClick={() => onOpenChange(false)}
              className="flex-1 sm:flex-none h-9 rounded-lg text-xs font-medium text-gray-500 hover:bg-gray-100"
            >
              {confirmable ? "返回修改" : "关闭"}
            </Button>
            {confirmable && plan.canExport && (
              <Button
                onClick={onExport}
                disabled={exporting}
                className="flex-1 sm:flex-none h-9 rounded-lg text-xs font-medium px-6"
              >
                {exporting ? "正在导出…" : "确认并导出"}
              </Button>
            )}
          </DialogFooter>
        </div>
      </DialogContent>
    </Dialog>
  );
};
