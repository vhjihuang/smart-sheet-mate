import { useCallback, useEffect, useRef, useState, type ReactNode } from "react";
import { ArrowLeftRight, Check, Copy, Download, Eye, FileSpreadsheet, FolderOpen, Loader2, MessageSquare, RefreshCw, Send, Settings, Sparkles, Square, Upload, Users, Wrench, X, XCircle } from "lucide-react";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { ConfirmDialog } from "@/components/ConfirmDialog";
import { ExportPlanDialog } from "@/components/ExportPlanDialog";
import { PageHeader } from "@/components/PageHeader";
import { SheetPreviewDialog } from "@/components/SheetPreviewDialog";
import { showToast } from "@/utils/toast";
import { baseName } from "@/utils/format";
import { taskStatusMeta } from "@/utils/taskStatus";
import type { SheetPreviewSnapshot } from "../../shared/sheetPreview";
import type {
  ExportMapping,
  ExportPlan,
  ExportRequest,
  ExportResult,
  MatchContext,
  MatchKeyPlan,
  MatchSummary,
  MatchWorkbenchRequest,
  TaskMessageView,
} from "@/types";

type ChatEvent = (
  | { type: "text-delta"; text: string }
  | { type: "tool-call"; toolCallId: string; toolName: string; input: unknown }
  | { type: "tool-result"; toolCallId: string; toolName: string; output: unknown }
  | { type: "done" }
  | { type: "error"; message: string }
) & { sessionId?: string };

type ChatItem =
  | { id: string; kind: "user"; text: string; files?: string[] }
  | { id: string; kind: "assistant"; text: string }
  | { id: string; kind: "tool"; toolCallId?: string; toolName: string; input: unknown; output?: unknown; running: boolean }
  | { id: string; kind: "error"; text: string };

interface LlmConfigView {
  providerId: string;
  baseURL: string;
  model: string;
  hasApiKey: boolean;
  presets: Array<{ id: string; label: string; baseURL: string; model: string }>;
  configPath: string;
}

const createId = () => crypto.randomUUID();

const TOOL_LABELS: Record<string, string> = {
  get_template_structure: "读取模板结构",
  get_source_columns: "读取源文件结构",
  inspect_export_plan: "生成填入计划",
  inspect_match_keys: "检查匹配键",
  preview_student_match: "预览学生匹配",
};

const toMatchRequest = (raw: unknown): MatchWorkbenchRequest | null => {
  if (!raw || typeof raw !== "object") return null;
  const value = raw as Record<string, unknown>;
  if (typeof value.sourcePath !== "string" || typeof value.templatePath !== "string") return null;
  if (!Array.isArray(value.keys) || value.keys.length === 0) return null;
  return {
    input: {
      sourcePath: value.sourcePath,
      targetPath: value.templatePath,
      sourceSheetIndex: Number(value.sourceSheetIndex ?? 1),
      sourceHeaderStartRow: Number(value.sourceHeaderStartRow),
      sourceHeaderEndRow: Number(value.sourceHeaderEndRow),
      sourceDataStartRow: Number(value.sourceDataStartRow),
      targetSheetIndex: Number(value.templateSheetIndex ?? 1),
      targetHeaderStartRow: Number(value.templateHeaderStartRow),
      targetHeaderEndRow: Number(value.templateHeaderEndRow),
      targetDataStartRow: Number(value.templateDataStartRow),
    },
    keys: value.keys as MatchKeyPlan[],
    mappings: value.mappings as ExportMapping[] | undefined,
  };
};

const readToolPayload = (output: unknown): Record<string, unknown> | null => {
  if (!output || typeof output !== "object") return null;
  const content = (output as { content?: Array<{ type?: string; text?: string }> }).content;
  if (Array.isArray(content)) {
    const text = content.find((part) => part?.type === "text" && typeof part.text === "string")?.text;
    if (text) {
      try {
        return JSON.parse(text) as Record<string, unknown>;
      } catch {
        return null;
      }
    }
  }
  return output as Record<string, unknown>;
};

const fileName = baseName;

interface ToolSummary {
  text: string;
  failed: boolean;
}

const summarizeTool = (toolName: string, output: unknown): ToolSummary => {
  const payload = readToolPayload(output);
  if (!payload) return { text: "", failed: false };
  if (payload.ok === false) {
    return { text: String(payload.error ?? "执行失败"), failed: true };
  }

  switch (toolName) {
    case "get_template_structure": {
      const parts: string[] = [];
      if (payload.templateSheetName) parts.push(`目标表 ${String(payload.templateSheetName)}`);
      const headerRows = payload.headerRows as { start: number; end: number } | null;
      if (headerRows) {
        parts.push(
          headerRows.start === headerRows.end
            ? `表头第 ${headerRows.start} 行`
            : `表头 ${headerRows.start}–${headerRows.end} 行`,
        );
      }
      const preallocated = payload.preallocated as { existingDataRowCount?: number | null } | undefined;
      if (typeof preallocated?.existingDataRowCount === "number") {
        parts.push(`已预留 ${preallocated.existingDataRowCount} 个数据行`);
      }
      const targetColumns = payload.targetColumns as unknown[] | undefined;
      if (targetColumns?.length) parts.push(`${targetColumns.length} 列`);
      if ((payload.profile as { matched?: boolean } | undefined)?.matched) parts.push("已有档案");
      return { text: parts.join(" · "), failed: false };
    }
    case "get_source_columns": {
      const parts: string[] = [];
      if (payload.sourceSheetName) parts.push(String(payload.sourceSheetName));
      if (typeof payload.dataRowCount === "number") parts.push(`${payload.dataRowCount} 行数据`);
      const columns = payload.columns as unknown[] | undefined;
      if (columns?.length) parts.push(`${columns.length} 列`);
      return { text: parts.join(" · "), failed: false };
    }
    case "inspect_export_plan": {
      const plan = payload.plan as {
        writeStartRow?: number;
        writeEndRow?: number;
        mappedColumnCount?: number;
      } | undefined;
      if (payload.canExport) {
        return {
          text: [
            "计划可用",
            plan?.writeStartRow != null ? `写入第 ${plan.writeStartRow}–${plan.writeEndRow} 行` : "",
            plan?.mappedColumnCount != null ? `${plan.mappedColumnCount} 列` : "",
          ].filter(Boolean).join(" · "),
          failed: false,
        };
      }
      const issues = payload.issues as unknown[] | undefined;
      return {
        text: `计划被阻断${issues?.length ? ` · ${issues.length} 项待处理` : ""}`,
        failed: false,
      };
    }
    case "inspect_match_keys": {
      const keys = payload.keys as unknown[] | undefined;
      const parts: string[] = [];
      if (keys?.length) parts.push(`${keys.length} 组匹配键`);
      if (typeof payload.sourceRowCount === "number") {
        parts.push(`源 ${payload.sourceRowCount} 行 / 目标 ${payload.targetRowCount ?? 0} 行`);
      }
      return { text: parts.join(" · "), failed: false };
    }
    case "preview_student_match": {
      const summary = payload.summary as MatchSummary | undefined;
      if (!summary) return { text: "", failed: false };
      const handled = summary.matchedCount + summary.ambiguousCount + summary.conflictCount + summary.missingCount;
      if (handled === 0) return { text: "没有可匹配的学生", failed: false };
      const parts = [`对应 ${summary.matchedCount} 条`];
      if (summary.ambiguousCount) parts.push(`歧义 ${summary.ambiguousCount}`);
      if (summary.conflictCount) parts.push(`冲突 ${summary.conflictCount}`);
      if (summary.missingCount) parts.push(`未匹配 ${summary.missingCount}`);
      return { text: parts.join(" · "), failed: false };
    }
    case "propose_match_cell_edits": {
      return { text: `已标记 ${Number(payload.markedRows ?? 0)} 处修改`, failed: false };
    }
    default:
      return { text: "", failed: false };
  }
};

const parseStoredJson = (value: string | null): unknown => {
  if (!value) return undefined;
  try {
    return JSON.parse(value) as unknown;
  } catch {
    return value;
  }
};

const toHistoryItems = (messages: TaskMessageView[]): ChatItem[] => (
  messages.map((message) => {
    if (message.role === "user") {
      const files = parseStoredJson(message.filesJson);
      return {
        id: message.id,
        kind: "user",
        text: message.content,
        files: Array.isArray(files) ? files.filter((file): file is string => typeof file === "string") : undefined,
      };
    }
    if (message.role === "assistant") {
      return { id: message.id, kind: "assistant", text: message.content };
    }
    if (message.role === "tool") {
      return {
        id: message.id,
        kind: "tool",
        toolName: message.toolName ?? "",
        input: parseStoredJson(message.toolInputJson),
        output: parseStoredJson(message.toolOutputJson),
        running: message.status === "running",
      };
    }
    return { id: message.id, kind: "error", text: message.content };
  })
);

interface FilePickerProps {
  label: string;
  path: string | null;
  loading: boolean;
  onPick: () => void;
  onClear: () => void;
}

const FilePicker = ({ label, path, loading, onPick, onClear }: FilePickerProps) => (
  <div className="flex items-center gap-1.5 rounded-full border border-gray-200 bg-white px-2.5 py-1 text-xs">
    <FileSpreadsheet className="h-3.5 w-3.5 text-success" />
    <span className="font-medium text-gray-700">{label}</span>
    <span
      className={`max-w-[200px] truncate ${path ? "text-gray-600" : "text-gray-400"}`}
      title={path ?? undefined}
    >
      {loading ? "读取中…" : path ? fileName(path) : "未选择"}
    </span>
    <button
      type="button"
      onClick={onPick}
      disabled={loading}
      className="rounded px-1 font-medium text-action hover:bg-action-muted disabled:text-gray-300"
    >
      {path ? "更换" : "选择"}
    </button>
    {path && (
      <button
        type="button"
        onClick={onClear}
        aria-label={`清除${label}`}
        className="text-gray-400 hover:text-gray-600"
      >
        <X className="h-3 w-3" />
      </button>
    )}
  </div>
);

const QUICK_PROMPTS = [
  {
    label: "开始智能填表",
    prompt: "请按表头含义把源表学生数据填入模板表，检查格式并生成填入计划。",
    primary: true,
  },
  {
    label: "核对并更新已有学生",
    prompt: "目标表已有部分学生，请先匹配核对两张表的学生差异。",
    primary: false,
  },
  {
    label: "只补空白格，不改已有数据",
    prompt: "请把源表数据补全到模板表的空白单元格，保留目标表已有内容不动。",
    primary: false,
  },
] as const;

const extractDroppedExcelPath = (file: File | undefined): string | null => {
  if (!file) return null;
  const resolved = (window.electronAPI?.Get_File_Path?.(file) as string | undefined)
    || (file as File & { path?: string }).path
    || "";
  const trimmed = resolved.trim();
  if (!trimmed || !/\.(xls|xlsx)$/i.test(trimmed)) return null;
  return trimmed;
};

interface ChatPanelProps {
  initialTaskId?: string | null;
  refreshKey?: number;
  headerLeading?: ReactNode;
  onTaskReady?: (taskId: string) => void;
  onTaskCleared?: () => void;
  onTaskChanged?: () => void;
  onOpenMatch?: (request: MatchWorkbenchRequest, taskId: string | null) => void;
}

export function ChatPanel({
  initialTaskId = null,
  refreshKey = 0,
  headerLeading,
  onTaskReady,
  onTaskCleared,
  onTaskChanged,
  onOpenMatch,
}: ChatPanelProps = {}) {
  const [showSettings, setShowSettings] = useState(false);
  const [items, setItems] = useState<ChatItem[]>([]);
  const [input, setInput] = useState("");
  const [busy, setBusy] = useState(false);
  const [config, setConfig] = useState<LlmConfigView | null>(null);
  const [draft, setDraft] = useState({ providerId: "deepseek", baseURL: "", model: "", apiKey: "" });
  const [sourceFile, setSourceFile] = useState<string | null>(null);
  const [templateFile, setTemplateFile] = useState<string | null>(null);
  const [picking, setPicking] = useState<"source" | "template" | null>(null);

  const [plan, setPlan] = useState<ExportPlan | null>(null);
  const [exportRequest, setExportRequest] = useState<ExportRequest | null>(null);
  const [planOpen, setPlanOpen] = useState(false);
  const [planRestored, setPlanRestored] = useState(false);
  const [authorizingOverwrite, setAuthorizingOverwrite] = useState(false);
  const [exporting, setExporting] = useState(false);
  const [lastExportedPath, setLastExportedPath] = useState<string | null>(null);
  const [dragSlot, setDragSlot] = useState<"source" | "template" | null>(null);
  const [taskStatus, setTaskStatus] = useState<string | null>(null);

  const [matchRequest, setMatchRequest] = useState<MatchWorkbenchRequest | null>(null);
  const [matchSummary, setMatchSummary] = useState<MatchSummary | null>(null);

  const [currentTaskId, setCurrentTaskId] = useState<string | null>(initialTaskId);
  const [previewOpen, setPreviewOpen] = useState(false);
  const [previewLoading, setPreviewLoading] = useState(false);
  const [previewError, setPreviewError] = useState<string | undefined>();
  const [previewMessage, setPreviewMessage] = useState<string | undefined>();
  const [previewSnapshot, setPreviewSnapshot] = useState<SheetPreviewSnapshot | null>(null);

  const sessionId = useRef(createId());
  const taskIdRef = useRef<string | null>(null);
  const streamIdRef = useRef<string | null>(null);
  const initialTaskAtMount = useRef<string | null>(initialTaskId);
  const scrollRef = useRef<HTMLElement>(null);
  const stickToBottomRef = useRef(true);
  const [resetOpen, setResetOpen] = useState(false);

  useEffect(() => {
    const element = scrollRef.current;
    if (element && stickToBottomRef.current) element.scrollTop = element.scrollHeight;
  }, [items, busy]);

  const loadConfig = useCallback(async () => {
    const api = window.electronAPI;
    if (!api?.Chat_Config) return;
    try {
      const result = (await api.Chat_Config()) as LlmConfigView;
      setConfig(result);
      setDraft({
        providerId: result.providerId,
        baseURL: result.baseURL,
        model: result.model,
        apiKey: "",
      });
    } catch {
    }
  }, []);

  useEffect(() => {
    void loadConfig();
  }, [loadConfig]);

  const refreshTaskStatus = useCallback(async () => {
    const taskId = taskIdRef.current;
    if (!taskId) return;
    const task = (await window.electronAPI?.Task_Get?.({ taskId })) as { status?: string } | undefined;
    if (task?.status) setTaskStatus(task.status);
    onTaskChanged?.();
  }, [onTaskChanged]);

  const loadTaskInfo = useCallback(async (taskId: string) => {
    const task = (await window.electronAPI?.Task_Get?.({ taskId })) as {
      status?: string;
      sourcePath?: string;
      targetPath?: string;
    } | undefined;
    if (!task) return;
    if (task.status) setTaskStatus(task.status);
    if (task.sourcePath) setSourceFile(task.sourcePath);
    if (task.targetPath) setTemplateFile(task.targetPath);
  }, []);

  useEffect(() => {
    if (!initialTaskId) return;
    taskIdRef.current = initialTaskId;
    setCurrentTaskId(initialTaskId);
    void loadTaskInfo(initialTaskId);

    const mountedTaskId = initialTaskAtMount.current;
    if (mountedTaskId !== initialTaskId) return;

    let cancelled = false;
    const loadHistory = async () => {
      try {
        const messages = (
          await window.electronAPI?.Task_ListMessages?.({ taskId: initialTaskId })
        ) as TaskMessageView[] | undefined;
        if (cancelled || !Array.isArray(messages) || messages.length === 0) return;
        setItems((prev) => (prev.length > 0 ? prev : toHistoryItems(messages)));

        let latestPreviewAt = "";
        for (const message of messages) {
          if (message.role !== "tool" || !message.toolName) continue;
          const output = parseStoredJson(message.toolOutputJson);
          if (message.toolName === "inspect_export_plan") {
            const payload = readToolPayload(output);
            const nextPlan = payload?.plan as ExportPlan | undefined;
            const nextRequest = payload?.exportRequest as ExportRequest | undefined;
            if (payload?.ok && nextPlan) {
              setPlan(nextPlan);
              setExportRequest(nextRequest?.planToken ? nextRequest : null);
              setPlanRestored(true);
            }
          } else if (message.toolName === "preview_student_match") {
            const request = toMatchRequest(parseStoredJson(message.toolInputJson));
            const payload = readToolPayload(output);
            if (request) setMatchRequest(request);
            if (payload?.ok && payload.summary) setMatchSummary(payload.summary as MatchSummary);
            if (message.createdAt && message.createdAt > latestPreviewAt) {
              latestPreviewAt = message.createdAt;
            }
          }
        }

        const context = (await window.electronAPI?.Task_GetMatchContext?.({
          taskId: initialTaskId,
        })) as MatchContext | null | undefined;
        if (cancelled || !context?.summary || !context.input) return;
        const savedTime = Date.parse(context.savedAt ?? "");
        const previewTime = Date.parse(latestPreviewAt);
        if (
          !Number.isFinite(savedTime)
          || !Number.isFinite(previewTime)
          || savedTime >= previewTime
        ) {
          setMatchSummary(context.summary);
          if (context.keys?.length) {
            setMatchRequest({
              input: context.input,
              keys: context.keys,
              mappings: context.mappings,
            });
          }
        }
      } catch (historyError) {
        if (!cancelled) {
          showToast(
            "error",
            `读取历史记录失败：${historyError instanceof Error ? historyError.message : String(historyError)}`,
          );
        }
      }
    };
    void loadHistory();
    return () => {
      cancelled = true;
    };
  }, [initialTaskId, loadTaskInfo]);

  useEffect(() => {
    if (refreshKey === 0) return;
    const taskId = taskIdRef.current;
    if (!taskId) return;
    let cancelled = false;
    const syncTaskState = async () => {
      try {
        const [task, context] = await Promise.all([
          window.electronAPI?.Task_Get?.({ taskId }),
          window.electronAPI?.Task_GetMatchContext?.({ taskId }),
        ]);
        if (cancelled) return;
        const status = (task as { status?: string } | undefined)?.status;
        if (status) setTaskStatus(status);
        const matchContext = context as MatchContext | null | undefined;
        if (matchContext?.summary) {
          setMatchSummary(matchContext.summary);
        }
      } catch {
      }
    };
    void syncTaskState();
    return () => {
      cancelled = true;
    };
  }, [refreshKey]);

  const handleEvent = useCallback((event: ChatEvent) => {
    if (event.sessionId && event.sessionId !== sessionId.current) return;
    switch (event.type) {
      case "text-delta": {
        const id = streamIdRef.current ?? createId();
        streamIdRef.current = id;
        setItems((prev) => {
          const exists = prev.some((item) => item.id === id);
          if (exists) {
            return prev.map((item) =>
              item.id === id && item.kind === "assistant" ? { ...item, text: item.text + event.text } : item,
            );
          }
          return [...prev, { id, kind: "assistant", text: event.text }];
        });
        break;
      }
      case "tool-call": {
        streamIdRef.current = null;
        if (event.toolName === "preview_student_match") {
          const request = toMatchRequest(event.input);
          if (request) setMatchRequest(request);
        }
        setItems((prev) => [
          ...prev,
          {
            id: createId(),
            kind: "tool",
            toolCallId: event.toolCallId,
            toolName: event.toolName,
            input: event.input,
            running: true,
          },
        ]);
        break;
      }
      case "tool-result": {
        setItems((prev) => {
          const byId = event.toolCallId
            ? prev.findLastIndex((item) => item.kind === "tool" && item.toolCallId === event.toolCallId)
            : -1;
          const index = byId >= 0
            ? byId
            : prev.findLastIndex(
              (item) => item.kind === "tool" && item.toolName === event.toolName && item.running,
            );
          if (index < 0) return prev;
          return prev.map((item, i) => (i === index ? { ...item, output: event.output, running: false } : item));
        });

        if (event.toolName === "inspect_export_plan") {
          const payload = readToolPayload(event.output);
          const nextPlan = payload?.plan as ExportPlan | undefined;
          const nextRequest = payload?.exportRequest as ExportRequest | undefined;
          if (payload?.ok && nextPlan) {
            setPlan(nextPlan);
            setExportRequest(nextRequest?.planToken ? nextRequest : null);
            setPlanRestored(false);
            setPlanOpen(nextPlan.canExport);
          }
        }

        if (event.toolName === "preview_student_match") {
          const payload = readToolPayload(event.output);
          if (payload?.ok && payload.summary) {
            setMatchSummary(payload.summary as MatchSummary);
          }
        }
        break;
      }
      case "error": {
        setItems((prev) => [...prev, { id: createId(), kind: "error", text: event.message }]);
        setBusy(false);
        break;
      }
      case "done": {
        setBusy(false);
        void refreshTaskStatus();
        break;
      }
      default:
        break;
    }
  }, [refreshTaskStatus]);

  useEffect(() => {
    const api = window.electronAPI;
    if (!api?.Chat_OnEvent) return;
    const unsubscribe = api.Chat_OnEvent((payload: unknown) => handleEvent(payload as ChatEvent)) as () => void;
    return () => {
      unsubscribe?.();
    };
  }, [handleEvent]);

  const pickSourceFile = async () => {
    if (picking) return;
    setPicking("source");
    try {
      const result = (await window.electronAPI?.Excel_Original_Select?.()) as
        | { SelectStatus?: number; FilePath?: string; Message?: string }
        | undefined;
      if (result?.SelectStatus === 1 && result.FilePath) {
        setSourceFile(result.FilePath);
      } else if (result?.Message) {
        showToast("error", result.Message);
      }
    } catch (error) {
      showToast("error", `选择源文件失败：${error instanceof Error ? error.message : String(error)}`);
    } finally {
      setPicking(null);
    }
  };

  const pickTemplateFile = async () => {
    if (picking) return;
    setPicking("template");
    try {
      const result = (await window.electronAPI?.Excel_Template_Load?.()) as
        | { LoadStatus?: number; FilePath?: string; Message?: string }
        | undefined;
      if (result?.LoadStatus === 1 && result.FilePath) {
        setTemplateFile(result.FilePath);
      } else if (result?.Message) {
        showToast("error", result.Message);
      }
    } catch (error) {
      showToast("error", `选择模板失败：${error instanceof Error ? error.message : String(error)}`);
    } finally {
      setPicking(null);
    }
  };

  const sendText = async (text: string, appendUser = true) => {
    if (!text || busy) return;
    if (config && !config.hasApiKey) {
      showToast("error", "还没有配置模型 API Key，请先在「模型设置」里填写");
      setShowSettings(true);
      return;
    }
    const files = [sourceFile, templateFile].filter((value): value is string => Boolean(value));
    const fileContext = files.length > 0
      ? `【当前文件】\n源文件：${sourceFile ?? "未选择"}\n模板文件：${templateFile ?? "未选择"}\n\n`
      : "";
    if (appendUser) {
      setItems((prev) => [...prev, { id: createId(), kind: "user", text, files }]);
    }
    setBusy(true);
    setShowSettings(false);
    streamIdRef.current = null;
    stickToBottomRef.current = true;
    try {
      const sendApi = window.electronAPI?.Chat_Send;
      if (!sendApi) {
        showToast("error", "对话接口不可用，请重启应用后重试");
        setBusy(false);
        return;
      }
      const result = (await sendApi({
        sessionId: sessionId.current,
        text: `${fileContext}${text}`,
        displayText: text,
        files,
        taskId: taskIdRef.current ?? undefined,
        sourcePath: sourceFile ?? undefined,
        targetPath: templateFile ?? undefined,
      })) as { Status?: number; taskId?: string } | undefined;
      if (result?.Status !== 1) {
        showToast("error", "发送失败，请重试");
        setBusy(false);
        return;
      }
      if (result?.taskId) {
        if (taskIdRef.current && result.taskId !== taskIdRef.current) {
          setPlan(null);
          setExportRequest(null);
          setPlanRestored(false);
          setMatchRequest(null);
          setMatchSummary(null);
        }
        taskIdRef.current = result.taskId;
        setCurrentTaskId(result.taskId);
        onTaskReady?.(result.taskId);
        void refreshTaskStatus();
      }
    } catch (error) {
      showToast("error", `发送失败：${error instanceof Error ? error.message : String(error)}`);
      setBusy(false);
    }
  };

  const handleSend = async () => {
    const text = input.trim();
    if (!text || busy) return;
    setInput("");
    await sendText(text);
  };

  const handleStop = async () => {
    try {
      const result = (await window.electronAPI?.Chat_Cancel?.({
        sessionId: sessionId.current,
      })) as { ok?: boolean } | undefined;
      if (result?.ok === false) {
        setBusy(false);
      }
    } catch {
      setBusy(false);
    }
  };

  const handleRetry = async (errorId: string) => {
    const lastUser = [...items].reverse().find((item) => item.kind === "user");
    if (!lastUser || lastUser.kind !== "user" || busy) return;
    setItems((prev) => prev.filter((item) => item.id !== errorId));
    await sendText(lastUser.text, false);
  };

  const copyToolDetail = async (item: ChatItem & { kind: "tool" }) => {
    try {
      await navigator.clipboard.writeText(JSON.stringify({ input: item.input, output: item.output }, null, 2));
      showToast("success", "已复制工具详情");
    } catch {
      showToast("error", "复制失败，请手动选择文本");
    }
  };

  const handlePlanOpenChange = (open: boolean) => {
    setPlanOpen(open);
  };

  const handlePlanExport = async () => {
    if (exporting) return;
    if (!exportRequest) {
      showToast("error", "还没有可导出的计划，请先让 AI 生成计划");
      return;
    }
    setExporting(true);
    setBusy(true);
    try {
      const result = (await window.electronAPI?.Excel_Export?.({
        ...exportRequest,
        taskId: taskIdRef.current ?? undefined,
      })) as ExportResult | undefined;
      if (result?.canceled) return;
      if (result?.ok) {
        setPlanOpen(false);
        setPlanRestored(false);
        setTaskStatus("EXPORTED");
        setLastExportedPath(result.outputPath ?? null);
        const summary = result.summary ?? "导出完成";
        showToast("success", result.outputPath ? `${summary}：${result.outputPath}` : summary);
      } else {
        showToast("error", result?.error ?? "导出失败");
      }
      void refreshTaskStatus();
    } catch (error) {
      showToast("error", `导出失败：${error instanceof Error ? error.message : String(error)}`);
    } finally {
      setExporting(false);
      setBusy(false);
    }
  };

  const handleAuthorizeOverwrite = async () => {
    if (!exportRequest) {
      showToast("error", "还没有可导出的计划，请先让 AI 生成计划");
      return;
    }
    setAuthorizingOverwrite(true);
    try {
      const result = (await window.electronAPI?.Excel_AuthorizeOverwrite?.({
        ...exportRequest,
        taskId: taskIdRef.current ?? undefined,
      })) as { ok?: boolean; error?: string; plan?: ExportPlan; exportRequest?: ExportRequest } | undefined;
      if (!result?.ok || !result.plan || !result.exportRequest) {
        showToast("error", result?.error ?? "授权覆盖失败");
        return;
      }
      setPlan(result.plan);
      setExportRequest(result.exportRequest);
      setPlanRestored(false);
      showToast("success", `已授权覆盖 ${result.plan.occupiedMappedCells.length} 个单元格`);
    } catch (error) {
      showToast("error", `授权覆盖失败：${error instanceof Error ? error.message : String(error)}`);
    } finally {
      setAuthorizingOverwrite(false);
    }
  };

  const handleSaveConfig = async () => {
    try {
      const result = (await window.electronAPI?.Chat_SaveConfig?.({
        providerId: draft.providerId,
        baseURL: draft.baseURL,
        model: draft.model,
        apiKey: draft.apiKey,
      })) as LlmConfigView;
      setConfig(result);
      setDraft((prev) => ({ ...prev, apiKey: "" }));
      setShowSettings(false);
      showToast("success", "模型配置已保存");
    } catch (error) {
      showToast("error", `保存失败：${error instanceof Error ? error.message : String(error)}`);
    }
  };

  const handleProviderChange = (providerId: string) => {
    const preset = config?.presets.find((item) => item.id === providerId);
    setDraft((prev) => ({
      ...prev,
      providerId,
      baseURL: preset?.baseURL ?? prev.baseURL,
      model: preset?.model ?? prev.model,
    }));
  };

  const handleReset = async () => {
    await window.electronAPI?.Chat_Reset?.({ sessionId: sessionId.current });
    sessionId.current = createId();
    taskIdRef.current = null;
    streamIdRef.current = null;
    setCurrentTaskId(null);
    setPreviewOpen(false);
    setPreviewSnapshot(null);
    setPlan(null);
    setExportRequest(null);
    setPlanOpen(false);
    setPlanRestored(false);
    setLastExportedPath(null);
    setTaskStatus(null);
    setMatchRequest(null);
    setMatchSummary(null);
    setItems([]);
    setBusy(false);
    onTaskCleared?.();
  };

  const handlePreviewResult = useCallback(async () => {
    const taskId = taskIdRef.current;
    if (!taskId) {
      showToast("info", "还没有可预览的任务");
      return;
    }
    setPreviewOpen(true);
    setPreviewLoading(true);
    setPreviewError(undefined);
    setPreviewMessage(undefined);
    try {
      const result = (await window.electronAPI?.Student_PreviewWorkingCopy?.({ taskId })) as
        | {
          ok?: boolean;
          error?: string;
          snapshot?: SheetPreviewSnapshot;
          message?: string;
        }
        | undefined;
      if (!result?.ok) {
        setPreviewSnapshot(null);
        setPreviewError(result?.error ?? "预览失败");
        return;
      }
      setPreviewSnapshot(result.snapshot ?? null);
      setPreviewMessage(result.message);
    } catch (error) {
      setPreviewSnapshot(null);
      setPreviewError(error instanceof Error ? error.message : String(error));
    } finally {
      setPreviewLoading(false);
    }
  }, []);

  const handleOpenExported = async (reveal: boolean) => {
    if (!lastExportedPath) return;
    try {
      const result = (await window.electronAPI?.Task_OpenOutput?.({
        filePath: lastExportedPath,
        reveal,
      })) as { ok?: boolean; error?: string } | undefined;
      if (!result?.ok) {
        showToast("error", result?.error ?? "无法打开文件");
      }
    } catch (openError) {
      showToast("error", openError instanceof Error ? openError.message : String(openError));
    }
  };

  const handleSwapFiles = () => {
    setSourceFile(templateFile);
    setTemplateFile(sourceFile);
  };

  const handleDropFile = (slot: "source" | "template", event: React.DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    setDragSlot(null);
    const filePath = extractDroppedExcelPath(event.dataTransfer?.files?.[0]);
    if (!filePath) {
      showToast("error", "请拖入 .xls 或 .xlsx 格式的 Excel 表格");
      return;
    }
    if (slot === "source") {
      setSourceFile(filePath);
    } else {
      setTemplateFile(filePath);
    }
  };

  const taskStatusLabel = taskStatusMeta(taskStatus);

  return (
    <div className="flex h-full w-full flex-col bg-gray-50">
      {headerLeading ? (
        <header className="flex shrink-0 flex-wrap items-center justify-between gap-2 border-b border-gray-200 bg-white px-6 py-2.5">
          {headerLeading}
          <div className="flex shrink-0 items-center gap-1.5">
            {config && (
              <span
                className="max-w-[140px] truncate rounded bg-gray-100 px-2 py-0.5 text-xs text-gray-500"
                title={config.model || "未选择模型"}
              >
                {config.model || "未选择模型"}
              </span>
            )}
            {taskStatus && (
              <span className={`whitespace-nowrap rounded px-2 py-0.5 text-xs ${taskStatusLabel.className}`}>
                {taskStatusLabel.label}
              </span>
            )}
            {currentTaskId && (
              <Button
                variant="outline"
                size="xs"
                className="gap-1"
                onClick={() => void handlePreviewResult()}
                aria-label="预览填入结果"
              >
                <Eye className="h-3.5 w-3.5" />
                预览结果
              </Button>
            )}
            <Button
              variant="ghost"
              size="icon-sm"
              onClick={() => {
                setShowSettings((v) => !v);
                if (!config) void loadConfig();
              }}
              aria-label="模型设置"
            >
              <Settings className="h-4 w-4" />
            </Button>
            <Button variant="ghost" size="icon-sm" onClick={() => setResetOpen(true)} aria-label="清空对话">
              <XCircle className="h-4 w-4" />
            </Button>
          </div>
        </header>
      ) : (
        <PageHeader
          leading={(
            <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-action">
              <MessageSquare className="h-4 w-4 text-white" />
            </div>
          )}
          title="智能表格助手"
          description="描述需求，AI 生成填入计划，你确认后导出"
          meta={(
            <>
              {config && (
                <span className="rounded bg-gray-100 px-2 py-0.5 text-xs text-gray-500">
                  {config.model || "未选择模型"}
                </span>
              )}
              {taskStatus && (
                <span className={`rounded px-2 py-0.5 text-xs ${taskStatusLabel.className}`}>
                  {taskStatusLabel.label}
                </span>
              )}
            </>
          )}
          actions={(
            <>
              {currentTaskId && (
                <Button
                  variant="outline"
                  size="sm"
                  className="h-8 gap-1"
                  onClick={() => void handlePreviewResult()}
                  aria-label="预览填入结果"
                >
                  <Eye className="h-4 w-4" />
                  预览结果
                </Button>
              )}
              <Button
                variant="ghost"
                size="sm"
                onClick={() => {
                  setShowSettings((v) => !v);
                  if (!config) void loadConfig();
                }}
                aria-label="模型设置"
              >
                <Settings className="h-4 w-4" />
              </Button>
              <Button variant="ghost" size="sm" onClick={() => setResetOpen(true)} aria-label="清空对话">
                <XCircle className="h-4 w-4" />
              </Button>
            </>
          )}
        />
      )}

      {lastExportedPath && (
        <div className="flex shrink-0 flex-wrap items-center gap-2 border-b border-success/30 bg-success-muted px-6 py-2.5 text-xs text-success">
          <Check className="h-4 w-4 shrink-0" />
          <span className="min-w-0 flex-1 truncate" title={lastExportedPath}>
            已保存新表格：{fileName(lastExportedPath)}
          </span>
          <Button size="xs" variant="outline" onClick={() => void handleOpenExported(false)}>
            <Download className="h-3 w-3" />
            打开文件
          </Button>
          <Button size="xs" variant="ghost" onClick={() => void handleOpenExported(true)}>
            <FolderOpen className="h-3 w-3" />
            打开所在文件夹
          </Button>
          <button
            type="button"
            aria-label="关闭导出提示"
            onClick={() => setLastExportedPath(null)}
            className="rounded p-0.5 text-success/70 hover:bg-success/10 hover:text-success"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {planRestored && plan && (
        <div className="flex shrink-0 flex-wrap items-center gap-2 border-b border-info/30 bg-info-muted px-6 py-2 text-xs text-info">
          <FileSpreadsheet className="h-3.5 w-3.5" />
          <span>已恢复上次生成的填入计划；如果工作副本已改动，导出前会重新校验</span>
          <Button size="xs" className="ml-auto" onClick={() => setPlanOpen(true)}>
            查看计划
          </Button>
        </div>
      )}

      {matchSummary && matchRequest && (
        <div className="flex shrink-0 flex-wrap items-center gap-2 border-b border-warning/30 bg-warning-muted px-6 py-2 text-xs text-warning">
          <Users className="h-3.5 w-3.5" />
          <span>
            {matchSummary.ambiguousCount === 0
              && matchSummary.conflictCount === 0
              && matchSummary.missingCount === 0
              ? `${matchSummary.matchedCount} 条学生全部对应，${matchSummary.autoApplyAllowed ? "可直接应用写入" : "应用前请确认"}`
              : `对应 ${matchSummary.matchedCount} 条、歧义 ${matchSummary.ambiguousCount} 条、冲突 ${matchSummary.conflictCount} 条、未匹配 ${matchSummary.missingCount} 条，${matchSummary.autoApplyAllowed ? "可自动处理" : "需要人工确认"}`}
          </span>
          <Button
            size="xs"
            variant="outline"
            className="ml-auto"
            onClick={() => void handlePreviewResult()}
          >
            <Eye className="mr-1 h-3.5 w-3.5" />
            预览填入结果
          </Button>
          <Button
            size="xs"
            onClick={() => onOpenMatch?.({
              ...matchRequest,
              mappings: matchRequest.mappings?.length
                ? matchRequest.mappings
                : exportRequest?.mappings,
            }, currentTaskId)}
          >
            处理匹配
          </Button>
        </div>
      )}

      {showSettings && (
        <section className="shrink-0 space-y-2 border-b border-gray-200 bg-gray-50 px-6 py-3">
          <div className="mx-auto w-full max-w-3xl space-y-2">
            <div className="flex items-center justify-between">
              <p className="text-xs font-semibold text-gray-600">模型设置</p>
              <button
                type="button"
                onClick={() => setShowSettings(false)}
                aria-label="关闭模型设置"
                className="rounded p-1 text-gray-400 hover:bg-gray-200 hover:text-gray-600"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
            <div className="flex items-center gap-2">
              <label className="w-16 text-xs text-gray-500">服务商</label>
              <select
                value={draft.providerId}
                onChange={(event) => handleProviderChange(event.target.value)}
                className="h-8 flex-1 rounded-md border border-gray-200 bg-white px-2 text-sm"
              >
                {(config?.presets ?? []).map((preset) => (
                  <option key={preset.id} value={preset.id}>{preset.label}</option>
                ))}
              </select>
            </div>
            {draft.providerId === "ollama" ? (
              <p className="pl-18 text-xs text-gray-500">
                本地离线运行模式，无需填写 API Key，请确保本机已启动 Ollama 服务。
              </p>
            ) : (
              <div className="flex items-center gap-2">
                <label className="w-16 text-xs text-gray-500">API Key</label>
                <Input
                  type="password"
                  value={draft.apiKey}
                  onChange={(event) => setDraft((prev) => ({ ...prev, apiKey: event.target.value }))}
                  placeholder={config?.hasApiKey ? "已配置，留空则不修改" : "粘贴从模型平台复制的 API Key"}
                  className="h-8 flex-1 text-sm"
                />
              </div>
            )}
            <details open={draft.providerId === "custom"}>
              <summary className="cursor-pointer text-xs text-gray-400 hover:text-gray-600">
                高级设置（接口地址与模型名称）
              </summary>
              <div className="mt-2 space-y-2">
                <div className="flex items-center gap-2">
                  <label className="w-16 text-xs text-gray-500">接口地址</label>
                  <Input
                    value={draft.baseURL}
                    onChange={(event) => setDraft((prev) => ({ ...prev, baseURL: event.target.value }))}
                    placeholder="https://api.deepseek.com/v1"
                    className="h-8 flex-1 text-sm"
                  />
                </div>
                <div className="flex items-center gap-2">
                  <label className="w-16 text-xs text-gray-500">模型</label>
                  <Input
                    value={draft.model}
                    onChange={(event) => setDraft((prev) => ({ ...prev, model: event.target.value }))}
                    placeholder="deepseek-chat"
                    className="h-8 flex-1 text-sm"
                  />
                </div>
              </div>
            </details>
            <div className="flex items-center justify-between pt-1">
              <span className="truncate text-xs text-gray-400" title={config?.configPath}>
                {config?.hasApiKey ? "已完成配置" : "尚未配置密钥"}
              </span>
              <Button size="sm" onClick={handleSaveConfig}>
                保存配置
              </Button>
            </div>
          </div>
        </section>
      )}

      <main
        ref={scrollRef}
        className="flex-1 overflow-y-auto"
        onScroll={(event) => {
          const element = event.currentTarget;
          stickToBottomRef.current = element.scrollHeight - element.scrollTop - element.clientHeight < 80;
        }}
      >
        <div className="mx-auto flex w-full max-w-3xl flex-col gap-3 px-6 py-6">
          {items.length === 0 && (
            <div className="pt-8">
              <div className="text-center">
                <p className="text-base font-semibold text-gray-800">
                  {initialTaskId ? "该任务还没有对话记录，直接在下方继续输入" : "选择两张 Excel 表格，一键开始智能填表"}
                </p>
                {!initialTaskId && (
                  <p className="mt-1 text-xs text-gray-500">
                    原表只读不改动，系统会为您生成一份保留原格式的新表格
                  </p>
                )}
              </div>

              {!initialTaskId && (
                <div className="mt-6 space-y-4">
                  <div className="grid gap-3 sm:grid-cols-2">
                    <div
                      onDragOver={(event) => {
                        event.preventDefault();
                        setDragSlot("source");
                      }}
                      onDragLeave={() => setDragSlot((prev) => (prev === "source" ? null : prev))}
                      onDrop={(event) => handleDropFile("source", event)}
                      onClick={() => void pickSourceFile()}
                      role="button"
                      tabIndex={0}
                      onKeyDown={(event) => {
                        if (event.key === "Enter" || event.key === " ") {
                          event.preventDefault();
                          void pickSourceFile();
                        }
                      }}
                      className={`cursor-pointer rounded-2xl border-2 border-dashed p-5 text-left transition ${
                        dragSlot === "source"
                          ? "border-action bg-action-muted/40"
                          : sourceFile
                            ? "border-success/40 bg-white"
                            : "border-gray-200 bg-white hover:border-gray-300"
                      }`}
                    >
                      <div className="flex items-center gap-2 text-xs font-semibold text-gray-700">
                        <Upload className="h-4 w-4 text-action" />
                        第一步：已有数据的名单（底表）
                      </div>
                      <p className="mt-2 truncate text-sm font-medium text-gray-900" title={sourceFile ?? undefined}>
                        {sourceFile ? fileName(sourceFile) : "点击选择，或直接把表格拖到这里"}
                      </p>
                      <p className="mt-1 text-xs text-gray-400">
                        {sourceFile ? "已选好，点击可更换文件" : "支持 .xls / .xlsx 格式"}
                      </p>
                    </div>

                    <div
                      onDragOver={(event) => {
                        event.preventDefault();
                        setDragSlot("template");
                      }}
                      onDragLeave={() => setDragSlot((prev) => (prev === "template" ? null : prev))}
                      onDrop={(event) => handleDropFile("template", event)}
                      onClick={() => void pickTemplateFile()}
                      role="button"
                      tabIndex={0}
                      onKeyDown={(event) => {
                        if (event.key === "Enter" || event.key === " ") {
                          event.preventDefault();
                          void pickTemplateFile();
                        }
                      }}
                      className={`cursor-pointer rounded-2xl border-2 border-dashed p-5 text-left transition ${
                        dragSlot === "template"
                          ? "border-action bg-action-muted/40"
                          : templateFile
                            ? "border-success/40 bg-white"
                            : "border-gray-200 bg-white hover:border-gray-300"
                      }`}
                    >
                      <div className="flex items-center gap-2 text-xs font-semibold text-gray-700">
                        <FileSpreadsheet className="h-4 w-4 text-action" />
                        第二步：要交上去的表格（模板）
                      </div>
                      <p className="mt-2 truncate text-sm font-medium text-gray-900" title={templateFile ?? undefined}>
                        {templateFile ? fileName(templateFile) : "点击选择，或直接把表格拖到这里"}
                      </p>
                      <p className="mt-1 text-xs text-gray-400">
                        {templateFile ? "已选好，点击可更换文件" : "空白表或已有部分学生的表均可"}
                      </p>
                    </div>
                  </div>

                  {(sourceFile || templateFile) && (
                    <div className="flex flex-wrap items-center justify-center gap-2">
                      <Button size="xs" variant="ghost" onClick={handleSwapFiles}>
                        <ArrowLeftRight className="h-3.5 w-3.5" />
                        互换两张表
                      </Button>
                    </div>
                  )}

                  {sourceFile && templateFile && (
                    <div className="flex flex-wrap items-center justify-center gap-2 pt-1">
                      {QUICK_PROMPTS.map((item) => (
                        <Button
                          key={item.label}
                          size="sm"
                          variant={item.primary ? "default" : "outline"}
                          disabled={busy}
                          onClick={() => void sendText(item.prompt)}
                        >
                          {item.primary && <Sparkles className="h-3.5 w-3.5" />}
                          {item.label}
                        </Button>
                      ))}
                    </div>
                  )}
                </div>
              )}
            </div>
          )}

          {items.map((item) => {
            if (item.kind === "user") {
              return (
                <div key={item.id} className="ml-12 rounded-2xl bg-gray-900 px-4 py-2.5 text-sm text-white">
                  <p className="whitespace-pre-wrap">{item.text}</p>
                  {item.files && item.files.length > 0 && (
                    <div className="mt-1.5 flex flex-wrap gap-1">
                      {item.files.map((file) => (
                        <span key={file} className="rounded bg-white/10 px-1.5 py-0.5 text-[11px] text-gray-300">
                          {fileName(file)}
                        </span>
                      ))}
                    </div>
                  )}
                </div>
              );
            }
            if (item.kind === "assistant") {
              return (
                <div
                  key={item.id}
                  className="mr-12 whitespace-pre-wrap rounded-2xl border border-gray-200 bg-white px-4 py-2.5 text-sm text-gray-800"
                >
                  {item.text}
                </div>
              );
            }
            if (item.kind === "tool") {
              const summary = item.running ? null : summarizeTool(item.toolName, item.output);
              const failed = summary?.failed ?? false;
              const label = TOOL_LABELS[item.toolName] ?? item.toolName;
              return (
                <div
                  key={item.id}
                  className={`mr-12 rounded-xl border px-3 py-2 ${failed ? "border-danger/30 bg-danger-muted" : "border-gray-200 bg-white"}`}
                >
                  <div className={`flex items-center gap-2 text-xs font-medium ${failed ? "text-danger" : "text-gray-700"}`}>
                    <Wrench className={`h-3.5 w-3.5 ${failed ? "text-danger" : "text-gray-500"}`} />
                    {label}
                    {item.running && <Loader2 className="h-3 w-3 animate-spin text-gray-400" />}
                    {!item.running && (failed
                      ? <XCircle className="h-3 w-3 text-danger" />
                      : <Check className="h-3 w-3 text-success" />)}
                    {!item.running && (
                      <button
                        type="button"
                        aria-label={`复制${label}详情`}
                        title="复制参数与结果"
                        onClick={() => void copyToolDetail(item)}
                        className="ml-auto rounded p-0.5 text-gray-400 hover:bg-gray-100 hover:text-gray-600"
                      >
                        <Copy className="h-3 w-3" />
                      </button>
                    )}
                  </div>
                  {item.running && <p className="mt-1 text-xs text-gray-400">执行中…</p>}
                  {!item.running && summary?.text && (
                    <p className={`mt-1 text-xs ${failed ? "text-danger" : "text-gray-600"}`}>{summary.text}</p>
                  )}
                  <div className="mt-1 flex flex-wrap items-center gap-x-3">
                    <details>
                      <summary className="cursor-pointer list-none text-xs text-gray-400 hover:text-gray-600 [&::-webkit-details-marker]:hidden">
                        查看技术详情
                      </summary>
                      <div className="mt-1 space-y-1">
                        <pre className="max-h-36 overflow-auto whitespace-pre-wrap break-all rounded bg-gray-50 p-2 text-xs text-gray-500">
                          {JSON.stringify(item.input, null, 2)}
                        </pre>
                        {!item.running && item.output !== undefined && (
                          <pre className="max-h-36 overflow-auto whitespace-pre-wrap break-all rounded bg-gray-50 p-2 text-xs text-gray-500">
                            {JSON.stringify(item.output, null, 2)}
                          </pre>
                        )}
                      </div>
                    </details>
                  </div>
                </div>
              );
            }
            return (
              <div key={item.id} className="mr-12 rounded-xl border border-danger/30 bg-danger-muted px-3 py-2 text-xs text-danger">
                <div className="flex items-start gap-2">
                  <span className="min-w-0 flex-1 whitespace-pre-wrap">{item.text}</span>
                  <Button
                    size="xs"
                    variant="outline"
                    className="shrink-0"
                    disabled={busy}
                    onClick={() => void handleRetry(item.id)}
                  >
                    <RefreshCw className="h-3 w-3" />
                    重试
                  </Button>
                </div>
              </div>
            );
          })}
        </div>
      </main>

      <footer className="shrink-0 border-t border-gray-200 bg-white px-6 py-4">
        <div className="mx-auto w-full max-w-3xl">
          {(items.length > 0 || Boolean(initialTaskId)) && (
            <div className="mb-2 flex flex-wrap items-center gap-2">
              <FilePicker
                label="底表"
                path={sourceFile}
                loading={picking === "source"}
                onPick={() => void pickSourceFile()}
                onClear={() => setSourceFile(null)}
              />
              <FilePicker
                label="模板"
                path={templateFile}
                loading={picking === "template"}
                onPick={() => void pickTemplateFile()}
                onClear={() => setTemplateFile(null)}
              />
            </div>
          )}
          <div className="flex items-end gap-2">
            <textarea
              value={input}
              onChange={(event) => setInput(event.target.value)}
              onKeyDown={(event) => {
                if (event.key === "Enter" && !event.shiftKey && !event.nativeEvent.isComposing) {
                  event.preventDefault();
                  void handleSend();
                }
              }}
              rows={2}
              placeholder="描述要做的事，Enter 发送，Shift+Enter 换行"
              className="flex-1 resize-none rounded-xl border border-gray-200 px-3 py-2 text-sm focus:outline-none focus:ring-1 focus:ring-gray-300"
            />
            {busy ? (
              <Button size="sm" variant="outline" onClick={() => void handleStop()} aria-label="停止生成">
                <Square className="h-3.5 w-3.5" />
                停止
              </Button>
            ) : (
              <Button size="sm" disabled={input.trim() === ""} onClick={() => void handleSend()} aria-label="发送">
                <Send className="h-4 w-4" />
              </Button>
            )}
          </div>
        </div>
      </footer>

      <ConfirmDialog
        open={resetOpen}
        title="清空当前对话？"
        description="对话记录、生成的计划和匹配摘要都会被清除，已选文件会保留。"
        confirmText="清空"
        destructive
        onConfirm={() => {
          setResetOpen(false);
          void handleReset();
        }}
        onClose={() => setResetOpen(false)}
      />

      <ExportPlanDialog
        open={planOpen}
        plan={plan}
        confirmable={Boolean(exportRequest)}
        authorizing={authorizingOverwrite}
        exporting={exporting}
        onOpenChange={handlePlanOpenChange}
        onExport={() => void handlePlanExport()}
        onAuthorizeOverwrite={() => void handleAuthorizeOverwrite()}
      />

      <SheetPreviewDialog
        open={previewOpen}
        loading={previewLoading}
        error={previewError}
        message={previewMessage}
        snapshot={previewSnapshot}
        onOpenChange={setPreviewOpen}
      />
    </div>
  );
}
