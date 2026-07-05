import React, { useMemo, useState } from "react";
import { useSortable } from "@dnd-kit/sortable";
import { useDroppable } from "@dnd-kit/core";
import { Settings, Trash2, GripVertical, Wand2, Scissors, Type, Eye, ChevronDown, Check } from "lucide-react";
import * as Popover from "@radix-ui/react-popover";
import type { MappingNode, TransformStep, TransformType } from "@/types";
import type {
  CropTransformStep,
  DateFormatTransformStep,
  IdMaskTransformStep,
  ReplaceTransformStep,
  ScoreGradeTransformStep,
  SharedTransformRule,
  TextTransformStep,
} from "shared/transform";
import { CROP_SHORTCUTS, TEACHER_PRESETS } from "@/constants";
import { applyTransformPipeline } from "@/utils/transformPreview";

// 不依赖组件状态，提取到外部避免每次渲染创建新函数
const createDefaultStep = (type: TransformType): TransformStep => {
  switch (type) {
    case "TRIM":
    case "UPPER":
    case "LOWER":
      return { type, params: {} };
    case "CROP":
      return { type, params: { start: 0 } };
    case "REPLACE":
      return { type, params: { from: "", to: "" } };
    case "PREFIX":
    case "SUFFIX":
      return { type, params: { text: "" } };
    case "DATE_FORMAT":
      return { type, params: { toFormat: "YYYY-MM-DD" } };
    case "SCORE_GRADE":
      return {
        type,
        params: {
          rules: [
            { min: 90, grade: "A" },
            { min: 80, grade: "B" },
            { min: 60, grade: "C" },
            { min: 0, grade: "D" },
          ],
        },
      };
    case "ID_MASK":
      return { type, params: { keepStart: 6, keepEnd: 4 } };
  }
};

const DATE_FORMAT_OPTIONS = [
  { label: "2024-03-05", value: "YYYY-MM-DD" },
  { label: "2024/03/05", value: "YYYY/MM/DD" },
  { label: "2024年03月05日", value: "YYYY年MM月DD日" },
  { label: "20240305", value: "YYYYMMDD" },
  { label: "03/05", value: "MM/DD" },
  { label: "14:30:45", value: "HH:mm:ss" },
] as const;

const ADVANCED_TRANSFORMS: { type: TransformType; label: string; hint: string }[] = [
  { type: "REPLACE", label: "替换", hint: "文本替换" },
  { type: "DATE_FORMAT", label: "日期", hint: "格式转换" },
  { type: "SCORE_GRADE", label: "分级", hint: "成绩映射" },
  { type: "ID_MASK", label: "脱敏", hint: "证件遮罩" },
];

interface SortableItemProps {
  node: MappingNode;
  sampleValue?: string; // 来自源数据的第一行样本
  onRemove: (id: string) => void;
  onUpdate: (id: string, steps: TransformStep[], forceText?: boolean) => void;
  canNest: boolean;
}

export const SortableItem = ({ node, sampleValue = "样例数据", onRemove, onUpdate, canNest }: SortableItemProps) => {
  const { 
    attributes, 
    listeners, 
    setNodeRef, 
    transform, 
    transition, 
    isDragging 
  } = useSortable({ 
    id: node.id, 
    data: { node } 
  });

  const { setNodeRef: setDroppableRef, isOver } = useDroppable({
    id: `mapping-${node.id}`,
    disabled: !canNest,
  });

  const style: React.CSSProperties = {
    transform: transform ? `translate3d(${transform.x}px, ${transform.y}px, 0)` : undefined,
    transition,
    zIndex: isDragging ? 100 : undefined,
    opacity: isDragging ? 0.5 : 1,
  };

  const steps: TransformStep[] = useMemo(() => node.steps || [], [node.steps]);
  const forceText = node.forceText || false;
  const [showPresets, setShowPresets] = useState(false);
  const [showAdvanced, setShowAdvanced] = useState(false);

  // -------------------------
  // 辅助函数：提取平铺的配置
  // steps 通常只有 0-5 个元素，直接计算比 useMemo 更快
  // -------------------------
  const prefixStep = steps.find((step): step is TextTransformStep => step.type === "PREFIX");
  const suffixStep = steps.find((step): step is TextTransformStep => step.type === "SUFFIX");
  const cropStep = steps.find((step): step is CropTransformStep => step.type === "CROP");
  const replaceStep = steps.find((step): step is ReplaceTransformStep => step.type === "REPLACE");
  const dateFormatStep = steps.find((step): step is DateFormatTransformStep => step.type === "DATE_FORMAT");
  const scoreGradeStep = steps.find((step): step is ScoreGradeTransformStep => step.type === "SCORE_GRADE");
  const idMaskStep = steps.find((step): step is IdMaskTransformStep => step.type === "ID_MASK");
  const prefix = prefixStep?.params.text || "";
  const suffix = suffixStep?.params.text || "";
  const cropStart = cropStep?.params.start ?? null;
  const cropLength = cropStep?.params.length ?? null;
  const replaceFrom = replaceStep?.params.from || "";
  const replaceTo = replaceStep?.params.to || "";
  const dateFormat = dateFormatStep?.params.toFormat || "YYYY-MM-DD";
  const scoreRules = scoreGradeStep?.params.rules || [];
  const keepStart = idMaskStep?.params.keepStart ?? 6;
  const keepEnd = idMaskStep?.params.keepEnd ?? 4;
  const isTrim = steps.some(s => s.type === 'TRIM');
  const isUpper = steps.some(s => s.type === 'UPPER');
  const isLower = steps.some(s => s.type === 'LOWER');

  // -------------------------
  // 本地预览引擎 (支持所有转换类型)
  // -------------------------
  const transformedPreview = useMemo(() => {
    const val = sampleValue || "样例数据";
    return applyTransformPipeline(val, steps);
  }, [sampleValue, steps]);

  // -------------------------
  // 统一更新逻辑
  // -------------------------
  const updateConfig = (updates: { steps?: TransformStep[], forceText?: boolean }) => {
    onUpdate(node.id, updates.steps ?? steps, updates.forceText ?? forceText);
  };

  const upsertStep = (nextStep: TransformStep) => {
    const existingIdx = steps.findIndex(step => step.type === nextStep.type);
    if (existingIdx === -1) {
      updateConfig({ steps: [...steps, nextStep] });
      return;
    }

    const nextSteps = [...steps];
    nextSteps[existingIdx] = nextStep;
    updateConfig({ steps: nextSteps });
  };

  const setPrefix = (val: string) => {
    const otherSteps = steps.filter(s => s.type !== 'PREFIX');
    updateConfig({ steps: val ? [{ type: 'PREFIX', params: { text: val } }, ...otherSteps] : otherSteps });
  };

  const setSuffix = (val: string) => {
    const otherSteps = steps.filter(s => s.type !== 'SUFFIX');
    updateConfig({ steps: val ? [...otherSteps, { type: 'SUFFIX', params: { text: val } }] : otherSteps });
  };

  const setCrop = (start: number | null, length: number | null) => {
    const otherSteps = steps.filter(s => s.type !== 'CROP');
    if (start === null || length === null) {
      updateConfig({ steps: otherSteps });
    } else {
      updateConfig({ steps: [...otherSteps, { type: 'CROP', params: { start, length } }] });
    }
  };

  const toggleStep = (type: TransformType) => {
    const exists = steps.some(s => s.type === type);
    if (exists) {
      updateConfig({ steps: steps.filter(s => s.type !== type) });
    } else {
      updateConfig({ steps: [...steps, createDefaultStep(type)] });
    }
  };

  const setReplaceParams = (field: "from" | "to", value: string) => {
    const nextStep: ReplaceTransformStep = {
      type: "REPLACE",
      params: {
        from: replaceStep?.params.from || "",
        to: replaceStep?.params.to || "",
        [field]: value,
      },
    };
    upsertStep(nextStep);
  };

  const setDateFormat = (value: string) => {
    upsertStep({
      type: "DATE_FORMAT",
      params: { toFormat: value || "YYYY-MM-DD" },
    });
  };

  const setScoreRules = (rules: SharedTransformRule[]) => {
    upsertStep({
      type: "SCORE_GRADE",
      params: { rules },
    });
  };

  const updateScoreRule = (ruleIndex: number, field: keyof SharedTransformRule, value: string) => {
    const nextRules = scoreRules.map((rule, index) => {
      if (index !== ruleIndex) {
        return rule;
      }

      if (field === "min") {
        const parsed = Number(value);
        return { ...rule, min: Number.isNaN(parsed) ? 0 : parsed };
      }

      return { ...rule, grade: value };
    });

    setScoreRules(nextRules);
  };

  const addScoreRule = () => {
    setScoreRules([...scoreRules, { min: 0, grade: "" }]);
  };

  const removeScoreRule = (ruleIndex: number) => {
    setScoreRules(scoreRules.filter((_, index) => index !== ruleIndex));
  };

  const setIdMaskParam = (field: "keepStart" | "keepEnd", value: string) => {
    const parsed = Number(value);
    upsertStep({
      type: "ID_MASK",
      params: {
        keepStart,
        keepEnd,
        [field]: Number.isNaN(parsed) ? 0 : Math.max(0, parsed),
      },
    });
  };

  // 常用预设快捷逻辑（智能合并模式：同类型替换，不同类型追加）
  const handleApplyPreset = (presetSteps: TransformStep[]) => {
    const newSteps = [...steps];
    for (const ps of presetSteps) {
      const existingIdx = newSteps.findIndex(s => s.type === ps.type);
      if (existingIdx >= 0) {
        newSteps[existingIdx] = ps;
      } else {
        newSteps.push(ps);
      }
    }
    updateConfig({ steps: newSteps });
  };

  return (
    <div ref={setNodeRef} {...attributes} style={style}>
      <div
        ref={canNest ? setDroppableRef : undefined}
        className={`group border border-emerald-500 rounded-lg text-white px-3 py-2 text-xs relative min-w-[100px] cursor-grab transition-all hover:shadow-lg ${
          isOver ? "bg-emerald-600 border-emerald-400 scale-[1.02]" : "bg-emerald-500 border-emerald-400"
        }`}
      >
        <div className="flex items-center gap-2 relative">
          <div {...listeners} className="cursor-grab active:cursor-grabbing opacity-50 hover:opacity-100 p-0.5">
            <GripVertical size={11} />
          </div>

          <div className="flex flex-col min-w-0">
            {steps.length > 0 && (
              <div className="absolute -top-4 -left-1.5 bg-amber-400 text-[10px] text-white px-1.5 py-0.5 rounded-full border border-white shadow-sm font-black flex items-center gap-0.5 animate-in zoom-in-50">
                <Wand2 size={8} /> FACTORY({steps.length})
              </div>
            )}
            <span className="truncate max-w-[120px] font-bold tracking-tight" title={node.sourceLabel}>
              {node.sourceLabel}
            </span>
          </div>
          
          <div className="flex-1" />

          <Popover.Root>
            <Popover.Trigger asChild>
              <button
                onPointerDown={(e) => e.stopPropagation()}
                onClick={(e) => e.stopPropagation()}
                className="bg-white/20 hover:bg-white/40 p-1.5 rounded-md flex text-white transition-all scale-95 hover:scale-100"
                title="转换工厂"
              >
                <Settings size={13} />
              </button>
            </Popover.Trigger>
            <Popover.Portal>
              <Popover.Content
                className="bg-white p-5 shadow-[0_10px_40px_rgba(0,0,0,0.15)] rounded-3xl border border-gray-100 w-80 z-100 animate-in fade-in zoom-in-95 max-h-[50vh] overflow-y-auto"
                sideOffset={10}
                onPointerDown={(e) => e.stopPropagation()}
              >
                <div className="flex flex-col gap-3">
                  {/* 实时预览区域 */}
                  {steps.length > 0 && (
                    <div className="p-3 bg-linear-to-r from-blue-50 to-indigo-50 rounded-xl border border-blue-200">
                      <div className="flex items-center gap-1.5 mb-2">
                        <Eye size={10} className="text-blue-600" />
                        <span className="text-[10px] text-blue-600 font-black uppercase tracking-wider">实时预览</span>
                      </div>
                      <div className="bg-white p-2 rounded-lg border border-blue-100">
                        <div className="text-[10px] text-gray-400 mb-1">原始值</div>
                        <div className="text-xs font-mono text-gray-600 mb-2 truncate" title={sampleValue}>
                          {sampleValue || "样例数据"}
                        </div>
                        <div className="text-[10px] text-gray-400 mb-1">转换后</div>
                        <div className="text-xs font-mono text-blue-700 font-bold truncate" title={transformedPreview}>
                          {transformedPreview}
                        </div>
                      </div>
                    </div>
                  )}

                  {/* Component A: Addon (补充组件) */}
                  <div className="space-y-2">
                    <label className="text-[10px] text-gray-400 uppercase font-black tracking-widest flex items-center gap-1.5">
                      <Type size={10} /> 补充组件 (Addon)
                    </label>
                    <div className="flex items-center gap-1">
                      <input
                        type="text"
                        placeholder="前缀"
                        className="w-16 h-8 text-[11px] px-2 border border-blue-100 rounded-lg bg-blue-50/30 focus:outline-none focus:ring-2 focus:ring-emerald-500 transition-all font-mono"
                        value={prefix}
                        onChange={(e) => setPrefix(e.target.value)}
                      />
                      <div className="flex-1 h-8 flex items-center justify-center bg-gray-100 rounded-lg text-[10px] text-gray-400 font-bold border border-gray-200 px-2 truncate">
                        {node.sourceLabel}
                      </div>
                      <input
                        type="text"
                        placeholder="后缀"
                        className="w-16 h-8 text-[11px] px-2 border border-blue-100 rounded-lg bg-blue-50/30 focus:outline-none focus:ring-2 focus:ring-emerald-500 transition-all font-mono"
                        value={suffix}
                        onChange={(e) => setSuffix(e.target.value)}
                      />
                    </div>
                    {/* Quick Toggles: Trim & Upper */}
                    <div className="flex gap-1.5 pt-1">
                      <button
                        onClick={() => toggleStep('TRIM')}
                        className={`flex-1 py-1 rounded-md text-[10px] font-bold transition-all border ${
                          isTrim ? "bg-emerald-500 text-white border-emerald-400" : "bg-gray-50 text-gray-400 border-gray-100 hover:bg-gray-100"
                        }`}
                      >
                        {isTrim ? '✓ ' : ''}Trim
                      </button>
                      <button
                        onClick={() => toggleStep('UPPER')}
                        className={`flex-1 py-1 rounded-md text-[10px] font-bold transition-all border ${
                          isUpper ? "bg-emerald-500 text-white border-emerald-400" : "bg-gray-50 text-gray-400 border-gray-100 hover:bg-gray-100"
                        }`}
                      >
                        {isUpper ? '✓ ' : ''}Upper
                      </button>
                      <button
                        onClick={() => toggleStep('LOWER')}
                        className={`flex-1 py-1 rounded-md text-[10px] font-bold transition-all border ${
                          isLower ? "bg-emerald-500 text-white border-emerald-400" : "bg-gray-50 text-gray-400 border-gray-100 hover:bg-gray-100"
                        }`}
                      >
                        {isLower ? '✓ ' : ''}Lower
                      </button>
                    </div>
                  </div>

                  {/* Component B: Smart Crop (智能裁剪) */}
                  <div className="space-y-2">
                    <label className="text-[10px] text-gray-400 uppercase font-black tracking-widest flex items-center gap-1.5">
                      <Scissors size={10} /> 智能裁剪 (Extract)
                    </label>
                    <div className="grid grid-cols-2 gap-2">
                      <div className="space-y-1">
                        <span className="text-[9px] text-gray-400 pl-1">开始位置</span>
                        <input 
                          type="number" 
                          className="w-full h-8 px-2 text-[11px] border border-gray-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-500"
                          value={cropStart ?? ""}
                          onChange={(e) => setCrop(e.target.value ? parseInt(e.target.value) : null, cropLength)}
                          placeholder="0"
                        />
                      </div>
                      <div className="space-y-1">
                        <span className="text-[9px] text-gray-400 pl-1">长度</span>
                        <input 
                          type="number" 
                          className="w-full h-8 px-2 text-[11px] border border-gray-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-500"
                          value={cropLength ?? ""}
                          onChange={(e) => setCrop(cropStart, e.target.value ? parseInt(e.target.value) : null)}
                          placeholder="全部"
                        />
                      </div>
                    </div>
                    {/* Shortcuts */}
                    <div className="flex flex-wrap gap-1 mt-2">
                      {CROP_SHORTCUTS.map(sc => (
                        <button
                          key={sc.label}
                          onClick={() => setCrop(sc.start, sc.length)}
                          className="px-1.5 py-0.5 bg-amber-50 text-amber-600 hover:bg-amber-500 hover:text-white border border-amber-100 rounded-md text-[9px] font-bold transition-all"
                        >
                          {sc.label}
                        </button>
                      ))}
                    </div>
                  </div>

                  {/* 高级转换模块 — 可折叠 */}
                  <div className="space-y-1.5">
                    <button
                      type="button"
                      onClick={() => setShowAdvanced(!showAdvanced)}
                      className="w-full flex items-center justify-between px-2 py-1.5 bg-gray-50 rounded-lg text-[10px] font-bold text-gray-500 hover:bg-gray-100 transition-colors"
                    >
                      <span className="flex items-center gap-1.5"><Wand2 size={10} /> 高级转换 ({ADVANCED_TRANSFORMS.filter(item => steps.some(s => s.type === item.type)).length}/{ADVANCED_TRANSFORMS.length} 已启用)</span>
                      <ChevronDown size={12} className={`transition-transform ${showAdvanced ? 'rotate-180' : ''}`} />
                    </button>
                    {showAdvanced && (
                      <div className="animate-in slide-in-from-top-2 duration-150 space-y-2">
                        <label className="text-[10px] text-gray-400 uppercase font-black tracking-widest flex items-center gap-1.5">
                          <Wand2 size={10} /> 转换模块 (Factory)
                        </label>
                        <div className="grid grid-cols-2 gap-1.5">
                          {ADVANCED_TRANSFORMS.map((item) => {
                            const active = steps.some(step => step.type === item.type);
                            return (
                              <button
                                key={item.type}
                                onClick={() => toggleStep(item.type)}
                                className={`rounded-xl border px-2 py-2 text-left transition-all ${
                                  active
                                    ? "border-emerald-200 bg-emerald-50 text-emerald-700 shadow-sm"
                                    : "border-gray-100 bg-gray-50 text-gray-500 hover:border-gray-200 hover:bg-gray-100"
                                }`}
                              >
                                <div className="text-[10px] font-black tracking-wide">{active ? `✓ ${item.label}` : item.label}</div>
                                <div className="text-[9px] opacity-80">{item.hint}</div>
                              </button>
                            );
                          })}
                        </div>

                        {replaceStep && (
                          <div className="space-y-2 rounded-2xl border border-sky-100 bg-sky-50/70 p-3">
                            <div className="flex items-center justify-between">
                              <span className="text-[10px] font-black uppercase tracking-widest text-sky-700">文本替换</span>
                              <span className="text-[9px] text-sky-500">全量替换匹配内容</span>
                            </div>
                            <div className="grid grid-cols-2 gap-2">
                              <div className="space-y-1">
                                <span className="text-[9px] text-sky-600 pl-1">查找内容</span>
                                <input
                                  aria-label="替换查找内容"
                                  type="text"
                                  placeholder="例如： "
                                  className="w-full h-8 px-2 text-[11px] border border-sky-100 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-emerald-500 font-mono"
                                  value={replaceFrom}
                                  onChange={(e) => setReplaceParams("from", e.target.value)}
                                />
                              </div>
                              <div className="space-y-1">
                                <span className="text-[9px] text-sky-600 pl-1">替换为</span>
                                <input
                                  aria-label="替换目标内容"
                                  type="text"
                                  placeholder="留空表示删除"
                                  className="w-full h-8 px-2 text-[11px] border border-sky-100 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-emerald-500 font-mono"
                                  value={replaceTo}
                                  onChange={(e) => setReplaceParams("to", e.target.value)}
                                />
                              </div>
                            </div>
                          </div>
                        )}

                        {dateFormatStep && (
                          <div className="space-y-2 rounded-2xl border border-violet-100 bg-violet-50/70 p-3">
                            <div className="flex items-center justify-between">
                              <span className="text-[10px] font-black uppercase tracking-widest text-violet-700">日期格式</span>
                              <span className="text-[9px] text-violet-500">支持日期、时间与 Excel 序列号</span>
                            </div>
                            <div className="grid grid-cols-2 gap-1.5">
                              {DATE_FORMAT_OPTIONS.map((option) => (
                                <button
                                  key={option.value}
                                  onClick={() => setDateFormat(option.value)}
                                  className={`rounded-lg border px-2 py-1.5 text-[9px] font-bold transition-all ${
                                    dateFormat === option.value
                                      ? "border-violet-200 bg-white text-violet-700 shadow-sm"
                                      : "border-violet-100 bg-violet-50 text-violet-500 hover:bg-white"
                                  }`}
                                >
                                  {option.label}
                                </button>
                              ))}
                            </div>
                            <div className="space-y-1">
                              <span className="text-[9px] text-violet-600 pl-1">自定义格式</span>
                              <input
                                aria-label="日期输出格式"
                                type="text"
                                className="w-full h-8 px-2 text-[11px] border border-violet-100 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-emerald-500 font-mono"
                                value={dateFormat}
                                onChange={(e) => setDateFormat(e.target.value)}
                                placeholder="YYYY-MM-DD"
                              />
                            </div>
                          </div>
                        )}

                        {scoreGradeStep && (
                          <div className="space-y-2 rounded-2xl border border-amber-100 bg-amber-50/80 p-3">
                            <div className="flex items-center justify-between">
                              <div>
                                <div className="text-[10px] font-black uppercase tracking-widest text-amber-700">成绩分级</div>
                                <div className="text-[9px] text-amber-500">按阈值从高到低匹配，首个命中规则生效</div>
                              </div>
                              <button
                                onClick={addScoreRule}
                                className="rounded-lg border border-amber-200 bg-white px-2 py-1 text-[9px] font-bold text-amber-700 hover:bg-amber-100 transition-colors"
                              >
                                + 添加规则
                              </button>
                            </div>
                            <div className="space-y-1.5">
                              {scoreRules.map((rule, index) => (
                                <div key={`${rule.min}-${index}`} className="grid grid-cols-[1fr_1fr_auto] gap-2">
                                  <input
                                    aria-label={`分级阈值-${index + 1}`}
                                    type="number"
                                    className="h-8 px-2 text-[11px] border border-amber-100 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-emerald-500 font-mono"
                                    value={rule.min}
                                    onChange={(e) => updateScoreRule(index, "min", e.target.value)}
                                    placeholder="最低分"
                                  />
                                  <input
                                    aria-label={`分级结果-${index + 1}`}
                                    type="text"
                                    className="h-8 px-2 text-[11px] border border-amber-100 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-emerald-500 font-mono"
                                    value={rule.grade}
                                    onChange={(e) => updateScoreRule(index, "grade", e.target.value)}
                                    placeholder="等级"
                                  />
                                  <button
                                    onClick={() => removeScoreRule(index)}
                                    className="h-8 rounded-lg border border-amber-100 px-2 text-[10px] font-bold text-amber-600 hover:bg-white transition-colors"
                                    title="删除规则"
                                  >
                                    删除
                                  </button>
                                </div>
                              ))}
                              {scoreRules.length === 0 && (
                                <div className="rounded-lg border border-dashed border-amber-200 bg-white/60 px-3 py-2 text-[10px] text-amber-500">
                                  暂无规则，请先添加至少一条分级阈值。
                                </div>
                              )}
                            </div>
                          </div>
                        )}

                        {idMaskStep && (
                          <div className="space-y-2 rounded-2xl border border-rose-100 bg-rose-50/70 p-3">
                            <div className="flex items-center justify-between">
                              <span className="text-[10px] font-black uppercase tracking-widest text-rose-700">身份证脱敏</span>
                              <span className="text-[9px] text-rose-500">中间字段将自动替换为 *</span>
                            </div>
                            <div className="grid grid-cols-2 gap-2">
                              <div className="space-y-1">
                                <span className="text-[9px] text-rose-600 pl-1">保留前段</span>
                                <input
                                  aria-label="身份证前段保留位数"
                                  type="number"
                                  className="w-full h-8 px-2 text-[11px] border border-rose-100 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-emerald-500 font-mono"
                                  value={keepStart}
                                  min={0}
                                  onChange={(e) => setIdMaskParam("keepStart", e.target.value)}
                                />
                              </div>
                              <div className="space-y-1">
                                <span className="text-[9px] text-rose-600 pl-1">保留后段</span>
                                <input
                                  aria-label="身份证后段保留位数"
                                  type="number"
                                  className="w-full h-8 px-2 text-[11px] border border-rose-100 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-emerald-500 font-mono"
                                  value={keepEnd}
                                  min={0}
                                  onChange={(e) => setIdMaskParam("keepEnd", e.target.value)}
                                />
                              </div>
                            </div>
                            <div className="rounded-lg border border-rose-100 bg-white/80 px-3 py-2 text-[10px] text-rose-500">
                              当前规则：保留前 {keepStart} 位，保留后 {keepEnd} 位。
                            </div>
                          </div>
                        )}
                      </div>
                    )}
                  </div>

                  {/* Presets: Collapsible */}
                  <div className="space-y-1.5">
                    <button
                      onClick={() => setShowPresets(!showPresets)}
                      className="w-full flex items-center justify-between px-2 py-1.5 bg-gray-50 rounded-lg text-[10px] font-bold text-gray-500 hover:bg-gray-100 transition-colors"
                    >
                      <span>⚡ 快捷方案</span>
                      <ChevronDown size={12} className={`transition-transform ${showPresets ? 'rotate-180' : ''}`} />
                    </button>
                    
                    {showPresets && (
                      <div className="grid grid-cols-2 gap-1.5 animate-in slide-in-from-top-2 duration-150">
                        {TEACHER_PRESETS.map((p) => (
                          <button
                            key={p.label}
                            onClick={() => handleApplyPreset(p.steps)}
                            className="px-2 py-1.5 bg-indigo-50 border border-indigo-100 text-indigo-600 hover:bg-indigo-600 hover:text-white rounded-lg text-[9px] font-bold transition-all truncate"
                          >
                            {p.label}
                          </button>
                        ))}
                      </div>
                    )}
                  </div>

                  {/* Footer: Actions */}
                  <div className="pt-1.5 space-y-2">
                    <button
                      onClick={() => {
                        const previewEl = document.querySelector('[data-preview-row]');
                        previewEl?.scrollIntoView({ behavior: 'smooth', block: 'center' });
                        previewEl?.classList.add('ring-2', 'ring-emerald-400', 'ring-offset-2');
                        setTimeout(() => previewEl?.classList.remove('ring-2', 'ring-emerald-400', 'ring-offset-2'), 1500);
                      }}
                      className="w-full py-2 bg-linear-to-r from-emerald-500 to-teal-500 text-white rounded-xl text-[10px] font-bold shadow-md hover:shadow-lg transition-all flex items-center justify-center gap-1.5"
                    >
                      <Eye size={11} /> 查看预览结果 ↓
                    </button>

                    <div className="flex items-center gap-2">
                      <label
                        className="flex-1 flex items-center gap-1.5 px-2 py-1.5 rounded-lg hover:bg-gray-50 cursor-pointer transition-colors border border-transparent hover:border-gray-200"
                        onClick={(e) => { e.stopPropagation(); updateConfig({ forceText: !forceText }); }}
                      >
                        <div className={`w-3.5 h-3.5 rounded flex items-center justify-center border-2 transition-colors ${
                          forceText ? "bg-emerald-500 border-emerald-500" : "border-gray-300"
                        }`}>
                          {forceText && <Check size={9} className="text-white" />}
                        </div>
                        <span className="text-[10px] text-gray-600">深度锁定格式</span>
                      </label>

                      <button
                        onClick={() => onRemove(node.id)}
                        className="flex items-center gap-1 px-2 py-1.5 rounded-lg text-red-400 hover:text-red-600 hover:bg-red-50 transition-colors border border-transparent hover:border-red-100"
                      >
                        <Trash2 size={11} />
                      </button>
                    </div>
                  </div>
                </div>
                <Popover.Arrow className="fill-white" />
              </Popover.Content>
            </Popover.Portal>
          </Popover.Root>
        </div>
      </div>
    </div>
  );
};
