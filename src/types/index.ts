import type {
  SharedTransformRule,
  SharedTransformStep,
  SharedTransformType,
} from "../../shared/transform";

export interface TargetColumn {
  id: string;
  label: string;
  children?: TargetColumn[];
  isGroup?: boolean;
}

export interface SourceColumn {
  id: string;
  label: string;
}

export type RowRole =
  | 'empty'
  | 'separator'
  | 'title'
  | 'note'
  | 'header'
  | 'data'
  | 'repeat-header';

// 转换步骤定义
export type TransformType = SharedTransformType;
export type ScoreGradeRule = SharedTransformRule;
export type TransformStep = SharedTransformStep;

// 插槽聚合配置 (多对一映射)
export interface SlotConfig {
  type: 'JOIN' | 'SUM' | 'CUSTOM';
  separator?: string;
}

export interface MappingNode {
  id: string;
  sourceId: string;
  sourceLabel: string;
  steps: TransformStep[]; // 从单一 transform 升级为流水线 steps
  forceText?: boolean;    // 【物理硬化】开关：强制该列在写入 Excel 时设为文本格式 (@)
  children?: MappingNode[]; // 兼容旧数据结构，当前版本不再使用嵌套映射
}

// 对应用户提出的最终生成协议
export interface TransformRule {
  targetColId: string;     // 目标列 ID
  targetName: string;      // 目标列名
  mappings: MappingNode[]; // 该列下的所有源字段映射 (支持多对一)
  slotConfig: SlotConfig;  // 该插槽的合并/自定义逻辑
  forceText: boolean;      // 深度锁定格式开关
}

export interface ExcelRow {
  DataList: string[];
  Index: number;
}

export interface SheetOption {
  SheetName: string;
}

/**
 * 合并单元格范围（行号/列号均为 0-based）
 * 与 SheetJS 的 !merges 结构对应，但只保留渲染所需字段
 */
export interface MergeRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

/**
 * 列宽数据（与 SheetJS !cols 对应）
 * 每项为像素宽度（wpx），0 表示该列未指定宽度（由前端兜底处理）
 */
export type ColWidths = number[];

// 预览数据结果
export interface PreviewData {
  columnId: string;
  results: string[]; // 对应前几行数据的处理结果
}

// 模板数据类型（后端返回格式）
export interface TemplateCell {
  D: string;  // 数据值
  I: number;  // 列索引
}

export interface TemplateRow {
  I: number;  // 行索引
  R: TemplateCell[];  // 行数据数组
}

export interface TemplateSheet {
  SheetName: string;
  Count_Columns: number;
  Count_Lines: number;
  Rows: TemplateRow[];
  Merges?: MergeRange[];   // 合并单元格范围列表
  ColWidths?: ColWidths;   // 列宽（像素），与 SheetJS !cols 对应
}

export interface TemplateResponse {
  LoadStatus: number;
  FilePath: string;
  Message: string;
  Template?: {
    Code: string;
    FilePath: string;
    Sheets: TemplateSheet[];
  };
}

export interface ExportResponse {
  Status: number;
  Message: string;
  FilePath?: string;
}
