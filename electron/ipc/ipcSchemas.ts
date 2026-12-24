import { z } from 'zod';

export const taskIdSchema = z.object({
  taskId: z.string().trim().min(1, '缺少有效的 taskId'),
});

export const sessionIdSchema = z.object({
  sessionId: z.string().trim().min(1, '缺少有效的 sessionId'),
});

export const taskListSchema = z.object({
  limit: z.number().int().positive().max(500).optional(),
}).optional();

export const chatSendSchema = z.object({
  sessionId: z.string().trim().min(1, '缺少有效的 sessionId'),
  text: z.string(),
  displayText: z.string().optional(),
  files: z.array(z.string()).optional(),
  taskId: z.string().trim().min(1).optional(),
  sourcePath: z.string().optional(),
  targetPath: z.string().optional(),
});

export const llmConfigPatchSchema = z.object({
  providerId: z.string().optional(),
  baseURL: z.string().optional(),
  model: z.string().optional(),
  apiKey: z.string().optional(),
});

export const openOutputSchema = z.object({
  filePath: z.string().trim().min(1, '文件路径为空'),
  reveal: z.boolean().optional(),
});

export const resolveIssueSchema = z.object({
  taskId: z.string().trim().min(1, '缺少有效的 taskId'),
  issueId: z.string().trim().min(1, '缺少有效的 issueId'),
  resolution: z.unknown().optional(),
});

export const restoreWorkingCopySchema = z.object({
  taskId: z.string().trim().min(1, '缺少有效的 taskId'),
  backupPath: z.string().trim().min(1).optional(),
});

export const exportMappingSchema = z.object({
  id: z.string().optional(),
  targetColId: z.string().min(1),
  targetName: z.string().optional(),
  sourceId: z.string().optional(),
  sourceLabel: z.string().optional(),
  value: z.string().optional(),
  sequence: z.boolean().optional(),
  forceText: z.boolean().optional(),
  steps: z.array(z.object({
    type: z.string(),
    params: z.record(z.string(), z.unknown()).optional(),
  }).passthrough()).optional(),
}).passthrough();

export const matchInputBaseSchema = z.object({
  sourcePath: z.string().min(1),
  targetPath: z.string().min(1),
  sourceSheetIndex: z.number().int().positive().optional(),
  sourceHeaderStartRow: z.number().int().positive(),
  sourceHeaderEndRow: z.number().int().positive(),
  sourceDataStartRow: z.number().int().positive(),
  targetSheetIndex: z.number().int().positive().optional(),
  targetHeaderStartRow: z.number().int().positive(),
  targetHeaderEndRow: z.number().int().positive(),
  targetDataStartRow: z.number().int().positive(),
}).passthrough();

export const matchKeyPlanSchema = z.object({
  id: z.string().min(1),
  fields: z.array(z.object({
    sourceId: z.string().min(1),
    targetColId: z.string().min(1),
    kind: z.string(),
    label: z.string().optional(),
  }).passthrough()).min(1),
}).passthrough();

export const inspectMatchKeysSchema = z.object({
  input: matchInputBaseSchema,
  keys: z.array(matchKeyPlanSchema).min(1),
});

export const previewMatchSchema = z.object({
  input: matchInputBaseSchema,
  keys: z.array(matchKeyPlanSchema).min(1),
  mappings: z.array(exportMappingSchema).optional(),
});

export const previewMatchDetailSchema = z.object({
  taskId: z.string().trim().min(1).optional(),
  input: matchInputBaseSchema,
  keys: z.array(matchKeyPlanSchema).min(1),
  mappings: z.array(exportMappingSchema).optional(),
});

export const matchResolutionSchema = z.object({
  taskId: z.string().trim().min(1, '缺少有效的 taskId'),
  resolution: z.object({
    sourceRow: z.number().int().positive(),
    action: z.enum(['confirm', 'choose', 'new', 'ignore', 'keep_target']),
    targetRow: z.number().int().positive().optional(),
    note: z.string().optional(),
    cellOverrides: z.record(z.string(), z.string()).optional(),
  }).passthrough(),
});

export const exportRequestSchema = z.object({
  sourcePath: z.string().min(1, '缺少源文件路径'),
  sourceSheetIndex: z.number().int().positive().optional(),
  sourceHeaderStartRow: z.number().int().positive(),
  sourceHeaderEndRow: z.number().int().positive(),
  sourceDataStartRow: z.number().int().positive(),
  templatePath: z.string().min(1, '导出请求无效'),
  templateSheetIndex: z.number().int().positive().optional(),
  templateHeaderStartRow: z.number().int().positive(),
  templateHeaderEndRow: z.number().int().positive(),
  templateDataStartRow: z.number().int().positive(),
  mappings: z.array(exportMappingSchema),
  planToken: z.string(),
  overwriteAuthorized: z.boolean().optional(),
  taskId: z.string().trim().min(1).optional(),
}).passthrough();

export type IpcParseResult<T> =
  | { ok: true; data: T }
  | { ok: false; error: string };

export const parseIpcInput = <T>(
  schema: z.ZodType<T>,
  raw: unknown,
): IpcParseResult<T> => {
  const parsed = schema.safeParse(raw);
  if (parsed.success) {
    return { ok: true, data: parsed.data };
  }
  const firstIssue = parsed.error.issues[0];
  const pathText = firstIssue?.path.length ? `${firstIssue.path.join('.')}: ` : '';
  return {
    ok: false,
    error: `参数校验失败：${pathText}${firstIssue?.message ?? '格式无效'}`,
  };
};
