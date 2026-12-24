import { app, type BrowserWindow } from 'electron';
import * as path from 'path';
import { getTemplateProfileService } from '../services/templateProfileStore';
import type { TemplateProfileLookup } from '../services/templateProfileService';
import { WorkspaceService } from '../services/workspaceService';
import {
  applyHeaderDerivations,
  mergeHeaderDerivations,
  profileColumnsToMappings,
  resolveProfileColumnsForSource,
} from '../../shared/templateProfile';
import type { ExportMapping, ExportRequest } from '../../shared/exportPlan';
import type { MatchContext, MatchInputBase, MatchKeyPlan, MatchSummary } from '../../shared/studentMatch';

let activeWindow: BrowserWindow | null = null;
let workspaceServiceInstance: WorkspaceService | null = null;

export const runningTasks = new Set<string>();

export const setMainWindow = (window: BrowserWindow | null): void => {
  activeWindow = window;
};

export const getMainWindow = (): BrowserWindow | null => activeWindow;

export const getWorkspaceService = (): WorkspaceService => {
  if (!workspaceServiceInstance) {
    workspaceServiceInstance = new WorkspaceService(path.join(app.getPath('userData'), 'workspaces'));
  }
  return workspaceServiceInstance;
};

export const templateProfileLookup = (templatePath: string, rows: {
  targetSheetIndex?: number;
  targetHeaderStartRow: number;
  targetHeaderEndRow: number;
  targetDataStartRow: number;
}): TemplateProfileLookup => ({
  templatePath,
  sheetIndex: Number(rows.targetSheetIndex ?? 1) - 1,
  headerStartRow: Number(rows.targetHeaderStartRow),
  headerEndRow: Number(rows.targetHeaderEndRow),
  dataStartRow: Number(rows.targetDataStartRow),
});

export const sourceProfileLookup = (rows: {
  sourcePath: string;
  sourceSheetIndex?: number;
  sourceHeaderStartRow: number;
  sourceHeaderEndRow: number;
  sourceDataStartRow?: number;
}): TemplateProfileLookup => ({
  templatePath: rows.sourcePath,
  sheetIndex: Number(rows.sourceSheetIndex ?? 1) - 1,
  headerStartRow: Number(rows.sourceHeaderStartRow),
  headerEndRow: Number(rows.sourceHeaderEndRow),
  dataStartRow: Number(rows.sourceDataStartRow ?? Number(rows.sourceHeaderEndRow) + 1),
});

export const rememberTemplateProfile = async (
  lookup: TemplateProfileLookup,
  mappings: ExportRequest['mappings'],
  sourceLookup?: TemplateProfileLookup,
): Promise<void> => {
  if (!Array.isArray(mappings) || mappings.length === 0) return;
  try {
    const service = getTemplateProfileService();
    const sourceHeaders = sourceLookup
      ? await service.readHeaderLabels(sourceLookup).catch(() => undefined)
      : undefined;
    await service.saveFromMappings(lookup, mappings, sourceHeaders);
  } catch (error) {
    console.warn('[template-profile] 保存模板档案失败', error);
  }
};

export const withHeaderDerivations = async (
  input: MatchInputBase,
  mappings: ExportMapping[],
  templatePath: string,
): Promise<ExportMapping[]> => {
  try {
    const service = getTemplateProfileService();
    const profile = await service.find(
      templateProfileLookup(templatePath, input),
    );
    if (!profile) return mappings;
    if (mappings.length > 0) {
      return mergeHeaderDerivations(profile.columns, mappings);
    }
    const sourceHeaders = await service
      .readHeaderLabels(sourceProfileLookup(input))
      .catch(() => null);
    const resolvedColumns = sourceHeaders
      ? resolveProfileColumnsForSource(profile.columns, sourceHeaders)
      : profile.columns;
    return profileColumnsToMappings(applyHeaderDerivations(resolvedColumns));
  } catch {
    return mappings;
  }
};

const mappingsKey = (mappings?: ExportMapping[]): string => JSON.stringify(
  (mappings ?? []).map((mapping) => ({
    targetColId: mapping.targetColId,
    sourceId: mapping.sourceId ?? null,
    value: mapping.value ?? null,
    sequence: mapping.sequence ?? null,
    steps: mapping.steps ?? null,
  })),
);

export const resetAppliedWhenMappingsChanged = async (
  taskId: string,
  previous: MatchContext | null,
  next: MatchContext,
): Promise<void> => {
  if (mappingsKey(previous?.mappings) === mappingsKey(next.mappings)) return;
  const resolutions = await getWorkspaceService().readMatchResolutions(taskId);
  const entries = Object.entries(resolutions);
  if (entries.length === 0) return;
  const reset = Object.fromEntries(entries.map(([key, resolution]) => [
    key,
    { ...resolution, appliedAt: undefined, appliedOperationId: undefined, appliedTargetRow: undefined },
  ]));
  await getWorkspaceService().writeMatchResolutions(taskId, reset);
};

export const matchContextFromToolArgs = async (
  args: Record<string, unknown> | null,
  summary?: MatchSummary,
): Promise<MatchContext | null> => {
  if (!args) return null;
  const input: MatchInputBase = {
    sourcePath: String(args.sourcePath ?? ''),
    targetPath: String(args.templatePath ?? ''),
    sourceSheetIndex: Number(args.sourceSheetIndex ?? 1),
    sourceHeaderStartRow: Number(args.sourceHeaderStartRow),
    sourceHeaderEndRow: Number(args.sourceHeaderEndRow),
    sourceDataStartRow: Number(args.sourceDataStartRow),
    targetSheetIndex: Number(args.templateSheetIndex ?? 1),
    targetHeaderStartRow: Number(args.templateHeaderStartRow),
    targetHeaderEndRow: Number(args.templateHeaderEndRow),
    targetDataStartRow: Number(args.templateDataStartRow),
  };
  if (!input.sourcePath || !input.targetPath) return null;
  const keys = Array.isArray(args.keys) ? (args.keys as MatchKeyPlan[]) : [];
  if (keys.length === 0) return null;

  const rawMappings = Array.isArray(args.mappings) ? (args.mappings as ExportMapping[]) : [];
  const mappings = await withHeaderDerivations(input, rawMappings, input.targetPath);
  return { input, keys, mappings, summary, savedAt: new Date().toISOString() };
};
