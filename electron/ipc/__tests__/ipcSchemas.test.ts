import { describe, expect, it } from 'vitest';
import {
  chatSendSchema,
  exportRequestSchema,
  llmConfigPatchSchema,
  matchResolutionSchema,
  openOutputSchema,
  parseIpcInput,
  taskIdSchema,
} from '../ipcSchemas';

describe('ipcSchemas', () => {
  it('校验 taskIdSchema 并拒绝空白 taskId', () => {
    expect(parseIpcInput(taskIdSchema, { taskId: 'task-1' })).toEqual({
      ok: true,
      data: { taskId: 'task-1' },
    });
    const invalid = parseIpcInput(taskIdSchema, { taskId: '   ' });
    expect(invalid.ok).toBe(false);
  });

  it('校验 chatSendSchema 与 llmConfigPatchSchema', () => {
    expect(parseIpcInput(chatSendSchema, {
      sessionId: 'sess-1',
      text: '整理名单',
      files: ['/tmp/source.xlsx'],
    }).ok).toBe(true);

    expect(parseIpcInput(chatSendSchema, { sessionId: '', text: 'hello' }).ok).toBe(false);
    expect(parseIpcInput(llmConfigPatchSchema, { model: 'gpt-4o-mini' }).ok).toBe(true);
    expect(parseIpcInput(llmConfigPatchSchema, { apiKey: 123 }).ok).toBe(false);
  });

  it('校验 openOutputSchema 与 matchResolutionSchema', () => {
    expect(parseIpcInput(openOutputSchema, { filePath: '/tmp/out.xlsx', reveal: true }).ok).toBe(true);
    expect(parseIpcInput(openOutputSchema, { filePath: '' }).ok).toBe(false);

    expect(parseIpcInput(matchResolutionSchema, {
      taskId: 'task-1',
      resolution: {
        sourceRow: 2,
        action: 'choose',
        targetRow: 4,
        cellOverrides: { 'col-1': '张三' },
      },
    }).ok).toBe(true);

    expect(parseIpcInput(matchResolutionSchema, {
      taskId: 'task-1',
      resolution: { sourceRow: 0, action: 'invalid' },
    }).ok).toBe(false);
  });

  it('校验 exportRequestSchema 并保留扩展字段', () => {
    const valid = parseIpcInput(exportRequestSchema, {
      sourcePath: '/tmp/source.xlsx',
      sourceHeaderStartRow: 1,
      sourceHeaderEndRow: 1,
      sourceDataStartRow: 2,
      templatePath: '/tmp/template.xlsx',
      templateHeaderStartRow: 1,
      templateHeaderEndRow: 1,
      templateDataStartRow: 2,
      mappings: [{ targetColId: 'col-0', sourceId: 'src-0' }],
      planToken: 'token-1',
      overwriteAuthorized: true,
    });
    expect(valid.ok).toBe(true);

    const invalid = parseIpcInput(exportRequestSchema, {
      sourcePath: '',
      templatePath: '/tmp/template.xlsx',
    });
    expect(invalid.ok).toBe(false);
  });
});
