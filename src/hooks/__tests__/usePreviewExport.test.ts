import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { renderHook, act } from '@testing-library/react';
import { usePreviewExport } from '@/hooks/usePreviewExport';
import type { MappingNode, RowRole, SourceColumn, TargetColumn, ExcelRow } from '@/types';

vi.mock('@/utils/bridge', () => ({
  safeCallParse: vi.fn(),
}));

vi.mock('@/utils/goBridge', () => ({
  openFolder: vi.fn(),
}));

vi.mock('@/utils/toast', () => ({
  showToast: vi.fn(),
}));

vi.mock('../../../shared/transform', () => ({
  previewTransform: vi.fn(),
}));

import { safeCallParse } from '@/utils/bridge';
import { showToast } from '@/utils/toast';
import { previewTransform } from '../../../shared/transform';

const mockSafeCallParse = vi.mocked(safeCallParse);
const mockShowToast = vi.mocked(showToast);
const mockPreviewTransform = vi.mocked(previewTransform);

const mappings: Record<string, MappingNode[]> = {
  'col-0': [{ id: 'm1', sourceId: 'src-0', sourceLabel: '姓名', steps: [], forceText: false }],
};

const sourceColumns: SourceColumn[] = [
  { id: 'src-0', label: '姓名' },
];

const targetColumns: TargetColumn[] = [
  { id: 'col-0', label: '姓名' },
];

const rows: ExcelRow[] = [
  { DataList: ['姓名'], Index: 0 },
  { DataList: ['张三'], Index: 1 },
  { DataList: ['李四'], Index: 2 },
];

const createOptions = () => ({
  mappings,
  slotConfigs: {},
  rows,
  sourceColumns,
  sourceRowRoles: ["header", "data", "data"] as RowRole[],
  targetColumns,
  filePath: '/tmp/source.xlsx',
  templatePath: '/tmp/template.xlsx',
  headerRowStart: 0,
  headerRowEnd: 0,
  templateHeaderRowStart: 0,
  templateHeaderRowEnd: 0,
  currentSheetIndex: 0,
  currentTemplateSheetIndex: 0,
  templateRows: [{ DataList: ['模板'], Index: 0 }],
  dataRowStart: 1,
  isHeaderConfirmed: true,
  isTemplateHeaderConfirmed: true,
  setLoading: vi.fn(),
});

describe('usePreviewExport', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.useFakeTimers();
    mockPreviewTransform.mockReturnValue({
      Results: {
        'col-0': ['张三', '李四'],
      },
    });
  });

  afterEach(() => {
    vi.useRealTimers();
  });

  it('预览样本应从数据起始行开始截取', () => {
    const { result } = renderHook(() => usePreviewExport(createOptions()));

    act(() => {
      vi.advanceTimersByTime(250);
    });

    expect(mockPreviewTransform).toHaveBeenCalledWith(
      expect.objectContaining({
        SourceSamples: [
          { DataList: ['张三'], Index: 1 },
          { DataList: ['李四'], Index: 2 },
        ],
      }),
    );
    expect(result.current.previewData['col-0']).toEqual(['张三', '李四']);
  });

  it('预览样本应跳过重复抬头行', () => {
    const options = createOptions();
    options.rows = [
      { DataList: ['姓名'], Index: 0 },
      { DataList: ['姓名'], Index: 1 },
      { DataList: ['张三'], Index: 2 },
      { DataList: ['李四'], Index: 3 },
    ];
    options.sourceRowRoles = ["header", "repeat-header", "data", "data"];
    options.dataRowStart = 1;

    renderHook(() => usePreviewExport(options));

    act(() => {
      vi.advanceTimersByTime(250);
    });

    expect(mockPreviewTransform).toHaveBeenCalledWith(
      expect.objectContaining({
        SourceSamples: [
          { DataList: ['张三'], Index: 2 },
          { DataList: ['李四'], Index: 3 },
        ],
      }),
    );
  });

  it('取消导出时不应提示导出失败', async () => {
    mockSafeCallParse.mockResolvedValueOnce({
      Status: 0,
      Message: '已取消导出',
    });

    const { result } = renderHook(() => usePreviewExport(createOptions()));

    await act(async () => {
      await result.current.performExport();
    });

    expect(mockShowToast).not.toHaveBeenCalledWith('error', '已取消导出');
  });

  it('导出时应携带模板工作表索引', async () => {
    mockSafeCallParse.mockResolvedValueOnce({
      Status: 1,
      Message: '导出成功',
    });

    const { result } = renderHook(() => usePreviewExport(createOptions()));

    await act(async () => {
      await result.current.performExport();
    });

    expect(mockSafeCallParse).toHaveBeenCalledWith(
      'Excel_Export',
      expect.objectContaining({
        TemplateSheetIndex: 0,
      }),
    );
  });
});
