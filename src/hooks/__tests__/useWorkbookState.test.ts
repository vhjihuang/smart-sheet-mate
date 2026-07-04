import { describe, it, expect, vi, beforeEach } from 'vitest';
import { renderHook, act } from '@testing-library/react';
import type { ExcelRow } from '@/types';

vi.mock('@/utils/bridge', () => ({
  safeCallParse: vi.fn(),
}));

vi.mock('@/utils/toast', () => ({
  showToast: vi.fn(),
}));

import { safeCallParse } from '@/utils/bridge';
import { showToast } from '@/utils/toast';
import { useWorkbookState } from '@/hooks/useWorkbookState';

const mockSafeCallParse = vi.mocked(safeCallParse);
const mockShowToast = vi.mocked(showToast);

const createCallbacks = () => ({
  onMappingsReset: vi.fn(),
  onSlotConfigsReset: vi.fn(),
  onPreviewReset: vi.fn(),
  onErrorReset: vi.fn(),
  hasMappings: vi.fn(() => false),
});

describe('useWorkbookState', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  describe('skipHeader', () => {
    it('应设置 isHeaderConfirmed 为 true', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));

      await act(async () => {
        result.current.skipHeader();
      });

      expect(result.current.isHeaderConfirmed).toBe(true);
    });

    it('应将 headerRowStart 和 headerRowEnd 重置为 0', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));

      await act(async () => {
        result.current.setHeaderRowStart(3);
        result.current.setHeaderRowEnd(5);
      });

      await act(async () => {
        result.current.skipHeader();
      });

      expect(result.current.headerRowStart).toBe(0);
      expect(result.current.headerRowEnd).toBe(0);
    });

    it('应使用第 1 行解析 sourceColumns', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));

      const testRows: ExcelRow[] = [
        { DataList: ['姓名', '年龄', '成绩'], Index: 0 },
        { DataList: ['张三', '20', '90'], Index: 1 },
      ];

      mockSafeCallParse
        .mockResolvedValueOnce({ LoadStatus: 1, Message: '加载成功', Data: { Sheets: [{ SheetName: 'Sheet1' }], Rows: testRows, Last: 2 } })
        .mockResolvedValueOnce({ LoadStatus: 1, Message: '加载成功', Data: { Rows: testRows, Last: 2 } });
      await act(async () => {
        result.current.setFilePath('/test/file.xlsx');
      });
      await act(async () => {
        await result.current.handleLoadFile();
      });

      await act(async () => {
        result.current.skipHeader();
      });

      expect(result.current.sourceColumns).toEqual([
        { id: 'src-0', label: '姓名' },
        { id: 'src-1', label: '年龄' },
        { id: 'src-2', label: '成绩' },
      ]);
    });

    it('应触发 onMappingsReset', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));

      await act(async () => {
        result.current.skipHeader();
      });

      expect(callbacks.onMappingsReset).toHaveBeenCalled();
    });

    it('应同步清空预览和错误状态', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));

      await act(async () => {
        result.current.skipHeader();
      });

      expect(callbacks.onPreviewReset).toHaveBeenCalledOnce();
      expect(callbacks.onErrorReset).toHaveBeenCalledOnce();
    });

    it('应显示成功提示', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));

      await act(async () => {
        result.current.skipHeader();
      });

      expect(mockShowToast).toHaveBeenCalledWith('success', '已跳过');
    });
  });

  describe('confirmHeader', () => {
    it('成功时应设置 isHeaderConfirmed 为 true', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));

      await act(async () => {
        result.current.setFilePath('/test/file.xlsx');
      });

      mockSafeCallParse.mockResolvedValueOnce({ Status: 1 });

      await act(async () => {
        await result.current.confirmHeader();
      });

      expect(result.current.isHeaderConfirmed).toBe(true);
      expect(callbacks.onMappingsReset).toHaveBeenCalledOnce();
      expect(callbacks.onPreviewReset).toHaveBeenCalledOnce();
      expect(callbacks.onErrorReset).toHaveBeenCalledOnce();
      expect(mockShowToast).toHaveBeenCalledWith('success', '表头已确认');
    });

    it('filePath 为空时应提示错误', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));

      await act(async () => {
        await result.current.confirmHeader();
      });

      expect(result.current.isHeaderConfirmed).toBe(false);
      expect(mockShowToast).toHaveBeenCalledWith('error', '请先选择源文件');
    });

    it('失败时应显示错误提示且 isHeaderConfirmed 保持 false', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));

      await act(async () => {
        result.current.setFilePath('/test/file.xlsx');
      });

      mockSafeCallParse.mockResolvedValueOnce({ Status: 0, Message: '设置失败' });

      await act(async () => {
        await result.current.confirmHeader();
      });

      expect(result.current.isHeaderConfirmed).toBe(false);
      expect(mockShowToast).toHaveBeenCalledWith('error', '设置失败');
    });

    it('IPC 异常时应显示错误提示且 isHeaderConfirmed 保持 false', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));

      await act(async () => {
        result.current.setFilePath('/test/file.xlsx');
      });

      mockSafeCallParse.mockRejectedValueOnce(new Error('IPC 通信失败'));

      await act(async () => {
        await result.current.confirmHeader();
      });

      expect(result.current.isHeaderConfirmed).toBe(false);
      expect(mockShowToast).toHaveBeenCalledWith('error', 'IPC 通信失败');
    });

    it('dataRowStart 小于 headerRowEnd+1 时应自动修正', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));

      await act(async () => {
        result.current.setFilePath('/test/file.xlsx');
      });

      mockSafeCallParse.mockResolvedValueOnce({ Status: 1 });

      await act(async () => {
        result.current.setHeaderRowEnd(2);
        result.current.setDataRowStart(1);
      });

      await act(async () => {
        await result.current.confirmHeader();
      });

      expect(result.current.dataRowStart).toBe(3);
    });

    it('dataRowStart 已合理时确认表头不应覆盖', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));

      await act(async () => {
        result.current.setFilePath('/test/file.xlsx');
      });

      mockSafeCallParse.mockResolvedValueOnce({ Status: 1 });

      await act(async () => {
        result.current.setHeaderRowEnd(2);
        result.current.setDataRowStart(5);
      });

      await act(async () => {
        await result.current.confirmHeader();
      });

      expect(result.current.dataRowStart).toBe(5);
    });

    it('已确认后修改表头行应使旧确认和相关状态失效', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));
      const testRows: ExcelRow[] = [
        { DataList: ['原始列A', '原始列B'], Index: 0 },
        { DataList: ['姓名', '年龄'], Index: 1 },
        { DataList: ['张三', '20'], Index: 2 },
      ];

      mockSafeCallParse
        .mockResolvedValueOnce({
          LoadStatus: 1,
          Message: '加载成功',
          Data: { Sheets: [{ SheetName: 'Sheet1' }], Rows: testRows, Last: 3 },
        })
        .mockResolvedValueOnce({
          LoadStatus: 1,
          Message: '加载成功',
          Data: { Rows: testRows, Last: 3 },
        });

      await act(async () => {
        result.current.setFilePath('/test/file.xlsx');
      });
      await act(async () => {
        await result.current.handleLoadFile();
      });

      await act(async () => {
        result.current.setHeaderRowStart(1);
        result.current.setHeaderRowEnd(1);
      });

      mockSafeCallParse.mockResolvedValueOnce({ Status: 1 });
      await act(async () => {
        await result.current.confirmHeader();
      });

      expect(result.current.sourceColumns).toEqual([
        { id: 'src-0', label: '姓名' },
        { id: 'src-1', label: '年龄' },
      ]);

      callbacks.onMappingsReset.mockClear();
      callbacks.onPreviewReset.mockClear();
      callbacks.onErrorReset.mockClear();

      await act(async () => {
        result.current.setHeaderRowStart(0);
      });

      expect(result.current.isHeaderConfirmed).toBe(false);
      expect(result.current.sourceColumns).toEqual([
        { id: 'src-0', label: '原始列A/姓名' },
        { id: 'src-1', label: '原始列B/年龄' },
      ]);
      expect(callbacks.onMappingsReset).toHaveBeenCalledOnce();
      expect(callbacks.onPreviewReset).toHaveBeenCalledOnce();
      expect(callbacks.onErrorReset).toHaveBeenCalledOnce();
    });
  });

  describe('handleSheetChange', () => {
    it('切换工作表时应重置旧表头和数据起始配置', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));
      const nextRows: ExcelRow[] = [
        { DataList: ['订单号', '金额'], Index: 0 },
        { DataList: ['A001', '100'], Index: 1 },
      ];

      await act(async () => {
        result.current.setFilePath('/test/file.xlsx');
        result.current.setHeaderRowStart(3);
        result.current.setHeaderRowEnd(4);
        result.current.setDataRowStart(7);
      });

      mockSafeCallParse.mockResolvedValueOnce({ Status: 1 });
      await act(async () => {
        await result.current.confirmHeader();
      });

      callbacks.onMappingsReset.mockClear();
      callbacks.onSlotConfigsReset.mockClear();
      callbacks.onPreviewReset.mockClear();
      callbacks.onErrorReset.mockClear();

      mockSafeCallParse.mockResolvedValueOnce({
        LoadStatus: 1,
        Message: '加载成功',
        Data: { Rows: nextRows, Last: 12 },
      });

      await act(async () => {
        await result.current.handleSheetChange(1, false);
      });

      expect(result.current.currentSheetIndex).toBe(1);
      expect(result.current.headerRowStart).toBe(0);
      expect(result.current.headerRowEnd).toBe(0);
      expect(result.current.dataRowStart).toBe(1);
      expect(result.current.isHeaderConfirmed).toBe(false);
      expect(result.current.isSheetLoaded).toBe(true);
      expect(result.current.rows).toEqual(nextRows);
      expect(callbacks.onMappingsReset).toHaveBeenCalledOnce();
      expect(callbacks.onSlotConfigsReset).toHaveBeenCalledOnce();
      expect(callbacks.onPreviewReset).toHaveBeenCalledOnce();
      expect(callbacks.onErrorReset).toHaveBeenCalledOnce();
    });
  });

  describe('recommendations', () => {
    it('加载源文件后应自动推荐表头和数据起始行', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));
      const rows: ExcelRow[] = [
        { DataList: ['', ''], Index: 0 },
        { DataList: ['学生姓名', '身份证号'], Index: 1 },
        { DataList: ['张三', '440101200001011234'], Index: 2 },
      ];

      await act(async () => {
        result.current.setFilePath('/test/source.xlsx');
      });

      mockSafeCallParse
        .mockResolvedValueOnce({
          LoadStatus: 1,
          Message: '加载成功',
          Data: { Sheets: [{ SheetName: 'Sheet1' }] },
        })
        .mockResolvedValueOnce({
          LoadStatus: 1,
          Message: '加载成功',
          Data: { Rows: rows, Last: rows.length },
        });

      await act(async () => {
        await result.current.handleLoadFile();
      });

      expect(result.current.headerRowStart).toBe(1);
      expect(result.current.headerRowEnd).toBe(1);
      expect(result.current.dataRowStart).toBe(2);
    });

    it('加载源文件后应先按推荐表头展示源字段', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));
      const rows: ExcelRow[] = [
        { DataList: ['学生信息采集模板', '', ''], Index: 0 },
        { DataList: ['姓名', '班级', '身份证号'], Index: 1 },
        { DataList: ['张三', '一班', '440101200001011234'], Index: 2 },
      ];

      await act(async () => {
        result.current.setFilePath('/test/source.xlsx');
      });

      mockSafeCallParse
        .mockResolvedValueOnce({
          LoadStatus: 1,
          Message: '加载成功',
          Data: { Sheets: [{ SheetName: 'Sheet1' }] },
        })
        .mockResolvedValueOnce({
          LoadStatus: 1,
          Message: '加载成功',
          Data: { Rows: rows, Last: rows.length },
        });

      await act(async () => {
        await result.current.handleLoadFile();
      });

      expect(result.current.isHeaderConfirmed).toBe(false);
      expect(result.current.sourceColumns).toEqual([
        { id: 'src-0', label: '姓名' },
        { id: 'src-1', label: '班级' },
        { id: 'src-2', label: '身份证号' },
      ]);
    });

    it('上传模板后应自动推荐模板表头范围', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));

      mockSafeCallParse.mockResolvedValueOnce({
        LoadStatus: 1,
        FilePath: '/test/template.xlsx',
        Message: '模板加载成功',
        Template: {
          Code: '模板1',
          FilePath: '/test/template.xlsx',
          Sheets: [
            {
              SheetName: '模板1',
              Count_Columns: 3,
              Count_Lines: 2,
              Rows: [
                { I: 0, R: [{ D: '基础信息', I: 0 }, { D: '基础信息', I: 1 }, { D: '成绩', I: 2 }] },
                { I: 1, R: [{ D: '姓名', I: 0 }, { D: '班级', I: 1 }, { D: '分数', I: 2 }] },
              ],
            },
          ],
        },
      });

      await act(async () => {
        await result.current.handleUploadTemplate();
      });

      expect(result.current.templateHeaderRowStart).toBe(0);
      expect(result.current.templateHeaderRowEnd).toBe(1);
    });
  });

  describe('handleImport', () => {
    it('重新选择源文件时应重置当前工作表和 last 游标', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));
      const initialRows: ExcelRow[] = [
        { DataList: ['姓名', '年龄'], Index: 0 },
        { DataList: ['张三', '20'], Index: 1 },
      ];

      await act(async () => {
        result.current.setFilePath('/test/original.xlsx');
      });

      mockSafeCallParse
        .mockResolvedValueOnce({
          LoadStatus: 1,
          Message: '加载成功',
          Data: { Sheets: [{ SheetName: 'Sheet1' }, { SheetName: 'Sheet2' }] },
        })
        .mockResolvedValueOnce({
          LoadStatus: 1,
          Message: '加载成功',
          Data: { Rows: initialRows, Last: 9 },
        });

      await act(async () => {
        await result.current.loadSheetData('/test/original.xlsx', 1);
      });

      await act(async () => {
        result.current.setHeaderRowStart(2);
        result.current.setHeaderRowEnd(3);
        result.current.setDataRowStart(6);
      });

      callbacks.onMappingsReset.mockClear();
      callbacks.onSlotConfigsReset.mockClear();
      callbacks.onPreviewReset.mockClear();
      callbacks.onErrorReset.mockClear();

      mockSafeCallParse.mockResolvedValueOnce({
        SelectStatus: 1,
        FilePath: '/test/new.xlsx',
      });

      await act(async () => {
        await result.current.handleImport();
      });

      expect(result.current.filePath).toBe('/test/new.xlsx');
      expect(result.current.currentSheetIndex).toBe(0);
      expect(result.current.last).toBe(0);
      expect(result.current.sheets).toEqual([]);
      expect(result.current.rows).toEqual([]);
      expect(result.current.headerRowStart).toBe(0);
      expect(result.current.headerRowEnd).toBe(0);
      expect(result.current.dataRowStart).toBe(1);
      expect(result.current.isSheetLoaded).toBe(false);
      expect(result.current.isHeaderConfirmed).toBe(false);
      expect(callbacks.onMappingsReset).toHaveBeenCalledOnce();
      expect(callbacks.onSlotConfigsReset).toHaveBeenCalledOnce();
      expect(callbacks.onPreviewReset).toHaveBeenCalledOnce();
      expect(callbacks.onErrorReset).toHaveBeenCalledOnce();
    });
  });

  describe('handleLoadFile', () => {
    it('刷新成功后应使旧表头确认和映射相关状态失效', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));
      const confirmSpy = vi.spyOn(window, 'confirm').mockReturnValue(true);
      const initialRows: ExcelRow[] = [
        { DataList: ['姓名', '班级'], Index: 0 },
        { DataList: ['张三', '一班'], Index: 1 },
      ];
      const refreshedRows: ExcelRow[] = [
        { DataList: ['学生信息采集模板', '', ''], Index: 0 },
        { DataList: ['姓名', '身份证号', '班级'], Index: 1 },
        { DataList: ['李四', '440101200001011234', '二班'], Index: 2 },
      ];

      await act(async () => {
        result.current.setFilePath('/test/source.xlsx');
      });

      mockSafeCallParse
        .mockResolvedValueOnce({
          LoadStatus: 1,
          Message: '加载成功',
          Data: { Sheets: [{ SheetName: 'Sheet1' }] },
        })
        .mockResolvedValueOnce({
          LoadStatus: 1,
          Message: '加载成功',
          Data: { Rows: initialRows, Last: initialRows.length },
        });

      await act(async () => {
        await result.current.handleLoadFile();
      });

      mockSafeCallParse.mockResolvedValueOnce({ Status: 1 });
      await act(async () => {
        await result.current.confirmHeader();
      });

      callbacks.onMappingsReset.mockClear();
      callbacks.onSlotConfigsReset.mockClear();
      callbacks.onPreviewReset.mockClear();
      callbacks.onErrorReset.mockClear();

      mockSafeCallParse
        .mockResolvedValueOnce({
          LoadStatus: 1,
          Message: '加载成功',
          Data: { Sheets: [{ SheetName: 'Sheet1' }] },
        })
        .mockResolvedValueOnce({
          LoadStatus: 1,
          Message: '加载成功',
          Data: { Rows: refreshedRows, Last: refreshedRows.length },
        });

      await act(async () => {
        await result.current.handleLoadFile();
      });

      expect(confirmSpy).toHaveBeenCalledOnce();
      expect(result.current.isHeaderConfirmed).toBe(false);
      expect(result.current.headerRowStart).toBe(1);
      expect(result.current.headerRowEnd).toBe(1);
      expect(result.current.dataRowStart).toBe(2);
      expect(result.current.sourceColumns).toEqual([
        { id: 'src-0', label: '姓名' },
        { id: 'src-1', label: '身份证号' },
        { id: 'src-2', label: '班级' },
      ]);
      expect(callbacks.onMappingsReset).toHaveBeenCalledOnce();
      expect(callbacks.onSlotConfigsReset).toHaveBeenCalledOnce();
      expect(callbacks.onPreviewReset).toHaveBeenCalledOnce();
      expect(callbacks.onErrorReset).toHaveBeenCalledOnce();

      confirmSpy.mockRestore();
    });
  });

  describe('template flow', () => {
    it('上传模板后应保留全部模板工作表并默认选中第一张', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));

      mockSafeCallParse.mockResolvedValueOnce({
        LoadStatus: 1,
        FilePath: '/test/template.xlsx',
        Message: '模板加载成功',
        Template: {
          Code: '模板1',
          FilePath: '/test/template.xlsx',
          Sheets: [
            {
              SheetName: '模板1',
              Count_Columns: 2,
              Count_Lines: 2,
              Rows: [
                { I: 0, R: [{ D: '姓名', I: 0 }, { D: '班级', I: 1 }] },
                { I: 1, R: [{ D: '', I: 0 }, { D: '', I: 1 }] },
              ],
            },
            {
              SheetName: '模板2',
              Count_Columns: 1,
              Count_Lines: 1,
              Rows: [
                { I: 0, R: [{ D: '学号', I: 0 }] },
              ],
            },
          ],
        },
      });

      await act(async () => {
        await result.current.handleUploadTemplate();
      });

      expect(result.current.templatePath).toBe('/test/template.xlsx');
      expect(result.current.templateSheets.map((sheet) => sheet.SheetName)).toEqual(['模板1', '模板2']);
      expect(result.current.currentTemplateSheetIndex).toBe(0);
      expect(result.current.templateRows).toEqual([
        { Index: 0, DataList: ['姓名', '班级'] },
        { Index: 1, DataList: ['', ''] },
      ]);
      expect(callbacks.onMappingsReset).toHaveBeenCalledOnce();
      expect(callbacks.onSlotConfigsReset).toHaveBeenCalledOnce();
      expect(callbacks.onPreviewReset).toHaveBeenCalledOnce();
      expect(callbacks.onErrorReset).toHaveBeenCalledOnce();
    });

    it('切换模板工作表后应使旧模板表头和映射配置失效', async () => {
      const callbacks = createCallbacks();
      const { result } = renderHook(() => useWorkbookState(callbacks));
      const confirmSpy = vi.spyOn(window, 'confirm').mockReturnValue(true);

      mockSafeCallParse
        .mockResolvedValueOnce({
          LoadStatus: 1,
          FilePath: '/test/template.xlsx',
          Message: '模板加载成功',
          Template: {
            Code: '模板1',
            FilePath: '/test/template.xlsx',
            Sheets: [
              {
                SheetName: '模板1',
                Count_Columns: 1,
                Count_Lines: 1,
                Rows: [{ I: 0, R: [{ D: '姓名', I: 0 }] }],
              },
              {
                SheetName: '模板2',
                Count_Columns: 1,
                Count_Lines: 1,
                Rows: [{ I: 0, R: [{ D: '学号', I: 0 }] }],
              },
            ],
          },
        })
        .mockResolvedValueOnce({ Status: 1 });

      await act(async () => {
        await result.current.handleUploadTemplate();
      });

      await act(async () => {
        await result.current.confirmTemplateHeader();
      });

      callbacks.onMappingsReset.mockClear();
      callbacks.onSlotConfigsReset.mockClear();
      callbacks.onPreviewReset.mockClear();
      callbacks.onErrorReset.mockClear();

      await act(async () => {
        result.current.handleTemplateSheetChange(1);
      });

      expect(result.current.currentTemplateSheetIndex).toBe(1);
      expect(result.current.templateRows).toEqual([{ Index: 0, DataList: ['学号'] }]);
      expect(result.current.templateHeaderRowStart).toBe(0);
      expect(result.current.templateHeaderRowEnd).toBe(0);
      expect(result.current.isTemplateHeaderConfirmed).toBe(false);
      expect(result.current.targetColumns).toEqual([]);
      expect(callbacks.onMappingsReset).toHaveBeenCalledOnce();
      expect(callbacks.onSlotConfigsReset).toHaveBeenCalledOnce();
      expect(callbacks.onPreviewReset).toHaveBeenCalledOnce();
      expect(callbacks.onErrorReset).toHaveBeenCalledOnce();
      expect(confirmSpy).toHaveBeenCalledOnce();
      confirmSpy.mockRestore();
    });
  });
});
