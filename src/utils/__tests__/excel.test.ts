import { describe, it, expect } from 'vitest';
import {
  parseSourceColumns,
  parseTargetColumnsFromRows,
  recommendSourceLayout,
  recommendTemplateHeaderRange,
  getColumnLabel,
  getLeafColumns,
} from '@/utils/excel';
import type { ExcelRow, TargetColumn } from '@/types';

describe('excel 工具函数', () => {
  describe('parseSourceColumns', () => {
    it('空行数据应返回空数组', () => {
      expect(parseSourceColumns([], 0, 0)).toEqual([]);
    });

    it('start > end 时应返回空数组', () => {
      const rows: ExcelRow[] = [
        { DataList: ['姓名', '年龄'], Index: 0 },
      ];
      expect(parseSourceColumns(rows, 5, 2)).toEqual([]);
    });

    it('单行表头应正确解析', () => {
      const rows: ExcelRow[] = [
        { DataList: ['姓名', '年龄', '成绩'], Index: 0 },
        { DataList: ['张三', '20', '90'], Index: 1 },
      ];
      const result = parseSourceColumns(rows, 0, 0);
      expect(result).toEqual([
        { id: 'src-0', label: '姓名' },
        { id: 'src-1', label: '年龄' },
        { id: 'src-2', label: '成绩' },
      ]);
    });

    it('多行表头应保留更真实的层级路径', () => {
      const rows: ExcelRow[] = [
        { DataList: ['基本信息', '基本信息', '成绩'], Index: 0 },
        { DataList: ['姓名', '年龄', '分数'], Index: 1 },
      ];
      const result = parseSourceColumns(rows, 0, 1);
      expect(result[0].label).toBe('基本信息/姓名');
      expect(result[1].label).toBe('基本信息/年龄');
      expect(result[2].label).toBe('成绩/分数');
    });

    it('合并填充导致的连续重复标签应被压缩', () => {
      const rows: ExcelRow[] = [
        { DataList: ['编号', '基本信息', '基本信息'], Index: 0 },
        { DataList: ['编号', '姓名', '年龄'], Index: 1 },
      ];
      const result = parseSourceColumns(rows, 0, 1);
      expect(result).toEqual([
        { id: 'src-0', label: '编号' },
        { id: 'src-1', label: '基本信息/姓名' },
        { id: 'src-2', label: '基本信息/年龄' },
      ]);
    });

    it('空单元格应使用列号作为默认标签', () => {
      const rows: ExcelRow[] = [
        { DataList: ['姓名', '', '成绩'], Index: 0 },
      ];
      const result = parseSourceColumns(rows, 0, 0);
      expect(result[1].label).toBe('列2');
    });
  });

  describe('parseTargetColumnsFromRows', () => {
    it('单行模板表头应返回扁平列', () => {
      const rows: ExcelRow[] = [
        { DataList: ['姓名', '年龄'], Index: 0 },
      ];

      expect(parseTargetColumnsFromRows(rows, 0, 0)).toEqual([
        { id: 'col-0', label: '姓名' },
        { id: 'col-1', label: '年龄' },
      ]);
    });

    it('多行模板表头应生成真实树形结构', () => {
      const rows: ExcelRow[] = [
        { DataList: ['编号', '基本信息', '基本信息', '成绩'], Index: 0 },
        { DataList: ['编号', '姓名', '年龄', '分数'], Index: 1 },
      ];

      expect(parseTargetColumnsFromRows(rows, 0, 1)).toEqual([
        { id: 'col-0', label: '编号' },
        {
          id: 'group-1-0',
          label: '基本信息',
          isGroup: true,
          children: [
            { id: 'col-1', label: '姓名' },
            { id: 'col-2', label: '年龄' },
          ],
        },
        {
          id: 'group-3-0',
          label: '成绩',
          isGroup: true,
          children: [
            { id: 'col-3', label: '分数' },
          ],
        },
      ]);
    });
  });

  describe('recommendSourceLayout', () => {
    it('标题行不应被吞进表头范围', () => {
      const rows: ExcelRow[] = [
        { DataList: ['某某学校学生信息汇总表', ''], Index: 0 },
        { DataList: ['学生姓名', '身份证号'], Index: 1 },
        { DataList: ['张三', '440101200001011234'], Index: 2 },
      ];

      expect(recommendSourceLayout(rows)).toEqual({
        headerStart: 1,
        headerEnd: 1,
        dataStart: 2,
      });
    });

    it('重复填充的标题行不应压过真实表头', () => {
      const rows: ExcelRow[] = [
        { DataList: ['学生信息采集模板', '学生信息采集模板', '学生信息采集模板'], Index: 0 },
        { DataList: ['姓名', '班级', '备注'], Index: 1 },
        { DataList: ['张三', '一班', '转学生'], Index: 2 },
      ];

      expect(recommendSourceLayout(rows)).toEqual({
        headerStart: 1,
        headerEnd: 1,
        dataStart: 2,
      });
    });

    it('应推荐首个非空表头和后续数据起始行', () => {
      const rows: ExcelRow[] = [
        { DataList: ['', ''], Index: 0 },
        { DataList: ['学生姓名', '身份证号'], Index: 1 },
        { DataList: ['张三', '440101200001011234'], Index: 2 },
      ];

      expect(recommendSourceLayout(rows)).toEqual({
        headerStart: 1,
        headerEnd: 1,
        dataStart: 2,
      });
    });

    it('标题后夹空行时仍应识别后续表头', () => {
      const rows: ExcelRow[] = [
        { DataList: ['学生信息汇总表'], Index: 0 },
        { DataList: ['', ''], Index: 1 },
        { DataList: ['姓名', '班级', '身份证号'], Index: 2 },
        { DataList: ['张三', '一班', '440101200001011234'], Index: 3 },
      ];

      expect(recommendSourceLayout(rows)).toEqual({
        headerStart: 2,
        headerEnd: 2,
        dataStart: 3,
      });
    });

    it('分组表头应默认推荐双行表头', () => {
      const rows: ExcelRow[] = [
        { DataList: ['基本信息', '基本信息', '成绩'], Index: 0 },
        { DataList: ['姓名', '年龄', '分数'], Index: 1 },
        { DataList: ['张三', '12', '95'], Index: 2 },
      ];

      expect(recommendSourceLayout(rows)).toEqual({
        headerStart: 0,
        headerEnd: 1,
        dataStart: 2,
      });
    });

    it('表头后的说明行不应被识别为数据起始行', () => {
      const rows: ExcelRow[] = [
        { DataList: ['姓名', '班级', '身份证号'], Index: 0 },
        { DataList: ['说明：身份证号需完整填写', '', ''], Index: 1 },
        { DataList: ['张三', '一班', '440101200001011234'], Index: 2 },
      ];

      expect(recommendSourceLayout(rows)).toEqual({
        headerStart: 0,
        headerEnd: 0,
        dataStart: 2,
      });
    });

    it('表头中间夹说明行时应保留前后有效表头行', () => {
      const rows: ExcelRow[] = [
        { DataList: ['基础信息', '基础信息', '联系方式'], Index: 0 },
        { DataList: ['说明：带*为必填', '', ''], Index: 1 },
        { DataList: ['姓名', '身份证号', '电话'], Index: 2 },
        { DataList: ['张三', '440101200001011234', '13800000000'], Index: 3 },
      ];

      expect(recommendSourceLayout(rows)).toEqual({
        headerStart: 0,
        headerEnd: 2,
        dataStart: 3,
      });
    });

    it('数据区重复抬头不应被识别为数据起始行', () => {
      const rows: ExcelRow[] = [
        { DataList: ['姓名', '班级'], Index: 0 },
        { DataList: ['姓名', '班级'], Index: 1 },
        { DataList: ['张三', '一班'], Index: 2 },
      ];

      expect(recommendSourceLayout(rows)).toEqual({
        headerStart: 0,
        headerEnd: 0,
        dataStart: 2,
      });
    });
  });

  describe('recommendTemplateHeaderRange', () => {
    it('模板标题行不应被吞进表头范围', () => {
      const rows: ExcelRow[] = [
        { DataList: ['学生信息采集模板', '', ''], Index: 0 },
        { DataList: ['姓名', '班级', '身份证号'], Index: 1 },
      ];

      expect(recommendTemplateHeaderRange(rows)).toEqual({
        headerStart: 1,
        headerEnd: 1,
      });
    });

    it('重复填充的模板标题行不应被误判为表头', () => {
      const rows: ExcelRow[] = [
        { DataList: ['学生信息采集模板', '学生信息采集模板', '学生信息采集模板'], Index: 0 },
        { DataList: ['姓名', '班级', '备注'], Index: 1 },
      ];

      expect(recommendTemplateHeaderRange(rows)).toEqual({
        headerStart: 1,
        headerEnd: 1,
      });
    });

    it('单行模板应推荐单行表头', () => {
      const rows: ExcelRow[] = [
        { DataList: ['姓名', '班级'], Index: 0 },
        { DataList: ['', ''], Index: 1 },
      ];

      expect(recommendTemplateHeaderRange(rows)).toEqual({
        headerStart: 0,
        headerEnd: 0,
      });
    });

    it('分组模板应推荐双行表头', () => {
      const rows: ExcelRow[] = [
        { DataList: ['基础信息', '基础信息', '成绩'], Index: 0 },
        { DataList: ['姓名', '班级', '分数'], Index: 1 },
      ];

      expect(recommendTemplateHeaderRange(rows)).toEqual({
        headerStart: 0,
        headerEnd: 1,
      });
    });

    it('模板表头中间夹说明行时应保留前后有效表头行', () => {
      const rows: ExcelRow[] = [
        { DataList: ['基础信息', '基础信息', '成绩'], Index: 0 },
        { DataList: ['说明：黄色列为必填', '', ''], Index: 1 },
        { DataList: ['姓名', '班级', '分数'], Index: 2 },
      ];

      expect(recommendTemplateHeaderRange(rows)).toEqual({
        headerStart: 0,
        headerEnd: 2,
      });
    });
  });

  describe('getColumnLabel', () => {
    it('0 应返回 A', () => {
      expect(getColumnLabel(0)).toBe('A');
    });

    it('25 应返回 Z', () => {
      expect(getColumnLabel(25)).toBe('Z');
    });

    it('26 应返回 AA', () => {
      expect(getColumnLabel(26)).toBe('AA');
    });

    it('51 应返回 AZ', () => {
      expect(getColumnLabel(51)).toBe('AZ');
    });

    it('52 应返回 BA', () => {
      expect(getColumnLabel(52)).toBe('BA');
    });

    it('701 应返回 ZZ', () => {
      expect(getColumnLabel(701)).toBe('ZZ');
    });

    it('702 应返回 AAA', () => {
      expect(getColumnLabel(702)).toBe('AAA');
    });
  });

  describe('getLeafColumns', () => {
    it('扁平列应全部返回', () => {
      const columns: TargetColumn[] = [
        { id: 'col-0', label: '姓名' },
        { id: 'col-1', label: '年龄' },
      ];
      expect(getLeafColumns(columns)).toEqual(columns);
    });

    it('嵌套列应只返回叶子节点', () => {
      const columns: TargetColumn[] = [
        {
          id: 'group-0',
          label: '基本信息',
          children: [
            { id: 'col-0', label: '姓名' },
            { id: 'col-1', label: '年龄' },
          ],
        },
        { id: 'col-2', label: '成绩' },
      ];
      const leaves = getLeafColumns(columns);
      expect(leaves.map((l) => l.id)).toEqual(['col-0', 'col-1', 'col-2']);
    });
  });
});
