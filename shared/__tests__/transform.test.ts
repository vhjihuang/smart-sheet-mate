import { describe, it, expect } from 'vitest';
import { applyStep } from '../../shared/transform';
import type { SharedTransformStep } from '../../shared/transform';

describe('ID_BIRTHDATE 转换', () => {
  it('应从 18 位身份证号提取出生日期', () => {
    const step: SharedTransformStep = {
      type: 'ID_BIRTHDATE',
      params: {},
    };
    expect(applyStep('450881201112016258', step)).toBe('2011-12-01');
    expect(applyStep('45088120111201625X', step)).toBe('2011-12-01');
  });

  it('应支持 15 位旧身份证号与自定义格式', () => {
    const step: SharedTransformStep = {
      type: 'ID_BIRTHDATE',
      params: { toFormat: 'YYYY年MM月DD日' },
    };
    expect(applyStep('450881991201625', step)).toBe('1999年12月01日');
  });

  it('非身份证号应返回空值，避免把证件号写进日期列', () => {
    const step: SharedTransformStep = {
      type: 'ID_BIRTHDATE',
      params: {},
    };
    expect(applyStep('12345', step)).toBe('');
    expect(applyStep('', step)).toBe('');
  });
});

describe('ID_AGE 转换', () => {
  it('应按月份差计算周岁并忽略具体日期', () => {
    const step: SharedTransformStep = {
      type: 'ID_AGE',
      params: { asOf: '2026-11-24' },
    };
    expect(applyStep('450881201112016258', step)).toBe('14');
    expect(applyStep('450881201112016258', { type: 'ID_AGE', params: { asOf: '2026-12-01' } }))
      .toBe('15');
  });

  it('缺少基准日期时使用当天，非法身份证返回空', () => {
    const step: SharedTransformStep = { type: 'ID_AGE', params: {} };
    expect(applyStep('450881201112016258', step)).toMatch(/^\d{2}$/);
    expect(applyStep('abc', step)).toBe('');
  });

  it('省略 params 时仍应派生，不能把身份证原值透传', () => {
    expect(applyStep('450881201206227414', { type: 'ID_BIRTHDATE' } as SharedTransformStep))
      .toBe('2012-06-22');
    expect(applyStep('450881201206227414', { type: 'ID_AGE', params: { asOf: '2026-11-25' } } as SharedTransformStep))
      .toBe('14');
    expect(applyStep('450881201206227414', { type: 'ID_AGE' } as SharedTransformStep))
      .toMatch(/^\d{2}$/);
  });
});

describe('DATE_FORMAT 转换', () => {
  it('应替换所有 MM 占位符', () => {
    const step: SharedTransformStep = {
      type: 'DATE_FORMAT',
      params: { toFormat: 'MM/DD' },
    };
    const result = applyStep('2024-01-15', step);
    expect(result).toBe('01/15');
  });

  it('应正确处理 YYYY-MM-DD 格式', () => {
    const step: SharedTransformStep = {
      type: 'DATE_FORMAT',
      params: { toFormat: 'YYYY年MM月DD日' },
    };
    const result = applyStep('2024-03-05', step);
    expect(result).toBe('2024年03月05日');
  });

  it('应正确处理 YY 短年份', () => {
    const step: SharedTransformStep = {
      type: 'DATE_FORMAT',
      params: { toFormat: 'YY/MM/DD' },
    };
    const result = applyStep('2024-01-15', step);
    expect(result).toBe('24/01/15');
  });

  it('应正确处理时间格式', () => {
    const step: SharedTransformStep = {
      type: 'DATE_FORMAT',
      params: { toFormat: 'HH:mm:ss' },
    };
    const result = applyStep('2024-01-15 14:30:45', step);
    expect(result).toBe('14:30:45');
  });

  it('应正确处理 Excel 序列号日期', () => {
    const step: SharedTransformStep = {
      type: 'DATE_FORMAT',
      params: { toFormat: 'YYYY-MM-DD' },
    };
    const result = applyStep('44927', step);
    expect(result).toMatch(/^\d{4}-\d{2}-\d{2}$/);
  });

  it('应正确处理 YYYYMMDD 格式', () => {
    const step: SharedTransformStep = {
      type: 'DATE_FORMAT',
      params: { toFormat: 'YYYY-MM-DD' },
    };
    const result = applyStep('20240305', step);
    expect(result).toBe('2024-03-05');
  });

  it('无效的 YYYYMMDD 应返回原值', () => {
    const step: SharedTransformStep = {
      type: 'DATE_FORMAT',
      params: { toFormat: 'YYYY-MM-DD' },
    };
    const result = applyStep('20241345', step);
    expect(result).toBe('20241345');
  });
});

describe('其他转换', () => {
  it('REPLACE 应替换所有匹配内容', () => {
    const step: SharedTransformStep = {
      type: 'REPLACE',
      params: { from: '身份证', to: '证件' },
    };
    expect(applyStep('身份证号/身份证', step)).toBe('证件号/证件');
  });

  it('SCORE_GRADE 应按阈值从高到低匹配', () => {
    const step: SharedTransformStep = {
      type: 'SCORE_GRADE',
      params: {
        rules: [
          { min: 90, grade: 'A' },
          { min: 80, grade: 'B' },
          { min: 60, grade: 'C' },
        ],
      },
    };
    expect(applyStep('85', step)).toBe('B');
  });

  it('ID_MASK 应保留首尾并替换中间内容', () => {
    const step: SharedTransformStep = {
      type: 'ID_MASK',
      params: { keepStart: 4, keepEnd: 2 },
    };
    expect(applyStep('450881201206237414', step)).toBe('4508************14');
    expect(applyStep('450881201206237414', { type: 'ID_MASK', params: { keepStart: 4, keepEnd: 0 } })).toBe('4508**************');
  });

  it('DATE_FORMAT 不把 4 位年份当序列号，也不把非法日期回绕', () => {
    const step: SharedTransformStep = {
      type: 'DATE_FORMAT',
      params: { toFormat: 'YYYY-MM-DD' },
    };
    expect(applyStep('2024', step)).toBe('2024');
    expect(applyStep('20240230', step)).toBe('20240230');
  });
});

describe('其他转换类型回归', () => {
  it('REPLACE 应替换所有命中内容', () => {
    const step: SharedTransformStep = {
      type: 'REPLACE',
      params: { from: '-', to: '/' },
    };

    expect(applyStep('2024-03-05', step)).toBe('2024/03/05');
  });

  it('SCORE_GRADE 应按最高命中阈值返回等级', () => {
    const step: SharedTransformStep = {
      type: 'SCORE_GRADE',
      params: {
        rules: [
          { min: 60, grade: 'C' },
          { min: 90, grade: 'A' },
          { min: 80, grade: 'B' },
        ],
      },
    };

    expect(applyStep('85', step)).toBe('B');
  });

  it('ID_MASK 应保留首尾并遮罩中间内容', () => {
    const step: SharedTransformStep = {
      type: 'ID_MASK',
      params: { keepStart: 6, keepEnd: 4 },
    };

    expect(applyStep('440102199001011234', step)).toBe('440102********1234');
  });
});
