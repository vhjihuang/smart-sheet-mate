import { describe, expect, it } from 'vitest';
import { normalizeWrites, type CellWrite } from '../../skills/excel-template-fill/scripts/engine';

const cell = (value: string, forceText = false): CellWrite => ({
  row: 2,
  column: 1,
  value,
  forceText,
});

describe('兜底规则：长数字按文本写入', () => {
  it('18 位身份证自动强制文本', () => {
    expect(normalizeWrites([cell('450881201001011234')])[0].forceText).toBe(true);
  });

  it('恰好 15 位纯数字生效', () => {
    expect(normalizeWrites([cell('123456789012345')])[0].forceText).toBe(true);
  });

  it('14 位数字不强制', () => {
    expect(normalizeWrites([cell('12345678901234')])[0].forceText).toBe(false);
  });

  it('带字母的学籍号不由兜底处理', () => {
    expect(normalizeWrites([cell('G450881201001011234')])[0].forceText).toBe(false);
  });

  it('已显式声明的 forceText 保持不变', () => {
    expect(normalizeWrites([cell('450881201001011234', true)])[0].forceText).toBe(true);
  });

  it('只补 forceText，不改值、行、列', () => {
    const [result] = normalizeWrites([cell('450881201001011234')]);
    expect(result.value).toBe('450881201001011234');
    expect(result.row).toBe(2);
    expect(result.column).toBe(1);
  });
});
