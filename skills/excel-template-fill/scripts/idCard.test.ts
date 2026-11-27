import { describe, expect, it } from 'vitest';
import { maskValue, parseIdCard } from './idCard';

const ID = '450881201206237414';

describe('maskValue', () => {
  it('身份证只保留首三末四', () => {
    expect(maskValue(ID)).toBe('450****7414');
  });

  it('学籍号保留前缀与末四位', () => {
    expect(maskValue(`G${ID}`)).toBe('G450****7414');
  });

  it('手机号只保留首三末四', () => {
    expect(maskValue('13812345678')).toBe('138****5678');
  });

  it('姓名等普通字段原样返回', () => {
    expect(maskValue('张三')).toBe('张三');
  });

  it('脱敏后不再包含完整证件号', () => {
    expect(maskValue(ID)).not.toContain(ID);
  });
});

describe('parseIdCard', () => {
  it('解析出生日期、性别与校验位', () => {
    const derived = parseIdCard(ID, 4, new Date('2026-11-23T00:00:00'));
    expect(derived).not.toBeNull();
    expect(derived?.birthDate).toBe('2012-06-23');
    expect(derived?.birthCompact).toBe('20120623');
    expect(derived?.gender).toBe('男');
    expect(derived?.checksumValid).toBe(true);
    expect(derived?.column).toBe(4);
  });

  it('生日未到时年龄减一', () => {
    expect(parseIdCard(ID, 1, new Date('2026-01-01T00:00:00'))?.age).toBe(13);
    expect(parseIdCard(ID, 1, new Date('2026-11-23T00:00:00'))?.age).toBe(14);
  });

  it('校验位错误会被标出', () => {
    expect(parseIdCard('450881201206237410', 1)?.checksumValid).toBe(false);
  });

  it('格式不符返回 null，不做猜测', () => {
    expect(parseIdCard('45088120120623', 1)).toBeNull();
    expect(parseIdCard('', 1)).toBeNull();
  });
});
