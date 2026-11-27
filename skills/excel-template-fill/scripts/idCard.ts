/**
 * 身份证与电话号码的脱敏、身份证解析。
 *
 * 只有这两类字段按约定脱敏；解析规则来自国家标准 GB 11643，
 * 属于固定算法，不是业务规则。
 */

const CHECKSUM_WEIGHTS = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2];
const CHECKSUM_CODES = ['1', '0', 'X', '9', '8', '7', '6', '5', '4', '3', '2'];

export interface IdCardDerived {
  column: number;
  birthDate: string;
  birthCompact: string;
  gender: '男' | '女';
  age: number;
  checksumValid: boolean;
}

/** 只对身份证、电话号码脱敏；其余字段原样返回 */
export const maskValue = (text: string): string => {
  const value = text.trim();
  if (/^1\d{10}$/.test(value)) return `${value.slice(0, 3)}****${value.slice(-4)}`;
  if (/^\d{15}$/.test(value)) return `${value.slice(0, 3)}****${value.slice(-4)}`;
  if (/^\d{17}[\dXx]$/.test(value)) return `${value.slice(0, 3)}****${value.slice(-4)}`;
  // 学籍号：字母前缀 + 身份证号
  if (/^[A-Za-z]\d{17}[\dXx]$/.test(value)) return `${value.slice(0, 4)}****${value.slice(-4)}`;
  return value;
};

export const idCardChecksum = (body: string): string => {
  let sum = 0;
  for (let index = 0; index < 17; index += 1) sum += Number(body[index]) * CHECKSUM_WEIGHTS[index];
  return CHECKSUM_CODES[sum % 11];
};

/** 按 GB 11643 解析身份证；格式不符返回 null，不做猜测 */
export const parseIdCard = (text: string, column: number, now: Date = new Date()): IdCardDerived | null => {
  const match = /^(\d{17})([\dXx])$/.exec(text.trim());
  if (!match) return null;
  const body = match[1];
  const birth = body.slice(6, 14);
  const year = Number(birth.slice(0, 4));
  const month = Number(birth.slice(4, 6));
  const day = Number(birth.slice(6, 8));
  if (year < 1900 || year > 2100 || month < 1 || month > 12 || day < 1 || day > 31) return null;

  let age = now.getFullYear() - year;
  const beforeBirthday = now.getMonth() + 1 < month
    || (now.getMonth() + 1 === month && now.getDate() < day);
  if (beforeBirthday) age -= 1;

  return {
    column,
    birthDate: `${birth.slice(0, 4)}-${birth.slice(4, 6)}-${birth.slice(6, 8)}`,
    birthCompact: birth,
    gender: Number(body[16]) % 2 === 1 ? '男' : '女',
    age,
    checksumValid: idCardChecksum(body) === match[2].toUpperCase(),
  };
};
