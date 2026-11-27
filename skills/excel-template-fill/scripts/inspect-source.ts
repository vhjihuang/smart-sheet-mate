/**
 * 读取源数据文件，输出结构化事实，供 Agent 判断表头行、列映射与派生数据。
 *
 * 只输出事实：Sheet、行原始文本（分页）、列字母、脱敏样例、表头候选、列形状。
 * 不认定表头、不推断字段含义——那些交给 Agent。
 *
 * 运行前需 `npm run electron:compile`。
 * 用法：node dist-electron/skills/excel-template-fill/scripts/inspect-source.js \
 *        --path <源文件> [--sheet 1] [--offset 0] [--limit 500]
 */
import * as fs from 'node:fs/promises';
import * as path from 'node:path';
import XLSX from 'xlsx';
import { maskValue, parseIdCard, type IdCardDerived } from './idCard';

const DEFAULT_LIMIT = 500;
const MAX_LIMIT = 2000;
const MIN_HEADER_CELLS = 2;
const MAX_HEADER_TEXT_LENGTH = 20;
const SAMPLE_COUNT = 3;

interface SourceArgs {
  path: string;
  sheet: number;
  offset: number;
  limit: number;
}

const parseArgs = (argv: string[]): SourceArgs => {
  const args: SourceArgs = { path: '', sheet: 0, offset: 0, limit: DEFAULT_LIMIT };
  for (let index = 0; index < argv.length; index += 1) {
    const current = argv[index];
    if (current === '--path') args.path = argv[++index] ?? '';
    else if (current === '--sheet') args.sheet = Number(argv[++index] ?? 0);
    else if (current === '--offset') args.offset = Math.max(0, Number(argv[++index] ?? 0));
    else if (current === '--limit') args.limit = Number(argv[++index] ?? DEFAULT_LIMIT);
    else if (!current.startsWith('--') && !args.path) args.path = current;
  }
  args.limit = Math.min(Math.max(1, args.limit), MAX_LIMIT);
  return args;
};

interface RowView {
  row: number;
  cells: string[];
  /** 本地按国标解析出的身份证派生结果，Agent 直接使用，无需原号码 */
  derived: IdCardDerived[];
}

const collectAllRows = (worksheet: XLSX.WorkSheet): RowView[] => {
  const raw = XLSX.utils.sheet_to_json<unknown[]>(worksheet, { header: 1, raw: false, defval: '' });
  const rows: RowView[] = [];
  for (let index = 0; index < raw.length; index += 1) {
    const texts = (raw[index] ?? []).map((cell) => (cell == null ? '' : String(cell).trim()));
    if (!texts.some((text) => text !== '')) continue;

    const derived: IdCardDerived[] = [];
    const cells = texts.map((text, colIndex) => {
      const parsed = parseIdCard(text, colIndex + 1);
      if (parsed) derived.push(parsed);
      return maskValue(text);
    });
    rows.push({ row: index + 1, cells, derived });
  }
  return rows;
};

/** 多列短文本横排的行，可能是表头；仅作候选 */
const collectHeaderCandidates = (rows: RowView[]): number[] => rows
  .filter((item) => {
    const nonEmpty = item.cells.filter((text) => text !== '');
    if (nonEmpty.length < MIN_HEADER_CELLS) return false;
    return nonEmpty.every((text) => text.length <= MAX_HEADER_TEXT_LENGTH);
  })
  .map((item) => item.row);

interface ColumnView {
  col: number;
  letter: string;
  label: string | null;
  samples: string[];
  /** 列形状属于事实，不是字段类型结论 */
  shape: {
    maxLength: number;
    digitsOnly: boolean;
    empty: boolean;
  };
}

const collectColumns = (rows: RowView[], headerCandidates: number[]): ColumnView[] => {
  const headerRow = headerCandidates.length > 0 ? headerCandidates[0] : null;
  const headerCells = rows.find((item) => item.row === headerRow)?.cells ?? [];

  const maxCols = rows.reduce((max, item) => Math.max(max, item.cells.length), 0);
  const columns: ColumnView[] = [];
  for (let colIndex = 0; colIndex < maxCols; colIndex += 1) {
    const values: string[] = [];
    for (const item of rows) {
      if (item.row === headerRow) continue;
      const text = item.cells[colIndex];
      if (!text) continue;
      values.push(text);
    }
    const label = headerCells[colIndex] ? headerCells[colIndex] : null;
    columns.push({
      col: colIndex + 1,
      letter: XLSX.utils.encode_col(colIndex),
      label,
      samples: values.slice(0, SAMPLE_COUNT).map(maskValue),
      shape: {
        maxLength: values.reduce((max, text) => Math.max(max, text.length), 0),
        digitsOnly: values.length > 0 && values.every((text) => /^\d+$/.test(text)),
        empty: values.length === 0,
      },
    });
  }
  return columns;
};

interface SheetView {
  index: number;
  name: string;
  dimension: string | null;
  rows: RowView[];
  rowTotal: number;
  truncated: boolean;
  nextOffset: number | null;
  headerCandidates: number[];
  columns: ColumnView[];
}

const inspectSheet = (workbook: XLSX.WorkBook, sheetIndex: number, offset: number, limit: number): SheetView => {
  const name = workbook.SheetNames[sheetIndex];
  if (!name) throw new Error(`Sheet 序号 ${sheetIndex + 1} 不存在`);
  const worksheet = workbook.Sheets[name];
  const allRows = collectAllRows(worksheet);
  const rows = allRows.slice(offset, offset + limit);
  const headerCandidates = collectHeaderCandidates(allRows);
  const reachedEnd = offset + rows.length >= allRows.length;
  return {
    index: sheetIndex + 1,
    name,
    dimension: worksheet['!ref'] ?? null,
    rows,
    rowTotal: allRows.length,
    truncated: !reachedEnd,
    nextOffset: reachedEnd ? null : offset + rows.length,
    headerCandidates,
    columns: collectColumns(allRows, headerCandidates),
  };
};

const main = async (): Promise<void> => {
  const args = parseArgs(process.argv.slice(2));
  if (!args.path) throw new Error('缺少 --path <源文件>');

  const filePath = path.resolve(args.path);
  const format = path.extname(filePath).slice(1).toLowerCase();
  if (!['xls', 'xlsx', 'csv'].includes(format)) {
    throw new Error(`不支持的格式：.${format}，仅支持 .xls/.xlsx/.csv`);
  }

  const buffer = await fs.readFile(filePath);
  const workbook = XLSX.read(buffer, { type: 'buffer', cellDates: true, cellNF: true });
  const sheetNames = workbook.SheetNames.slice();
  const indexes = args.sheet > 0 ? [args.sheet - 1] : sheetNames.map((_, index) => index);
  const sheets = indexes.map((index) => inspectSheet(workbook, index, args.offset, args.limit));

  process.stdout.write(`${JSON.stringify({
    ok: true,
    path: filePath,
    format,
    offset: args.offset,
    limit: args.limit,
    sheetNames,
    sheets,
    note: '身份证与电话号码在 rows 与 samples 中均已脱敏；身份证解析结果在 rows[].derived，可直接用于派生列。写入身份证、电话等敏感列时必须使用 fromSource 引用，不要写字面值。',
  }, null, 2)}\n`);
};

main().catch((error: unknown) => {
  process.stdout.write(`${JSON.stringify({
    ok: false,
    error: error instanceof Error ? error.message : String(error),
  }, null, 2)}\n`);
  process.exitCode = 1;
});
