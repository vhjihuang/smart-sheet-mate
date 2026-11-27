/**
 * 解析 Excel 模板为结构化 JSON，供 Agent 判断。
 *
 * 只输出事实：Sheet、行文本、合并、列宽、数字格式、已占用单元格、说明区候选。
 * 不判断表头、数据区或容量——那些交给 Agent。
 *
 * 运行前需 `npm run electron:compile`，编译产物在
 * dist-electron/skills/excel-template-fill/scripts/inspect-template.js
 */
import * as fs from 'node:fs/promises';
import * as path from 'node:path';
import XLSX from 'xlsx';
import { loadEngine } from './engine';

const MAX_ROWS = 200;
const MAX_TEXT_BLOCKS = 50;
const MAX_OCCUPIED_CELLS = 2000;
const TEXT_BLOCK_MIN_LENGTH = 12;

interface InspectArgs {
  path: string;
  sheet: number;
}

const parseArgs = (argv: string[]): InspectArgs => {
  const args: InspectArgs = { path: '', sheet: 0 };
  for (let index = 0; index < argv.length; index += 1) {
    const current = argv[index];
    if (current === '--path') args.path = argv[++index] ?? '';
    else if (current === '--sheet') args.sheet = Number(argv[++index] ?? 0);
    else if (!current.startsWith('--') && !args.path) args.path = current;
  }
  return args;
};

/** 数字格式代码 → 粗分类 */
const formatCategory = (code?: string | number): string => {
  const text = String(code ?? '').trim();
  if (!text || text.toLowerCase() === 'general') return 'general';
  if (text === '@') return 'text';
  if (text.includes('%')) return 'percent';
  if (/[ymdhs]/i.test(text)) return 'date';
  return 'number';
};

interface RowView {
  row: number;
  cells: string[];
}

/**
 * 保留原始单元格，不铺满合并区：铺满会把一个标题变成十几份重复文本，误导判断。
 */
const collectRows = (worksheet: XLSX.WorkSheet): RowView[] => {
  const raw = XLSX.utils.sheet_to_json<unknown[]>(worksheet, { header: 1, raw: false, defval: '' });
  const rows: RowView[] = [];
  raw.forEach((cells, index) => {
    const texts = cells.map((cell) => (cell == null ? '' : String(cell).trim()));
    if (!texts.some((text) => text !== '')) return;
    rows.push({ row: index + 1, cells: texts });
  });
  return rows;
};

const collectMerges = (worksheet: XLSX.WorkSheet) => (worksheet['!merges'] ?? []).map((merge) => ({
  startRow: merge.s.r + 1,
  startCol: merge.s.c + 1,
  endRow: merge.e.r + 1,
  endCol: merge.e.c + 1,
}));

const collectColumnWidths = (worksheet: XLSX.WorkSheet): Array<number | null> => (
  (worksheet['!cols'] ?? []).map((col) => col?.wch ?? null)
);

/** 每列出现最多的非空数字格式 */
const collectColumnFormats = (worksheet: XLSX.WorkSheet) => {
  const counters = new Map<number, Map<string, number>>();
  for (const [address, cell] of Object.entries(worksheet)) {
    if (address.startsWith('!')) continue;
    const rawFormat = (cell as XLSX.CellObject | undefined)?.z;
    if (rawFormat == null) continue;
    const format = String(rawFormat);
    const { c } = XLSX.utils.decode_cell(address);
    if (!counters.has(c)) counters.set(c, new Map());
    const bucket = counters.get(c) as Map<string, number>;
    bucket.set(format, (bucket.get(format) ?? 0) + 1);
  }
  return [...counters.entries()]
    .sort((left, right) => left[0] - right[0])
    .map(([col, bucket]) => {
      const [format] = [...bucket.entries()].sort((left, right) => right[1] - left[1])[0];
      return { col: col + 1, format, category: formatCategory(format) };
    });
};

interface TextBlock {
  startRow: number;
  endRow: number;
  text: string;
}

/** 单行单格且文本较长，视为说明文本；连续行合并成块 */
const collectTextBlocks = (rows: RowView[]): TextBlock[] => {
  const blocks: TextBlock[] = [];
  for (const item of rows) {
    const nonEmpty = item.cells.filter((text) => text !== '');
    if (nonEmpty.length !== 1 || nonEmpty[0].length < TEXT_BLOCK_MIN_LENGTH) continue;
    const last = blocks[blocks.length - 1];
    if (last && last.endRow === item.row - 1) {
      last.endRow = item.row;
      last.text = `${last.text}\n${nonEmpty[0]}`;
    } else {
      blocks.push({ startRow: item.row, endRow: item.row, text: nonEmpty[0] });
    }
  }
  return blocks;
};

const addressToCell = (address: string) => {
  const { r, c } = XLSX.utils.decode_cell(address);
  return { row: r + 1, col: c + 1, kind: 'value' };
};

/** 说明类 Sheet 的识别只按名称，不判断其内容如何书写 */
const INSTRUCTION_SHEET_PATTERN = /说明|注意|规则|填写|填报|经验/;
const MAX_INSTRUCTION_LINES = 500;

interface InstructionSheet {
  index: number;
  name: string;
  lines: string[];
}

/** 把说明类 Sheet 的逐行文本全文带出，交给 Agent 判断 */
const collectInstructionSheets = (workbook: XLSX.WorkBook): {
  sheets: InstructionSheet[];
  truncated: boolean;
} => {
  const sheets: InstructionSheet[] = [];
  let truncated = false;
  workbook.SheetNames.forEach((name, index) => {
    if (!INSTRUCTION_SHEET_PATTERN.test(name)) return;
    const rows = collectRows(workbook.Sheets[name]);
    const lines = rows
      .map((item) => item.cells.filter((text) => text !== '').join(' | '))
      .filter((line) => line !== '');
    if (lines.length > MAX_INSTRUCTION_LINES) truncated = true;
    sheets.push({ index: index + 1, name, lines: lines.slice(0, MAX_INSTRUCTION_LINES) });
  });
  return { sheets, truncated };
};

interface SheetView {
  index: number;
  name: string;
  dimension: string | null;
  rows: RowView[];
  merges: ReturnType<typeof collectMerges>;
  columnWidths: Array<number | null>;
  columnFormats: ReturnType<typeof collectColumnFormats>;
  occupiedCells: Array<{ row: number; col: number; kind: string }>;
  textBlocks: TextBlock[];
}

const inspectSheet = async (
  filePath: string,
  format: string,
  buffer: Buffer,
  sheetIndex: number,
): Promise<{ sheet: SheetView; truncated: boolean }> => {
  const workbook = XLSX.read(buffer, { type: 'buffer', cellDates: true, cellNF: true });
  const name = workbook.SheetNames[sheetIndex];
  if (!name) throw new Error(`Sheet 序号 ${sheetIndex + 1} 不存在`);

  const worksheet = workbook.Sheets[name];
  const rows = collectRows(worksheet);
  const textBlocks = collectTextBlocks(rows);

  const engine = loadEngine();
  const inspect = format === 'xls'
    ? engine.inspectMinimalXlsTemplate
    : engine.inspectMinimalXlsxTemplate;
  if (!inspect) throw new Error(`引擎缺少 ${format} 检查函数，请重新编译`);
  const inspection = await inspect(filePath, sheetIndex, buffer);

  const sheet: SheetView = {
    index: sheetIndex + 1,
    name,
    dimension: worksheet['!ref'] ?? null,
    rows: rows.slice(0, MAX_ROWS),
    merges: collectMerges(worksheet),
    columnWidths: collectColumnWidths(worksheet),
    columnFormats: collectColumnFormats(worksheet),
    occupiedCells: (inspection.existingCells ?? []).slice(0, MAX_OCCUPIED_CELLS).map(addressToCell),
    textBlocks: textBlocks.slice(0, MAX_TEXT_BLOCKS),
  };

  return {
    sheet,
    truncated: rows.length > MAX_ROWS || textBlocks.length > MAX_TEXT_BLOCKS,
  };
};

const main = async (): Promise<void> => {
  const args = parseArgs(process.argv.slice(2));
  if (!args.path) throw new Error('缺少 --path <模板文件>');

  const filePath = path.resolve(args.path);
  const format = path.extname(filePath).slice(1).toLowerCase();
  if (format !== 'xls' && format !== 'xlsx') {
    throw new Error(`不支持的格式：.${format}，仅支持 .xls/.xlsx`);
  }

  const buffer = await fs.readFile(filePath);
  const workbook = XLSX.read(buffer, { type: 'buffer', cellDates: true, cellNF: true });
  const sheetNames = workbook.SheetNames.slice();
  const indexes = args.sheet > 0 ? [args.sheet - 1] : sheetNames.map((_, index) => index);

  const sheets: SheetView[] = [];
  let truncated = false;
  for (const index of indexes) {
    const result = await inspectSheet(filePath, format, buffer, index);
    truncated = truncated || result.truncated;
    sheets.push(result.sheet);
  }
  const instructions = collectInstructionSheets(workbook);

  process.stdout.write(`${JSON.stringify({
    ok: true,
    path: filePath,
    format,
    sheetNames,
    sheets,
    instructionSheets: instructions.sheets,
    instructionTruncated: instructions.truncated,
    truncated: truncated || instructions.truncated,
  }, null, 2)}\n`);
};

main().catch((error: unknown) => {
  process.stdout.write(`${JSON.stringify({
    ok: false,
    error: error instanceof Error ? error.message : String(error),
  }, null, 2)}\n`);
  process.exitCode = 1;
});
