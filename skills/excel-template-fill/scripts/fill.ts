/**
 * 按计划把数据写入模板，输出新文件。
 *
 * 只做机械写入：不判断表头、不改计划内容。写入前先预检模板，
 * 把计划分成「可写 / 无记录 / 已有内容」，裁掉不可写部分再交给引擎，
 * 并输出结构化失败信息与可选动作，供 Agent 判断。
 *
 * 运行前需 `npm run electron:compile`。
 * 用法：node dist-electron/skills/excel-template-fill/scripts/fill.js --plan plan.json
 */
import * as fs from 'node:fs/promises';
import * as path from 'node:path';
import XLSX from 'xlsx';
import { loadEngine, normalizeWrites, type CellWrite } from './engine';

type BlockReason = 'noRecord' | 'occupied';
type FillPolicy = 'skip' | 'overwrite';

interface FillPlan {
  templatePath: string;
  outputPath: string;
  sheet: number;
  writes: CellWrite[];
  /** 默认 skip：不覆盖模板已有内容；overwrite 仅在用户明确同意时使用 */
  policy: FillPolicy;
  /** fromSource 引用的源文件，敏感列由本地从这里取值 */
  source?: PlanSource;
}

interface PlanSource {
  path: string;
  sheet: number;
}

interface SourceRef {
  row: number;
  column: number;
  /** 本地拼接前缀，例如学籍号的 G；模型不接触原值 */
  prefix?: string;
}

interface RawWrite {
  row: number;
  column: number;
  value?: string;
  fromSource?: SourceRef;
  forceText: boolean;
}

interface OverwrittenCell {
  row: number;
  column: number;
  address: string;
  oldValue: string;
}

interface BlockedCell extends CellWrite {
  reason: BlockReason;
}

interface BlockedGroup {
  column: number;
  reason: BlockReason;
  rowRanges: Array<[number, number]>;
  cellCount: number;
}

interface FillOption {
  action: string;
  column?: number;
  effect: string;
}

const parseArgs = (argv: string[]): { plan: string } => {
  const args = { plan: '' };
  for (let index = 0; index < argv.length; index += 1) {
    const current = argv[index];
    if (current === '--plan') args.plan = argv[++index] ?? '';
    else if (!current.startsWith('--') && !args.plan) args.plan = current;
  }
  return args;
};

const requireString = (value: unknown, field: string): string => {
  if (typeof value !== 'string' || value.trim() === '') {
    throw new Error(`计划缺少字段 ${field}`);
  }
  return value;
};

const validateWrites = (value: unknown): RawWrite[] => {
  if (!Array.isArray(value) || value.length === 0) {
    throw new Error('计划缺少 writes，或 writes 为空');
  }
  return value.map((item, index) => {
    const write = item as Partial<RawWrite>;
    if (!Number.isInteger(write.row) || (write.row as number) < 1) {
      throw new Error(`writes[${index}].row 必须是 >=1 的整数`);
    }
    if (!Number.isInteger(write.column) || (write.column as number) < 1) {
      throw new Error(`writes[${index}].column 必须是 >=1 的整数`);
    }
    if (typeof write.forceText !== 'boolean') {
      throw new Error(`writes[${index}].forceText 必须是布尔值`);
    }
    const hasValue = typeof write.value === 'string';
    const hasRef = write.fromSource !== undefined;
    if (hasValue === hasRef) {
      throw new Error(`writes[${index}] 必须且只能提供 value 或 fromSource 之一`);
    }
    // 身份证与电话不允许以字面值出现，必须走 fromSource 由本地取原值
    if (hasValue && /^(1\d{10}|\d{17}[\dXx]|[A-Za-z]\d{17}[\dXx])$/.test((write.value as string).trim())) {
      throw new Error(`writes[${index}] 含有完整身份证或电话号码，敏感列必须使用 fromSource 引用`);
    }
    if (hasRef) {
      const ref = write.fromSource as Partial<SourceRef>;
      if (!Number.isInteger(ref.row) || (ref.row as number) < 1) {
        throw new Error(`writes[${index}].fromSource.row 必须是 >=1 的整数`);
      }
      if (!Number.isInteger(ref.column) || (ref.column as number) < 1) {
        throw new Error(`writes[${index}].fromSource.column 必须是 >=1 的整数`);
      }
      if (ref.prefix !== undefined && typeof ref.prefix !== 'string') {
        throw new Error(`writes[${index}].fromSource.prefix 必须是字符串`);
      }
    }
    return {
      row: write.row as number,
      column: write.column as number,
      value: write.value,
      fromSource: write.fromSource,
      forceText: write.forceText,
    };
  });
};

/** 把 fromSource 引用换成本地源文件的原值；敏感列不经过模型 */
const resolveWrites = async (writes: RawWrite[], source: PlanSource | undefined): Promise<CellWrite[]> => {
  if (!writes.some((write) => write.fromSource)) {
    return normalizeWrites(writes.map((write) => ({
      row: write.row,
      column: write.column,
      value: write.value as string,
      forceText: write.forceText,
    })));
  }
  if (!source) throw new Error('计划使用了 fromSource，但缺少 source.path');

  const sourcePath = path.resolve(source.path);
  const buffer = await fs.readFile(sourcePath);
  const workbook = XLSX.read(buffer, { type: 'buffer' });
  const sheetName = workbook.SheetNames[source.sheet - 1];
  if (!sheetName) throw new Error(`源数据 Sheet ${source.sheet} 不存在`);
  const rows = XLSX.utils.sheet_to_json<string[]>(workbook.Sheets[sheetName], {
    header: 1,
    raw: false,
    defval: '',
  });

  const resolved: CellWrite[] = writes.map((write, index) => {
    if (!write.fromSource) {
      return { row: write.row, column: write.column, value: write.value as string, forceText: write.forceText };
    }
    const sourceRow = rows[write.fromSource.row - 1];
    if (!sourceRow) {
      throw new Error(`writes[${index}] 引用的源数据第 ${write.fromSource.row} 行不存在`);
    }
    const raw = String(sourceRow[write.fromSource.column - 1] ?? '').trim();
    if (raw === '') {
      throw new Error(`writes[${index}] 引用的源数据为空（第 ${write.fromSource.row} 行第 ${write.fromSource.column} 列）`);
    }
    const value = `${write.fromSource.prefix ?? ''}${raw}`;
    return { row: write.row, column: write.column, value, forceText: write.forceText };
  });
  return normalizeWrites(resolved);
};

const readPlan = async (planPath: string): Promise<FillPlan> => {
  const raw = await fs.readFile(planPath, 'utf8');
  const parsed = JSON.parse(raw) as Partial<FillPlan>;
  const templatePath = path.resolve(requireString(parsed.templatePath, 'templatePath'));
  const outputPath = path.resolve(requireString(parsed.outputPath, 'outputPath'));
  const sheet = parsed.sheet;

  if (templatePath === outputPath) {
    throw new Error('outputPath 不得与 templatePath 相同，拒绝覆盖模板');
  }
  if (!Number.isInteger(sheet) || (sheet as number) < 1) {
    throw new Error('sheet 必须是 >=1 的整数');
  }

  const templateFormat = path.extname(templatePath).slice(1).toLowerCase();
  const outputFormat = path.extname(outputPath).slice(1).toLowerCase();
  if (templateFormat !== 'xls' && templateFormat !== 'xlsx') {
    throw new Error(`模板格式不支持：.${templateFormat}`);
  }
  if (outputFormat !== templateFormat) {
    throw new Error(`输出格式必须与模板一致：模板 .${templateFormat}，输出 .${outputFormat}`);
  }

  const policy = parsed.policy ?? 'skip';
  if (policy !== 'skip' && policy !== 'overwrite') {
    throw new Error("policy 只能是 'skip' 或 'overwrite'");
  }

  const sourceRaw = parsed.source as Partial<PlanSource> | undefined;
  const source = sourceRaw
    ? { path: requireString(sourceRaw.path, 'source.path'), sheet: Number(sourceRaw.sheet ?? 1) }
    : undefined;
  if (source && (!Number.isInteger(source.sheet) || source.sheet < 1)) {
    throw new Error('source.sheet 必须是 >=1 的整数');
  }

  const writes = await resolveWrites(validateWrites(parsed.writes), source);

  return { templatePath, outputPath, sheet: sheet as number, writes, policy, source };
};

/** 把连续行压成区间，便于报告 */
const compressRows = (rows: number[]): Array<[number, number]> => {
  const sorted = [...new Set(rows)].sort((left, right) => left - right);
  const ranges: Array<[number, number]> = [];
  for (const row of sorted) {
    const last = ranges[ranges.length - 1];
    if (last && row === last[1] + 1) last[1] = row;
    else ranges.push([row, row]);
  }
  return ranges;
};

const groupBlocked = (cells: BlockedCell[]): BlockedGroup[] => {
  const groups = new Map<string, BlockedCell[]>();
  for (const cell of cells) {
    const key = `${cell.column}:${cell.reason}`;
    groups.set(key, [...(groups.get(key) ?? []), cell]);
  }
  return [...groups.values()]
    .map((items) => ({
      column: items[0].column,
      reason: items[0].reason,
      rowRanges: compressRows(items.map((item) => item.row)),
      cellCount: items.length,
    }))
    .sort((left, right) => left.column - right.column);
};

/** 输出文件被其他程序打开时，各平台报的 errno 和文案并不统一 */
const FILE_BUSY_CODES = new Set(['EBUSY', 'EACCES', 'EPERM', 'ETXTBSY', 'EAGAIN']);
const isFileBusy = (error: unknown): boolean => {
  const code = (error as NodeJS.ErrnoException | undefined)?.code;
  if (code && FILE_BUSY_CODES.has(code)) return true;
  const message = error instanceof Error ? error.message : String(error);
  return /EBUSY|ETXTBSY|being used by another process|locked|被占用/i.test(message);
};

/** 依据模板里的单元格记录，把计划分成可写与不可写 */
const precheck = async (plan: FillPlan): Promise<{
  writable: CellWrite[];
  blocked: BlockedCell[];
  overwritten: OverwrittenCell[];
}> => {
  const buffer = await fs.readFile(plan.templatePath);
  const workbook = XLSX.read(buffer, { type: 'buffer', sheetStubs: true, cellStyles: true });
  const sheetName = workbook.SheetNames[plan.sheet - 1];
  if (!sheetName) throw new Error(`模板工作表 ${plan.sheet} 不存在`);
  const worksheet = workbook.Sheets[sheetName];

  const writable: CellWrite[] = [];
  const blocked: BlockedCell[] = [];
  const overwritten: OverwrittenCell[] = [];
  const seen = new Set<string>();

  // 引擎只能在已存在的行上新建单元格，先记下哪些行存在
  const existingRows = new Set<number>();
  for (const key of Object.keys(worksheet)) {
    if (key.startsWith('!')) continue;
    existingRows.add(XLSX.utils.decode_cell(key).r + 1);
  }

  for (const write of plan.writes) {
    const address = XLSX.utils.encode_cell({ r: write.row - 1, c: write.column - 1 });
    if (seen.has(address)) throw new Error(`目标单元格 ${address} 被重复写入`);
    seen.add(address);

    const hasRecord = Object.prototype.hasOwnProperty.call(worksheet, address);
    const cell = worksheet[address] as XLSX.CellObject | undefined;
    const hasValue = hasRecord && cell?.v !== undefined && cell?.v !== null && String(cell.v).trim() !== '';
    if (hasValue) {
      if (plan.policy === 'overwrite') {
        overwritten.push({ row: write.row, column: write.column, address, oldValue: String(cell?.v ?? '') });
        writable.push(write);
        continue;
      }
      blocked.push({ ...write, reason: 'occupied' });
      continue;
    }
    // 行不存在时无法新建；有记录但为空、或行存在但该格无记录，都交给引擎
    if (!hasRecord && !existingRows.has(write.row)) {
      blocked.push({ ...write, reason: 'noRecord' });
      continue;
    }
    writable.push(write);
  }

  return { writable, blocked, overwritten };
};

const buildOptions = (groups: BlockedGroup[]): FillOption[] => groups.map((group) => (
  group.reason === 'occupied'
    ? {
      action: 'askUser',
      column: group.column,
      effect: `第 ${group.column} 列有 ${group.cellCount} 个已有内容，不覆盖；需用户决定换模板或清空`,
    }
    : {
      action: 'skipColumn',
      column: group.column,
      effect: `第 ${group.column} 列有 ${group.cellCount} 个格子所在行在模板中不存在，无法新建，这些行会留空`,
    }
));

const main = async (): Promise<void> => {
  const args = parseArgs(process.argv.slice(2));
  if (!args.plan) throw new Error('缺少 --plan <计划文件>');

  const plan = await readPlan(path.resolve(args.plan));
  await fs.access(plan.templatePath);

  const { writable, blocked, overwritten } = await precheck(plan);
  const groups = groupBlocked(blocked);
  const options = buildOptions(groups);
  const allowOverwrite = overwritten.map((item) => item.address);

  if (writable.length === 0) {
    process.stdout.write(`${JSON.stringify({
      ok: false,
      error: '没有可写单元格',
      policy: plan.policy,
      blocked: groups,
      options,
      summary: plan.policy === 'skip'
        ? `要写的 ${blocked.length} 个格子在模板里已经有内容，按保留策略没有写入。要覆盖的话告诉我。`
        : `计划里的 ${blocked.length} 个格子在模板中无法写入（所在行不存在）。`,
    }, null, 2)}\n`);
    process.exitCode = 1;
    return;
  }

  let backupPath: string | null = null;
  try {
    await fs.access(plan.outputPath);
    const ext = path.extname(plan.outputPath);
    const stamp = new Date().toISOString().slice(0, 16).replace(/[-:T]/g, '');
    backupPath = path.join(
      path.dirname(plan.outputPath),
      `${path.basename(plan.outputPath, ext)}.备份-${stamp}${ext}`,
    );
    await fs.copyFile(plan.outputPath, backupPath);
  } catch {
    backupPath = null;
  }

  const engine = loadEngine();
  const exportFn = plan.templatePath.toLowerCase().endsWith('.xlsx')
    ? engine.exportMinimalXlsx
    : engine.exportMinimalXls;
  if (!exportFn) throw new Error('引擎缺少导出函数，请重新编译');

  let engineReport: unknown;
  try {
    engineReport = await exportFn(plan.templatePath, plan.outputPath, plan.sheet - 1, writable, undefined, allowOverwrite);
  } catch (error) {
    // 输出文件被 Excel 等程序占用时，给老师一句能照做的提示
    if (isFileBusy(error)) {
      const message = `输出文件正被其他程序占用，请先关闭「${path.basename(plan.outputPath)}」再重试。`;
      process.stdout.write(`${JSON.stringify({
        ok: false,
        error: message,
        errorCode: 'FILE_BUSY',
        outputPath: plan.outputPath,
        summary: message,
      }, null, 2)}\n`);
      process.exitCode = 1;
      return;
    }
    // 引擎的硬校验优先：预检可能低估，这里把引擎原话一并给出
    const message = error instanceof Error ? error.message : String(error);
    process.stdout.write(`${JSON.stringify({
      ok: false,
      error: message,
      blocked: groups,
      options,
      hint: '若引擎拒绝的单元格不在 blocked 中，说明预检与引擎判断不一致，以引擎为准',
    }, null, 2)}\n`);
    process.exitCode = 1;
    return;
  }

  const rows = writable.map((write) => write.row);
  const from = Math.min(...rows);
  const to = Math.max(...rows);
  const summary = `写入 ${writable.length} 个格子（第 ${from}–${to} 行）`
    + (overwritten.length > 0 ? `；覆盖了 ${overwritten.length} 个原有内容` : '')
    + (blocked.length > 0 ? `；跳过 ${blocked.length} 个（模板里这些格写不进去）` : '')
    + `；文件已保存到 ${plan.outputPath}`
    + (backupPath ? `；原文件备份在 ${backupPath}` : '');

  process.stdout.write(`${JSON.stringify({
    ok: true,
    outputPath: plan.outputPath,
    sheet: plan.sheet,
    policy: plan.policy,
    cells: writable.length,
    rowRange: { from, to },
    skipped: { totalCells: blocked.length, byColumn: groups },
    overwritten: overwritten.slice(0, 50),
    options,
    backupPath,
    summary,
    engineReport,
  }, null, 2)}\n`);
};

main().catch((error: unknown) => {
  process.stdout.write(`${JSON.stringify({
    ok: false,
    error: error instanceof Error ? error.message : String(error),
  }, null, 2)}\n`);
  process.exitCode = 1;
});
