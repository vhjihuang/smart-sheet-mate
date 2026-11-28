import { existsSync } from 'node:fs';
import { createRequire } from 'node:module';
import * as path from 'node:path';

const nodeRequire = createRequire(__filename);

export interface EngineInspection {
  sheetName?: string;
  existingRows?: number[];
  existingCells?: string[];
  formulaLocations?: string[];
}

export interface CellWrite {
  row: number;
  column: number;
  value: string;
  forceText: boolean;
}

export interface EngineModule {
  inspectMinimalXlsTemplate?: (
    templatePath: string,
    sheetIndex: number,
    buffer?: Buffer,
  ) => Promise<EngineInspection>;
  inspectMinimalXlsxTemplate?: (
    templatePath: string,
    sheetIndex: number,
    buffer?: Buffer,
  ) => Promise<EngineInspection>;
  exportMinimalXls?: (
    templatePath: string,
    outputPath: string,
    sheetIndex: number,
    writes: CellWrite[],
    templateBuffer?: Buffer,
    allowOverwrite?: string[],
  ) => Promise<unknown>;
  exportMinimalXlsx?: (
    templatePath: string,
    outputPath: string,
    sheetIndex: number,
    writes: CellWrite[],
    templateBuffer?: Buffer,
    allowOverwrite?: string[],
  ) => Promise<unknown>;
}

export const findDistRoot = (): string => {
  let dir = __dirname;
  for (let depth = 0; depth < 6; depth += 1) {
    const candidate = path.join(dir, 'dist-electron');
    if (existsSync(candidate)) return candidate;
    const parent = path.dirname(dir);
    if (parent === dir) break;
    dir = parent;
  }
  throw new Error('找不到 dist-electron，请先运行 npm run electron:compile');
};

export const normalizeWrites = (writes: CellWrite[]): CellWrite[] => writes.map((write) => (
  !write.forceText && /^\d{15,}$/.test(write.value.trim())
    ? { ...write, forceText: true }
    : write
));

export const loadEngine = (): EngineModule => {
  const distRoot = findDistRoot();
  try {
    return {
      ...(nodeRequire(path.join(distRoot, 'electron/services/minimalXlsExporter.js')) as EngineModule),
      ...(nodeRequire(path.join(distRoot, 'electron/services/minimalXlsxExporter.js')) as EngineModule),
    };
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    throw new Error(`无法加载引擎（${message}）。请先运行 npm run electron:compile`);
  }
};
