import fs from "node:fs";
import path from "node:path";
import XLSX from "xlsx";

const SOURCE_2026 =
  "24.5班 附件：2026年春季期桂平市在校生信息汇总表（户籍地址与现居地址）_副本.xls";
const SOURCE_2025 =
  "24.5班 附件：2025年秋季期桂平市在校生信息登记表（户籍地址与现居地址）_副本.xls";

const RECORD = {
  BOF: 0x0809,
  EOF: 0x000a,
  FORMULA: 0x0006,
  BLANK: 0x0201,
  NUMBER: 0x0203,
  LABEL: 0x0204,
  RSTRING: 0x00d6,
  BOOLERR: 0x0205,
  LABELSST: 0x00fd,
  RK: 0x027e,
  MULRK: 0x00bd,
  MULBLANK: 0x00be,
  INDEX: 0x020b,
  DBCELL: 0x00d7,
  SST: 0x00fc,
  CONTINUE: 0x003c,
};

const syntheticRows2026 = [
  [
    1,
    "2024年级5班",
    "测试学生甲",
    "990000201201010011",
    "男",
    "汉族",
    "G990000201201010011",
    "2012-01-01",
    14,
    "",
    "测试省测试市示例路1号",
    "测试市测试区示例街1号",
    "测试家长甲",
    "19000000001",
    "虚构测试数据",
  ],
  [
    2,
    "2024年级5班",
    "测试学生乙",
    "990000201202020022",
    "女",
    "汉族",
    "G990000201202020022",
    "2012-02-02",
    14,
    "",
    "测试省测试市示例路2号",
    "测试市测试区示例街2号",
    "测试家长乙",
    "19000000002",
    "虚构测试数据",
  ],
  [
    3,
    "2024年级5班",
    "测试学生丙",
    "990000201203030033",
    "男",
    "壮族",
    "G990000201203030033",
    "2012-03-03",
    14,
    "",
    "测试省测试市示例路3号",
    "测试市测试区示例街3号",
    "测试家长丙",
    "19000000003",
    "虚构测试数据",
  ],
  [
    4,
    "2024年级5班",
    "测试学生丁",
    "990000201204040044",
    "女",
    "汉族",
    "G990000201204040044",
    "2012-04-04",
    14,
    "",
    "测试省测试市示例路4号",
    "测试市测试区示例街4号",
    "测试家长丁",
    "19000000004",
    "虚构测试数据",
  ],
  [
    5,
    "2024年级5班",
    "测试学生戊",
    "990000201205050055",
    "男",
    "汉族",
    "G990000201205050055",
    "2012-05-05",
    14,
    "",
    "测试省测试市示例路5号",
    "测试市测试区示例街5号",
    "测试家长戊",
    "19000000005",
    "虚构测试数据",
  ],
];

const syntheticRows2025 = [
  [1, "测试学校", "初中", "测试镇", "2024年级5班", "测试学生甲", "990000201201010011", "男", "测试省测试市示例路1号", "测试市测试区示例街1号", "测试家长甲", "19000000001", "测试教师甲", "虚构测试数据"],
  [2, "测试学校", "初中", "测试镇", "2024年级5班", "测试学生乙", "990000201202020022", "女", "测试省测试市示例路2号", "测试市测试区示例街2号", "测试家长乙", "19000000002", "测试教师乙", "虚构测试数据"],
  [3, "测试学校", "初中", "测试镇", "2024年级5班", "测试学生丙", "990000201203030033", "男", "测试省测试市示例路3号", "测试市测试区示例街3号", "测试家长丙", "19000000003", "测试教师丙", "虚构测试数据"],
  [4, "测试学校", "初中", "测试镇", "2024年级5班", "测试学生丁", "990000201204040044", "女", "测试省测试市示例路4号", "测试市测试区示例街4号", "测试家长丁", "19000000004", "测试教师丁", "虚构测试数据"],
  [5, "测试学校", "初中", "测试镇", "2024年级5班", "测试学生戊", "990000201205050055", "男", "测试省测试市示例路5号", "测试市测试区示例街5号", "测试家长戊", "19000000005", "测试教师戊", "虚构测试数据"],
];

const corpusCases = [
  {
    sourceName: SOURCE_2026,
    outputDir: path.resolve("fixtures/template-corpus/real-2026-summary"),
    dataRange: { firstRow: 3, lastRow: 68, firstColumn: 0, lastColumn: 14 },
    sensitiveColumns: new Set([2, 3, 6, 10, 11, 12, 13, 14]),
    syntheticRows: syntheticRows2026,
  },
  {
    sourceName: SOURCE_2025,
    outputDir: path.resolve("fixtures/template-corpus/real-2025-registration"),
    dataRange: { firstRow: 5, lastRow: 70, firstColumn: 0, lastColumn: 13 },
    sensitiveColumns: new Set([5, 6, 8, 9, 10, 11, 12, 13]),
    syntheticRows: syntheticRows2025,
  },
];

function parseRecords(buffer) {
  const records = [];
  let offset = 0;
  while (offset + 4 <= buffer.length) {
    const id = buffer.readUInt16LE(offset);
    const length = buffer.readUInt16LE(offset + 2);
    const end = offset + 4 + length;
    if (end > buffer.length) {
      throw new Error(`Invalid BIFF record at byte ${offset}`);
    }
    records.push({
      id,
      offset,
      payload: buffer.subarray(offset + 4, end),
      raw: buffer.subarray(offset, end),
    });
    offset = end;
  }
  if (offset !== buffer.length) {
    throw new Error("Workbook stream has trailing bytes outside BIFF records");
  }
  return records;
}

function makeRecord(id, payload) {
  const header = Buffer.alloc(4);
  header.writeUInt16LE(id, 0);
  header.writeUInt16LE(payload.length, 2);
  return Buffer.concat([header, payload]);
}

function makeBlank(row, column, xf) {
  const payload = Buffer.alloc(6);
  payload.writeUInt16LE(row, 0);
  payload.writeUInt16LE(column, 2);
  payload.writeUInt16LE(xf, 4);
  return makeRecord(RECORD.BLANK, payload);
}

function makeNumber(row, column, xf, value) {
  const payload = Buffer.alloc(14);
  payload.writeUInt16LE(row, 0);
  payload.writeUInt16LE(column, 2);
  payload.writeUInt16LE(xf, 4);
  payload.writeDoubleLE(value, 6);
  return makeRecord(RECORD.NUMBER, payload);
}

function makeLabel(row, column, xf, value) {
  const text = String(value);
  const isCompressed = [...text].every((character) => character.codePointAt(0) <= 0xff);
  const characters = Buffer.from(text, isCompressed ? "latin1" : "utf16le");
  const payload = Buffer.alloc(9 + characters.length);
  payload.writeUInt16LE(row, 0);
  payload.writeUInt16LE(column, 2);
  payload.writeUInt16LE(xf, 4);
  payload.writeUInt16LE(text.length, 6);
  payload.writeUInt8(isCompressed ? 0 : 1, 8);
  characters.copy(payload, 9);
  // LABEL is broadly readable by BIFF8 consumers; RSTRING caused text to
  // disappear in Numbers even though SheetJS could read it back.
  return makeRecord(RECORD.LABEL, payload);
}

function desiredCell(row, column, scenario, config) {
  if (
    scenario !== "partial"
    || row < config.dataRange.firstRow
    || row >= config.dataRange.firstRow + config.syntheticRows.length
  ) {
    return "";
  }
  return config.syntheticRows[row - config.dataRange.firstRow][column];
}

function makeDesiredRecord(row, column, xf, scenario, config) {
  const value = desiredCell(row, column, scenario, config);
  if (value === "") return makeBlank(row, column, xf);
  return typeof value === "number"
    ? makeNumber(row, column, xf, value)
    : makeLabel(row, column, xf, value);
}

function inDataRange(row, column, config) {
  const { dataRange } = config;
  return (
    row >= dataRange.firstRow
    && row <= dataRange.lastRow
    && column >= dataRange.firstColumn
    && column <= dataRange.lastColumn
  );
}

function singleCell(record) {
  if (
    ![
      RECORD.FORMULA,
      RECORD.BLANK,
      RECORD.NUMBER,
      RECORD.LABEL,
      RECORD.RSTRING,
      RECORD.BOOLERR,
      RECORD.LABELSST,
      RECORD.RK,
    ].includes(record.id)
    || record.payload.length < 6
  ) {
    return null;
  }
  return {
    row: record.payload.readUInt16LE(0),
    column: record.payload.readUInt16LE(2),
    xf: record.payload.readUInt16LE(4),
  };
}

function expandMultiCell(record, scenario, config) {
  if (record.id === RECORD.MULBLANK) {
    const row = record.payload.readUInt16LE(0);
    const firstColumn = record.payload.readUInt16LE(2);
    const lastColumn = record.payload.readUInt16LE(record.payload.length - 2);
    if (!inDataRange(row, firstColumn, config) && !inDataRange(row, lastColumn, config)) {
      return null;
    }
    const cells = [];
    for (let column = firstColumn; column <= lastColumn; column += 1) {
      const xfOffset = 4 + (column - firstColumn) * 2;
      const xf = record.payload.readUInt16LE(xfOffset);
      cells.push(
        inDataRange(row, column, config)
          ? makeDesiredRecord(row, column, xf, scenario, config)
          : makeBlank(row, column, xf),
      );
    }
    return cells;
  }

  if (record.id === RECORD.MULRK) {
    const row = record.payload.readUInt16LE(0);
    const firstColumn = record.payload.readUInt16LE(2);
    const lastColumn = record.payload.readUInt16LE(record.payload.length - 2);
    if (!inDataRange(row, firstColumn, config) && !inDataRange(row, lastColumn, config)) {
      return null;
    }
    const cells = [];
    for (let column = firstColumn; column <= lastColumn; column += 1) {
      const cellOffset = 4 + (column - firstColumn) * 6;
      const xf = record.payload.readUInt16LE(cellOffset);
      if (!inDataRange(row, column, config)) {
        throw new Error("MULRK crosses the anonymized data boundary");
      }
      cells.push(makeDesiredRecord(row, column, xf, scenario, config));
    }
    return cells;
  }
  return null;
}

function collectSensitiveValues(workbook, config) {
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const { dataRange } = config;
  const candidates = new Set();
  for (let row = dataRange.firstRow; row <= dataRange.lastRow; row += 1) {
    for (let column = dataRange.firstColumn; column <= dataRange.lastColumn; column += 1) {
      const value = sheet[XLSX.utils.encode_cell({ r: row, c: column })]?.v;
      const text = value == null ? "" : String(value);
      if (text && (text.length >= 3 || config.sensitiveColumns.has(column))) {
        candidates.add(text);
      }
    }
  }

  const fixedTexts = [];
  const usedRange = sheet["!ref"] ? XLSX.utils.decode_range(sheet["!ref"]) : undefined;
  if (usedRange) {
    for (let row = usedRange.s.r; row <= usedRange.e.r; row += 1) {
      for (let column = usedRange.s.c; column <= usedRange.e.c; column += 1) {
        if (inDataRange(row, column, config)) continue;
        const value = sheet[XLSX.utils.encode_cell({ r: row, c: column })]?.v;
        if (value !== undefined && value !== null) fixedTexts.push(String(value));
      }
    }
  }

  return new Set([...candidates].filter((candidate) => (
    !fixedTexts.some((fixedText) => fixedText.includes(candidate))
  )));
}

function scrubSensitiveSharedStrings(buffer, workbook, config) {
  const sensitiveValues = collectSensitiveValues(workbook, config);
  const scrubbed = Buffer.from(buffer);
  const records = parseRecords(scrubbed);
  const allowed = Buffer.alloc(scrubbed.length);
  let insideSst = false;
  for (const record of records) {
    if (record.id === RECORD.SST) {
      insideSst = true;
      allowed.fill(1, record.offset + 12, record.offset + 4 + record.payload.length);
      continue;
    }
    if (insideSst && record.id === RECORD.CONTINUE) {
      allowed.fill(1, record.offset + 5, record.offset + 4 + record.payload.length);
      continue;
    }
    if (insideSst) insideSst = false;
  }

  for (const value of sensitiveValues) {
    for (const encoding of ["utf16le", "latin1"]) {
      if (
        encoding === "latin1"
        && ![...value].every((character) => character.codePointAt(0) <= 0xff)
      ) continue;
      const needle = Buffer.from(value, encoding);
      let offset = 0;
      while ((offset = scrubbed.indexOf(needle, offset)) !== -1) {
        let isSstPayload = true;
        for (let index = offset; index < offset + needle.length; index += 1) {
          if (allowed[index] !== 1) {
            isSstPayload = false;
            break;
          }
        }
        if (isSstPayload) {
          const replacement =
            encoding === "utf16le"
              ? Buffer.from("测".repeat(value.length), "utf16le")
              : Buffer.from("X".repeat(value.length), "latin1");
          replacement.copy(scrubbed, offset);
        }
        offset += Math.max(needle.length, 1);
      }
    }
  }
  return scrubbed;
}

function transformWorkbookStream(sourceBuffer, workbook, scenario, config) {
  const scrubbed = scrubSensitiveSharedStrings(sourceBuffer, workbook, config);
  const records = parseRecords(scrubbed);
  const output = [];
  let bofDepth = 0;
  let inWorksheet = false;

  for (const record of records) {
    if (record.id === RECORD.BOF) {
      bofDepth += 1;
      inWorksheet = bofDepth >= 2;
    }
    if (inWorksheet && [RECORD.INDEX, RECORD.DBCELL].includes(record.id)) {
      continue;
    }

    if (inWorksheet) {
      const expanded = expandMultiCell(record, scenario, config);
      if (expanded) {
        output.push(...expanded);
        continue;
      }
      const cell = singleCell(record);
      if (cell && inDataRange(cell.row, cell.column, config)) {
        output.push(makeDesiredRecord(cell.row, cell.column, cell.xf, scenario, config));
        continue;
      }
    }

    output.push(record.raw);
    if (record.id === RECORD.EOF && inWorksheet) inWorksheet = false;
  }

  return Buffer.concat(output);
}

function buildFixture(sourceBytes, scenario, outputPath, config) {
  const workbook = XLSX.read(sourceBytes, {
    type: "buffer",
    cellFormula: true,
    cellStyles: true,
  });
  if (workbook.SheetNames.length !== 1 || workbook.SheetNames[0] !== "Sheet1") {
    throw new Error("The source template no longer matches the approved single-sheet fixture");
  }

  const cfb = XLSX.CFB.read(sourceBytes, { type: "buffer" });
  const workbookEntry = XLSX.CFB.find(cfb, "Workbook") || XLSX.CFB.find(cfb, "Book");
  if (!workbookEntry?.content) throw new Error("OLE2 workbook stream not found");

  const transformed = transformWorkbookStream(workbookEntry.content, workbook, scenario, config);
  workbookEntry.content = transformed;
  workbookEntry.size = transformed.length;
  const output = XLSX.CFB.write(cfb, { type: "buffer" });
  verifyNoSensitiveValueLeak(sourceBytes, output, workbook, config);
  fs.writeFileSync(outputPath, output);
}

function verifyNoSensitiveValueLeak(sourceBytes, outputBytes, workbook, config) {
  const sensitiveValues = collectSensitiveValues(workbook, config);

  for (const value of sensitiveValues) {
    const encodings = ["utf16le"];
    if ([...value].every((character) => character.codePointAt(0) <= 0xff)) {
      encodings.push("latin1");
    }
    for (const encoding of encodings) {
      const encoded = Buffer.from(value, encoding);
      if (sourceBytes.includes(encoded) && outputBytes.includes(encoded)) {
        throw new Error("Generated fixture still contains a source data value");
      }
    }
  }
}

const rawTemplateDir = process.env.RAW_TEMPLATE_DIR
  ? path.resolve(process.env.RAW_TEMPLATE_DIR)
  : process.cwd();

for (const config of corpusCases) {
  const sourcePath = path.join(rawTemplateDir, config.sourceName);
  if (!fs.existsSync(sourcePath)) {
    throw new Error(`Source template not found: ${sourcePath} (set RAW_TEMPLATE_DIR to override)`);
  }
  fs.mkdirSync(config.outputDir, { recursive: true });
  const sourceBytes = fs.readFileSync(sourcePath);
  buildFixture(
    sourceBytes,
    "blank",
    path.join(config.outputDir, "template-blank.xls"),
    config,
  );
  buildFixture(
    sourceBytes,
    "partial",
    path.join(config.outputDir, "template-partial.xls"),
    config,
  );
}
process.stdout.write("Built anonymized BIFF8 template corpus fixtures.\n");
