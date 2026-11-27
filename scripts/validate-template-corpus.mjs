import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";
import XLSX from "xlsx";
import JSZip from "jszip";

const root = path.resolve("fixtures/template-corpus");
const manifest = JSON.parse(fs.readFileSync(path.join(root, "manifest.json"), "utf8"));

const assert = (condition, message) => {
  if (!condition) throw new Error(message);
};

assert(manifest.coverage?.covered?.length > 0, "manifest has no covered template categories");
assert(
  manifest.coverage?.notRepresentedNonBlocking?.length > 0,
  "manifest hides nonblocking categories not represented by current real templates",
);

function readBiffRecords(bytes) {
  const cfb = XLSX.CFB.read(bytes, { type: "buffer" });
  const entry = XLSX.CFB.find(cfb, "Workbook") || XLSX.CFB.find(cfb, "Book");
  assert(entry?.content, "missing OLE2 Workbook stream");
  const records = [];
  let offset = 0;
  while (offset + 4 <= entry.content.length) {
    const id = entry.content.readUInt16LE(offset);
    const length = entry.content.readUInt16LE(offset + 2);
    const end = offset + 4 + length;
    assert(end <= entry.content.length, `invalid BIFF record at byte ${offset}`);
    records.push({
      id,
      payload: entry.content.subarray(offset + 4, end),
      raw: entry.content.subarray(offset, end),
    });
    offset = end;
  }
  assert(offset === entry.content.length, "trailing bytes outside BIFF records");
  return records;
}

function cellValue(worksheet, row, column) {
  return worksheet[XLSX.utils.encode_cell({ r: row, c: column })]?.v ?? "";
}

function collectReservedCells(records, firstRow, lastRow) {
  const cells = new Set();
  const singleCellRecordIds = new Set([
    0x0006,
    0x0201,
    0x0203,
    0x0204,
    0x0205,
    0x00d6,
    0x00fd,
    0x027e,
  ]);
  records.forEach(({ id, payload }) => {
    if (singleCellRecordIds.has(id) && payload.length >= 6) {
      const row = payload.readUInt16LE(0) + 1;
      const column = payload.readUInt16LE(2);
      if (row >= firstRow && row <= lastRow) {
        cells.add(`${XLSX.utils.encode_col(column)}${row}`);
      }
      return;
    }
    if ((id === 0x00be || id === 0x00bd) && payload.length >= 8) {
      const row = payload.readUInt16LE(0) + 1;
      if (row < firstRow || row > lastRow) return;
      const firstColumn = payload.readUInt16LE(2);
      const lastColumn = payload.readUInt16LE(payload.length - 2);
      for (let column = firstColumn; column <= lastColumn; column += 1) {
        cells.add(`${XLSX.utils.encode_col(column)}${row}`);
      }
    }
  });
  return cells;
}

function expectedReservedCells(expected) {
  const cells = new Set();
  Object.entries(expected.sheet.dataRows.reservationByColumns).forEach(([columns, rows]) => {
    const [firstName, lastName = firstName] = columns.split(":");
    const firstColumn = XLSX.utils.decode_col(firstName);
    const lastColumn = XLSX.utils.decode_col(lastName);
    for (let row = rows.start; row <= rows.end; row += 1) {
      for (let column = firstColumn; column <= lastColumn; column += 1) {
        cells.add(`${XLSX.utils.encode_col(column)}${row}`);
      }
    }
  });
  return cells;
}

for (const entry of manifest.cases) {
  const templatePath = path.join(root, entry.template);
  const expectedPath = path.join(root, entry.expected);
  assert(fs.existsSync(templatePath), `${entry.id}: missing template`);
  assert(fs.existsSync(expectedPath), `${entry.id}: missing expected.json`);

  const bytes = fs.readFileSync(templatePath);
  const expected = JSON.parse(fs.readFileSync(expectedPath, "utf8"));

  if (expected.format === "xlsx") {
    assert(
      bytes.subarray(0, 2).toString("utf8") === "PK",
      `${entry.id}: not an OOXML .xlsx file`,
    );
    assert(entry.structureSnapshot, `${entry.id}: missing structure snapshot path`);
    const snapshotPath = path.join(root, entry.structureSnapshot);
    assert(fs.existsSync(snapshotPath), `${entry.id}: missing structure snapshot`);
    const snapshot = JSON.parse(fs.readFileSync(snapshotPath, "utf8"));
    assert(
      crypto.createHash("sha256").update(bytes).digest("hex") === snapshot.sha256,
      `${entry.id}: workbook fingerprint changed`,
    );

    const workbook = XLSX.read(bytes, {
      type: "buffer",
      cellFormula: true,
      cellStyles: true,
    });
    assert(
      JSON.stringify(workbook.SheetNames) === JSON.stringify(expected.workbook.sheetNames),
      `${entry.id}: sheet names or order changed`,
    );
    assert(
      workbook.SheetNames[expected.workbook.correctTargetSheetIndex] === expected.sheet.name,
      `${entry.id}: target sheet index changed`,
    );
    const worksheet = workbook.Sheets[expected.sheet.name];
    assert(worksheet?.["!ref"] === expected.sheet.usedRange, `${entry.id}: target used range changed`);

    const actualFixedValues = [];
    for (let row = 0; row < expected.sheet.fixedRows.end; row += 1) {
      const values = [];
      for (let column = 0; column < expected.sheet.fixedValues[row].length; column += 1) {
        values.push(cellValue(worksheet, row, column));
      }
      actualFixedValues.push(values);
    }
    assert(
      JSON.stringify(actualFixedValues) === JSON.stringify(expected.sheet.fixedValues),
      `${entry.id}: fixed rows or exact headers changed`,
    );

    for (let row = expected.sheet.dataRows.start - 1; row < expected.sheet.dataRows.end; row += 1) {
      assert(
        String(cellValue(worksheet, row, 0)).trim() !== "",
        `${entry.id}: expected prefilled sequence at A${row + 1}`,
      );
      for (let column = 1; column < expected.sheet.fixedValues[1].length; column += 1) {
        const address = XLSX.utils.encode_cell({ r: row, c: column });
        assert(worksheet[address], `${entry.id}: missing reserved cell ${address}`);
        assert(
          String(worksheet[address].v ?? "").trim() === "",
          `${entry.id}: blank target area contains a value at ${address}`,
        );
      }
    }

    for (const formulaCell of expected.preservation.formulaCells) {
      assert(
        workbook.Sheets[formulaCell.sheet]?.[formulaCell.address]?.f === formulaCell.formula,
        `${entry.id}: formula changed at ${formulaCell.sheet}!${formulaCell.address}`,
      );
    }
    assert(
      String(workbook.Sheets["填表说明"]?.B87?.v ?? "").includes("示例人员"),
      `${entry.id}: contact details were not anonymized`,
    );
    assert(
      workbook.Sheets["从身份证号提取出生年月日测算出学龄"]?.A2?.v === "990000201203181224",
      `${entry.id}: example identifier was not anonymized`,
    );

    const zip = await JSZip.loadAsync(bytes);
    const entryNames = Object.keys(zip.files).filter((name) => !zip.files[name].dir);
    assert(entryNames.length === snapshot.entryCount, `${entry.id}: OOXML entry count changed`);
    for (const [componentPath, expectedHash] of Object.entries(snapshot.componentSha256)) {
      const component = zip.file(componentPath);
      assert(component, `${entry.id}: missing OOXML component ${componentPath}`);
      const componentBytes = await component.async("nodebuffer");
      assert(
        crypto.createHash("sha256").update(componentBytes).digest("hex") === expectedHash,
        `${entry.id}: OOXML component changed: ${componentPath}`,
      );
    }
    assert(expected.acceptance.status === "accepted", `${entry.id}: fixture is not accepted`);
    assert(
      expected.acceptance.acceptedAsAnonymizedCorpusFixture === true,
      `${entry.id}: fixture lacks anonymized acceptance evidence`,
    );
    assert(
      expected.acceptance.countsAsProductXlsxExportEvidence === true,
      `${entry.id}: audited uploaded XLSX must count as product export evidence`,
    );
    assert(
      expected.acceptance.countsAsOriginalExcelFidelityEvidence === false,
      `${entry.id}: converted Numbers template must not claim unavailable original Excel fidelity`,
    );
    continue;
  }

  assert(
    bytes.subarray(0, 8).toString("hex") === "d0cf11e0a1b11ae1",
    `${entry.id}: not an OLE2 .xls file`,
  );
  const workbook = XLSX.read(bytes, {
    type: "buffer",
    cellFormula: true,
    cellStyles: true,
  });
  assert(
    workbook.SheetNames.length === 1 && workbook.SheetNames[0] === expected.sheet.name,
    `${entry.id}: unexpected sheet list`,
  );
  const worksheet = workbook.Sheets[expected.sheet.name];
  assert(worksheet["!ref"] === expected.sheet.usedRange, `${entry.id}: unexpected used range`);
  assert(
    JSON.stringify((worksheet["!merges"] || []).map(XLSX.utils.encode_range))
      === JSON.stringify(expected.sheet.merges),
    `${entry.id}: unexpected merge list`,
  );
  assert(
    worksheet["!cols"]?.length === expected.biff.columnMetadataCount,
    `${entry.id}: column metadata count changed`,
  );

  const actualFixedValues = [];
  for (let row = 0; row < expected.sheet.fixedRows.end; row += 1) {
    const values = [];
    for (let column = 0; column < expected.columns.length; column += 1) {
      values.push(cellValue(worksheet, row, column));
    }
    actualFixedValues.push(values);
  }
  assert(
    JSON.stringify(actualFixedValues) === JSON.stringify(expected.sheet.fixedValues),
    `${entry.id}: fixed rows or exact headers changed`,
  );

  const records = readBiffRecords(bytes);
  const actualReservedCells = [...collectReservedCells(
    records,
    expected.sheet.dataRows.start,
    expected.sheet.dataRows.end,
  )].sort();
  const requiredReservedCells = [...expectedReservedCells(expected)].sort();
  assert(
    JSON.stringify(actualReservedCells) === JSON.stringify(requiredReservedCells),
    `${entry.id}: reserved-cell topology changed`,
  );
  const rowRecordCount = records.filter((record) => record.id === 0x0208).length;
  const columnInfoRecordCount = records.filter((record) => record.id === 0x007d).length;
  assert(
    rowRecordCount === expected.biff.rowRecordCount,
    `${entry.id}: row metadata count changed`,
  );
  assert(
    columnInfoRecordCount === expected.biff.columnInfoRecordCount,
    `${entry.id}: column width record count changed`,
  );
  const fingerprintIds = new Set(
    expected.biff.structureFingerprintRecordIds.map((id) => Number.parseInt(id, 16)),
  );
  const fingerprint = crypto
    .createHash("sha256")
    .update(Buffer.concat(
      records.filter((record) => fingerprintIds.has(record.id)).map((record) => record.raw),
    ))
    .digest("hex");
  assert(
    fingerprint === expected.biff.structureFingerprintSha256,
    `${entry.id}: BIFF structure fingerprint changed`,
  );

  let nonEmptyDataCells = 0;
  for (let row = expected.sheet.dataRows.start - 1; row < expected.sheet.dataRows.end; row += 1) {
    for (let column = 0; column < expected.columns.length; column += 1) {
      const cell = worksheet[XLSX.utils.encode_cell({ r: row, c: column })];
      if (cell?.v !== undefined && cell.v !== null && String(cell.v).trim() !== "") {
        nonEmptyDataCells += 1;
      }
    }
  }

  if (entry.scenario === "blank") {
    assert(nonEmptyDataCells === 0, `${entry.id}: blank fixture contains data`);
  } else {
    const expectedRows = expected.scenarios.partial.rows;
    const expectedNonEmptyDataCells = expectedRows.flat().filter((value) => (
      value !== null && value !== undefined && String(value).trim() !== ""
    )).length;
    assert(
      nonEmptyDataCells === expectedNonEmptyDataCells,
      `${entry.id}: partial fixture data count changed`,
    );
    const actualRows = [];
    const firstDataRow = expected.sheet.dataRows.start - 1;
    for (let row = firstDataRow; row < firstDataRow + expectedRows.length; row += 1) {
      const values = [];
      for (let column = 0; column < expected.columns.length; column += 1) {
        values.push(cellValue(worksheet, row, column));
      }
      actualRows.push(values);
    }
    assert(
      JSON.stringify(actualRows) === JSON.stringify(expectedRows),
      `${entry.id}: synthetic fixture values changed`,
    );
  }

  assert(
    entry.status !== "accepted" || expected.acceptance.status === "accepted",
    `${entry.id}: manifest and expected acceptance status disagree`,
  );
  assert(
    !entry.countsAsAcceptedRealTemplate || entry.status === "accepted",
    `${entry.id}: provisional fixture cannot count as accepted`,
  );
  assert(
    !entry.countsAsAcceptedRealTemplate
      || expected.acceptance.acceptedAsAnonymizedCorpusFixture === true,
    `${entry.id}: accepted fixture lacks corpus acceptance evidence`,
  );
  assert(
    expected.acceptance.countsAsProductXlsExportEvidence === false,
    `${entry.id}: corpus fixture must not claim product .xls export support`,
  );
}

process.stdout.write(`Validated ${manifest.cases.length} template corpus cases.\n`);
