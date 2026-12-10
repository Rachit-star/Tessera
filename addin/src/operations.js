function isEmptyCell(v) {
  return v === null || v === undefined || String(v).trim() === "";
}

async function loadSheetTable(context, sheetName) {
  const sheet = context.workbook.worksheets.getItemOrNullObject(sheetName);
  sheet.load("isNullObject");
  await context.sync();

  if (sheet.isNullObject) {
    throw new Error(`Sheet "${sheetName}" not found.`);
  }

  const used = sheet.getUsedRangeOrNullObject(true);
  used.load(["isNullObject", "address", "rowIndex", "columnIndex", "rowCount", "columnCount", "values"]);
  await context.sync();

  if (used.isNullObject || used.rowCount < 2) {
    throw new Error(`Sheet "${sheetName}" has no data rows.`);
  }

  const values = used.values;
  const headerIdx = values.findIndex((row) => row.some((c) => !isEmptyCell(c)));
  if (headerIdx === -1) {
    throw new Error(`Sheet "${sheetName}" has no headers.`);
  }

  const headers = values[headerIdx].map((h, i) =>
    isEmptyCell(h) ? `Column_${i + 1}` : String(h).trim()
  );
  const dataRows = values.slice(headerIdx + 1);

  return { sheet, used, headerIdx, headers, dataRows };
}

function getColumnIndex(headers, columnName) {
  const idx = headers.indexOf(columnName);
  if (idx === -1) {
    throw new Error(`Column "${columnName}" not found. Available: ${headers.join(", ")}`);
  }
  return idx;
}

async function getOrCreateSheet(context, sheetName) {
  let target = context.workbook.worksheets.getItemOrNullObject(sheetName);
  target.load("isNullObject");
  await context.sync();

  if (target.isNullObject) {
    target = context.workbook.worksheets.add(sheetName);
    await context.sync();
  } else {
    const used = target.getUsedRangeOrNullObject(true);
    used.load("isNullObject");
    await context.sync();
    if (!used.isNullObject) {
      used.clear(Excel.ClearApplyTo.contents);
      await context.sync();
    }
  }
  return target;
}

async function writeTable(context, sheet, headers, rows) {
  const output = [headers, ...rows];
  const range = sheet.getRangeByIndexes(0, 0, output.length, headers.length);
  range.values = output;
  range.load("address");
  await context.sync();
  return range.address;
}

async function execCreateSheet(params) {
  return Excel.run(async (context) => {
    const existing = context.workbook.worksheets.getItemOrNullObject(params.name);
    existing.load("isNullObject");
    await context.sync();

    if (!existing.isNullObject) {
      throw new Error(`Sheet "${params.name}" already exists.`);
    }

    const created = context.workbook.worksheets.add(params.name);
    created.load("name");
    await context.sync();

    return {
      success: true,
      operation: "create_sheet",
      affected_range: `${created.name}!A1`,
      rows_changed: 0,
      message: `Created sheet "${created.name}".`,
    };
  });
}

async function execSortRange(params) {
  return Excel.run(async (context) => {
    const { sheet, used, headerIdx, headers, dataRows } = await loadSheetTable(context, params.sheet);
    const colIdx = getColumnIndex(headers, params.column);
    const dir = params.ascending ? 1 : -1;

    const sorted = [...dataRows].sort((a, b) => {
      const va = a[colIdx];
      const vb = b[colIdx];
      if (isEmptyCell(va) && isEmptyCell(vb)) return 0;
      if (isEmptyCell(va)) return 1;
      if (isEmptyCell(vb)) return -1;

      const na = Number(va);
      const nb = Number(vb);
      if (!Number.isNaN(na) && !Number.isNaN(nb)) {
        return (na - nb) * dir;
      }
      return String(va).localeCompare(String(vb)) * dir;
    });

    const dataStartRow = used.rowIndex + headerIdx + 1;
    const writeRange = sheet.getRangeByIndexes(
      dataStartRow,
      used.columnIndex,
      sorted.length,
      headers.length
    );
    writeRange.values = sorted;
    writeRange.load("address");
    await context.sync();

    return {
      success: true,
      operation: "sort_range",
      affected_range: writeRange.address,
      rows_changed: sorted.length,
      message: `Sorted "${params.sheet}" by "${params.column}" (${params.ascending ? "ASC" : "DESC"}).`,
    };
  });
}

async function execFilterRows(params) {
  return Excel.run(async (context) => {
    const { headers, dataRows } = await loadSheetTable(context, params.sheet);
    const colIdx = getColumnIndex(headers, params.column);

    const filtered = dataRows.filter((row) => {
      const cell = row[colIdx];
      if (isEmptyCell(cell)) return false;

      if (params.operator === "equals") {
        return String(cell).toLowerCase() === String(params.value).toLowerCase();
      }
      if (params.operator === "not_equals") {
        return String(cell).toLowerCase() !== String(params.value).toLowerCase();
      }
      if (params.operator === "contains") {
        return String(cell).toLowerCase().includes(String(params.value).toLowerCase());
      }
      if (params.operator === "greater_than") {
        return Number(cell) > Number(params.value);
      }
      if (params.operator === "less_than") {
        return Number(cell) < Number(params.value);
      }
      return false;
    });

    const target = await getOrCreateSheet(context, params.target_sheet);
    const address = await writeTable(context, target, headers, filtered);

    return {
      success: true,
      operation: "filter_rows",
      affected_range: address,
      rows_changed: filtered.length,
      message: `Copied ${filtered.length} matching row(s) to "${params.target_sheet}".`,
    };
  });
}

async function execRemoveDuplicates(params) {
  return Excel.run(async (context) => {
    const { sheet, used, headerIdx, headers, dataRows } = await loadSheetTable(context, params.sheet);
    const keyIndices =
      params.columns && params.columns.length > 0
        ? params.columns.map((c) => getColumnIndex(headers, c))
        : headers.map((_, i) => i);

    const seen = new Set();
    const uniqueRows = [];

    for (const row of dataRows) {
      const key = JSON.stringify(keyIndices.map((i) => String(row[i] ?? "").trim()));
      if (!seen.has(key)) {
        seen.add(key);
        uniqueRows.push(row);
      }
    }

    const removed = dataRows.length - uniqueRows.length;
    used.clear(Excel.ClearApplyTo.contents);
    await context.sync();

    const writeRange = sheet.getRangeByIndexes(
      used.rowIndex + headerIdx,
      used.columnIndex,
      uniqueRows.length + 1,
      headers.length
    );
    writeRange.values = [headers, ...uniqueRows];
    writeRange.load("address");
    await context.sync();

    return {
      success: true,
      operation: "remove_duplicates",
      affected_range: writeRange.address,
      rows_changed: removed,
      message: `Removed ${removed} duplicate row(s) from "${params.sheet}".`,
    };
  });
}

async function execAddFormulaColumn(params) {
  return Excel.run(async (context) => {
    const { sheet, used, headerIdx, headers, dataRows } = await loadSheetTable(context, params.sheet);
    if (headers.includes(params.new_column)) {
      throw new Error(`Column "${params.new_column}" already exists.`);
    }

    const newColIndex = used.columnIndex + headers.length;
    const headerRowExcel = used.rowIndex + headerIdx;

    const headerCell = sheet.getCell(headerRowExcel, newColIndex);
    headerCell.values = [[params.new_column]];

    const formulas = dataRows.map((_, i) => {
      const excelRowNumber = headerRowExcel + 2 + i; // 1-based Excel row
      return [params.formula_template.replaceAll("{row}", String(excelRowNumber))];
    });

    const formulaRange = sheet.getRangeByIndexes(
      headerRowExcel + 1,
      newColIndex,
      formulas.length,
      1
    );
    formulaRange.formulas = formulas;
    formulaRange.load("address");
    await context.sync();

    return {
      success: true,
      operation: "add_formula_column",
      affected_range: formulaRange.address,
      rows_changed: formulas.length,
      message: `Added formula column "${params.new_column}" to "${params.sheet}".`,
    };
  });
}

async function execGroupSummary(params) {
  return Excel.run(async (context) => {
    const { headers, dataRows } = await loadSheetTable(context, params.sheet);
    const groupIdx = getColumnIndex(headers, params.group_by);
    const valIdx = getColumnIndex(headers, params.value_column);

    const groups = new Map();
    for (const row of dataRows) {
      const key = isEmptyCell(row[groupIdx]) ? "(Empty)" : String(row[groupIdx]).trim();
      if (!groups.has(key)) groups.set(key, []);

      if (params.agg === "count") {
        groups.get(key).push(1);
      } else {
        const num = Number(row[valIdx]);
        if (!Number.isNaN(num) && !isEmptyCell(row[valIdx])) {
          groups.get(key).push(num);
        }
      }
    }

    const summaryRows = [];
    for (const [key, nums] of groups.entries()) {
      let val = 0;
      if (params.agg === "count") {
        val = nums.length;
      } else if (nums.length > 0) {
        if (params.agg === "sum") val = nums.reduce((a, b) => a + b, 0);
        if (params.agg === "average") val = nums.reduce((a, b) => a + b, 0) / nums.length;
        if (params.agg === "min") val = Math.min(...nums);
        if (params.agg === "max") val = Math.max(...nums);
        val = Math.round(val * 100) / 100;
      }
      summaryRows.push([key, val]);
    }

    const outHeaders = [params.group_by, `${params.agg}_${params.value_column}`];
    const target = await getOrCreateSheet(context, params.target_sheet);
    const address = await writeTable(context, target, outHeaders, summaryRows);

    return {
      success: true,
      operation: "group_summary",
      affected_range: address,
      rows_changed: summaryRows.length,
      message: `Created "${params.target_sheet}" with ${summaryRows.length} group(s).`,
    };
  });
}

const EXECUTORS = {
  create_sheet: execCreateSheet,
  sort_range: execSortRange,
  filter_rows: execFilterRows,
  remove_duplicates: execRemoveDuplicates,
  add_formula_column: execAddFormulaColumn,
  group_summary: execGroupSummary,
};

export async function runOperations(operations) {
  const results = [];

  for (let i = 0; i < operations.length; i++) {
    const op = operations[i];
    const fn = EXECUTORS[op.operation];
    if (!fn) {
      results.push({
        step: i + 1,
        success: false,
        operation: op.operation,
        message: `Unsupported operation "${op.operation}".`,
      });
      break;
    }

    try {
      const res = await fn(op.parameters);
      results.push({ step: i + 1, ...res });
    } catch (err) {
      results.push({
        step: i + 1,
        success: false,
        operation: op.operation,
        message: err.message,
      });
      break;
    }
  }

  return results;
}