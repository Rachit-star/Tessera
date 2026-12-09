export async function getWorkbookInfo() {
  return Excel.run(async (context) => {
    const workbook = context.workbook;
    const sheets = workbook.worksheets;
    const activeSheet = sheets.getActiveWorksheet();

    workbook.load("name");
    sheets.load("items/name");
    activeSheet.load("name");

    await context.sync();

    return {
      workbookName: workbook.name || "Unsaved Workbook",
      activeSheet: activeSheet.name,
      sheetNames: sheets.items.map((sheet) => sheet.name),
    };
  });
}

export async function getSelectedRange() {
  return Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load(["address", "rowCount", "columnCount", "values"]);

    await context.sync();

    return {
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      values: range.values,
    };
  });
}

export async function extractWorkbookSnapshot(maxRows = 500) {
  return Excel.run(async (context) => {
    const workbook = context.workbook;
    const sheets = workbook.worksheets;

    workbook.load("name");
    sheets.load("items/name");
    await context.sync();

    const meta = sheets.items.map((sheet) => {
      const used = sheet.getUsedRangeOrNullObject(true);
      used.load(["isNullObject", "address", "rowCount", "columnCount", "rowIndex", "columnIndex"]);
      const tables = sheet.tables;
      tables.load("items/name");
      return { sheet, used, tables };
    });
    await context.sync();

    const loaded = meta.map(({ sheet, used, tables }) => {
      if (used.isNullObject) {
        return { sheet, used, tables, readRange: null };
      }
      const rowsToRead = Math.min(used.rowCount, maxRows);
      const readRange = sheet.getRangeByIndexes(
        used.rowIndex,
        used.columnIndex,
        rowsToRead,
        used.columnCount
      );
      readRange.load(["values", "formulas"]);
      return { sheet, used, tables, readRange };
    });
    await context.sync();

    return {
      workbook_name: workbook.name || "Unsaved Workbook",
      sheets: loaded.map(({ sheet, used, tables, readRange }) => {
        if (!readRange) {
          return {
            name: sheet.name,
            is_empty: true,
            address: null,
            total_rows: 0,
            total_columns: 0,
            tables: [],
            values: [],
            formulas: [],
          };
        }
        return {
          name: sheet.name,
          is_empty: false,
          address: used.address,
          total_rows: used.rowCount,
          total_columns: used.columnCount,
          tables: tables.items.map((t) => t.name),
          values: readRange.values,
          formulas: readRange.formulas,
        };
      }),
    };
  });
}