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