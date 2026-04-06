/**
 * Expense Tracker Builder for Google Sheets
 * Version 3
 *
 * Fixes:
 * - Dashboard category values now use row-by-row formulas for reliability
 * - Daily chart series labels are forced from header row
 * - Repair function updates an existing live sheet without clearing expenses
 */

function buildExpenseTracker() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const YEAR = 2026;
  const MAX_ROWS = 30000;

  const sheetNames = ["Setup", "Expenses", "Dashboard", "Monthly Summary"];
  const sheets = {};
  sheetNames.forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    sh.clear();
    sh.clearFormats();
    sh.clearConditionalFormatRules();
    sheets[name] = sh;
  });

  const setup = sheets["Setup"];
  const expenses = sheets["Expenses"];
  const dashboard = sheets["Dashboard"];
  const monthly = sheets["Monthly Summary"];

  setupSheet_(setup);
  expensesSheet_(expenses, setup, MAX_ROWS);
  dashboardSheet_(dashboard, MAX_ROWS);
  monthlySummarySheet_(monthly, YEAR);

  [setup, expenses, dashboard, monthly].forEach(sh => {
    sh.getDataRange().setVerticalAlignment("middle");
  });

  SpreadsheetApp.flush();
}

function repairTracker() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const YEAR = 2026;
  const MAX_ROWS = 30000;

  const setup = ss.getSheetByName("Setup");
  const expenses = ss.getSheetByName("Expenses");
  const dashboard = ss.getSheetByName("Dashboard");
  const monthly = ss.getSheetByName("Monthly Summary");

  if (!setup || !expenses || !dashboard || !monthly) {
    throw new Error("Missing one or more required sheets. Run buildExpenseTracker() first.");
  }

  setupRepair_(setup);
  expensesRepair_(expenses, setup, MAX_ROWS);
  dashboardRepair_(dashboard, MAX_ROWS);
  monthlyRepair_(monthly, YEAR);

  SpreadsheetApp.flush();
}

function setupSheet_(setup) {
  setup.getRange("A1").setValue("Expense Tracker Setup").setFontWeight("bold").setFontSize(14);

  setup.getRange("A3").setValue("People").setFontWeight("bold");
  setup.getRange("A4:A5").setValues([["RMG"], ["MD"]]);

  setup.getRange("C3").setValue("Individual Categories").setFontWeight("bold");
  setup.getRange("C4:C10").setValues([
    ["Travel"],
    ["Online Shopping"],
    ["Food"],
    ["Miscellaneous"],
    ["Health"],
    ["Parlour"],
    ["Entertainment"]
  ]);

  setup.getRange("E3").setValue("Shared Categories").setFontWeight("bold");
  setup.getRange("E4:E11").setValues([
    ["Online Shopping"],
    ["Groceries"],
    ["Mimi"],
    ["Bills"],
    ["Dining"],
    ["Travel"],
    ["Household Expenses"],
    ["Gifting"]
  ]);

  setup.getRange("G3").setValue("Expense Type").setFontWeight("bold");
  setup.getRange("G4:G5").setValues([["Individual"], ["Shared"]]);

  setup.getRange("I3").setValue("Paid By").setFontWeight("bold");
  setup.getRange("I4:I6").setValues([["RMG"], ["MD"], ["Split"]]);

  setup.getRange("K3").setValue("All Categories (Auto)").setFontWeight("bold");
  setup.getRange("K4").setFormula('=SORT(UNIQUE(FILTER({C4:C;E4:E},{C4:C;E4:E}<>"")))');

  setup.setFrozenRows(3);
  setup.setColumnWidths(1, 11, 150);
  setup.getRange("A1:K3").setBackground("#d9ead3");
}

function setupRepair_(setup) {
  if (!setup.getRange("K4").getFormula()) {
    setup.getRange("K3").setValue("All Categories (Auto)").setFontWeight("bold");
    setup.getRange("K4").setFormula('=SORT(UNIQUE(FILTER({C4:C;E4:E},{C4:C;E4:E}<>"")))');
  }
}

function expensesSheet_(expenses, setup, MAX_ROWS) {
  const headers = [[
    "Date", "Month Start", "Description", "Expense Type", "Category",
    "Amount", "Paid By", "RMG Paid", "MD Paid", "Notes"
  ]];

  expenses.getRange(1, 1, 1, headers[0].length).setValues(headers)
    .setFontWeight("bold")
    .setBackground("#cfe2f3");
  expenses.setFrozenRows(1);

  ensureRows_(expenses, MAX_ROWS + 10);

  expensesRepair_(expenses, setup, MAX_ROWS);

  expenses.setColumnWidths(1, 1, 110);
  expenses.setColumnWidths(2, 1, 110);
  expenses.setColumnWidths(3, 1, 240);
  expenses.setColumnWidths(4, 2, 140);
  expenses.setColumnWidths(6, 1, 100);
  expenses.setColumnWidths(7, 3, 100);
  expenses.setColumnWidths(10, 1, 180);
}

function expensesRepair_(expenses, setup, MAX_ROWS) {
  ensureRows_(expenses, MAX_ROWS + 10);

  expenses.getRange(`B2:B${MAX_ROWS}`)
    .setFormulaR1C1('=IF(RC[-1]="","",EOMONTH(RC[-1],-1)+1)');

  expenses.getRange(`H2:H${MAX_ROWS}`)
    .setFormulaR1C1('=IF(RC[-2]="","",IF(RC[-1]="RMG",RC[-2],IF(RC[-1]="Split",RC[-2]/2,0)))');

  expenses.getRange(`I2:I${MAX_ROWS}`)
    .setFormulaR1C1('=IF(RC[-3]="","",IF(RC[-2]="MD",RC[-3],IF(RC[-2]="Split",RC[-3]/2,0)))');

  expenses.getRange(`A2:A${MAX_ROWS}`).setNumberFormat("dd-mm-yyyy");
  expenses.getRange(`B2:B${MAX_ROWS}`).setNumberFormat("dd-mm-yyyy");
  expenses.getRange(`F2:I${MAX_ROWS}`).setNumberFormat("0.00");

  const expenseTypeRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(setup.getRange("G4:G5"), true)
    .setAllowInvalid(false)
    .build();
  expenses.getRange(`D2:D${MAX_ROWS}`).setDataValidation(expenseTypeRule);

  const paidByRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(setup.getRange("I4:I6"), true)
    .setAllowInvalid(false)
    .build();
  expenses.getRange(`G2:G${MAX_ROWS}`).setDataValidation(paidByRule);

  const categoryRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(setup.getRange("K4:K400"), true)
    .setAllowInvalid(false)
    .build();
  expenses.getRange(`E2:E${MAX_ROWS}`).setDataValidation(categoryRule);
}

function dashboardSheet_(dashboard, MAX_ROWS) {
  dashboard.getRange("A1").setValue("Dashboard").setFontWeight("bold").setFontSize(14);

  dashboard.getRange("A3").setValue("Selected Month").setFontWeight("bold");
  dashboard.getRange("B3").setFormula(
    '=IFERROR(EOMONTH(MAX(FILTER(Expenses!A2:A,Expenses!A2:A<>"")),-1)+1,DATE(2026,1,1))'
  );
  dashboard.getRange("B3").setNumberFormat("dd-mm-yyyy");

  dashboard.getRange("A5").setValue("Total Spend").setFontWeight("bold");
  dashboard.getRange("A6").setValue("RMG Spend").setFontWeight("bold");
  dashboard.getRange("A7").setValue("MD Spend").setFontWeight("bold");

  dashboard.getRange("B5").setFormula('=SUMIF(Expenses!B:B,B3,Expenses!F:F)');
  dashboard.getRange("B6").setFormula('=SUMIF(Expenses!B:B,B3,Expenses!H:H)');
  dashboard.getRange("B7").setFormula('=SUMIF(Expenses!B:B,B3,Expenses!I:I)');

  dashboard.getRange("A9").setValue("Category").setFontWeight("bold").setBackground("#f4cccc");
  dashboard.getRange("B9").setValue("Amount").setFontWeight("bold").setBackground("#f4cccc");

  dashboard.getRange("D9").setValue("Date").setFontWeight("bold").setBackground("#d9ead3");
  dashboard.getRange("E9").setValue("Total").setFontWeight("bold").setBackground("#d9ead3");
  dashboard.getRange("F9").setValue("RMG").setFontWeight("bold").setBackground("#d9ead3");
  dashboard.getRange("G9").setValue("MD").setFontWeight("bold").setBackground("#d9ead3");

  dashboardRepair_(dashboard, MAX_ROWS);

  dashboard.setColumnWidths(1, 2, 160);
  dashboard.setColumnWidths(4, 4, 110);
  dashboard.getRange("A1:G9").setBackground("#d9ead3");
}

function dashboardRepair_(dashboard, MAX_ROWS) {
  dashboard.getRange("B3").setFormula(
    '=IFERROR(EOMONTH(MAX(FILTER(Expenses!A2:A,Expenses!A2:A<>"")),-1)+1,DATE(2026,1,1))'
  );
  dashboard.getRange("B3").setNumberFormat("dd-mm-yyyy");

  dashboard.getRange("B5").setFormula('=SUMIF(Expenses!B:B,B3,Expenses!F:F)');
  dashboard.getRange("B6").setFormula('=SUMIF(Expenses!B:B,B3,Expenses!H:H)');
  dashboard.getRange("B7").setFormula('=SUMIF(Expenses!B:B,B3,Expenses!I:I)');
  dashboard.getRange("B5:B7").setNumberFormat("0.00");

  // Category list from setup
  dashboard.getRange("A10").setFormula('=FILTER(Setup!K4:K,Setup!K4:K<>"")');

  // Clear old category formulas and write row-by-row formulas for reliability
  dashboard.getRange("B10:B300").clearContent();
  for (let r = 10; r <= 300; r++) {
    dashboard.getRange(r, 2).setFormula(
      `=IF(A${r}="","",SUMIFS(Expenses!$F:$F,Expenses!$B:$B,$B$3,Expenses!$E:$E,A${r}))`
    );
  }
  dashboard.getRange("B10:B300").setNumberFormat("0.00");

  // Day-wise table
  dashboard.getRange("D10").setFormula('=SEQUENCE(DAY(EOMONTH($B$3,0)),1,$B$3,1)');
  dashboard.getRange("D10:D40").setNumberFormat("dd-mm-yyyy");

  dashboard.getRange("E10:E40").clearContent();
  dashboard.getRange("F10:F40").clearContent();
  dashboard.getRange("G10:G40").clearContent();

  for (let r = 10; r <= 40; r++) {
    dashboard.getRange(r, 5).setFormula(`=IF(D${r}="","",SUMIF(Expenses!$A:$A,D${r},Expenses!$F:$F))`);
    dashboard.getRange(r, 6).setFormula(`=IF(D${r}="","",SUMIF(Expenses!$A:$A,D${r},Expenses!$H:$H))`);
    dashboard.getRange(r, 7).setFormula(`=IF(D${r}="","",SUMIF(Expenses!$A:$A,D${r},Expenses!$I:$I))`);
  }
  dashboard.getRange("E10:G40").setNumberFormat("0.00");

  dashboard.getRange("D42").setValue("Daily Spend Chart").setFontWeight("bold").setFontSize(12);

  // Rebuild chart with explicit header row
  const existingCharts = dashboard.getCharts();
  existingCharts.forEach(chart => dashboard.removeChart(chart));

  const chart = dashboard.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(dashboard.getRange("D9:G40"))
    .setNumHeaders(1)
    .setPosition(44, 4, 0, 0)
    .setOption('title', 'Daily Expenses for Selected Month')
    .setOption('legend', { position: 'top', textStyle: { fontSize: 12 } })
    .setOption('hAxis', { slantedText: true, slantedTextAngle: 45, textStyle: { fontSize: 10 } })
    .setOption('vAxis', { textStyle: { fontSize: 11 } })
    .setOption('width', 980)
    .setOption('height', 420)
    .setOption('useFirstColumnAsDomain', true)
    .build();

  dashboard.insertChart(chart);
}

function monthlySummarySheet_(monthly, YEAR) {
  monthly.getRange("A1").setValue("Monthly Summary (2026)").setFontWeight("bold").setFontSize(14);

  const monthStarts = [];
  for (let m = 1; m <= 12; m++) monthStarts.push([new Date(YEAR, m - 1, 1)]);
  monthly.getRange(3, 1, 12, 1).setValues(monthStarts).setNumberFormat("mmm-yyyy");

  monthly.getRange("A2").setValue("Month").setFontWeight("bold").setBackground("#ead1dc");
  monthly.getRange("B2").setValue("Total").setFontWeight("bold").setBackground("#ead1dc");
  monthly.getRange("C2").setValue("RMG").setFontWeight("bold").setBackground("#ead1dc");
  monthly.getRange("D2").setValue("MD").setFontWeight("bold").setBackground("#ead1dc");

  monthly.getRange("F2").setValue("Category Trend").setFontWeight("bold").setFontSize(12);
  monthly.getRange("F3").setValue("Category").setFontWeight("bold").setBackground("#fff2cc");
  for (let c = 7; c <= 18; c++) {
    monthly.getRange(3, c).setValue(new Date(YEAR, c - 7, 1)).setNumberFormat("mmm");
    monthly.getRange(3, c).setFontWeight("bold").setBackground("#fff2cc");
  }

  monthlyRepair_(monthly, YEAR);

  monthly.getRange("A1:R3").setBackground("#d9ead3");
  monthly.setColumnWidths(1, 1, 110);
  monthly.setColumnWidths(2, 3, 100);
  monthly.setColumnWidths(6, 1, 160);
  monthly.setColumnWidths(7, 12, 90);
}

function monthlyRepair_(monthly, YEAR) {
  for (let r = 3; r <= 14; r++) {
    monthly.getRange(r, 2).setFormula(`=SUMIF(Expenses!B:B,A${r},Expenses!F:F)`);
    monthly.getRange(r, 3).setFormula(`=SUMIF(Expenses!B:B,A${r},Expenses!H:H)`);
    monthly.getRange(r, 4).setFormula(`=SUMIF(Expenses!B:B,A${r},Expenses!I:I)`);
  }

  monthly.getRange("F4").setFormula('=FILTER(Setup!K4:K,Setup!K4:K<>"")');

  for (let r = 4; r <= 300; r++) {
    for (let c = 7; c <= 18; c++) {
      monthly.getRange(r, c).setFormula(
        `=IF($F${r}="","",SUMIFS(Expenses!$F:$F,Expenses!$B:$B,DATE(${YEAR},${c - 6},1),Expenses!$E:$E,$F${r}))`
      );
    }
  }
}

function addDummyExpenses() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Expenses");
  if (!sh) throw new Error("Run buildExpenseTracker() first.");

  const rows = [
    [new Date(2026, 0, 1), "", "Big annual payment", "Shared", "Dining", 20000, "RMG", "", "", ""],
    [new Date(2026, 0, 2), "", "Lunch", "Shared", "Dining", 1000, "Split", "", "", ""],
    [new Date(2026, 0, 3), "", "Groceries weekly", "Shared", "Groceries", 2100, "Split", "", "", ""],
    [new Date(2026, 0, 8), "", "Medicine", "Individual", "Health", 1499, "MD", "", "", ""],
    [new Date(2026, 1, 1), "", "Electricity bill", "Shared", "Bills", 1850, "MD", "", "", ""],
    [new Date(2026, 1, 2), "", "Cab ride", "Individual", "Travel", 280, "RMG", "", "", ""]
  ];

  sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  sh.getRange(2, 1, rows.length, 1).setNumberFormat("dd-mm-yyyy");
}

function ensureRows_(sheet, minRows) {
  const currentRows = sheet.getMaxRows();
  if (currentRows < minRows) {
    sheet.insertRowsAfter(currentRows, minRows - currentRows);
  }
}
