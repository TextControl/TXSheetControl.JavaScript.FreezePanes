export function style(sheet, heading, widths) {
  sheet
    .range(heading)
    .format({ bold: true, fillColor: "#762060", textColor: "#ffffff" });
  widths.forEach((pixels, i) => sheet.columns.at(i).setWidth({ pixels }));
}
export function charts(book) {
  const sheet = book.sheets.at(0);
  sheet.rename("Monthly sales");
  sheet.range("A1:D7").setValues([
    ["Month", "North", "South", "Target"],
    ["Jan", 12000, 9000, 20000],
    ["Feb", 14500, 10500, 22000],
    ["Mar", 16000, 12500, 25000],
    ["Apr", 18500, 13000, 28000],
    ["May", 19000, 14500, 30000],
    ["Jun", 22000, 17000, 34000],
  ]);
  style(sheet, "A1:D1", [105, 115, 115, 115]);
  sheet.range("B2:D7").format({ numberFormatCode: "$#,##0" });
  const column = sheet.charts.add({
    type: "column",
    dataRange: "A1:C7",
    title: "Monthly revenue by region",
    seriesIn: "columns",
    anchor: { cell: "F2" },
    size: { width: 580, height: 270 },
  });
  const line = sheet.charts.add({
    type: "line",
    dataRange: "A1:B7",
    title: "North revenue trend",
    seriesIn: "columns",
    anchor: { cell: "F17" },
    size: { width: 580, height: 250 },
  });
  column.update({ elements: { legend: true, dataLabels: true } });
  line.update({ elements: { legend: false, dataLabels: true } });
  return { sheet, column, line };
}
export function registerCommission(book) {
  book.calculation.registerFunction("TC_COMMISSION", {
    minArguments: 2,
    maxArguments: 2,
    evaluate([revenue, rate]) {
      if (
        typeof revenue !== "number" ||
        !Number.isFinite(revenue) ||
        revenue < 0
      )
        throw new TypeError("Revenue must be a nonnegative number.");
      if (
        typeof rate !== "number" ||
        !Number.isFinite(rate) ||
        rate < 0 ||
        rate > 1
      )
        throw new TypeError("Rate must be a number from 0 to 1.");
      return Math.round((revenue * rate + Number.EPSILON) * 100) / 100;
    },
  });
}
export function commission(book) {
  registerCommission(book);
  const sheet = book.sheets.at(0);
  sheet.rename("Commissions");
  sheet.cell("A1").setText("COMMISSION CALCULATOR");
  sheet.cell("A1").format({ bold: true, fontSize: 19, textColor: "#512178" });
  sheet.range("A3:D6").setValues([
    ["Consultant", "Revenue", "Rate", "Commission"],
    ["Alex", 12000, 0.05, null],
    ["Sam", 18500, 0.075, null],
    ["Taylor", 9000, 0.04, null],
  ]);
  for (let row = 4; row <= 6; row++)
    sheet
      .cell("D" + row)
      .setFormula("=TC_COMMISSION(B" + row + ",C" + row + ")");
  sheet.cell("C8").setText("Total");
  sheet.cell("D8").setFormula("=SUM(D4:D6)");
  style(sheet, "A3:D3", [180, 160, 130, 180]);
  sheet.range("B4:B6").format({ numberFormatCode: "$#,##0.00" });
  sheet.range("C4:C6").format({ numberFormatCode: "0.0%" });
  sheet.range("D4:D8").format({ numberFormatCode: "$#,##0.00" });
  const notes = book.sheets.add("Compatibility");
  notes
    .cell("A1")
    .setText(
      "TC_COMMISSION is registered by this application. Excel cannot execute its JavaScript callback.",
    );
  notes.columns.at(0).setWidth({ pixels: 900 });
  return sheet;
}
export function freezeReport(book) {
  const sheet = book.sheets.at(0);
  sheet.rename("Order register");
  const values = [
    [
      "Order ID",
      "Customer",
      "Region",
      "Product",
      "Quantity",
      "Unit price",
      "Revenue",
      "Status",
    ],
  ];
  for (let i = 1; i <= 80; i++)
    values.push([
      "SO-" + String(2600 + i),
      "Customer " + i,
      ["North", "South", "West"][i % 3],
      ["Consulting", "Training", "Hosting"][i % 3],
      2 + (i % 8),
      125,
      null,
      i % 3 ? "Approved" : "Draft",
    ]);
  sheet.range("A1:H81").setValues(values);
  for (let r = 2; r <= 81; r++)
    sheet.cell("G" + r).setFormula("=E" + r + "*F" + r);
  style(sheet, "A1:H1", [140, 190, 130, 190, 120, 150, 150, 140]);
  sheet.range("F2:G81").format({ numberFormatCode: "$#,##0.00" });
  sheet.viewport.freeze({ rows: 1, columns: 2 });
  return sheet;
}
export function dashboardSales(book) {
  const sheet = book.sheets.at(0);
  sheet.rename("Sales");
  const rows = [["Date", "Month", "Region", "Revenue", "Profit", "Units"]];
  for (let m = 1; m <= 6; m++)
    for (let r = 0; r < 3; r++)
      rows.push([
        new Date(Date.UTC(2026, m - 1, 15)).getTime() / 86400000 + 25569,
        ["Jan", "Feb", "Mar", "Apr", "May", "Jun"][m - 1],
        ["North", "South", "West"][r],
        8000 + m * 1100 + r * 650,
        2000 + m * 250 + r * 100,
        40 + m * 5 + r * 3,
      ]);
  sheet.range("A1:F19").setValues(rows);
  style(sheet, "A1:F1", [145, 100, 130, 150, 150, 100]);
  sheet.range("A2:A19").format({ numberFormatCode: "yyyy-mm-dd" });
  sheet.range("D2:E19").format({ numberFormatCode: "$#,##0" });
  return sheet;
}
