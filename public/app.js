import { commission, freezeReport } from "./models.mjs";
const { Spreadsheet, StreamType } = TXTextControl.TXSheetControl;
const status = document.getElementById("status");
const response = await fetch("/license");
if (!response.ok) throw new Error("Provide your browser license.");
const editor = new Spreadsheet(document.getElementById("sheet"), {
  license: await response.text(),
  fontCatalogURL: "/sheet/fonts/catalog.json",
  fontBaseURL: "/sheet/fonts/",
  locale: "en-US",
  ribbon: { layout: "compact" },
});
await editor.ready;
const sheet = freezeReport(editor.workbook);
document.getElementById("headers").onclick = () => {
  sheet.viewport.freeze({ rows: 1, columns: 2 });
  status.textContent = "Frozen: first row and first two columns.";
};
document.getElementById("choose").onclick = () =>
  editor.ui.selectRange(sheet.range("C4"));
document.getElementById("selected").onclick = () => {
  const address = editor.ui.selection.active;
  const match = /^([A-Z]+)(\d+)$/.exec(address);
  if (!match) throw new Error("Select one worksheet cell.");
  const columns =
    [...match[1]].reduce(
      (value, letter) => value * 26 + letter.charCodeAt(0) - 64,
      0,
    ) - 1;
  const rows = Number(match[2]) - 1;
  sheet.viewport.freeze({ rows, columns });
  status.textContent =
    "Frozen above and left of " +
    address +
    ": " +
    rows +
    " rows and " +
    columns +
    " columns.";
};
document.getElementById("unfreeze").onclick = () => {
  sheet.viewport.reset();
  status.textContent = "Panes unfrozen.";
};
status.textContent =
  "Frozen: first row and first two columns. Scroll the worksheet to inspect the result.";
document.getElementById("export").onclick = async () => {
  try {
    const bytes = await editor.save(StreamType.SpreadsheetML);
    const url = URL.createObjectURL(new Blob([bytes]));
    Object.assign(document.createElement("a"), {
      href: url,
      download: "freeze-panes.xlsx",
    }).click();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
    status.textContent = "Workbook exported.";
  } catch (error) {
    status.textContent = error.message;
  }
};
