const assert = require("node:assert/strict");
const test = require("node:test");

const XLSX = require("../static/vendor/xlsx.full.min.js");
const ExcelProcessing = require("../static/excel-processing.js");

assert.equal(XLSX.version, "0.20.3");

function makeWorkbookBytes(rows, bookType = "xlsx") {
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), "留言");
  return XLSX.write(workbook, { bookType, type: "array", cellDates: true });
}

test("inspects headers after introductory rows", () => {
  const bytes = makeWorkbookBytes([
    ["留言导出"],
    ["提交时间", "留言内容"],
    [new Date(2024, 11, 1, 9, 30), "你好"],
  ]);
  const workbook = ExcelProcessing.readWorkbook("留言.xlsx", bytes, XLSX);
  const [sheet] = ExcelProcessing.inspectWorkbook(workbook);

  assert.equal(sheet.default_header_row, 2);
  assert.equal(sheet.default_date_column_index, 0);
  assert.equal(sheet.include_by_default, true);
});

test("filters inclusive datetime bounds and writes formula-like text safely", () => {
  const message = '=HYPERLINK("https://example.invalid","打开")';
  const bytes = makeWorkbookBytes([
    ["留言时间", "留言内容"],
    [new Date(2024, 11, 1, 9, 59, 59), "开始前一秒"],
    [new Date(2024, 11, 1, 10, 0, 0), message],
    ["2024年12月1日 11:30:00", "结束时刻"],
    ["不是日期", "跳过"],
  ]);
  const workbook = ExcelProcessing.readWorkbook("边界.xlsx", bytes, XLSX);
  const { outputBytes, summary } = ExcelProcessing.filterWorkbook(
    workbook,
    [{ sheet_index: 0, header_row: 1, date_column_index: 0 }],
    "2024-12-01T10:00:00",
    "2024-12-01T11:30:00",
    XLSX,
  );
  const output = XLSX.read(outputBytes, { type: "array", cellDates: false, cellNF: true });
  const outputSheet = output.Sheets[output.SheetNames[0]];

  assert.equal(summary.record_count, 2);
  assert.equal(summary.unreadable_dates, 1);
  assert.equal(XLSX.SSF.parse_date_code(outputSheet.A2.v).H, 10);
  assert.equal(XLSX.SSF.is_date(outputSheet.A2.z), true);
  assert.equal(outputSheet.B2.t, "s");
  assert.equal(outputSheet.B2.v, message);
  assert.equal(XLSX.utils.sheet_to_json(outputSheet, { header: 1 }).length, 3);
});

test("reads legacy xls workbooks in the browser processor", () => {
  const bytes = makeWorkbookBytes([
    ["日期", "内容"],
    ["2024/12/07", "旧版 Excel"],
  ], "biff8");
  const workbook = ExcelProcessing.readWorkbook("旧版.xls", bytes, XLSX);

  assert.equal(workbook.sheets[0].name, "留言");
  assert.equal(workbook.sheets[0].rows[1][1], "旧版 Excel");
});

test("reads UTF-8 CSV with quoted commas", () => {
  const csv = "\ufeff留言时间,留言内容\n2024-12-01 10:00:00,\"含,逗号\"\n";
  const workbook = ExcelProcessing.readWorkbook("留言.csv", Buffer.from(csv, "utf8"), XLSX);
  const inspected = ExcelProcessing.inspectWorkbook(workbook);

  assert.equal(workbook.sheets.length, 1);
  assert.equal(workbook.sheets[0].rows[1][1], "含,逗号");
  assert.equal(inspected[0].default_date_column_index, 0);
});

test("decodes common GB18030 CSV content", () => {
  const chineseHeader = Buffer.from([0xc1, 0xf4, 0xd1, 0xd4, 0xca, 0xb1, 0xbc, 0xe4]);
  const chineseContent = Buffer.from([0xc9, 0xcf, 0xba, 0xa3]);
  const body = Buffer.from(",content\n2024-12-01 10:00:00,", "ascii");
  const bytes = Buffer.concat([chineseHeader, body, chineseContent, Buffer.from("\n", "ascii")]);
  const workbook = ExcelProcessing.readWorkbook("留言-gbk.csv", bytes, XLSX);

  assert.equal(workbook.sheets[0].rows[0][0], "留言时间");
  assert.equal(workbook.sheets[0].rows[1][1], "上海");
});

test("preserves the 1904 date system in generated workbooks", () => {
  const source = XLSX.utils.book_new();
  source.Workbook = { WBProps: { date1904: true } };
  const worksheet = XLSX.utils.aoa_to_sheet([
    ["日期", "内容"],
    [new Date(2024, 11, 7, 8, 30), "1904 日期系统"],
  ]);
  worksheet.A2.t = "n";
  worksheet.A2.v = (Date.UTC(2024, 11, 7, 8, 30) - Date.UTC(1899, 11, 30)) / 86_400_000 - 1462;
  worksheet.A2.z = "m/d/yy h:mm";
  XLSX.utils.book_append_sheet(source, worksheet, "留言");
  const bytes = XLSX.write(source, { bookType: "xlsx", type: "array" });
  const workbook = ExcelProcessing.readWorkbook("1904.xlsx", bytes, XLSX);
  const { outputBytes } = ExcelProcessing.filterWorkbook(
    workbook,
    [{ sheet_index: 0, header_row: 1, date_column_index: 0 }],
    "2024-12-07T08:00:00",
    "2024-12-07T09:00:00",
    XLSX,
  );
  const output = XLSX.read(outputBytes, { type: "array", cellDates: false });
  const dateCell = output.Sheets[output.SheetNames[0]].A2;
  const parsedDate = XLSX.SSF.parse_date_code(dateCell.v, { date1904: output.Workbook.WBProps.date1904 });

  assert.equal(workbook.date1904, true);
  assert.equal(output.Workbook.WBProps.date1904, true);
  assert.equal(parsedDate.y, 2024);
  assert.equal(parsedDate.H, 8);
  assert.equal(parsedDate.M, 30);
});

test("rejects unsupported extensions", () => {
  assert.throws(
    () => ExcelProcessing.readWorkbook("留言.txt", new Uint8Array([1]), XLSX),
    /仅支持/,
  );
});
