import fs from "node:fs/promises";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = "outputs/xiaohs_peripheral_tracker";
await fs.mkdir(outputDir, { recursive: true });
console.log("start");

const workbook = Workbook.create();
const logSheet = workbook.worksheets.add("素材记录");
const dashboard = workbook.worksheets.add("统计看板");
const dict = workbook.worksheets.add("方向词库");
console.log("sheets created");

const directions = [
  "有趣外设",
  "桌搭好物",
  "桌面数码",
  "宿舍桌搭",
  "办公室外设",
  "低预算桌搭",
  "程序员桌搭",
  "电竞桌搭",
  "极简桌搭",
  "显示器支架",
  "屏幕挂灯",
  "扩展坞",
  "人体工学鼠标",
  "桌面收纳/理线",
];

dict.showGridLines = false;
console.log("dict gridlines");
dict.getRange("A1:B1").values = [["方向", "说明"]];
console.log("dict header values");
dict.getRange("A2:B15").values = directions.map((name) => [name, "录入时可从下拉菜单选择"]);
console.log("dict body values");
dict.getRange("A1:B1").format = {
  fill: "#111827",
  font: { bold: true, color: "#FFFFFF" },
};
console.log("dict header format");
dict.getRange("A1:B15").format.borders = { preset: "outside", style: "thin", color: "#D1D5DB" };
console.log("dict borders");

logSheet.showGridLines = false;
console.log("log gridlines");
logSheet.getRange("A1:O1").values = [[
  "日期",
  "标题",
  "方向",
  "来源/链接",
  "曝光",
  "点击率",
  "观看数",
  "收藏",
  "评论",
  "涨粉",
  "互动数",
  "收藏率",
  "评论率",
  "转粉率",
  "结论",
]];
console.log("log headers");

const table = logSheet.tables.add("A1:O101", true, "ContentLog");
console.log("log table");
table.style = "TableStyleMedium2";
table.showFilterButton = true;
console.log("log table style");

logSheet.getRange("A1:O1").format = {
  fill: "#2563EB",
  font: { bold: true, color: "#FFFFFF" },
  wrapText: true,
};
console.log("log header format");
logSheet.getRange("A2:A101").format.numberFormat = "yyyy-mm-dd";
console.log("log date format");
logSheet.getRange("E2:E101").format.numberFormat = "#,##0";
logSheet.getRange("F2:F101").format.numberFormat = "0.0%";
logSheet.getRange("G2:K101").format.numberFormat = "#,##0";
logSheet.getRange("L2:N101").format.numberFormat = "0.0%";
console.log("log number formats");
logSheet.getRange("B1:B101").format.wrapText = true;
logSheet.getRange("O1:O101").format.wrapText = true;
logSheet.freezePanes.freezeRows(1);
console.log("log wrap freeze");

logSheet.getRange("K2").formulas = [["=IF(COUNTA(H2:I2)=0,\"\",SUM(H2:I2))"]];
logSheet.getRange("L2").formulas = [["=IFERROR(H2/G2,\"\")"]];
logSheet.getRange("M2").formulas = [["=IFERROR(I2/G2,\"\")"]];
logSheet.getRange("N2").formulas = [["=IFERROR(J2/G2,\"\")"]];
logSheet.getRange("K2:N101").fillDown();
console.log("log formulas");
logSheet.dataValidations.add({
  range: "C2:C101",
  rule: { type: "list", formula1: "='方向词库'!$A$2:$A$15" },
});
console.log("log validation");

dashboard.showGridLines = false;
console.log("dash gridlines");
dashboard.getRange("A1:H1").merge();
console.log("dash title merge");
dashboard.getRange("A1").values = [["小红书外设频道内容统计看板"]];
console.log("dash title value");
dashboard.getRange("A1").format = {
  fill: "#111827",
  font: { bold: true, color: "#FFFFFF", size: 16 },
};
console.log("dash title format");

dashboard.getRange("A3:B11").values = [
  ["指标", "数值"],
  ["总素材条数", ""],
  ["总曝光", ""],
  ["平均点击率", ""],
  ["总观看数", ""],
  ["总收藏", ""],
  ["总评论", ""],
  ["总涨粉", ""],
  ["总互动数", ""],
];
console.log("dash summary labels");
dashboard.getRange("B4:B11").formulas = [
  ["=COUNTA('素材记录'!B2:B101)"],
  ["=SUM('素材记录'!E2:E101)"],
  ["=IFERROR(AVERAGE('素材记录'!F2:F101),\"\")"],
  ["=SUM('素材记录'!G2:G101)"],
  ["=SUM('素材记录'!H2:H101)"],
  ["=SUM('素材记录'!I2:I101)"],
  ["=SUM('素材记录'!J2:J101)"],
  ["=SUM('素材记录'!K2:K101)"],
];
console.log("dash summary formulas");
dashboard.getRange("A3:B3").format = {
  fill: "#2563EB",
  font: { bold: true, color: "#FFFFFF" },
};
console.log("dash summary header format");
dashboard.getRange("A3:B11").format.borders = { preset: "outside", style: "thin", color: "#D1D5DB" };
dashboard.getRange("B4:B5").format.numberFormat = "#,##0";
dashboard.getRange("B6").format.numberFormat = "0.0%";
dashboard.getRange("B7:B11").format.numberFormat = "#,##0";
console.log("dash summary formats");

dashboard.getRange("D3:H5").values = [
  ["当前判断", "", "", "", ""],
  ["出现次数最多方向", "", "", "", ""],
  ["互动最高方向", "", "", "", ""],
];
console.log("dash judgement labels");
dashboard.getRange("D3:H3").merge();
dashboard.getRange("E4:H4").merge();
dashboard.getRange("E5:H5").merge();
console.log("dash judgement merges");
dashboard.getRange("E4").formulas = [["=IFERROR(INDEX(A15:A28,MATCH(MAX(B15:B28),B15:B28,0)),\"\")"]];
dashboard.getRange("E5").formulas = [["=IFERROR(INDEX(A15:A28,MATCH(MAX(H15:H28),H15:H28,0)),\"\")"]];
console.log("dash judgement formulas");
dashboard.getRange("D3:H5").format.borders = { preset: "outside", style: "thin", color: "#D1D5DB" };
dashboard.getRange("D3").format = { fill: "#F59E0B", font: { bold: true, color: "#111827" } };
console.log("dash judgement formats");

dashboard.getRange("A14:H14").values = [[
  "方向",
  "素材数",
  "总曝光",
  "总观看",
  "总收藏",
  "总评论",
  "总涨粉",
  "互动数",
]];
console.log("dash table header");
dashboard.getRange("A15:A28").values = directions.map((name) => [name]);
console.log("dash table dirs");
dashboard.getRange("B15:H15").formulas = [[
  "=COUNTIF('素材记录'!C$2:C$101,A15)",
  "=SUMIF('素材记录'!C$2:C$101,A15,'素材记录'!E$2:E$101)",
  "=SUMIF('素材记录'!C$2:C$101,A15,'素材记录'!G$2:G$101)",
  "=SUMIF('素材记录'!C$2:C$101,A15,'素材记录'!H$2:H$101)",
  "=SUMIF('素材记录'!C$2:C$101,A15,'素材记录'!I$2:I$101)",
  "=SUMIF('素材记录'!C$2:C$101,A15,'素材记录'!J$2:J$101)",
  "=SUMIF('素材记录'!C$2:C$101,A15,'素材记录'!K$2:K$101)",
]];
console.log("dash table formulas first row");
dashboard.getRange("B15:H28").fillDown();
console.log("dash table filldown");
dashboard.getRange("A14:H14").format = {
  fill: "#2563EB",
  font: { bold: true, color: "#FFFFFF" },
};
console.log("dash table header format");
dashboard.getRange("A14:H28").format.borders = { preset: "outside", style: "thin", color: "#D1D5DB" };
dashboard.getRange("B15:H28").format.numberFormat = "#,##0";
dashboard.freezePanes.freezeRows(14);
console.log("dash table formats");

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 300 },
  summary: "final formula error scan",
});
console.log(errors.ndjson);

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(`${outputDir}/小红书外设频道素材统计表.xlsx`);
console.log(`${outputDir}/小红书外设频道素材统计表.xlsx`);
