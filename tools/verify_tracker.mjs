import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const outputDir = "outputs/xiaohs_peripheral_tracker";
const input = await FileBlob.load(`${outputDir}/小红书外设频道素材统计表.xlsx`);
const workbook = await SpreadsheetFile.importXlsx(input);

const overview = await workbook.inspect({
  kind: "workbook,sheet,table",
  maxChars: 6000,
  tableMaxRows: 5,
  tableMaxCols: 8,
});
console.log(overview.ndjson);

const formulas = await workbook.inspect({
  kind: "formula",
  range: "统计看板!A1:H28",
  maxChars: 4000,
  options: { maxResults: 50 },
});
console.log(formulas.ndjson);

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 300 },
  summary: "reopened file formula error scan",
});
console.log(errors.ndjson);
