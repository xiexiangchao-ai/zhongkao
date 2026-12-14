import fs from "node:fs";
import { createRequire } from "node:module";
import { pathToFileURL } from "node:url";

const [runtime, output] = process.argv.slice(2);
const require = createRequire(pathToFileURL(runtime + "/entry.js"));
const { Workbook, SpreadsheetFile } = await import(pathToFileURL(require.resolve("@oai/artifact-tool")));
const { values, widths } = JSON.parse(fs.readFileSync(0, "utf8"));
const workbook = Workbook.create();
const sheet = workbook.worksheets.add("题库总表");
sheet.showGridLines = false;
const area = sheet.getRangeByIndexes(0, 0, values.length, widths.length);
area.values = values;
area.format.font = { name: "Microsoft YaHei", size: 10, color: "#18364B" };
area.format.verticalAlignment = "center";
area.format.rowHeight = 60;
area.format.wrapText = true;

for (let i = 0; i < widths.length; i++) {
  sheet.getCell(0, i).format.columnWidth = widths[i];
}

for (let i = 1; i < values.length; i += 2) {
  sheet.getRangeByIndexes(i, 0, 1, widths.length).format.fill = "#EFF6FA";
}

const header = sheet.getRangeByIndexes(0, 0, 1, widths.length);
header.format.fill = "#153954";
header.format.font = { name: "Microsoft YaHei", size: 10, color: "#FFFFFF", bold: true };
header.format.rowHeight = 32;
sheet.freezePanes.freezeRows(1);
const file = await SpreadsheetFile.exportXlsx(workbook);
await file.save(output);
