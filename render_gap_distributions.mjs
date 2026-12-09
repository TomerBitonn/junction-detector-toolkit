import fs from "node:fs/promises";
import { createRequire } from "node:module";
import path from "node:path";
import { pathToFileURL } from "node:url";

const [inputPath, outputPath, runtimeDirectory, previewDirectory] = process.argv.slice(2);
if (!inputPath || !outputPath) {
  throw new Error("Usage: node render_gap_distributions.mjs report.json report.xlsx [runtime-directory] [preview-directory]");
}

let artifactModule = "@oai/artifact-tool";
if (runtimeDirectory) {
  const resolveBundled = createRequire(path.join(path.resolve(runtimeDirectory), "node", "package.json"));
  artifactModule = pathToFileURL(resolveBundled.resolve(artifactModule)).href;
}
const { SpreadsheetFile, Workbook } = await import(artifactModule);
const report = JSON.parse(await fs.readFile(inputPath, "utf8"));

const FONT = "Arial";
const INK = "#172D42";
const MUTED = "#40586D";
const HEADER = "#20415D";
const RULE = "#D4DFE7";
const LINE_COLORS = ["#2267A2", "#B55224"];
const NUMBER = "#,##0";
const SECONDS = "#,##0.00";
const PERCENT = "0.0%";
const TIMESTAMP = "dd/mm/yyyy hh:mm:ss";
const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
const MILLISECONDS_PER_DAY = 86_400_000;

const workbook = Workbook.create();
const summarySheet = workbook.worksheets.add("סיכום");
const distributionsSheet = workbook.worksheets.add("התפלגויות");
const detailsSheet = workbook.worksheets.add("מרווחים בפירוט");
for (const sheet of [summarySheet, distributionsSheet, detailsSheet]) {
  sheet.showGridLines = false;
}
summarySheet.tabColor = HEADER;

function setColumnWidths(sheet, firstColumn, widths) {
  widths.forEach((width, index) => {
    sheet.getRangeByIndexes(0, firstColumn + index, 1, 1).format.columnWidthPx = width;
  });
}

function setHeading(sheet, cell, title) {
  const heading = sheet.getRange(cell);
  heading.values = [[title]];
  heading.format.font = { name: FONT, size: 15, bold: true, color: INK };
  heading.format.rowHeightPx = 29;
}

function setNote(sheet, cell, note) {
  const range = sheet.getRange(cell);
  range.values = [[note]];
  range.format.font = { name: FONT, size: 10, italic: true, color: MUTED };
  range.format.rowHeightPx = 21;
}

function styleTableHeader(header) {
  header.format = {
    fill: HEADER,
    font: { name: FONT, size: 10, bold: true, color: "#FFFFFF" },
    rowHeightPx: 27,
    horizontalAlignment: "center",
    verticalAlignment: "center",
  };
  header.format.borders = { insideVertical: { style: "thin", color: "#FFFFFF" } };
}

function writeTable(sheet, firstRow, headers, rows) {
  sheet.getRangeByIndexes(firstRow, 0, rows.length + 1, headers.length).values = [headers, ...rows];
  if (rows.length) {
    const body = sheet.getRangeByIndexes(firstRow + 1, 0, rows.length, headers.length);
    body.format.font = { name: FONT, size: 10, color: INK };
    body.format.verticalAlignment = "center";
    body.format.rowHeightPx = 22;
  }
  styleTableHeader(sheet.getRangeByIndexes(firstRow, 0, 1, headers.length));
}

function timestampSerial(value) {
  const match = /^(\d{2})\/(\d{2})\/(\d{4}) (\d{2}):(\d{2}):(\d{2})$/.exec(value);
  if (!match) {
    throw new Error(`Expected timestamp dd/mm/yyyy HH:MM:SS, received ${value}`);
  }
  const [, day, month, year, hour, minute, second] = match.map(Number);
  // Excel serials preserve the source wall-clock time independently of the machine's time zone.
  return (Date.UTC(year, month - 1, day, hour, minute, second) - EXCEL_EPOCH) / MILLISECONDS_PER_DAY;
}

function buildSummary(sheet) {
  setColumnWidths(sheet, 0, [85, 72, 80, 108, 103, 91, 91, 91, 91, 104, 131, 142]);
  setHeading(sheet, "A2", "סיכום מרווחי הזמן בין אירועי גלאים");
  sheet.getRange("A3:L3").format.borders = { bottom: { style: "thin", color: RULE } };
  setNote(sheet, "A4", `תקופת הנתונים ${report.period_start} עד ${report.period_end}`);
  setNote(sheet, "A5", "כל מרווח נמדד בין שני אירועים עוקבים באותו צומת, כיוון ופונקציית גלאי.");

  const headings = [
    "צומת", "כיוון", "גלאי", "מספר מרווחים", "חציון (שניות)", "P25 (שניות)",
    "P75 (שניות)", "P90 (שניות)", "P95 (שניות)", "ממוצע (שניות)",
    "עד 5 דקות (כולל)", "15 דקות ומעלה",
  ];
  const firstRow = 6;
  writeTable(sheet, firstRow, headings, report.summary);
  if (report.summary.length) {
    const firstDataRow = firstRow + 1;
    const count = report.summary.length;
    sheet.getRangeByIndexes(firstDataRow, 2, count, 1).format.horizontalAlignment = "center";
    sheet.getRangeByIndexes(firstDataRow, 3, count, 1).setNumberFormat(NUMBER);
    sheet.getRangeByIndexes(firstDataRow, 4, count, 6).setNumberFormat(SECONDS);
    sheet.getRangeByIndexes(firstDataRow, 10, count, 2).setNumberFormat(PERCENT);
    for (let rowIndex = 0; rowIndex < count; rowIndex += 1) {
      if (rowIndex % 2 === 1) {
        sheet.getRangeByIndexes(firstDataRow + rowIndex, 0, 1, headings.length).format.fill = "#F2F6FA";
      }
    }
  }
  setNote(sheet, `A${firstRow + report.summary.length + 3}`,
    "P90 הוא ערך האחוזון ה־90. כ־90% מהמרווחים קצרים ממנו או שווים לו.");
}

function buildDetails(sheet) {
  const headers = [
    "צומת", "כיוון", "גלאי", "אות התחלה", "אות הבא", "StartTime", "StartTime הבא", "מרווח (שניות)",
  ];
  if (report.details.length > 1_048_575) {
    throw new Error("The detailed gaps exceed the capacity of one Excel worksheet. Run the report for fewer inputs at a time.");
  }
  setColumnWidths(sheet, 0, [75, 70, 74, 190, 190, 179, 179, 121]);
  const rows = report.details.map(([junction, direction, detector, signal, nextSignal, start, nextStart, seconds]) => [
    junction, direction, detector, signal, nextSignal, timestampSerial(start), timestampSerial(nextStart), seconds,
  ]);
  writeTable(sheet, 0, headers, rows);
  if (rows.length) {
    const table = sheet.tables.add(`A1:H${rows.length + 1}`, true, "DetectorGaps");
    table.style = "TableStyleLight9";
    table.showFilterButton = true;
    sheet.getRangeByIndexes(1, 2, rows.length, 1).format.horizontalAlignment = "center";
    sheet.getRangeByIndexes(1, 5, rows.length, 2).setNumberFormat(TIMESTAMP);
    sheet.getRangeByIndexes(1, 7, rows.length, 1).setNumberFormat(NUMBER);
  }
  sheet.freezePanes.freezeRows(1);
}

function writeChartSource(sheet, firstRow, firstColumn, label, rows) {
  const source = sheet.getRangeByIndexes(firstRow, firstColumn, rows.length + 1, 3);
  source.values = [[label, "DL", "DS"], ...rows];
  styleTableHeader(source.getRow(0));
  if (rows.length) {
    sheet.getRangeByIndexes(firstRow + 1, firstColumn + 1, rows.length, 2).setNumberFormat(PERCENT);
  }
  return source;
}

function createChart(sheet, source, settings) {
  const chart = sheet.charts.add(settings.type, source);
  chart.setPosition(settings.start, settings.end);
  chart.title = settings.title;
  chart.titleTextStyle.typeface = FONT;
  chart.titleTextStyle.fontSize = 15;
  chart.legend = { position: "top", textStyle: { typeface: FONT, fontSize: 12 } };
  chart.xAxis = {
    axisType: "textAxis",
    tickLabelInterval: settings.tickInterval,
    textStyle: { typeface: FONT, fontSize: 10 },
  };
  chart.yAxis = {
    min: 0,
    max: settings.maxShare,
    numberFormatCode: "0%",
    numberFormatSourceLinked: false,
    textStyle: { typeface: FONT, fontSize: 11 },
  };
  chart.xAxis.title.text = settings.xLabel;
  chart.yAxis.title.text = "שיעור המרווחים";
  chart.series.items.forEach((series, index) => {
    const color = LINE_COLORS[index];
    if (settings.type === "line") {
      series.line = { fill: color, style: "solid", width: 2 };
    } else {
      series.fill = color;
    }
  });
}

function buildDistributions(sheet) {
  setColumnWidths(sheet, 0, [16, ...Array(23).fill(56), 30, 110, 76, 76, 18, 110, 76, 76]);
  setHeading(sheet, "B2", "התפלגויות מרווחי הזמן");
  sheet.getRange("B3:X3").format.borders = { bottom: { style: "thin", color: RULE } };
  setNote(sheet, "B4", "השיעורים מחושבים מתוך כלל המרווחים של אותו צומת, כיוון וגלאי.");
  setNote(sheet, "B5", "העמודה האחרונה בהיסטוגרמה כוללת 15 דקות ומעלה. הגרף המצטבר מציג ספים עד 15 דקות.");

  let histogramMax = 0;
  for (const { histogram } of report.charts) {
    for (const [, dl, ds] of histogram) histogramMax = Math.max(histogramMax, dl ?? 0, ds ?? 0);
  }
  const histogramScale = Math.max(0.1, Math.ceil(histogramMax * 10) / 10);
  let sourceRow = 6;
  report.charts.forEach(({ junction, direction, histogram, cdf }, index) => {
    const titleRow = 7 + index * 22;
    const section = sheet.getRange(`B${titleRow}:X${titleRow}`);
    section.format = {
      fill: "#EAF1F8",
      font: { name: FONT, size: 11, bold: true, color: INK },
      rowHeightPx: 24,
      verticalAlignment: "center",
    };
    sheet.getRange(`B${titleRow}`).values = [[`RL${junction} · כיוון ${direction}`]];
    sheet.getRangeByIndexes(sourceRow - 1, 25, 1, 1).values = [[`RL${junction} · כיוון ${direction}`]];
    const histogramSource = writeChartSource(sheet, sourceRow, 25, "טווח (דקות)", histogram);
    const cumulativeSource = writeChartSource(sheet, sourceRow, 29, "סף (דקות)", cdf);
    sourceRow += Math.max(histogram.length, cdf.length) + 4;

    createChart(sheet, histogramSource, {
      type: "bar", title: "התפלגות לפי טווחי זמן", xLabel: "מרווח (דקות)",
      maxShare: histogramScale, tickInterval: 1, start: `B${titleRow + 1}`, end: `L${titleRow + 19}`,
    });
    createChart(sheet, cumulativeSource, {
      type: "line", title: "שיעור מצטבר עד 15 דקות", xLabel: "סף (דקות)",
      maxShare: 1, tickInterval: Math.max(1, Math.round((cdf.length - 1) / 5)),
      start: `N${titleRow + 1}`, end: `X${titleRow + 19}`,
    });
  });
}

buildSummary(summarySheet);
buildDistributions(distributionsSheet);
buildDetails(detailsSheet);
workbook.recalculate();

if (previewDirectory) {
  await fs.mkdir(previewDirectory, { recursive: true });
  for (const [sheet, range, file] of [
    [summarySheet, `A1:L${Math.max(12, report.summary.length + 10)}`, "summary.png"],
    [distributionsSheet, "A1:Y28", "distributions.png"],
    [detailsSheet, `A1:H${Math.min(13, report.details.length + 1)}`, "details.png"],
  ]) {
    const preview = await workbook.render({ sheetName: sheet.name, range, format: "png", scale: 1 });
    await fs.writeFile(path.join(previewDirectory, file), new Uint8Array(await preview.arrayBuffer()));
  }
}

await fs.mkdir(path.dirname(path.resolve(outputPath)), { recursive: true });
const xlsx = await SpreadsheetFile.exportXlsx(workbook);
await xlsx.save(outputPath);
