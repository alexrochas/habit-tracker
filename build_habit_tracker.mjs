import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

function timestampForPath(date = new Date()) {
  const pad = (value) => String(value).padStart(2, "0");
  return [
    date.getFullYear(),
    pad(date.getMonth() + 1),
    pad(date.getDate()),
    "-",
    pad(date.getHours()),
    pad(date.getMinutes()),
    pad(date.getSeconds()),
  ].join("");
}

function printHelp() {
  console.log(`Usage: node build_habit_tracker.mjs [options]

Options:
  --year <year>              Year to build the tracker for
  --output-dir <path>        Folder where the workbook and previews will be saved
  --help                     Show this help message
`);
}

function parseArgs(argv) {
  const options = {};

  for (let index = 0; index < argv.length; index += 1) {
    const arg = argv[index];

    if (arg === "--help") {
      printHelp();
      process.exit(0);
    }

    if (arg === "--year") {
      const rawYear = argv[index + 1];
      if (!rawYear) {
        throw new Error("Missing value for --year");
      }
      const parsedYear = Number.parseInt(rawYear, 10);
      if (!Number.isInteger(parsedYear) || parsedYear < 1900 || parsedYear > 9999) {
        throw new Error(`Invalid year: ${rawYear}`);
      }
      options.year = parsedYear;
      index += 1;
      continue;
    }

    if (arg === "--output-dir") {
      const rawOutputDir = argv[index + 1];
      if (!rawOutputDir) {
        throw new Error("Missing value for --output-dir");
      }
      options.outputDir = path.resolve(rawOutputDir);
      index += 1;
      continue;
    }

    throw new Error(`Unknown argument: ${arg}`);
  }

  return options;
}

const cliOptions = parseArgs(process.argv.slice(2));
const year = cliOptions.year ?? new Date().getFullYear();
const outputDir = cliOptions.outputDir ?? path.resolve("outputs", timestampForPath());
const workbookPath = path.join(outputDir, `habit-tracker-${year}.xlsx`);
const previewDir = path.join(outputDir, "previews");

const monthNames = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December",
];

const startHabitRow = 8;
const endHabitRow = 27;
const firstDayCol = 2;
const lastDayCol = 32;
const workbook = Workbook.create();

function columnLetter(index) {
  let value = index;
  let output = "";
  while (value > 0) {
    const remainder = (value - 1) % 26;
    output = String.fromCharCode(65 + remainder) + output;
    value = Math.floor((value - 1) / 26);
  }
  return output;
}

function rangeMatrix(rowCount, colCount, value) {
  return Array.from({ length: rowCount }, () => Array.from({ length: colCount }, () => value));
}

function monthDays(yearValue, monthIndex) {
  return new Date(yearValue, monthIndex + 1, 0).getDate();
}

function weekdayLabel(yearValue, monthIndex, day) {
  return new Date(yearValue, monthIndex, day).toLocaleDateString("en-US", { weekday: "short" });
}

function styleKpiBlock(sheet, labelRange, valueRange) {
  sheet.getRange(labelRange).format = {
    fill: {
      type: "solid",
      color: { type: "theme", value: "accent2", transform: { lighten: 70 } },
    },
    font: { bold: true, size: 10, color: "tx1" },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    borders: { preset: "outside", style: "thin", color: "#D7DEE8" },
  };

  sheet.getRange(valueRange).format = {
    fill: "lt1",
    font: { bold: true, size: 14, color: "tx1" },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    borders: { preset: "outside", style: "thin", color: "#D7DEE8" },
  };
}

function buildMonthSheet(sheet, monthName, monthIndex) {
  const daysInMonth = monthDays(year, monthIndex);
  const actualLastColLetter = columnLetter(firstDayCol + daysInMonth - 1);
  const fullLastColLetter = columnLetter(lastDayCol);

  sheet.getRange("A1:AH1").format = {
    fill: "accent1",
    font: { bold: true, size: 18, color: "lt1" },
    verticalAlignment: "center",
    borders: { preset: "outside", style: "thin", color: "accent1" },
  };
  sheet.getRange("A1").values = [[`${monthName} ${year} Habit Tracker`]];
  sheet.getRange("A1:AH1").format.rowHeightPx = 34;

  sheet.getRange("A2:AH2").format = {
    fill: {
      type: "solid",
      color: { type: "theme", value: "accent1", transform: { lighten: 82 } },
    },
    font: { size: 10, color: "tx1" },
    wrapText: true,
    verticalAlignment: "center",
  };
  sheet.getRange("A2").values = [[
    "Add habits in column A.\nUse x to track completed days.",
  ]];
  sheet.getRange("A2:AH2").format.rowHeightPx = 42;

  sheet.getRange("A3:J3").values = [[
    "Days",
    "",
    "Habits",
    "",
    "Done",
    "",
    "Possible",
    "",
    "%",
    "",
  ]];
  sheet.getRange("A4:J4").formulas = [[
    "",
    `=${daysInMonth}`,
    "",
    `=COUNTA(A${startHabitRow}:A${endHabitRow})`,
    "",
    `=SUM(AG${startHabitRow}:AG${endHabitRow})`,
    "",
    "=D4*B4",
    "",
    '=IF(H4=0,0,F4/H4)',
  ]];
  sheet.getRange("A3:J3").format = {
    fill: {
      type: "solid",
      color: { type: "theme", value: "accent2", transform: { lighten: 72 } },
    },
    font: { bold: true, size: 10, color: "tx1" },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    borders: { preset: "outside", style: "thin", color: "#D7DEE8" },
  };
  sheet.getRange("A4:J4").format = {
    fill: "lt1",
    font: { bold: true, size: 13, color: "tx1" },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    borders: { preset: "outside", style: "thin", color: "#D7DEE8" },
  };
  sheet.getRange("J4").format.numberFormat = "0%";

  styleKpiBlock(sheet, "A3:A3", "B4:B4");
  styleKpiBlock(sheet, "C3:C3", "D4:D4");
  styleKpiBlock(sheet, "E3:E3", "F4:F4");
  styleKpiBlock(sheet, "G3:G3", "H4:H4");
  styleKpiBlock(sheet, "I3:I3", "J4:J4");

  sheet.getRange("A6:AH7").format = {
    fill: {
      type: "solid",
      color: { type: "theme", value: "accent2", transform: { lighten: 74 } },
    },
    font: { bold: true, size: 10, color: "tx1" },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    borders: { preset: "outside", style: "thin", color: "#D7DEE8" },
  };
  sheet.getRange("A6:AH7").format.rowHeightPx = 24;
  sheet.getRange("A6:A7").values = [["Habit"], ["Name"]];
  sheet.getRange("AG6:AG7").values = [["Monthly"], ["Total"]];
  sheet.getRange("AH6:AH7").values = [["Monthly"], ["%"]];

  const dayNumbers = [];
  const weekdayNames = [];
  for (let col = firstDayCol; col <= lastDayCol; col += 1) {
    const day = col - firstDayCol + 1;
    if (day <= daysInMonth) {
      dayNumbers.push(day);
      weekdayNames.push(weekdayLabel(year, monthIndex, day));
    } else {
      dayNumbers.push("");
      weekdayNames.push("");
    }
  }

  sheet.getRange("B6:AF6").values = [dayNumbers];
  sheet.getRange("B7:AF7").values = [weekdayNames];

  for (let day = 1; day <= daysInMonth; day += 1) {
    const dayDate = new Date(year, monthIndex, day);
    const weekday = dayDate.getDay();
    if (weekday === 0 || weekday === 6) {
      const weekendCol = columnLetter(firstDayCol + day - 1);
      sheet.getRange(`${weekendCol}6:${weekendCol}${endHabitRow}`).format.fill = {
        type: "solid",
        color: { type: "theme", value: "accent3", transform: { lighten: 86 } },
      };
    }
  }

  sheet.getRange(`A${startHabitRow}:AH${endHabitRow}`).format = {
    fill: "lt1",
    font: { size: 10, color: "tx1" },
    verticalAlignment: "center",
    borders: { preset: "outside", style: "thin", color: "#E5E7EB" },
  };
  sheet.getRange(`A${startHabitRow}:AH${endHabitRow}`).format.rowHeightPx = 24;

  const habitNames = rangeMatrix(endHabitRow - startHabitRow + 1, 1, null);
  sheet.getRange(`A${startHabitRow}:A${endHabitRow}`).values = habitNames;
  sheet.getRange(`A${startHabitRow}:A${endHabitRow}`).format.horizontalAlignment = "left";

  const actualDayCols = daysInMonth;
  const trackingMatrix = rangeMatrix(endHabitRow - startHabitRow + 1, actualDayCols, null);
  sheet.getRange(`B${startHabitRow}:${actualLastColLetter}${endHabitRow}`).values = trackingMatrix;
  sheet.getRange(`B${startHabitRow}:${actualLastColLetter}${endHabitRow}`).format = {
    horizontalAlignment: "center",
    verticalAlignment: "center",
    font: { size: 11, color: "tx1" },
    borders: { preset: "outside", style: "thin", color: "#E5E7EB" },
  };
  sheet.getRange(`B${startHabitRow}:${actualLastColLetter}${endHabitRow}`).dataValidation = {
    allowBlank: true,
    list: { inCellDropDown: true, source: ["x"] },
  };
  sheet.getRange(`B${startHabitRow}:${actualLastColLetter}${endHabitRow}`).conditionalFormats.addCustom(
    `=B${startHabitRow}="x"`,
    {
      fill: { type: "solid", color: { type: "theme", value: "accent3", transform: { darken: 8 } } },
      font: { color: "lt1", bold: true },
    },
  );

  if (daysInMonth < 31) {
    const disabledStartCol = columnLetter(firstDayCol + daysInMonth);
    const disabledMatrix = rangeMatrix(endHabitRow - startHabitRow + 1, 31 - daysInMonth, "-");
    sheet.getRange(`${disabledStartCol}${startHabitRow}:${fullLastColLetter}${endHabitRow}`).values =
      disabledMatrix;
    sheet.getRange(`${disabledStartCol}6:${fullLastColLetter}${endHabitRow}`).format = {
      fill: "lt2",
      font: { size: 10, color: "tx2" },
      horizontalAlignment: "center",
      verticalAlignment: "center",
      borders: { preset: "outside", style: "thin", color: "#E5E7EB" },
    };
  }

  const summaryFormulas = [];
  for (let row = startHabitRow; row <= endHabitRow; row += 1) {
    summaryFormulas.push([
      `=IF($A${row}="",0,COUNTIF(B${row}:AF${row},"x"))`,
      `=IF($A${row}="","",AG${row}/$B$4)`,
    ]);
  }
  sheet.getRange(`AG${startHabitRow}:AH${endHabitRow}`).formulas = summaryFormulas;
  sheet.getRange(`AG${startHabitRow}:AH${endHabitRow}`).format = {
    fill: {
      type: "solid",
      color: { type: "theme", value: "accent2", transform: { lighten: 86 } },
    },
    font: { size: 10, color: "tx1" },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    borders: { preset: "outside", style: "thin", color: "#D7DEE8" },
  };
  sheet.getRange(`AH${startHabitRow}:AH${endHabitRow}`).format.numberFormat = "0%";

  sheet.getRange("A1:A27").format.columnWidthPx = 170;
  sheet.getRange("B1:AF27").format.columnWidthPx = 28;
  sheet.getRange("AG1:AG27").format.columnWidthPx = 68;
  sheet.getRange("AH1:AH27").format.columnWidthPx = 78;

  sheet.freezePanes.freezeRows(7);
  sheet.freezePanes.freezeColumns(1);
}

function buildOverview(sheet) {
  sheet.getRange("A1:N1").format = {
    fill: "accent1",
    font: { bold: true, size: 20, color: "lt1" },
    verticalAlignment: "center",
  };
  sheet.getRange("A1").values = [["Habit Tracker Overview"]];
  sheet.getRange("A1:N1").format.rowHeightPx = 36;

  sheet.getRange("A2:N3").format = {
    fill: {
      type: "solid",
      color: { type: "theme", value: "accent1", transform: { lighten: 82 } },
    },
    font: { size: 10, color: "tx1" },
    wrapText: true,
    verticalAlignment: "center",
  };
  sheet.getRange("A2").values = [[
    `Use the monthly tabs to track habits. This page summarizes ${year}.`,
  ]];
  sheet.getRange("A2:N3").format.rowHeightPx = 42;

  sheet.getRange("A5:K5").values = [[
    "Year",
    year,
    "",
    "Months",
    '=COUNTIF(C11:C22,">0")',
    "",
    "Check-ins",
    "=SUM(D11:D22)",
    "",
    "Avg %",
    "=IFERROR(AVERAGE(F11:F22),0)",
  ]];
  sheet.getRange("A7:H7").values = [[
    "Best Month",
    '=IF(COUNTIF(C11:C22,">0")=0,"No data yet",INDEX(A11:A22,MATCH(MAX(F11:F22),F11:F22,0)))',
    "",
    "Best %",
    '=IF(COUNTIF(C11:C22,">0")=0,0,MAX(F11:F22))',
    "",
    "Avg Habits",
    "=IFERROR(AVERAGE(C11:C22),0)",
  ]];

  sheet.getRange("A5:K7").format = {
    font: { size: 10, color: "tx1" },
    verticalAlignment: "center",
  };

  styleKpiBlock(sheet, "A5:A5", "B5:B5");
  styleKpiBlock(sheet, "D5:D5", "E5:E5");
  styleKpiBlock(sheet, "G5:G5", "H5:H5");
  styleKpiBlock(sheet, "J5:J5", "K5:K5");
  styleKpiBlock(sheet, "A7:A7", "B7:B7");
  styleKpiBlock(sheet, "D7:D7", "E7:E7");
  styleKpiBlock(sheet, "G7:G7", "H7:H7");

  sheet.getRange("E7:E7").format.numberFormat = "0%";
  sheet.getRange("K5:K5").format.numberFormat = "0%";

  sheet.getRange("A10:F10").values = [[
    "Month",
    "Days",
    "Active Habits",
    "Completed",
    "Possible",
    "Consistency",
  ]];

  const summaryRows = [];
  for (let i = 0; i < monthNames.length; i += 1) {
    const monthName = monthNames[i];
    const rowNumber = 11 + i;
    summaryRows.push([
      monthName,
      `='${monthName}'!B4`,
      `='${monthName}'!D4`,
      `='${monthName}'!F4`,
      `='${monthName}'!H4`,
      `='${monthName}'!J4`,
    ]);
    sheet.getRange(`P${rowNumber}:Q${rowNumber}`).formulas = [[`=A${rowNumber}`, `=F${rowNumber}`]];
    sheet.getRange(`S${rowNumber}:T${rowNumber}`).formulas = [[`=A${rowNumber}`, `=D${rowNumber}`]];
  }

  sheet.getRange("A11:F22").values = summaryRows;
  sheet.getRange("A10:F22").format = {
    fill: "lt1",
    font: { size: 10, color: "tx1" },
    borders: { preset: "outside", style: "thin", color: "#D7DEE8" },
    verticalAlignment: "center",
  };
  sheet.getRange("A10:F10").format = {
    fill: {
      type: "solid",
      color: { type: "theme", value: "accent2", transform: { lighten: 70 } },
    },
    font: { bold: true, size: 10, color: "tx1" },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    borders: { preset: "outside", style: "thin", color: "#D7DEE8" },
  };
  sheet.getRange("B11:B22").format.numberFormat = "0";
  sheet.getRange("C11:E22").format.numberFormat = "0";
  sheet.getRange("F11:F22").format.numberFormat = "0%";
  sheet.tables.add("A10:F22", true);

  sheet.getRange("P10:Q10").values = [["Month", "Consistency"]];
  sheet.getRange("S10:T10").values = [["Month", "Completed"]];

  const consistencyChart = sheet.charts.add("Line", sheet.getRange("P10:Q22"), "Auto");
  consistencyChart.title.text = "Consistency by Month";
  consistencyChart.hasLegend = false;
  consistencyChart.setPosition(sheet.getRange("H10:N20"));
  consistencyChart.width = 540;
  consistencyChart.height = 300;

  const completedChart = sheet.charts.add("ColumnClustered", sheet.getRange("S10:T22"), "Auto");
  completedChart.title.text = "Completed Check-ins by Month";
  completedChart.hasLegend = false;
  completedChart.setPosition(sheet.getRange("H22:N32"));
  completedChart.width = 540;
  completedChart.height = 300;

  sheet.getRange("A1:A30").format.columnWidthPx = 160;
  sheet.getRange("B1:F30").format.columnWidthPx = 95;
  sheet.getRange("H1:N30").format.columnWidthPx = 88;
  sheet.getRange("P1:T30").format.columnWidthPx = 80;
  sheet.freezePanes.freezeRows(3);
}

async function renderSheetPreview(sheetName) {
  const blob = await workbook.render({ sheetName, scale: 1.6, autoCrop: "all" });
  const bytes = Buffer.from(await blob.arrayBuffer());
  await fs.writeFile(path.join(previewDir, `${sheetName}.png`), bytes);
}

await fs.mkdir(outputDir, { recursive: true });
await fs.mkdir(previewDir, { recursive: true });

const overviewSheet = workbook.worksheets.add("Overview");

workbook.setColorScheme({
  name: "Habit Tracker",
  themeColors: {
    accent1: "#245A4A",
    accent2: "#D7E8E1",
    accent3: "#57A06A",
    accent4: "#E39B45",
    accent5: "#6B8F71",
    accent6: "#B5C99A",
    dk1: "#17332C",
    lt1: "#FFFFFF",
    lt2: "#F4F7F6",
    hlink: "#2563EB",
    folHlink: "#6D28D9",
  },
});

for (let monthIndex = 0; monthIndex < monthNames.length; monthIndex += 1) {
  const sheet = workbook.worksheets.add(monthNames[monthIndex]);
  buildMonthSheet(sheet, monthNames[monthIndex], monthIndex);
}

buildOverview(overviewSheet);

const overviewCheck = await workbook.inspect({
  kind: "table",
  range: "Overview!A10:F22",
  include: "values,formulas",
  tableMaxRows: 20,
  tableMaxCols: 6,
});
console.log("OVERVIEW_CHECK");
console.log(overviewCheck.ndjson);

const januaryCheck = await workbook.inspect({
  kind: "table",
  range: "January!A1:AH12",
  include: "values,formulas",
  tableMaxRows: 12,
  tableMaxCols: 34,
});
console.log("JANUARY_CHECK");
console.log(januaryCheck.ndjson);

const errorScan = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 200 },
  summary: "final formula error scan",
});
console.log("ERROR_SCAN");
console.log(errorScan.ndjson);

for (const sheetName of ["Overview", ...monthNames]) {
  await renderSheetPreview(sheetName);
}

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(workbookPath);

console.log(`EXPORTED ${workbookPath}`);
