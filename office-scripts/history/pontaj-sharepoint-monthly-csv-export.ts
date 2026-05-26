type CsvExportResult = {
  fileName: string;
  monthName: string;
  sheetName: string;
  rowsExported: number;
  csvText: string;
};

type CsvMonthContext = {
  texts: string[][];
  monthRow: number;
  nextMonthRow: number;
  sequenceColumnIndex: number;
  nameColumnIndex: number;
  employeeRows: number[];
  dayColumns: { day: number; colIndex: number }[];
};

function main(
  workbook: ExcelScript.Workbook,
  optionsJson: string = ""
): CsvExportResult {
  const options: CsvExportOptions = parseExportOptions(optionsJson);
  const monthNames: string[] = [
    "IANUARIE",
    "FEBRUARIE",
    "MARTIE",
    "APRILIE",
    "MAI",
    "IUNIE",
    "IULIE",
    "AUGUST",
    "SEPTEMBRIE",
    "OCTOMBRIE",
    "NOIEMBRIE",
    "DECEMBRIE"
  ];

  const sheetName: string = options.sheetName !== "" ? options.sheetName : String(options.year);
  const monthName: string = monthNames[options.month - 1];
  const sheet: ExcelScript.Worksheet = workbook.getWorksheet(sheetName);

  if (!sheet) {
    throw new Error(`Nu exista sheet-ul ${sheetName}.`);
  }

  const context: CsvMonthContext = getMonthContext(sheet, monthName, monthNames);
  const csvLines: string[] = [];
  const headerValues: string[] = ["Luna", "NrCrt", "NumeComplet", "CODISP", "CORamas"];

  for (let index = 0; index < context.dayColumns.length; index++) {
    headerValues.push(`Ziua${context.dayColumns[index].day}`);
  }

  headerValues.push("TotalOre");
  headerValues.push("ZileLucrate");
  headerValues.push("ZileCO");
  headerValues.push("OreCO");
  headerValues.push("ZileCM");

  csvLines.push(headerValues.map((value: string): string => csvEscape(value)).join(","));

  for (let index = 0; index < context.employeeRows.length; index++) {
    const rowIndex: number = context.employeeRows[index];
    const lineValues: string[] = [];

    lineValues.push(monthName);
    lineValues.push(readText(context.texts, rowIndex, 1));
    lineValues.push(readText(context.texts, rowIndex, 2));
    lineValues.push(readText(context.texts, rowIndex, 3));
    lineValues.push(readText(context.texts, rowIndex, 4));

    for (let dayIndex = 0; dayIndex < context.dayColumns.length; dayIndex++) {
      lineValues.push(readText(context.texts, rowIndex, context.dayColumns[dayIndex].colIndex));
    }

    lineValues.push(readText(context.texts, rowIndex, 42));
    lineValues.push(readText(context.texts, rowIndex, 47));
    lineValues.push(readText(context.texts, rowIndex, 48));
    lineValues.push(readText(context.texts, rowIndex, 49));
    lineValues.push(readText(context.texts, rowIndex, 50));

    csvLines.push(lineValues.map((value: string): string => csvEscape(value)).join(","));
  }

  return {
    fileName: buildCsvFileName(options.year, options.month, monthName),
    monthName: monthName,
    sheetName: sheetName,
    rowsExported: context.employeeRows.length,
    csvText: csvLines.join("\r\n")
  };
}

type CsvExportOptions = {
  year: number;
  month: number;
  sheetName: string;
};

function parseExportOptions(optionsJson: string): CsvExportOptions {
  const defaultOptions: CsvExportOptions = {
    year: 2026,
    month: 12,
    sheetName: ""
  };

  if (optionsJson.trim() === "") {
    return defaultOptions;
  }

  const parsed: CsvRawJsonObject = parseJsonObject(optionsJson, "optionsJson");
  const year: number = parseIntegerOrDefault(readRawNumber(parsed, ["year", "Year", "An"]), defaultOptions.year);
  const month: number = parseMonthOrDefault(readRawNumber(parsed, ["month", "Month", "Luna"]), defaultOptions.month);
  const sheetName: string = readRawString(parsed, ["sheetName", "SheetName", "NumeSheet"]);

  return {
    year: year,
    month: month,
    sheetName: sheetName
  };
}

type CsvRawJsonValue = string | number | boolean | null | undefined | CsvRawJsonObject | CsvRawJsonValue[];

type CsvRawJsonObject = {
  [key: string]: CsvRawJsonValue;
};

function parseJsonObject(jsonText: string, parameterName: string): CsvRawJsonObject {
  let parsed: CsvRawJsonValue;

  try {
    parsed = JSON.parse(jsonText) as CsvRawJsonValue;
  } catch (error) {
    throw new Error(`${parameterName} nu contine JSON valid.`);
  }

  if (!isRawJsonObject(parsed)) {
    throw new Error(`${parameterName} trebuie sa fie un obiect JSON valid.`);
  }

  return parsed;
}

function isRawJsonObject(value: CsvRawJsonValue): value is CsvRawJsonObject {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function readRawValue(source: CsvRawJsonObject, keys: string[]): CsvRawJsonValue {
  for (let index = 0; index < keys.length; index++) {
    if (Object.prototype.hasOwnProperty.call(source, keys[index])) {
      return source[keys[index]];
    }
  }

  return "";
}

function readRawString(source: CsvRawJsonObject, keys: string[]): string {
  const value: CsvRawJsonValue = readRawValue(source, keys);

  if (typeof value === "string") {
    return value.trim();
  }

  if (typeof value === "number" || typeof value === "boolean") {
    return String(value);
  }

  return "";
}

function readRawNumber(source: CsvRawJsonObject, keys: string[]): number {
  const value: CsvRawJsonValue = readRawValue(source, keys);

  if (typeof value === "number") {
    return value;
  }

  const parsedNumber: number = Number(readRawString(source, keys).replace(",", "."));
  return Number.isFinite(parsedNumber) ? parsedNumber : 0;
}

function parseIntegerOrDefault(value: number, fallback: number): number {
  return Number.isInteger(value) && value > 0 ? value : fallback;
}

function parseMonthOrDefault(value: number, fallback: number): number {
  return Number.isInteger(value) && value >= 1 && value <= 12 ? value : fallback;
}

function getMonthContext(sheet: ExcelScript.Worksheet, monthName: string, monthNames: string[]): CsvMonthContext {
  const usedRange: ExcelScript.Range = sheet.getUsedRange();

  if (!usedRange) {
    throw new Error("Sheet-ul este gol.");
  }

  const texts: string[][] = usedRange.getTexts();
  const monthRow: number = findMonthRow(texts, monthName);

  if (monthRow === -1) {
    throw new Error(`Nu am gasit blocul pentru luna ${monthName}.`);
  }

  const sequenceColumnIndex: number = findColumnByHeader(texts, "NR CRT");
  const nameColumnIndex: number = findColumnByHeader(texts, "NUME PRENUME");

  if (sequenceColumnIndex === -1 || nameColumnIndex === -1) {
    throw new Error("Nu am gasit antetul principal al tabelului.");
  }

  const nextMonthRow: number = findNextMonthRow(texts, monthRow, monthNames);
  const employeeRows: number[] = getEmployeeRows(texts, monthRow, nextMonthRow, sequenceColumnIndex, nameColumnIndex);
  const dayColumns: { day: number; colIndex: number }[] = getDayColumns(texts[monthRow]);

  if (dayColumns.length === 0) {
    throw new Error(`Nu am gasit zilele pentru luna ${monthName}.`);
  }

  return {
    texts: texts,
    monthRow: monthRow,
    nextMonthRow: nextMonthRow,
    sequenceColumnIndex: sequenceColumnIndex,
    nameColumnIndex: nameColumnIndex,
    employeeRows: employeeRows,
    dayColumns: dayColumns
  };
}

function findMonthRow(texts: string[][], monthName: string): number {
  for (let rowIndex = 0; rowIndex < texts.length; rowIndex++) {
    for (let colIndex = 0; colIndex < texts[rowIndex].length; colIndex++) {
      if (normalize(texts[rowIndex][colIndex]) === monthName) {
        return rowIndex;
      }
    }
  }

  return -1;
}

function findColumnByHeader(texts: string[][], headerText: string): number {
  const normalizedHeader: string = normalize(headerText);

  for (let rowIndex = 0; rowIndex < texts.length; rowIndex++) {
    for (let colIndex = 0; colIndex < texts[rowIndex].length; colIndex++) {
      if (normalize(texts[rowIndex][colIndex]) === normalizedHeader) {
        return colIndex;
      }
    }
  }

  return -1;
}

function findNextMonthRow(texts: string[][], currentMonthRow: number, monthNames: string[]): number {
  for (let rowIndex = currentMonthRow + 1; rowIndex < texts.length; rowIndex++) {
    for (let colIndex = 0; colIndex < texts[rowIndex].length; colIndex++) {
      const value: string = normalize(texts[rowIndex][colIndex]);

      for (let monthIndex = 0; monthIndex < monthNames.length; monthIndex++) {
        if (value === monthNames[monthIndex]) {
          return rowIndex;
        }
      }
    }
  }

  return texts.length;
}

function getEmployeeRows(
  texts: string[][],
  monthRow: number,
  nextMonthRow: number,
  sequenceColumnIndex: number,
  nameColumnIndex: number
): number[] {
  const rows: number[] = [];

  for (let rowIndex = monthRow + 1; rowIndex < nextMonthRow; rowIndex++) {
    const sequenceValue: string = normalize(readText(texts, rowIndex, sequenceColumnIndex));
    const employeeName: string = normalize(readText(texts, rowIndex, nameColumnIndex));

    if (sequenceValue !== "" && employeeName !== "") {
      rows.push(rowIndex);
    }
  }

  return rows;
}

function getDayColumns(monthHeaderRow: string[]): { day: number; colIndex: number }[] {
  const result: { day: number; colIndex: number }[] = [];

  for (let colIndex = 0; colIndex < monthHeaderRow.length; colIndex++) {
    const rawValue: string = monthHeaderRow[colIndex] ? monthHeaderRow[colIndex].trim() : "";

    if (rawValue === "") {
      continue;
    }

    const dayNumber: number = Number(rawValue);
    if (Number.isInteger(dayNumber) && dayNumber >= 1 && dayNumber <= 31) {
      result.push({ day: dayNumber, colIndex: colIndex });
    }
  }

  return result;
}

function readText(texts: string[][], rowIndex: number, colIndex: number): string {
  if (rowIndex < 0 || rowIndex >= texts.length) {
    return "";
  }

  if (colIndex < 0 || colIndex >= texts[rowIndex].length) {
    return "";
  }

  const value: string = texts[rowIndex][colIndex];
  return value ? value.trim() : "";
}

function normalize(value: string): string {
  if (!value) {
    return "";
  }

  return value.toString().trim().replace(/\s+/g, " ").toUpperCase();
}

function csvEscape(value: string): string {
  const safeValue: string = value ? value.toString() : "";
  const escapedValue: string = safeValue.replace(/"/g, "\"\"");
  return `"${escapedValue}"`;
}

function buildCsvFileName(year: number, month: number, monthName: string): string {
  const monthNumber: string = String(month).padStart(2, "0");
  const normalizedMonthName: string = monthName.toLowerCase();
  return `pontaj-${year}-${monthNumber}-${normalizedMonthName}.csv`;
}
