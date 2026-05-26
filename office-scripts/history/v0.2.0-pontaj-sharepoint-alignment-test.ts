type DayColumn = {
  day: number;
  colIndex: number;
};

type PontajRunResult = {
  sheetName: string;
  monthName: string;
  employeeCount: number;
  updatedCells: number;
};

function main(
  workbook: ExcelScript.Workbook,
  year: number,
  month: number
): PontajRunResult {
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

  const colors = {
    workday: "#FFFFFF",
    weekend: "#F2F2F2"
  };

  if (month < 1 || month > 12) {
    throw new Error("Luna trebuie sa fie intre 1 si 12.");
  }

  const sheetName: string = String(year);
  const monthName: string = monthNames[month - 1];
  const sheet: ExcelScript.Worksheet = workbook.getWorksheet(sheetName);

  if (!sheet) {
    throw new Error(`Nu exista sheet-ul ${sheetName}.`);
  }

  const usedRange: ExcelScript.Range = sheet.getUsedRange();
  if (!usedRange) {
    throw new Error(`Sheet-ul ${sheetName} este gol.`);
  }

  const texts: string[][] = usedRange.getTexts();
  const monthRow: number = findMonthRow(texts, monthName);

  if (monthRow === -1) {
    throw new Error(`Nu am gasit blocul pentru luna ${monthName}.`);
  }

  const dayColumns: DayColumn[] = getDayColumns(texts[monthRow]);
  if (dayColumns.length === 0) {
    throw new Error(`Nu am gasit zilele pentru luna ${monthName}.`);
  }

  const nextMonthRow: number = findNextMonthRow(texts, monthRow, monthNames);
  const employeeRows: number[] = getEmployeeRows(texts, monthRow, nextMonthRow);

  let updatedCells = 0;

  for (let employeeIndex = 0; employeeIndex < employeeRows.length; employeeIndex++) {
    const rowIndex: number = employeeRows[employeeIndex];

    for (let dayIndex = 0; dayIndex < dayColumns.length; dayIndex++) {
      const dayInfo: DayColumn = dayColumns[dayIndex];
      const currentDate: Date = new Date(year, month - 1, dayInfo.day);
      const cell: ExcelScript.Range = usedRange.getCell(rowIndex, dayInfo.colIndex);

      cell.clear(ExcelScript.ClearApplyTo.contents);

      if (isWeekend(currentDate)) {
        cell.getFormat().getFill().setColor(colors.weekend);
      } else {
        cell.getFormat().getFill().setColor(colors.workday);
        cell.setValue(8);
      }

      cell.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
      cell.getFormat().setVerticalAlignment(ExcelScript.VerticalAlignment.center);
      cell.getFormat().getFont().setBold(false);

      updatedCells++;
    }
  }

  return {
    sheetName,
    monthName,
    employeeCount: employeeRows.length,
    updatedCells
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

function getEmployeeRows(texts: string[][], monthRow: number, nextMonthRow: number): number[] {
  const rows: number[] = [];

  for (let rowIndex = monthRow + 1; rowIndex < nextMonthRow; rowIndex++) {
    const row: string[] = texts[rowIndex];

    if (row.length < 3) {
      continue;
    }

    const sequenceValue: string = normalize(row[1]);
    const employeeName: string = normalize(row[2]);

    if (sequenceValue !== "" && employeeName !== "") {
      rows.push(rowIndex);
    }
  }

  return rows;
}

function getDayColumns(monthHeaderRow: string[]): DayColumn[] {
  const result: DayColumn[] = [];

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

function isWeekend(date: Date): boolean {
  const dayOfWeek: number = date.getDay();
  return dayOfWeek === 0 || dayOfWeek === 6;
}

function normalize(value: string): string {
  if (!value) {
    return "";
  }

  return value.toString().trim().replace(/\s+/g, " ").toUpperCase();
}
