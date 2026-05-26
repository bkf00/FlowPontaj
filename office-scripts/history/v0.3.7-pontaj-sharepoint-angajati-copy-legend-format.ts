type PontajRunResult = {
  sheetName: string;
  monthName: string;
  usedRangeAddress: string;
  sequenceColumnIndex: number;
  nameColumnIndex: number;
  dayColumnCount: number;
  employeeRowsInMonth: number;
  employeesFromInput: number;
  matchedEmployees: number;
  updatedCells: number;
  missingEmployeesInSheet: string[];
};

function main(
  workbook: ExcelScript.Workbook,
  year: number,
  month: number,
  employeesJson: string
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

  const usedRangeAddress: string = usedRange.getAddress();
  const texts: string[][] = usedRange.getTexts();
  const employees: { NumeComplet: string; NormaOreZi: number | string; DataAngajare: string }[] =
    JSON.parse(employeesJson) as { NumeComplet: string; NormaOreZi: number | string; DataAngajare: string }[];

  const monthRow: number = findMonthRow(texts, monthName);
  if (monthRow === -1) {
    throw new Error(`Nu am gasit blocul pentru luna ${monthName}.`);
  }

  const sequenceColumnIndex: number = findColumnByHeader(texts, "NR CRT");
  const nameColumnIndex: number = findColumnByHeader(texts, "NUME PRENUME");

  if (sequenceColumnIndex === -1) {
    throw new Error("Nu am gasit coloana 'Nr crt' in antet.");
  }

  if (nameColumnIndex === -1) {
    throw new Error("Nu am gasit coloana 'Nume Prenume' in antet.");
  }

  const weekendFormatTemplate: ExcelScript.Range | null = findLegendFormatTemplate(
    usedRange,
    texts,
    "S/D -SAMBATA/DUMINICA"
  );
  const notEmployedFormatTemplate: ExcelScript.Range | null = findLegendFormatTemplate(
    usedRange,
    texts,
    "PERIOADA IN CARE NU A FOST ANGAJAT"
  );

  if (!weekendFormatTemplate) {
    throw new Error("Nu am gasit formatul de legenda pentru S/D - Sambata/Duminica.");
  }

  if (!notEmployedFormatTemplate) {
    throw new Error("Nu am gasit formatul de legenda pentru perioada in care nu a fost angajat.");
  }

  const dayColumns: { day: number; colIndex: number }[] = getDayColumns(texts[monthRow]);
  if (dayColumns.length === 0) {
    throw new Error(`Nu am gasit zilele pentru luna ${monthName}.`);
  }

  const nextMonthRow: number = findNextMonthRow(texts, monthRow, monthNames);
  const employeeRows: number[] = getEmployeeRows(texts, monthRow, nextMonthRow, sequenceColumnIndex, nameColumnIndex);
  const sheetRowByEmployee: Record<string, number> = {};

  for (let index = 0; index < employeeRows.length; index++) {
    const rowIndex: number = employeeRows[index];
    const employeeName: string = normalize(texts[rowIndex][nameColumnIndex]);

    if (employeeName !== "") {
      sheetRowByEmployee[employeeName] = rowIndex;
    }
  }

  let matchedEmployees = 0;
  let updatedCells = 0;
  const missingEmployeesInSheet: string[] = [];

  for (let employeeIndex = 0; employeeIndex < employees.length; employeeIndex++) {
    const employee: { NumeComplet: string; NormaOreZi: number | string; DataAngajare: string } = employees[employeeIndex];
    const employeeName: string = normalize(employee.NumeComplet);
    const rowIndex: number = sheetRowByEmployee[employeeName];

    if (rowIndex === undefined) {
      missingEmployeesInSheet.push(employee.NumeComplet);
      continue;
    }

    matchedEmployees++;

    const dailyNorm: number = Number(employee.NormaOreZi) || 8;
    const hiringDate: Date | null = parseDateOnly(employee.DataAngajare);

    for (let dayIndex = 0; dayIndex < dayColumns.length; dayIndex++) {
      const dayInfo: { day: number; colIndex: number } = dayColumns[dayIndex];
      const currentDate: Date = new Date(year, month - 1, dayInfo.day);
      const cell: ExcelScript.Range = usedRange.getCell(rowIndex, dayInfo.colIndex);

      cell.clear(ExcelScript.ClearApplyTo.contents);

      if (isWeekend(currentDate)) {
        copyFullFormat(weekendFormatTemplate, cell);
      } else if (hiringDate && currentDate.getTime() < hiringDate.getTime()) {
        copyFullFormat(notEmployedFormatTemplate, cell);
      } else {
        // Keep the existing table formatting for ordinary workdays and only update the value.
        cell.setValue(dailyNorm);
      }

      updatedCells++;
    }
  }

  return {
    sheetName: sheetName,
    monthName: monthName,
    usedRangeAddress: usedRangeAddress,
    sequenceColumnIndex: sequenceColumnIndex,
    nameColumnIndex: nameColumnIndex,
    dayColumnCount: dayColumns.length,
    employeeRowsInMonth: employeeRows.length,
    employeesFromInput: employees.length,
    matchedEmployees: matchedEmployees,
    updatedCells: updatedCells,
    missingEmployeesInSheet: missingEmployeesInSheet
  };
}

function copyFullFormat(source: ExcelScript.Range, target: ExcelScript.Range): void {
  target.copyFrom(source, ExcelScript.RangeCopyType.formats, false, false);
}

function findLegendFormatTemplate(
  usedRange: ExcelScript.Range,
  texts: string[][],
  legendLabel: string
): ExcelScript.Range | null {
  const normalizedLabel: string = normalize(legendLabel);

  for (let rowIndex = 0; rowIndex < texts.length; rowIndex++) {
    for (let colIndex = 0; colIndex < texts[rowIndex].length; colIndex++) {
      const cellText: string = normalize(texts[rowIndex][colIndex]);

      if (cellText === normalizedLabel) {
        const templateColumnIndex: number = findColoredLegendCellOnLeft(usedRange, rowIndex, colIndex);

        if (templateColumnIndex !== -1) {
          return usedRange.getCell(rowIndex, templateColumnIndex);
        }
      }
    }
  }

  return null;
}

function findColoredLegendCellOnLeft(usedRange: ExcelScript.Range, rowIndex: number, labelColumnIndex: number): number {
  const minimumColumnIndex: number = Math.max(0, labelColumnIndex - 8);

  for (let colIndex = labelColumnIndex - 1; colIndex >= minimumColumnIndex; colIndex--) {
    const candidate: ExcelScript.Range = usedRange.getCell(rowIndex, colIndex);
    const fillColor: string = candidate.getFormat().getFill().getColor();

    if (fillColor !== "" && normalize(fillColor) !== "#FFFFFF") {
      return colIndex;
    }
  }

  return -1;
}

function normalize(value: string): string {
  if (!value) {
    return "";
  }

  return value.toString().trim().replace(/\s+/g, " ").toUpperCase();
}

function parseDateOnly(value: string): Date | null {
  if (!value) {
    return null;
  }

  const cleanedValue: string = value.toString().trim().slice(0, 10);
  const parts: string[] = cleanedValue.split("-");

  if (parts.length !== 3) {
    return null;
  }

  const parsedYear: number = Number(parts[0]);
  const parsedMonth: number = Number(parts[1]);
  const parsedDay: number = Number(parts[2]);

  if (!parsedYear || !parsedMonth || !parsedDay) {
    return null;
  }

  return new Date(parsedYear, parsedMonth - 1, parsedDay);
}

function isWeekend(date: Date): boolean {
  const dayOfWeek: number = date.getDay();
  return dayOfWeek === 0 || dayOfWeek === 6;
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
    const sequenceValue: string = normalize(texts[rowIndex][sequenceColumnIndex]);
    const employeeName: string = normalize(texts[rowIndex][nameColumnIndex]);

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
