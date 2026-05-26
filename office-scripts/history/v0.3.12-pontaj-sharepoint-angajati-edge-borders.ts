type PontajRunResult = {
  sheetName: string;
  monthName: string;
  usedRangeAddress: string;
  dayColumnCount: number;
  employeeRowsInMonth: number;
  employeesFromInput: number;
  matchedEmployees: number;
  updatedCells: number;
  legalHolidaysApplied: number;
  missingEmployeesInSheet: string[];
};

function main(workbook: ExcelScript.Workbook, year: number, month: number): PontajRunResult {
  const testEmployees: { NumeComplet: string; NormaOreZi: number | string; DataAngajare: string }[] = [
    { NumeComplet: "Lupu Mihai - Catalin", NormaOreZi: 8, DataAngajare: "2024-01-01" },
    { NumeComplet: "Pachide Valentin", NormaOreZi: 8, DataAngajare: "2024-01-01" },
    { NumeComplet: "Timofti Tudor", NormaOreZi: 6, DataAngajare: "2026-04-10" }
  ];

  const legalHolidayDates: string[] = [
    "2026-01-01",
    "2026-01-02",
    "2026-01-06",
    "2026-01-07",
    "2026-01-24",
    "2026-04-10",
    "2026-04-12",
    "2026-04-13",
    "2026-05-01",
    "2026-05-31",
    "2026-06-01",
    "2026-08-15",
    "2026-11-30",
    "2026-12-01",
    "2026-12-25",
    "2026-12-26"
  ];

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

  console.log("=== Pontaj SharePoint v0.3.9 debug start ===");
  console.log("Aceasta versiune foloseste angajati si sarbatori legale hardcodate doar pentru test.");
  console.log(`Input year=${year}, month=${month}`);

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
  const holidaySet: Record<string, boolean> = buildHolidaySet(legalHolidayDates);

  console.log(`UsedRange=${usedRangeAddress}`);
  console.log(`UsedRange rows=${texts.length}, cols=${texts.length > 0 ? texts[0].length : 0}`);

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

  const dayColumns: { day: number; colIndex: number }[] = getDayColumns(texts[monthRow]);
  if (dayColumns.length === 0) {
    throw new Error(`Nu am gasit zilele pentru luna ${monthName}.`);
  }

  const nextMonthRow: number = findNextMonthRow(texts, monthRow, monthNames);
  const employeeRows: number[] = getEmployeeRows(texts, monthRow, nextMonthRow, sequenceColumnIndex, nameColumnIndex);

  if (employeeRows.length === 0) {
    throw new Error(`Nu am gasit randuri de angajati pentru luna ${monthName}.`);
  }

  const firstEmployeeRow: number = employeeRows[0];
  const lastEmployeeRow: number = employeeRows[employeeRows.length - 1];
  const firstDayColumnIndex: number = dayColumns[0].colIndex;
  const lastDayColumnIndex: number = dayColumns[dayColumns.length - 1].colIndex;
  const baseInteriorFormat: ExcelScript.Range = findBaseInteriorFormatCell(usedRange, dayColumns, firstEmployeeRow, year, month);
  const holidayFillColor: string = findLegendFillColor(usedRange, texts, "SARBATOARE LEGALA", "#F7EBDD");
  const weekendFillColor: string = findLegendFillColor(usedRange, texts, "S/D -SAMBATA/DUMINICA", "#F2F2F2");
  const notEmployedFillColor: string = findLegendFillColor(usedRange, texts, "PERIOADA IN CARE NU A FOST ANGAJAT", "#ADCBF8");
  const workdayFillColor: string = "#FFFFFF";

  console.log(`monthRow=${monthRow}, nextMonthRow=${nextMonthRow}`);
  console.log(`sequenceColumnIndex=${sequenceColumnIndex}, nameColumnIndex=${nameColumnIndex}`);
  console.log(`employeeRows=${employeeRows.length}, firstEmployeeRow=${firstEmployeeRow}, lastEmployeeRow=${lastEmployeeRow}`);
  console.log(`dayBorders firstDayColumnIndex=${firstDayColumnIndex}, lastDayColumnIndex=${lastDayColumnIndex}`);
  console.log(`baseInteriorFormat=${baseInteriorFormat.getAddress()}`);
  console.log(`legendColors workday=${workdayFillColor}, holiday=${holidayFillColor}, weekend=${weekendFillColor}, notEmployed=${notEmployedFillColor}`);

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
  let legalHolidaysApplied = 0;
  const missingEmployeesInSheet: string[] = [];

  for (let employeeIndex = 0; employeeIndex < testEmployees.length; employeeIndex++) {
    const employee: { NumeComplet: string; NormaOreZi: number | string; DataAngajare: string } = testEmployees[employeeIndex];
    const employeeName: string = normalize(employee.NumeComplet);
    const rowIndex: number = sheetRowByEmployee[employeeName];

    console.log(`matchEmployee '${employee.NumeComplet}' -> rowIndex=${rowIndex}`);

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
      const dateKey: string = dateToKey(currentDate);
      const cell: ExcelScript.Range = usedRange.getCell(rowIndex, dayInfo.colIndex);

      copyTableInteriorFormat(baseInteriorFormat, cell);
      cell.clear(ExcelScript.ClearApplyTo.contents);

      if (isWeekend(currentDate)) {
        cell.getFormat().getFill().setColor(weekendFillColor);
      } else if (holidaySet[dateKey] === true) {
        cell.getFormat().getFill().setColor(holidayFillColor);
        legalHolidaysApplied++;
      } else if (hiringDate && currentDate.getTime() < hiringDate.getTime()) {
        cell.getFormat().getFill().setColor(notEmployedFillColor);
      } else {
        cell.getFormat().getFill().setColor(workdayFillColor);
        cell.setValue(dailyNorm);
      }

      applyTableAlignment(cell);

      if (rowIndex === lastEmployeeRow) {
        applyBottomTableBorder(cell);
      }

      if (dayInfo.colIndex === firstDayColumnIndex) {
        applyLeftTableBorder(cell);
      }

      if (dayInfo.colIndex === lastDayColumnIndex) {
        applyRightTableBorder(cell);
      }

      updatedCells++;
    }
  }

  console.log(`matchedEmployees=${matchedEmployees}`);
  console.log(`updatedCells=${updatedCells}`);
  console.log(`legalHolidaysApplied=${legalHolidaysApplied}`);
  console.log(`missingEmployeesInSheet=${JSON.stringify(missingEmployeesInSheet)}`);
  console.log("=== Pontaj SharePoint v0.3.9 debug end ===");

  return {
    sheetName: sheetName,
    monthName: monthName,
    usedRangeAddress: usedRangeAddress,
    dayColumnCount: dayColumns.length,
    employeeRowsInMonth: employeeRows.length,
    employeesFromInput: testEmployees.length,
    matchedEmployees: matchedEmployees,
    updatedCells: updatedCells,
    legalHolidaysApplied: legalHolidaysApplied,
    missingEmployeesInSheet: missingEmployeesInSheet
  };
}

function copyTableInteriorFormat(source: ExcelScript.Range, target: ExcelScript.Range): void {
  target.copyFrom(source, ExcelScript.RangeCopyType.formats, false, false);
}

function applyTableAlignment(cell: ExcelScript.Range): void {
  cell.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
  cell.getFormat().setVerticalAlignment(ExcelScript.VerticalAlignment.center);
  cell.getFormat().getFont().setBold(false);
}

function applyBottomTableBorder(cell: ExcelScript.Range): void {
  const bottomBorder: ExcelScript.RangeBorder = cell.getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeBottom);
  bottomBorder.setStyle(ExcelScript.BorderLineStyle.continuous);
  bottomBorder.setWeight(ExcelScript.BorderWeight.thick);
}

function applyLeftTableBorder(cell: ExcelScript.Range): void {
  const leftBorder: ExcelScript.RangeBorder = cell.getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeLeft);
  leftBorder.setStyle(ExcelScript.BorderLineStyle.continuous);
  leftBorder.setWeight(ExcelScript.BorderWeight.thick);
}

function applyRightTableBorder(cell: ExcelScript.Range): void {
  const rightBorder: ExcelScript.RangeBorder = cell.getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeRight);
  rightBorder.setStyle(ExcelScript.BorderLineStyle.continuous);
  rightBorder.setWeight(ExcelScript.BorderWeight.thick);
}

function buildHolidaySet(holidayDates: string[]): Record<string, boolean> {
  const result: Record<string, boolean> = {};

  for (let index = 0; index < holidayDates.length; index++) {
    result[holidayDates[index]] = true;
  }

  return result;
}

function findBaseInteriorFormatCell(
  usedRange: ExcelScript.Range,
  dayColumns: { day: number; colIndex: number }[],
  firstEmployeeRow: number,
  year: number,
  month: number
): ExcelScript.Range {
  for (let index = 0; index < dayColumns.length; index++) {
    const dayInfo: { day: number; colIndex: number } = dayColumns[index];
    const currentDate: Date = new Date(year, month - 1, dayInfo.day);

    if (!isWeekend(currentDate)) {
      return usedRange.getCell(firstEmployeeRow, dayInfo.colIndex);
    }
  }

  return usedRange.getCell(firstEmployeeRow, dayColumns[0].colIndex);
}

function findLegendFillColor(
  usedRange: ExcelScript.Range,
  texts: string[][],
  legendLabel: string,
  fallbackColor: string
): string {
  const template: ExcelScript.Range | null = findLegendFormatTemplate(usedRange, texts, legendLabel);

  if (!template) {
    console.log(`Legend label '${legendLabel}' not found. Using fallback ${fallbackColor}`);
    return fallbackColor;
  }

  const fillColor: string = template.getFormat().getFill().getColor();

  if (!fillColor) {
    console.log(`Legend label '${legendLabel}' has no fill color. Using fallback ${fallbackColor}`);
    return fallbackColor;
  }

  return fillColor;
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

function dateToKey(date: Date): string {
  const dateYear: string = String(date.getFullYear());
  const dateMonth: string = String(date.getMonth() + 1).padStart(2, "0");
  const dateDay: string = String(date.getDate()).padStart(2, "0");
  return `${dateYear}-${dateMonth}-${dateDay}`;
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
