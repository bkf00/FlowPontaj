type TestEmployee = {
  NumeComplet: string;
  NormaOreZi: number;
  DataAngajare: string;
  DataPlecare: string;
};

type MonthResult = {
  month: number;
  monthName: string;
  dayColumnCount: number;
  employeeRowsInMonth: number;
  activeEmployeesInMonth: number;
  matchedEmployees: number;
  updatedCells: number;
  legalHolidaysApplied: number;
  missingEmployeesInSheet: string[];
};

type PontajRunResult = {
  sheetName: string;
  year: number;
  monthsProcessed: number;
  totalUpdatedCells: number;
  results: MonthResult[];
};

function main(workbook: ExcelScript.Workbook): PontajRunResult {
  const year: number = 2026;
  const monthsToRun: number[] = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12];

  const employees: TestEmployee[] = [
    { NumeComplet: "Lupu Mihai - Catalin", NormaOreZi: 8, DataAngajare: "2024-01-01", DataPlecare: "" },
    { NumeComplet: "Pachide Valentin", NormaOreZi: 8, DataAngajare: "2024-01-01", DataPlecare: "" },
    { NumeComplet: "Timofti Tudor", NormaOreZi: 6, DataAngajare: "2026-04-10", DataPlecare: "" },
    { NumeComplet: "Farcas Florin", NormaOreZi: 8, DataAngajare: "2024-01-01", DataPlecare: "2026-08-20" },
    { NumeComplet: "Ilea Sebastian", NormaOreZi: 8, DataAngajare: "2026-06-15", DataPlecare: "" },
    { NumeComplet: "Cojocaru Bogdan-Florian", NormaOreZi: 8, DataAngajare: "2026-09-01", DataPlecare: "" }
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

  const sheetName: string = String(year);
  const sheet: ExcelScript.Worksheet = workbook.getWorksheet(sheetName);

  if (!sheet) {
    throw new Error(`Nu exista sheet-ul ${sheetName}.`);
  }

  const usedRange: ExcelScript.Range = sheet.getUsedRange();
  if (!usedRange) {
    throw new Error(`Sheet-ul ${sheetName} este gol.`);
  }

  const texts: string[][] = usedRange.getTexts();
  const sequenceColumnIndex: number = findColumnByHeader(texts, "NR CRT");
  const nameColumnIndex: number = findColumnByHeader(texts, "NUME PRENUME");
  const holidaySet: Record<string, boolean> = buildDateSet(legalHolidayDates);

  if (sequenceColumnIndex === -1) {
    throw new Error("Nu am gasit coloana 'Nr crt' in antet.");
  }

  if (nameColumnIndex === -1) {
    throw new Error("Nu am gasit coloana 'Nume Prenume' in antet.");
  }

  const workdayFillColor: string = "#FFFFFF";
  const holidayFillColor: string = findLegendFillColor(usedRange, texts, "SARBATOARE LEGALA", "#F7EBDD");
  const weekendFillColor: string = findLegendFillColor(usedRange, texts, "S/D -SAMBATA/DUMINICA", "#F2F2F2");
  const notEmployedFillColor: string = findLegendFillColor(usedRange, texts, "PERIOADA IN CARE NU A FOST ANGAJAT", "#ADCBF8");

  console.log("=== Pontaj SharePoint v0.4.0 clean-format lifecycle test start ===");
  console.log("Ruleaza fara input-uri: anul 2026, lunile 3-12.");
  console.log("Aceasta versiune NU copiaza formate si NU aplica borduri. Modifica doar continut si fill.");
  console.log(`Legend colors: workday=${workdayFillColor}, holiday=${holidayFillColor}, weekend=${weekendFillColor}, inactive=${notEmployedFillColor}`);

  const results: MonthResult[] = [];
  let totalUpdatedCells = 0;

  for (let index = 0; index < monthsToRun.length; index++) {
    const month: number = monthsToRun[index];
    const result: MonthResult = processMonth(
      usedRange,
      texts,
      year,
      month,
      monthNames,
      employees,
      holidaySet,
      sequenceColumnIndex,
      nameColumnIndex,
      workdayFillColor,
      holidayFillColor,
      weekendFillColor,
      notEmployedFillColor
    );

    results.push(result);
    totalUpdatedCells += result.updatedCells;

    console.log(
      `${result.monthName}: active=${result.activeEmployeesInMonth}, matched=${result.matchedEmployees}, updated=${result.updatedCells}, holidays=${result.legalHolidaysApplied}, missing=${JSON.stringify(result.missingEmployeesInSheet)}`
    );
  }

  console.log(`Total updated cells=${totalUpdatedCells}`);
  console.log("=== Pontaj SharePoint v0.4.0 clean-format lifecycle test end ===");

  return {
    sheetName: sheetName,
    year: year,
    monthsProcessed: monthsToRun.length,
    totalUpdatedCells: totalUpdatedCells,
    results: results
  };
}

function processMonth(
  usedRange: ExcelScript.Range,
  texts: string[][],
  year: number,
  month: number,
  monthNames: string[],
  employees: TestEmployee[],
  holidaySet: Record<string, boolean>,
  sequenceColumnIndex: number,
  nameColumnIndex: number,
  workdayFillColor: string,
  holidayFillColor: string,
  weekendFillColor: string,
  notEmployedFillColor: string
): MonthResult {
  const monthName: string = monthNames[month - 1];
  const monthRow: number = findMonthRow(texts, monthName);

  if (monthRow === -1) {
    throw new Error(`Nu am gasit blocul pentru luna ${monthName}.`);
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

  const sheetRowByEmployee: Record<string, number> = {};
  for (let rowIndex = monthRow + 1; rowIndex < nextMonthRow; rowIndex++) {
    const employeeName: string = normalize(texts[rowIndex][nameColumnIndex]);

    if (employeeName !== "") {
      sheetRowByEmployee[employeeName] = rowIndex;
    }
  }

  const activeEmployees: TestEmployee[] = getActiveEmployeesForMonth(employees, year, month);
  const activeEmployeeNames: Record<string, boolean> = {};

  for (let index = 0; index < activeEmployees.length; index++) {
    activeEmployeeNames[normalize(activeEmployees[index].NumeComplet)] = true;
  }

  clearInactiveEmployeeRows(
    usedRange,
    employeeRows,
    texts,
    activeEmployeeNames,
    sequenceColumnIndex,
    nameColumnIndex,
    dayColumns,
    year,
    month,
    holidaySet,
    workdayFillColor,
    holidayFillColor,
    weekendFillColor
  );

  let matchedEmployees = 0;
  let updatedCells = 0;
  let legalHolidaysApplied = 0;
  const missingEmployeesInSheet: string[] = [];

  for (let employeeIndex = 0; employeeIndex < activeEmployees.length; employeeIndex++) {
    const employee: TestEmployee = activeEmployees[employeeIndex];
    const normalizedName: string = normalize(employee.NumeComplet);
    const rowIndex: number = sheetRowByEmployee[normalizedName];

    if (rowIndex === undefined) {
      missingEmployeesInSheet.push(employee.NumeComplet);
      continue;
    }

    matchedEmployees++;

    usedRange.getCell(rowIndex, sequenceColumnIndex).setValue(employeeIndex + 1);
    usedRange.getCell(rowIndex, nameColumnIndex).setValue(employee.NumeComplet);

    const hiringDate: Date | null = parseDateOnly(employee.DataAngajare);
    const leaveDate: Date | null = parseDateOnly(employee.DataPlecare);

    for (let dayIndex = 0; dayIndex < dayColumns.length; dayIndex++) {
      const dayInfo: { day: number; colIndex: number } = dayColumns[dayIndex];
      const currentDate: Date = new Date(year, month - 1, dayInfo.day);
      const dateKey: string = dateToKey(currentDate);
      const cell: ExcelScript.Range = usedRange.getCell(rowIndex, dayInfo.colIndex);

      cell.clear(ExcelScript.ClearApplyTo.contents);

      if (isWeekend(currentDate)) {
        cell.getFormat().getFill().setColor(weekendFillColor);
      } else if (holidaySet[dateKey] === true) {
        cell.getFormat().getFill().setColor(holidayFillColor);
        legalHolidaysApplied++;
      } else if (isInactiveOnDate(currentDate, hiringDate, leaveDate)) {
        cell.getFormat().getFill().setColor(notEmployedFillColor);
      } else {
        cell.getFormat().getFill().setColor(workdayFillColor);
        cell.setValue(employee.NormaOreZi);
      }

      updatedCells++;
    }
  }

  return {
    month: month,
    monthName: monthName,
    dayColumnCount: dayColumns.length,
    employeeRowsInMonth: employeeRows.length,
    activeEmployeesInMonth: activeEmployees.length,
    matchedEmployees: matchedEmployees,
    updatedCells: updatedCells,
    legalHolidaysApplied: legalHolidaysApplied,
    missingEmployeesInSheet: missingEmployeesInSheet
  };
}

function clearInactiveEmployeeRows(
  usedRange: ExcelScript.Range,
  employeeRows: number[],
  texts: string[][],
  activeEmployeeNames: Record<string, boolean>,
  sequenceColumnIndex: number,
  nameColumnIndex: number,
  dayColumns: { day: number; colIndex: number }[],
  year: number,
  month: number,
  holidaySet: Record<string, boolean>,
  workdayFillColor: string,
  holidayFillColor: string,
  weekendFillColor: string
): void {
  for (let index = 0; index < employeeRows.length; index++) {
    const rowIndex: number = employeeRows[index];
    const employeeName: string = normalize(texts[rowIndex][nameColumnIndex]);

    if (activeEmployeeNames[employeeName] === true) {
      continue;
    }

    // Clear identity columns for inactive employees so they do not appear in that month.
    usedRange.getCell(rowIndex, sequenceColumnIndex).clear(ExcelScript.ClearApplyTo.contents);
    usedRange.getCell(rowIndex, nameColumnIndex).clear(ExcelScript.ClearApplyTo.contents);

    // Keep CO columns untouched for now; final version should populate them from SharePoint.
    for (let dayIndex = 0; dayIndex < dayColumns.length; dayIndex++) {
      const dayInfo: { day: number; colIndex: number } = dayColumns[dayIndex];
      const currentDate: Date = new Date(year, month - 1, dayInfo.day);
      const dateKey: string = dateToKey(currentDate);
      const cell: ExcelScript.Range = usedRange.getCell(rowIndex, dayInfo.colIndex);

      cell.clear(ExcelScript.ClearApplyTo.contents);

      if (isWeekend(currentDate)) {
        cell.getFormat().getFill().setColor(weekendFillColor);
      } else if (holidaySet[dateKey] === true) {
        cell.getFormat().getFill().setColor(holidayFillColor);
      } else {
        cell.getFormat().getFill().setColor(workdayFillColor);
      }
    }
  }
}

function getActiveEmployeesForMonth(employees: TestEmployee[], year: number, month: number): TestEmployee[] {
  const activeEmployees: TestEmployee[] = [];
  const monthStart: Date = new Date(year, month - 1, 1);
  const monthEnd: Date = new Date(year, month, 0);

  for (let index = 0; index < employees.length; index++) {
    const employee: TestEmployee = employees[index];
    const hiringDate: Date | null = parseDateOnly(employee.DataAngajare);
    const leaveDate: Date | null = parseDateOnly(employee.DataPlecare);

    if (hiringDate && hiringDate.getTime() > monthEnd.getTime()) {
      continue;
    }

    if (leaveDate && leaveDate.getTime() < monthStart.getTime()) {
      continue;
    }

    activeEmployees.push(employee);
  }

  return activeEmployees;
}

function isInactiveOnDate(currentDate: Date, hiringDate: Date | null, leaveDate: Date | null): boolean {
  if (hiringDate && currentDate.getTime() < hiringDate.getTime()) {
    return true;
  }

  if (leaveDate && currentDate.getTime() > leaveDate.getTime()) {
    return true;
  }

  return false;
}

function buildDateSet(dates: string[]): Record<string, boolean> {
  const result: Record<string, boolean> = {};

  for (let index = 0; index < dates.length; index++) {
    result[dates[index]] = true;
  }

  return result;
}

function findLegendFillColor(
  usedRange: ExcelScript.Range,
  texts: string[][],
  legendLabel: string,
  fallbackColor: string
): string {
  const template: ExcelScript.Range | null = findLegendFormatTemplate(usedRange, texts, legendLabel);

  if (!template) {
    return fallbackColor;
  }

  const fillColor: string = template.getFormat().getFill().getColor();

  if (!fillColor) {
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
