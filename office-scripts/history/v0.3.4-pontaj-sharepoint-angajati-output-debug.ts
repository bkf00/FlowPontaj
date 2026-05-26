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

  const workdayColor: string = "#FFFFFF";
  const weekendColor: string = "#F2F2F2";
  const notEmployedColor: string = "#ADCBF8";

  console.log("=== Pontaj SharePoint v0.3.4 debug start ===");
  console.log(`Input year=${year}, month=${month}`);

  if (month < 1 || month > 12) {
    throw new Error("Luna trebuie sa fie intre 1 si 12.");
  }

  const sheetName: string = String(year);
  const monthName: string = monthNames[month - 1];
  const sheet: ExcelScript.Worksheet = workbook.getWorksheet(sheetName);

  console.log(`Target sheet='${sheetName}', monthName='${monthName}'`);

  if (!sheet) {
    throw new Error(`Nu exista sheet-ul ${sheetName}.`);
  }

  const usedRange: ExcelScript.Range = sheet.getUsedRange();
  if (!usedRange) {
    throw new Error(`Sheet-ul ${sheetName} este gol.`);
  }

  const usedRangeAddress: string = usedRange.getAddress();
  const texts: string[][] = usedRange.getTexts();
  console.log(`Used range address: ${usedRangeAddress}`);
  console.log(`Used range rows=${texts.length}, cols=${texts.length > 0 ? texts[0].length : 0}`);

  const employees: { NumeComplet: string; NormaOreZi: number | string; DataAngajare: string }[] =
    JSON.parse(employeesJson) as { NumeComplet: string; NormaOreZi: number | string; DataAngajare: string }[];

  console.log(`Employees from JSON: ${employees.length}`);
  for (let i = 0; i < employees.length; i++) {
    console.log(`Input employee ${i + 1}: '${employees[i].NumeComplet}', norma='${employees[i].NormaOreZi}', data='${employees[i].DataAngajare}'`);
  }

  const monthRow: number = findMonthRow(texts, monthName);
  console.log(`Detected month row index inside usedRange: ${monthRow}`);

  if (monthRow === -1) {
    throw new Error(`Nu am gasit blocul pentru luna ${monthName}.`);
  }

  const sequenceColumnIndex: number = findColumnByHeader(texts, "NR CRT");
  const nameColumnIndex: number = findColumnByHeader(texts, "NUME PRENUME");

  console.log(`Detected sequenceColumnIndex=${sequenceColumnIndex}`);
  console.log(`Detected nameColumnIndex=${nameColumnIndex}`);

  if (sequenceColumnIndex === -1) {
    throw new Error("Nu am gasit coloana 'Nr crt' in antet.");
  }

  if (nameColumnIndex === -1) {
    throw new Error("Nu am gasit coloana 'Nume Prenume' in antet.");
  }

  const dayColumns: { day: number; colIndex: number }[] = getDayColumns(texts[monthRow]);
  console.log(`Detected day columns count: ${dayColumns.length}`);
  for (let i = 0; i < dayColumns.length && i < 10; i++) {
    console.log(`Day map ${i + 1}: day=${dayColumns[i].day}, colIndex=${dayColumns[i].colIndex}`);
  }

  if (dayColumns.length === 0) {
    throw new Error(`Nu am gasit zilele pentru luna ${monthName}.`);
  }

  const nextMonthRow: number = findNextMonthRow(texts, monthRow, monthNames);
  console.log(`Detected next month row index inside usedRange: ${nextMonthRow}`);

  const employeeRows: number[] = getEmployeeRows(texts, monthRow, nextMonthRow, sequenceColumnIndex, nameColumnIndex);
  console.log(`Employee rows detected in month: ${employeeRows.length}`);

  const sheetRowByEmployee: Record<string, number> = {};

  for (let index = 0; index < employeeRows.length; index++) {
    const rowIndex: number = employeeRows[index];
    const employeeNameRaw: string = texts[rowIndex][nameColumnIndex];
    const employeeName: string = normalize(employeeNameRaw);

    console.log(`Sheet employee row ${index + 1}: usedRangeRow=${rowIndex}, raw='${employeeNameRaw}', normalized='${employeeName}'`);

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

    console.log(`Matching input employee '${employee.NumeComplet}' normalized='${employeeName}' -> rowIndex=${rowIndex}`);

    if (rowIndex === undefined) {
      missingEmployeesInSheet.push(employee.NumeComplet);
      console.log(`Missing employee in sheet: '${employee.NumeComplet}'`);
      continue;
    }

    matchedEmployees++;

    const dailyNorm: number = Number(employee.NormaOreZi) || 8;
    const hiringDate: Date | null = parseDateOnly(employee.DataAngajare);

    console.log(`Updating employee '${employee.NumeComplet}' at usedRangeRow=${rowIndex}, dailyNorm=${dailyNorm}, hiringDate=${hiringDate ? dateToKey(hiringDate) : "null"}`);

    for (let dayIndex = 0; dayIndex < dayColumns.length; dayIndex++) {
      const dayInfo: { day: number; colIndex: number } = dayColumns[dayIndex];
      const currentDate: Date = new Date(year, month - 1, dayInfo.day);
      const cell: ExcelScript.Range = usedRange.getCell(rowIndex, dayInfo.colIndex);

      cell.clear(ExcelScript.ClearApplyTo.contents);

      if (hiringDate && currentDate.getTime() < hiringDate.getTime()) {
        cell.getFormat().getFill().setColor(notEmployedColor);
      } else if (isWeekend(currentDate)) {
        cell.getFormat().getFill().setColor(weekendColor);
      } else {
        cell.getFormat().getFill().setColor(workdayColor);
        cell.setValue(dailyNorm);
      }

      cell.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
      cell.getFormat().setVerticalAlignment(ExcelScript.VerticalAlignment.center);
      cell.getFormat().getFont().setBold(false);

      updatedCells++;
    }
  }

  console.log(`matchedEmployees=${matchedEmployees}`);
  console.log(`updatedCells=${updatedCells}`);
  console.log(`missingEmployeesInSheet=${JSON.stringify(missingEmployeesInSheet)}`);
  console.log("=== Pontaj SharePoint v0.3.4 debug end ===");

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
  const year: string = String(date.getFullYear());
  const month: string = String(date.getMonth() + 1).padStart(2, "0");
  const day: string = String(date.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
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
