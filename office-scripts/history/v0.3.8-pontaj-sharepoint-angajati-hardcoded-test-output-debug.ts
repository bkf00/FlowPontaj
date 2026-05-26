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

function main(workbook: ExcelScript.Workbook, year: number, month: number): PontajRunResult {
  const testEmployees: { NumeComplet: string; NormaOreZi: number | string; DataAngajare: string }[] = [
    {
      NumeComplet: "Lupu Mihai - Catalin",
      NormaOreZi: 8,
      DataAngajare: "2024-01-01"
    },
    {
      NumeComplet: "Pachide Valentin",
      NormaOreZi: 8,
      DataAngajare: "2024-01-01"
    },
    {
      NumeComplet: "Timofti Tudor",
      NormaOreZi: 6,
      DataAngajare: "2026-04-10"
    }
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

  console.log("=== Pontaj SharePoint v0.3.8 debug start ===");
  console.log(`Input year=${year}, month=${month}`);
  console.log(`Hardcoded test employees count=${testEmployees.length}`);

  if (month < 1 || month > 12) {
    throw new Error("Luna trebuie sa fie intre 1 si 12.");
  }

  const sheetName: string = String(year);
  const monthName: string = monthNames[month - 1];
  const sheet: ExcelScript.Worksheet = workbook.getWorksheet(sheetName);

  console.log(`Target sheet='${sheetName}', month='${monthName}'`);

  if (!sheet) {
    throw new Error(`Nu exista sheet-ul ${sheetName}.`);
  }

  const usedRange: ExcelScript.Range = sheet.getUsedRange();
  if (!usedRange) {
    throw new Error(`Sheet-ul ${sheetName} este gol.`);
  }

  const usedRangeAddress: string = usedRange.getAddress();
  const texts: string[][] = usedRange.getTexts();

  console.log(`UsedRange=${usedRangeAddress}`);
  console.log(`UsedRange rows=${texts.length}, cols=${texts.length > 0 ? texts[0].length : 0}`);

  const monthRow: number = findMonthRow(texts, monthName);
  console.log(`monthRow=${monthRow}`);

  if (monthRow === -1) {
    throw new Error(`Nu am gasit blocul pentru luna ${monthName}.`);
  }

  const sequenceColumnIndex: number = findColumnByHeader(texts, "NR CRT");
  const nameColumnIndex: number = findColumnByHeader(texts, "NUME PRENUME");

  console.log(`sequenceColumnIndex=${sequenceColumnIndex}`);
  console.log(`nameColumnIndex=${nameColumnIndex}`);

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

  console.log(`weekendFormatTemplate=${weekendFormatTemplate ? weekendFormatTemplate.getAddress() : "NOT FOUND"}`);
  console.log(`notEmployedFormatTemplate=${notEmployedFormatTemplate ? notEmployedFormatTemplate.getAddress() : "NOT FOUND"}`);

  if (!weekendFormatTemplate) {
    throw new Error("Nu am gasit formatul de legenda pentru S/D - Sambata/Duminica.");
  }

  if (!notEmployedFormatTemplate) {
    throw new Error("Nu am gasit formatul de legenda pentru perioada in care nu a fost angajat.");
  }

  const dayColumns: { day: number; colIndex: number }[] = getDayColumns(texts[monthRow]);
  console.log(`dayColumnCount=${dayColumns.length}`);

  for (let index = 0; index < dayColumns.length && index < 10; index++) {
    console.log(`dayMap ${index + 1}: day=${dayColumns[index].day}, colIndex=${dayColumns[index].colIndex}`);
  }

  if (dayColumns.length === 0) {
    throw new Error(`Nu am gasit zilele pentru luna ${monthName}.`);
  }

  const nextMonthRow: number = findNextMonthRow(texts, monthRow, monthNames);
  const employeeRows: number[] = getEmployeeRows(texts, monthRow, nextMonthRow, sequenceColumnIndex, nameColumnIndex);
  const sheetRowByEmployee: Record<string, number> = {};

  console.log(`nextMonthRow=${nextMonthRow}`);
  console.log(`employeeRowsInMonth=${employeeRows.length}`);

  for (let index = 0; index < employeeRows.length; index++) {
    const rowIndex: number = employeeRows[index];
    const rawName: string = texts[rowIndex][nameColumnIndex];
    const employeeName: string = normalize(rawName);

    console.log(`sheetEmployee ${index + 1}: rowIndex=${rowIndex}, raw='${rawName}', normalized='${employeeName}'`);

    if (employeeName !== "") {
      sheetRowByEmployee[employeeName] = rowIndex;
    }
  }

  let matchedEmployees = 0;
  let updatedCells = 0;
  const missingEmployeesInSheet: string[] = [];

  for (let employeeIndex = 0; employeeIndex < testEmployees.length; employeeIndex++) {
    const employee: { NumeComplet: string; NormaOreZi: number | string; DataAngajare: string } = testEmployees[employeeIndex];
    const employeeName: string = normalize(employee.NumeComplet);
    const rowIndex: number = sheetRowByEmployee[employeeName];

    console.log(`matchEmployee '${employee.NumeComplet}' normalized='${employeeName}' -> rowIndex=${rowIndex}`);

    if (rowIndex === undefined) {
      missingEmployeesInSheet.push(employee.NumeComplet);
      continue;
    }

    matchedEmployees++;

    const dailyNorm: number = Number(employee.NormaOreZi) || 8;
    const hiringDate: Date | null = parseDateOnly(employee.DataAngajare);

    console.log(`updateEmployee '${employee.NumeComplet}', dailyNorm=${dailyNorm}, hiringDate=${hiringDate ? dateToKey(hiringDate) : "null"}`);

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
        // For ordinary workdays we keep the existing table formatting and only update the value.
        cell.setValue(dailyNorm);
      }

      updatedCells++;
    }
  }

  console.log(`matchedEmployees=${matchedEmployees}`);
  console.log(`updatedCells=${updatedCells}`);
  console.log(`missingEmployeesInSheet=${JSON.stringify(missingEmployeesInSheet)}`);
  console.log("=== Pontaj SharePoint v0.3.8 debug end ===");

  return {
    sheetName: sheetName,
    monthName: monthName,
    usedRangeAddress: usedRangeAddress,
    sequenceColumnIndex: sequenceColumnIndex,
    nameColumnIndex: nameColumnIndex,
    dayColumnCount: dayColumns.length,
    employeeRowsInMonth: employeeRows.length,
    employeesFromInput: testEmployees.length,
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

        console.log(`legend '${legendLabel}' found at row=${rowIndex}, col=${colIndex}, templateCol=${templateColumnIndex}`);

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

    console.log(`legendCandidate row=${rowIndex}, col=${colIndex}, fill='${fillColor}'`);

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
