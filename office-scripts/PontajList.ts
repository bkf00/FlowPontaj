type TestEmployee = {
  NumeComplet: string;
  NormaOreZi: number;
  ZileConcediuAn: number;
  DataAngajare: string;
  DataPlecare: string;
};

type TestLeave = {
  Angajat: string;
  DataInceput: string;
  DataSfarsit: string;
  TipAbsenta: string;
  StatusCerere: string;
};

type MonthResult = {
  month: number;
  monthName: string;
  activeEmployeesInMonth: number;
  deletedRows: number;
  insertedRows: number;
  deletedBlankRows: number;
  matchedEmployees: number;
  updatedCells: number;
  legalHolidaysApplied: number;
  missingEmployeesInSheet: string[];
};

type PontajRunResult = {
  sheetName: string;
  year: number;
  monthsProcessed: number;
  totalDeletedRows: number;
  totalUpdatedCells: number;
  results: MonthResult[];
};

type MonthContext = {
  usedRange: ExcelScript.Range;
  texts: string[][];
  monthRow: number;
  nextMonthRow: number;
  sequenceColumnIndex: number;
  nameColumnIndex: number;
  employeeRows: number[];
  dayColumns: { day: number; colIndex: number }[];
};

type LegendColors = {
  workdayFillColor: string;
  weekendFillColor: string;
  holidayFillColor: string;
  notEmployedFillColor: string;
};

type JanuaryFormatTemplate = {
  monthRowHeight: number;
  employeeRowHeight: number;
  separatorRowHeight: number;
};

type RawJsonValue = string | number | boolean | null | undefined | RawJsonObject | RawJsonValue[];

type RawJsonObject = {
  [key: string]: RawJsonValue;
};

type FlowOptions = {
  year: number;
  sheetName: string;
  templateSheetName: string;
  monthsToRunDescending: number[];
  legalHolidayDates: string[];
  useGeneratedTestLeaves: boolean;
  asOfDate: string;
};

function main(
  workbook: ExcelScript.Workbook,
  employeesJson: string = "",
  leavesJson: string = "",
  optionsJson: string = ""
): PontajRunResult {
  const options: FlowOptions = parseFlowOptions(optionsJson);
  const year: number = options.year;
  const templateSheetName: string = options.templateSheetName;
  const monthsToRunDescending: number[] = options.monthsToRunDescending;
  const employees: TestEmployee[] = resolveEmployees(employeesJson);
  const leaves: TestLeave[] = resolveLeaves(leavesJson, year, employees, options.useGeneratedTestLeaves || employeesJson.trim() === "");
  const legalHolidayDates: string[] = options.legalHolidayDates;
  const asOfDate: Date = parseAsOfDate(options.asOfDate, year);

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

  const sheetName: string = options.sheetName !== "" ? options.sheetName : String(year);
  const sheet: ExcelScript.Worksheet = workbook.getWorksheet(sheetName);
  const templateSheet: ExcelScript.Worksheet = workbook.getWorksheet(templateSheetName);

  if (!sheet) {
    throw new Error(`Nu exista sheet-ul ${sheetName}.`);
  }

  if (!templateSheet) {
    throw new Error(`Nu exista sheet-ul template ${templateSheetName}.`);
  }

  const holidaySet: Record<string, boolean> = buildDateSet(legalHolidayDates);
  const legendColors: LegendColors = getLegendColors(templateSheet);
  const results: MonthResult[] = [];
  let totalDeletedRows = 0;
  let totalUpdatedCells = 0;

  const fillLogLines: string[] = [];
  const carryForwardLogLines: string[] = [];
  const formatLogLines: string[] = [];

  console.log("=== Pontaj SharePoint v0.6.2 daily cutoff approved leaves alpha order start ===");
  console.log("Faza 1: sterge randuri inactive si completeaza valori.");
  console.log(`Faza 2: reformateaza blocurile lunare procesate dupa modelul din ${templateSheetName}.`);
  console.log(`Sursa angajati: ${employeesJson.trim() === "" ? "fallback test data" : "SharePoint / Power Automate JSON"}.`);
  console.log(`Sursa concedii: ${leavesJson.trim() === "" ? (options.useGeneratedTestLeaves || employeesJson.trim() === "" ? "fallback generated test data" : "lista vida") : "SharePoint / Power Automate JSON"}.`);
  console.log(`Angajati incarcati: ${employees.length}. Concedii incarcate: ${leaves.length}.`);
  console.log(`Data de referinta pentru completarea orelor lucrate: ${dateToKey(asOfDate)}.`);
  console.log(`Template de formatare folosit: ${templateSheetName}`);
  console.log(
    `Culori legenda: workday=${legendColors.workdayFillColor}, weekend=${legendColors.weekendFillColor}, holiday=${legendColors.holidayFillColor}, inactive=${legendColors.notEmployedFillColor}`
  );

  for (let index = 0; index < monthsToRunDescending.length; index++) {
    const month: number = monthsToRunDescending[index];
    const result: MonthResult = fillMonth(sheet, year, month, monthNames, employees, leaves, holidaySet, legendColors, asOfDate);

    results.push(result);
    totalDeletedRows += result.deletedRows;
    totalUpdatedCells += result.updatedCells;

    fillLogLines.push(
      `Fill ${result.monthName}: active=${result.activeEmployeesInMonth}, inserted=${result.insertedRows}, deleted=${result.deletedRows}, deletedBlank=${result.deletedBlankRows}, matched=${result.matchedEmployees}, updated=${result.updatedCells}, holidays=${result.legalHolidaysApplied}, missing=${JSON.stringify(result.missingEmployeesInSheet)}`
    );
  }

  const januaryFormatTemplate: JanuaryFormatTemplate = getJanuaryFormatTemplate(templateSheet, monthNames);
  console.log(
    `Template ${templateSheetName}: monthRowHeight=${januaryFormatTemplate.monthRowHeight}, employeeRowHeight=${januaryFormatTemplate.employeeRowHeight}, separatorRowHeight=${januaryFormatTemplate.separatorRowHeight}`
  );

  for (let index = monthsToRunDescending.length - 1; index >= 0; index--) {
    const month: number = monthsToRunDescending[index];
    const monthName: string = monthNames[month - 1];
    const context: MonthContext = getMonthContext(sheet, monthName, monthNames);
    refreshMonthCarryForwardFormulas(context, employees, year, month, monthNames);
    carryForwardLogLines.push(`Formule sold CO ${monthName}: employeeRows=${context.employeeRows.length}`);
  }

  for (let index = 0; index < monthsToRunDescending.length; index++) {
    const month: number = monthsToRunDescending[index];
    const monthName: string = monthNames[month - 1];
    const context: MonthContext = getMonthContext(sheet, monthName, monthNames);
    formatMonthBlock(context, januaryFormatTemplate);
    formatLogLines.push(`Format ${monthName}: employeeRows=${context.employeeRows.length}, dayColumns=${context.dayColumns.length}`);
  }

  if (fillLogLines.length > 0) {
    console.log(fillLogLines.join("\n"));
  }

  if (carryForwardLogLines.length > 0) {
    console.log(carryForwardLogLines.join("\n"));
  }

  if (formatLogLines.length > 0) {
    console.log(formatLogLines.join("\n"));
  }

  console.log(`Total deleted rows=${totalDeletedRows}`);
  console.log(`Total updated cells=${totalUpdatedCells}`);
  console.log("=== Pontaj SharePoint v0.6.2 daily cutoff approved leaves alpha order end ===");

  return {
    sheetName: sheetName,
    year: year,
    monthsProcessed: monthsToRunDescending.length,
    totalDeletedRows: totalDeletedRows,
    totalUpdatedCells: totalUpdatedCells,
    results: results
  };
}

function parseFlowOptions(optionsJson: string): FlowOptions {
  const defaultOptions: FlowOptions = {
    year: 2026,
    sheetName: "",
    templateSheetName: "TEMPLATE_PONTAJ",
    monthsToRunDescending: [12, 11, 10, 9, 8, 7, 6, 5, 4, 3, 2, 1],
    legalHolidayDates: getDefaultLegalHolidayDates(),
    useGeneratedTestLeaves: false,
    asOfDate: ""
  };

  if (optionsJson.trim() === "") {
    return defaultOptions;
  }

  const parsedRoot: RawJsonObject = parseJsonObject(optionsJson, "optionsJson");

  const parsedYear: number = parseIntegerOrDefault(readRawNumber(parsedRoot, ["year", "Year", "An"]), defaultOptions.year);
  const parsedSheetName: string = readRawString(parsedRoot, ["sheetName", "SheetName", "NumeSheet"]);
  const parsedTemplateSheetName: string = readRawString(parsedRoot, ["templateSheetName", "TemplateSheetName", "NumeTemplate"]);
  const parsedMonths: number[] = readRawNumberArray(parsedRoot, ["monthsToRunDescending", "MonthsToRunDescending", "LuniDeRulat"]);
  const parsedHolidayDates: string[] = readRawStringArray(parsedRoot, ["legalHolidayDates", "LegalHolidayDates", "SarbatoriLegale"]);
  const useGeneratedTestLeaves: boolean = readRawBoolean(parsedRoot, ["useGeneratedTestLeaves", "UseGeneratedTestLeaves", "GenereazaConcediiTest"]);
  const parsedAsOfDate: string = readRawDateString(parsedRoot, ["asOfDate", "AsOfDate", "DataReferinta", "today", "Today"]);

  return {
    year: parsedYear,
    sheetName: parsedSheetName,
    templateSheetName: parsedTemplateSheetName !== "" ? parsedTemplateSheetName : defaultOptions.templateSheetName,
    monthsToRunDescending: parsedMonths.length > 0 ? parsedMonths : defaultOptions.monthsToRunDescending,
    legalHolidayDates: parsedHolidayDates.length > 0 ? parsedHolidayDates : defaultOptions.legalHolidayDates,
    useGeneratedTestLeaves: useGeneratedTestLeaves,
    asOfDate: parsedAsOfDate
  };
}

function resolveEmployees(employeesJson: string): TestEmployee[] {
  if (employeesJson.trim() === "") {
    return getDefaultTestEmployees();
  }

  const rawItems: RawJsonObject[] = parseJsonArrayOfObjects(employeesJson, "employeesJson");
  const employees: TestEmployee[] = [];

  for (let index = 0; index < rawItems.length; index++) {
    const rawEmployee: RawJsonObject = rawItems[index];
    const employeeName: string = readRawString(rawEmployee, ["NumeComplet", "numeComplet", "Title", "title", "Nume complet", "Nume"]);
    const normaOreZi: number = readRawNumber(rawEmployee, ["NormaOreZi", "normaOreZi", "Norma ore zi"]);
    const zileConcediuAn: number = readRawNumber(rawEmployee, ["ZileConcediuAn", "zileConcediuAn", "Zile concediu an", "ZileConcediu"]);
    const dataAngajare: string = readRawDateString(rawEmployee, ["DataAngajare", "dataAngajare", "Data angajare"]);
    const dataPlecare: string = readRawDateString(rawEmployee, ["DataPlecare", "dataPlecare", "Data plecare"]);

    if (employeeName === "") {
      continue;
    }

    if (normaOreZi <= 0) {
      throw new Error(`Angajatul '${employeeName}' nu are NormaOreZi valida in employeesJson.`);
    }

    if (dataAngajare === "") {
      throw new Error(`Angajatul '${employeeName}' nu are DataAngajare valida in employeesJson.`);
    }

    employees.push({
      NumeComplet: employeeName,
      NormaOreZi: normaOreZi,
      ZileConcediuAn: zileConcediuAn > 0 ? zileConcediuAn : 21,
      DataAngajare: dataAngajare,
      DataPlecare: dataPlecare
    });
  }

  if (employees.length === 0) {
    throw new Error("employeesJson a fost trimis, dar nu s-a putut extrage niciun angajat valid.");
  }

  return employees;
}

function resolveLeaves(leavesJson: string, year: number, employees: TestEmployee[], useGeneratedTestLeaves: boolean): TestLeave[] {
  if (leavesJson.trim() === "") {
    return useGeneratedTestLeaves ? generateFullYearTestLeaves(year, employees) : [];
  }

  const rawItems: RawJsonObject[] = parseJsonArrayOfObjects(leavesJson, "leavesJson");
  const leaves: TestLeave[] = [];

  for (let index = 0; index < rawItems.length; index++) {
    const rawLeave: RawJsonObject = rawItems[index];
    const angajat: string = readRawString(rawLeave, ["Angajat", "angajat", "Title", "title", "Employee", "NumeComplet"]);
    const dataInceput: string = readRawDateString(rawLeave, ["DataInceput", "dataInceput", "Data inceput"]);
    const dataSfarsit: string = readRawDateString(rawLeave, ["DataSfarsit", "dataSfarsit", "Data sfarsit"]);
    const tipAbsenta: string = normalizeLeaveType(readRawString(rawLeave, ["TipAbsenta", "tipAbsenta", "Tip absenta"]));
    const statusCerere: string = normalizeLeaveStatus(readRawString(rawLeave, ["StatusCerere", "statusCerere", "StatusCerere Value", "StatusCerereValue", "Status", "status"]));

    if (angajat === "" || dataInceput === "" || dataSfarsit === "" || tipAbsenta === "") {
      continue;
    }

    if (statusCerere !== "" && statusCerere !== "Aprobat") {
      continue;
    }

    leaves.push({
      Angajat: angajat,
      DataInceput: dataInceput,
      DataSfarsit: dataSfarsit,
      TipAbsenta: tipAbsenta,
      StatusCerere: statusCerere !== "" ? statusCerere : "Aprobat"
    });
  }

  return leaves;
}

function fillMonth(
  sheet: ExcelScript.Worksheet,
  year: number,
  month: number,
  monthNames: string[],
  employees: TestEmployee[],
  leaves: TestLeave[],
  holidaySet: Record<string, boolean>,
  legendColors: LegendColors,
  asOfDate: Date
): MonthResult {
  const monthName: string = monthNames[month - 1];
  const activeEmployees: TestEmployee[] = getActiveEmployeesForMonth(employees, year, month);
  const activeEmployeeNames: Record<string, boolean> = {};

  for (let index = 0; index < activeEmployees.length; index++) {
    activeEmployeeNames[normalize(activeEmployees[index].NumeComplet)] = true;
  }

  let context: MonthContext = getMonthContext(sheet, monthName, monthNames);
  const rowsToDelete: number[] = [];

  for (let index = 0; index < context.employeeRows.length; index++) {
    const rowIndex: number = context.employeeRows[index];
    const employeeName: string = normalize(context.texts[rowIndex][context.nameColumnIndex]);

    if (employeeName !== "" && activeEmployeeNames[employeeName] !== true) {
      rowsToDelete.push(rowIndex);
    }
  }

  rowsToDelete.sort((left: number, right: number): number => right - left);

  for (let index = 0; index < rowsToDelete.length; index++) {
    const rowIndex: number = rowsToDelete[index];
    context.usedRange.getCell(rowIndex, 0).getEntireRow().delete(ExcelScript.DeleteShiftDirection.up);
  }

  context = getMonthContext(sheet, monthName, monthNames);

  const blankRowsToDelete: number[] = getBlankRowsInsideMonthBlock(context);
  blankRowsToDelete.sort((left: number, right: number): number => right - left);

  for (let index = 0; index < blankRowsToDelete.length; index++) {
    const rowIndex: number = blankRowsToDelete[index];
    context.usedRange.getCell(rowIndex, 0).getEntireRow().delete(ExcelScript.DeleteShiftDirection.up);
  }

  context = getMonthContext(sheet, monthName, monthNames);

  let insertedRows = 0;
  const rowsNeeded: number = activeEmployees.length - context.employeeRows.length;

  if (rowsNeeded > 0) {
    const insertBeforeRowIndex: number = findEmployeeInsertBeforeRowIndex(context);

    for (let index = 0; index < rowsNeeded; index++) {
      context.usedRange.getCell(insertBeforeRowIndex, 0).getEntireRow().insert(ExcelScript.InsertShiftDirection.down);
      insertedRows++;
    }

    context = getMonthContext(sheet, monthName, monthNames);
  }

  let matchedEmployees = 0;
  let updatedCells = 0;
  let legalHolidaysApplied = 0;
  const missingEmployeesInSheet: string[] = [];

  for (let employeeIndex = 0; employeeIndex < activeEmployees.length; employeeIndex++) {
    const employee: TestEmployee = activeEmployees[employeeIndex];
    const rowIndex: number = context.monthRow + 1 + employeeIndex;

    if (rowIndex >= context.nextMonthRow) {
      missingEmployeesInSheet.push(employee.NumeComplet);
      continue;
    }

    matchedEmployees++;

    context.usedRange.getCell(rowIndex, context.sequenceColumnIndex).setValue(employeeIndex + 1);
    context.usedRange.getCell(rowIndex, context.nameColumnIndex).setValue(employee.NumeComplet);

    const hiringDate: Date | null = parseDateOnly(employee.DataAngajare);
    const leaveDate: Date | null = parseDateOnly(employee.DataPlecare);

    for (let dayIndex = 0; dayIndex < context.dayColumns.length; dayIndex++) {
      const currentDate: Date = new Date(year, month - 1, context.dayColumns[dayIndex].day);
      const dateKey: string = dateToKey(currentDate);
      const leaveForDate: TestLeave | null = findLeaveForDate(leaves, employee.NumeComplet, currentDate);
      const isFutureWorkingDay: boolean = currentDate.getTime() > asOfDate.getTime();
      context.usedRange.getCell(rowIndex, context.dayColumns[dayIndex].colIndex).clear(ExcelScript.ClearApplyTo.contents);

      if (isWeekend(currentDate)) {
        context.usedRange.getCell(rowIndex, context.dayColumns[dayIndex].colIndex).getFormat().getFill().setColor(legendColors.weekendFillColor);
      } else if (holidaySet[dateKey] === true) {
        context.usedRange.getCell(rowIndex, context.dayColumns[dayIndex].colIndex).getFormat().getFill().setColor(legendColors.holidayFillColor);
        legalHolidaysApplied++;
      } else if (isInactiveOnDate(currentDate, hiringDate, leaveDate)) {
        context.usedRange.getCell(rowIndex, context.dayColumns[dayIndex].colIndex).getFormat().getFill().setColor(legendColors.notEmployedFillColor);
      } else if (leaveForDate !== null) {
        context.usedRange.getCell(rowIndex, context.dayColumns[dayIndex].colIndex).getFormat().getFill().setColor(legendColors.workdayFillColor);
        applyLeaveValue(context, rowIndex, context.dayColumns[dayIndex].colIndex, employee, leaveForDate);
      } else if (isFutureWorkingDay) {
        context.usedRange.getCell(rowIndex, context.dayColumns[dayIndex].colIndex).getFormat().getFill().setColor(legendColors.workdayFillColor);
      } else {
        context.usedRange.getCell(rowIndex, context.dayColumns[dayIndex].colIndex).getFormat().getFill().setColor(legendColors.workdayFillColor);
        context.usedRange.getCell(rowIndex, context.dayColumns[dayIndex].colIndex).setValue(employee.NormaOreZi);
      }

      updatedCells++;
    }

    refreshCurrentMonthTotalFormulas(context, rowIndex);
  }

  return {
    month: month,
    monthName: monthName,
    activeEmployeesInMonth: activeEmployees.length,
    deletedRows: rowsToDelete.length + blankRowsToDelete.length,
    insertedRows: insertedRows,
    deletedBlankRows: blankRowsToDelete.length,
    matchedEmployees: matchedEmployees,
    updatedCells: updatedCells,
    legalHolidaysApplied: legalHolidaysApplied,
    missingEmployeesInSheet: missingEmployeesInSheet
  };
}

function getBlankRowsInsideMonthBlock(context: MonthContext): number[] {
  const rowsToDelete: number[] = [];

  for (let rowIndex = context.monthRow + 1; rowIndex < context.nextMonthRow; rowIndex++) {
    const sequenceValue: string = normalize(context.texts[rowIndex][context.sequenceColumnIndex]);
    const employeeName: string = normalize(context.texts[rowIndex][context.nameColumnIndex]);

    if (sequenceValue !== "" || employeeName !== "") {
      continue;
    }

    // Keep the final blank separator row immediately before the next month block.
    if (rowIndex === context.nextMonthRow - 1) {
      continue;
    }

    rowsToDelete.push(rowIndex);
  }

  return rowsToDelete;
}

function findLeaveForDate(leaves: TestLeave[], employeeName: string, currentDate: Date): TestLeave | null {
  const normalizedEmployeeName: string = normalize(employeeName);

  for (let index = 0; index < leaves.length; index++) {
    const leave: TestLeave = leaves[index];
    const leaveStartDate: Date | null = parseDateOnly(leave.DataInceput);
    const leaveEndDate: Date | null = parseDateOnly(leave.DataSfarsit);

    if (normalize(leave.Angajat) !== normalizedEmployeeName) {
      continue;
    }

    if (!leaveStartDate || !leaveEndDate) {
      continue;
    }

    if (currentDate.getTime() >= leaveStartDate.getTime() && currentDate.getTime() <= leaveEndDate.getTime()) {
      return leave;
    }
  }

  return null;
}

function getDefaultLegalHolidayDates(): string[] {
  return [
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
}

function getDefaultTestEmployees(): TestEmployee[] {
  return [
    { NumeComplet: "Albescu Raluca", NormaOreZi: 8, ZileConcediuAn: 30, DataAngajare: "2023-05-15", DataPlecare: "" },
    { NumeComplet: "Badea Cristian", NormaOreZi: 8, ZileConcediuAn: 25, DataAngajare: "2024-02-01", DataPlecare: "" },
    { NumeComplet: "Chiriac Sorina", NormaOreZi: 6, ZileConcediuAn: 24, DataAngajare: "2025-10-20", DataPlecare: "" },
    { NumeComplet: "Dima Robert", NormaOreZi: 4, ZileConcediuAn: 21, DataAngajare: "2025-12-31", DataPlecare: "" },
    { NumeComplet: "Enescu Mara", NormaOreZi: 8, ZileConcediuAn: 22, DataAngajare: "2026-01-01", DataPlecare: "" },
    { NumeComplet: "Filip Anca", NormaOreZi: 2, ZileConcediuAn: 20, DataAngajare: "2026-01-05", DataPlecare: "2026-12-31" },
    { NumeComplet: "Grigore Stefan", NormaOreZi: 8, ZileConcediuAn: 26, DataAngajare: "2026-01-31", DataPlecare: "" },
    { NumeComplet: "Hagi Larisa", NormaOreZi: 6, ZileConcediuAn: 24, DataAngajare: "2026-02-01", DataPlecare: "2026-02-28" },
    { NumeComplet: "Iordache Mihnea", NormaOreZi: 8, ZileConcediuAn: 21, DataAngajare: "2026-02-14", DataPlecare: "" },
    { NumeComplet: "Jipa Oana", NormaOreZi: 4, ZileConcediuAn: 20, DataAngajare: "2026-02-28", DataPlecare: "2026-03-01" },
    { NumeComplet: "Kiss Emese", NormaOreZi: 8, ZileConcediuAn: 28, DataAngajare: "2026-03-01", DataPlecare: "" },
    { NumeComplet: "Lazar Paul", NormaOreZi: 8, ZileConcediuAn: 20, DataAngajare: "2026-03-15", DataPlecare: "2026-07-15" },
    { NumeComplet: "Manole Daria", NormaOreZi: 6, ZileConcediuAn: 24, DataAngajare: "2026-03-31", DataPlecare: "" },
    { NumeComplet: "Nedelea Andrei", NormaOreZi: 8, ZileConcediuAn: 30, DataAngajare: "2026-04-01", DataPlecare: "" },
    { NumeComplet: "Oprea Teodor", NormaOreZi: 2, ZileConcediuAn: 20, DataAngajare: "2026-04-10", DataPlecare: "2026-04-10" },
    { NumeComplet: "Pavel Ioana-Maria", NormaOreZi: 8, ZileConcediuAn: 25, DataAngajare: "2026-04-30", DataPlecare: "" },
    { NumeComplet: "Qureshi Amir", NormaOreZi: 5, ZileConcediuAn: 22, DataAngajare: "2026-05-01", DataPlecare: "" },
    { NumeComplet: "Rizea Bianca", NormaOreZi: 8, ZileConcediuAn: 21, DataAngajare: "2026-05-18", DataPlecare: "2026-05-18" },
    { NumeComplet: "Sava Denis", NormaOreZi: 8, ZileConcediuAn: 24, DataAngajare: "2026-05-31", DataPlecare: "" },
    { NumeComplet: "Tudose Carla", NormaOreZi: 6, ZileConcediuAn: 26, DataAngajare: "2026-06-01", DataPlecare: "" },
    { NumeComplet: "Udrea Mircea", NormaOreZi: 4, ZileConcediuAn: 21, DataAngajare: "2026-06-15", DataPlecare: "2026-10-15" },
    { NumeComplet: "Voinea Sabina", NormaOreZi: 8, ZileConcediuAn: 30, DataAngajare: "2026-06-30", DataPlecare: "" },
    { NumeComplet: "Wagner Felix", NormaOreZi: 8, ZileConcediuAn: 20, DataAngajare: "2026-07-01", DataPlecare: "2026-07-02" },
    { NumeComplet: "Xenia Pop", NormaOreZi: 3, ZileConcediuAn: 20, DataAngajare: "2026-07-17", DataPlecare: "" },
    { NumeComplet: "Yilmaz Deniz", NormaOreZi: 8, ZileConcediuAn: 24, DataAngajare: "2026-07-31", DataPlecare: "" },
    { NumeComplet: "Zaharia Tudor", NormaOreZi: 7, ZileConcediuAn: 25, DataAngajare: "2026-08-01", DataPlecare: "" },
    { NumeComplet: "Arsene Petra", NormaOreZi: 8, ZileConcediuAn: 21, DataAngajare: "2026-08-15", DataPlecare: "2026-08-31" },
    { NumeComplet: "Balan Victor", NormaOreZi: 2, ZileConcediuAn: 20, DataAngajare: "2026-08-31", DataPlecare: "" },
    { NumeComplet: "Cazan Ilinca", NormaOreZi: 8, ZileConcediuAn: 30, DataAngajare: "2026-09-01", DataPlecare: "" },
    { NumeComplet: "Dobrescu Horia", NormaOreZi: 6, ZileConcediuAn: 24, DataAngajare: "2026-09-30", DataPlecare: "" },
    { NumeComplet: "Epure Sonia", NormaOreZi: 4, ZileConcediuAn: 20, DataAngajare: "2026-10-01", DataPlecare: "2026-10-31" },
    { NumeComplet: "Fota Calin", NormaOreZi: 8, ZileConcediuAn: 23, DataAngajare: "2026-10-16", DataPlecare: "" },
    { NumeComplet: "Ganea Ruxandra", NormaOreZi: 8, ZileConcediuAn: 28, DataAngajare: "2026-11-01", DataPlecare: "" },
    { NumeComplet: "Horvat Raul", NormaOreZi: 1, ZileConcediuAn: 20, DataAngajare: "2026-11-29", DataPlecare: "2026-11-30" },
    { NumeComplet: "Isac Delia", NormaOreZi: 8, ZileConcediuAn: 25, DataAngajare: "2026-12-01", DataPlecare: "" },
    { NumeComplet: "Joldes Marius", NormaOreZi: 4, ZileConcediuAn: 20, DataAngajare: "2026-12-15", DataPlecare: "2026-12-15" },
    { NumeComplet: "Kovacs Noemi", NormaOreZi: 8, ZileConcediuAn: 21, DataAngajare: "2026-12-31", DataPlecare: "" },
    { NumeComplet: "Viitor 2027 Test", NormaOreZi: 8, ZileConcediuAn: 21, DataAngajare: "2027-01-01", DataPlecare: "" }
  ];
}

function parseJsonObject(jsonText: string, parameterName: string): RawJsonObject {
  let parsed: RawJsonValue;

  try {
    parsed = JSON.parse(jsonText) as RawJsonValue;
  } catch (error) {
    throw new Error(`Parametrul ${parameterName} nu contine JSON valid. Verifica ghilimelele, virgulele si parantezele. Eroare initiala: ${getErrorMessage(error)}`);
  }

  if (!isRawJsonObject(parsed)) {
    throw new Error(`${parameterName} trebuie sa fie un obiect JSON valid.`);
  }

  return parsed;
}

function parseJsonArrayOfObjects(jsonText: string, parameterName: string): RawJsonObject[] {
  let parsed: RawJsonValue;

  try {
    parsed = JSON.parse(jsonText) as RawJsonValue;
  } catch (error) {
    throw new Error(`Parametrul ${parameterName} nu contine JSON valid. Verifica ghilimelele, virgulele si parantezele. Eroare initiala: ${getErrorMessage(error)}`);
  }

  if (!Array.isArray(parsed)) {
    throw new Error(`${parameterName} trebuie sa fie un array JSON valid.`);
  }

  const result: RawJsonObject[] = [];

  for (let index = 0; index < parsed.length; index++) {
    if (isRawJsonObject(parsed[index])) {
      result.push(parsed[index] as RawJsonObject);
    }
  }

  return result;
}

function isRawJsonObject(value: RawJsonValue): value is RawJsonObject {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function readRawValue(source: RawJsonObject, keys: string[]): RawJsonValue {
  for (let index = 0; index < keys.length; index++) {
    const key: string = keys[index];
    if (Object.prototype.hasOwnProperty.call(source, key)) {
      return source[key];
    }
  }

  return "";
}

function readRawString(source: RawJsonObject, keys: string[]): string {
  return rawValueToString(readRawValue(source, keys));
}

function readRawDateString(source: RawJsonObject, keys: string[]): string {
  const rawValue: string = rawValueToString(readRawValue(source, keys)).trim();
  if (rawValue === "") {
    return "";
  }

  const parsedDate: Date | null = parseDateOnly(rawValue);
  return parsedDate ? dateToKey(parsedDate) : "";
}

function readRawNumber(source: RawJsonObject, keys: string[]): number {
  return rawValueToNumber(readRawValue(source, keys));
}

function readRawBoolean(source: RawJsonObject, keys: string[]): boolean {
  const rawValue: RawJsonValue = readRawValue(source, keys);

  if (typeof rawValue === "boolean") {
    return rawValue;
  }

  const asText: string = rawValueToString(rawValue).toUpperCase();
  return asText === "TRUE" || asText === "1" || asText === "YES" || asText === "DA";
}

function readRawNumberArray(source: RawJsonObject, keys: string[]): number[] {
  const rawValue: RawJsonValue = readRawValue(source, keys);
  if (!Array.isArray(rawValue)) {
    return [];
  }

  const result: number[] = [];
  for (let index = 0; index < rawValue.length; index++) {
    const parsedNumber: number = rawValueToNumber(rawValue[index]);
    if (parsedNumber > 0) {
      result.push(parsedNumber);
    }
  }

  return result;
}

function readRawStringArray(source: RawJsonObject, keys: string[]): string[] {
  const rawValue: RawJsonValue = readRawValue(source, keys);
  if (!Array.isArray(rawValue)) {
    return [];
  }

  const result: string[] = [];
  for (let index = 0; index < rawValue.length; index++) {
    const parsedText: string = rawValueToString(rawValue[index]).trim();
    if (parsedText !== "") {
      result.push(parsedText);
    }
  }

  return result;
}

function rawValueToString(value: RawJsonValue): string {
  if (typeof value === "string") {
    return value.trim();
  }

  if (typeof value === "number" || typeof value === "boolean") {
    return String(value);
  }

  if (Array.isArray(value)) {
    for (let index = 0; index < value.length; index++) {
      const nestedValue: string = rawValueToString(value[index]);
      if (nestedValue !== "") {
        return nestedValue;
      }
    }

    return "";
  }

  if (isRawJsonObject(value)) {
    const nestedKeys: string[] = ["Label", "Value", "LookupValue", "DisplayName", "Title", "title", "Name", "name", "Email"];
    for (let index = 0; index < nestedKeys.length; index++) {
      const nestedKey: string = nestedKeys[index];
      if (Object.prototype.hasOwnProperty.call(value, nestedKey)) {
        const nestedValue: string = rawValueToString(value[nestedKey]);
        if (nestedValue !== "") {
          return nestedValue;
        }
      }
    }
  }

  return "";
}

function rawValueToNumber(value: RawJsonValue): number {
  if (typeof value === "number") {
    return value;
  }

  const asText: string = rawValueToString(value).replace(",", ".");
  const parsedNumber: number = Number(asText);
  return Number.isFinite(parsedNumber) ? parsedNumber : 0;
}

function parseIntegerOrDefault(value: number, fallback: number): number {
  return Number.isInteger(value) && value > 0 ? value : fallback;
}

function parseAsOfDate(asOfDate: string, fallbackYear: number): Date {
  const parsedDate: Date | null = parseDateOnly(asOfDate);
  if (parsedDate) {
    return parsedDate;
  }

  return new Date(fallbackYear, 11, 31);
}

function normalizeLeaveType(value: string): string {
  const normalizedValue: string = normalize(value);

  if (normalizedValue === "CO") {
    return "CO";
  }

  if (normalizedValue === "CM") {
    return "CM";
  }

  if (normalizedValue === "FARA PLATA") {
    return "Fara plata";
  }

  return "";
}

function normalizeLeaveStatus(value: string): string {
  const normalizedValue: string = normalize(value);

  if (normalizedValue === "") {
    return "";
  }

  if (normalizedValue === "APROBAT" || normalizedValue === "APPROVED") {
    return "Aprobat";
  }

  if (normalizedValue === "NOU" || normalizedValue === "INREGISTRAT" || normalizedValue === "IN ASTEPTARE") {
    return "Nou";
  }

  if (normalizedValue === "RESPINS" || normalizedValue === "REFUZAT" || normalizedValue === "REJECTED") {
    return "Respins";
  }

  return value.trim();
}

function getErrorMessage(error: unknown): string {
  if (typeof error === "string") {
    return error;
  }

  if (error && typeof error === "object" && "message" in error) {
    const errorWithMessage: { message?: string } = error as { message?: string };
    if (errorWithMessage.message) {
      return errorWithMessage.message;
    }
  }

  return "eroare necunoscuta";
}

function generateFullYearTestLeaves(year: number, employees: TestEmployee[]): TestLeave[] {
  const leaves: TestLeave[] = [];
  const startDate: Date = new Date(year, 0, 1);
  const endDate: Date = new Date(year, 11, 31);
  let dayPointer: Date = new Date(startDate.getTime());
  let sequenceIndex = 0;

  while (dayPointer.getTime() <= endDate.getTime()) {
    const activeEmployees: TestEmployee[] = getActiveEmployeesOnDate(employees, dayPointer);

    if (activeEmployees.length > 0) {
      const employeeIndex: number = sequenceIndex % activeEmployees.length;
      const leaveType: string = getGeneratedLeaveType(sequenceIndex);
      const selectedEmployee: TestEmployee = activeEmployees[employeeIndex];
      const spanDays: number = getGeneratedLeaveSpan(sequenceIndex);
      const actualEndDate: Date = getMaxGeneratedLeaveEndDate(dayPointer, spanDays, selectedEmployee, endDate);

      leaves.push({
        Angajat: selectedEmployee.NumeComplet,
        DataInceput: dateToKey(dayPointer),
        DataSfarsit: dateToKey(actualEndDate),
        TipAbsenta: leaveType,
        StatusCerere: "Aprobat"
      });

      dayPointer = new Date(actualEndDate.getTime());
      sequenceIndex++;
    }

    dayPointer.setDate(dayPointer.getDate() + 1);
  }

  return leaves;
}

function getActiveEmployeesOnDate(employees: TestEmployee[], currentDate: Date): TestEmployee[] {
  const result: TestEmployee[] = [];

  for (let index = 0; index < employees.length; index++) {
    const employee: TestEmployee = employees[index];
    const hiringDate: Date | null = parseDateOnly(employee.DataAngajare);
    const leaveDate: Date | null = parseDateOnly(employee.DataPlecare);

    if (isInactiveOnDate(currentDate, hiringDate, leaveDate)) {
      continue;
    }

    result.push(employee);
  }

  return result;
}

function getGeneratedLeaveType(sequenceIndex: number): string {
  const remainder: number = sequenceIndex % 3;

  if (remainder === 0) {
    return "CO";
  }

  if (remainder === 1) {
    return "CM";
  }

  return "Fara plata";
}

function getGeneratedLeaveSpan(sequenceIndex: number): number {
  const remainder: number = sequenceIndex % 4;

  if (remainder === 0) {
    return 1;
  }

  if (remainder === 1) {
    return 2;
  }

  if (remainder === 2) {
    return 3;
  }

  return 5;
}

function getMaxGeneratedLeaveEndDate(
  startDate: Date,
  spanDays: number,
  employee: TestEmployee,
  yearEndDate: Date
): Date {
  const employeeLeaveDate: Date | null = parseDateOnly(employee.DataPlecare);
  let maxEndDate: Date = new Date(startDate.getTime());

  maxEndDate.setDate(maxEndDate.getDate() + spanDays - 1);

  if (employeeLeaveDate && maxEndDate.getTime() > employeeLeaveDate.getTime()) {
    maxEndDate = new Date(employeeLeaveDate.getTime());
  }

  if (maxEndDate.getTime() > yearEndDate.getTime()) {
    maxEndDate = new Date(yearEndDate.getTime());
  }

  return maxEndDate;
}

function applyLeaveValue(
  context: MonthContext,
  rowIndex: number,
  colIndex: number,
  employee: TestEmployee,
  leave: TestLeave
): void {
  const normalizedLeaveType: string = normalize(leave.TipAbsenta);

  if (normalizedLeaveType === "CO") {
    context.usedRange.getCell(rowIndex, colIndex).setValue("CO");
    return;
  }

  if (normalizedLeaveType === "CM") {
    context.usedRange.getCell(rowIndex, colIndex).setValue("CM");
    return;
  }

  if (normalizedLeaveType === "FARA PLATA") {
    context.usedRange.getCell(rowIndex, colIndex).setValue(0);
    return;
  }

  context.usedRange.getCell(rowIndex, colIndex).setValue(employee.NormaOreZi);
}

function findEmployeeInsertBeforeRowIndex(context: MonthContext): number {
  if (context.employeeRows.length > 0) {
    return context.employeeRows[context.employeeRows.length - 1] + 1;
  }

  return context.monthRow + 1;
}

function refreshCurrentMonthTotalFormulas(context: MonthContext, rowIndex: number): void {
  const absoluteStartColumn: number = context.usedRange.getColumnIndex();
  const absoluteStartRow: number = context.usedRange.getRowIndex();
  const excelRowNumber: number = absoluteStartRow + rowIndex + 1;
  const workedHoursColumnIndex: number = absoluteColumnToRelativeIndex(43, absoluteStartColumn);
  const workedDaysColumnIndex: number = absoluteColumnToRelativeIndex(48, absoluteStartColumn);
  const vacationDaysColumnIndex: number = absoluteColumnToRelativeIndex(49, absoluteStartColumn);
  const vacationHoursColumnIndex: number = absoluteColumnToRelativeIndex(50, absoluteStartColumn);
  const medicalLeaveDaysColumnIndex: number = absoluteColumnToRelativeIndex(51, absoluteStartColumn);
  const standardPontajRangeAddress: string = `F${excelRowNumber}:AP${excelRowNumber}`;

  if (workedHoursColumnIndex >= 0) {
    context.usedRange.getCell(rowIndex, workedHoursColumnIndex).setFormula(`=SUM(${standardPontajRangeAddress})`);
  }

  if (workedDaysColumnIndex >= 0) {
    context.usedRange.getCell(rowIndex, workedDaysColumnIndex).setFormula(`=COUNT(${standardPontajRangeAddress})`);
  }

  if (vacationDaysColumnIndex >= 0) {
    context.usedRange.getCell(rowIndex, vacationDaysColumnIndex).setFormula(`=COUNTIF(${standardPontajRangeAddress},"CO")`);
  }

  if (vacationHoursColumnIndex >= 0) {
    context.usedRange.getCell(rowIndex, vacationHoursColumnIndex).setFormula(`=AW${excelRowNumber}*8`);
  }

  if (medicalLeaveDaysColumnIndex >= 0) {
    context.usedRange.getCell(rowIndex, medicalLeaveDaysColumnIndex).setFormula(`=IF(COUNTIF(${standardPontajRangeAddress},"CM")=0,"",COUNTIF(${standardPontajRangeAddress},"CM"))`);
  }
}

function refreshMonthCarryForwardFormulas(
  context: MonthContext,
  employees: TestEmployee[],
  year: number,
  month: number,
  monthNames: string[]
): void {
  for (let index = 0; index < context.employeeRows.length; index++) {
    const rowIndex: number = context.employeeRows[index];
    const absoluteStartColumn: number = context.usedRange.getColumnIndex();
    const absoluteStartRow: number = context.usedRange.getRowIndex();
    const excelRowNumber: number = absoluteStartRow + rowIndex + 1;
    const vacationAvailableColumnIndex: number = absoluteColumnToRelativeIndex(4, absoluteStartColumn);
    const vacationRemainingColumnIndex: number = absoluteColumnToRelativeIndex(5, absoluteStartColumn);
    const employee: TestEmployee | null = findEmployeeByName(employees, context.texts[rowIndex][context.nameColumnIndex]);
    const previousEmployeeRow: number = findPreviousMonthEmployeeRow(context, rowIndex, monthNames);
    const employeeWasActiveInPreviousMonth: boolean = employee !== null && month > 1 ? isActiveInMonth(employee, year, month - 1) : false;

    if (vacationAvailableColumnIndex >= 0) {
      if (previousEmployeeRow !== -1 && employeeWasActiveInPreviousMonth) {
        const previousExcelRowNumber: number = absoluteStartRow + previousEmployeeRow + 1;
        context.usedRange.getCell(rowIndex, vacationAvailableColumnIndex).setFormula(`=E${previousExcelRowNumber}`);
      } else {
        const initialVacationDays: number = employee ? calculateProratedVacationDays(employee, year) : 0;
        context.usedRange.getCell(rowIndex, vacationAvailableColumnIndex).setValue(initialVacationDays);
      }
    }

    if (vacationRemainingColumnIndex >= 0) {
      context.usedRange.getCell(rowIndex, vacationRemainingColumnIndex).setFormula(`=D${excelRowNumber}-AW${excelRowNumber}`);
    }
  }
}

function findEmployeeByName(employees: TestEmployee[], employeeName: string): TestEmployee | null {
  const normalizedName: string = normalize(employeeName);

  for (let index = 0; index < employees.length; index++) {
    if (normalize(employees[index].NumeComplet) === normalizedName) {
      return employees[index];
    }
  }

  return null;
}

function calculateProratedVacationDays(employee: TestEmployee, year: number): number {
  const yearStart: Date = new Date(year, 0, 1);
  const yearEnd: Date = new Date(year, 11, 31);
  const hiringDate: Date | null = parseDateOnly(employee.DataAngajare);
  const effectiveStart: Date = hiringDate && hiringDate.getTime() > yearStart.getTime() ? hiringDate : yearStart;

  if (effectiveStart.getTime() > yearEnd.getTime()) {
    return 0;
  }

  const totalDaysInYear: number = daysInclusive(yearStart, yearEnd);
  const remainingDaysInYear: number = daysInclusive(effectiveStart, yearEnd);
  const proratedVacation: number = employee.ZileConcediuAn * remainingDaysInYear / totalDaysInYear;

  return roundToNearestWholeDay(proratedVacation);
}

function daysInclusive(startDate: Date, endDate: Date): number {
  const millisecondsPerDay: number = 24 * 60 * 60 * 1000;
  return Math.floor((endDate.getTime() - startDate.getTime()) / millisecondsPerDay) + 1;
}

function roundToNearestWholeDay(value: number): number {
  return Math.round(value);
}

function findPreviousMonthEmployeeRow(context: MonthContext, rowIndex: number, monthNames: string[]): number {
  const employeeName: string = normalize(context.texts[rowIndex][context.nameColumnIndex]);
  const previousMonthRow: number = findPreviousMonthRow(context.texts, context.monthRow, monthNames);

  if (employeeName === "" || previousMonthRow === -1) {
    return -1;
  }

  for (let candidateRowIndex = previousMonthRow + 1; candidateRowIndex < context.monthRow; candidateRowIndex++) {
    const candidateName: string = normalize(context.texts[candidateRowIndex][context.nameColumnIndex]);

    if (candidateName === employeeName) {
      return candidateRowIndex;
    }
  }

  return -1;
}

function findPreviousMonthRow(texts: string[][], currentMonthRow: number, monthNames: string[]): number {
  for (let rowIndex = currentMonthRow - 1; rowIndex >= 0; rowIndex--) {
    for (let colIndex = 0; colIndex < texts[rowIndex].length; colIndex++) {
      const value: string = normalize(texts[rowIndex][colIndex]);

      for (let monthIndex = 0; monthIndex < monthNames.length; monthIndex++) {
        if (value === monthNames[monthIndex]) {
          return rowIndex;
        }
      }
    }
  }

  return -1;
}

function columnNumberToName(columnNumber: number): string {
  let dividend: number = columnNumber;
  let columnName: string = "";

  while (dividend > 0) {
    const modulo: number = (dividend - 1) % 26;
    columnName = String.fromCharCode(65 + modulo) + columnName;
    dividend = Math.floor((dividend - modulo) / 26);
  }

  return columnName;
}

function getLegendColors(sheet: ExcelScript.Worksheet): LegendColors {
  const usedRange: ExcelScript.Range = sheet.getUsedRange();

  if (!usedRange) {
    return {
      workdayFillColor: "#FFFFFF",
      weekendFillColor: "#F2F2F2",
      holidayFillColor: "#F7EBDD",
      notEmployedFillColor: "#ADCBF8"
    };
  }

  const texts: string[][] = usedRange.getTexts();
  const legendRow: number = findLegendRow(texts);
  const legendColumn: number = findLegendColumn(texts, legendRow);

  if (legendRow !== -1 && legendColumn !== -1) {
    return {
      workdayFillColor: getLegendFillColorByIndex(usedRange, legendRow + 1, legendColumn, "#FFFFFF"),
      weekendFillColor: getLegendFillColorByIndex(usedRange, legendRow + 2, legendColumn, "#F2F2F2"),
      holidayFillColor: getLegendFillColorByIndex(usedRange, legendRow + 3, legendColumn, "#F7EBDD"),
      notEmployedFillColor: getLegendFillColorByIndex(usedRange, legendRow + 4, legendColumn, "#ADCBF8")
    };
  }

  return {
    workdayFillColor: getLegendFillColor(sheet, "D87", "#FFFFFF"),
    weekendFillColor: getLegendFillColor(sheet, "D88", "#F2F2F2"),
    holidayFillColor: getLegendFillColor(sheet, "D89", "#F7EBDD"),
    notEmployedFillColor: getLegendFillColor(sheet, "D90", "#ADCBF8")
  };
}

function findLegendColumn(texts: string[][], legendRow: number): number {
  if (legendRow === -1) {
    return -1;
  }

  for (let colIndex = 0; colIndex < texts[legendRow].length; colIndex++) {
    if (normalize(texts[legendRow][colIndex]) === "LEGENDA") {
      return colIndex;
    }
  }

  return -1;
}

function getLegendFillColorByIndex(usedRange: ExcelScript.Range, rowIndex: number, colIndex: number, fallbackColor: string): string {
  if (rowIndex < 0 || rowIndex >= usedRange.getRowCount() || colIndex < 0 || colIndex >= usedRange.getColumnCount()) {
    return fallbackColor;
  }

  const color: string = usedRange.getCell(rowIndex, colIndex).getFormat().getFill().getColor();

  if (color === "") {
    return fallbackColor;
  }

  return color;
}

function getLegendFillColor(sheet: ExcelScript.Worksheet, address: string, fallbackColor: string): string {
  const color: string = sheet.getRange(address).getFormat().getFill().getColor();

  if (color === "") {
    return fallbackColor;
  }

  return color;
}

function formatMonthBlock(context: MonthContext, januaryFormatTemplate: JanuaryFormatTemplate): void {
  const usedRangeStartColumnIndex: number = context.usedRange.getColumnIndex();
  const usedRangeLastColumnIndex: number = context.usedRange.getColumnCount() - 1;
  const desiredLastTableColumnIndex: number = absoluteColumnToRelativeIndex(51, usedRangeStartColumnIndex);
  const headerLastColumnIndex: number = getLastNonEmptyColumn(context.texts[context.monthRow]);
  const lastTableColumnIndex: number = Math.min(Math.max(headerLastColumnIndex, desiredLastTableColumnIndex), usedRangeLastColumnIndex);
  const separatorRowIndex: number = findSeparatorRowIndex(context);
  const firstEmployeeRow: number = context.employeeRows.length > 0 ? context.employeeRows[0] : -1;
  const lastEmployeeRow: number = context.employeeRows.length > 0 ? context.employeeRows[context.employeeRows.length - 1] : -1;
  const employeeRowCount: number = firstEmployeeRow !== -1 && lastEmployeeRow !== -1 ? lastEmployeeRow - firstEmployeeRow + 1 : 0;
  const tableColumnCount: number = lastTableColumnIndex + 1;
  const fixedColumnB: number = absoluteColumnToRelativeIndex(2, usedRangeStartColumnIndex);
  const fixedColumnE: number = absoluteColumnToRelativeIndex(5, usedRangeStartColumnIndex);
  const fixedColumnF: number = absoluteColumnToRelativeIndex(6, usedRangeStartColumnIndex);
  const fixedColumnAP: number = absoluteColumnToRelativeIndex(42, usedRangeStartColumnIndex);
  const fixedColumnAQ: number = absoluteColumnToRelativeIndex(43, usedRangeStartColumnIndex);
  const fixedColumnAY: number = absoluteColumnToRelativeIndex(51, usedRangeStartColumnIndex);
  const fixedColumnAZ: number = absoluteColumnToRelativeIndex(52, usedRangeStartColumnIndex);
  const innerBorderStyle: ExcelScript.BorderLineStyle = ExcelScript.BorderLineStyle.dot;
  const sectionBorderWeight: ExcelScript.BorderWeight = ExcelScript.BorderWeight.medium;
  const separatorBorderWeight: ExcelScript.BorderWeight = ExcelScript.BorderWeight.medium;
  const legendRow: number = findLegendRow(context.texts);

  context.usedRange.getCell(context.monthRow, 0).getResizedRange(0, lastTableColumnIndex).getFormat().setRowHeight(januaryFormatTemplate.monthRowHeight);

  if (employeeRowCount > 0 && (legendRow === -1 || firstEmployeeRow < legendRow)) {
    context.usedRange.getCell(firstEmployeeRow, 0).getResizedRange(employeeRowCount - 1, lastTableColumnIndex).getFormat().setRowHeight(januaryFormatTemplate.employeeRowHeight);
    context.usedRange.getCell(firstEmployeeRow, 0).getResizedRange(employeeRowCount - 1, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeLeft).setStyle(innerBorderStyle);
    context.usedRange.getCell(firstEmployeeRow, 0).getResizedRange(employeeRowCount - 1, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeLeft).setWeight(ExcelScript.BorderWeight.thin);
    context.usedRange.getCell(firstEmployeeRow, 0).getResizedRange(employeeRowCount - 1, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeRight).setStyle(innerBorderStyle);
    context.usedRange.getCell(firstEmployeeRow, 0).getResizedRange(employeeRowCount - 1, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeRight).setWeight(ExcelScript.BorderWeight.thin);
    context.usedRange.getCell(firstEmployeeRow, 0).getResizedRange(employeeRowCount - 1, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeTop).setStyle(innerBorderStyle);
    context.usedRange.getCell(firstEmployeeRow, 0).getResizedRange(employeeRowCount - 1, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeTop).setWeight(ExcelScript.BorderWeight.thin);
    context.usedRange.getCell(firstEmployeeRow, 0).getResizedRange(employeeRowCount - 1, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeBottom).setStyle(innerBorderStyle);
    context.usedRange.getCell(firstEmployeeRow, 0).getResizedRange(employeeRowCount - 1, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeBottom).setWeight(ExcelScript.BorderWeight.thin);
    context.usedRange.getCell(firstEmployeeRow, 0).getResizedRange(employeeRowCount - 1, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.insideHorizontal).setStyle(innerBorderStyle);
    context.usedRange.getCell(firstEmployeeRow, 0).getResizedRange(employeeRowCount - 1, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.insideHorizontal).setWeight(ExcelScript.BorderWeight.thin);
    context.usedRange.getCell(firstEmployeeRow, 0).getResizedRange(employeeRowCount - 1, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.insideVertical).setStyle(innerBorderStyle);
    context.usedRange.getCell(firstEmployeeRow, 0).getResizedRange(employeeRowCount - 1, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.insideVertical).setWeight(ExcelScript.BorderWeight.thin);

    if (context.dayColumns.length > 0) {
      const firstDayColumnIndex: number = context.dayColumns[0].colIndex;
      const lastDayColumnIndex: number = context.dayColumns[context.dayColumns.length - 1].colIndex;
      context.usedRange.getCell(firstEmployeeRow, firstDayColumnIndex).getResizedRange(employeeRowCount - 1, lastDayColumnIndex - firstDayColumnIndex).getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
      context.usedRange.getCell(firstEmployeeRow, firstDayColumnIndex).getResizedRange(employeeRowCount - 1, lastDayColumnIndex - firstDayColumnIndex).getFormat().setVerticalAlignment(ExcelScript.VerticalAlignment.center);
      context.usedRange.getCell(firstEmployeeRow, firstDayColumnIndex).getResizedRange(employeeRowCount - 1, lastDayColumnIndex - firstDayColumnIndex).getFormat().getFont().setBold(false);
    }

    applyVerticalSectionBorder(context, firstEmployeeRow, employeeRowCount, fixedColumnB, ExcelScript.BorderIndex.edgeLeft, sectionBorderWeight);
    applyVerticalSectionBorder(context, firstEmployeeRow, employeeRowCount, fixedColumnE, ExcelScript.BorderIndex.edgeRight, sectionBorderWeight);
    applyVerticalSectionBorder(context, firstEmployeeRow, employeeRowCount, fixedColumnF, ExcelScript.BorderIndex.edgeLeft, sectionBorderWeight);
    applyVerticalSectionBorder(context, firstEmployeeRow, employeeRowCount, fixedColumnAP, ExcelScript.BorderIndex.edgeRight, sectionBorderWeight);
    applyVerticalSectionBorder(context, firstEmployeeRow, employeeRowCount, fixedColumnAQ, ExcelScript.BorderIndex.edgeLeft, sectionBorderWeight);
    applyVerticalSectionBorder(context, firstEmployeeRow, employeeRowCount, fixedColumnAY, ExcelScript.BorderIndex.edgeRight, sectionBorderWeight);
    applyVerticalSectionBorder(context, firstEmployeeRow, employeeRowCount, fixedColumnAZ, ExcelScript.BorderIndex.edgeLeft, sectionBorderWeight);
  }

  if (separatorRowIndex !== -1 && (legendRow === -1 || separatorRowIndex < legendRow)) {
    context.usedRange.getCell(separatorRowIndex, 0).getResizedRange(0, lastTableColumnIndex).getFormat().setRowHeight(januaryFormatTemplate.separatorRowHeight);
    context.usedRange.getCell(separatorRowIndex, 0).getResizedRange(0, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeTop).setStyle(ExcelScript.BorderLineStyle.continuous);
    context.usedRange.getCell(separatorRowIndex, 0).getResizedRange(0, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeTop).setWeight(separatorBorderWeight);
    context.usedRange.getCell(separatorRowIndex, 0).getResizedRange(0, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeBottom).setStyle(ExcelScript.BorderLineStyle.continuous);
    context.usedRange.getCell(separatorRowIndex, 0).getResizedRange(0, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeBottom).setWeight(separatorBorderWeight);
  } else if (lastEmployeeRow !== -1 && (legendRow === -1 || lastEmployeeRow < legendRow)) {
    context.usedRange.getCell(lastEmployeeRow, 0).getResizedRange(0, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeBottom).setStyle(ExcelScript.BorderLineStyle.continuous);
    context.usedRange.getCell(lastEmployeeRow, 0).getResizedRange(0, lastTableColumnIndex).getFormat().getRangeBorder(ExcelScript.BorderIndex.edgeBottom).setWeight(separatorBorderWeight);
  }

  if (legendRow !== -1 && context.monthRow >= legendRow) {
    return;
  }

  applyVerticalSectionBorder(context, context.monthRow, 1, fixedColumnB, ExcelScript.BorderIndex.edgeLeft, sectionBorderWeight);
  applyVerticalSectionBorder(context, context.monthRow, 1, fixedColumnE, ExcelScript.BorderIndex.edgeRight, sectionBorderWeight);
  applyVerticalSectionBorder(context, context.monthRow, 1, fixedColumnF, ExcelScript.BorderIndex.edgeLeft, sectionBorderWeight);
  applyVerticalSectionBorder(context, context.monthRow, 1, fixedColumnAP, ExcelScript.BorderIndex.edgeRight, sectionBorderWeight);
  applyVerticalSectionBorder(context, context.monthRow, 1, fixedColumnAQ, ExcelScript.BorderIndex.edgeLeft, sectionBorderWeight);
  applyVerticalSectionBorder(context, context.monthRow, 1, fixedColumnAY, ExcelScript.BorderIndex.edgeRight, sectionBorderWeight);
  applyVerticalSectionBorder(context, context.monthRow, 1, fixedColumnAZ, ExcelScript.BorderIndex.edgeLeft, sectionBorderWeight);
}

function applyVerticalSectionBorder(
  context: MonthContext,
  startRowIndex: number,
  rowCount: number,
  columnIndex: number,
  borderIndex: ExcelScript.BorderIndex,
  borderWeight: ExcelScript.BorderWeight
): void {
  if (rowCount <= 0) {
    return;
  }

  if (columnIndex < 0 || columnIndex >= context.usedRange.getColumnCount()) {
    return;
  }

  context.usedRange.getCell(startRowIndex, columnIndex).getResizedRange(rowCount - 1, 0).getFormat().getRangeBorder(borderIndex).setStyle(ExcelScript.BorderLineStyle.continuous);
  context.usedRange.getCell(startRowIndex, columnIndex).getResizedRange(rowCount - 1, 0).getFormat().getRangeBorder(borderIndex).setWeight(borderWeight);
}

function getJanuaryFormatTemplate(sheet: ExcelScript.Worksheet, monthNames: string[]): JanuaryFormatTemplate {
  const usedRange: ExcelScript.Range = sheet.getUsedRange();

  if (!usedRange) {
    throw new Error("Template-ul nu are UsedRange.");
  }

  const texts: string[][] = usedRange.getTexts();
  const januaryRow: number = findMonthRowByName(texts, "IANUARIE");

  if (januaryRow === -1) {
    throw new Error("Nu am gasit blocul IANUARIE in template.");
  }

  const firstEmployeeRow: number = januaryRow + 1;
  const separatorRow: number = januaryRow + 6;
  const safeSeparatorRow: number = separatorRow < texts.length ? separatorRow : firstEmployeeRow + 5;

  return {
    monthRowHeight: usedRange.getCell(januaryRow, 0).getEntireRow().getFormat().getRowHeight(),
    employeeRowHeight: usedRange.getCell(firstEmployeeRow, 0).getEntireRow().getFormat().getRowHeight(),
    separatorRowHeight: usedRange.getCell(safeSeparatorRow, 0).getEntireRow().getFormat().getRowHeight()
  };
}

function findMonthRowByName(texts: string[][], monthName: string): number {
  for (let rowIndex = 0; rowIndex < texts.length; rowIndex++) {
    for (let colIndex = 0; colIndex < texts[rowIndex].length; colIndex++) {
      if (normalize(texts[rowIndex][colIndex]) === normalize(monthName)) {
        return rowIndex;
      }
    }
  }

  return -1;
}


function findSeparatorRowIndex(context: MonthContext): number {
  for (let rowIndex = context.nextMonthRow - 1; rowIndex > context.monthRow; rowIndex--) {
    const sequenceValue: string = normalize(context.texts[rowIndex][context.sequenceColumnIndex]);
    const employeeName: string = normalize(context.texts[rowIndex][context.nameColumnIndex]);

    if (sequenceValue === "" && employeeName === "") {
      return rowIndex;
    }
  }

  return -1;
}

function getLastNonEmptyColumn(rowTexts: string[]): number {
  for (let colIndex = rowTexts.length - 1; colIndex >= 0; colIndex--) {
    if (normalize(rowTexts[colIndex]) !== "") {
      return colIndex;
    }
  }

  return rowTexts.length - 1;
}

function findLegendRow(texts: string[][]): number {
  for (let rowIndex = 0; rowIndex < texts.length; rowIndex++) {
    for (let colIndex = 0; colIndex < texts[rowIndex].length; colIndex++) {
      if (normalize(texts[rowIndex][colIndex]) === "LEGENDA") {
        return rowIndex;
      }
    }
  }

  return -1;
}

function absoluteColumnToRelativeIndex(absoluteOneBasedColumn: number, usedRangeZeroBasedStartColumn: number): number {
  return absoluteOneBasedColumn - usedRangeZeroBasedStartColumn - 1;
}

function containsNumber(values: number[], value: number): boolean {
  for (let index = 0; index < values.length; index++) {
    if (values[index] === value) {
      return true;
    }
  }

  return false;
}

function getMonthContext(sheet: ExcelScript.Worksheet, monthName: string, monthNames: string[]): MonthContext {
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

  if (sequenceColumnIndex === -1) {
    throw new Error("Nu am gasit coloana 'Nr crt' in antet.");
  }

  if (nameColumnIndex === -1) {
    throw new Error("Nu am gasit coloana 'Nume Prenume' in antet.");
  }

  const nextMonthOrEndRow: number = findNextMonthRow(texts, monthRow, monthNames);
  const legendRow: number = findLegendRow(texts);
  const nextMonthRow: number = legendRow !== -1 && legendRow > monthRow && legendRow < nextMonthOrEndRow ? legendRow : nextMonthOrEndRow;
  const employeeRows: number[] = getEmployeeRows(texts, monthRow, nextMonthRow, sequenceColumnIndex, nameColumnIndex);
  const dayColumns: { day: number; colIndex: number }[] = getDayColumns(texts[monthRow]);

  if (dayColumns.length === 0) {
    throw new Error(`Nu am gasit zilele pentru luna ${monthName}.`);
  }

  return {
    usedRange: usedRange,
    texts: texts,
    monthRow: monthRow,
    nextMonthRow: nextMonthRow,
    sequenceColumnIndex: sequenceColumnIndex,
    nameColumnIndex: nameColumnIndex,
    employeeRows: employeeRows,
    dayColumns: dayColumns
  };
}

function getActiveEmployeesForMonth(employees: TestEmployee[], year: number, month: number): TestEmployee[] {
  const activeEmployees: TestEmployee[] = [];

  for (let index = 0; index < employees.length; index++) {
    if (isActiveInMonth(employees[index], year, month)) {
      activeEmployees.push(employees[index]);
    }
  }

  activeEmployees.sort((left: TestEmployee, right: TestEmployee): number => {
    const leftName: string = normalize(left.NumeComplet);
    const rightName: string = normalize(right.NumeComplet);

    if (leftName < rightName) {
      return -1;
    }

    if (leftName > rightName) {
      return 1;
    }

    return 0;
  });

  return activeEmployees;
}

function isActiveInMonth(employee: TestEmployee, year: number, month: number): boolean {
  const monthStart: Date = new Date(year, month - 1, 1);
  const monthEnd: Date = new Date(year, month, 0);
  const hiringDate: Date | null = parseDateOnly(employee.DataAngajare);
  const leaveDate: Date | null = parseDateOnly(employee.DataPlecare);

  if (hiringDate && hiringDate.getTime() > monthEnd.getTime()) {
    return false;
  }

  if (leaveDate && leaveDate.getTime() < monthStart.getTime()) {
    return false;
  }

  return true;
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
