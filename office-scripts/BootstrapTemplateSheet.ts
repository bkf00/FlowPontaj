type TemplateCreateResult = {
  sourceSheetName: string;
  templateSheetName: string;
  replacedExistingTemplate: boolean;
  monthsPrepared: number;
  usedRangeAddress: string;
};

type TemplateConfig = {
  monthNames: string[];
  usedStartColumn: number;
  usedColumnCount: number;
  monthNameColumn: number;
  januaryMonthRow: number;
  januaryEmployeeRow: number;
  januarySeparatorRow: number;
  monthRowHeight: number;
  employeeRowHeight: number;
  separatorRowHeight: number;
  dayBandColumns: number[];
  weekendColumns: number[];
  weekendFillColor: string;
};

type MonthBlock = {
  monthName: string;
  monthRow: number;
  nextBoundaryRow: number;
};

function main(workbook: ExcelScript.Workbook): TemplateCreateResult {
  const preferredSourceSheetName: string = "2026";
  const templateSheetName: string = "TEMPLATE_PONTAJ";
  const emptyRowsPerMonth: number = 5;
  const confirmReplaceExistingTemplate: boolean = true;
  const sourceSheet: ExcelScript.Worksheet = getSourceSheet(workbook, preferredSourceSheetName);
  const existingTemplateSheet: ExcelScript.Worksheet = workbook.getWorksheet(templateSheetName);
  let replacedExistingTemplate = false;

  if (existingTemplateSheet) {
    if (!confirmReplaceExistingTemplate) {
      throw new Error(`Template-ul ${templateSheetName} exista deja. Seteaza confirmReplaceExistingTemplate = true pentru inlocuire.`);
    }

    existingTemplateSheet.delete();
    replacedExistingTemplate = true;
  }

  const templateSheet: ExcelScript.Worksheet = sourceSheet.copy(
    ExcelScript.WorksheetPositionType.after,
    sourceSheet
  );

  templateSheet.setName(templateSheetName);
  templateSheet.setVisibility(ExcelScript.SheetVisibility.visible);
  templateSheet.setTabColor("#C6E0B4");

  const config: TemplateConfig = buildTemplateConfig(sourceSheet);
  const monthsPrepared: number = prepareTemplateSheet(templateSheet, sourceSheet, config, emptyRowsPerMonth);
  const templateUsedRange: ExcelScript.Range = templateSheet.getUsedRange();

  if (!templateUsedRange) {
    throw new Error("Nu am putut citi UsedRange pentru TEMPLATE_PONTAJ.");
  }

  console.log("=== Pontaj SharePoint bootstrap template sheet start ===");
  console.log(`Sursa template: ${sourceSheet.getName()}`);
  console.log(`Sheet template creat: ${templateSheetName}`);
  console.log(`Template existent inlocuit: ${replacedExistingTemplate}`);
  console.log(`Luni pregatite: ${monthsPrepared}`);
  console.log(`UsedRange template: ${templateUsedRange.getAddress()}`);
  console.log("Template-ul foloseste blocul existent din IANUARIE si lasa 5 randuri goale pentru fiecare luna.");
  console.log("=== Pontaj SharePoint bootstrap template sheet end ===");

  return {
    sourceSheetName: sourceSheet.getName(),
    templateSheetName: templateSheetName,
    replacedExistingTemplate: replacedExistingTemplate,
    monthsPrepared: monthsPrepared,
    usedRangeAddress: templateUsedRange.getAddress()
  };
}

function getSourceSheet(workbook: ExcelScript.Workbook, preferredSourceSheetName: string): ExcelScript.Worksheet {
  const preferredSheet: ExcelScript.Worksheet = workbook.getWorksheet(preferredSourceSheetName);

  if (preferredSheet) {
    return preferredSheet;
  }

  const worksheets: ExcelScript.Worksheet[] = workbook.getWorksheets();

  for (let index = 0; index < worksheets.length; index++) {
    if (/^\d{4}$/.test(worksheets[index].getName())) {
      return worksheets[index];
    }
  }

  throw new Error(`Nu am gasit sheet-ul ${preferredSourceSheetName} si niciun sheet cu nume de an.`);
}

function buildTemplateConfig(sourceSheet: ExcelScript.Worksheet): TemplateConfig {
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
  const usedRange: ExcelScript.Range = sourceSheet.getUsedRange();

  if (!usedRange) {
    throw new Error("Sheet-ul sursa nu are UsedRange.");
  }

  const usedTexts: string[][] = usedRange.getTexts();
  const usedStartColumn: number = usedRange.getColumnIndex();
  const usedColumnCount: number = usedRange.getColumnCount();
  const januaryMonthRow: number = findMonthRow(usedTexts, monthNames, "IANUARIE");
  const februaryMonthRow: number = findMonthRow(usedTexts, monthNames, "FEBRUARIE");
  const relativeMonthNameColumn: number = findTextColumnInRow(usedTexts[januaryMonthRow], "IANUARIE");
  const januarySeparatorRow: number = februaryMonthRow - 1;
  const headerRowTexts: string[] = usedTexts[4];
  const dayBandColumns: number[] = getDayBandColumns(headerRowTexts, usedStartColumn);
  const weekendColumns: number[] = getWeekendColumns(headerRowTexts, dayBandColumns, usedStartColumn);

  if (januaryMonthRow === -1 || februaryMonthRow === -1 || relativeMonthNameColumn === -1) {
    throw new Error("Nu am putut identifica corect blocul IANUARIE.");
  }

  return {
    monthNames: monthNames,
    usedStartColumn: usedStartColumn,
    usedColumnCount: usedColumnCount,
    monthNameColumn: usedStartColumn + relativeMonthNameColumn,
    januaryMonthRow: januaryMonthRow,
    januaryEmployeeRow: januaryMonthRow + 1,
    januarySeparatorRow: januarySeparatorRow,
    monthRowHeight: sourceSheet.getCell(januaryMonthRow, usedStartColumn).getEntireRow().getFormat().getRowHeight(),
    employeeRowHeight: sourceSheet.getCell(januaryMonthRow + 1, usedStartColumn).getEntireRow().getFormat().getRowHeight(),
    separatorRowHeight: sourceSheet.getCell(januarySeparatorRow, usedStartColumn).getEntireRow().getFormat().getRowHeight(),
    dayBandColumns: dayBandColumns,
    weekendColumns: weekendColumns,
    weekendFillColor: weekendColumns.length > 0
      ? sourceSheet.getCell(januaryMonthRow + 1, weekendColumns[0]).getFormat().getFill().getColor()
      : "#F2F2F2"
  };
}

function prepareTemplateSheet(
  templateSheet: ExcelScript.Worksheet,
  sourceSheet: ExcelScript.Worksheet,
  config: TemplateConfig,
  emptyRowsPerMonth: number
): number {
  let monthsPrepared = 0;

  for (let index = config.monthNames.length - 1; index >= 0; index--) {
    const monthName: string = config.monthNames[index];
    const isFinalMonth: boolean = monthName === "DECEMBRIE";
    const currentBlock: MonthBlock | null = getMonthBlock(templateSheet, config.monthNames, monthName);

    if (currentBlock === null) {
      continue;
    }

    const desiredRowsUntilNextBoundary: number = isFinalMonth ? emptyRowsPerMonth + 1 : emptyRowsPerMonth + 2;
    const currentRowsUntilNextBoundary: number = currentBlock.nextBoundaryRow - currentBlock.monthRow;

    if (currentRowsUntilNextBoundary > desiredRowsUntilNextBoundary) {
      const deleteStartRow: number = currentBlock.monthRow + desiredRowsUntilNextBoundary;
      const deleteCount: number = currentRowsUntilNextBoundary - desiredRowsUntilNextBoundary;
      templateSheet.getRangeByIndexes(deleteStartRow, config.usedStartColumn, deleteCount, config.usedColumnCount)
        .getEntireRow()
        .delete(ExcelScript.DeleteShiftDirection.up);
    } else if (currentRowsUntilNextBoundary < desiredRowsUntilNextBoundary) {
      const insertCount: number = desiredRowsUntilNextBoundary - currentRowsUntilNextBoundary;

      for (let insertIndex = 0; insertIndex < insertCount; insertIndex++) {
        templateSheet.getRangeByIndexes(currentBlock.nextBoundaryRow, config.usedStartColumn, 1, config.usedColumnCount)
          .getEntireRow()
          .insert(ExcelScript.InsertShiftDirection.down);
      }
    }

    const refreshedBlock: MonthBlock | null = getMonthBlock(templateSheet, config.monthNames, monthName);

    if (refreshedBlock === null) {
      continue;
    }

    applyJanuaryTemplateToMonth(templateSheet, sourceSheet, config, refreshedBlock, emptyRowsPerMonth, isFinalMonth);
    monthsPrepared++;
  }

  return monthsPrepared;
}

function getMonthBlock(sheet: ExcelScript.Worksheet, monthNames: string[], targetMonthName: string): MonthBlock | null {
  const usedRange: ExcelScript.Range = sheet.getUsedRange();

  if (!usedRange) {
    return null;
  }

  const texts: string[][] = usedRange.getTexts();
  const monthRow: number = findMonthRow(texts, monthNames, targetMonthName);

  if (monthRow === -1) {
    return null;
  }

  let nextBoundaryRow: number = findLegendRow(texts);

  if (nextBoundaryRow === -1) {
    nextBoundaryRow = texts.length;
  }

  for (let index = 0; index < monthNames.length; index++) {
    const candidateRow: number = findMonthRowAfter(texts, monthNames, monthNames[index], monthRow + 1);

    if (candidateRow !== -1 && candidateRow < nextBoundaryRow) {
      nextBoundaryRow = candidateRow;
    }
  }

  return {
    monthName: targetMonthName,
    monthRow: monthRow,
    nextBoundaryRow: nextBoundaryRow
  };
}

function applyJanuaryTemplateToMonth(
  templateSheet: ExcelScript.Worksheet,
  sourceSheet: ExcelScript.Worksheet,
  config: TemplateConfig,
  block: MonthBlock,
  emptyRowsPerMonth: number,
  isFinalMonth: boolean
): void {
  templateSheet.getRangeByIndexes(block.monthRow, config.usedStartColumn, 1, config.usedColumnCount)
    .copyFrom(
      sourceSheet.getRangeByIndexes(config.januaryMonthRow, config.usedStartColumn, 1, config.usedColumnCount),
      ExcelScript.RangeCopyType.formats,
      false,
      false
    );

  templateSheet.getRangeByIndexes(block.monthRow + 1, config.usedStartColumn, emptyRowsPerMonth, config.usedColumnCount)
    .copyFrom(
      sourceSheet.getRangeByIndexes(config.januaryEmployeeRow, config.usedStartColumn, 1, config.usedColumnCount),
      ExcelScript.RangeCopyType.formats,
      false,
      false
    );

  if (!isFinalMonth) {
    templateSheet.getRangeByIndexes(block.monthRow + 1 + emptyRowsPerMonth, config.usedStartColumn, 1, config.usedColumnCount)
      .copyFrom(
        sourceSheet.getRangeByIndexes(config.januarySeparatorRow, config.usedStartColumn, 1, config.usedColumnCount),
        ExcelScript.RangeCopyType.formats,
        false,
        false
      );
  }

  templateSheet.getRangeByIndexes(block.monthRow, config.usedStartColumn, 1, config.usedColumnCount)
    .clear(ExcelScript.ClearApplyTo.contents);
  templateSheet.getRangeByIndexes(block.monthRow + 1, config.usedStartColumn, emptyRowsPerMonth, config.usedColumnCount)
    .clear(ExcelScript.ClearApplyTo.contents);

  if (!isFinalMonth) {
    templateSheet.getRangeByIndexes(block.monthRow + 1 + emptyRowsPerMonth, config.usedStartColumn, 1, config.usedColumnCount)
      .clear(ExcelScript.ClearApplyTo.contents);
  }

  templateSheet.getRangeByIndexes(block.monthRow, config.usedStartColumn, 1, config.usedColumnCount)
    .getFormat()
    .setRowHeight(config.monthRowHeight);
  templateSheet.getRangeByIndexes(block.monthRow + 1, config.usedStartColumn, emptyRowsPerMonth, config.usedColumnCount)
    .getFormat()
    .setRowHeight(config.employeeRowHeight);

  if (!isFinalMonth) {
    templateSheet.getRangeByIndexes(block.monthRow + 1 + emptyRowsPerMonth, config.usedStartColumn, 1, config.usedColumnCount)
      .getFormat()
      .setRowHeight(config.separatorRowHeight);
  }

  templateSheet.getCell(block.monthRow, config.monthNameColumn).setValue(block.monthName);
  normalizeMonthHeaderDayFills(templateSheet, block.monthRow, config);
  normalizeEmployeeDayFills(templateSheet, block.monthRow + 1, emptyRowsPerMonth, config);
  normalizeMonthEnd(templateSheet, block, config, emptyRowsPerMonth, isFinalMonth);
}

function normalizeMonthHeaderDayFills(sheet: ExcelScript.Worksheet, monthRow: number, config: TemplateConfig): void {
  for (let index = 0; index < config.dayBandColumns.length; index++) {
    sheet.getCell(monthRow, config.dayBandColumns[index]).getFormat().getFill().clear();
  }

  for (let index = 0; index < config.weekendColumns.length; index++) {
    sheet.getCell(monthRow, config.weekendColumns[index]).getFormat().getFill().setColor(config.weekendFillColor);
  }
}

function normalizeEmployeeDayFills(
  sheet: ExcelScript.Worksheet,
  startRow: number,
  rowCount: number,
  config: TemplateConfig
): void {
  for (let rowOffset = 0; rowOffset < rowCount; rowOffset++) {
    const currentRow: number = startRow + rowOffset;

    for (let index = 0; index < config.dayBandColumns.length; index++) {
      sheet.getCell(currentRow, config.dayBandColumns[index]).getFormat().getFill().clear();
    }

    for (let index = 0; index < config.weekendColumns.length; index++) {
      sheet.getCell(currentRow, config.weekendColumns[index]).getFormat().getFill().setColor(config.weekendFillColor);
    }
  }
}

function normalizeMonthEnd(
  sheet: ExcelScript.Worksheet,
  block: MonthBlock,
  config: TemplateConfig,
  emptyRowsPerMonth: number,
  isFinalMonth: boolean
): void {
  if (!isFinalMonth) {
    const separatorRow: number = block.monthRow + 1 + emptyRowsPerMonth;

    sheet.getRangeByIndexes(separatorRow, config.usedStartColumn, 1, config.usedColumnCount)
      .getFormat()
      .getRangeBorder(ExcelScript.BorderIndex.edgeTop)
      .setStyle(ExcelScript.BorderLineStyle.continuous);
    sheet.getRangeByIndexes(separatorRow, config.usedStartColumn, 1, config.usedColumnCount)
      .getFormat()
      .getRangeBorder(ExcelScript.BorderIndex.edgeTop)
      .setWeight(ExcelScript.BorderWeight.medium);
    sheet.getRangeByIndexes(separatorRow, config.usedStartColumn, 1, config.usedColumnCount)
      .getFormat()
      .getRangeBorder(ExcelScript.BorderIndex.edgeBottom)
      .setStyle(ExcelScript.BorderLineStyle.continuous);
    sheet.getRangeByIndexes(separatorRow, config.usedStartColumn, 1, config.usedColumnCount)
      .getFormat()
      .getRangeBorder(ExcelScript.BorderIndex.edgeBottom)
      .setWeight(ExcelScript.BorderWeight.medium);

    return;
  }

  const lastEmployeeRow: number = block.nextBoundaryRow - 1;
  const rowAboveLastEmployee: number = lastEmployeeRow - 1;
  const legendRow: number = block.nextBoundaryRow;

  if (rowAboveLastEmployee > block.monthRow) {
    sheet.getRangeByIndexes(rowAboveLastEmployee, config.usedStartColumn, 1, config.usedColumnCount)
      .getFormat()
      .getRangeBorder(ExcelScript.BorderIndex.edgeBottom)
      .setStyle(ExcelScript.BorderLineStyle.none);
  }
  sheet.getRangeByIndexes(lastEmployeeRow, config.usedStartColumn, 1, config.usedColumnCount)
    .getFormat()
    .getRangeBorder(ExcelScript.BorderIndex.edgeTop)
    .setStyle(ExcelScript.BorderLineStyle.none);
  sheet.getRangeByIndexes(lastEmployeeRow, config.usedStartColumn, 1, config.usedColumnCount)
    .getFormat()
    .getRangeBorder(ExcelScript.BorderIndex.edgeBottom)
    .setStyle(ExcelScript.BorderLineStyle.none);

  if (legendRow >= 0) {
    sheet.getRangeByIndexes(legendRow, config.usedStartColumn, 1, config.usedColumnCount)
      .getFormat()
      .getRangeBorder(ExcelScript.BorderIndex.edgeTop)
      .setStyle(ExcelScript.BorderLineStyle.continuous);
    sheet.getRangeByIndexes(legendRow, config.usedStartColumn, 1, config.usedColumnCount)
      .getFormat()
      .getRangeBorder(ExcelScript.BorderIndex.edgeTop)
      .setWeight(ExcelScript.BorderWeight.medium);
  }
}

function findMonthRow(texts: string[][], monthNames: string[], targetMonthName: string): number {
  for (let rowIndex = 0; rowIndex < texts.length; rowIndex++) {
    for (let monthIndex = 0; monthIndex < monthNames.length; monthIndex++) {
      if (normalize(texts[rowIndex][0]) === targetMonthName) {
        return rowIndex;
      }

      if (findTextColumnInRow(texts[rowIndex], targetMonthName) !== -1) {
        return rowIndex;
      }
    }
  }

  return -1;
}

function findMonthRowAfter(texts: string[][], monthNames: string[], targetMonthName: string, startRow: number): number {
  for (let rowIndex = startRow; rowIndex < texts.length; rowIndex++) {
    if (findTextColumnInRow(texts[rowIndex], targetMonthName) !== -1) {
      return rowIndex;
    }
  }

  return -1;
}

function findLegendRow(texts: string[][]): number {
  for (let rowIndex = 0; rowIndex < texts.length; rowIndex++) {
    if (findTextColumnInRow(texts[rowIndex], "LEGENDA") !== -1) {
      return rowIndex;
    }
  }

  return -1;
}

function findTextColumnInRow(rowTexts: string[], expectedValue: string): number {
  for (let colIndex = 0; colIndex < rowTexts.length; colIndex++) {
    if (normalize(rowTexts[colIndex]) === expectedValue) {
      return colIndex;
    }
  }

  return -1;
}

function getDayBandColumns(headerRowTexts: string[], usedStartColumn: number): number[] {
  const result: number[] = [];
  let started = false;

  for (let colIndex = 0; colIndex < headerRowTexts.length; colIndex++) {
    const normalizedValue: string = normalize(headerRowTexts[colIndex]);

    if (normalizedValue === "S" || normalizedValue === "D" || normalizedValue === "L" || normalizedValue === "M" || normalizedValue === "J" || normalizedValue === "V") {
      started = true;
      result.push(usedStartColumn + colIndex);
    } else if (started) {
      break;
    }
  }

  return result;
}

function getWeekendColumns(headerRowTexts: string[], dayBandColumns: number[], usedStartColumn: number): number[] {
  const result: number[] = [];

  for (let index = 0; index < dayBandColumns.length; index++) {
    const relativeColumn: number = dayBandColumns[index] - usedStartColumn;
    const normalizedValue: string = normalize(headerRowTexts[relativeColumn]);

    if (normalizedValue === "S" || normalizedValue === "D") {
      result.push(dayBandColumns[index]);
    }
  }

  return result;
}

function normalize(value: string): string {
  return String(value || "").trim().toUpperCase();
}
