import ExcelJS from 'exceljs';
import { AppError } from './errors.js';
import { toCellText } from './cellText.js';
import { sourceBaseNameFromFile } from './fileNames.js';

export const MAX_UPLOAD_BYTES = 25 * 1024 * 1024;
export const MAX_EXPORT_ROWS = 3000;

function hasZipSignature(buffer) {
  return Buffer.isBuffer(buffer) && buffer.length >= 4 && buffer[0] === 0x50 && buffer[1] === 0x4b;
}

export function validateWorkbookFile(fileName, buffer) {
  const cleanedName = String(fileName || '未命名.xlsx').trim() || '未命名.xlsx';

  if (/\.xls$/i.test(cleanedName)) {
    throw new AppError(400, 'LEGACY_XLS', '暂不支持旧版 .xls 文件，请在 Excel 中另存为 .xlsx 后再试。');
  }

  if (!/\.xlsx$/i.test(cleanedName)) {
    throw new AppError(400, 'INVALID_FILE_TYPE', '只支持 .xlsx 格式的 Excel 文件。');
  }

  if (!Buffer.isBuffer(buffer) || buffer.length === 0) {
    throw new AppError(400, 'EMPTY_FILE', '没有收到文件内容，请重新选择 Excel 文件。');
  }

  if (!hasZipSignature(buffer)) {
    throw new AppError(422, 'INVALID_WORKBOOK', '无法读取这个 Excel 文件，请确认它是未加密、未损坏的 .xlsx 文件。');
  }
}

export async function loadWorkbook(buffer) {
  const workbook = new ExcelJS.Workbook();

  try {
    await workbook.xlsx.load(buffer);
  } catch {
    throw new AppError(422, 'INVALID_WORKBOOK', '无法读取这个 Excel 文件，请确认它是未加密、未损坏的 .xlsx 文件。');
  }

  if (!workbook.worksheets.length) {
    throw new AppError(422, 'NO_WORKSHEETS', '这个 Excel 文件里没有可读取的工作表。');
  }

  return workbook;
}

function sheetSummaries(workbook) {
  return workbook.worksheets.map((worksheet) => ({
    name: worksheet.name,
    rowCount: worksheet.actualRowCount || 0,
    isHidden: worksheet.state !== 'visible',
  }));
}

function defaultSheetName(workbook) {
  const visibleWithData = workbook.worksheets.find(
    (worksheet) => worksheet.state === 'visible' && worksheet.actualRowCount > 0,
  );
  const visible = workbook.worksheets.find((worksheet) => worksheet.state === 'visible');
  return (visibleWithData || visible || workbook.worksheets[0]).name;
}

function collectNonEmptyRows(worksheet) {
  const rows = new Map();

  worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    const cells = new Map();

    row.eachCell({ includeEmpty: false }, (cell, columnNumber) => {
      const text = toCellText(cell.value);
      if (text) {
        cells.set(columnNumber, text);
      }
    });

    if (cells.size > 0) {
      rows.set(rowNumber, cells);
    }
  });

  return rows;
}

function detectHeaderRow(rows) {
  if (rows.size === 0) {
    return 1;
  }

  const rowNumbers = [...rows.keys()].sort((left, right) => left - right);
  const firstRow = rowNumbers[0];
  const firstCells = rows.get(firstRow);

  if (firstCells.size === 1 && rowNumbers.length > 1) {
    const secondRow = rowNumbers[1];
    if (rows.get(secondRow).size >= 2) {
      return secondRow;
    }
  }

  return firstRow;
}

function parseHeaderRowOption(rawValue, maximumRow) {
  if (rawValue === undefined || rawValue === null || rawValue === '') {
    return null;
  }

  const value = Number(rawValue);
  if (!Number.isInteger(value) || value < 1) {
    throw new AppError(400, 'INVALID_HEADER_ROW', '表头行需要是大于等于 1 的整数。');
  }

  if (value > maximumRow) {
    throw new AppError(400, 'INVALID_HEADER_ROW', `表头行不能超过当前工作表的有效范围（第 ${maximumRow} 行）。`);
  }

  return value;
}

function readSheet(worksheet, sheetName, rows, requestedHeaderRow) {
  const lastNonEmptyRow = rows.size ? Math.max(...rows.keys()) : worksheet.rowCount;
  const maximumRow = Math.max(worksheet.rowCount, lastNonEmptyRow, 1);
  const headerRow = parseHeaderRowOption(requestedHeaderRow, maximumRow) ?? detectHeaderRow(rows);
  const headerCells = rows.get(headerRow) || new Map();
  const dataRowNumbers = [...rows.keys()].filter((rowNumber) => rowNumber > headerRow).sort((a, b) => a - b);

  const usedColumns = new Set(headerCells.keys());
  for (const rowNumber of dataRowNumbers) {
    for (const columnNumber of rows.get(rowNumber).keys()) {
      usedColumns.add(columnNumber);
    }
  }

  const columnNumbers = [...usedColumns].sort((left, right) => left - right);
  const columns = columnNumbers.map((columnNumber, position) => {
    const header = headerCells.get(columnNumber) || '';
    return {
      index: columnNumber,
      key: `col_${columnNumber}`,
      label: header || `第 ${columnNumber} 列`,
      header,
      position,
    };
  });

  const records = [];
  for (const rowNumber of dataRowNumbers) {
    const cells = rows.get(rowNumber);
    const values = columns.map((column) => cells.get(column.index) || '');
    if (values.some((value) => value.trim() !== '')) {
      records.push({ rowNumber, values });
    }
  }

  const lastDataRow = dataRowNumbers.length ? dataRowNumbers[dataRowNumbers.length - 1] : headerRow;
  const blankRowsSkipped = Math.max(0, lastDataRow - headerRow - records.length);

  return {
    sheetName,
    headerRow,
    columns,
    records,
    blankRowsSkipped,
    totalSheetRows: worksheet.rowCount,
    maximumRow,
  };
}

export async function analyzeWorkbook(buffer, fileName, options = {}) {
  validateWorkbookFile(fileName, buffer);
  const workbook = await loadWorkbook(buffer);
  const sheets = sheetSummaries(workbook);
  const sheetName = options.sheetName || defaultSheetName(workbook);
  const worksheet = workbook.getWorksheet(sheetName);

  if (!worksheet) {
    throw new AppError(400, 'SHEET_NOT_FOUND', `找不到名为「${sheetName}」的工作表。`);
  }

  const rows = collectNonEmptyRows(worksheet);
  const sheet = readSheet(worksheet, sheetName, rows, options.headerRow);

  return {
    fileName,
    sourceBaseName: sourceBaseNameFromFile(fileName),
    sheets,
    selectedSheet: sheet.sheetName,
    headerRow: sheet.headerRow,
    columns: sheet.columns.map(({ index, key, label, header }) => ({ index, key, label, header })),
    records: sheet.records,
    blankRowsSkipped: sheet.blankRowsSkipped,
    totalRows: sheet.records.length,
    tooManyRows: sheet.records.length > MAX_EXPORT_ROWS,
    maxRows: MAX_EXPORT_ROWS,
  };
}

export function resolveColumnPosition(columns, requestedColumn) {
  if (columns.length === 0) {
    return -1;
  }

  if (requestedColumn === undefined || requestedColumn === null || requestedColumn === '') {
    return 0;
  }

  const columnNumber = Number(requestedColumn);
  const position = columns.findIndex((column) => column.index === columnNumber);
  return position >= 0 ? position : -1;
}

