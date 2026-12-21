import JSZip from 'jszip';
import { AppError } from './errors.js';
import { analyzeWorkbook, MAX_EXPORT_ROWS, resolveColumnPosition } from './workbook.js';
import { createFileAllocator } from './fileNames.js';
import { buildRecordDocx } from './docx.js';

function parseBoolean(value, defaultValue = true) {
  if (value === undefined || value === null || value === '') {
    return defaultValue;
  }

  if (typeof value === 'boolean') {
    return value;
  }

  return !['false', '0', 'off', 'no'].includes(String(value).trim().toLowerCase());
}

export function createExportPlan(analysis, { nameColumn, skipEmpty } = {}) {
  if (analysis.records.length === 0) {
    throw new AppError(422, 'NO_DATA_ROWS', `工作表「${analysis.selectedSheet}」在表头行下方没有可用数据。`);
  }

  if (analysis.records.length > MAX_EXPORT_ROWS) {
    throw new AppError(
      422,
      'TOO_MANY_ROWS',
      `当前工作表有 ${analysis.records.length} 条记录，单次最多支持 ${MAX_EXPORT_ROWS} 条，请拆分工作表后再试。`,
    );
  }

  const nameColumnPosition = resolveColumnPosition(analysis.columns, nameColumn);
  if (nameColumnPosition < 0) {
    throw new AppError(400, 'INVALID_NAME_COLUMN', '请选择一列有效的文件名来源。');
  }

  const skipEmptyFields = parseBoolean(skipEmpty, true);
  const allocateFileName = createFileAllocator();

  const items = analysis.records.map((record) => {
    const rawName = record.values[nameColumnPosition] || '';
    const { baseName, fileName: documentFileName } = allocateFileName(rawName, record.rowNumber);

    return {
      rowNumber: record.rowNumber,
      baseName,
      fileName: documentFileName,
      record,
    };
  });

  return {
    analysis,
    nameColumnPosition,
    skipEmptyFields,
    items,
  };
}

export async function prepareExport({
  buffer,
  fileName,
  sheetName,
  headerRow,
  nameColumn,
  skipEmpty,
}) {
  const analysis = await analyzeWorkbook(buffer, fileName, {
    sheetName,
    headerRow,
  });

  return createExportPlan(analysis, { nameColumn, skipEmpty });
}

export async function buildDocumentForItem(item, context) {
  return buildRecordDocx({
    record: item.record,
    columns: context.analysis.columns,
    nameColumnPosition: context.nameColumnPosition,
    skipEmpty: context.skipEmptyFields,
    sourceFileName: context.analysis.fileName,
    sheetName: context.analysis.selectedSheet,
  });
}

export async function buildExportZip(items, context) {
  const zip = new JSZip();

  for (const item of items) {
    const documentBuffer = await buildDocumentForItem(item, context);
    zip.file(item.fileName, documentBuffer);
  }

  return zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}

