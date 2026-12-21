import path from 'node:path';
import { fileURLToPath } from 'node:url';
import express from 'express';
import multer from 'multer';
import { AppError } from './core/errors.js';
import {
  analyzeWorkbook,
  MAX_EXPORT_ROWS,
  MAX_UPLOAD_BYTES,
  resolveColumnPosition,
} from './core/workbook.js';
import { createFileAllocator } from './core/fileNames.js';
import { buildDocumentForItem, buildExportZip, prepareExport } from './core/batch.js';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const ZIP_MIME = 'application/zip';
const PUBLIC_DIR = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', 'public');

function trimField(value) {
  if (value === undefined || value === null) {
    return undefined;
  }

  const text = String(value).trim();
  return text === '' ? undefined : text;
}

export function decodeMultipartFileName(fileName) {
  const raw = String(fileName || '').replace(/\\/g, '/');

  if (!raw) {
    return '未命名.xlsx';
  }

  if ([...raw].some((character) => character.codePointAt(0) > 255)) {
    return path.posix.basename(raw) || '未命名.xlsx';
  }

  const decoded = Buffer.from(raw, 'latin1').toString('utf8');
  const selected = decoded.includes('\uFFFD') ? raw : decoded;
  return path.posix.basename(selected) || '未命名.xlsx';
}

function contentDisposition(fileName) {
  const fallback = fileName
    .normalize('NFKD')
    .replace(/[^\x20-\x7E]/g, '_')
    .replace(/["\\]/g, '_');
  const encoded = encodeURIComponent(fileName).replace(/['()*]/g, (character) =>
    `%${character.charCodeAt(0).toString(16).toUpperCase()}`,
  );
  return `attachment; filename="${fallback}"; filename*=UTF-8''${encoded}`;
}

function formatMegabytes(bytes) {
  const value = bytes / (1024 * 1024);
  return Number.isInteger(value) ? String(value) : value.toFixed(1);
}

export function createApp(options = {}) {
  const app = express();
  const maxUploadBytes = options.maxUploadBytes ?? MAX_UPLOAD_BYTES;
  const previewLimit = options.previewLimit ?? 6;
  const upload = multer({
    storage: multer.memoryStorage(),
    limits: {
      files: 1,
      fileSize: maxUploadBytes,
      fields: 12,
      fieldSize: 64 * 1024,
    },
  });

  app.disable('x-powered-by');
  app.use((request, response, next) => {
    response.setHeader('X-Content-Type-Options', 'nosniff');
    response.setHeader('X-Frame-Options', 'DENY');
    response.setHeader('Referrer-Policy', 'no-referrer');
    response.setHeader(
      'Content-Security-Policy',
      "default-src 'self'; img-src 'self' data:; style-src 'self' 'unsafe-inline'; script-src 'self'; connect-src 'self'; base-uri 'none'; form-action 'self'; frame-ancestors 'none'",
    );
    next();
  });

  app.use('/api', (request, response, next) => {
    response.setHeader('Cache-Control', 'no-store');
    next();
  });

  function uploadSingle(request, response, next) {
    upload.single('file')(request, response, (error) => {
      if (!error) {
        next();
        return;
      }

      if (error instanceof multer.MulterError) {
        if (error.code === 'LIMIT_FILE_SIZE') {
          next(
            new AppError(
              413,
              'FILE_TOO_LARGE',
              `文件超过 ${formatMegabytes(maxUploadBytes)} MB 上限，请拆分后再试。`,
            ),
          );
          return;
        }

        if (error.code === 'LIMIT_FILE_COUNT' || error.code === 'LIMIT_UNEXPECTED_FILE') {
          next(new AppError(400, 'TOO_MANY_FILES', '一次只能上传一个 Excel 文件。'));
          return;
        }

        next(new AppError(400, 'INVALID_UPLOAD', '上传内容无法解析，请重新选择文件。'));
        return;
      }

      next(error);
    });
  }

  app.get('/api/health', (request, response) => {
    response.json({ ok: true });
  });

  app.post('/api/parse', uploadSingle, async (request, response, next) => {
    try {
      if (!request.file) {
        throw new AppError(400, 'NO_FILE', '请选择一个 .xlsx 文件。');
      }

      const fileName = decodeMultipartFileName(request.file.originalname);
      const analysis = await analyzeWorkbook(request.file.buffer, fileName, {
        sheetName: trimField(request.body?.sheetName),
        headerRow: trimField(request.body?.headerRow),
      });

      let nameColumnPosition = resolveColumnPosition(analysis.columns, request.body?.nameColumn);
      if (nameColumnPosition < 0) {
        nameColumnPosition = 0;
      }

      const nameColumn = nameColumnPosition >= 0 ? analysis.columns[nameColumnPosition].index : null;
      const allocateFile = createFileAllocator();
      const previewRows = analysis.records.slice(0, previewLimit).map((record) => {
        const rawName = nameColumnPosition >= 0 ? record.values[nameColumnPosition] : '';
        const { fileName: documentFileName } = allocateFile(rawName, record.rowNumber);
        return {
          rowNumber: record.rowNumber,
          values: record.values,
          fileName: documentFileName,
        };
      });

      response.json({
        fileName: analysis.fileName,
        fileSize: request.file.size,
        sourceBaseName: analysis.sourceBaseName,
        sheets: analysis.sheets,
        selectedSheet: analysis.selectedSheet,
        headerRow: analysis.headerRow,
        columns: analysis.columns,
        nameColumn,
        totalRows: analysis.totalRows,
        blankRowsSkipped: analysis.blankRowsSkipped,
        tooManyRows: analysis.tooManyRows,
        maxRows: MAX_EXPORT_ROWS,
        previewRows,
      });
    } catch (error) {
      next(error);
    }
  });

  app.post('/api/generate', uploadSingle, async (request, response, next) => {
    try {
      if (!request.file) {
        throw new AppError(400, 'NO_FILE', '请选择一个 .xlsx 文件。');
      }

      const fileName = decodeMultipartFileName(request.file.originalname);
      const context = await prepareExport({
        buffer: request.file.buffer,
        fileName,
        sheetName: trimField(request.body?.sheetName),
        headerRow: trimField(request.body?.headerRow),
        nameColumn: trimField(request.body?.nameColumn),
        skipEmpty: trimField(request.body?.skipEmpty),
      });

      const previewValue = trimField(request.body?.previewRow);
      if (previewValue !== undefined) {
        const previewIndex = Number(previewValue);
        if (!Number.isInteger(previewIndex) || previewIndex < 0 || previewIndex >= context.items.length) {
          throw new AppError(400, 'INVALID_PREVIEW_ROW', '要下载的记录不存在，请刷新预览后重试。');
        }

        const item = context.items[previewIndex];
        const documentBuffer = await buildDocumentForItem(item, context);
        response.setHeader('Content-Type', DOCX_MIME);
        response.setHeader('Content-Disposition', contentDisposition(item.fileName));
        response.send(documentBuffer);
        return;
      }

      const zipBuffer = await buildExportZip(context.items, context);
      const zipName = `${context.analysis.sourceBaseName}-Word.zip`;
      response.setHeader('Content-Type', ZIP_MIME);
      response.setHeader('Content-Disposition', contentDisposition(zipName));
      response.send(zipBuffer);
    } catch (error) {
      next(error);
    }
  });

  app.use('/api', (request, response) => {
    response.status(404).json({
      error: {
        code: 'NOT_FOUND',
        message: '接口不存在。',
      },
    });
  });

  app.use(express.static(PUBLIC_DIR, { etag: true, maxAge: 0 }));

  app.use((error, request, response, next) => {
    if (response.headersSent) {
      next(error);
      return;
    }

    if (error instanceof AppError) {
      response.status(error.status).json({
        error: {
          code: error.code,
          message: error.message,
        },
      });
      return;
    }

    console.error('[splittosingle] 未处理错误：', error);
    response.status(500).json({
      error: {
        code: 'INTERNAL_ERROR',
        message: '处理时出了点问题，请稍后重试。',
      },
    });
  });

  return app;
}

