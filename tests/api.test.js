import assert from 'node:assert/strict';
import test from 'node:test';
import JSZip from 'jszip';
import { createApp } from '../src/app.js';
import {
  allText,
  makeWorkbookBuffer,
  readDocxParts,
  startTestServer,
  workbookFormData,
} from './helpers.js';

async function createFixture() {
  return makeWorkbookBuffer([
    {
      name: '团队档案',
      rows: [
        ['姓名', '部门', '备注'],
        ['林知夏', '内容中心', ''],
        ['林知夏', '视频中心', '重名测试'],
        ['周予安', '品牌合作', '第三位'],
      ],
    },
    {
      name: '活动名单',
      rows: [
        ['2026 活动名单'],
        ['姓名', '活动', '备注'],
        ['苏禾', '年度共创会', '上午场'],
        ['顾云舟', '年度共创会', ''],
      ],
    },
  ]);
}

async function withServer(app, run) {
  const server = await startTestServer(app);
  try {
    await run(server.baseUrl);
  } finally {
    await server.close();
  }
}

async function jsonBody(response) {
  return response.json();
}

test('健康检查与未知 API 返回正确响应和安全响应头', async () => {
  await withServer(createApp(), async (baseUrl) => {
    const health = await fetch(`${baseUrl}/api/health`);
    assert.equal(health.status, 200);
    assert.deepEqual(await jsonBody(health), { ok: true });
    assert.equal(health.headers.get('cache-control'), 'no-store');
    assert.equal(health.headers.get('x-content-type-options'), 'nosniff');
    assert.equal(health.headers.get('x-frame-options'), 'DENY');
    assert.ok(health.headers.get('content-security-policy').includes("script-src 'self'"));

    const missing = await fetch(`${baseUrl}/api/unknown`);
    assert.equal(missing.status, 404);
    const payload = await jsonBody(missing);
    assert.equal(payload.error.code, 'NOT_FOUND');
  });
});

test('解析接口返回中文文件名、去重后的预览文件名，并支持指定工作表与表头行', async () => {
  const buffer = await createFixture();
  await withServer(createApp(), async (baseUrl) => {
    let response = await fetch(`${baseUrl}/api/parse`, {
      method: 'POST',
      body: workbookFormData(buffer, '客户名单.xlsx'),
    });
    assert.equal(response.status, 200);
    let payload = await jsonBody(response);
    assert.equal(payload.fileName, '客户名单.xlsx');
    assert.equal(payload.selectedSheet, '团队档案');
    assert.equal(payload.headerRow, 1);
    assert.equal(payload.nameColumn, 1);
    assert.equal(payload.totalRows, 3);
    assert.deepEqual(payload.previewRows.map((row) => row.fileName), [
      '林知夏.docx',
      '林知夏_2.docx',
      '周予安.docx',
    ]);
    assert.equal(payload.sheets.length, 2);
    assert.equal(payload.maxRows, 3000);

    response = await fetch(`${baseUrl}/api/parse`, {
      method: 'POST',
      body: workbookFormData(buffer, '客户名单.xlsx', {
        sheetName: '活动名单',
        headerRow: 2,
        nameColumn: 1,
      }),
    });
    assert.equal(response.status, 200);
    payload = await jsonBody(response);
    assert.equal(payload.selectedSheet, '活动名单');
    assert.equal(payload.headerRow, 2);
    assert.deepEqual(payload.columns.map((column) => column.label), ['姓名', '活动', '备注']);
    assert.equal(payload.totalRows, 2);
    assert.equal(payload.previewRows[0].fileName, '苏禾.docx');

    response = await fetch(`${baseUrl}/api/parse`, {
      method: 'POST',
      body: workbookFormData(buffer, '客户名单.xlsx', { nameColumn: 999 }),
    });
    assert.equal(response.status, 200);
    payload = await jsonBody(response);
    assert.equal(payload.nameColumn, 1);
  });
});

test('解析接口覆盖缺文件、旧格式、损坏内容、超限与无效工作表等失败路径', async () => {
  const buffer = await createFixture();
  await withServer(createApp(), async (baseUrl) => {
    let response = await fetch(`${baseUrl}/api/parse`, { method: 'POST', body: new FormData() });
    assert.equal(response.status, 400);
    assert.equal((await jsonBody(response)).error.code, 'NO_FILE');

    response = await fetch(`${baseUrl}/api/parse`, {
      method: 'POST',
      body: workbookFormData(Buffer.from('legacy'), '旧版.xls'),
    });
    assert.equal(response.status, 400);
    assert.equal((await jsonBody(response)).error.code, 'LEGACY_XLS');

    response = await fetch(`${baseUrl}/api/parse`, {
      method: 'POST',
      body: workbookFormData(Buffer.from('not zip'), '损坏.xlsx'),
    });
    assert.equal(response.status, 422);
    assert.equal((await jsonBody(response)).error.code, 'INVALID_WORKBOOK');

    response = await fetch(`${baseUrl}/api/parse`, {
      method: 'POST',
      body: workbookFormData(buffer, '客户名单.xlsx', { sheetName: '不存在' }),
    });
    assert.equal(response.status, 400);
    assert.equal((await jsonBody(response)).error.code, 'SHEET_NOT_FOUND');

    response = await fetch(`${baseUrl}/api/parse`, {
      method: 'POST',
      body: workbookFormData(buffer, '客户名单.xlsx', { headerRow: 0 }),
    });
    assert.equal(response.status, 400);
    assert.equal((await jsonBody(response)).error.code, 'INVALID_HEADER_ROW');
  });

  await withServer(createApp({ maxUploadBytes: 64 }), async (baseUrl) => {
    const response = await fetch(`${baseUrl}/api/parse`, {
      method: 'POST',
      body: workbookFormData(buffer, '客户名单.xlsx'),
    });
    assert.equal(response.status, 413);
    const payload = await jsonBody(response);
    assert.equal(payload.error.code, 'FILE_TOO_LARGE');
    assert.ok(payload.error.message.includes('上限'));
  });
});

test('生成接口返回包含全部 Word 的 ZIP，并正确处理中文下载名', async () => {
  const buffer = await createFixture();
  await withServer(createApp(), async (baseUrl) => {
    const response = await fetch(`${baseUrl}/api/generate`, {
      method: 'POST',
      body: workbookFormData(buffer, '客户名单.xlsx', {
        sheetName: '团队档案',
        headerRow: 1,
        nameColumn: 1,
        skipEmpty: true,
      }),
    });
    assert.equal(response.status, 200);
    assert.equal(response.headers.get('content-type'), 'application/zip');
    assert.ok(
      response.headers
        .get('content-disposition')
        .includes("filename*=UTF-8''%E5%AE%A2%E6%88%B7%E5%90%8D%E5%8D%95-Word.zip"),
    );
    const zip = await JSZip.loadAsync(Buffer.from(await response.arrayBuffer()));
    const entries = Object.keys(zip.files).filter((name) => !name.endsWith('/'));
    assert.deepEqual(entries, ['林知夏.docx', '林知夏_2.docx', '周予安.docx']);

    const firstDocument = await zip.file('林知夏.docx').async('nodebuffer');
    const { documentXml } = await readDocxParts(firstDocument);
    const text = allText(documentXml);
    assert.ok(text.includes('林知夏'));
    assert.ok(text.includes('内容中心'));
    assert.ok(!text.includes('备注'));
  });
});

test('单份下载与空白字段开关生效，且非法行号与命名列返回明确错误', async () => {
  const buffer = await createFixture();
  await withServer(createApp(), async (baseUrl) => {
    let response = await fetch(`${baseUrl}/api/generate`, {
      method: 'POST',
      body: workbookFormData(buffer, '客户名单.xlsx', {
        sheetName: '团队档案',
        headerRow: 1,
        nameColumn: 1,
        skipEmpty: false,
        previewRow: 0,
      }),
    });
    assert.equal(response.status, 200);
    assert.equal(
      response.headers.get('content-type'),
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    );
    assert.ok(response.headers.get('content-disposition').includes('%E6%9E%97%E7%9F%A5%E5%A4%8F.docx'));
    let documentBuffer = Buffer.from(await response.arrayBuffer());
    let parts = await readDocxParts(documentBuffer);
    let paragraphs = [...parts.documentXml.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map(
      (match) => match[1],
    );
    assert.ok(paragraphs.includes('备注'));
    assert.ok(paragraphs.includes('—'));

    response = await fetch(`${baseUrl}/api/generate`, {
      method: 'POST',
      body: workbookFormData(buffer, '客户名单.xlsx', {
        sheetName: '团队档案',
        headerRow: 1,
        nameColumn: 1,
        skipEmpty: true,
        previewRow: 1,
      }),
    });
    assert.equal(response.status, 200);
    documentBuffer = Buffer.from(await response.arrayBuffer());
    assert.ok(response.headers.get('content-disposition').includes('_2.docx'));
    parts = await readDocxParts(documentBuffer);
    assert.ok(allText(parts.documentXml).includes('重名测试'));

    response = await fetch(`${baseUrl}/api/generate`, {
      method: 'POST',
      body: workbookFormData(buffer, '客户名单.xlsx', { previewRow: 99 }),
    });
    assert.equal(response.status, 400);
    assert.equal((await jsonBody(response)).error.code, 'INVALID_PREVIEW_ROW');

    response = await fetch(`${baseUrl}/api/generate`, {
      method: 'POST',
      body: workbookFormData(buffer, '客户名单.xlsx', { nameColumn: 99 }),
    });
    assert.equal(response.status, 400);
    assert.equal((await jsonBody(response)).error.code, 'INVALID_NAME_COLUMN');
  });
});

test('静态页面可从服务根路径获取，且不存在路径不会误走 API', async () => {
  await withServer(createApp(), async (baseUrl) => {
    const page = await fetch(`${baseUrl}/`);
    assert.equal(page.status, 200);
    assert.ok(page.headers.get('content-type').includes('text/html'));
    const html = await page.text();
    assert.ok(html.includes('拆成单'));
    assert.ok(html.includes('id="dropzone"'));

    const script = await fetch(`${baseUrl}/app.js`);
    assert.equal(script.status, 200);
    assert.ok(script.headers.get('content-type').includes('javascript'));

    const api404 = await fetch(`${baseUrl}/api/nope`);
    assert.equal(api404.status, 404);
    assert.ok(api404.headers.get('content-type').includes('application/json'));
  });
});

