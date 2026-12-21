import assert from 'node:assert/strict';
import test from 'node:test';
import JSZip from 'jszip';
import { normalizeCellText, toDocumentTitle, toCellText } from '../src/core/cellText.js';
import {
  createFileAllocator,
  sanitizeFileBase,
  sourceBaseNameFromFile,
  truncateCodePoints,
} from '../src/core/fileNames.js';
import {
  analyzeWorkbook,
  loadWorkbook,
  MAX_EXPORT_ROWS,
  resolveColumnPosition,
  validateWorkbookFile,
} from '../src/core/workbook.js';
import {
  buildDocumentForItem,
  buildExportZip,
  createExportPlan,
  prepareExport,
} from '../src/core/batch.js';
import { buildRecordDocx } from '../src/core/docx.js';
import { AppError } from '../src/core/errors.js';
import {
  allText,
  makeWorkbookBuffer,
  paragraphTexts,
  readDocxParts,
} from './helpers.js';

function expectAppError(fn, code, status) {
  return assert.rejects(fn, (error) => {
    assert.ok(error instanceof AppError);
    assert.equal(error.code, code);
    if (status !== undefined) {
      assert.equal(error.status, status);
    }
    return true;
  });
}

test('单元格文本转换覆盖常见 Excel 值类型', () => {
  assert.equal(toCellText(null), '');
  assert.equal(toCellText(undefined), '');
  assert.equal(toCellText(42), '42');
  assert.equal(toCellText(-0), '0');
  assert.equal(toCellText(Number.NaN), '');
  assert.equal(toCellText(true), 'TRUE');
  assert.equal(toCellText(false), 'FALSE');
  assert.equal(toCellText(new Date(2026, 0, 5)), '2026-01-05');
  assert.equal(toCellText(new Date(2026, 0, 5, 9, 30)), '2026-01-05 09:30');
  assert.equal(toCellText(new Date(2026, 0, 5, 9, 30, 7)), '2026-01-05 09:30:07');
  assert.equal(toCellText(new Date('invalid')), '');
  assert.equal(toCellText({ richText: [{ text: '第一段' }, { text: '第二段' }] }), '第一段第二段');
  assert.equal(toCellText({ text: '官网', hyperlink: 'https://example.com' }), '官网');
  assert.equal(toCellText({ hyperlink: 'https://example.com' }), 'https://example.com');
  assert.equal(toCellText({ formula: 'A1*2', result: 42 }), '42');
  assert.equal(toCellText({ sharedFormula: 'A1*2', result: { error: '#DIV/0!' } }), '#DIV/0!');
  assert.equal(toCellText({ error: 'N/A' }), '#N/A');
  assert.equal(
    normalizeCellText('  第一行\r\n第二行\t带制表符\u0000\u00A0末尾  '),
    '第一行\n第二行  带制表符 末尾',
  );
});

test('文档标题会压缩换行、兜底空值并限制长度', () => {
  assert.equal(toDocumentTitle('', 5), '记录 5');
  assert.equal(toDocumentTitle('   \n ', 7), '记录 7');
  assert.equal(toDocumentTitle(' 林知夏 \n 主编 ', 2), '林知夏 主编');
  const longTitle = toDocumentTitle('长'.repeat(150), 2);
  assert.equal(Array.from(longTitle).length, 121);
  assert.ok(longTitle.endsWith('…'));
});

test('文件名清洗会处理非法字符、空格、扩展名与保留名', () => {
  assert.equal(sanitizeFileBase('A/B:C*D?"E<F>G|H', 2), 'A_B_C_D_E_F_G_H');
  assert.equal(sanitizeFileBase('报告.docx', 2), '报告');
  assert.equal(sanitizeFileBase('报告.DOCX', 2), '报告');
  assert.equal(sanitizeFileBase('  姓名 \n 备注  ', 2), '姓名 备注');
  assert.equal(sanitizeFileBase('', 9), '记录_9');
  assert.equal(sanitizeFileBase('   ', 9), '记录_9');
  assert.equal(sanitizeFileBase('CON', 2), '_CON');
  assert.equal(sanitizeFileBase('con.txt', 2), '_con.txt');
  assert.equal(sanitizeFileBase('LPT1', 2), '_LPT1');
  assert.equal(sanitizeFileBase('...隐藏', 2), '隐藏');
  assert.equal(sanitizeFileBase('结尾点... ', 2), '结尾点');
  assert.equal(sanitizeFileBase('C:\\资料\\名单', 2), 'C_资料_名单');
  assert.equal(sourceBaseNameFromFile('客户档案.xlsx'), '客户档案');
});

test('文件名分配器会按大小写不敏感方式去重并截断超长名称', () => {
  const allocate = createFileAllocator();
  assert.equal(allocate('林知夏', 2).fileName, '林知夏.docx');
  assert.equal(allocate('林知夏', 3).fileName, '林知夏_2.docx');
  assert.equal(allocate('林知夏', 4).fileName, '林知夏_3.docx');
  assert.equal(allocate('Report', 5).fileName, 'Report.docx');
  assert.equal(allocate('report', 6).fileName, 'report_2.docx');
  assert.equal(allocate('', 8).fileName, '记录_8.docx');

  const longName = '超长文件名'.repeat(30);
  const firstLong = allocate(longName, 10).fileName;
  const secondLong = allocate(longName, 11).fileName;
  assert.ok(firstLong.endsWith('.docx'));
  assert.ok(Array.from(firstLong.slice(0, -5)).length <= 72);
  assert.ok(secondLong.endsWith('_2.docx'));
  assert.ok(Array.from(secondLong.slice(0, -5)).length <= 72);
  assert.equal(truncateCodePoints('😀😀😀', 2), '😀😀');
});

test('工作簿校验拒绝旧版格式、其他格式、空文件与损坏内容', () => {
  assert.throws(() => validateWorkbookFile('名单.xls', Buffer.from('x')), (error) => error.code === 'LEGACY_XLS');
  assert.throws(() => validateWorkbookFile('名单.csv', Buffer.from('x')), (error) => error.code === 'INVALID_FILE_TYPE');
  assert.throws(() => validateWorkbookFile('名单.xlsx', Buffer.alloc(0)), (error) => error.code === 'EMPTY_FILE');
  assert.throws(() => validateWorkbookFile('名单.xlsx', Buffer.from('not a zip')), (error) => error.code === 'INVALID_WORKBOOK');
  assert.doesNotThrow(() => validateWorkbookFile('名单.xlsx', Buffer.from([0x50, 0x4b, 0x03, 0x04])));
});

test('工作簿解析支持标题行自动识别、多种值类型、空行跳过与空表头', async () => {
  const buffer = await makeWorkbookBuffer([
    {
      name: '客户数据',
      rows: [
        ['2026 客户名单'],
        ['姓名', '编号', '编号', '', '日期', '布尔', '公式', '富文本', '链接'],
        [
          '林知夏',
          '001',
          2,
          '备注',
          new Date(2026, 0, 5),
          true,
          { formula: 'C3*2', result: 42 },
          { richText: [{ text: '第一行\n第二行' }] },
          { text: '官网', hyperlink: 'https://example.com' },
        ],
        [],
        ['周予安', 'A/B', 3, '', null, false, { formula: '1+1', result: 2 }, '', ''],
        ['   ', '   ', '   ', '   ', '   ', '   ', '   ', '   ', '   '],
      ],
    },
    { name: '空工作表', rows: [] },
  ]);

  const analysis = await analyzeWorkbook(buffer, '客户名单.xlsx', {});
  assert.equal(analysis.fileName, '客户名单.xlsx');
  assert.equal(analysis.selectedSheet, '客户数据');
  assert.equal(analysis.headerRow, 2);
  assert.deepEqual(
    analysis.columns.map((column) => ({ index: column.index, label: column.label, key: column.key })),
    [
      { index: 1, label: '姓名', key: 'col_1' },
      { index: 2, label: '编号', key: 'col_2' },
      { index: 3, label: '编号', key: 'col_3' },
      { index: 4, label: '第 4 列', key: 'col_4' },
      { index: 5, label: '日期', key: 'col_5' },
      { index: 6, label: '布尔', key: 'col_6' },
      { index: 7, label: '公式', key: 'col_7' },
      { index: 8, label: '富文本', key: 'col_8' },
      { index: 9, label: '链接', key: 'col_9' },
    ],
  );
  assert.equal(analysis.totalRows, 2);
  assert.equal(analysis.blankRowsSkipped, 1);
  assert.equal(analysis.tooManyRows, false);
  assert.deepEqual(analysis.records[0], {
    rowNumber: 3,
    values: [
      '林知夏',
      '001',
      '2',
      '备注',
      '2026-01-05',
      'TRUE',
      '42',
      '第一行\n第二行',
      '官网',
    ],
  });
  assert.deepEqual(analysis.records[1], {
    rowNumber: 5,
    values: ['周予安', 'A/B', '3', '', '', 'FALSE', '2', '', ''],
  });

  const forcedHeader = await analyzeWorkbook(buffer, '客户名单.xlsx', {
    sheetName: '客户数据',
    headerRow: 1,
  });
  assert.equal(forcedHeader.headerRow, 1);
  assert.equal(forcedHeader.columns[0].label, '2026 客户名单');

  const emptyAnalysis = await analyzeWorkbook(buffer, '客户名单.xlsx', { sheetName: '空工作表' });
  assert.deepEqual(emptyAnalysis.columns, []);
  assert.deepEqual(emptyAnalysis.records, []);
  assert.equal(emptyAnalysis.totalRows, 0);
});

test('工作簿解析对无效工作表与表头行给出明确错误', async () => {
  const buffer = await makeWorkbookBuffer([
    { name: '数据', rows: [['姓名', '部门'], ['林知夏', '内容中心']] },
  ]);
  await expectAppError(
    () => analyzeWorkbook(buffer, '名单.xlsx', { sheetName: '不存在' }),
    'SHEET_NOT_FOUND',
    400,
  );
  await expectAppError(
    () => analyzeWorkbook(buffer, '名单.xlsx', { headerRow: 0 }),
    'INVALID_HEADER_ROW',
    400,
  );
  await expectAppError(
    () => analyzeWorkbook(buffer, '名单.xlsx', { headerRow: 1.5 }),
    'INVALID_HEADER_ROW',
    400,
  );
  await expectAppError(
    () => analyzeWorkbook(buffer, '名单.xlsx', { headerRow: 999 }),
    'INVALID_HEADER_ROW',
    400,
  );
  await expectAppError(
    () => analyzeWorkbook(Buffer.from('corrupt'), '名单.xlsx'),
    'INVALID_WORKBOOK',
    422,
  );
  await expectAppError(
    () => loadWorkbook(Buffer.from('PK-not-really-xlsx')),
    'INVALID_WORKBOOK',
    422,
  );
});

test('仅表头的工作表可以解析，但导出会提示没有数据行', async () => {
  const buffer = await makeWorkbookBuffer([
    { name: '名单', rows: [['姓名', '职务']] },
  ]);
  const analysis = await analyzeWorkbook(buffer, '名单.xlsx');
  assert.equal(analysis.totalRows, 0);
  assert.deepEqual(analysis.columns.map((column) => column.label), ['姓名', '职务']);
  assert.throws(() => createExportPlan(analysis, { nameColumn: 1 }), (error) => {
    assert.equal(error.code, 'NO_DATA_ROWS');
    assert.equal(error.status, 422);
    return true;
  });
});

test('导出计划校验命名列、行数上限并生成去重文件名', async () => {
  const buffer = await makeWorkbookBuffer([
    {
      name: '名单',
      rows: [
        ['姓名', '部门', '备注'],
        ['林知夏', '内容中心', ''],
        ['林知夏', '视频中心', '负责人'],
        ['', '设计中心', '待补姓名'],
        ['A/B', '技术部', '含非法字符'],
      ],
    },
  ]);
  const context = await prepareExport({
    buffer,
    fileName: '团队名单.xlsx',
    sheetName: '名单',
    headerRow: 1,
    nameColumn: 1,
    skipEmpty: 'true',
  });
  assert.equal(context.nameColumnPosition, 0);
  assert.equal(context.skipEmptyFields, true);
  assert.deepEqual(context.items.map((item) => item.fileName), [
    '林知夏.docx',
    '林知夏_2.docx',
    '记录_4.docx',
    'A_B.docx',
  ]);

  const keepEmptyContext = await prepareExport({
    buffer,
    fileName: '团队名单.xlsx',
    nameColumn: 2,
    skipEmpty: 'false',
  });
  assert.equal(keepEmptyContext.nameColumnPosition, 1);
  assert.equal(keepEmptyContext.skipEmptyFields, false);
  assert.equal(keepEmptyContext.items[0].fileName, '内容中心.docx');

  await expectAppError(
    () => prepareExport({ buffer, fileName: '团队名单.xlsx', nameColumn: 99 }),
    'INVALID_NAME_COLUMN',
    400,
  );
  assert.equal(resolveColumnPosition([{ index: 3 }], 3), 0);
  assert.equal(resolveColumnPosition([{ index: 3 }], 4), -1);
  assert.equal(resolveColumnPosition([], 1), -1);

  const tooManyAnalysis = {
    fileName: '超限.xlsx',
    selectedSheet: '名单',
    columns: [{ index: 1, label: '姓名', key: 'col_1' }],
    records: Array.from({ length: MAX_EXPORT_ROWS + 1 }, (_, index) => ({
      rowNumber: index + 2,
      values: [`记录${index + 1}`],
    })),
  };
  assert.throws(() => createExportPlan(tooManyAnalysis, { nameColumn: 1 }), (error) => {
    assert.equal(error.code, 'TOO_MANY_ROWS');
    assert.equal(error.status, 422);
    return true;
  });
  const boundaryAnalysis = {
    ...tooManyAnalysis,
    records: tooManyAnalysis.records.slice(0, MAX_EXPORT_ROWS),
  };
  const boundaryPlan = createExportPlan(boundaryAnalysis, { nameColumn: 1 });
  assert.equal(boundaryPlan.items.length, MAX_EXPORT_ROWS);
});

test('生成的 Word 包含标题、字段、转义文本、独立换行段落与可更新的页码', async () => {
  const columns = [
    { index: 1, label: '姓名', header: '姓名' },
    { index: 2, label: '简介', header: '简介' },
    { index: 3, label: '空字段', header: '空字段' },
  ];
  const record = {
    rowNumber: 2,
    values: ['林知夏 <主编> & "作者"', '第一行\n第二行 & <script>测试</script>', ''],
  };
  const documentBuffer = await buildRecordDocx({
    record,
    columns,
    nameColumnPosition: 0,
    skipEmpty: true,
    sourceFileName: '客户档案示例.xlsx',
    sheetName: '团队档案',
  });

  assert.ok(Buffer.isBuffer(documentBuffer));
  assert.ok(documentBuffer.length > 5000);
  const { archive, documentXml, footerXml, stylesXml } = await readDocxParts(documentBuffer);
  assert.ok(archive.file('[Content_Types].xml'));
  assert.ok(archive.file('word/styles.xml'));
  assert.ok(archive.file('docProps/core.xml'));

  const paragraphs = paragraphTexts(documentXml);
  assert.equal(paragraphs[0], '林知夏 <主编> & "作者"');
  assert.ok(paragraphs.some((text) => text.includes('来源：客户档案示例.xlsx')));
  assert.ok(paragraphs.some((text) => text.includes('团队档案')));
  assert.ok(paragraphs.includes('第一行'));
  assert.ok(paragraphs.includes('第二行 & <script>测试</script>'));
  assert.ok(!documentXml.includes('<script>'));
  assert.ok(documentXml.includes('&lt;主编&gt;'));
  assert.ok(documentXml.includes('&amp;'));
  assert.ok(!allText(documentXml).includes('空字段'));
  assert.ok(documentXml.includes('w:eastAsia="Microsoft YaHei"'));
  assert.ok(documentXml.includes('w:w="9412"'));

  assert.ok(footerXml.includes('w:instr="PAGE"'));
  assert.ok(footerXml.includes('>1</w:t>'));
  assert.ok(stylesXml.includes('w:styleId="FooterText"'));
  const coreXml = await archive.file('docProps/core.xml').async('string');
  assert.ok(coreXml.includes('林知夏 &lt;主编&gt; &amp; &quot;作者&quot;'));
  assert.ok(coreXml.includes('客户档案示例.xlsx'));
});

test('关闭跳过空白字段时保留字段名并显示破折号，空标题使用记录行号兜底', async () => {
  const columns = [
    { index: 1, label: '姓名', header: '姓名' },
    { index: 2, label: '备注', header: '备注' },
  ];
  const documentBuffer = await buildRecordDocx({
    record: { rowNumber: 8, values: ['', ''] },
    columns,
    nameColumnPosition: 0,
    skipEmpty: false,
    sourceFileName: '名单.xlsx',
    sheetName: '名单',
  });
  const { documentXml } = await readDocxParts(documentBuffer);
  const paragraphs = paragraphTexts(documentXml);
  assert.equal(paragraphs[0], '记录 8');
  assert.ok(paragraphs.includes('姓名'));
  assert.ok(paragraphs.includes('备注'));
  assert.ok(paragraphs.includes('—'));
});

test('批量导出打包为 ZIP，每个条目都是可独立打开的有效 Word', async () => {
  const buffer = await makeWorkbookBuffer([
    {
      name: '团队',
      rows: [
        ['姓名', '部门', '备注'],
        ['林知夏', '内容中心', ''],
        ['周予安', '视频中心', '外拍'],
        ['A/B', '技术部', '换行\n第二行'],
      ],
    },
  ]);
  const context = await prepareExport({
    buffer,
    fileName: '团队名单.xlsx',
    nameColumn: 1,
    skipEmpty: true,
  });
  const zipBuffer = await buildExportZip(context.items, context);
  assert.ok(Buffer.isBuffer(zipBuffer));
  const zip = await JSZip.loadAsync(zipBuffer);
  const entries = Object.keys(zip.files).filter((name) => !name.endsWith('/'));
  assert.deepEqual(entries, ['林知夏.docx', '周予安.docx', 'A_B.docx']);

  const expectedNames = ['林知夏', '周予安', 'A/B'];
  for (const [index, entry] of entries.entries()) {
    const itemBuffer = await zip.file(entry).async('nodebuffer');
    const { archive, documentXml } = await readDocxParts(itemBuffer);
    assert.ok(archive.file('word/document.xml'));
    const text = allText(documentXml);
    assert.ok(text.includes(expectedNames[index]));
  }

  const singleDocument = await buildDocumentForItem(context.items[2], context);
  const singleParts = await readDocxParts(singleDocument);
  const paragraphs = paragraphTexts(singleParts.documentXml);
  assert.ok(paragraphs.includes('换行'));
  assert.ok(paragraphs.includes('第二行'));
});

