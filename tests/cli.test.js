import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import fs from 'node:fs/promises';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { allText, makeWorkbookBuffer, readDocxParts } from './helpers.js';

const rootDir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const tempRoot = path.join(rootDir, '.tmp', 'tests');

function runCli(args) {
  return spawnSync(process.execPath, [path.join(rootDir, 'src', 'cli.js'), ...args], {
    cwd: rootDir,
    encoding: 'utf8',
  });
}

async function makeTempDir(prefix) {
  await fs.mkdir(tempRoot, { recursive: true });
  return fs.mkdtemp(path.join(tempRoot, `${prefix}-`));
}

test('CLI 帮助信息与参数缺失提示清晰', () => {
  const help = runCli(['--help']);
  assert.equal(help.status, 0);
  assert.ok(help.stdout.includes('把 Excel 按行拆分成一份份 Word 文档'));
  assert.ok(help.stdout.includes('--name <列名或列号>'));

  const missingInput = runCli([]);
  assert.equal(missingInput.status, 1);
  assert.ok(missingInput.stderr.includes('请提供要拆分的 Excel 文件'));

  const missingFile = runCli(['不存在.xlsx']);
  assert.equal(missingFile.status, 1);
  assert.ok(missingFile.stderr.includes('找不到输入文件'));
});

test('CLI 按列名拆分并写出具备重名编号的独立 Word 文件', async () => {
  const tempDir = await makeTempDir('cli-success');
  const inputPath = path.join(tempDir, '客户.xlsx');
  const outputDir = path.join(tempDir, '输出');
  const buffer = await makeWorkbookBuffer([
    {
      name: '名单',
      rows: [
        ['姓名', '部门', '备注'],
        ['林知夏', '内容中心', ''],
        ['林知夏', '视频中心', '重名测试'],
        ['A/B', '技术部', '换行\n第二行'],
      ],
    },
  ]);
  await fs.writeFile(inputPath, buffer);

  try {
    const result = runCli([inputPath, '--name', '姓名', '--out', outputDir]);
    assert.equal(result.status, 0, result.stderr);
    assert.ok(result.stdout.includes('已生成 3 份 Word'));
    const files = (await fs.readdir(outputDir)).sort();
    assert.deepEqual(files, ['A_B.docx', '林知夏.docx', '林知夏_2.docx']);

    const second = await readDocxParts(await fs.readFile(path.join(outputDir, '林知夏_2.docx')));
    assert.ok(allText(second.documentXml).includes('重名测试'));
    const third = await readDocxParts(await fs.readFile(path.join(outputDir, 'A_B.docx')));
    assert.ok(allText(third.documentXml).includes('第二行'));
  } finally {
    await fs.rm(tempDir, { recursive: true, force: true });
  }
});

test('CLI 支持指定工作表、表头行、数字列号与保留空白字段', async () => {
  const tempDir = await makeTempDir('cli-options');
  const inputPath = path.join(tempDir, '活动.xlsx');
  const outputDir = path.join(tempDir, '输出');
  const buffer = await makeWorkbookBuffer([
    { name: '第一页', rows: [['姓名'], ['不会处理']] },
    {
      name: '活动',
      rows: [
        ['2026 活动名单'],
        ['姓名', '备注'],
        ['苏禾', ''],
        ['顾云舟', '远程参加'],
      ],
    },
  ]);
  await fs.writeFile(inputPath, buffer);

  try {
    const result = runCli([
      inputPath,
      '--sheet',
      '活动',
      '--header',
      '2',
      '--name',
      '1',
      '--out',
      outputDir,
      '--keep-empty',
    ]);
    assert.equal(result.status, 0, result.stderr);
    const files = (await fs.readdir(outputDir)).sort();
    assert.deepEqual(files, ['苏禾.docx', '顾云舟.docx']);
    const first = await readDocxParts(await fs.readFile(path.join(outputDir, '苏禾.docx')));
    assert.ok(allText(first.documentXml).includes('备注'));
    assert.ok(allText(first.documentXml).includes('—'));

    const wrongColumn = runCli([inputPath, '--name', '不存在', '--out', outputDir]);
    assert.equal(wrongColumn.status, 1);
    assert.ok(wrongColumn.stderr.includes('找不到名为「不存在」的列'));
  } finally {
    await fs.rm(tempDir, { recursive: true, force: true });
  }
});

