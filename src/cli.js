import fs from 'node:fs/promises';
import path from 'node:path';
import { AppError } from './core/errors.js';
import { analyzeWorkbook, MAX_UPLOAD_BYTES } from './core/workbook.js';
import { buildDocumentForItem, createExportPlan } from './core/batch.js';

const HELP_TEXT = `拆成单 CLI：把 Excel 按行拆分成一份份 Word 文档

用法：
  npm run cli -- <input.xlsx> [选项]

选项：
  --sheet <名称>       指定工作表（默认第一张有数据的工作表）
  --header <行号>      表头所在行（默认自动识别）
  --name <列名或列号>  用作文件名的列（默认第一列）
  --out <目录>         输出目录（默认 ./out/<文件名>-Word）
  --keep-empty         在 Word 中保留空白字段（默认跳过）
  -h, --help           查看帮助

示例：
  npm run cli -- examples/客户档案示例.xlsx --name 姓名
  npm run cli -- 客户名单.xlsx --sheet 活动名单 --name 姓名 --out ./out/活动名单
`;

function parseArguments(argv) {
  const options = {
    input: null,
    sheet: undefined,
    header: undefined,
    name: undefined,
    out: undefined,
    keepEmpty: false,
    help: false,
  };

  for (let index = 0; index < argv.length; index += 1) {
    const argument = argv[index];

    if (argument === '-h' || argument === '--help') {
      options.help = true;
      continue;
    }

    if (argument === '--keep-empty') {
      options.keepEmpty = true;
      continue;
    }

    if (['--sheet', '--header', '--name', '--out'].includes(argument)) {
      const value = argv[index + 1];
      if (!value || value.startsWith('--')) {
        throw new AppError(400, 'INVALID_ARGUMENT', `选项 ${argument} 后面需要一个值。`);
      }
      options[argument.slice(2)] = value;
      index += 1;
      continue;
    }

    if (argument.startsWith('-')) {
      throw new AppError(400, 'INVALID_ARGUMENT', `不认识的选项：${argument}`);
    }

    if (options.input) {
      throw new AppError(400, 'INVALID_ARGUMENT', '一次只能处理一个 Excel 文件。');
    }

    options.input = argument;
  }

  return options;
}

function chooseNameColumn(columns, requested) {
  if (columns.length === 0) {
    throw new AppError(422, 'NO_COLUMNS', '工作表里没有可用的列。');
  }

  if (requested === undefined) {
    return columns[0].index;
  }

  if (/^\d+$/.test(requested)) {
    const numericColumn = Number(requested);
    if (columns.some((column) => column.index === numericColumn)) {
      return numericColumn;
    }
  }

  const matched = columns.find((column) => column.header === requested || column.label === requested);
  if (matched) {
    return matched.index;
  }

  const available = columns.map((column) => `${column.label}（第 ${column.index} 列）`).join('、');
  throw new AppError(400, 'INVALID_NAME_COLUMN', `找不到名为「${requested}」的列。可用列：${available}`);
}

async function chooseDefaultOutputDirectory(baseName) {
  const outRoot = path.resolve(process.cwd(), 'out');
  let candidate = path.join(outRoot, `${baseName}-Word`);

  for (let suffix = 2; ; suffix += 1) {
    try {
      await fs.access(candidate);
      candidate = path.join(outRoot, `${baseName}-Word-${suffix}`);
    } catch {
      return candidate;
    }
  }
}

async function run(argv) {
  const options = parseArguments(argv);

  if (options.help) {
    console.log(HELP_TEXT);
    return;
  }

  if (!options.input) {
    throw new AppError(400, 'MISSING_INPUT', '请提供要拆分的 Excel 文件。运行 npm run cli -- --help 查看用法。');
  }

  const inputPath = path.resolve(process.cwd(), options.input);
  let fileBuffer;

  try {
    fileBuffer = await fs.readFile(inputPath);
  } catch {
    throw new AppError(404, 'FILE_NOT_FOUND', `找不到输入文件：${inputPath}`);
  }

  if (fileBuffer.length > MAX_UPLOAD_BYTES) {
    throw new AppError(413, 'FILE_TOO_LARGE', '文件超过 25 MB 上限，请拆分后再试。');
  }

  const fileName = path.basename(inputPath);
  const analysis = await analyzeWorkbook(fileBuffer, fileName, {
    sheetName: options.sheet,
    headerRow: options.header,
  });
  const nameColumn = chooseNameColumn(analysis.columns, options.name);
  const context = createExportPlan(analysis, {
    nameColumn,
    skipEmpty: !options.keepEmpty,
  });

  const outputDirectory = options.out
    ? path.resolve(process.cwd(), options.out)
    : await chooseDefaultOutputDirectory(analysis.sourceBaseName);
  await fs.mkdir(outputDirectory, { recursive: true });

  for (const item of context.items) {
    const documentBuffer = await buildDocumentForItem(item, context);
    await fs.writeFile(path.join(outputDirectory, item.fileName), documentBuffer);
  }

  const examples = context.items.slice(0, 3).map((item) => item.fileName).join('、');
  console.log(`已生成 ${context.items.length} 份 Word${context.items.length > 3 ? ' 等' : ''}`);
  console.log(`输出目录：${outputDirectory}`);
  console.log(`文件名示例：${examples}`);
}

run(process.argv.slice(2)).catch((error) => {
  if (error instanceof AppError) {
    console.error(`错误：${error.message}`);
  } else {
    console.error('错误：处理失败。', error?.message || error);
  }
  process.exitCode = 1;
});

