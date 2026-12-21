import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const rootDir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const cacheDir = path.join(rootDir, 'npm-cache');
const npmCacheDir = path.join(cacheDir, '_cacache');

function fail(message) {
  console.error(`\n安装失败：${message}\n`);
  process.exit(1);
}

function isSupportedNode(version) {
  const major = Number.parseInt(version.split('.')[0], 10);
  return major === 22 || major === 24 || major >= 26;
}

function findNpmCli() {
  const candidates = [];
  const nodeDir = path.dirname(process.execPath);

  if (process.env.npm_execpath?.endsWith('npm-cli.js')) {
    candidates.push(process.env.npm_execpath);
  }

  if (process.platform === 'win32') {
    candidates.push(
      path.join(nodeDir, 'node_modules', 'npm', 'bin', 'npm-cli.js'),
      path.join(nodeDir, 'npm', 'bin', 'npm-cli.js'),
    );
    if (process.env.APPDATA) {
      candidates.push(path.join(process.env.APPDATA, 'npm', 'node_modules', 'npm', 'bin', 'npm-cli.js'));
    }
  } else {
    candidates.push(
      path.resolve(nodeDir, '..', 'lib', 'node_modules', 'npm', 'bin', 'npm-cli.js'),
      path.join(nodeDir, 'node_modules', 'npm', 'bin', 'npm-cli.js'),
    );
  }

  for (const dir of (process.env.PATH || '').split(path.delimiter).filter(Boolean)) {
    candidates.push(
      path.join(dir, 'node_modules', 'npm', 'bin', 'npm-cli.js'),
      path.join(dir, 'npm', 'bin', 'npm-cli.js'),
      path.resolve(dir, '..', 'lib', 'node_modules', 'npm', 'bin', 'npm-cli.js'),
    );
  }

  return candidates.find((candidate) => fs.existsSync(candidate)) || null;
}

const nodeVersion = process.versions.node;

if (!isSupportedNode(nodeVersion)) {
  fail(`当前 Node.js 为 ${nodeVersion}，需要 22、24 LTS 或 26 及以上版本。`);
}

if (!fs.existsSync(npmCacheDir)) {
  fail('找不到 npm-cache/_cacache。请先完整解压 GitHub Actions 下载的离线安装包，再运行本脚本。');
}

const npmCli = findNpmCli();

if (!npmCli) {
  fail('找不到 Node.js 自带的 npm-cli.js，请重新安装完整的 Node.js。');
}

console.log(`Node.js ${nodeVersion}`);
console.log(`离线缓存目录：${cacheDir}`);
console.log('正在执行 npm ci --offline ...\n');

const result = spawnSync(
  process.execPath,
  [
    npmCli,
    'ci',
    '--offline',
    '--cache',
    cacheDir,
    '--replace-registry-host=never',
    '--no-audit',
    '--no-fund',
  ],
  {
    cwd: rootDir,
    stdio: 'inherit',
  },
);

if (result.error) {
  fail(`无法启动 npm：${result.error.message}`);
}

if (result.status !== 0) {
  fail(`npm ci 退出码 ${result.status ?? 'unknown'}。请确认使用的是完整解压后的目录。`);
}

console.log('\n离线安装完成。');
console.log('启动服务：npm start');
console.log('命令行导出：npm run cli -- examples/客户档案示例.xlsx --name 姓名 --out ./out/导出结果');
