import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { chromium } from 'playwright-core';
import JSZip from 'jszip';
import { createApp } from '../src/app.js';

const rootDir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const outDir = path.join(rootDir, '.tmp', 'visual-qa');
const samplePath = path.join(rootDir, 'examples', '客户档案示例.xlsx');
const chromeCandidates = [
  process.env.CHROME_PATH,
  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
  '/opt/homebrew/bin/chromium',
].filter(Boolean);

function assert(condition, message) {
  if (!condition) {
    throw new Error(`QA 断言失败：${message}`);
  }
}

async function launchBrowser() {
  let lastError;
  for (const executablePath of chromeCandidates) {
    try {
      return await chromium.launch({ executablePath, headless: true });
    } catch (error) {
      lastError = error;
    }
  }
  throw new Error(`无法启动 Chromium/Chrome：${lastError?.message || '未找到浏览器'}`);
}

async function waitForPreviewIdle(page) {
  await page.waitForFunction(
    () => !document.querySelector('#previewStack')?.classList.contains('is-refreshing'),
    null,
    { timeout: 10000 },
  );
}

async function run() {
  await fs.mkdir(outDir, { recursive: true });

  const app = createApp();
  const server = app.listen(0, '127.0.0.1');
  await new Promise((resolve) => server.once('listening', resolve));
  const { port } = server.address();
  const baseUrl = `http://127.0.0.1:${port}`;
  const browser = await launchBrowser();
  const context = await browser.newContext({
    viewport: { width: 1440, height: 1000 },
    deviceScaleFactor: 1,
    locale: 'zh-CN',
    acceptDownloads: true,
  });
  const page = await context.newPage();
  const consoleErrors = [];
  const pageErrors = [];

  page.on('console', (message) => {
    if (message.type() === 'error') {
      consoleErrors.push(message.text());
    }
  });
  page.on('pageerror', (error) => pageErrors.push(error.message));

  const summary = {};

  try {
    await page.goto(baseUrl, { waitUntil: 'networkidle' });
    assert(await page.locator('#hero-title').isVisible(), '首屏标题应可见');
    assert(await page.locator('#dropzone').isVisible(), '上传区应可见');
    await page.screenshot({ path: path.join(outDir, '01-landing.png'), fullPage: true });

    await page.setInputFiles('#fileInput', samplePath);
    await page.waitForSelector('#setupPanel:not([hidden])', { timeout: 10000 });
    await page.waitForSelector('#previewTableBody tr[data-index="0"]', { timeout: 10000 });
    await page.waitForTimeout(500);

    assert((await page.locator('#fileName').textContent()) === '客户档案示例.xlsx', '应显示中文文件名');
    assert((await page.locator('#genCount').textContent()) === '8', '团队档案应有 8 条记录');
    assert(
      (await page.locator('#previewTableBody tr[data-index="0"] .file-name').textContent()) === '林知夏.docx',
      '首行文件名应为 林知夏.docx',
    );
    assert((await page.locator('#paperDocTitle').textContent()) === '林知夏', '纸面预览标题应同步');
    assert((await page.locator('#paperDocMeta').textContent()).includes('团队档案'), '纸面预览应标注工作表');
    await page.screenshot({ path: path.join(outDir, '02-setup.png'), fullPage: true });

    await page.selectOption('#sheetSelect', '活动名单');
    await waitForPreviewIdle(page);
    await page.waitForFunction(() => document.querySelector('#genCount')?.textContent === '5');
    assert((await page.locator('#paperDocMeta').textContent()).includes('活动名单'), '切换工作表后预览应更新');
    await page.click('#previewTableBody tr[data-index="1"]');
    assert(
      !(await page.locator('#paperTableBody').textContent()).includes('备注'),
      '默认应跳过空白字段',
    );
    await page.click('.switch-row');
    assert(!(await page.locator('#skipEmptyToggle').isChecked()), '开关应能关闭跳过空白字段');
    assert(
      (await page.locator('#paperTableBody').textContent()).includes('备注') &&
        (await page.locator('#paperTableBody').textContent()).includes('—'),
      '关闭跳过后应显示空白字段与破折号',
    );
    await page.click('.switch-row');
    await page.click('#previewTableBody tr[data-index="0"]');
    await page.screenshot({ path: path.join(outDir, '03-setup-activity.png'), fullPage: true });

    await page.selectOption('#sheetSelect', '团队档案');
    await waitForPreviewIdle(page);
    await page.waitForFunction(() => document.querySelector('#genCount')?.textContent === '8');

    await page.selectOption('#nameColumnSelect', '2');
    await waitForPreviewIdle(page);
    await page.waitForFunction(() =>
      document.querySelector('#previewTableBody .file-name')?.textContent === '内容中心.docx',
    );
    assert((await page.locator('#genSample').textContent()).includes('内容中心.docx'), '命名列切换应更新示例文件名');

    await page.selectOption('#nameColumnSelect', '1');
    await waitForPreviewIdle(page);
    await page.waitForFunction(() =>
      document.querySelector('#previewTableBody .file-name')?.textContent === '林知夏.docx',
    );

    await page.fill('#headerRowInput', '2');
    await page.press('#headerRowInput', 'Enter');
    await waitForPreviewIdle(page);
    await page.waitForFunction(() => document.querySelector('#genCount')?.textContent === '7');
    await page.fill('#headerRowInput', '1');
    await page.press('#headerRowInput', 'Enter');
    await waitForPreviewIdle(page);
    await page.waitForFunction(() => document.querySelector('#genCount')?.textContent === '8');

    await page.click('#previewTableBody tr[data-index="2"]');
    assert((await page.locator('#paperDocTitle').textContent()) === '陈星野', '点击行应切换纸面预览');
    assert((await page.locator('#paperRowTag').textContent()) === '第 4 行', '应显示正确的源行号');
    assert(
      (await page.locator('#previewDownloadLabel').textContent()) === '下载第 4 行这份 Word',
      '下载按钮应说明当前行号',
    );
    await page.click('#previewTableBody tr[data-index="0"]');

    const previewPath = path.join(outDir, '林知夏-preview.docx');
    const [previewDownload] = await Promise.all([
      page.waitForEvent('download', { timeout: 10000 }),
      page.click('#previewDownloadBtn'),
    ]);
    assert(previewDownload.suggestedFilename() === '林知夏.docx', '单份 Word 下载名应正确');
    await previewDownload.saveAs(previewPath);
    const previewStat = await fs.stat(previewPath);
    assert(previewStat.size > 5000, '单份 Word 应包含有效内容');
    await page.waitForFunction(() => !document.querySelector('#previewDownloadBtn')?.classList.contains('is-loading'));
    summary.previewDocxBytes = previewStat.size;

    const zipPath = path.join(outDir, '客户档案示例-Word.zip');
    const [zipDownload] = await Promise.all([
      page.waitForEvent('download', { timeout: 20000 }),
      page.click('#generateBtn'),
    ]);
    assert(zipDownload.suggestedFilename() === '客户档案示例-Word.zip', 'ZIP 下载名应正确');
    await zipDownload.saveAs(zipPath);
    await page.waitForSelector('#successPanel:not([hidden])', { timeout: 10000 });
    await page.waitForTimeout(500);

    const zipBuffer = await fs.readFile(zipPath);
    const zip = await JSZip.loadAsync(zipBuffer);
    const zipEntries = Object.keys(zip.files);
    assert(zipEntries.length === 8, 'ZIP 应包含 8 份 Word');
    assert(zipEntries.includes('林知夏.docx') && zipEntries.includes('唐若溪.docx'), 'ZIP 文件名应保持中文');
    assert((await page.locator('#successCount').textContent()) === '8', '完成页应显示 8 份');
    assert((await page.locator('#successSheet').textContent()) === '团队档案', '完成页应显示工作表');
    assert((await page.locator('#successNameColumn').textContent()) === '姓名', '完成页应显示命名列');
    assert((await page.locator('#successFileList .file-chip').count()) === 6, '完成页应展示前 6 个文件');
    assert(
      (await page.locator('#successFileMore').textContent()).includes('其余 2 份'),
      '完成页应提示其余文件',
    );
    await page.screenshot({ path: path.join(outDir, '04-success.png'), fullPage: true });
    summary.zipBytes = zipBuffer.length;
    summary.zipEntries = zipEntries;

    const firstDocx = await zip.file('林知夏.docx').async('nodebuffer');
    await fs.writeFile(path.join(outDir, '林知夏-from-zip.docx'), firstDocx);

    await page.click('#backToSetupBtn');
    await page.waitForSelector('#setupPanel:not([hidden])');
    assert((await page.locator('#genCount').textContent()) === '8', '返回调整后记录数应保留');

    const [zipDownloadAgain] = await Promise.all([
      page.waitForEvent('download', { timeout: 20000 }),
      page.click('#generateBtn'),
    ]);
    assert(zipDownloadAgain.suggestedFilename() === '客户档案示例-Word.zip', '再次生成应正常下载');
    await page.waitForSelector('#successPanel:not([hidden])');

    await page.click('#resetAnotherBtn');
    await page.waitForSelector('#uploadPanel:not([hidden])');
    await page.setInputFiles('#fileInput', {
      name: '旧版名单.xls',
      mimeType: 'application/vnd.ms-excel',
      buffer: Buffer.from('legacy-xls-placeholder'),
    });
    await page.waitForSelector('#uploadError:not([hidden])');
    assert(
      (await page.locator('#uploadErrorText').textContent()).includes('旧版 .xls'),
      '旧版 xls 应给出明确提示',
    );

    await page.setViewportSize({ width: 390, height: 844 });
    await page.reload({ waitUntil: 'networkidle' });
    await page.screenshot({ path: path.join(outDir, '05-mobile-landing.png'), fullPage: true });
    const mobileLandingOverflow = await page.evaluate(
      () => document.documentElement.scrollWidth > window.innerWidth + 1,
    );
    assert(!mobileLandingOverflow, '移动端首屏不应横向溢出');

    await page.setInputFiles('#fileInput', samplePath);
    await page.waitForSelector('#setupPanel:not([hidden])', { timeout: 10000 });
    await page.waitForSelector('#previewTableBody tr[data-index="0"]');
    await page.waitForTimeout(400);
    await page.screenshot({ path: path.join(outDir, '06-mobile-setup.png'), fullPage: true });
    const mobileSetupOverflow = await page.evaluate(
      () => document.documentElement.scrollWidth > window.innerWidth + 1,
    );
    assert(!mobileSetupOverflow, '移动端设置页不应横向溢出');

    const [mobileZip] = await Promise.all([
      page.waitForEvent('download', { timeout: 20000 }),
      page.click('#generateBtn'),
    ]);
    assert(mobileZip.suggestedFilename() === '客户档案示例-Word.zip', '移动端生成应成功');
    await page.waitForSelector('#successPanel:not([hidden])');
    await page.waitForTimeout(500);
    await page.screenshot({ path: path.join(outDir, '07-mobile-success.png'), fullPage: true });
    const mobileSuccessOverflow = await page.evaluate(
      () => document.documentElement.scrollWidth > window.innerWidth + 1,
    );
    assert(!mobileSuccessOverflow, '移动端完成页不应横向溢出');

    assert(consoleErrors.length === 0, `浏览器控制台不应有错误：${consoleErrors.join(' | ')}`);
    assert(pageErrors.length === 0, `页面不应抛出异常：${pageErrors.join(' | ')}`);

    console.log(JSON.stringify({ ok: true, outDir, summary }, null, 2));
  } finally {
    await browser.close();
    await new Promise((resolve) => server.close(resolve));
  }
}

run().catch((error) => {
  console.error(error.stack || error.message);
  process.exitCode = 1;
});

