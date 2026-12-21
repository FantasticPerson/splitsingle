# 拆成单

把 Excel 表格按行拆成一份份独立、排版好的 Word 文档。上传 `.xlsx`，选择工作表和命名列，即可预览并批量下载 ZIP；所有处理都在本机完成，不保存上传的表格和生成的文档。

## 核心能力

- **一行一份 Word**：自动跳过完全空白的行，保留单元格内部换行。
- **灵活选择**：支持切换工作表、调整表头所在行、选择文件名来源列，以及开关「跳过空白字段」。
- **文件名安全**：自动处理非法字符、空名称、超长名称和 Windows 保留名，重名自动追加 `_2`、`_3`。
- **排版一致**：A4 版式，标题取自命名列（为空时用 `记录 行号`），正文为双列表格，页脚带自动更新的页码。
- **两种下载**：可先下载当前行的一份 `.docx` 检查效果，再生成包含全部文档的 ZIP。
- **本地优先**：服务默认只监听 `127.0.0.1`，文件仅以内存缓冲处理，不写入磁盘或数据库。

仓库自带示例文件 `examples/客户档案示例.xlsx`，包含两张工作表，可直接用来体验。

## 快速开始

环境要求：Node.js 22、24 LTS 或 26 及以上版本（受 `docx` 的依赖 `nanoid@6` 约束）。

```bash
npm install
npm start
```

打开终端提示的地址，默认是 <http://localhost:3210>。

macOS / Linux 修改端口：

```bash
PORT=4000 npm start
```

Windows PowerShell 修改端口：

```powershell
$env:PORT = "4000"
npm start
```

Windows CMD 修改端口：`set PORT=4000&& npm start`。

### 网页使用步骤

1. 把 `.xlsx` 文件拖入上传区，或点击选择文件。
2. 确认工作表、表头所在行和命名列；右侧表格可选择任意一行查看 Word 样式。
3. 点击「生成并下载 ZIP」，即可得到全部独立的 `.docx` 文件。也可以先点「下载第 N 行这份 Word」检查单份效果。

## Windows 内网离线部署

GitHub Actions 工作流 `.github/workflows/offline-windows-package.yml` 会在 `windows-latest` 上按锁文件重新下载依赖并生成一份独立的 `npm-cache`。随后删除 `node_modules`，只用这份缓存执行 `npm ci --offline` 并运行测试；验证通过后，把项目源码、`npm-cache/` 和安装脚本一起上传为构建产物。

### 获取离线包

1. 将仓库推送到 GitHub。
2. 打开仓库的 **Actions** → **打包 Windows 离线安装包** → **Run workflow**；推送 `v*` 标签也会自动触发。
3. 等待任务成功，在运行页面底部的 **Artifacts** 下载 `splittosingle-windows-offline-<运行编号>`。下载的压缩包已包含源码、锁文件、缓存目录 `npm-cache/` 和安装脚本。

### 内网安装

内网 Windows 机器需要提前安装 Node.js 22 或 24 LTS（或 26 及以上版本）。把下载的 ZIP 传入内网并完整解压，然后在该目录执行：

1. 双击根目录的 `install-offline.cmd`；也可以在命令提示符或 PowerShell 中运行 `node scripts\install-offline.mjs`。
2. 脚本会自动执行离线安装，等价命令为 `npm ci --offline --cache .\npm-cache --replace-registry-host=never --no-audit --no-fund`，全程不访问网络。
3. 安装完成后运行 `npm start`，打开 <http://localhost:3210>。

如需让内网其他电脑访问，在 Windows PowerShell 中改为监听所有网卡：

```powershell
$env:HOST = "0.0.0.0"
npm start
```

随后允许 Windows 防火墙入站 TCP `3210` 端口，其他电脑访问 `http://<服务器内网IP>:3210`。当前服务没有登录鉴权，只建议在可信内网中开放。

离线缓存包含全部生产依赖和开发依赖；`npm test` 可以直接在离线环境运行。`npm run qa:visual` 不会下载浏览器，但仍需要本机已安装 Chrome 或 Chromium。

## 命令行用法

同样提供 CLI，适合批量或脚本场景：

```bash
npm run cli -- examples/客户档案示例.xlsx --name 姓名 --out ./out/团队档案
```

全部选项：

```text
--sheet <名称>       指定工作表（默认第一张有数据的工作表）
--header <行号>      表头所在行（默认自动识别）
--name <列名或列号>  用作文件名的列（默认第一列）
--out <目录>         输出目录（默认 ./out/<文件名>-Word）
--keep-empty         在 Word 中保留空白字段（默认跳过）
-h, --help           查看帮助
```

CLI 会直接把每份 `.docx` 写入输出目录；如果未指定 `--out`，默认目录已存在时会自动改用带序号的新目录，避免覆盖旧文件。

## 拆分规则

### 表头与记录

- 默认把第一行非空内容作为表头；如果第一行只有一个非空单元格、下一行有至少两个非空单元格，会自动把下一行视为表头，以兼容顶部有标题行的表格。
- 也可以在网页中手动修改「表头所在行」，或在 CLI 中使用 `--header`。
- 表头下方的空行会自动跳过；重复表头会原样保留为不同字段，空表头显示为「第 N 列」。
- 常见 Excel 值按文本输出：日期显示为 `YYYY-MM-DD` 或 `YYYY-MM-DD HH:mm`，布尔值显示为 `TRUE` / `FALSE`，公式优先读取 Excel 缓存的计算结果。

### 文件名

- 名称列中的非法字符 `<>:"/\|?*` 及控制字符会替换为 `_`。
- 文件名末尾的 `.docx` 会自动去掉，避免出现 `.docx.docx`。
- 空白名称使用 `记录_<Excel 行号>`；重名按出现顺序追加 `_2`、`_3`（不区分大小写）。
- 文件名主体最长 72 个字符，超出会截断；`CON`、`NUL`、`COM1` 等 Windows 保留名会自动加前缀 `_`。

### 限制

- 仅支持 `.xlsx`，不支持旧版 `.xls`、加密文件或损坏文件；请先在 Excel 中另存为 `.xlsx`。
- 单个文件最大 25 MB，单次最多导出 3000 条记录。
- 第一版不包含自定义 Word 模板；文档版式固定为标题、来源行与双列字段表。

## 开发与验证

```bash
npm test          # 21 项核心、API 与 CLI 自动化测试
npm run qa:visual # 浏览器端到端与截图验收，结果写入 .tmp/visual-qa/
node scripts/create-sample.mjs # 重新生成示例表格
```

`qa:visual` 需要本机安装 Chrome 或 Chromium，会自动覆盖上传、切换工作表、切换命名列、调整表头行、空白字段开关、单份下载、ZIP 下载、完成页重置，以及桌面和移动端布局检查。

### 目录结构

- `src/core/`：工作簿解析、单元格清洗、文件名分配、Word 生成与 ZIP 打包。
- `src/app.js`、`src/server.js`：本地 HTTP 服务与 API。
- `src/cli.js`：命令行入口。
- `public/`：无需构建的本地网页前端。
- `install-offline.cmd`、`scripts/install-offline.mjs`：Windows 离线安装入口与校验逻辑。
- `.github/workflows/offline-windows-package.yml`：生成并验证 Windows 离线包的工作流。
- `tests/`：Node 内置测试运行器编写的自动化测试。
- `scripts/`：示例数据生成与视觉验收脚本。
- `examples/`：可直接上传体验的示例 `.xlsx`。

