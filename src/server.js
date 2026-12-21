import { createApp } from './app.js';

const port = Number(process.env.PORT || 3210);
const host = process.env.HOST || '127.0.0.1';
const app = createApp();
const server = app.listen(port, host, () => {
  console.log(`拆成单已启动：http://localhost:${port}`);
  console.log('按 Ctrl+C 退出');
});

server.on('error', (error) => {
  if (error.code === 'EADDRINUSE') {
    console.error(`端口 ${port} 已被占用，请先关闭占用该端口的程序，或设置 PORT 环境变量后重试。`);
  } else {
    console.error('服务启动失败：', error.message);
  }
  process.exitCode = 1;
});

function shutdown() {
  server.close(() => process.exit(0));
}

process.on('SIGINT', shutdown);
process.on('SIGTERM', shutdown);

