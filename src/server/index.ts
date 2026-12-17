import https from 'node:https';
import { existsSync } from 'node:fs';
import { resolve } from 'node:path';
import { createApp } from './app.ts';

/** 服务端口：manifest.xml 中的任务窗格地址固定为 https://localhost:3000 */
const PORT = Number(process.env.PORT ?? 3000);
/** 带 --prod 参数时托管 dist/ 构建产物；否则用 Vite 中间件提供开发态热更新 */
const isProd = process.argv.includes('--prod');

/**
 * 获取本机受信任的 localhost HTTPS 证书（office-addin-dev-certs）。
 * 首次运行会自动生成证书并尝试安装到当前用户受信任根，可能弹出系统确认框。
 */
async function loadHttpsOptions() {
  const { getHttpsServerOptions } = await import('office-addin-dev-certs');
  return getHttpsServerOptions();
}

async function main() {
  const httpsOptions = await loadHttpsOptions();
  const app = createApp(isProd ? { staticDir: resolve(import.meta.dirname, '../../dist') } : {});

  if (isProd) {
    // 生产模式下先确认前端已构建，避免任务窗格打开空白页
    const distPage = resolve(import.meta.dirname, '../../dist/taskpane.html');
    if (!existsSync(distPage)) {
      console.error('未找到构建产物 dist/taskpane.html，请先执行 npm run build。');
      process.exit(1);
    }
  }

  const server = https.createServer(httpsOptions, app);

  if (!isProd) {
    // 开发模式：Vite 以中间件方式挂到同一个 HTTPS 服务，页面改动自动热更新
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true, hmr: { server } },
      appType: 'mpa',
    });
    app.use(vite.middlewares);
  }

  server.listen(PORT, 'localhost', () => {
    console.log(`本机 AI 助手服务已启动：https://localhost:${PORT}/taskpane.html`);
    console.log(isProd ? '当前模式：正式（dist 静态文件）' : '当前模式：开发（Vite 热更新）');
  });
}

main().catch((err) => {
  console.error('启动本机服务失败：', err);
  process.exit(1);
});
