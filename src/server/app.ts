import express from 'express';

/** createApp 的可选配置 */
export interface AppOptions {
  /** 构建后的任务窗格静态目录；不传时只提供 API（开发模式由 Vite 中间件托管页面） */
  staticDir?: string;
}

/**
 * 创建本机 Express 应用：API 路由 + 可选的静态文件托管。
 * 这里不包装 HTTPS，方便测试时直接挂到临时 HTTP 服务上；
 * 正式入口 index.ts 会在外层套上本机受信任证书的 HTTPS 服务。
 */
export function createApp(options: AppOptions = {}): express.Express {
  const app = express();
  app.use(express.json({ limit: '2mb' }));

  // 健康检查：任务窗格或排查问题时用来确认本机服务在线
  app.get('/api/health', (_req, res) => {
    res.json({ ok: true });
  });

  if (options.staticDir) {
    app.use(express.static(options.staticDir));
  }

  return app;
}
