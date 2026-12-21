import express from 'express';
import { resolve } from 'node:path';
import type { ChatMessage, ProviderConfig } from '../shared/types.ts';
import { loadProviders, saveProviders, sanitizeProviders } from './providers.ts';
import { proxyChat, testProviderConnection } from './chat.ts';
import {
  searchOutlookMail,
  type OutlookSearchQuery,
  type OutlookSearchResult,
} from './outlookSearch.ts';
import {
  DEFAULT_APP_ROOT,
  getSetupStatus,
  OFFICE_APPS,
  runOfficeAddinInstaller,
  type OfficeAddinInstallResult,
  type OfficeAppName,
} from './setup.ts';

/** 邮件搜索函数类型（便于测试时注入替身） */
export type OutlookSearchFn = (query: OutlookSearchQuery) => Promise<OutlookSearchResult>;

/** createApp 的可选配置 */
export interface AppOptions {
  /** 构建后的任务窗格静态目录；不传时只提供 API（开发模式由 Vite 中间件托管页面） */
  staticDir?: string;
  /** 模型提供方配置文件路径；默认使用项目根目录下 config/providers.json */
  providersPath?: string;
  /** 搜索近期邮件的实现；默认通过本机经典版 Outlook COM 搜索 */
  outlookSearch?: OutlookSearchFn;
  /** 安装向导读取的应用根目录（仓库/安装目录）；默认由本文件位置向上两级得到 */
  appRootDir?: string;
  /** 读取受信任加载项目录 URL 的实现；默认查询 HKCU 注册表 */
  readTrustedCatalogUrl?: () => Promise<string | null>;
  /** 自动把加载项添加到 Word/Excel/PowerPoint 的实现；默认调用安装目录下的 PowerShell 脚本 */
  installOfficeAddins?: (apps: OfficeAppName[]) => Promise<OfficeAddinInstallResult>;
}

/**
 * 判断请求是否来自本机（127.0.0.1 / ::1）。
 * 自动操作 Office 界面的安装接口只允许本机访问，避免局域网其他设备触发。
 */
function isLoopbackRequest(req: express.Request): boolean {
  const address = req.socket.remoteAddress ?? '';
  return address === '127.0.0.1' || address === '::1' || address === '::ffff:127.0.0.1';
}

/** 判断字符串是否是受支持的文档类 Office 应用 */
function isOfficeAppName(value: unknown): value is OfficeAppName {
  return typeof value === 'string' && (OFFICE_APPS as readonly string[]).includes(value);
}

/** 默认的模型配置文件位置（相对项目根目录） */
export const DEFAULT_PROVIDERS_PATH = resolve(import.meta.dirname, '../../config/providers.json');

/** 判断一条消息是否符合 ChatMessage 结构 */
function isChatMessage(value: unknown): value is ChatMessage {
  if (!value || typeof value !== 'object') return false;
  const m = value as Record<string, unknown>;
  return (
    (m.role === 'system' || m.role === 'user' || m.role === 'assistant') &&
    typeof m.content === 'string'
  );
}

/** 判断“测试连接”提交的提供方字段是否完整 */
function isProviderInput(value: unknown): value is ProviderConfig {
  if (!value || typeof value !== 'object') return false;
  const p = value as Record<string, unknown>;
  return (
    typeof p.baseUrl === 'string' &&
    p.baseUrl.trim().length > 0 &&
    typeof p.model === 'string' &&
    p.model.trim().length > 0
  );
}

/**
 * 创建本机 Express 应用：API 路由 + 可选的静态文件托管。
 * 这里不包装 HTTPS，方便测试时直接挂到临时 HTTP 服务上；
 * 正式入口 index.ts 会在外层套上本机受信任证书的 HTTPS 服务。
 */
export function createApp(options: AppOptions = {}): express.Express {
  const app = express();
  const providersPath = options.providersPath ?? DEFAULT_PROVIDERS_PATH;
  app.use(express.json({ limit: '2mb' }));

  // 健康检查：任务窗格或排查问题时用来确认本机服务在线
  app.get('/api/health', (_req, res) => {
    res.json({ ok: true });
  });

  // 查看说明文档（仅允许白名单文件，避免目录穿越）
  const docRoot = resolve(options.appRootDir ?? DEFAULT_APP_ROOT, 'docs');
  const allowedDocs = new Set(['使用说明.md', 'AI安装说明.md']);
  app.get('/docs/:name', async (req, res) => {
    const name = req.params.name;
    if (!allowedDocs.has(name)) {
      res.status(404).json({ error: '文档不存在' });
      return;
    }
    try {
      const { readFile } = await import('node:fs/promises');
      const content = await readFile(resolve(docRoot, name), 'utf-8');
      res.type('text/plain; charset=utf-8').send(content);
    } catch {
      res.status(404).json({ error: '文档不存在' });
    }
  });

  // 获取模型提供方列表（不含 API Key）
  app.get('/api/providers', async (_req, res) => {
    try {
      const providers = await loadProviders(providersPath);
      res.json({ providers: sanitizeProviders(providers) });
    } catch (err) {
      res.status(500).json({ error: (err as Error).message });
    }
  });

  // 保存模型提供方列表；未重新填写 Key 的条目会沿用已保存的 Key
  app.put('/api/providers', async (req, res) => {
    const providers = (req.body as { providers?: unknown } | undefined)?.providers;
    if (!Array.isArray(providers)) {
      res.status(400).json({ error: '请求体需要 providers 数组' });
      return;
    }
    try {
      await saveProviders(providersPath, providers as ProviderConfig[]);
      const saved = await loadProviders(providersPath);
      res.json({ providers: sanitizeProviders(saved) });
    } catch (err) {
      res.status(400).json({ error: (err as Error).message });
    }
  });

  // 测试某个提供方的连通性；未填 Key 时沿用已保存的同 id 配置
  app.post('/api/providers/test', async (req, res) => {
    const input = (req.body as { provider?: unknown } | undefined)?.provider;
    if (!isProviderInput(input)) {
      res.status(400).json({ ok: false, error: '提供方配置不完整（需要 Base URL 与模型名称）' });
      return;
    }
    if (!/^https?:\/\//i.test(input.baseUrl.trim())) {
      res.status(400).json({ ok: false, error: 'Base URL 必须以 http:// 或 https:// 开头' });
      return;
    }
    try {
      const stored = await loadProviders(providersPath);
      const existing = input.id ? stored.find((p) => p.id === input.id) : undefined;
      const merged: ProviderConfig = {
        ...input,
        apiKey: input.apiKey?.trim() || existing?.apiKey,
      };
      const result = await testProviderConnection(merged);
      res.json(result);
    } catch (err) {
      res.status(500).json({ ok: false, error: (err as Error).message });
    }
  });

  // 搜索近期往来邮件（通过本机经典版 Outlook COM，只读）
  app.post('/api/mail/search', async (req, res) => {
    const body = (req.body ?? {}) as { keywords?: unknown; days?: unknown };
    let rawKeywords: unknown[] = [];
    if (Array.isArray(body.keywords)) {
      rawKeywords = body.keywords;
    } else if (typeof body.keywords === 'string') {
      rawKeywords = body.keywords.split(/[,，;；]+/);
    }
    const keywords = rawKeywords
      .filter((k): k is string => typeof k === 'string')
      .map((k) => k.trim())
      .filter(Boolean)
      .slice(0, 10);
    if (keywords.length === 0) {
      res.status(400).json({ error: '请输入至少一个关键词' });
      return;
    }
    let days = 30;
    if (body.days !== undefined) {
      if (
        typeof body.days !== 'number' ||
        !Number.isFinite(body.days) ||
        body.days < 1 ||
        body.days > 365
      ) {
        res.status(400).json({ error: '时间范围必须是 1 到 365 之间的天数' });
        return;
      }
      days = Math.round(body.days);
    }
    const search = options.outlookSearch ?? searchOutlookMail;
    try {
      const result = await search({ keywords, days, maxResults: 10 });
      res.json(result);
    } catch (err) {
      res.status(500).json({ ok: false, error: `搜索邮件失败：${(err as Error).message}` });
    }
  });

  // 安装向导状态：服务、清单、受信任目录、模型配置等是否就绪
  app.get('/api/setup/status', async (_req, res) => {
    try {
      const status = await getSetupStatus({
        rootDir: options.appRootDir,
        providersPath,
        readTrustedCatalogUrl: options.readTrustedCatalogUrl,
      });
      res.json(status);
    } catch (err) {
      res.status(500).json({ ok: false, error: (err as Error).message });
    }
  });

  // 一键把加载项添加到 Word / Excel / PowerPoint（仅本机可访问）
  app.post('/api/setup/office-addins', async (req, res) => {
    if (!isLoopbackRequest(req)) {
      res.status(403).json({ ok: false, error: '安装接口仅允许本机访问' });
      return;
    }
    const body = (req.body ?? {}) as { apps?: unknown };
    const rawApps = body.apps === undefined ? [...OFFICE_APPS] : body.apps;
    if (!Array.isArray(rawApps)) {
      res.status(400).json({ ok: false, error: 'apps 必须是数组' });
      return;
    }
    const apps: OfficeAppName[] = [];
    for (const item of rawApps) {
      if (!isOfficeAppName(item)) {
        res.status(400).json({ ok: false, error: `不支持的应用：${String(item)}` });
        return;
      }
      if (!apps.includes(item)) apps.push(item);
    }
    if (apps.length === 0) {
      res.status(400).json({ ok: false, error: '请至少指定一个应用（word / excel / powerpoint）' });
      return;
    }
    try {
      const installer =
        options.installOfficeAddins ??
        ((list: OfficeAppName[]) => runOfficeAddinInstaller(list, options.appRootDir));
      const result = await installer(apps);
      res.json(result);
    } catch (err) {
      res.status(500).json({
        ok: false,
        error: `自动添加加载项失败：${(err as Error).message}`,
      });
    }
  });

  // 流式对话代理
  app.post('/api/chat', async (req, res) => {
    const body = (req.body ?? {}) as { providerId?: unknown; messages?: unknown };
    if (typeof body.providerId !== 'string' || !body.providerId.trim()) {
      res.status(400).json({ error: '缺少 providerId' });
      return;
    }
    if (!Array.isArray(body.messages) || body.messages.length === 0) {
      res.status(400).json({ error: '消息不能为空' });
      return;
    }
    if (!body.messages.every(isChatMessage)) {
      res.status(400).json({ error: '消息格式不正确（需要 role 与 content）' });
      return;
    }
    try {
      const providers = await loadProviders(providersPath);
      const provider = providers.find((p) => p.id === body.providerId);
      if (!provider) {
        res.status(404).json({ error: `未找到模型提供方：${String(body.providerId)}` });
        return;
      }
      await proxyChat(provider, body.messages, res);
    } catch (err) {
      if (!res.headersSent) {
        res.status(500).json({ error: (err as Error).message });
      } else if (!res.writableEnded) {
        res.end();
      }
    }
  });

  if (options.staticDir) {
    app.use(express.static(options.staticDir));
  }

  return app;
}
