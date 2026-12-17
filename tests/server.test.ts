import { describe, it, expect, afterEach } from 'vitest';
import http from 'node:http';
import type { AddressInfo } from 'node:net';
import { mkdtemp, writeFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createApp } from '../src/server/app.ts';

/**
 * 启动一个临时 HTTP 服务，返回基地址与关闭函数。
 * 测试不涉及 TLS，TLS 只在正式入口 index.ts 外包一层。
 */
async function startTestServer(options: { staticDir?: string } = {}) {
  const app = createApp(options);
  const server = http.createServer(app);
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  const { port } = server.address() as AddressInfo;
  return {
    baseUrl: `http://127.0.0.1:${port}`,
    close: () =>
      new Promise<void>((resolve, reject) =>
        server.close((err) => (err ? reject(err) : resolve())),
      ),
  };
}

describe('本机服务', () => {
  const tmpDirs: string[] = [];

  afterEach(async () => {
    await Promise.all(tmpDirs.splice(0).map((dir) => rm(dir, { recursive: true, force: true })));
  });

  it('GET /api/health 返回服务正常标识', async () => {
    const s = await startTestServer();
    try {
      const res = await fetch(`${s.baseUrl}/api/health`);
      expect(res.status).toBe(200);
      const body = (await res.json()) as { ok: boolean };
      expect(body.ok).toBe(true);
    } finally {
      await s.close();
    }
  });

  it('静态目录中的 taskpane.html 可以通过任务窗格路径访问', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'oai-test-'));
    tmpDirs.push(dir);
    await writeFile(join(dir, 'taskpane.html'), '<!doctype html><title>AI 助手</title>', 'utf-8');
    const s = await startTestServer({ staticDir: dir });
    try {
      const res = await fetch(`${s.baseUrl}/taskpane.html`);
      expect(res.status).toBe(200);
      expect(res.headers.get('content-type')).toContain('text/html');
      expect(await res.text()).toContain('AI 助手');
    } finally {
      await s.close();
    }
  });
});
