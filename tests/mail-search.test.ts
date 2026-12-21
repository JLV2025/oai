import { describe, it, expect, afterEach } from 'vitest';
import http from 'node:http';
import type { AddressInfo } from 'node:net';
import { createApp } from '../src/server/app.ts';
import type { OutlookSearchQuery, OutlookSearchResult } from '../src/server/outlookSearch.ts';

/** 启动带注入搜索实现的被测应用（不调用真实 Outlook COM） */
async function startApp(outlookSearch: (q: OutlookSearchQuery) => Promise<OutlookSearchResult>) {
  const app = createApp({ outlookSearch });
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

describe('邮件搜索 API /api/mail/search', () => {
  const closers: Array<() => Promise<void>> = [];
  afterEach(async () => {
    for (const close of closers.splice(0).reverse()) await close();
  });

  it('把关键词与天数传给搜索实现并返回邮件列表', async () => {
    const queries: OutlookSearchQuery[] = [];
    const app = await startApp(async (q) => {
      queries.push(q);
      return {
        ok: true,
        emails: [
          { date: '2026-12-10 09:00', from: '李四', subject: '回复: 排期', body: '推迟到 1 月中', source: '收件箱' },
        ],
      };
    });
    closers.push(app.close);

    const res = await fetch(`${app.baseUrl}/api/mail/search`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ keywords: [' 排期 ', '延期', ''], days: 30 }),
    });
    expect(res.status).toBe(200);
    const body = (await res.json()) as OutlookSearchResult;
    expect(body.ok).toBe(true);
    expect(body.emails).toHaveLength(1);
    expect(queries[0]).toEqual({ keywords: ['排期', '延期'], days: 30, maxResults: 10 });
  });

  it('关键词为空时返回 400 中文错误，不调用搜索实现', async () => {
    let called = false;
    const app = await startApp(async () => {
      called = true;
      return { ok: true, emails: [] };
    });
    closers.push(app.close);

    const res = await fetch(`${app.baseUrl}/api/mail/search`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ keywords: ['  ', ''], days: 30 }),
    });
    expect(res.status).toBe(400);
    expect(((await res.json()) as { error: string }).error).toContain('关键词');
    expect(called).toBe(false);
  });

  it('天数不合法时返回 400；缺省时默认 30 天', async () => {
    const queries: OutlookSearchQuery[] = [];
    const app = await startApp(async (q) => {
      queries.push(q);
      return { ok: true, emails: [] };
    });
    closers.push(app.close);

    const bad = await fetch(`${app.baseUrl}/api/mail/search`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ keywords: ['排期'], days: 0 }),
    });
    expect(bad.status).toBe(400);

    const good = await fetch(`${app.baseUrl}/api/mail/search`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ keywords: ['排期'] }),
    });
    expect(good.status).toBe(200);
    expect(queries[0].days).toBe(30);
  });

  it('Outlook 不可用时把 ok:false 与错误信息返回给前端', async () => {
    const app = await startApp(async () => ({
      ok: false,
      error: '未检测到正在运行的经典版 Outlook，请先打开桌面版 Outlook。',
    }));
    closers.push(app.close);

    const res = await fetch(`${app.baseUrl}/api/mail/search`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ keywords: ['排期'], days: 30 }),
    });
    expect(res.status).toBe(200);
    const body = (await res.json()) as OutlookSearchResult;
    expect(body.ok).toBe(false);
    expect(body.error).toContain('Outlook');
  });
});
