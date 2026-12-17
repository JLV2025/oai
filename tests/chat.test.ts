import { describe, it, expect, afterEach } from 'vitest';
import http from 'node:http';
import type { AddressInfo } from 'node:net';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createApp } from '../src/server/app.ts';
import { saveProviders } from '../src/server/providers.ts';

/** 启动一个模拟的 OpenAI 兼容上游服务，记录收到的请求体以便断言 */
async function startMockUpstream(options: { failWith?: number; finishLength?: boolean } = {}) {
  const requests: Array<{ path: string; auth?: string; body: any }> = [];
  const server = http.createServer((req, res) => {
    let raw = '';
    req.on('data', (c) => (raw += c));
    req.on('end', () => {
      const body = raw ? JSON.parse(raw) : {};
      requests.push({ path: req.url ?? '', auth: req.headers.authorization, body });

      if (options.failWith) {
        res.writeHead(options.failWith, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ error: { message: 'invalid api key' } }));
        return;
      }

      if (body.stream) {
        res.writeHead(200, { 'Content-Type': 'text/event-stream; charset=utf-8' });
        const chunks = ['你', '好'];
        for (const text of chunks) {
          res.write(`data: ${JSON.stringify({ choices: [{ delta: { content: text } }] })}\n\n`);
        }
        if (options.finishLength) {
          // 模拟模型输出触达长度上限：finish_reason 为 length
          res.write(
            `data: ${JSON.stringify({ choices: [{ delta: {}, finish_reason: 'length' }] })}\n\n`,
          );
        }
        res.write('data: [DONE]\n\n');
        res.end();
      } else {
        res.writeHead(200, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ choices: [{ message: { content: 'pong' } }] }));
      }
    });
  });
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  const { port } = server.address() as AddressInfo;
  return {
    baseUrl: `http://127.0.0.1:${port}/v1`,
    requests,
    close: () => new Promise<void>((resolve, reject) => server.close((err) => (err ? reject(err) : resolve()))),
  };
}

/** 启动被测应用（HTTP，随机端口） */
async function startApp(providersPath: string) {
  const app = createApp({ providersPath });
  const server = http.createServer(app);
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  const { port } = server.address() as AddressInfo;
  return {
    baseUrl: `http://127.0.0.1:${port}`,
    close: () => new Promise<void>((resolve, reject) => server.close((err) => (err ? reject(err) : resolve()))),
  };
}

/** 把响应的 SSE 文本拆成解析后的 JSON 事件数组 */
function parseEvents(text: string): any[] {
  return text
    .split('\n\n')
    .filter((block) => block.startsWith('data:'))
    .map((block) => JSON.parse(block.slice(5).trim()));
}

describe('模型代理 API', () => {
  const cleanups: Array<() => Promise<void>> = [];

  afterEach(async () => {
    for (const fn of cleanups.splice(0).reverse()) await fn();
  });

  /** 准备临时配置 + 模拟上游，返回应用与上游记录 */
  async function setup(options: { failWith?: number; finishLength?: boolean } = {}) {
    const dir = await mkdtemp(join(tmpdir(), 'oai-chat-'));
    cleanups.push(() => rm(dir, { recursive: true, force: true }));
    const providersPath = join(dir, 'providers.json');
    const upstream = await startMockUpstream(options);
    cleanups.push(upstream.close);
    await saveProviders(providersPath, [
      { id: 'mock', name: '模拟模型', baseUrl: upstream.baseUrl, model: 'mock-model', apiKey: 'test-key' },
    ]);
    const app = await startApp(providersPath);
    cleanups.push(app.close);
    return { app, upstream, providersPath };
  }

  it('POST /api/chat 转发到上游并把流式增量整理为统一 SSE 事件', async () => {
    const { app, upstream } = await setup();
    const res = await fetch(`${app.baseUrl}/api/chat`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        providerId: 'mock',
        messages: [{ role: 'user', content: '你好' }],
      }),
    });
    expect(res.status).toBe(200);
    expect(res.headers.get('content-type')).toContain('text/event-stream');
    const events = parseEvents(await res.text());
    expect(events).toEqual([
      { delta: '你' },
      { delta: '好' },
      { done: true },
    ]);

    // 上游应收到正确的模型、流式标记与鉴权头
    expect(upstream.requests).toHaveLength(1);
    expect(upstream.requests[0].path).toBe('/v1/chat/completions');
    expect(upstream.requests[0].auth).toBe('Bearer test-key');
    expect(upstream.requests[0].body.model).toBe('mock-model');
    expect(upstream.requests[0].body.stream).toBe(true);
  });

  it('上游因长度上限截断输出时，在 done 之前发送 truncated 事件', async () => {
    const { app } = await setup({ finishLength: true });
    const res = await fetch(`${app.baseUrl}/api/chat`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ providerId: 'mock', messages: [{ role: 'user', content: '你好' }] }),
    });
    expect(res.status).toBe(200);
    const events = parseEvents(await res.text());
    expect(events).toEqual([
      { delta: '你' },
      { delta: '好' },
      { truncated: true },
      { done: true },
    ]);
  });

  it('未知的提供方返回 404 中文错误', async () => {
    const { app } = await setup();
    const res = await fetch(`${app.baseUrl}/api/chat`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ providerId: 'nope', messages: [{ role: 'user', content: 'hi' }] }),
    });
    expect(res.status).toBe(404);
    const body = (await res.json()) as { error: string };
    expect(body.error).toContain('提供方');
  });

  it('消息为空时返回 400', async () => {
    const { app } = await setup();
    const res = await fetch(`${app.baseUrl}/api/chat`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ providerId: 'mock', messages: [] }),
    });
    expect(res.status).toBe(400);
  });

  it('上游返回 401 时向客户端返回 502 并带上上游错误信息', async () => {
    const { app } = await setup({ failWith: 401 });
    const res = await fetch(`${app.baseUrl}/api/chat`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ providerId: 'mock', messages: [{ role: 'user', content: 'hi' }] }),
    });
    expect(res.status).toBe(502);
    const body = (await res.json()) as { error: string };
    expect(body.error).toContain('401');
    expect(body.error).toContain('invalid api key');
  });

  it('POST /api/providers/test 用非流式请求测试连通性', async () => {
    const { app, upstream } = await setup();
    const res = await fetch(`${app.baseUrl}/api/providers/test`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ provider: { id: 'mock', name: '模拟模型', baseUrl: upstream.baseUrl, model: 'mock-model' } }),
    });
    expect(res.status).toBe(200);
    expect(await res.json()).toEqual({ ok: true });
    // 未传 apiKey 时应沿用已保存的 Key
    expect(upstream.requests[0].auth).toBe('Bearer test-key');
    expect(upstream.requests[0].body.stream).toBe(false);
  });
});
