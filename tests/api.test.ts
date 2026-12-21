import { describe, it, expect, vi, afterEach } from 'vitest';
import { streamChat, fetchProviders, saveProviders, searchMail } from '../src/taskpane/api.ts';

/** 用文本分片拼出可被 streamChat 读取的 SSE 响应 */
function sseResponse(events: string[]): Response {
  const encoder = new TextEncoder();
  const body = new ReadableStream<Uint8Array>({
    start(controller) {
      for (const e of events) controller.enqueue(encoder.encode(e));
      controller.close();
    },
  });
  return new Response(body, { status: 200, headers: { 'Content-Type': 'text/event-stream' } });
}

/** 生成 JSON 响应 */
function jsonResponse(data: unknown, status = 200): Response {
  return new Response(JSON.stringify(data), {
    status,
    headers: { 'Content-Type': 'application/json' },
  });
}

describe('任务窗格 API 客户端', () => {
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it('streamChat 按增量回调并返回完整文本，请求体包含 providerId 与 messages', async () => {
    const fetchMock = vi.fn(async () =>
      sseResponse([
        'data: {"delta":"你"}\n\n',
        'data: {"delta":"好"}\n\n',
        'data: {"done":true}\n\n',
      ]),
    );
    vi.stubGlobal('fetch', fetchMock);

    const deltas: string[] = [];
    const messages = [{ role: 'user' as const, content: '打个招呼' }];
    const full = await streamChat({
      providerId: 'mock',
      messages,
      onDelta: (t) => deltas.push(t),
    });

    expect(full).toBe('你好');
    expect(deltas).toEqual(['你', '好']);

    expect(fetchMock).toHaveBeenCalledTimes(1);
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit];
    expect(url).toBe('/api/chat');
    expect(init.method).toBe('POST');
    expect(JSON.parse(String(init.body))).toEqual({ providerId: 'mock', messages });
  });

  it('streamChat 收到 truncated 事件时回调 onTruncated', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(async () =>
        sseResponse([
          'data: {"delta":"你"}\n\n',
          'data: {"truncated":true}\n\n',
          'data: {"done":true}\n\n',
        ]),
      ),
    );
    let truncated = false;
    const full = await streamChat({
      providerId: 'mock',
      messages: [{ role: 'user', content: 'hi' }],
      onDelta: () => {},
      onTruncated: () => {
        truncated = true;
      },
    });
    expect(full).toBe('你');
    expect(truncated).toBe(true);
  });

  it('streamChat 遇到流中的 error 事件时抛出中文错误', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => sseResponse(['data: {"error":"密钥无效"}\n\n'])),
    );
    await expect(
      streamChat({ providerId: 'mock', messages: [{ role: 'user', content: 'hi' }], onDelta: () => {} }),
    ).rejects.toThrow('密钥无效');
  });

  it('streamChat 遇到非 2xx 响应时抛出服务端返回的错误信息', async () => {
    vi.stubGlobal('fetch', vi.fn(async () => jsonResponse({ error: '未找到模型提供方：nope' }, 404)));
    await expect(
      streamChat({ providerId: 'nope', messages: [{ role: 'user', content: 'hi' }], onDelta: () => {} }),
    ).rejects.toThrow('未找到模型提供方：nope');
  });

  it('fetchProviders 解析服务端返回的列表', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(async () =>
        jsonResponse({
          providers: [
            { id: 'deepseek', name: 'DeepSeek', baseUrl: 'https://api.deepseek.com/v1', model: 'deepseek-chat', hasApiKey: true },
          ],
        }),
      ),
    );
    const list = await fetchProviders();
    expect(list).toHaveLength(1);
    expect(list[0].hasApiKey).toBe(true);
  });

  it('saveProviders 以 PUT 提交 providers 数组', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ providers: [] }));
    vi.stubGlobal('fetch', fetchMock);
    const input = [{ id: 'a', name: 'A', baseUrl: 'https://api.example.com/v1', model: 'm' }];
    await saveProviders(input);
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit];
    expect(url).toBe('/api/providers');
    expect(init.method).toBe('PUT');
    expect(JSON.parse(String(init.body))).toEqual({ providers: input });
  });

  it('searchMail 向 /api/mail/search 提交关键词与天数', async () => {
    const fetchMock = vi.fn(async () =>
      jsonResponse({
        ok: true,
        emails: [{ date: '2026-12-01 10:00', from: '张三', subject: '排期', body: '内容' }],
      }),
    );
    vi.stubGlobal('fetch', fetchMock);
    const result = await searchMail(['排期', '延期'], 30);
    expect(result.ok).toBe(true);
    expect(result.emails).toHaveLength(1);
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit];
    expect(url).toBe('/api/mail/search');
    expect(init.method).toBe('POST');
    expect(JSON.parse(String(init.body))).toEqual({ keywords: ['排期', '延期'], days: 30 });
  });

  it('searchMail 在服务端返回 4xx 时带回错误信息', async () => {
    vi.stubGlobal('fetch', vi.fn(async () => jsonResponse({ error: '请输入至少一个关键词' }, 400)));
    const result = await searchMail([], 30);
    expect(result.ok).toBe(false);
    expect(result.error).toContain('关键词');
  });
});
