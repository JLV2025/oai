import type { Response } from 'express';
import type { ChatMessage, ProviderConfig } from '../shared/types.ts';
import { readSseData } from '../shared/sse.ts';

/** 把底层网络错误整理成中文提示 */
function describeFetchError(err: unknown): string {
  if (err instanceof Error) {
    if (err.name === 'TimeoutError') return '请求超时';
    return err.message;
  }
  return String(err);
}

/** 构造上游 chat completions 地址：去掉 baseUrl 末尾斜杠后追加 /chat/completions */
export function buildChatCompletionsUrl(baseUrl: string): string {
  return `${baseUrl.replace(/\/+$/, '')}/chat/completions`;
}

/** 构造上游请求头：有 apiKey 时带上 Bearer 鉴权（本地 Ollama 可不需要） */
function buildHeaders(provider: ProviderConfig): Record<string, string> {
  const headers: Record<string, string> = { 'Content-Type': 'application/json' };
  if (provider.apiKey && provider.apiKey.trim()) {
    headers.Authorization = `Bearer ${provider.apiKey.trim()}`;
  }
  return headers;
}

/** 从上游错误响应体里尽量提取人类可读的信息（不同厂商格式略有差异） */
async function readUpstreamError(resp: globalThis.Response): Promise<string> {
  const text = await resp.text().catch(() => '');
  try {
    const data = JSON.parse(text) as {
      error?: { message?: string } | string;
      message?: string;
    };
    if (typeof data.error === 'string') return data.error;
    if (data.error && typeof data.error === 'object' && data.error.message) return data.error.message;
    if (data.message) return data.message;
  } catch {
    // 不是 JSON 就退回截断后的原文
  }
  return text.slice(0, 300) || resp.statusText;
}

/** 测试提供方连通性：发一条只要 1 个 token 的非流式请求 */
export async function testProviderConnection(
  provider: ProviderConfig,
): Promise<{ ok: true } | { ok: false; error: string }> {
  try {
    const resp = await fetch(buildChatCompletionsUrl(provider.baseUrl), {
      method: 'POST',
      headers: buildHeaders(provider),
      body: JSON.stringify({
        model: provider.model,
        messages: [{ role: 'user', content: 'ping' }],
        max_tokens: 1,
        stream: false,
      }),
      signal: AbortSignal.timeout(20_000),
    });
    if (!resp.ok) {
      return { ok: false, error: `模型接口返回 ${resp.status}：${await readUpstreamError(resp)}` };
    }
    // 只关心状态码，不需要正文内容
    await resp.body?.cancel().catch(() => undefined);
    return { ok: true };
  } catch (err) {
    return { ok: false, error: `无法连接模型接口：${describeFetchError(err)}` };
  }
}

/**
 * 处理一次流式对话：调用上游 OpenAI 兼容接口，并把上游的 SSE 增量
 * 转换为前端统一的事件协议：
 *   data: {"delta":"文本"}   —— 增量文本
 *   data: {"error":"说明"}   —— 流中途出错
 *   data: {"done":true}      —— 正常结束
 * 连接失败或上游返回错误码时，直接以 JSON 错误响应（此时尚未开始 SSE）。
 */
export async function proxyChat(
  provider: ProviderConfig,
  messages: ChatMessage[],
  res: Response,
): Promise<void> {
  // 客户端关闭连接时中止上游请求，避免继续消耗模型额度
  const controller = new AbortController();
  res.on('close', () => controller.abort());

  let upstream: globalThis.Response;
  try {
    upstream = await fetch(buildChatCompletionsUrl(provider.baseUrl), {
      method: 'POST',
      headers: buildHeaders(provider),
      body: JSON.stringify({ model: provider.model, messages, stream: true }),
      signal: controller.signal,
    });
  } catch (err) {
    res.status(502).json({ error: `无法连接模型接口：${describeFetchError(err)}` });
    return;
  }

  if (!upstream.ok || !upstream.body) {
    const detail = await readUpstreamError(upstream);
    res.status(502).json({ error: `模型接口返回 ${upstream.status}：${detail}` });
    return;
  }

  // 上游已就绪，开始 SSE 响应
  res.status(200);
  res.setHeader('Content-Type', 'text/event-stream; charset=utf-8');
  res.setHeader('Cache-Control', 'no-cache, no-transform');
  res.setHeader('Connection', 'keep-alive');
  res.flushHeaders();

  try {
    // 上游因输出长度上限截断时会给出 finish_reason: "length"，需要提醒前端结果可能不完整
    let truncated = false;
    for await (const data of readSseData(upstream.body)) {
      if (data === '[DONE]') break;
      let parsed: {
        choices?: Array<{ delta?: { content?: unknown }; finish_reason?: unknown }>;
        error?: { message?: string } | string;
      };
      try {
        parsed = JSON.parse(data);
      } catch {
        continue; // 跳过无法解析的片段（例如厂商的自定义事件）
      }
      // 少数兼容接口会在流中返回 error 字段
      if (parsed.error) {
        const msg =
          typeof parsed.error === 'string' ? parsed.error : parsed.error.message ?? '模型接口返回错误';
        res.write(`data: ${JSON.stringify({ error: msg })}\n\n`);
        break;
      }
      const choice = parsed.choices?.[0];
      if (choice?.finish_reason === 'length') {
        truncated = true;
      }
      const delta = choice?.delta?.content;
      if (typeof delta === 'string' && delta.length > 0) {
        res.write(`data: ${JSON.stringify({ delta })}\n\n`);
      }
    }
    if (!res.writableEnded) {
      if (truncated) {
        res.write('data: {"truncated":true}\n\n');
      }
      res.write('data: {"done":true}\n\n');
      res.end();
    }
  } catch (err) {
    if (!res.writableEnded) {
      // 客户端主动取消时不必再写错误事件
      if ((err as Error).name !== 'AbortError') {
        res.write(`data: ${JSON.stringify({ error: `接收模型响应时出错：${describeFetchError(err)}` })}\n\n`);
      }
      res.end();
    }
  }
}
