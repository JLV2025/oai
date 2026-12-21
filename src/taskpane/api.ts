import type { ChatMessage, SafeProvider } from '../shared/types.ts';
import type { BackgroundEmail } from '../shared/background.ts';
import { readSseData } from '../shared/sse.ts';

/** 从非 2xx 响应中尽量读出服务端给出的中文错误信息 */
async function readError(resp: Response): Promise<string> {
  try {
    const body = (await resp.json()) as { error?: string };
    return body.error || `请求失败（HTTP ${resp.status}）`;
  } catch {
    return `请求失败（HTTP ${resp.status}）`;
  }
}

/** 获取已保存的模型提供方列表（服务端不会返回 API Key） */
export async function fetchProviders(): Promise<SafeProvider[]> {
  const resp = await fetch('/api/providers');
  if (!resp.ok) throw new Error(await readError(resp));
  const body = (await resp.json()) as { providers: SafeProvider[] };
  return body.providers;
}

/** 保存提供方时提交的字段：apiKey 留空表示沿用已保存的 Key */
export interface SaveProviderInput {
  id: string;
  name: string;
  baseUrl: string;
  model: string;
  apiKey?: string;
}

/** 保存全部提供方配置，返回保存后的安全列表 */
export async function saveProviders(providers: SaveProviderInput[]): Promise<SafeProvider[]> {
  const resp = await fetch('/api/providers', {
    method: 'PUT',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ providers }),
  });
  if (!resp.ok) throw new Error(await readError(resp));
  const body = (await resp.json()) as { providers: SafeProvider[] };
  return body.providers;
}

/** 测试某个提供方的连通性 */
export async function testProviderConnection(
  provider: SaveProviderInput,
): Promise<{ ok: boolean; error?: string }> {
  const resp = await fetch('/api/providers/test', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ provider }),
  });
  if (!resp.ok) {
    return { ok: false, error: await readError(resp) };
  }
  return (await resp.json()) as { ok: boolean; error?: string };
}

/** 流式对话的参数 */
export interface StreamChatOptions {
  /** 选择哪个提供方（对应 /api/providers 中的 id） */
  providerId: string;
  /** 发给模型的完整消息列表 */
  messages: ChatMessage[];
  /** 可选的取消信号（用户点“停止”或组件卸载时使用） */
  signal?: AbortSignal;
  /** 每收到一段增量文本就回调一次 */
  onDelta: (text: string) => void;
  /** 当模型输出因长度上限被截断时回调（结果可能不完整） */
  onTruncated?: () => void;
}

/** 邮件搜索结果（与 /api/mail/search 返回结构一致） */
export interface MailSearchResult {
  ok: boolean;
  emails?: BackgroundEmail[];
  error?: string;
}

/**
 * 让本机服务通过经典版 Outlook COM 搜索近期邮件。
 * 即使搜索失败（如 Outlook 没开）也返回结构化结果而不是抛错，便于界面直接提示。
 */
export async function searchMail(keywords: string[], days: number): Promise<MailSearchResult> {
  const resp = await fetch('/api/mail/search', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ keywords, days }),
  });
  if (!resp.ok) {
    return { ok: false, error: await readError(resp) };
  }
  return (await resp.json()) as MailSearchResult;
}

/**
 * 发起流式对话。
 * 返回模型输出的完整文本；出错时抛出带中文说明的 Error。
 */
export async function streamChat(options: StreamChatOptions): Promise<string> {
  const resp = await fetch('/api/chat', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ providerId: options.providerId, messages: options.messages }),
    signal: options.signal,
  });
  if (!resp.ok || !resp.body) {
    throw new Error(await readError(resp));
  }

  let full = '';
  for await (const data of readSseData(resp.body)) {
    let event: { delta?: string; done?: boolean; error?: string; truncated?: boolean };
    try {
      event = JSON.parse(data) as {
        delta?: string;
        done?: boolean;
        error?: string;
        truncated?: boolean;
      };
    } catch {
      continue;
    }
    if (event.error) throw new Error(event.error);
    if (event.truncated) {
      options.onTruncated?.();
      continue;
    }
    if (event.done) break;
    if (typeof event.delta === 'string' && event.delta.length > 0) {
      full += event.delta;
      options.onDelta(event.delta);
    }
  }
  return full;
}
