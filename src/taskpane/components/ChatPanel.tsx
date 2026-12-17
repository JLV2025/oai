import { useEffect, useRef, useState } from 'react';
import type { SafeProvider } from '../../shared/types.ts';
import { streamChat } from '../api.ts';

/** 对话区里的一条消息；error 为 true 表示这条是错误提示（红色显示） */
interface UiMessage {
  role: 'user' | 'assistant';
  content: string;
  error?: boolean;
}

/** 发给模型的系统提示词（通用聊天版；邮件场景的提示词在后续任务中补充） */
const SYSTEM_PROMPT =
  '你是一个运行在用户本机 Outlook 里的中文办公 AI 助手。回答要准确、简洁、实用，默认使用简体中文。';

/** 对话面板：模型下拉、消息列表、输入框与流式回复 */
export function ChatPanel(props: {
  providers: SafeProvider[];
  providerId: string;
  onProviderChange: (id: string) => void;
  onOpenSettings: () => void;
}) {
  const { providers, providerId, onProviderChange, onOpenSettings } = props;
  const [messages, setMessages] = useState<UiMessage[]>([]);
  const [input, setInput] = useState('');
  const [streaming, setStreaming] = useState(false);
  const abortRef = useRef<AbortController | null>(null);
  const listRef = useRef<HTMLDivElement>(null);

  // 新消息出现时自动滚动到底部
  useEffect(() => {
    const el = listRef.current;
    if (el) el.scrollTop = el.scrollHeight;
  }, [messages]);

  // 组件卸载时中止进行中的请求
  useEffect(() => {
    return () => abortRef.current?.abort();
  }, []);

  const selectedProvider = providers.find((p) => p.id === providerId);

  /** 发送一条消息并流式接收回复 */
  async function handleSend() {
    const text = input.trim();
    if (!text || streaming) return;
    if (!selectedProvider) return;

    const userMessage: UiMessage = { role: 'user', content: text };
    const nextMessages = [...messages, userMessage];
    setMessages([...nextMessages, { role: 'assistant', content: '' }]);
    setInput('');
    setStreaming(true);

    const controller = new AbortController();
    abortRef.current = controller;

    // 只把成功对话的消息发给模型（跳过错误提示）
    const history = nextMessages
      .filter((m) => !m.error)
      .map((m) => ({ role: m.role, content: m.content }) as const);

    try {
      await streamChat({
        providerId: selectedProvider.id,
        messages: [{ role: 'system', content: SYSTEM_PROMPT }, ...history],
        signal: controller.signal,
        onDelta: (delta) => {
          setMessages((prev) => {
            const copy = [...prev];
            const last = copy[copy.length - 1];
            if (last && last.role === 'assistant') {
              copy[copy.length - 1] = { ...last, content: last.content + delta };
            }
            return copy;
          });
        },
      });
    } catch (err) {
      // 用户主动点击“停止”不算错误
      if (!(err instanceof Error && err.name === 'AbortError')) {
        const message = err instanceof Error ? err.message : String(err);
        setMessages((prev) => {
          const copy = [...prev];
          const last = copy[copy.length - 1];
          if (last && last.role === 'assistant' && last.content === '') {
            copy[copy.length - 1] = { role: 'assistant', content: `出错了：${message}`, error: true };
          } else {
            copy.push({ role: 'assistant', content: `出错了：${message}`, error: true });
          }
          return copy;
        });
      }
    } finally {
      setStreaming(false);
      abortRef.current = null;
    }
  }

  /** 停止当前生成 */
  function handleStop() {
    abortRef.current?.abort();
  }

  return (
    <section className="panel chat-panel">
      <div className="toolbar">
        {providers.length === 0 ? (
          <button type="button" className="btn btn-link" onClick={onOpenSettings}>
            还没有配置模型，去设置
          </button>
        ) : (
          <label className="provider-select">
            <span className="label">模型</span>
            <select
              value={providerId}
              onChange={(e) => onProviderChange(e.target.value)}
              disabled={streaming}
            >
              {providers.map((p) => (
                <option key={p.id} value={p.id}>
                  {p.name}
                </option>
              ))}
            </select>
          </label>
        )}
      </div>

      <div className="messages" ref={listRef}>
        {messages.length === 0 && (
          <p className="hint">
            {providers.length === 0
              ? '请先在「设置」中添加一个模型提供方（例如 DeepSeek 或本地 Ollama）。'
              : '在下方输入内容开始对话。'}
          </p>
        )}
        {messages.map((m, index) => (
          <div
            key={index}
            className={`bubble ${m.role}${m.error ? ' error' : ''}`}
          >
            {m.content || (streaming && index === messages.length - 1 ? '正在思考…' : '')}
          </div>
        ))}
      </div>

      <div className="composer">
        <textarea
          value={input}
          onChange={(e) => setInput(e.target.value)}
          placeholder="输入消息，Ctrl+Enter 发送"
          rows={3}
          disabled={streaming || !selectedProvider}
          onKeyDown={(e) => {
            if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
              e.preventDefault();
              void handleSend();
            }
          }}
        />
        <div className="composer-actions">
          {streaming ? (
            <button type="button" className="btn" onClick={handleStop}>
              停止
            </button>
          ) : (
            <button
              type="button"
              className="btn btn-primary"
              onClick={() => void handleSend()}
              disabled={!input.trim() || !selectedProvider}
            >
              发送
            </button>
          )}
        </div>
      </div>
    </section>
  );
}
