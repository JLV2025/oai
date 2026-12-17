import { useEffect, useRef, useState } from 'react';
import type { ChatMessage, SafeProvider } from '../../shared/types.ts';
import {
  buildActionItemsMessages,
  buildReplyMessages,
  buildSummarizeMessages,
  buildSystemPrompt,
  type EmailContext,
} from '../../shared/email.ts';
import { displayReplyDraft, getOutlookMode, readEmailContext } from '../../office/outlook.ts';
import { streamChat } from '../api.ts';

/** 对话区里的一条消息；error 为 true 表示这是错误提示（红色显示） */
interface UiMessage {
  role: 'user' | 'assistant';
  content: string;
  error?: boolean;
  /** kind=reply 表示这条是「生成回复」草稿，可一键填入 Outlook 回复窗 */
  kind?: 'reply';
}

/** 阅读模式下的快捷动作 */
type QuickAction = 'summarize' | 'actionItems' | 'reply';

/** 快捷动作在对话区里显示的用户气泡文字 */
const QUICK_ACTION_LABELS: Record<QuickAction, string> = {
  summarize: '总结这封邮件',
  actionItems: '提取这封邮件的待办',
  reply: '帮我生成回复',
};

/** 对话面板：邮件上下文条、快捷动作、模型下拉、消息列表、输入框与流式回复 */
export function ChatPanel(props: {
  providers: SafeProvider[];
  providerId: string;
  onProviderChange: (id: string) => void;
  onOpenSettings: () => void;
}) {
  const { providers, providerId, onProviderChange, onOpenSettings } = props;
  const [outlookMode] = useState(() => getOutlookMode());
  const [emailCtx, setEmailCtx] = useState<EmailContext | null>(null);
  const [ctxLoading, setCtxLoading] = useState(outlookMode === 'read');
  const [ctxError, setCtxError] = useState('');
  const [messages, setMessages] = useState<UiMessage[]>([]);
  const [input, setInput] = useState('');
  const [streaming, setStreaming] = useState(false);
  const [replyStatus, setReplyStatus] = useState('');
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

  // 阅读模式下进入任务窗格时自动读取当前邮件上下文
  useEffect(() => {
    if (outlookMode !== 'read') return;
    let cancelled = false;
    readEmailContext()
      .then((ctx) => {
        if (!cancelled) setEmailCtx(ctx);
      })
      .catch((err: unknown) => {
        if (!cancelled) setCtxError(err instanceof Error ? err.message : String(err));
      })
      .finally(() => {
        if (!cancelled) setCtxLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, [outlookMode]);

  const selectedProvider = providers.find((p) => p.id === providerId);

  /**
   * 追加上一条助手消息并流式接收回复。
   * 返回模型输出的完整文本；出错时在对话区显示错误气泡并返回空字符串。
   */
  async function streamAssistant(apiMessages: ChatMessage[], kind?: 'reply'): Promise<string> {
    if (!selectedProvider) return '';
    const controller = new AbortController();
    abortRef.current = controller;
    setStreaming(true);
    setReplyStatus('');
    setMessages((prev) => [...prev, { role: 'assistant', content: '', kind }]);

    let full = '';
    try {
      full = await streamChat({
        providerId: selectedProvider.id,
        messages: apiMessages,
        signal: controller.signal,
        onDelta: (delta) => {
          full += delta;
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
      return full;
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
      return '';
    } finally {
      setStreaming(false);
      abortRef.current = null;
    }
  }

  /** 发送普通对话消息（附带当前邮件上下文作为系统提示） */
  async function handleSend() {
    const text = input.trim();
    if (!text || streaming || !selectedProvider) return;

    const userMessage: UiMessage = { role: 'user', content: text };
    const nextMessages = [...messages, userMessage];
    setMessages(nextMessages);
    setInput('');

    // 只把成功对话的消息发给模型（跳过错误提示）
    const history = nextMessages
      .filter((m) => !m.error)
      .map((m) => ({ role: m.role, content: m.content }) as ChatMessage);
    await streamAssistant([
      { role: 'system', content: buildSystemPrompt(emailCtx ?? undefined) },
      ...history,
    ]);
  }

  /** 执行阅读模式快捷动作：总结 / 提取待办 / 生成回复 */
  async function runQuickAction(action: QuickAction) {
    if (streaming || !selectedProvider || !emailCtx) return;
    const extraInstruction = input.trim();
    let apiMessages: ChatMessage[];
    if (action === 'summarize') {
      apiMessages = buildSummarizeMessages(emailCtx);
    } else if (action === 'actionItems') {
      apiMessages = buildActionItemsMessages(emailCtx);
    } else {
      apiMessages = buildReplyMessages(emailCtx, extraInstruction || undefined);
      if (extraInstruction) setInput('');
    }
    setMessages((prev) => [...prev, { role: 'user', content: QUICK_ACTION_LABELS[action] }]);
    await streamAssistant(apiMessages, action === 'reply' ? 'reply' : undefined);
  }

  /** 把生成的回复草稿填入 Outlook 回复窗 */
  async function applyReply(draft: string) {
    setReplyStatus('');
    try {
      await displayReplyDraft(draft);
      setReplyStatus('已打开回复窗，请在回复窗里检查后发送。');
    } catch (err) {
      setReplyStatus(`无法打开回复窗：${err instanceof Error ? err.message : String(err)}`);
    }
  }

  /** 停止当前生成 */
  function handleStop() {
    abortRef.current?.abort();
  }

  return (
    <section className="panel chat-panel">
      {outlookMode === 'read' && (
        <div className="mail-context">
          {ctxLoading ? (
            <span className="hint">正在读取当前邮件…</span>
          ) : emailCtx ? (
            <>
              <div className="mail-subject" title={emailCtx.subject}>
                {emailCtx.subject || '（无主题）'}
              </div>
              <div className="mail-meta">
                {emailCtx.from}
                {emailCtx.to.length > 0 ? ` → ${emailCtx.to.join('；')}` : ''}
              </div>
            </>
          ) : (
            <span className="status error">{ctxError || '未能读取当前邮件'}</span>
          )}
        </div>
      )}

      {outlookMode === 'read' && (
        <div className="quick-actions">
          <button
            type="button"
            className="btn btn-chip"
            disabled={streaming || !emailCtx || !selectedProvider}
            onClick={() => void runQuickAction('summarize')}
          >
            总结邮件
          </button>
          <button
            type="button"
            className="btn btn-chip"
            disabled={streaming || !emailCtx || !selectedProvider}
            onClick={() => void runQuickAction('actionItems')}
          >
            提取待办
          </button>
          <button
            type="button"
            className="btn btn-chip"
            disabled={streaming || !emailCtx || !selectedProvider}
            onClick={() => void runQuickAction('reply')}
            title="输入框里有文字时会作为回复的额外要求"
          >
            生成回复
          </button>
        </div>
      )}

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
              : outlookMode === 'read'
                ? '可以直接用上方快捷按钮处理当前邮件，也可以在下方输入问题。'
                : outlookMode === 'compose'
                  ? '撰写模式的功能将在下一步接入；现在也可以先普通对话。'
                  : '在下方输入内容开始对话。'}
          </p>
        )}
        {messages.map((m, index) => (
          <div key={index} className={`bubble-row ${m.role}`}>
            <div className={`bubble ${m.role}${m.error ? ' error' : ''}`}>
              {m.content || (streaming && index === messages.length - 1 ? '正在思考…' : '')}
            </div>
            {m.kind === 'reply' && m.content && !m.error && (
              <button
                type="button"
                className="btn btn-chip"
                disabled={streaming}
                onClick={() => void applyReply(m.content)}
              >
                填入回复草稿
              </button>
            )}
          </div>
        ))}
        {replyStatus && <p className="status">{replyStatus}</p>}
      </div>

      <div className="composer">
        <textarea
          value={input}
          onChange={(e) => setInput(e.target.value)}
          placeholder="输入消息，Ctrl+Enter 发送；生成回复时可在此写额外要求"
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
