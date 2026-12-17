import { useEffect, useRef, useState } from 'react';
import type { ChatMessage, SafeProvider } from '../../shared/types.ts';
import {
  buildActionItemsMessages,
  buildReplyMessages,
  buildSummarizeMessages,
  buildSystemPrompt,
  stripQuotedHistory,
  type EmailContext,
} from '../../shared/email.ts';
import {
  buildDraftMessages,
  buildEditMessages,
  cleanEditResponse,
  parseDraftResponse,
  EDIT_ACTION_LABELS,
  MAX_EDIT_CHARS,
  type ComposeContext,
  type EditAction,
} from '../../shared/compose.ts';
import {
  applyDraftToMail,
  displayReplyDraft,
  readComposeContext,
  readEmailContext,
  replaceBodyText,
  replaceSelectedText,
  type OutlookMode,
} from '../../office/outlook.ts';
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

/** 撰写模式下等待用户确认「应用」的修改 */
type PendingApply =
  | { type: 'draft'; subject: string; body: string; warning?: string }
  | {
      type: 'edit';
      target: 'selection' | 'body';
      text: string;
      action: EditAction;
      warning?: string;
    };

/** 对话面板：邮件上下文条、快捷动作、模型下拉、消息列表、输入框与流式回复 */
export function ChatPanel(props: {
  providers: SafeProvider[];
  providerId: string;
  onProviderChange: (id: string) => void;
  onOpenSettings: () => void;
  /** 当前 Outlook 模式（由 App 在 Office.onReady 之后判断并随 ItemChanged 更新） */
  outlookMode: OutlookMode;
  /** 当前邮件版本号；每次切换邮件/手动刷新时递增，触发重新读取并清空旧对话 */
  itemVersion: number;
  /** 手动重新读取当前邮件 */
  onRefreshEmail: () => void;
}) {
  const {
    providers,
    providerId,
    onProviderChange,
    onOpenSettings,
    outlookMode,
    itemVersion,
    onRefreshEmail,
  } = props;
  const [emailCtx, setEmailCtx] = useState<EmailContext | null>(null);
  const [ctxLoading, setCtxLoading] = useState(outlookMode === 'read');
  const [ctxError, setCtxError] = useState('');
  const [ignoreQuotes, setIgnoreQuotes] = useState(false);
  const [messages, setMessages] = useState<UiMessage[]>([]);
  const [input, setInput] = useState('');
  const [streaming, setStreaming] = useState(false);
  const [replyStatus, setReplyStatus] = useState('');
  const [composeCtx, setComposeCtx] = useState<ComposeContext | null>(null);
  const [pendingApply, setPendingApply] = useState<PendingApply | null>(null);
  const [composeHint, setComposeHint] = useState('');
  const [applyStatus, setApplyStatus] = useState('');
  const abortRef = useRef<AbortController | null>(null);
  const listRef = useRef<HTMLDivElement>(null);

  // 新消息或预览出现时自动滚动到底部
  useEffect(() => {
    const el = listRef.current;
    if (el) el.scrollTop = el.scrollHeight;
  }, [messages, pendingApply]);

  // 组件卸载时中止进行中的请求
  useEffect(() => {
    return () => abortRef.current?.abort();
  }, []);

  // 邮件切换（ItemChanged / 手动刷新）或宿主模式变化时：中止旧请求、清空旧对话、重新读取当前邮件
  useEffect(() => {
    abortRef.current?.abort();
    setMessages([]);
    setPendingApply(null);
    setReplyStatus('');
    setApplyStatus('');
    setComposeHint('');

    if (outlookMode === 'read') {
      let cancelled = false;
      setCtxLoading(true);
      setEmailCtx(null);
      setCtxError('');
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
    }

    if (outlookMode === 'compose') {
      // 撰写模式先读取一次主题/收件人用于展示（选区在操作时再取最新值）
      let cancelled = false;
      setComposeCtx(null);
      readComposeContext()
        .then((ctx) => {
          if (!cancelled) setComposeCtx(ctx);
        })
        .catch(() => undefined);
      return () => {
        cancelled = true;
      };
    }
    return undefined;
  }, [outlookMode, itemVersion]);

  const selectedProvider = providers.find((p) => p.id === providerId);

  // 根据“忽略引用历史”开关生成实际发给模型的邮件上下文
  const effectiveEmail: EmailContext | null = emailCtx
    ? ignoreQuotes
      ? { ...emailCtx, body: stripQuotedHistory(emailCtx.body) }
      : emailCtx
    : null;

  /**
   * 追加上一条助手消息并流式接收回复。
   * 返回模型输出的完整文本；出错时在对话区显示错误气泡并返回空字符串。
   * onTruncated 在模型输出因长度上限被截断时调用。
   */
  async function streamAssistant(
    apiMessages: ChatMessage[],
    kind?: 'reply',
    onTruncated?: () => void,
  ): Promise<string> {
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
          setMessages((prev) => {
            const copy = [...prev];
            const last = copy[copy.length - 1];
            if (last && last.role === 'assistant') {
              copy[copy.length - 1] = { ...last, content: last.content + delta };
            }
            return copy;
          });
        },
        onTruncated,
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
      { role: 'system', content: buildSystemPrompt(effectiveEmail ?? undefined) },
      ...history,
    ]);
  }

  /** 执行阅读模式快捷动作：总结 / 提取待办 / 生成回复 */
  async function runQuickAction(action: QuickAction) {
    if (streaming || !selectedProvider || !effectiveEmail) return;
    const extraInstruction = input.trim();
    let apiMessages: ChatMessage[];
    if (action === 'summarize') {
      apiMessages = buildSummarizeMessages(effectiveEmail);
    } else if (action === 'actionItems') {
      apiMessages = buildActionItemsMessages(effectiveEmail);
    } else {
      apiMessages = buildReplyMessages(effectiveEmail, extraInstruction || undefined);
      if (extraInstruction) setInput('');
    }
    setMessages((prev) => [...prev, { role: 'user', content: QUICK_ACTION_LABELS[action] }]);
    await streamAssistant(apiMessages, action === 'reply' ? 'reply' : undefined);
  }

  /** 撰写模式：按输入框里的要求起草邮件（主题 + 正文），生成预览等待确认 */
  async function runDraft() {
    if (streaming || !selectedProvider) return;
    const instruction = input.trim();
    if (!instruction) {
      setComposeHint('请先在下方输入框写一句邮件要求，例如“通知同事周五停电检修”。');
      return;
    }
    setComposeHint('');
    setPendingApply(null);
    setApplyStatus('');
    setMessages((prev) => [...prev, { role: 'user', content: `起草邮件：${instruction}` }]);
    setInput('');
    let truncated = false;
    const result = await streamAssistant(buildDraftMessages(instruction), undefined, () => {
      truncated = true;
    });
    if (!result) return;
    const parsed = parseDraftResponse(result);
    if (parsed) {
      setPendingApply({
        type: 'draft',
        subject: parsed.subject,
        body: parsed.body,
        warning: truncated
          ? '模型输出达到长度上限，结果可能不完整，请检查后再决定是否应用。'
          : undefined,
      });
    } else {
      setComposeHint('未能从回复中解析出“主题/正文”格式，可直接复制上面的内容。');
    }
  }

  /** 撰写模式：润色/改写/扩写/缩短/翻译，优先作用于选中的文字，否则作用于全文 */
  async function runEdit(action: EditAction) {
    if (streaming || !selectedProvider) return;
    let ctx: ComposeContext;
    try {
      ctx = await readComposeContext();
      setComposeCtx(ctx);
    } catch (err) {
      setComposeHint(`读取邮件内容失败：${err instanceof Error ? err.message : String(err)}`);
      return;
    }
    const useSelection = ctx.selectedText.trim().length > 0;
    const sourceText = useSelection ? ctx.selectedText : ctx.body;
    if (!sourceText.trim()) {
      setComposeHint('当前邮件没有正文内容，无法处理。');
      return;
    }
    // 全文过长时拒绝处理，避免模型输出被截断后把残缺内容写回整篇正文
    if (!useSelection && sourceText.length > MAX_EDIT_CHARS) {
      setComposeHint(
        `正文较长（${sourceText.length} 字），为避免结果被截断，请先选中要处理的段落再点「${EDIT_ACTION_LABELS[action]}」。`,
      );
      return;
    }
    const extra = input.trim() || undefined;
    setComposeHint('');
    setPendingApply(null);
    setApplyStatus('');
    if (extra) setInput('');
    const targetLabel = useSelection ? '选中文字' : '正文';
    setMessages((prev) => [
      ...prev,
      {
        role: 'user',
        content: `${EDIT_ACTION_LABELS[action]}（${targetLabel}）${extra ? `：${extra}` : ''}`,
      },
    ]);
    let truncated = false;
    const result = await streamAssistant(
      buildEditMessages(action, sourceText, extra),
      undefined,
      () => {
        truncated = true;
      },
    );
    if (!result) return;
    const cleaned = cleanEditResponse(result);
    if (cleaned) {
      setPendingApply({
        type: 'edit',
        target: useSelection ? 'selection' : 'body',
        text: cleaned,
        action,
        warning: truncated
          ? '模型输出达到长度上限，结果可能不完整，请检查后再决定是否应用。'
          : undefined,
      });
    } else {
      setComposeHint('模型返回了空内容，请重试。');
    }
  }

  /** 把预览中的邮件草稿或修改写回 Outlook（用户点「应用到邮件」后才执行） */
  async function applyPending() {
    if (!pendingApply) return;
    setApplyStatus('');
    try {
      if (pendingApply.type === 'draft') {
        await applyDraftToMail({ subject: pendingApply.subject, body: pendingApply.body });
        setApplyStatus('已写入邮件主题和正文（可在 Outlook 中按 Ctrl+Z 尝试撤销）。');
      } else if (pendingApply.target === 'selection') {
        await replaceSelectedText(pendingApply.text);
        setApplyStatus('已替换选中的文字（可在 Outlook 中按 Ctrl+Z 尝试撤销）。');
      } else {
        await replaceBodyText(pendingApply.text);
        setApplyStatus('已替换邮件正文（可在 Outlook 中按 Ctrl+Z 尝试撤销）。');
      }
      setPendingApply(null);
      // 写回后刷新上下文展示（主题/选区可能已变化）
      readComposeContext()
        .then((ctx) => setComposeCtx(ctx))
        .catch(() => undefined);
    } catch (err) {
      setApplyStatus(`写入失败：${err instanceof Error ? err.message : String(err)}`);
    }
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
              <div className="mail-subject-row">
                <div className="mail-subject" title={emailCtx.subject}>
                  {emailCtx.subject || '（无主题）'}
                </div>
                <button
                  type="button"
                  className="btn btn-link refresh-btn"
                  onClick={onRefreshEmail}
                  disabled={streaming}
                  title="重新读取当前邮件"
                >
                  刷新
                </button>
              </div>
              <div className="mail-meta">
                {emailCtx.from}
                {emailCtx.to.length > 0 ? ` → ${emailCtx.to.join('；')}` : ''}
              </div>
              <label className="checkbox-row">
                <input
                  type="checkbox"
                  checked={ignoreQuotes}
                  onChange={(e) => setIgnoreQuotes(e.target.checked)}
                />
                忽略引用的历史邮件
              </label>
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

      {outlookMode === 'compose' && (
        <div className="mail-context">
          {composeCtx ? (
            <>
              <div className="mail-subject-row">
                <div className="mail-subject" title={composeCtx.subject}>
                  {composeCtx.subject || '（无主题）'}
                </div>
                <button
                  type="button"
                  className="btn btn-link refresh-btn"
                  onClick={onRefreshEmail}
                  disabled={streaming}
                  title="重新读取当前邮件"
                >
                  刷新
                </button>
              </div>
              <div className="mail-meta">
                {composeCtx.to.length > 0 ? `收件人：${composeCtx.to.join('；')}` : '尚未填写收件人'}
                {composeCtx.selectedText ? ' · 已选中正文文字' : ''}
              </div>
            </>
          ) : (
            <span className="hint">撰写模式：可起草邮件或修改正文</span>
          )}
        </div>
      )}

      {outlookMode === 'compose' && (
        <div className="quick-actions">
          <button
            type="button"
            className="btn btn-chip"
            disabled={streaming || !selectedProvider}
            onClick={() => void runDraft()}
            title="先在输入框写一句要求，再点这里起草"
          >
            起草邮件
          </button>
          {(Object.keys(EDIT_ACTION_LABELS) as EditAction[]).map((action) => (
            <button
              key={action}
              type="button"
              className="btn btn-chip"
              disabled={streaming || !selectedProvider}
              onClick={() => void runEdit(action)}
              title={
                action === 'translate'
                  ? '中英互译：中文译英文，其他语言译简体中文'
                  : '有选区时处理选中文字，无选区时处理全文'
              }
            >
              {EDIT_ACTION_LABELS[action]}
            </button>
          ))}
        </div>
      )}

      {composeHint && <p className="status error">{composeHint}</p>}
      {applyStatus && <p className="status">{applyStatus}</p>}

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
                  ? '撰写模式：可点上方快捷按钮修改邮件，或在下方写一句要求后点「起草邮件」。'
                  : '在下方输入内容开始对话。'}
          </p>
        )}
        {messages.map((m, index) => (
          <div key={index} className={`bubble-row ${m.role}`}>
            <div className={`bubble ${m.role}${m.error ? ' error' : ''}`}>
              {m.content ||
                (m.role === 'assistant'
                  ? streaming && index === messages.length - 1
                    ? '正在思考…'
                    : '（已停止或没有返回内容）'
                  : '')}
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

        {pendingApply && (
          <div className="preview-card">
            <div className="preview-title">
              {pendingApply.type === 'draft'
                ? '邮件草稿预览'
                : pendingApply.target === 'selection'
                  ? `选中文字（${EDIT_ACTION_LABELS[pendingApply.action]}）预览`
                  : `正文（${EDIT_ACTION_LABELS[pendingApply.action]}）预览`}
            </div>
            {pendingApply.type === 'draft' ? (
              <>
                <div className="preview-label">主题：{pendingApply.subject}</div>
                <div className="preview-body">{pendingApply.body}</div>
              </>
            ) : (
              <div className="preview-body">{pendingApply.text}</div>
            )}
            {pendingApply.warning && <p className="status error">{pendingApply.warning}</p>}
            <div className="preview-actions">
              <button
                type="button"
                className="btn btn-primary"
                disabled={streaming}
                onClick={() => void applyPending()}
              >
                应用到邮件
              </button>
              <button
                type="button"
                className="btn"
                disabled={streaming}
                onClick={() => setPendingApply(null)}
              >
                取消
              </button>
            </div>
          </div>
        )}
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
