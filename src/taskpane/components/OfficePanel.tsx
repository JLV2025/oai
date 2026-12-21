import { useEffect, useRef, useState, type ReactNode } from 'react';
import type { ChatMessage, SafeProvider } from '../../shared/types.ts';
import {
  buildEditMessages,
  cleanEditResponse,
  EDIT_ACTION_LABELS,
  MAX_EDIT_CHARS,
  type EditAction,
} from '../../shared/compose.ts';
import {
  buildWordDraftInsertMessages,
  buildWordSummaryMessages,
  buildWordSystemPrompt,
  type WordContext,
} from '../../shared/word.ts';
import {
  buildExcelAnalysisMessages,
  buildExcelCleanMessages,
  buildExcelExplainFormulaMessages,
  buildExcelFormulaMessages,
  buildExcelSystemPrompt,
  coerceCleanValues,
  collectExcelFormulas,
  extractExcelFormula,
  hasSelectionData,
  isExcelSelectionTruncated,
  MAX_EXCEL_COLS,
  MAX_EXCEL_ROWS,
  parseTsvResponse,
  type ExcelContext,
  type ExcelWriteValue,
} from '../../shared/excel.ts';
import {
  buildPptEditMessages,
  buildPptNewSlideMessages,
  buildPptSummarizeDeckMessages,
  buildPptSummarizeSlideMessages,
  buildPptSystemPrompt,
  parsePptNewSlideResponse,
  parsePptShapeEdits,
  selectPptEditTargets,
  type PowerPointContext,
} from '../../shared/powerpoint.ts';
import type { DocumentHostKind } from '../../office/host.ts';
import {
  insertWordTextAtCursor,
  readWordContext,
  replaceWordBody,
  replaceWordSelection,
} from '../../office/word.ts';
import {
  readExcelContext,
  writeExcelCleanResult,
  writeExcelFormula,
} from '../../office/excel.ts';
import {
  addPowerPointSlide,
  readPowerPointContext,
  readPresentationText,
  writePowerPointShapeTexts,
} from '../../office/powerpoint.ts';
import { streamChat } from '../api.ts';

/** 对话区里的一条消息；error 为 true 表示错误提示（红色显示） */
interface UiMessage {
  role: 'user' | 'assistant';
  content: string;
  error?: boolean;
}

/** 三个文档宿主之一读取到的上下文 */
type HostContext = WordContext | ExcelContext | PowerPointContext;

/** 等待用户确认「应用」的修改（每个宿主各自的写回形式） */
type PendingApply =
  | {
      kind: 'wordEdit';
      target: 'selection' | 'document';
      text: string;
      action: EditAction;
      warning?: string;
    }
  | { kind: 'wordInsert'; text: string; warning?: string }
  | { kind: 'excelFormula'; formula: string; targetCell: string; warning?: string }
  | { kind: 'excelClean'; values: ExcelWriteValue[][]; preview: string; warning?: string }
  | {
      kind: 'pptEdit';
      edits: Array<{ shapeId: string; name: string; text: string }>;
      action: EditAction;
      warning?: string;
    }
  | { kind: 'pptNewSlide'; title: string; bullets: string[]; warning?: string };

/** 模型输出被长度上限截断时显示在预览卡上的通用警告 */
const TRUNCATION_WARNING = '模型输出达到长度上限，结果可能不完整，请检查后再决定是否应用。';

/** 把未知异常转成可显示的文本 */
function errorMessage(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

/** 按宿主调用对应的上下文读取函数 */
function readContextForHost(host: DocumentHostKind): Promise<HostContext> {
  if (host === 'word') return readWordContext();
  if (host === 'excel') return readExcelContext();
  return readPowerPointContext();
}

/** 按宿主与当前上下文构造普通对话的系统提示词 */
function buildSystemPromptForHost(host: DocumentHostKind, ctx: HostContext | null): string {
  if (host === 'word') return buildWordSystemPrompt(ctx as WordContext | null);
  if (host === 'excel') return buildExcelSystemPrompt(ctx as ExcelContext | null);
  return buildPptSystemPrompt(ctx as PowerPointContext | null);
}

/** 各编辑动作按钮的悬停说明 */
function editActionTitle(action: EditAction, host: DocumentHostKind): string {
  if (action === 'translate') return '中英互译：中文译英文，其他语言译简体中文';
  if (action === 'proofread') return '只修正错别字、标点、语法与明显病句，不改变原意';
  if (action === 'moreFormal') return '改得更正式、专业';
  if (action === 'moreCasual') return '改得更口语、自然';
  if (host === 'word') return '有选区时处理选中文字，无选区时处理全文';
  if (host === 'powerpoint') return '选中文本框时只处理选中文本框，否则处理当前页全部文本';
  return '按选中内容处理';
}

/**
 * Word / Excel / PowerPoint 共用的任务窗格面板：
 * 上下文条、按宿主的快捷动作、流式对话、写回预览卡片与输入框。
 */
export function OfficePanel(props: {
  host: DocumentHostKind;
  providers: SafeProvider[];
  providerId: string;
  onProviderChange: (id: string) => void;
  onOpenSettings: () => void;
  /** 宿主内容版本号；每次手动刷新时递增，触发重新读取并清空旧对话 */
  itemVersion: number;
  /** 手动重新读取当前文档/选区/幻灯片 */
  onRefresh: () => void;
}) {
  const { host, providers, providerId, onProviderChange, onOpenSettings, itemVersion, onRefresh } =
    props;

  const [context, setContext] = useState<HostContext | null>(null);
  const [ctxLoading, setCtxLoading] = useState(true);
  const [ctxError, setCtxError] = useState('');
  const [messages, setMessages] = useState<UiMessage[]>([]);
  const [input, setInput] = useState('');
  const [streaming, setStreaming] = useState(false);
  const [hint, setHint] = useState('');
  const [status, setStatus] = useState('');
  const [pendingApply, setPendingApply] = useState<PendingApply | null>(null);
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

  // 宿主或刷新版本变化（切换文档/手动刷新）时：中止旧请求、清空旧对话与预览、重新读取上下文
  useEffect(() => {
    abortRef.current?.abort();
    setMessages([]);
    setPendingApply(null);
    setHint('');
    setStatus('');
    let cancelled = false;
    setCtxLoading(true);
    setContext(null);
    setCtxError('');
    readContextForHost(host)
      .then((ctx) => {
        if (!cancelled) setContext(ctx);
      })
      .catch((err: unknown) => {
        if (!cancelled) setCtxError(errorMessage(err));
      })
      .finally(() => {
        if (!cancelled) setCtxLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, [host, itemVersion]);

  const selectedProvider = providers.find((p) => p.id === providerId);

  /**
   * 动作执行前重新读取最新上下文（选区/幻灯片可能已变化）。
   * 读取失败时把错误写入上下文条与提示区，并返回 null。
   */
  async function readFreshContext(): Promise<HostContext | null> {
    setCtxLoading(true);
    try {
      const fresh = await readContextForHost(host);
      setContext(fresh);
      setCtxError('');
      return fresh;
    } catch (err) {
      const message = errorMessage(err);
      setCtxError(message);
      setHint(`读取当前内容失败：${message}`);
      return null;
    } finally {
      setCtxLoading(false);
    }
  }

  /**
   * 追加一条助手消息并流式接收回复。
   * 返回模型输出的完整文本；出错时在对话区显示错误气泡并返回空字符串。
   */
  async function streamAssistant(
    apiMessages: ChatMessage[],
    onTruncated?: () => void,
  ): Promise<string> {
    if (!selectedProvider) return '';
    const controller = new AbortController();
    abortRef.current = controller;
    setStreaming(true);
    setStatus('');
    setMessages((prev) => [...prev, { role: 'assistant', content: '' }]);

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
        const message = errorMessage(err);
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

  /** 发送普通对话消息：先读取最新上下文，再把它作为系统提示附给模型 */
  async function handleSend() {
    const text = input.trim();
    if (!text || streaming || !selectedProvider) return;
    setInput('');
    setHint('');
    let fresh: HostContext | null = null;
    try {
      fresh = await readContextForHost(host);
      setContext(fresh);
      setCtxError('');
    } catch (err) {
      setCtxError(errorMessage(err));
      fresh = context;
    }
    const nextMessages: UiMessage[] = [...messages, { role: 'user', content: text }];
    setMessages(nextMessages);
    const history = nextMessages
      .filter((m) => !m.error)
      .map((m) => ({ role: m.role, content: m.content }) as ChatMessage);
    await streamAssistant([
      { role: 'system', content: buildSystemPromptForHost(host, fresh) },
      ...history,
    ]);
  }

  // ---------- Word 快捷动作 ----------

  /** 总结当前 Word 文档（概要 / 关键要点 / 待办） */
  async function runWordSummary() {
    if (streaming || !selectedProvider) return;
    setHint('');
    setPendingApply(null);
    setStatus('');
    const fresh = await readFreshContext();
    if (!fresh) return;
    const word = fresh as WordContext;
    if (!word.fullText.trim()) {
      setHint('当前文档是空的，无法总结。');
      return;
    }
    setMessages((prev) => [...prev, { role: 'user', content: '总结文档' }]);
    await streamAssistant(buildWordSummaryMessages(word));
  }

  /** 按输入框要求起草一段正文，预览后插入到光标处 */
  async function runWordDraftInsert() {
    if (streaming || !selectedProvider) return;
    const instruction = input.trim();
    if (!instruction) {
      setHint('请先在下方输入框写一句起草要求，例如“补一段项目风险说明”。');
      return;
    }
    setHint('');
    setPendingApply(null);
    setStatus('');
    const fresh = await readFreshContext();
    if (!fresh) return;
    setInput('');
    setMessages((prev) => [...prev, { role: 'user', content: `起草并插入：${instruction}` }]);
    let truncated = false;
    const result = await streamAssistant(
      buildWordDraftInsertMessages(instruction, fresh as WordContext),
      () => {
        truncated = true;
      },
    );
    if (!result) return;
    const cleaned = cleanEditResponse(result);
    if (cleaned) {
      setPendingApply({
        kind: 'wordInsert',
        text: cleaned,
        warning: truncated ? TRUNCATION_WARNING : undefined,
      });
    } else {
      setHint('模型返回了空内容，请重试。');
    }
  }

  /** 对 Word 选区或全文执行编辑动作（润色/校对/更正式/更口语/改写/扩写/缩短/翻译） */
  async function runWordEdit(action: EditAction) {
    if (streaming || !selectedProvider) return;
    setHint('');
    setPendingApply(null);
    setStatus('');
    const fresh = await readFreshContext();
    if (!fresh) return;
    const word = fresh as WordContext;
    const useSelection = word.selectionText.trim().length > 0;
    const sourceText = useSelection ? word.selectionText : word.fullText;
    if (!sourceText.trim()) {
      setHint('当前文档没有可处理的文字。');
      return;
    }
    // 全文过长时拒绝处理，避免模型输出被截断后把残缺内容写回整篇文档
    if (!useSelection && sourceText.length > MAX_EDIT_CHARS) {
      setHint(
        `文档较长（${sourceText.length} 字），为避免结果被截断，请先选中要处理的段落再点「${EDIT_ACTION_LABELS[action]}」。`,
      );
      return;
    }
    const extra = input.trim() || undefined;
    if (extra) setInput('');
    const targetLabel = useSelection ? '选中文字' : '全文';
    setMessages((prev) => [
      ...prev,
      {
        role: 'user',
        content: `${EDIT_ACTION_LABELS[action]}（${targetLabel}）${extra ? `：${extra}` : ''}`,
      },
    ]);
    let truncated = false;
    const result = await streamAssistant(
      buildEditMessages(action, sourceText, extra, '文档文字'),
      () => {
        truncated = true;
      },
    );
    if (!result) return;
    const cleaned = cleanEditResponse(result);
    if (cleaned) {
      setPendingApply({
        kind: 'wordEdit',
        target: useSelection ? 'selection' : 'document',
        text: cleaned,
        action,
        warning: truncated ? TRUNCATION_WARNING : undefined,
      });
    } else {
      setHint('模型返回了空内容，请重试。');
    }
  }

  // ---------- Excel 快捷动作 ----------

  /** 读取最新的 Excel 选区上下文，失败返回 null */
  async function freshExcel(): Promise<ExcelContext | null> {
    const fresh = await readFreshContext();
    return fresh ? (fresh as ExcelContext) : null;
  }

  /** 分析当前选中的 Excel 数据（概览 / 发现 / 异常 / 建议） */
  async function runExcelAnalyze() {
    if (streaming || !selectedProvider) return;
    setHint('');
    setPendingApply(null);
    setStatus('');
    const excel = await freshExcel();
    if (!excel) return;
    if (!hasSelectionData(excel)) {
      setHint('请先选中包含数据的单元格区域，再点「分析选区」。');
      return;
    }
    setMessages((prev) => [...prev, { role: 'user', content: '分析选区数据' }]);
    await streamAssistant(buildExcelAnalysisMessages(excel));
  }

  /** 按输入框要求生成公式，预览后写入活动单元格 */
  async function runExcelFormula() {
    if (streaming || !selectedProvider) return;
    const instruction = input.trim();
    if (!instruction) {
      setHint('请先在下方输入框写下公式要求，例如“计算 B 列数量大于 10 的总和”。');
      return;
    }
    setHint('');
    setPendingApply(null);
    setStatus('');
    const excel = await freshExcel();
    if (!excel) return;
    setInput('');
    setMessages((prev) => [...prev, { role: 'user', content: `生成公式：${instruction}` }]);
    let truncated = false;
    const result = await streamAssistant(
      buildExcelFormulaMessages(excel, instruction),
      () => {
        truncated = true;
      },
    );
    if (!result) return;
    const formula = extractExcelFormula(result);
    if (!formula) {
      setHint('未能从回复中提取出公式（需要以 = 开头），可直接复制上面的内容。');
      return;
    }
    setPendingApply({
      kind: 'excelFormula',
      formula,
      targetCell: excel.activeCell || excel.address,
      warning: truncated ? TRUNCATION_WARNING : undefined,
    });
  }

  /** 解释选中单元格里现有的公式 */
  async function runExcelExplain() {
    if (streaming || !selectedProvider) return;
    setHint('');
    setPendingApply(null);
    setStatus('');
    const excel = await freshExcel();
    if (!excel) return;
    const formulas = collectExcelFormulas(excel);
    if (formulas.length === 0) {
      setHint('选中的单元格里没有公式，请选中包含公式的单元格后再试。');
      return;
    }
    setMessages((prev) => [
      ...prev,
      { role: 'user', content: `解释公式（${formulas.length} 个）` },
    ]);
    await streamAssistant(buildExcelExplainFormulaMessages(excel, formulas));
  }

  /** 清洗选中数据：解析出同尺寸的表格后预览，确认后写入新工作表 */
  async function runExcelClean() {
    if (streaming || !selectedProvider) return;
    setHint('');
    setPendingApply(null);
    setStatus('');
    const excel = await freshExcel();
    if (!excel) return;
    if (!hasSelectionData(excel)) {
      setHint('请先选中包含数据的单元格区域，再点「清洗数据」。');
      return;
    }
    if (isExcelSelectionTruncated(excel)) {
      setHint(
        `选区较大（${excel.rowCount} 行 × ${excel.columnCount} 列），请缩小到 ${MAX_EXCEL_ROWS} 行 × ${MAX_EXCEL_COLS} 列以内再清洗。`,
      );
      return;
    }
    const expectedRows = excel.values.length;
    const expectedCols = Math.max(
      excel.loadedColumnCount,
      ...excel.values.map((row) => row.length),
    );
    setMessages((prev) => [...prev, { role: 'user', content: '清洗选区数据' }]);
    let truncated = false;
    const result = await streamAssistant(buildExcelCleanMessages(excel), () => {
      truncated = true;
    });
    if (!result) return;
    const parsed = parseTsvResponse(result, expectedRows, expectedCols);
    if (!parsed) {
      setHint(
        `模型返回的表格与选区（${expectedRows} 行 × ${expectedCols} 列）不一致，未生成预览；可直接复制上面的内容手动处理。`,
      );
      return;
    }
    setPendingApply({
      kind: 'excelClean',
      values: coerceCleanValues(parsed),
      preview: parsed.map((row) => row.join('\t')).join('\n'),
      warning: truncated ? TRUNCATION_WARNING : undefined,
    });
  }

  // ---------- PowerPoint 快捷动作 ----------

  /** 读取最新的 PowerPoint 上下文，失败返回 null */
  async function freshPpt(): Promise<PowerPointContext | null> {
    const fresh = await readFreshContext();
    return fresh ? (fresh as PowerPointContext) : null;
  }

  /** 总结当前幻灯片 */
  async function runPptSummarizeSlide() {
    if (streaming || !selectedProvider) return;
    setHint('');
    setPendingApply(null);
    setStatus('');
    const ppt = await freshPpt();
    if (!ppt) return;
    if (ppt.shapes.length === 0) {
      setHint('当前幻灯片没有可摘要的文本内容。');
      return;
    }
    setMessages((prev) => [...prev, { role: 'user', content: '总结当前页' }]);
    await streamAssistant(buildPptSummarizeSlideMessages(ppt));
  }

  /** 总结整份演示文稿（读取所有幻灯片的文字，超长截断并说明） */
  async function runPptSummarizeDeck() {
    if (streaming || !selectedProvider) return;
    setHint('正在读取演示文稿全部幻灯片…');
    setPendingApply(null);
    setStatus('');
    let deck;
    try {
      deck = await readPresentationText();
    } catch (err) {
      setHint(`读取演示文稿失败：${errorMessage(err)}`);
      return;
    }
    const totalShapes = deck.slides.reduce((sum, slide) => sum + slide.shapes.length, 0);
    if (totalShapes === 0) {
      setHint('演示文稿中没有可读取的文本内容。');
      return;
    }
    setHint('');
    setMessages((prev) => [
      ...prev,
      { role: 'user', content: `总结演示文稿（共 ${deck.slideCount} 页）` },
    ]);
    await streamAssistant(buildPptSummarizeDeckMessages(deck));
  }

  /** 对选中文本框（无选中则当前页全部文本框）执行编辑动作 */
  async function runPptEdit(action: EditAction) {
    if (streaming || !selectedProvider) return;
    setHint('');
    setPendingApply(null);
    setStatus('');
    const ppt = await freshPpt();
    if (!ppt) return;
    const targets = selectPptEditTargets(ppt);
    if (targets.length === 0) {
      setHint(
        ppt.selectedShapeIds.length > 0
          ? '当前选中的形状没有可编辑文本，请选中文本框或取消选择后再试。'
          : '当前幻灯片没有可编辑的文本。',
      );
      return;
    }
    const extra = input.trim() || undefined;
    if (extra) setInput('');
    const scopeLabel =
      ppt.selectedShapeIds.length > 0
        ? '选中文本框'
        : targets.length === 1
          ? '当前文本框'
          : `当前页 ${targets.length} 个文本框`;
    setMessages((prev) => [
      ...prev,
      {
        role: 'user',
        content: `${EDIT_ACTION_LABELS[action]}（${scopeLabel}）${extra ? `：${extra}` : ''}`,
      },
    ]);
    let truncated = false;
    const result = await streamAssistant(buildPptEditMessages(action, targets, extra), () => {
      truncated = true;
    });
    if (!result) return;
    const texts = parsePptShapeEdits(result, targets.length);
    if (!texts) {
      setHint('模型没有按要求的文本框格式输出，无法自动写回；可直接复制上面的内容手动修改。');
      return;
    }
    const edits = targets.map((shape, i) => ({
      shapeId: shape.shapeId,
      name: shape.name,
      text: texts[i],
    }));
    setPendingApply({
      kind: 'pptEdit',
      edits,
      action,
      warning: truncated ? TRUNCATION_WARNING : undefined,
    });
  }

  /** 按输入框要求生成一页新幻灯片（标题 + 要点），预览后新建 */
  async function runPptNewSlide() {
    if (streaming || !selectedProvider) return;
    const instruction = input.trim();
    if (!instruction) {
      setHint('请先在下方输入框写下新幻灯片的要求，例如“项目进度：已完成 A，风险 B，下一步 C”。');
      return;
    }
    setHint('');
    setPendingApply(null);
    setStatus('');
    // 尽量用当前页作为风格参考；没有可用当前页（例如空演示文稿）时仍允许生成新页
    let ppt: PowerPointContext | null = context as PowerPointContext | null;
    try {
      const fresh = await readContextForHost('powerpoint');
      setContext(fresh);
      setCtxError('');
      ppt = fresh as PowerPointContext;
    } catch {
      // 忽略读取错误：生成新幻灯片不依赖当前页
    }
    setInput('');
    setMessages((prev) => [...prev, { role: 'user', content: `生成新幻灯片：${instruction}` }]);
    let truncated = false;
    const result = await streamAssistant(buildPptNewSlideMessages(instruction, ppt), () => {
      truncated = true;
    });
    if (!result) return;
    const parsed = parsePptNewSlideResponse(result);
    if (!parsed) {
      setHint('未能从回复中解析出“标题/要点”格式，可直接复制上面的内容。');
      return;
    }
    setPendingApply({
      kind: 'pptNewSlide',
      title: parsed.title,
      bullets: parsed.bullets,
      warning: truncated ? TRUNCATION_WARNING : undefined,
    });
  }

  /** 把预览中的修改写回当前 Office 文档（用户点应用按钮后才执行） */
  async function applyPending() {
    if (!pendingApply) return;
    setStatus('');
    setHint('');
    try {
      if (pendingApply.kind === 'wordEdit') {
        if (pendingApply.target === 'selection') {
          await replaceWordSelection(pendingApply.text);
          setStatus('已替换选中的文字（可在 Word 中按 Ctrl+Z 尝试撤销）。');
        } else {
          await replaceWordBody(pendingApply.text);
          setStatus('已替换文档全文（可在 Word 中按 Ctrl+Z 尝试撤销）。');
        }
      } else if (pendingApply.kind === 'wordInsert') {
        await insertWordTextAtCursor(pendingApply.text);
        setStatus('已在光标处插入内容（可在 Word 中按 Ctrl+Z 尝试撤销）。');
      } else if (pendingApply.kind === 'excelFormula') {
        const address = await writeExcelFormula(pendingApply.formula);
        setStatus(
          `已把公式写入 ${address || pendingApply.targetCell}（可在 Excel 中按 Ctrl+Z 尝试撤销）。`,
        );
      } else if (pendingApply.kind === 'excelClean') {
        const sheetName = await writeExcelCleanResult(pendingApply.values);
        setStatus(`已在新工作表 ${sheetName || '（新建）'} 写入清洗结果（原数据未改动）。`);
      } else if (pendingApply.kind === 'pptEdit') {
        await writePowerPointShapeTexts(
          pendingApply.edits.map((edit) => ({ shapeId: edit.shapeId, text: edit.text })),
        );
        setStatus(
          `已更新 ${pendingApply.edits.length} 个文本框（可在 PowerPoint 中按 Ctrl+Z 尝试撤销）。`,
        );
      } else if (pendingApply.kind === 'pptNewSlide') {
        const page = await addPowerPointSlide(pendingApply.title, pendingApply.bullets);
        setStatus(`已新建幻灯片（第 ${page} 页）。`);
      }
      setPendingApply(null);
      // 写回后刷新上下文展示（选区/文本可能已变化）
      await readFreshContext();
    } catch (err) {
      setStatus(`写入失败：${errorMessage(err)}`);
    }
  }

  /** 停止当前生成 */
  function handleStop() {
    abortRef.current?.abort();
  }

  /** 渲染当前宿主的上下文条 */
  function renderContextBar() {
    if (ctxLoading && !context) {
      return (
        <div className="mail-context">
          <span className="hint">正在读取当前内容…</span>
        </div>
      );
    }
    if (!context) {
      return (
        <div className="mail-context">
          <span className="status error">{ctxError || '未能读取当前内容'}</span>
        </div>
      );
    }
    if (host === 'word') {
      const word = context as WordContext;
      const selection = word.selectionText.trim();
      return (
        <div className="mail-context">
          <div className="mail-subject-row">
            <div className="mail-subject">Word 文档</div>
            <button
              type="button"
              className="btn btn-link refresh-btn"
              onClick={onRefresh}
              disabled={streaming}
              title="重新读取当前文档与选区"
            >
              刷新
            </button>
          </div>
          <div className="mail-meta">
            {selection ? `已选中 ${selection.length} 字` : '未选中文字（编辑将作用于全文）'} · 全文{' '}
            {word.fullText.length} 字
          </div>
          {selection && (
            <div className="mail-style" title={word.selectionText.slice(0, 200)}>
              选区：{selection.slice(0, 40)}
              {selection.length > 40 ? '…' : ''}
            </div>
          )}
        </div>
      );
    }
    if (host === 'excel') {
      const excel = context as ExcelContext;
      return (
        <div className="mail-context">
          <div className="mail-subject-row">
            <div className="mail-subject">Excel · {excel.sheetName || '当前工作表'}</div>
            <button
              type="button"
              className="btn btn-link refresh-btn"
              onClick={onRefresh}
              disabled={streaming}
              title="重新读取当前选区"
            >
              刷新
            </button>
          </div>
          <div className="mail-meta">
            选区 {excel.address}（{excel.rowCount} 行 × {excel.columnCount} 列）
            {isExcelSelectionTruncated(excel)
              ? ` · 已截取前 ${excel.loadedRowCount} 行 × ${excel.loadedColumnCount} 列`
              : ''}
          </div>
          <div className="mail-meta">活动单元格：{excel.activeCell || '（未知）'}</div>
        </div>
      );
    }
    const ppt = context as PowerPointContext;
    return (
      <div className="mail-context">
        <div className="mail-subject-row">
          <div className="mail-subject">
            第 {ppt.slideIndex + 1} 页 / 共 {ppt.slideCount} 页
          </div>
          <button
            type="button"
            className="btn btn-link refresh-btn"
            onClick={onRefresh}
            disabled={streaming}
            title="重新读取当前幻灯片"
          >
            刷新
          </button>
        </div>
        <div className="mail-meta">
          {ppt.shapes.length > 0
            ? `可编辑文本形状 ${ppt.shapes.length} 个${
                ppt.selectedShapeIds.length > 0
                  ? ` · 已选中 ${ppt.selectedShapeIds.length} 个形状`
                  : ''
              }`
            : '当前页没有可读文本'}
        </div>
      </div>
    );
  }

  /** 渲染当前宿主的快捷动作按钮 */
  function renderQuickActions() {
    const editButtons = (Object.keys(EDIT_ACTION_LABELS) as EditAction[]).map((action) => (
      <button
        key={action}
        type="button"
        className="btn btn-chip"
        disabled={streaming || !selectedProvider}
        title={editActionTitle(action, host)}
        onClick={() => {
          if (host === 'word') void runWordEdit(action);
          else if (host === 'powerpoint') void runPptEdit(action);
        }}
      >
        {EDIT_ACTION_LABELS[action]}
      </button>
    ));

    if (host === 'word') {
      return (
        <div className="quick-actions">
          <button
            type="button"
            className="btn btn-chip"
            disabled={streaming || !selectedProvider}
            onClick={() => void runWordSummary()}
          >
            总结文档
          </button>
          <button
            type="button"
            className="btn btn-chip"
            disabled={streaming || !selectedProvider}
            onClick={() => void runWordDraftInsert()}
            title="先在下方输入框写一句起草要求，再点这里"
          >
            起草并插入
          </button>
          {editButtons}
        </div>
      );
    }
    if (host === 'excel') {
      return (
        <div className="quick-actions">
          <button
            type="button"
            className="btn btn-chip"
            disabled={streaming || !selectedProvider}
            onClick={() => void runExcelAnalyze()}
            title="分析当前选中区域的数据"
          >
            分析选区
          </button>
          <button
            type="button"
            className="btn btn-chip"
            disabled={streaming || !selectedProvider}
            onClick={() => void runExcelFormula()}
            title="先在下方输入框写公式要求，再点这里生成并写入活动单元格"
          >
            生成公式
          </button>
          <button
            type="button"
            className="btn btn-chip"
            disabled={streaming || !selectedProvider}
            onClick={() => void runExcelExplain()}
            title="解释选中单元格中已有的公式"
          >
            解释公式
          </button>
          <button
            type="button"
            className="btn btn-chip"
            disabled={streaming || !selectedProvider}
            onClick={() => void runExcelClean()}
            title="清洗选中数据，结果写入新工作表（不修改原数据）"
          >
            清洗数据
          </button>
        </div>
      );
    }
    return (
      <div className="quick-actions">
        <button
          type="button"
          className="btn btn-chip"
          disabled={streaming || !selectedProvider}
          onClick={() => void runPptSummarizeSlide()}
        >
          总结当前页
        </button>
        <button
          type="button"
          className="btn btn-chip"
          disabled={streaming || !selectedProvider}
          onClick={() => void runPptSummarizeDeck()}
        >
          总结演示文稿
        </button>
        <button
          type="button"
          className="btn btn-chip"
          disabled={streaming || !selectedProvider}
          onClick={() => void runPptNewSlide()}
          title="先在下方输入框写下新幻灯片的要求，再点这里"
        >
          生成新幻灯片
        </button>
        {editButtons}
      </div>
    );
  }

  /** 预览卡的标题、内容与确认按钮文字 */
  function renderPreviewCard() {
    if (!pendingApply) return null;
    let title = '';
    let applyLabel = '应用';
    let body: ReactNode = null;

    if (pendingApply.kind === 'wordEdit') {
      title = `${pendingApply.target === 'selection' ? '选中文字' : '全文'}（${
        EDIT_ACTION_LABELS[pendingApply.action]
      }）预览`;
      applyLabel = '应用到 Word';
      body = <div className="preview-body">{pendingApply.text}</div>;
    } else if (pendingApply.kind === 'wordInsert') {
      title = '插入内容预览';
      applyLabel = '应用到 Word';
      body = <div className="preview-body">{pendingApply.text}</div>;
    } else if (pendingApply.kind === 'excelFormula') {
      title = '公式预览';
      applyLabel = '写入公式';
      body = (
        <>
          <div className="preview-label">目标单元格：{pendingApply.targetCell}</div>
          <div className="preview-body">{pendingApply.formula}</div>
        </>
      );
    } else if (pendingApply.kind === 'excelClean') {
      title = '清洗结果预览';
      applyLabel = '写入新工作表';
      const cols = pendingApply.values[0]?.length ?? 0;
      body = (
        <>
          <div className="preview-label">
            将写入新工作表（原数据不变），共 {pendingApply.values.length} 行 × {cols} 列
          </div>
          <div className="preview-body">{pendingApply.preview}</div>
        </>
      );
    } else if (pendingApply.kind === 'pptEdit') {
      title =
        pendingApply.edits.length === 1
          ? `文本框（${EDIT_ACTION_LABELS[pendingApply.action]}）预览`
          : `当前页 ${pendingApply.edits.length} 个文本框（${
              EDIT_ACTION_LABELS[pendingApply.action]
            }）预览`;
      applyLabel = '应用到 PowerPoint';
      body = (
        <>
          {pendingApply.edits.map((edit) => (
            <div key={edit.shapeId}>
              <div className="preview-label">{edit.name || '文本框'}</div>
              <div className="preview-body">{edit.text}</div>
            </div>
          ))}
        </>
      );
    } else {
      title = '新幻灯片预览';
      applyLabel = '新建幻灯片';
      body = (
        <>
          <div className="preview-label">标题：{pendingApply.title}</div>
          <div className="preview-body">
            {pendingApply.bullets.map((bullet) => `• ${bullet}`).join('\n')}
          </div>
        </>
      );
    }

    return (
      <div className="preview-card">
        <div className="preview-title">{title}</div>
        {body}
        {pendingApply.warning && <p className="status error">{pendingApply.warning}</p>}
        <div className="preview-actions">
          <button
            type="button"
            className="btn btn-primary"
            disabled={streaming}
            onClick={() => void applyPending()}
          >
            {applyLabel}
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
    );
  }

  /** 对话区为空时的引导文字 */
  function emptyHint(): string {
    if (providers.length === 0) {
      return '请先在「设置」中添加一个模型提供方（例如 DeepSeek 或本地 Ollama）。';
    }
    if (host === 'word') {
      return '可以用上方快捷按钮处理当前文档（有选区时优先处理选区），也可以在下方输入问题。';
    }
    if (host === 'excel') {
      return '先选中单元格区域，再用上方快捷按钮分析、生成公式或清洗数据；也可以在下方直接提问。';
    }
    return '可以用上方快捷按钮处理当前幻灯片，也可以在下方输入要求或提问。';
  }

  return (
    <section className="panel chat-panel">
      {renderContextBar()}
      {renderQuickActions()}
      {hint && <p className="status error">{hint}</p>}
      {status && <p className="status">{status}</p>}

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
        {messages.length === 0 && <p className="hint">{emptyHint()}</p>}
        {messages.map((m, index) => {
          const isStreamingLast = streaming && index === messages.length - 1;
          return (
            <div key={index} className={`bubble-row ${m.role}`}>
              <div className={`bubble ${m.role}${m.error ? ' error' : ''}`}>
                {m.content ||
                  (m.role === 'assistant'
                    ? isStreamingLast
                      ? '正在思考…'
                      : '（已停止或没有返回内容）'
                    : '')}
              </div>
            </div>
          );
        })}
        {renderPreviewCard()}
      </div>

      <div className="composer">
        <textarea
          value={input}
          onChange={(e) => setInput(e.target.value)}
          placeholder="输入消息，Ctrl+Enter 发送；生成公式/起草/新幻灯片等动作可先在此写要求"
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
