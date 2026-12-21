// @vitest-environment jsdom
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { render, screen, fireEvent, waitFor, cleanup } from '@testing-library/react';
import type { SafeProvider } from '../src/shared/types.ts';

vi.mock('../src/taskpane/api.ts', () => ({
  fetchProviders: vi.fn(),
  saveProviders: vi.fn(),
  testProviderConnection: vi.fn(),
  streamChat: vi.fn(),
  searchMail: vi.fn(),
}));

vi.mock('../src/office/outlook.ts', () => ({
  getOutlookMode: vi.fn(() => 'compose'),
  getUserEmailAddress: vi.fn(() => 'me@example.com'),
  readEmailContext: vi.fn(),
  readComposeContext: vi.fn(),
  displayReplyDraft: vi.fn(),
  applyDraftToMail: vi.fn(),
  replaceBodyText: vi.fn(),
  replaceSelectedText: vi.fn(),
}));

import { ChatPanel } from '../src/taskpane/components/ChatPanel.tsx';
import { App } from '../src/taskpane/App.tsx';
import * as api from '../src/taskpane/api.ts';
import * as outlook from '../src/office/outlook.ts';

const provider: SafeProvider = {
  id: 'mock',
  name: '模拟模型',
  baseUrl: 'http://127.0.0.1:1/v1',
  model: 'm',
  hasApiKey: true,
};

const composeCtx = {
  subject: '原主题',
  body: '原来的正文内容',
  to: ['李四 <li@example.com>'],
  cc: [],
  selectedText: '',
};

const readCtx = {
  mode: 'read' as const,
  subject: '邮件主题',
  from: '张三 <z@example.com>',
  to: [],
  cc: [],
  body: '邮件正文',
};

/** 渲染撰写模式下的 ChatPanel，可按需覆盖 props */
function renderPanel(overrides: Partial<Parameters<typeof ChatPanel>[0]> = {}) {
  return render(
    <ChatPanel
      providers={[provider]}
      providerId="mock"
      onProviderChange={() => {}}
      onOpenSettings={() => {}}
      outlookMode="compose"
      itemVersion={0}
      onRefreshEmail={() => {}}
      {...overrides}
    />,
  );
}

describe('任务窗格界面交互（jsdom）', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(outlook.getOutlookMode).mockReturnValue('compose');
    vi.mocked(outlook.getUserEmailAddress).mockReturnValue('me@example.com');
    vi.mocked(outlook.readComposeContext).mockResolvedValue(composeCtx);
    vi.mocked(outlook.readEmailContext).mockResolvedValue(readCtx);
    vi.mocked(api.searchMail).mockResolvedValue({ ok: true, emails: [] });
  });

  afterEach(() => {
    cleanup();
    vi.unstubAllGlobals();
  });

  it('起草邮件：生成预览，点「应用到邮件」才写入主题与正文', async () => {
    const full = '主题：停电通知\n正文：\n各位同事：周五停电。';
    vi.mocked(api.streamChat).mockImplementation(async (opts) => {
      opts.onDelta(full);
      return full;
    });
    renderPanel();
    fireEvent.change(screen.getByRole('textbox'), { target: { value: '通知大家周五停电' } });
    fireEvent.click(screen.getByRole('button', { name: '起草邮件' }));

    expect(await screen.findByText('邮件草稿预览')).toBeTruthy();
    expect(screen.getByText('主题：停电通知')).toBeTruthy();
    expect(outlook.applyDraftToMail).not.toHaveBeenCalled();

    fireEvent.click(screen.getByRole('button', { name: '应用到邮件' }));
    await waitFor(() =>
      expect(outlook.applyDraftToMail).toHaveBeenCalledWith({
        subject: '停电通知',
        body: '各位同事：周五停电。',
      }),
    );
  });

  it('润色：生成预览后点「取消」不会写回邮件', async () => {
    vi.mocked(api.streamChat).mockImplementation(async (opts) => {
      opts.onDelta('润色后的正文');
      return '润色后的正文';
    });
    renderPanel();
    fireEvent.click(screen.getByRole('button', { name: '润色' }));

    expect(await screen.findByText('正文（润色）预览')).toBeTruthy();
    fireEvent.click(screen.getByRole('button', { name: '取消' }));
    await waitFor(() => expect(screen.queryByText('正文（润色）预览')).toBeNull());
    expect(outlook.replaceBodyText).not.toHaveBeenCalled();
  });

  it('停止生成：点击「停止」中止请求、不显示错误气泡', async () => {
    vi.mocked(api.streamChat).mockImplementation(
      (opts) =>
        new Promise((_resolve, reject) => {
          opts.signal?.addEventListener('abort', () =>
            reject(Object.assign(new Error('aborted'), { name: 'AbortError' })),
          );
        }),
    );
    renderPanel();
    fireEvent.change(screen.getByRole('textbox'), { target: { value: '你好' } });
    fireEvent.click(screen.getByRole('button', { name: '发送' }));
    fireEvent.click(await screen.findByRole('button', { name: '停止' }));

    await waitFor(() => expect(screen.getByRole('button', { name: '发送' })).toBeTruthy());
    expect(screen.queryByText(/出错了/)).toBeNull();
    expect(screen.getByText('（已停止或没有返回内容）')).toBeTruthy();
  });

  it('全文过长时阻止编辑并提示改选区', async () => {
    vi.mocked(outlook.readComposeContext).mockResolvedValue({
      ...composeCtx,
      body: '甲'.repeat(6001),
    });
    renderPanel();
    fireEvent.click(screen.getByRole('button', { name: '润色' }));
    expect(await screen.findByText(/正文较长/)).toBeTruthy();
    expect(api.streamChat).not.toHaveBeenCalled();
  });

  it('模型输出达到长度上限时在预览卡上给出警告', async () => {
    const full = '主题：T\n正文：\nB';
    vi.mocked(api.streamChat).mockImplementation(async (opts) => {
      opts.onDelta(full);
      opts.onTruncated?.();
      return full;
    });
    renderPanel();
    fireEvent.change(screen.getByRole('textbox'), { target: { value: '写一封邮件' } });
    fireEvent.click(screen.getByRole('button', { name: '起草邮件' }));
    expect(await screen.findByText('邮件草稿预览')).toBeTruthy();
    expect(screen.getByText(/可能不完整/)).toBeTruthy();
  });

  it('切换邮件（itemVersion 变化）会重新读取上下文并清空旧对话与预览', async () => {
    const full = '主题：T\n正文：\nB';
    vi.mocked(api.streamChat).mockImplementation(async (opts) => {
      opts.onDelta(full);
      return full;
    });
    const { rerender } = renderPanel();
    fireEvent.change(screen.getByRole('textbox'), { target: { value: '写一封' } });
    fireEvent.click(screen.getByRole('button', { name: '起草邮件' }));
    expect(await screen.findByText('邮件草稿预览')).toBeTruthy();

    const callsBefore = vi.mocked(outlook.readComposeContext).mock.calls.length;
    rerender(
      <ChatPanel
        providers={[provider]}
        providerId="mock"
        onProviderChange={() => {}}
        onOpenSettings={() => {}}
        outlookMode="compose"
        itemVersion={1}
        onRefreshEmail={() => {}}
      />,
    );
    await waitFor(() =>
      expect(vi.mocked(outlook.readComposeContext).mock.calls.length).toBeGreaterThan(callsBefore),
    );
    await waitFor(() => expect(screen.queryByText('邮件草稿预览')).toBeNull());
    expect(api.streamChat).toHaveBeenCalledTimes(1);
  });

  it('设置页未保存的修改在切换标签后仍保留', async () => {
    vi.mocked(outlook.getOutlookMode).mockReturnValue('none');
    vi.mocked(api.fetchProviders).mockResolvedValue([provider]);
    render(<App />);

    fireEvent.click(screen.getByRole('tab', { name: '设置' }));
    const nameInput = (await screen.findByLabelText('显示名称')) as HTMLInputElement;
    expect(nameInput.value).toBe('模拟模型');
    fireEvent.change(nameInput, { target: { value: '改过的名字' } });

    fireEvent.click(screen.getByRole('tab', { name: '对话' }));
    fireEvent.click(screen.getByRole('tab', { name: '设置' }));
    expect((screen.getByLabelText('显示名称') as HTMLInputElement).value).toBe('改过的名字');
  });

  it('Office.onReady 之后重新判断宿主模式，ItemChanged 事件触发重新读取邮件', async () => {
    vi.mocked(outlook.getOutlookMode).mockReturnValue('read');
    const handlers: Array<() => void> = [];
    const fakeOffice = {
      HostType: { Outlook: 'outlook' },
      EventType: { ItemChanged: 'itemChanged' },
      onReady: (cb: (info: { host: string }) => void) => cb({ host: 'outlook' }),
      context: {
        mailbox: {
          addHandlerAsync: (
            _type: string,
            handler: () => void,
            cb?: (result: unknown) => void,
          ) => {
            handlers.push(handler);
            cb?.({ status: 0 });
          },
          removeHandlerAsync: () => undefined,
        },
      },
    };
    vi.stubGlobal('Office', fakeOffice);
    vi.mocked(api.fetchProviders).mockResolvedValue([provider]);
    render(<App />);

    // 阅读模式的快捷动作出现，说明 onReady 之后模式被正确识别
    expect(await screen.findByRole('button', { name: '总结邮件' })).toBeTruthy();
    const callsBefore = vi.mocked(outlook.readEmailContext).mock.calls.length;
    expect(handlers.length).toBeGreaterThan(0);

    // 模拟用户在 Outlook 里切换到另一封邮件
    handlers.forEach((h) => h());
    await waitFor(() =>
      expect(vi.mocked(outlook.readEmailContext).mock.calls.length).toBeGreaterThan(callsBefore),
    );
  });

  it('阅读模式提供中文回复与 English reply 按钮，展示检测风格，英文回复提示词要求英文', async () => {
    vi.mocked(outlook.readEmailContext).mockResolvedValue({
      ...readCtx,
      from: 'John <john@client.com>',
      body: 'Dear team,\nPlease find attached the report. Best regards,\nJohn',
    });
    vi.mocked(api.streamChat).mockImplementation(async (opts) => {
      opts.onDelta('Dear John,\n\nThanks for the update.');
      return 'Dear John,\n\nThanks for the update.';
    });
    renderPanel({ outlookMode: 'read' });

    expect(await screen.findByRole('button', { name: '中文回复' })).toBeTruthy();
    const enBtn = screen.getByRole('button', { name: 'English reply' }) as HTMLButtonElement;
    await waitFor(() => expect(enBtn.disabled).toBe(false));
    expect(await screen.findByText(/检测风格：英文 · 正式商务 · 外部往来/)).toBeTruthy();

    fireEvent.click(enBtn);
    await waitFor(() => expect(api.streamChat).toHaveBeenCalledTimes(1));
    const messages = vi.mocked(api.streamChat).mock.calls[0][0].messages;
    const userPrompt = messages[messages.length - 1].content;
    expect(userPrompt).toContain('英文');
    expect(userPrompt).toContain('正式商务');
    expect(await screen.findByRole('button', { name: '填入回复草稿' })).toBeTruthy();
  });

  it('总结后会解析出可点击的待查点，点击背景调查带入关键词并可仅用当前邮件分析', async () => {
    const summary = [
      '## 当前状态',
      '项目延期到 1 月中。',
      '',
      '## 待查点',
      '1. 待核实：延期的原因与最终日期 ｜ 依据：邮件只说推迟到 1 月中 ｜ 关键词：排期, 延期',
    ].join('\n');
    vi.mocked(api.streamChat).mockImplementation(async (opts) => {
      opts.onDelta(summary);
      return summary;
    });
    renderPanel({ outlookMode: 'read' });

    const summarizeBtn = (await screen.findByRole('button', { name: '总结邮件' })) as HTMLButtonElement;
    await waitFor(() => expect(summarizeBtn.disabled).toBe(false));
    fireEvent.click(summarizeBtn);

    expect(await screen.findByText('1. 延期的原因与最终日期')).toBeTruthy();
    expect(screen.getByText('依据：邮件只说推迟到 1 月中')).toBeTruthy();

    // 待查点卡片里的「背景调查」按钮（快捷动作里也有一个同名按钮）
    const bgButtons = screen.getAllByRole('button', { name: '背景调查' });
    fireEvent.click(bgButtons[bgButtons.length - 1]);

    expect(await screen.findByText('待核实：延期的原因与最终日期')).toBeTruthy();
    const keywordInput = screen.getByPlaceholderText('项目名、人名、主题等') as HTMLInputElement;
    expect(keywordInput.value).toBe('排期, 延期');

    fireEvent.click(screen.getByRole('button', { name: '仅用当前邮件分析' }));
    await waitFor(() => expect(api.streamChat).toHaveBeenCalledTimes(2));
    const bgPrompt = vi.mocked(api.streamChat).mock.calls[1][0].messages[1].content;
    expect(bgPrompt).toContain('延期的原因与最终日期');
    expect(bgPrompt).toContain('排期');
    expect(bgPrompt).toContain('邮件正文');
  });

  it('背景调查：搜索近期邮件、展示结果，勾选后生成带证据要求的背景摘要', async () => {
    vi.mocked(api.searchMail).mockResolvedValue({
      ok: true,
      emails: [
        {
          date: '2026-12-10 09:00',
          from: '李四 <lisi@example.com>',
          subject: '回复：排期',
          body: '推迟到 1 月中',
          source: '收件箱',
        },
      ],
    });
    vi.mocked(api.streamChat).mockImplementation(async (opts) => {
      opts.onDelta('## 结论\n已澄清：延期到 1 月中。');
      return '## 结论\n已澄清：延期到 1 月中。';
    });
    renderPanel({ outlookMode: 'read' });

    const bgBtn = (await screen.findByRole('button', { name: '背景调查' })) as HTMLButtonElement;
    await waitFor(() => expect(bgBtn.disabled).toBe(false));
    fireEvent.click(bgBtn);

    const keywordInput = (await screen.findByPlaceholderText('项目名、人名、主题等')) as HTMLInputElement;
    expect(keywordInput.value).toContain('邮件主题');
    fireEvent.click(screen.getByRole('button', { name: '搜索近期邮件' }));

    await waitFor(() =>
      expect(api.searchMail).toHaveBeenCalledWith(['邮件主题'], 30),
    );
    expect(await screen.findByText(/找到 1 封/)).toBeTruthy();
    expect(screen.getByText('回复：排期')).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '生成背景摘要' }));
    await waitFor(() => expect(api.streamChat).toHaveBeenCalledTimes(1));
    const prompt = vi.mocked(api.streamChat).mock.calls[0][0].messages[1].content;
    expect(prompt).toContain('推迟到 1 月中');
    expect(prompt).toContain('回复：排期');
    expect(prompt).toContain('不得编造');
  });

  it('撰写模式新增校对 / 更正式 / 更口语按钮，校对生成预览', async () => {
    vi.mocked(api.streamChat).mockImplementation(async (opts) => {
      opts.onDelta('校对后的正文');
      return '校对后的正文';
    });
    renderPanel({ outlookMode: 'compose' });

    expect(screen.getByRole('button', { name: '校对' })).toBeTruthy();
    expect(screen.getByRole('button', { name: '更正式' })).toBeTruthy();
    expect(screen.getByRole('button', { name: '更口语' })).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '校对' }));
    expect(await screen.findByText('正文（校对）预览')).toBeTruthy();
    const prompt = vi.mocked(api.streamChat).mock.calls[0][0].messages[1].content;
    expect(prompt).toContain('错别字');
  });
});
