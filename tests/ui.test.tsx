// @vitest-environment jsdom
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { render, screen, fireEvent, waitFor, cleanup } from '@testing-library/react';
import type { SafeProvider } from '../src/shared/types.ts';

vi.mock('../src/taskpane/api.ts', () => ({
  fetchProviders: vi.fn(),
  saveProviders: vi.fn(),
  testProviderConnection: vi.fn(),
  streamChat: vi.fn(),
}));

vi.mock('../src/office/outlook.ts', () => ({
  getOutlookMode: vi.fn(() => 'compose'),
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
    vi.mocked(outlook.readComposeContext).mockResolvedValue(composeCtx);
    vi.mocked(outlook.readEmailContext).mockResolvedValue(readCtx);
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
});
