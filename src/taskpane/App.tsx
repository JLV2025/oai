import { useEffect, useState } from 'react';
import type { SafeProvider } from '../shared/types.ts';
import { getOutlookMode, type OutlookMode } from '../office/outlook.ts';
import { HOST_LABELS, resolveHostKind, type OfficeHostKind } from '../office/host.ts';
import { fetchProviders } from './api.ts';
import { ChatPanel } from './components/ChatPanel.tsx';
import { OfficePanel } from './components/OfficePanel.tsx';
import { SettingsPanel } from './components/SettingsPanel.tsx';

/** 当前标签页：模型对话或设置 */
type Tab = 'chat' | 'settings';

/** 记住上次选择的提供方（localStorage 键名） */
const SELECTED_PROVIDER_KEY = 'oai:selectedProvider';

/**
 * 任务窗格根组件：
 * 头部显示宿主状态，下方为「对话」与「设置」两个标签页（两个面板始终保持挂载，
 * 切换标签不会丢失对话或未保存的设置草稿）。
 * 宿主类型在 Office.onReady 之后判断：
 * - Outlook 使用专门的邮件对话面板（ChatPanel），并监听 ItemChanged 跟随切换邮件；
 * - Word / Excel / PowerPoint 使用文档对话面板（OfficePanel）；
 * - 在普通浏览器中预览时退回 Outlook 的空白对话面板。
 */
export function App() {
  const [hostKind, setHostKind] = useState<OfficeHostKind>('none');
  const [hostStatus, setHostStatus] = useState('检测中…');
  const [outlookMode, setOutlookMode] = useState<OutlookMode>('none');
  const [officeReady, setOfficeReady] = useState(false);
  const [itemVersion, setItemVersion] = useState(0);
  const [tab, setTab] = useState<Tab>(() =>
    new URLSearchParams(window.location.search).get('tab') === 'settings' ? 'settings' : 'chat',
  );
  const [providers, setProviders] = useState<SafeProvider[]>([]);
  const [providerId, setProviderId] = useState<string>(
    () => localStorage.getItem(SELECTED_PROVIDER_KEY) ?? '',
  );
  const [loadError, setLoadError] = useState('');

  useEffect(() => {
    // office.js 不可用时说明是在普通浏览器里预览页面
    if (typeof Office === 'undefined') {
      setHostStatus('未检测到 Office 环境（浏览器预览）');
      return;
    }
    Office.onReady((info) => {
      const kind = resolveHostKind(info.host);
      setHostKind(kind);
      if (kind === 'outlook') {
        setHostStatus('已在 Outlook 中连接');
        // Office 初始化完成之后再判断阅读/撰写模式，避免过早读取导致误判为 none
        setOutlookMode(getOutlookMode());
      } else if (kind !== 'none') {
        setHostStatus(`已连接 ${HOST_LABELS[kind]}`);
      } else {
        setHostStatus(`已连接宿主：${info.host ?? '未知'}`);
      }
      setOfficeReady(true);
    });
  }, []);

  useEffect(() => {
    // 只有 Outlook 有 ItemChanged 事件；文档宿主通过面板里的「刷新」按钮重新读取
    if (!officeReady || hostKind !== 'outlook') return;
    // ItemChanged 属于 Mailbox 1.5+：旧客户端不支持时忽略，用户可用窗格里的「刷新」按钮
    type OfficeWithEventType = typeof Office & {
      EventType?: { ItemChanged?: Office.EventType };
    };
    const eventType = (Office as OfficeWithEventType).EventType?.ItemChanged;
    let mailbox: Office.Mailbox | undefined;
    try {
      mailbox = Office.context?.mailbox;
    } catch {
      mailbox = undefined;
    }
    if (!mailbox || !eventType || typeof mailbox.addHandlerAsync !== 'function') return undefined;

    const handler = () => {
      // 用户切换到另一封邮件：重新判断模式、递增版本号，让任务窗格重新读取并清空旧对话
      setOutlookMode(getOutlookMode());
      setItemVersion((v) => v + 1);
    };
    try {
      mailbox.addHandlerAsync(eventType, handler, () => undefined);
    } catch {
      return undefined;
    }
    return () => {
      try {
        // 按事件类型移除处理器（Office.js 的 removeHandlerAsync 不接受 handler 参数）
        mailbox?.removeHandlerAsync(eventType, {}, () => undefined);
      } catch {
        // 卸载时清理失败不影响使用
      }
    };
  }, [officeReady, hostKind]);

  useEffect(() => {
    // 首次加载提供方列表；若当前选中的 id 已不存在则自动选第一个
    fetchProviders()
      .then((list) => {
        setProviders(list);
        setProviderId((prev) => (list.some((p) => p.id === prev) ? prev : (list[0]?.id ?? '')));
      })
      .catch((err: unknown) => {
        setLoadError(`读取模型配置失败：${err instanceof Error ? err.message : String(err)}`);
      });
  }, []);

  useEffect(() => {
    if (providerId) localStorage.setItem(SELECTED_PROVIDER_KEY, providerId);
  }, [providerId]);

  /** 保存设置后同步内存列表，并修正当前选择 */
  function handleSaved(saved: SafeProvider[]) {
    setProviders(saved);
    setProviderId((prev) => (saved.some((p) => p.id === prev) ? prev : (saved[0]?.id ?? '')));
  }

  /** 手动刷新当前文档/邮件/选区：递增版本号触发面板重新读取 */
  function handleRefresh() {
    setItemVersion((v) => v + 1);
  }

  return (
    <main className="app">
      <header className="app-header">
        <div className="title-row">
          <h1>AI 助手</h1>
          <span
            className={`host-badge${hostKind !== 'none' ? ' ok' : ''}`}
            title={hostStatus}
          >
            {hostKind !== 'none' ? HOST_LABELS[hostKind] : '预览模式'}
          </span>
        </div>
        <nav className="tabs" role="tablist">
          <button
            type="button"
            role="tab"
            aria-selected={tab === 'chat'}
            className={tab === 'chat' ? 'tab active' : 'tab'}
            onClick={() => setTab('chat')}
          >
            对话
          </button>
          <button
            type="button"
            role="tab"
            aria-selected={tab === 'settings'}
            className={tab === 'settings' ? 'tab active' : 'tab'}
            onClick={() => setTab('settings')}
          >
            设置
          </button>
        </nav>
      </header>

      {loadError && <p className="status error">{loadError}</p>}

      {/* 两个面板都保持挂载、用 CSS 切换显示，避免切换标签时丢失对话与未保存的设置草稿 */}
      <div className={tab === 'chat' ? 'tab-panel' : 'tab-panel hidden'}>
        {hostKind === 'word' || hostKind === 'excel' || hostKind === 'powerpoint' ? (
          <OfficePanel
            host={hostKind}
            providers={providers}
            providerId={providerId}
            onProviderChange={setProviderId}
            onOpenSettings={() => setTab('settings')}
            itemVersion={itemVersion}
            onRefresh={handleRefresh}
          />
        ) : (
          <ChatPanel
            providers={providers}
            providerId={providerId}
            onProviderChange={setProviderId}
            onOpenSettings={() => setTab('settings')}
            outlookMode={outlookMode}
            itemVersion={itemVersion}
            onRefreshEmail={handleRefresh}
          />
        )}
      </div>
      <div className={tab === 'settings' ? 'tab-panel' : 'tab-panel hidden'}>
        <SettingsPanel providers={providers} onSaved={handleSaved} />
      </div>
    </main>
  );
}
