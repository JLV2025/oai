import { useEffect, useState } from 'react';
import type { SafeProvider } from '../shared/types.ts';
import { fetchProviders } from './api.ts';
import { ChatPanel } from './components/ChatPanel.tsx';
import { SettingsPanel } from './components/SettingsPanel.tsx';

/** 当前标签页：模型对话或设置 */
type Tab = 'chat' | 'settings';

/** 记住上次选择的提供方（localStorage 键名） */
const SELECTED_PROVIDER_KEY = 'oai:selectedProvider';

/**
 * 任务窗格根组件：
 * 头部显示宿主状态，下方为「对话」与「设置」两个标签页。
 */
export function App() {
  const [hostStatus, setHostStatus] = useState('检测中…');
  const [tab, setTab] = useState<Tab>('chat');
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
      setHostStatus(
        info.host === Office.HostType.Outlook
          ? '已在 Outlook 中连接'
          : `已连接宿主：${info.host ?? '未知'}`,
      );
    });
  }, []);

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

  return (
    <main className="app">
      <header className="app-header">
        <div className="title-row">
          <h1>AI 助手</h1>
          <span
            className={`host-badge${hostStatus === '已在 Outlook 中连接' ? ' ok' : ''}`}
            title={hostStatus}
          >
            {hostStatus === '已在 Outlook 中连接' ? 'Outlook' : '预览模式'}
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

      {tab === 'chat' ? (
        <ChatPanel
          providers={providers}
          providerId={providerId}
          onProviderChange={setProviderId}
          onOpenSettings={() => setTab('settings')}
        />
      ) : (
        <SettingsPanel providers={providers} onSaved={handleSaved} />
      )}
    </main>
  );
}
