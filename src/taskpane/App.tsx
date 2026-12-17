import { useEffect, useState } from 'react';

/** 当前宿主环境状态，用于确认插件是否确实运行在 Outlook 中 */
type HostStatus = string;

/**
 * 任务窗格根组件（骨架版）：
 * 只显示宿主连接状态与本机服务健康状态，后续任务再接入聊天和邮件读写。
 */
export function App() {
  const [hostStatus, setHostStatus] = useState<HostStatus>('检测中…');
  const [serverOk, setServerOk] = useState<boolean | null>(null);

  useEffect(() => {
    // office.js 不可用时说明是在普通浏览器里预览页面
    if (typeof Office === 'undefined') {
      setHostStatus('未检测到 Office 环境（浏览器预览）');
      return;
    }
    Office.onReady((info) => {
      // HostType.Outlook 表示加载项正在 Outlook 宿主中运行
      setHostStatus(
        info.host === Office.HostType.Outlook
          ? '已在 Outlook 中连接'
          : `已连接宿主：${info.host ?? '未知'}`,
      );
    });
  }, []);

  useEffect(() => {
    // 确认本机 Node 服务（同一端口）健康检查可用
    fetch('/api/health')
      .then((res) => (res.ok ? res.json() : Promise.reject(new Error('健康检查失败'))))
      .then(() => setServerOk(true))
      .catch(() => setServerOk(false));
  }, []);

  return (
    <main className="app">
      <header className="app-header">
        <h1>AI 助手</h1>
        <p className="subtitle">本机 Outlook 插件 · 骨架已就绪</p>
      </header>

      <section className="card">
        <div className="row">
          <span className="label">Office 宿主</span>
          <span className="value">{hostStatus}</span>
        </div>
        <div className="row">
          <span className="label">本机服务</span>
          <span className="value">
            {serverOk === null ? '检测中…' : serverOk ? '正常' : '无法连接（请确认 npm start 已运行）'}
          </span>
        </div>
      </section>

      <section className="card placeholder">
        <p>聊天、邮件总结与写回功能将在后续步骤接入。</p>
      </section>
    </main>
  );
}
