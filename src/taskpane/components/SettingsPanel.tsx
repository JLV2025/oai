import { useEffect, useState } from 'react';
import type { SafeProvider } from '../../shared/types.ts';
import { saveProviders, testProviderConnection } from '../api.ts';
import { PROVIDER_PRESETS, type ProviderPreset } from '../presets.ts';

/** 设置页里可编辑的一行：apiKeyInput 为空表示不修改（沿用已保存的 Key） */
interface DraftProvider {
  id: string;
  name: string;
  baseUrl: string;
  model: string;
  hasApiKey: boolean;
  apiKeyInput: string;
}

/** 把服务端列表转成可编辑草稿 */
function toDraft(providers: SafeProvider[]): DraftProvider[] {
  return providers.map((p) => ({
    id: p.id,
    name: p.name,
    baseUrl: p.baseUrl,
    model: p.model,
    hasApiKey: p.hasApiKey,
    apiKeyInput: '',
  }));
}

/** 给新添加的提供方生成不与现有 id 冲突的 id */
function uniqueId(baseId: string, existing: DraftProvider[]): string {
  const used = new Set(existing.map((p) => p.id));
  if (!used.has(baseId)) return baseId;
  let n = 2;
  while (used.has(`${baseId}-${n}`)) n++;
  return `${baseId}-${n}`;
}

/** 设置面板：维护模型提供方列表（增删改、测试连接、保存） */
export function SettingsPanel(props: {
  providers: SafeProvider[];
  onSaved: (providers: SafeProvider[]) => void;
}) {
  const { providers, onSaved } = props;
  const [drafts, setDrafts] = useState<DraftProvider[]>(() => toDraft(providers));
  const [status, setStatus] = useState<string>('');
  const [saving, setSaving] = useState(false);
  const [testingId, setTestingId] = useState<string | null>(null);

  // 外部列表刷新（例如首次加载完成）时同步草稿
  useEffect(() => {
    setDrafts(toDraft(providers));
  }, [providers]);

  /** 修改某一行的某个字段 */
  function updateField(id: string, field: keyof DraftProvider, value: string) {
    setDrafts((prev) => prev.map((d) => (d.id === id ? { ...d, [field]: value } : d)));
  }

  /** 按预设添加一个提供方 */
  function addPreset(preset: ProviderPreset) {
    setStatus('');
    setDrafts((prev) => [
      ...prev,
      {
        id: uniqueId(preset.id, prev),
        name: preset.name,
        baseUrl: preset.baseUrl,
        model: preset.model,
        hasApiKey: false,
        apiKeyInput: '',
      },
    ]);
  }

  /** 删除某一行的提供方 */
  function removeProvider(id: string) {
    setDrafts((prev) => prev.filter((d) => d.id !== id));
    setStatus('');
  }

  /** 保存全部配置 */
  async function handleSave() {
    setSaving(true);
    setStatus('');
    try {
      const saved = await saveProviders(
        drafts.map((d) => ({
          id: d.id,
          name: d.name,
          baseUrl: d.baseUrl,
          model: d.model,
          apiKey: d.apiKeyInput,
        })),
      );
      onSaved(saved);
      setStatus('已保存');
    } catch (err) {
      setStatus(`保存失败：${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setSaving(false);
    }
  }

  /** 测试某一行的模型接口是否可用（未点保存也可以测） */
  async function handleTest(draft: DraftProvider) {
    setTestingId(draft.id);
    setStatus('');
    try {
      const result = await testProviderConnection({
        id: draft.id,
        name: draft.name,
        baseUrl: draft.baseUrl,
        model: draft.model,
        apiKey: draft.apiKeyInput,
      });
      setStatus(
        result.ok
          ? `「${draft.name}」连接成功`
          : `「${draft.name}」连接失败：${result.error ?? '未知错误'}`,
      );
    } catch (err) {
      setStatus(`测试失败：${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setTestingId(null);
    }
  }

  return (
    <section className="panel settings-panel">
      <div className="presets">
        <span className="label">快速添加：</span>
        {PROVIDER_PRESETS.map((preset) => (
          <button
            key={preset.id}
            type="button"
            className="btn btn-chip"
            onClick={() => addPreset(preset)}
          >
            + {preset.name}
          </button>
        ))}
      </div>

      {drafts.length === 0 && (
        <p className="hint">还没有提供方。点上面的预设按钮添加一个，再填写 API Key 与模型名。</p>
      )}

      {drafts.map((draft) => (
        <div className="provider-card" key={draft.id}>
          <div className="provider-card-head">
            <input
              className="input name-input"
              value={draft.name}
              onChange={(e) => updateField(draft.id, 'name', e.target.value)}
              aria-label="显示名称"
              placeholder="显示名称"
            />
            <button
              type="button"
              className="btn btn-link danger"
              onClick={() => removeProvider(draft.id)}
            >
              删除
            </button>
          </div>

          <label className="field">
            <span className="label">Base URL</span>
            <input
              className="input"
              value={draft.baseUrl}
              onChange={(e) => updateField(draft.id, 'baseUrl', e.target.value)}
              placeholder="https://api.deepseek.com/v1"
            />
          </label>

          <label className="field">
            <span className="label">模型名</span>
            <input
              className="input"
              value={draft.model}
              onChange={(e) => updateField(draft.id, 'model', e.target.value)}
              placeholder="deepseek-chat"
            />
          </label>

          <label className="field">
            <span className="label">
              API Key {draft.hasApiKey ? '（已保存，留空表示不修改）' : '（本地 Ollama 可留空）'}
            </span>
            <input
              className="input"
              type="password"
              value={draft.apiKeyInput}
              onChange={(e) => updateField(draft.id, 'apiKeyInput', e.target.value)}
              placeholder={draft.hasApiKey ? '••••••••（留空保持原 Key）' : '填入 API Key'}
              autoComplete="off"
            />
          </label>

          <div className="provider-card-actions">
            <button
              type="button"
              className="btn"
              disabled={testingId === draft.id}
              onClick={() => void handleTest(draft)}
            >
              {testingId === draft.id ? '测试中…' : '测试连接'}
            </button>
          </div>
        </div>
      ))}

      {drafts.length > 0 && (
        <div className="settings-actions">
          <button
            type="button"
            className="btn btn-primary"
            disabled={saving}
            onClick={() => void handleSave()}
          >
            {saving ? '保存中…' : '保存设置'}
          </button>
        </div>
      )}

      {status && <p className="status">{status}</p>}
    </section>
  );
}
