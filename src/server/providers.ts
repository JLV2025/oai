import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { dirname } from 'node:path';
import type { ProviderConfig, SafeProvider } from '../shared/types.ts';

/** 配置文件结构：{ "providers": [ ... ] } */
interface ProvidersFile {
  providers: ProviderConfig[];
}

/** 简单校验读回的条目是否像一个提供方配置 */
function isStoredProvider(value: unknown): value is ProviderConfig {
  if (!value || typeof value !== 'object') return false;
  const p = value as Record<string, unknown>;
  return (
    typeof p.id === 'string' &&
    typeof p.name === 'string' &&
    typeof p.baseUrl === 'string' &&
    typeof p.model === 'string' &&
    (p.apiKey === undefined || typeof p.apiKey === 'string')
  );
}

/** 校验一个待保存的提供方配置，不合法时抛出带中文说明的错误 */
function validateProvider(provider: ProviderConfig, index: number): void {
  const label = provider.name?.trim() || provider.id?.trim() || `第 ${index + 1} 个提供方`;
  if (!provider.id || !provider.id.trim()) {
    throw new Error(`第 ${index + 1} 个提供方缺少 ID`);
  }
  if (!provider.model || !provider.model.trim()) {
    throw new Error(`${label} 缺少模型名称`);
  }
  if (!provider.baseUrl || !/^https?:\/\//i.test(provider.baseUrl.trim())) {
    throw new Error(`${label} 的 Base URL 必须以 http:// 或 https:// 开头`);
  }
}

/**
 * 读取模型提供方配置文件；文件不存在时返回空列表（首次使用还没配置属于正常情况）。
 */
export async function loadProviders(filePath: string): Promise<ProviderConfig[]> {
  let raw: string;
  try {
    raw = await readFile(filePath, 'utf-8');
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code === 'ENOENT') return [];
    throw new Error(`读取模型配置文件失败：${(err as Error).message}`);
  }
  let data: Partial<ProvidersFile>;
  try {
    data = JSON.parse(raw) as Partial<ProvidersFile>;
  } catch {
    throw new Error('模型配置文件不是合法的 JSON，请检查 config/providers.json');
  }
  if (!Array.isArray(data.providers)) return [];
  return data.providers.filter(isStoredProvider);
}

/**
 * 保存提供方配置。
 * 安全约定：如果某条配置没有填 apiKey（或为空字符串），且同 id 的旧配置里已有 Key，
 * 则沿用旧 Key —— 这样前端编辑名称/模型时不必重新输入密钥。
 */
export async function saveProviders(filePath: string, incoming: ProviderConfig[]): Promise<void> {
  const existing = await loadProviders(filePath);
  const existingById = new Map(existing.map((p) => [p.id, p]));

  const merged: ProviderConfig[] = incoming.map((item, index) => {
    validateProvider(item, index);
    const oldKey = existingById.get(item.id)?.apiKey;
    const newKey = item.apiKey?.trim();
    const apiKey = newKey ? newKey : oldKey;
    // 组装只包含约定字段的对象，避免把前端多余字段写进配置文件
    const clean: ProviderConfig = {
      id: item.id.trim(),
      name: (item.name || item.id).trim(),
      baseUrl: item.baseUrl.trim(),
      model: item.model.trim(),
    };
    if (apiKey) clean.apiKey = apiKey;
    return clean;
  });

  await mkdir(dirname(filePath), { recursive: true });
  await writeFile(filePath, JSON.stringify({ providers: merged }, null, 2), 'utf-8');
}

/** 去掉 apiKey，生成可以安全返回给前端的列表 */
export function sanitizeProviders(providers: ProviderConfig[]): SafeProvider[] {
  return providers.map((p) => ({
    id: p.id,
    name: p.name,
    baseUrl: p.baseUrl,
    model: p.model,
    hasApiKey: Boolean(p.apiKey && p.apiKey.trim()),
  }));
}
