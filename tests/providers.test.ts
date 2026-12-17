import { describe, it, expect, afterEach } from 'vitest';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { loadProviders, saveProviders, sanitizeProviders } from '../src/server/providers.ts';

describe('模型提供方配置', () => {
  const tmpDirs: string[] = [];

  /** 每个用例一个独立临时目录，互不影响 */
  async function tempConfigPath(): Promise<string> {
    const dir = await mkdtemp(join(tmpdir(), 'oai-providers-'));
    tmpDirs.push(dir);
    return join(dir, 'providers.json');
  }

  afterEach(async () => {
    await Promise.all(tmpDirs.splice(0).map((dir) => rm(dir, { recursive: true, force: true })));
  });

  it('配置文件不存在时返回空列表', async () => {
    const path = await tempConfigPath();
    expect(await loadProviders(path)).toEqual([]);
  });

  it('保存时校验必填字段与 Base URL 格式', async () => {
    const path = await tempConfigPath();
    await expect(
      saveProviders(path, [{ id: '', name: '测试', baseUrl: 'https://api.example.com/v1', model: 'm' }]),
    ).rejects.toThrow(/ID/);
    await expect(
      saveProviders(path, [{ id: 'a', name: '测试', baseUrl: 'not-a-url', model: 'm' }]),
    ).rejects.toThrow(/Base URL/);
    await expect(
      saveProviders(path, [{ id: 'a', name: '测试', baseUrl: 'https://api.example.com/v1', model: '' }]),
    ).rejects.toThrow(/模型/);
  });

  it('保存后读回保留 Key，sanitize 不暴露 Key 只给出 hasApiKey', async () => {
    const path = await tempConfigPath();
    await saveProviders(path, [
      {
        id: 'deepseek',
        name: 'DeepSeek',
        baseUrl: 'https://api.deepseek.com/v1',
        model: 'deepseek-chat',
        apiKey: 'sk-secret',
      },
    ]);
    const stored = await loadProviders(path);
    expect(stored[0].apiKey).toBe('sk-secret');

    const safe = sanitizeProviders(stored);
    expect(safe[0]).toEqual({
      id: 'deepseek',
      name: 'DeepSeek',
      baseUrl: 'https://api.deepseek.com/v1',
      model: 'deepseek-chat',
      hasApiKey: true,
    });
    expect(JSON.stringify(safe)).not.toContain('sk-secret');
  });

  it('更新时未填 Key 沿用旧 Key，填了新 Key 则覆盖', async () => {
    const path = await tempConfigPath();
    await saveProviders(path, [
      { id: 'deepseek', name: 'DeepSeek', baseUrl: 'https://api.deepseek.com/v1', model: 'deepseek-chat', apiKey: 'sk-old' },
    ]);

    await saveProviders(path, [
      { id: 'deepseek', name: 'DeepSeek 新名', baseUrl: 'https://api.deepseek.com/v1', model: 'deepseek-chat' },
    ]);
    const afterRename = await loadProviders(path);
    expect(afterRename[0].apiKey).toBe('sk-old');
    expect(afterRename[0].name).toBe('DeepSeek 新名');

    await saveProviders(path, [
      { id: 'deepseek', name: 'DeepSeek', baseUrl: 'https://api.deepseek.com/v1', model: 'deepseek-chat', apiKey: 'sk-new' },
    ]);
    expect((await loadProviders(path))[0].apiKey).toBe('sk-new');
  });
});
