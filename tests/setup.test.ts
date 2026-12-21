import { describe, it, expect, afterEach } from 'vitest';
import http from 'node:http';
import type { AddressInfo } from 'node:net';
import { mkdtemp, mkdir, writeFile, rm } from 'node:fs/promises';
import { existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createApp, type AppOptions } from '../src/server/app.ts';
import type {
  OfficeAddinInstallResult,
  OfficeAppName,
} from '../src/server/setup.ts';

/** 启动一个使用临时目录的测试服务 */
async function startTestServer(options: AppOptions) {
  const app = createApp(options);
  const server = http.createServer(app);
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  const { port } = server.address() as AddressInfo;
  return {
    baseUrl: `http://127.0.0.1:${port}`,
    close: () =>
      new Promise<void>((resolve, reject) =>
        server.close((err) => (err ? reject(err) : resolve())),
      ),
  };
}

describe('安装向导接口', () => {
  const tmpDirs: string[] = [];

  afterEach(async () => {
    await Promise.all(tmpDirs.splice(0).map((dir) => rm(dir, { recursive: true, force: true })));
  });

  /** 构造一个模拟的安装根目录与模型配置 */
  async function createFakeRoot(options: { providers?: number } = {}) {
    const root = await mkdtemp(join(tmpdir(), 'oai-setup-'));
    tmpDirs.push(root);
    await writeFile(join(root, 'manifest.xml'), '<OfficeApp/>', 'utf-8');
    await writeFile(join(root, 'manifest-office.xml'), '<OfficeApp/>', 'utf-8');
    await mkdir(join(root, 'addin-catalog'), { recursive: true });
    await writeFile(join(root, 'addin-catalog', 'manifest-office.xml'), '<OfficeApp/>', 'utf-8');
    await mkdir(join(root, 'scripts'), { recursive: true });
    await writeFile(join(root, 'scripts', 'install-office-addins.ps1'), '# fake', 'utf-8');
    await mkdir(join(root, 'runtime'), { recursive: true });
    await writeFile(join(root, 'runtime', 'node.exe'), '', 'utf-8');
    const providersPath = join(root, 'providers.json');
    const providers = Array.from({ length: options.providers ?? 1 }, (_, i) => ({
      id: `p${i}`,
      name: `模型${i}`,
      baseUrl: 'http://localhost:11434/v1',
      model: 'm',
    }));
    await writeFile(providersPath, JSON.stringify({ providers }), 'utf-8');
    return { root, providersPath };
  }

  it('GET /api/setup/status 返回目录、清单、内置运行时与模型数量', async () => {
    const { root, providersPath } = await createFakeRoot({ providers: 2 });
    const s = await startTestServer({
      appRootDir: root,
      providersPath,
      readTrustedCatalogUrl: async () => '\\\\localhost\\D$\\Programs\\OAI\\addin-catalog',
    });
    try {
      const res = await fetch(`${s.baseUrl}/api/setup/status`);
      expect(res.status).toBe(200);
      const body = (await res.json()) as Record<string, unknown>;
      expect(body.ok).toBe(true);
      expect(body.appRoot).toBe(root);
      expect(body.manifestExists).toBe(true);
      expect(body.manifestOfficeExists).toBe(true);
      expect(body.catalogManifestExists).toBe(true);
      expect(body.trustedCatalogRegistered).toBe(true);
      expect(body.trustedCatalogUrl).toBe('\\\\localhost\\D$\\Programs\\OAI\\addin-catalog');
      expect(body.providersCount).toBe(2);
      expect(body.bundledNode).toBe(true);
      expect(body.officeAddinScriptExists).toBe(true);
    } finally {
      await s.close();
    }
  });

  it('未登记受信任目录时状态返回未登记，缺失的清单也能如实反映', async () => {
    const root = await mkdtemp(join(tmpdir(), 'oai-setup-'));
    tmpDirs.push(root);
    const providersPath = join(root, 'providers.json');
    const s = await startTestServer({
      appRootDir: root,
      providersPath,
      readTrustedCatalogUrl: async () => null,
    });
    try {
      const res = await fetch(`${s.baseUrl}/api/setup/status`);
      const body = (await res.json()) as Record<string, unknown>;
      expect(body.trustedCatalogRegistered).toBe(false);
      expect(body.manifestExists).toBe(false);
      expect(body.catalogManifestExists).toBe(false);
      expect(body.providersCount).toBe(0);
      expect(body.bundledNode).toBe(false);
    } finally {
      await s.close();
    }
  });

  it('POST /api/setup/office-addins 去重后调用安装实现并返回结果', async () => {
    const { root, providersPath } = await createFakeRoot();
    const called: OfficeAppName[][] = [];
    const result: OfficeAddinInstallResult = {
      ok: true,
      results: [
        { app: 'word', ok: true, status: 'added', message: 'Word 已添加' },
        { app: 'excel', ok: true, status: 'installed', message: 'Excel 已安装' },
      ],
    };
    const s = await startTestServer({
      appRootDir: root,
      providersPath,
      installOfficeAddins: async (apps) => {
        called.push(apps);
        return result;
      },
    });
    try {
      const res = await fetch(`${s.baseUrl}/api/setup/office-addins`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ apps: ['word', 'excel', 'word'] }),
      });
      expect(res.status).toBe(200);
      expect(await res.json()).toEqual(result);
      expect(called).toEqual([['word', 'excel']]);
    } finally {
      await s.close();
    }
  });

  it('POST /api/setup/office-addins 未传 apps 时默认三个应用', async () => {
    const { root, providersPath } = await createFakeRoot();
    let received: OfficeAppName[] = [];
    const s = await startTestServer({
      appRootDir: root,
      providersPath,
      installOfficeAddins: async (apps) => {
        received = apps;
        return { ok: true, results: [] };
      },
    });
    try {
      const res = await fetch(`${s.baseUrl}/api/setup/office-addins`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({}),
      });
      expect(res.status).toBe(200);
      expect(received).toEqual(['word', 'excel', 'powerpoint']);
    } finally {
      await s.close();
    }
  });

  it('POST /api/setup/office-addins 拒绝非法应用列表', async () => {
    const { root, providersPath } = await createFakeRoot();
    const s = await startTestServer({ appRootDir: root, providersPath });
    try {
      const res1 = await fetch(`${s.baseUrl}/api/setup/office-addins`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ apps: ['outlook'] }),
      });
      expect(res1.status).toBe(400);
      const res2 = await fetch(`${s.baseUrl}/api/setup/office-addins`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ apps: [] }),
      });
      expect(res2.status).toBe(400);
      const res3 = await fetch(`${s.baseUrl}/api/setup/office-addins`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ apps: 'word' }),
      });
      expect(res3.status).toBe(400);
    } finally {
      await s.close();
    }
  });

  it('安装实现抛错时返回 500 与中文错误', async () => {
    const { root, providersPath } = await createFakeRoot();
    const s = await startTestServer({
      appRootDir: root,
      providersPath,
      installOfficeAddins: async () => {
        throw new Error('脚本崩溃');
      },
    });
    try {
      const res = await fetch(`${s.baseUrl}/api/setup/office-addins`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ apps: ['word'] }),
      });
      expect(res.status).toBe(500);
      const body = (await res.json()) as { ok: boolean; error: string };
      expect(body.ok).toBe(false);
      expect(body.error).toContain('脚本崩溃');
    } finally {
      await s.close();
    }
  });

  it('setup.html 页面存在并包含安装向导关键内容', async () => {
    const page = join(process.cwd(), 'public', 'setup.html');
    expect(existsSync(page)).toBe(true);
    const { readFile } = await import('node:fs/promises');
    const html = await readFile(page, 'utf-8');
    expect(html).toContain('安装向导');
    expect(html).toContain('/api/setup/office-addins');
    expect(html).toContain('/api/setup/status');
    expect(html).toContain('aka.ms/olksideload');
    expect(html).toContain('taskpane.html?tab=settings');
  });
});
