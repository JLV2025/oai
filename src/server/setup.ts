import { execFile } from 'node:child_process';
import { existsSync } from 'node:fs';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { loadProviders } from './providers.ts';

/** 支持的三个文档类 Office 应用 */
export const OFFICE_APPS = ['word', 'excel', 'powerpoint'] as const;

/** 文档类 Office 应用名称 */
export type OfficeAppName = (typeof OFFICE_APPS)[number];

/** 受信任加载项目录使用的固定 GUID（安装脚本与安装包共用，保证升级幂等） */
export const CATALOG_GUID = '{4069fdaf-fadb-4c47-810c-1a48bf57a4bf}';

/** 默认应用根目录（仓库根目录或安装目录，均由 src/server 向上两级得到） */
export const DEFAULT_APP_ROOT = resolve(import.meta.dirname, '../..');

/** 单个应用的添加结果 */
export interface OfficeAppResult {
  /** 应用标识 */
  app: OfficeAppName;
  /** 是否成功（已安装、本次添加成功或无需操作均算成功） */
  ok: boolean;
  /** installed=已有；added=本次添加成功；skipped=跳过；failed=失败 */
  status: string;
  /** 中文结果说明 */
  message: string;
}

/** 自动添加加载项的总体结果 */
export interface OfficeAddinInstallResult {
  ok: boolean;
  error?: string;
  results?: OfficeAppResult[];
}

/** 安装向导展示用状态 */
export interface SetupStatus {
  ok: boolean;
  /** 应用根目录（仓库或安装目录） */
  appRoot: string;
  /** Outlook 清单路径 */
  manifestPath: string;
  manifestExists: boolean;
  /** Word/Excel/PowerPoint 清单路径 */
  manifestOfficePath: string;
  manifestOfficeExists: boolean;
  /** 受信任共享目录文件夹 */
  catalogPath: string;
  /** 共享目录里的清单是否存在 */
  catalogManifestExists: boolean;
  /** 已登记的受信任目录地址（未登记时为空） */
  trustedCatalogUrl?: string;
  /** 是否已登记受信任目录 */
  trustedCatalogRegistered: boolean;
  /** 已配置的模型提供方数量 */
  providersCount: number;
  /** 是否包含内置 Node 运行时 */
  bundledNode: boolean;
  /** 自动添加脚本是否存在 */
  officeAddinScriptExists: boolean;
}

/** 把子进程 stdout 收集为字符串；失败时带上 stderr/stdout 方便排查 */
function execFileText(file: string, args: string[], timeoutMs: number): Promise<string> {
  return new Promise((resolvePromise, reject) => {
    execFile(
      file,
      args,
      { timeout: timeoutMs, windowsHide: true, encoding: 'utf8', maxBuffer: 4 * 1024 * 1024 },
      (err, stdout, stderr) => {
        if (err) {
          const detail = `${stderr ?? ''}`.trim() || `${stdout ?? ''}`.trim() || err.message;
          reject(new Error(detail));
          return;
        }
        resolvePromise(stdout ?? '');
      },
    );
  });
}

/**
 * 从 HKCU 注册表读取安装包登记的受信任加载项目录 URL。
 * 读取失败（未安装/未登记/非 Windows）返回 null。
 */
export async function readTrustedCatalogUrlFromRegistry(): Promise<string | null> {
  try {
    const output = await execFileText(
      'reg',
      [
        'query',
        `HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\TrustedCatalogs\\${CATALOG_GUID}`,
        '/v',
        'Url',
      ],
      10000,
    );
    const match = output.match(/^\s*Url\s+REG_SZ\s+(.+?)\s*$/m);
    return match ? match[1].trim() : null;
  } catch {
    return null;
  }
}

/** 汇总安装向导需要的本机状态（目录、清单、受信任目录、模型配置等） */
export async function getSetupStatus(options: {
  /** 应用根目录；默认仓库/安装根目录 */
  rootDir?: string;
  /** 模型提供方配置文件路径 */
  providersPath: string;
  /** 读取受信任目录 URL 的实现（测试可注入） */
  readTrustedCatalogUrl?: () => Promise<string | null>;
}): Promise<SetupStatus> {
  const rootDir = options.rootDir ?? DEFAULT_APP_ROOT;
  const catalogPath = join(rootDir, 'addin-catalog');
  const manifestPath = join(rootDir, 'manifest.xml');
  const manifestOfficePath = join(rootDir, 'manifest-office.xml');
  const readUrl = options.readTrustedCatalogUrl ?? readTrustedCatalogUrlFromRegistry;

  let trustedCatalogUrl: string | null = null;
  try {
    trustedCatalogUrl = await readUrl();
  } catch {
    trustedCatalogUrl = null;
  }

  let providersCount = 0;
  try {
    providersCount = (await loadProviders(options.providersPath)).length;
  } catch {
    providersCount = 0;
  }

  return {
    ok: true,
    appRoot: rootDir,
    manifestPath,
    manifestExists: existsSync(manifestPath),
    manifestOfficePath,
    manifestOfficeExists: existsSync(manifestOfficePath),
    catalogPath,
    catalogManifestExists: existsSync(join(catalogPath, 'manifest-office.xml')),
    ...(trustedCatalogUrl ? { trustedCatalogUrl } : {}),
    trustedCatalogRegistered: Boolean(trustedCatalogUrl),
    providersCount,
    bundledNode: existsSync(join(rootDir, 'runtime', 'node.exe')),
    officeAddinScriptExists: existsSync(join(rootDir, 'scripts', 'install-office-addins.ps1')),
  };
}

/**
 * 调用本机 PowerShell 脚本，自动把加载项添加到 Word / Excel / PowerPoint。
 * 输入/输出都走 UTF-8 JSON 临时文件，避免中文命令行参数乱码。
 */
export async function runOfficeAddinInstaller(
  apps: OfficeAppName[],
  rootDir = DEFAULT_APP_ROOT,
): Promise<OfficeAddinInstallResult> {
  const scriptPath = join(rootDir, 'scripts', 'install-office-addins.ps1');
  if (!existsSync(scriptPath)) {
    return { ok: false, error: `未找到自动添加脚本：${scriptPath}` };
  }
  const workDir = await mkdtemp(join(tmpdir(), 'oai-addin-'));
  try {
    const inputPath = join(workDir, 'input.json');
    const outputPath = join(workDir, 'output.json');
    await writeFile(inputPath, JSON.stringify({ apps }), 'utf-8');
    await execFileText(
      'powershell.exe',
      [
        '-NoProfile',
        '-ExecutionPolicy',
        'Bypass',
        '-File',
        scriptPath,
        '-InputFile',
        inputPath,
        '-OutputFile',
        outputPath,
      ],
      240000,
    );
    const raw = (await readFile(outputPath, 'utf-8')).replace(/^\uFEFF/, '');
    const parsed = JSON.parse(raw) as OfficeAddinInstallResult;
    if (!parsed || typeof parsed !== 'object' || !Array.isArray(parsed.results)) {
      throw new Error('安装脚本返回的结果格式无效');
    }
    return parsed;
  } catch (err) {
    return {
      ok: false,
      error: `自动添加加载项失败：${err instanceof Error ? err.message : String(err)}`,
    };
  } finally {
    await rm(workDir, { recursive: true, force: true }).catch(() => undefined);
  }
}
