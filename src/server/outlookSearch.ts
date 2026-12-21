import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import type { BackgroundEmail } from '../shared/background.ts';

/** 邮件搜索请求参数 */
export interface OutlookSearchQuery {
  /** 关键词列表（任一命中即算匹配） */
  keywords: string[];
  /** 搜索最近多少天 */
  days: number;
  /** 最多返回多少封 */
  maxResults?: number;
}

/** 邮件搜索结果 */
export interface OutlookSearchResult {
  ok: boolean;
  emails?: BackgroundEmail[];
  error?: string;
}

const execFileAsync = promisify(execFile);

/**
 * PowerShell 搜索脚本的默认位置：
 * 开发目录与安装目录结构一致（<root>/src/server → <root>/scripts/outlook-search.ps1）。
 */
export const DEFAULT_SEARCH_SCRIPT = resolve(import.meta.dirname, '../../scripts/outlook-search.ps1');

/** 把脚本返回的任意对象整理成合法的 BackgroundEmail 列表 */
function normalizeEmails(raw: unknown): BackgroundEmail[] {
  const list = Array.isArray(raw) ? raw : raw ? [raw] : [];
  const emails: BackgroundEmail[] = [];
  for (const item of list) {
    if (!item || typeof item !== 'object') continue;
    const m = item as Record<string, unknown>;
    emails.push({
      date: typeof m.date === 'string' ? m.date : '未注明时间',
      from: typeof m.from === 'string' ? m.from : '未知',
      subject: typeof m.subject === 'string' ? m.subject : '（无主题）',
      body: typeof m.body === 'string' ? m.body : '',
      ...(typeof m.source === 'string' ? { source: m.source } : {}),
    });
  }
  return emails;
}

/**
 * 通过本机经典版 Outlook（COM，只读）搜索近期往来邮件。
 * 输入/输出都通过临时目录里的 UTF-8 JSON 文件传递，避免中文关键词在命令行参数里乱码。
 * 任何失败（Outlook 未运行、脚本报错、超时）都返回 { ok: false, error } 供界面提示。
 */
export async function searchOutlookMail(
  query: OutlookSearchQuery,
  options: { scriptPath?: string; timeoutMs?: number } = {},
): Promise<OutlookSearchResult> {
  const scriptPath = options.scriptPath ?? DEFAULT_SEARCH_SCRIPT;
  const workDir = await mkdtemp(join(tmpdir(), 'oai-mail-search-'));
  const inputPath = join(workDir, 'input.json');
  const outputPath = join(workDir, 'output.json');

  try {
    await writeFile(
      inputPath,
      JSON.stringify({
        keywords: query.keywords,
        days: query.days,
        maxResults: query.maxResults ?? 10,
      }),
      'utf-8',
    );

    try {
      await execFileAsync(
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
        { timeout: options.timeoutMs ?? 45_000, windowsHide: true },
      );
    } catch (err) {
      return {
        ok: false,
        error: `调用 Outlook 搜索脚本失败：${err instanceof Error ? err.message : String(err)}`,
      };
    }

    let raw: string;
    try {
      raw = await readFile(outputPath, 'utf-8');
    } catch {
      return { ok: false, error: 'Outlook 搜索脚本没有返回结果' };
    }

    let data: { ok?: unknown; error?: unknown; emails?: unknown };
    try {
      data = JSON.parse(raw.replace(/^\uFEFF/, '')) as typeof data;
    } catch {
      return { ok: false, error: 'Outlook 搜索脚本返回了无法解析的结果' };
    }

    if (data.ok !== true) {
      return {
        ok: false,
        error: typeof data.error === 'string' ? data.error : '搜索邮件失败',
      };
    }
    return { ok: true, emails: normalizeEmails(data.emails) };
  } finally {
    await rm(workDir, { recursive: true, force: true }).catch(() => undefined);
  }
}
