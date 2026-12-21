import { describe, it, expect } from 'vitest';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { searchOutlookMail } from '../src/server/outlookSearch.ts';

describe('searchOutlookMail 与 PowerShell 脚本的 JSON 往返', () => {
  it('把关键词传给脚本并解析中文结果；脚本返回 ok:false 时原样带回错误', { timeout: 20000 }, async () => {
    const dir = await mkdtemp(join(tmpdir(), 'oai-search-test-'));
    try {
      // 用替身脚本代替真实 Outlook COM，验证参数传递与 UTF-8 中文往返
      const fakeScript = join(dir, 'fake-search.ps1');
      await writeFile(
        fakeScript,
        // PowerShell 5.1 读取含中文的脚本需要 UTF-8 BOM
        '\uFEFF' +
          [
            'param([string]$InputFile, [string]$OutputFile)',
            '$req = Get-Content -LiteralPath $InputFile -Raw -Encoding UTF8 | ConvertFrom-Json',
            'if ($req.keywords[0] -eq "FAIL") {',
            '  $out = @{ ok = $false; error = "模拟错误" }',
            '} else {',
            '  $out = @{ ok = $true; emails = @(@{ date = "2026-12-10 09:00"; from = "张三"; subject = ("命中：" + $req.keywords[0]); body = "中文正文"; source = "收件箱" }) }',
            '}',
            '[IO.File]::WriteAllText($OutputFile, ($out | ConvertTo-Json -Depth 5 -Compress), (New-Object System.Text.UTF8Encoding($false)))',
          ].join('\r\n'),
        'utf-8',
      );

      const ok = await searchOutlookMail(
        { keywords: ['排期'], days: 30, maxResults: 10 },
        { scriptPath: fakeScript },
      );
      expect(ok.ok).toBe(true);
      expect(ok.emails).toHaveLength(1);
      expect(ok.emails?.[0]).toMatchObject({
        date: '2026-12-10 09:00',
        from: '张三',
        subject: '命中：排期',
        body: '中文正文',
        source: '收件箱',
      });

      const failed = await searchOutlookMail(
        { keywords: ['FAIL'], days: 30 },
        { scriptPath: fakeScript },
      );
      expect(failed.ok).toBe(false);
      expect(failed.error).toBe('模拟错误');
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it('脚本不存在时返回 ok:false 与中文错误', async () => {
    const result = await searchOutlookMail(
      { keywords: ['x'], days: 30 },
      { scriptPath: join(tmpdir(), 'not-exist-oai-search.ps1') },
    );
    expect(result.ok).toBe(false);
    expect(result.error).toContain('调用 Outlook 搜索脚本失败');
  });
});
