import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

// 读取仓库根目录下的 Outlook 加载项清单 XML，校验关键声明未被误改。
const manifest = readFileSync(resolve(import.meta.dirname, '../manifest.xml'), 'utf-8');

describe('Outlook 加载项清单 manifest.xml', () => {
  it('宿主为 Mailbox 且最低要求 Mailbox 1.3', () => {
    expect(manifest).toContain('<Host Name="Mailbox"');
    expect(manifest).toMatch(/<(?:bt:)?Set Name="Mailbox" MinVersion="1\.3"\s*\/>/);
  });

  it('权限为 ReadWriteItem', () => {
    expect(manifest).toMatch(/<Permissions>ReadWriteItem<\/Permissions>/);
  });

  it('同时声明阅读态与撰写态功能区按钮，并指向本机任务窗格', () => {
    expect(manifest).toContain('xsi:type="MessageReadCommandSurface"');
    expect(manifest).toContain('xsi:type="MessageComposeCommandSurface"');
    expect(manifest).toContain('https://localhost:3000/taskpane.html');
  });
});
