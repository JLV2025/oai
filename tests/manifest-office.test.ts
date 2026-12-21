import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

// 读取仓库根目录下的 Word/Excel/PowerPoint 共用清单 XML，校验关键声明未被误改。
const manifest = readFileSync(resolve(import.meta.dirname, '../manifest-office.xml'), 'utf-8');

describe('Office 文档加载项清单 manifest-office.xml', () => {
  it('类型为 TaskPaneApp，同时声明 Word / Excel / PowerPoint 三个宿主', () => {
    expect(manifest).toContain('xsi:type="TaskPaneApp"');
    expect(manifest).toContain('<Host Name="Document"');
    expect(manifest).toContain('<Host Name="Workbook"');
    expect(manifest).toContain('<Host Name="Presentation"');
  });

  it('权限为 ReadWriteDocument，任务窗格指向本机地址', () => {
    expect(manifest).toMatch(/<Permissions>ReadWriteDocument<\/Permissions>/);
    expect(manifest).toContain('https://localhost:3000/taskpane.html');
  });

  it('VersionOverrides 为三个宿主都提供功能区按钮', () => {
    expect(manifest).toContain('http://schemas.microsoft.com/office/taskpaneappversionoverrides');
    expect(manifest).toContain('xsi:type="Document"');
    expect(manifest).toContain('xsi:type="Workbook"');
    expect(manifest).toContain('xsi:type="Presentation"');
    expect(manifest).toContain('xsi:type="PrimaryCommandSurface"');
    expect(manifest).toContain('xsi:type="ShowTaskpane"');
  });

  it('Id 与 Outlook 清单不同，避免覆盖', () => {
    const outlook = readFileSync(resolve(import.meta.dirname, '../manifest.xml'), 'utf-8');
    const idRegex = /<Id>([^<]+)<\/Id>/;
    const officeId = manifest.match(idRegex)?.[1];
    const outlookId = outlook.match(idRegex)?.[1];
    expect(officeId).toBeTruthy();
    expect(officeId).not.toBe(outlookId);
  });
});
