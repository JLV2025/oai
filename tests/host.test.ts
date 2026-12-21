import { describe, it, expect, vi, afterEach } from 'vitest';
import {
  resolveHostKind,
  HOST_LABELS,
  isRequirementSupported,
} from '../src/office/host.ts';

describe('宿主识别与能力检测', () => {
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it('resolveHostKind 不区分大小写地识别 Office 宿主，未知值按预览模式处理', () => {
    expect(resolveHostKind('Outlook')).toBe('outlook');
    expect(resolveHostKind('Word')).toBe('word');
    expect(resolveHostKind('excel')).toBe('excel');
    expect(resolveHostKind('PowerPoint')).toBe('powerpoint');
    expect(resolveHostKind('OneNote')).toBe('none');
    expect(resolveHostKind(undefined)).toBe('none');
  });

  it('HOST_LABELS 提供界面显示名', () => {
    expect(HOST_LABELS.word).toBe('Word');
    expect(HOST_LABELS.excel).toBe('Excel');
    expect(HOST_LABELS.powerpoint).toBe('PowerPoint');
    expect(HOST_LABELS.none).toBe('预览模式');
  });

  it('isRequirementSupported 在没有 Office 对象时返回 true，并把询问转给 Office.context.requirements', () => {
    expect(isRequirementSupported('PowerPointApi', '1.5')).toBe(true);

    const isSetSupported = vi.fn((name: string, version: string) => {
      return name === 'PowerPointApi' && version === '1.5';
    });
    vi.stubGlobal('Office', { context: { requirements: { isSetSupported } } });
    expect(isRequirementSupported('PowerPointApi', '1.5')).toBe(true);
    expect(isRequirementSupported('WordApi', '1.1')).toBe(false);
    expect(isSetSupported).toHaveBeenCalledWith('PowerPointApi', '1.5');
  });
});
