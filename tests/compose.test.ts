import { describe, it, expect } from 'vitest';
import {
  buildDraftMessages,
  parseDraftResponse,
  buildEditMessages,
  cleanEditResponse,
} from '../src/shared/compose.ts';

describe('撰写模式提示词与结果解析', () => {
  it('起草邮件提示词包含用户要求与固定输出格式', () => {
    const messages = buildDraftMessages('通知大家周五停电检修');
    expect(messages[0].role).toBe('system');
    expect(messages[1].content).toContain('通知大家周五停电检修');
    expect(messages[1].content).toContain('主题：');
    expect(messages[1].content).toContain('正文：');
  });

  it('parseDraftResponse 解析“主题：/正文：”格式', () => {
    const parsed = parseDraftResponse('主题：周五停电检修通知\n正文：\n各位同事：\n本周五将停电检修。\n谢谢。');
    expect(parsed).toEqual({
      subject: '周五停电检修通知',
      body: '各位同事：\n本周五将停电检修。\n谢谢。',
    });
  });

  it('parseDraftResponse 兼容代码块包裹与 Markdown 加粗标记', () => {
    const raw = '```\n**主题：** 会议纪要\n**正文：**\n第一点\n第二点\n```';
    expect(parseDraftResponse(raw)).toEqual({
      subject: '会议纪要',
      body: '第一点\n第二点',
    });
  });

  it('parseDraftResponse 缺少主题或正文时返回 null', () => {
    expect(parseDraftResponse('只有一段普通文字')).toBeNull();
    expect(parseDraftResponse('主题：只有主题没有正文标记')).toBeNull();
  });

  it('各类编辑动作的提示词包含对应要求与原文本', () => {
    const polish = buildEditMessages('polish', '这个方案我觉得还行');
    expect(polish[1].content).toContain('润色');
    expect(polish[1].content).toContain('这个方案我觉得还行');
    expect(polish[1].content).toContain('只输出');

    const translate = buildEditMessages('translate', 'Hello world');
    expect(translate[1].content).toContain('翻译');

    const shorten = buildEditMessages('shorten', '很长的一段话', '尽量保留数字');
    expect(shorten[1].content).toContain('缩短');
    expect(shorten[1].content).toContain('尽量保留数字');
  });

  it('cleanEditResponse 去掉代码块围栏并裁剪首尾空白', () => {
    expect(cleanEditResponse('  ```text\n修改后的内容\n```  ')).toBe('修改后的内容');
    expect(cleanEditResponse('  普通内容  \n')).toBe('普通内容');
  });

  it('新增校对 / 更正式 / 更口语三种编辑动作', () => {
    const proof = buildEditMessages('proofread', '这个方案我觉得还行吧。。。');
    expect(proof[1].content).toContain('校对');
    expect(proof[1].content).toContain('错别字');
    expect(proof[1].content).toContain('只输出');

    const formal = buildEditMessages('moreFormal', '帮我看一下这个');
    expect(formal[1].content).toContain('正式');

    const casual = buildEditMessages('moreCasual', '敬请查收附件');
    expect(casual[1].content).toContain('口语');
  });
});
