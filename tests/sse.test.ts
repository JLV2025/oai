import { describe, it, expect } from 'vitest';
import { readSseData } from '../src/shared/sse.ts';

/** 把若干字符串块封装成 ReadableStream，模拟网络分片 */
function streamFromChunks(chunks: string[]): ReadableStream<Uint8Array> {
  const encoder = new TextEncoder();
  return new ReadableStream({
    start(controller) {
      for (const chunk of chunks) controller.enqueue(encoder.encode(chunk));
      controller.close();
    },
  });
}

/** 按指定字节位置切分一段 UTF-8 文本，用于测试多字节字符被网络分片切断的情况 */
function splitBytes(text: string, bytePositions: number[]): Uint8Array[] {
  const bytes = new TextEncoder().encode(text);
  const parts: Uint8Array[] = [];
  let prev = 0;
  for (const pos of bytePositions) {
    parts.push(bytes.slice(prev, pos));
    prev = pos;
  }
  parts.push(bytes.slice(prev));
  return parts;
}

/** 收集流中所有 data 行内容 */
async function collect(stream: ReadableStream<Uint8Array>): Promise<string[]> {
  const out: string[] = [];
  for await (const data of readSseData(stream)) out.push(data);
  return out;
}

describe('readSseData', () => {
  it('按事件逐条返回 data 内容并忽略空行、事件名与注释', async () => {
    const stream = streamFromChunks([
      'event: message\ndata: {"a":1}\n\ndata:{"b":2}\n\n: keep-alive\n\n',
    ]);
    expect(await collect(stream)).toEqual(['{"a":1}', '{"b":2}']);
  });

  it('跨分片拼行，且能处理被切开的 UTF-8 多字节字符与 CRLF', async () => {
    const text = 'data: {"text":"你好"}\r\n\r\ndata: [DONE]\r\n\r\n';
    // “你”在 UTF-8 中占 3 字节，这里故意在它中间切开
    const bytes = new TextEncoder().encode(text);
    const indexOfNi = text.indexOf('你');
    const byteOffset = new TextEncoder().encode(text.slice(0, indexOfNi)).length;
    const parts = splitBytes(text, [byteOffset + 1, byteOffset + 4]);
    const stream = new ReadableStream<Uint8Array>({
      start(controller) {
        for (const p of parts) controller.enqueue(p);
        controller.close();
      },
    });
    expect(bytes.length).toBeGreaterThan(0);
    expect(await collect(stream)).toEqual(['{"text":"你好"}', '[DONE]']);
  });

  it('最后一行没有换行时也能返回', async () => {
    expect(await collect(streamFromChunks(['data: tail']))).toEqual(['tail']);
  });
});
