/**
 * 逐条读取 SSE 流里的 data 行内容（适用于 OpenAI 风格的“单行 data”事件）。
 * 忽略 event / id / 注释行与空行；[DONE] 会原样返回给调用方判断。
 * 同时兼容 CRLF、跨网络分片以及被切开的 UTF-8 多字节字符。
 */
export async function* readSseData(body: ReadableStream<Uint8Array>): AsyncGenerator<string> {
  const reader = body.getReader();
  const decoder = new TextDecoder();
  let buffer = '';

  // 把缓冲区里已经完整的行逐行取出，只产出 data: 开头的内容
  function* drainLines(): Generator<string> {
    let idx: number;
    while ((idx = buffer.indexOf('\n')) >= 0) {
      const line = buffer.slice(0, idx).replace(/\r$/, '');
      buffer = buffer.slice(idx + 1);
      if (line.startsWith('data:')) {
        yield line.slice(5).trimStart();
      }
    }
  }

  try {
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });
      yield* drainLines();
    }
    // 流结束时冲掉解码器与缓冲区里残留的最后一行（可能没有换行结尾）
    buffer += decoder.decode();
    yield* drainLines();
    const rest = buffer.replace(/\r$/, '');
    if (rest.startsWith('data:')) {
      yield rest.slice(5).trimStart();
    }
  } finally {
    reader.releaseLock();
  }
}
