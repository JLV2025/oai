// 生成本机 AI 助手所需的 PNG 图标（Outlook 功能区 16/32/80、加载项列表 64/128）。
// 纯 Node 实现，不依赖任何图形库；图案为“青绿色圆角底 + 白色对话气泡”。
import { deflateSync } from 'node:zlib';
import { mkdirSync, writeFileSync } from 'node:fs';
import { resolve, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const OUT_DIR = resolve(ROOT, 'public/assets');

/** 预计算 CRC32 查表，用于 PNG 块校验 */
const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[n] = c >>> 0;
  }
  return table;
})();

/** 计算一段字节的 CRC32（PNG 规范使用） */
function crc32(buf) {
  let c = 0xffffffff;
  for (const b of buf) {
    c = CRC_TABLE[(c ^ b) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

/** 组装一个 PNG 数据块（长度 + 类型 + 数据 + CRC） */
function chunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length, 0);
  const typeAndData = Buffer.concat([Buffer.from(type, 'ascii'), data]);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(typeAndData), 0);
  return Buffer.concat([len, typeAndData, crc]);
}

/** 圆形/圆角矩形的包含判断（归一化坐标 0..1） */
function inCircle(x, y, cx, cy, r) {
  return (x - cx) ** 2 + (y - cy) ** 2 <= r * r;
}

function inRoundedRect(x, y, x0, y0, x1, y1, r) {
  if (x < x0 || x > x1 || y < y0 || y > y1) return false;
  const cx = Math.min(Math.max(x, x0 + r), x1 - r);
  const cy = Math.min(Math.max(y, y0 + r), y1 - r);
  return (x - cx) ** 2 + (y - cy) ** 2 <= r * r;
}

/** 返回归一化坐标点的 RGBA 颜色（青绿底 + 白色气泡 + 三个青绿点） */
function sample(x, y) {
  // 外层圆角方块（留一点透明边距）
  const inBg = inRoundedRect(x, y, 0.04, 0.04, 0.96, 0.96, 0.22);
  if (!inBg) return [0, 0, 0, 0];

  // 白色对话气泡主体
  const inBubble = inRoundedRect(x, y, 0.17, 0.19, 0.83, 0.66, 0.12);
  // 气泡左下方的小尾巴（三角形）
  const inTail =
    x >= 0.28 && x <= 0.44 && y >= 0.62 && y <= 0.84 && y <= 0.62 + (0.44 - x) * 0.9 + 0.06;
  if (inBubble || inTail) {
    // 气泡里的三个圆点
    for (const cx of [0.37, 0.5, 0.63]) {
      if (inCircle(x, y, cx, 0.425, 0.05)) return [15, 118, 110, 255];
    }
    return [255, 255, 255, 255];
  }
  return [15, 118, 110, 255];
}

/** 生成指定边长的 PNG 二进制 */
function makePng(size) {
  const rows = [];
  const SS = 4; // 4x4 超采样，边缘更顺滑
  for (let py = 0; py < size; py++) {
    const row = Buffer.alloc(1 + size * 4);
    row[0] = 0; // 过滤类型 0（None）
    for (let px = 0; px < size; px++) {
      let r = 0, g = 0, b = 0, a = 0;
      for (let sy = 0; sy < SS; sy++) {
        for (let sx = 0; sx < SS; sx++) {
          const [cr, cg, cb, ca] = sample((px + (sx + 0.5) / SS) / size, (py + (sy + 0.5) / SS) / size);
          // 简单按 alpha 加权平均（图标内部颜色一致，边缘够用）
          r += cr * ca; g += cg * ca; b += cb * ca; a += ca;
        }
      }
      const n = SS * SS;
      const off = 1 + px * 4;
      if (a > 0) {
        row[off] = Math.round(r / a);
        row[off + 1] = Math.round(g / a);
        row[off + 2] = Math.round(b / a);
        row[off + 3] = Math.round(a / n);
      }
    }
    rows.push(row);
  }

  const signature = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0);
  ihdr.writeUInt32BE(size, 4);
  ihdr[8] = 8; // 位深
  ihdr[9] = 6; // 颜色类型 RGBA
  return Buffer.concat([
    signature,
    chunk('IHDR', ihdr),
    chunk('IDAT', deflateSync(Buffer.concat(rows))),
    chunk('IEND', Buffer.alloc(0)),
  ]);
}

/**
 * 生成 Windows ICO 文件：每个尺寸直接内嵌 PNG 数据（Vista 及以上支持）。
 * 用于安装包、开始菜单与桌面快捷方式图标。
 */
function makeIco(sizes) {
  const images = sizes.map((size) => makePng(size));
  const header = Buffer.alloc(6);
  header.writeUInt16LE(0, 0); // 保留字段
  header.writeUInt16LE(1, 2); // 类型 1 = 图标
  header.writeUInt16LE(images.length, 4);

  const entries = [];
  let offset = 6 + images.length * 16;
  sizes.forEach((size, index) => {
    const img = images[index];
    const entry = Buffer.alloc(16);
    entry[0] = size >= 256 ? 0 : size; // 宽度
    entry[1] = size >= 256 ? 0 : size; // 高度
    entry[2] = 0; // 调色板数量
    entry[3] = 0; // 保留
    entry.writeUInt16LE(1, 4); // 色彩平面
    entry.writeUInt16LE(32, 6); // 位深
    entry.writeUInt32LE(img.length, 8); // 图像数据长度
    entry.writeUInt32LE(offset, 12); // 图像数据偏移
    offset += img.length;
    entries.push(entry);
  });
  return Buffer.concat([header, ...entries, ...images]);
}

mkdirSync(OUT_DIR, { recursive: true });
for (const size of [16, 32, 64, 80, 128]) {
  const file = resolve(OUT_DIR, `icon-${size}.png`);
  writeFileSync(file, makePng(size));
  console.log(`已生成 ${file}`);
}

// 安装包与快捷方式使用的 ico
const icoPath = resolve(ROOT, 'installer/oai.ico');
mkdirSync(dirname(icoPath), { recursive: true });
writeFileSync(icoPath, makeIco([16, 32, 48, 64, 128]));
console.log(`已生成 ${icoPath}`);
