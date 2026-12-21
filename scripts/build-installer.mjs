// 构建 Windows 安装包（单文件 Setup.exe）：
// 1) 生成图标并构建前端 dist；2) 组装只含运行时文件的临时目录并安装生产依赖；
// 3) 用组装后的目录真正启动一次服务做冒烟验证；4) 调用 Inno Setup 编译安装包。
import { execFileSync, execSync, spawn } from 'node:child_process';
import { cpSync, existsSync, mkdirSync, readFileSync, rmSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import https from 'node:https';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const STAGE = resolve(ROOT, '.build/install');
/** 冒烟测试使用的临时端口，避免与正在运行的本机服务（3000）冲突 */
const SMOKE_PORT = 3199;

/** 查找 Inno Setup 6 的命令行编译器 ISCC.exe */
function findIscc() {
  const candidates = [
    process.env.ISCC,
    process.env.LOCALAPPDATA && join(process.env.LOCALAPPDATA, 'Programs', 'Inno Setup 6', 'ISCC.exe'),
    process.env['ProgramFiles(x86)'] &&
      join(process.env['ProgramFiles(x86)'], 'Inno Setup 6', 'ISCC.exe'),
    process.env.ProgramFiles && join(process.env.ProgramFiles, 'Inno Setup 6', 'ISCC.exe'),
  ].filter(Boolean);
  const found = candidates.find((p) => existsSync(p));
  if (!found) {
    throw new Error(
      '未找到 Inno Setup 6 的 ISCC.exe。请先安装 Inno Setup 6（https://jrsoftware.org/isdl.php），或设置环境变量 ISCC 指向 ISCC.exe。',
    );
  }
  return found;
}

/** 请求指定 HTTPS 地址并返回状态码（忽略 localhost 自签名证书校验） */
function requestStatus(url) {
  return new Promise((resolvePromise, reject) => {
    const req = https.get(url, { rejectUnauthorized: false, timeout: 3000 }, (res) => {
      res.resume();
      resolvePromise(res.statusCode ?? 0);
    });
    req.on('timeout', () => req.destroy(new Error('请求超时')));
    req.on('error', reject);
  });
}

/** 轮询等待某个地址返回 200（最多等待 timeoutMs 毫秒） */
async function waitForOk(url, timeoutMs = 15000) {
  const deadline = Date.now() + timeoutMs;
  let lastError = '未知错误';
  while (Date.now() < deadline) {
    try {
      const status = await requestStatus(url);
      if (status === 200) return;
      lastError = `HTTP ${status}`;
    } catch (err) {
      lastError = err instanceof Error ? err.message : String(err);
    }
    await new Promise((r) => setTimeout(r, 400));
  }
  throw new Error(`等待 ${url} 就绪超时：${lastError}`);
}

/** 把源码中的运行时文件复制到组装目录 */
function copyIntoStage(relPath, destRel = relPath) {
  const src = resolve(ROOT, relPath);
  const dest = resolve(STAGE, destRel);
  mkdirSync(dirname(dest), { recursive: true });
  cpSync(src, dest, { recursive: true });
}

async function main() {
  const version = JSON.parse(readFileSync(resolve(ROOT, 'package.json'), 'utf-8')).version;
  const iss = readFileSync(resolve(ROOT, 'installer/oai.iss'), 'utf-8');
  // 防止 package.json 与 Inno 脚本的版本号不一致
  if (!iss.includes(`#define MyAppVersion "${version}"`)) {
    throw new Error(`installer/oai.iss 中的 MyAppVersion 与 package.json（${version}）不一致，请同步修改`);
  }

  console.log('== 1/4 生成图标并构建前端 ==');
  execSync('node scripts/gen-icons.mjs', { cwd: ROOT, stdio: 'inherit' });
  execSync('npm run build', { cwd: ROOT, stdio: 'inherit' });
  if (!existsSync(resolve(ROOT, 'dist/setup.html'))) {
    throw new Error('构建产物缺少 dist/setup.html（安装向导页面），请检查 public/setup.html');
  }

  console.log('== 2/4 组装运行时目录 ==');
  rmSync(STAGE, { recursive: true, force: true });
  mkdirSync(STAGE, { recursive: true });
  for (const [src, dest] of [
    ['src/server', 'src/server'],
    ['src/shared', 'src/shared'],
    ['dist', 'dist'],
    ['manifest.xml', 'manifest.xml'],
    ['manifest-office.xml', 'manifest-office.xml'],
    // 供 Word/Excel/PowerPoint 受信任的共享文件夹目录使用的清单副本
    ['manifest-office.xml', 'addin-catalog/manifest-office.xml'],
    ['docs/使用说明.md', 'docs/使用说明.md'],
    ['docs/AI安装说明.md', 'docs/AI安装说明.md'],
    ['config/providers.example.json', 'config/providers.example.json'],
    ['scripts/launch-hidden.vbs', 'scripts/launch-hidden.vbs'],
    ['scripts/open-setup.vbs', 'scripts/open-setup.vbs'],
    ['scripts/stop-service.ps1', 'scripts/stop-service.ps1'],
    ['scripts/outlook-search.ps1', 'scripts/outlook-search.ps1'],
    ['scripts/install-office-addins.ps1', 'scripts/install-office-addins.ps1'],
    ['installer/oai.ico', 'oai.ico'],
    ['package.json', 'package.json'],
    ['package-lock.json', 'package-lock.json'],
  ]) {
    copyIntoStage(src, dest);
  }
  // 内置 Node 运行时，安装后无需用户单独安装 Node.js
  const nodeMajor = Number(process.versions.node.split('.')[0]);
  if (!Number.isFinite(nodeMajor) || nodeMajor < 24) {
    throw new Error(`构建安装包需要 Node.js 24+，当前为 ${process.versions.node}`);
  }
  const nodeExe = process.execPath;
  cpSync(nodeExe, resolve(STAGE, 'runtime/node.exe'));
  const nodeLicense = resolve(dirname(nodeExe), 'LICENSE');
  if (existsSync(nodeLicense)) {
    cpSync(nodeLicense, resolve(STAGE, 'runtime/LICENSE'));
  }
  console.log(`已内置 Node 运行时：${nodeExe}（${process.versions.node}）`);
  // 只安装生产依赖（express、office-addin-dev-certs），前端已打包进 dist
  execSync('npm ci --omit=dev --no-audit --no-fund', { cwd: STAGE, stdio: 'inherit' });
  rmSync(resolve(STAGE, 'package-lock.json'), { force: true });

  console.log('== 3/4 冒烟验证组装目录 ==');
  const child = spawn(process.execPath, ['src/server/index.ts', '--prod'], {
    cwd: STAGE,
    env: { ...process.env, PORT: String(SMOKE_PORT) },
    stdio: ['ignore', 'pipe', 'pipe'],
  });
  let logs = '';
  child.stdout.on('data', (d) => (logs += d));
  child.stderr.on('data', (d) => (logs += d));
  try {
    await waitForOk(`https://localhost:${SMOKE_PORT}/api/health`);
    await waitForOk(`https://localhost:${SMOKE_PORT}/taskpane.html`);
    await waitForOk(`https://localhost:${SMOKE_PORT}/setup.html`);
    console.log('组装目录冒烟验证通过（/api/health、/taskpane.html、/setup.html 均返回 200）');
  } catch (err) {
    console.error('组装目录启动失败，服务输出如下：\n' + logs);
    throw err;
  } finally {
    child.kill();
  }

  console.log('== 4/4 编译安装包 ==');
  const iscc = findIscc();
  execFileSync(iscc, [resolve(ROOT, 'installer/oai.iss')], { cwd: ROOT, stdio: 'inherit' });
  const output = resolve(ROOT, `installer/output/OAI-Setup-${version}.exe`);
  console.log(`\n安装包已生成：${output}`);
}

main().catch((err) => {
  console.error('构建安装包失败：', err instanceof Error ? err.message : err);
  process.exit(1);
});
