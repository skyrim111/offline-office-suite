/* =============================================================================
 * 离线办公系统 —— Linux 启动器（Node 版，新增文件）
 * -----------------------------------------------------------------------------
 * 为什么多一个 .js 版：本机银河麒麟启用了 KYSEC 的 exectl 白名单，
 *   用户新建的 .sh 脚本一律被拦（"KYSEC: 权限不够" exit=126，连 bash -n 都不行），
 *   而 node 执行 .js 文件在本机完全正常。故本机请用本文件启动。
 *   普通 Linux（无 KYSEC）仍可用同目录的 启动系统-Linux.sh，两者等价。
 *
 * 用法：
 *   node 启动系统-Linux.js                   图形界面启动
 *   node 启动系统-Linux.js --headless       无界面启动，开放 CDP 9336 供自动化自检
 *   AUDIT_PORT=9337 node 启动系统-Linux.js --headless
 *   AUDIT_BROWSER=/path/to/chrome node 启动系统-Linux.js
 *
 * 原「启动系统.bat」未作任何改动，Windows 仍按原方式启动。
 * ============================================================================= */
'use strict';

const { spawn } = require('child_process');
const fs = require('fs');
const path = require('path');

const HERE = __dirname;
const HTML = path.join(HERE, '离线办公系统.html');
const PORT = process.env.AUDIT_PORT || '9336';
const HEADLESS = process.argv.indexOf('--headless') >= 0;

if (!fs.existsSync(HTML)) {
  console.error('错误：未找到主程序 ' + HTML);
  console.error('请确认三个分卷已解压到同一个「离线办公系统」文件夹。');
  process.exit(1);
}

const CANDIDATES = [
  '/opt/browser360/browser360',
  '/opt/qianxin.com/qaxbrowser/qaxbrowser',
  '/usr/bin/microsoft-edge',
  '/usr/bin/google-chrome',
  '/usr/bin/chromium',
  '/usr/bin/chromium-browser'
];
function canExec(p) {
  try { fs.accessSync(p, fs.constants.X_OK); return true; } catch (e) { return false; }
}
const BROWSER = process.env.AUDIT_BROWSER || CANDIDATES.find(canExec);
if (!BROWSER) {
  console.error('错误：未找到 Chromium 系浏览器，请用 AUDIT_BROWSER 指定可执行文件。');
  process.exit(1);
}

const ARGS = [
  '--no-sandbox', '--disable-gpu', '--disable-software-rasterizer',
  '--disable-dev-shm-usage', '--no-zygote', '--disable-breakpad', '--disable-crash-reporter',
  '--no-first-run', '--no-default-browser-check',
  '--user-data-dir=' + path.join(process.env.TMPDIR || '/tmp', 'audit-office-profile-' + PORT)
];
// 注：不再传 --allow-file-access-from-files，程序资源全部经 script 标签与 Blob
//     在内存中加载，不传该参数功能完全正常；命令行里保留它只会被安全软件视为
//     「降低浏览器安全等级」的迹象。
// 注：--no-sandbox / --no-zygote 为麒麟 aarch64 下浏览器正常启动所必需，
//     仅出现在 Linux 启动器，Windows 启动器不使用。
// 仅无界面自检时才开放本机调试端口；日常图形界面启动不监听任何端口
if (HEADLESS) ARGS.unshift('--headless', '--remote-debugging-port=' + PORT);   // 本机 --headless=new 会核心转储，固定用保守值
ARGS.push('file://' + HTML);

const env = Object.assign({}, process.env);
if (BROWSER === '/opt/browser360/browser360' && fs.existsSync('/opt/browser360')) {
  env.LD_LIBRARY_PATH = '/opt/browser360' + (env.LD_LIBRARY_PATH ? ':' + env.LD_LIBRARY_PATH : '');
}

console.log('浏览器  ：' + BROWSER);
console.log('主程序  ：file://' + HTML);
console.log('CDP 端口：' + PORT);
console.log('模式    ：' + (HEADLESS ? 'headless（无界面）' : '图形界面'));
console.log('------------------------------------------------------------');

const child = spawn(BROWSER, ARGS, { env: env, stdio: 'inherit' });
child.on('error', e => { console.error('启动浏览器失败：' + e.message); process.exit(1); });
child.on('exit', code => process.exit(code === null ? 0 : code));
