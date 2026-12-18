'use strict';
/* ===================================================================
   Drive Opener — Obsidian 内置文件管理器

   结构：① 工具函数 ② 系统集成（剪贴板 / 回收站 / 盘符 / 压缩 / WPS）
        ③ 弹窗 ④ 文件浏览器视图 ⑤ 插件入口与样式

   关键设计：
   - 剪贴板 / 回收站 / 打开文件一律走 Electron 原生 API（同步、零延时），
     PowerShell 只作为兜底；旧实现每次复制粘贴都冷启动一个 PowerShell（1.1~1.5 秒），
     是「复制粘贴有延时」「资源管理器复制的东西粘不进来」的根因。
   - PowerShell 输出统一用 base64(UTF-8) 回传，彻底避开控制台代码页（GBK）乱码。
   - 所有外部命令用 spawn + 参数数组，不经 cmd.exe，杜绝注入与引号转义问题。
   =================================================================== */
const { Plugin, ItemView, Menu, Notice, MarkdownView, Modal, Setting, TFile, Scope, setIcon } = require('obsidian');
const {
  readdirSync, statSync, lstatSync, existsSync, copyFileSync, renameSync, unlinkSync, rmdirSync,
  mkdirSync, readFileSync, writeFileSync, createReadStream, createWriteStream, openSync, readSync, closeSync,
} = require('fs');
const { join, dirname, extname, basename, resolve, parse } = require('path');
const { pathToFileURL } = require('url');
const { spawn } = require('child_process');
const os = require('os');
const fsp = require('fs').promises;

const VIEW_TYPE = 'drive-explorer';
const STORAGE_KEY = 'drive-opener:pinned';

/* ===================================================================
   ① 工具函数
   =================================================================== */
const sleep = (ms) => new Promise(r => setTimeout(r, ms));

/** Electron 渲染进程模块（Obsidian 桌面端可用；移动端/网页端返回 null） */
function electron() {
  try { return require('electron'); } catch (_) { return null; }
}

/** 路径规范化（统一反斜杠、消解 . 与 ..、去尾部分隔符、小写）——仅用于比较，不用于拼接 */
function normPath(p) {
  let s = String(p || '').replace(/\//g, '\\');
  try { s = resolve(s); } catch (_) { /* 非法路径按原文比较 */ }
  return s.replace(/\\+$/, '').toLowerCase();
}
function samePath(a, b) { return normPath(a) === normPath(b); }

/** target 是否等于 src 或位于 src 内部（按路径段比较，D:\a 不会误判 D:\ab） */
function isPathInside(target, src) {
  if (!target || !src) return false;
  const t = normPath(target), s = normPath(src);
  return t === s || t.startsWith(s + '\\');
}

/** HTML 转义（文件名来自网络盘/聊天软件/解压产物，属不可信输入） */
function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

/** Markdown 文本转义（防止文件名里的 ` ] ( ) 破坏链接/代码块结构） */
function escapeMd(s) {
  return String(s).replace(/([\\`*_\[\]()<>])/g, '\\$1');
}

/** 只读文件开头 N 字节（预览大文件用；整文件 readFileSync 会把渲染进程读爆） */
function readTextHead(p, maxBytes = 300000) {
  const fd = openSync(p, 'r');
  try {
    const buf = Buffer.alloc(maxBytes);
    const n = readSync(fd, buf, 0, maxBytes, 0);
    return buf.subarray(0, n).toString('utf8');
  } finally {
    try { closeSync(fd); } catch (_) { /* 忽略 */ }
  }
}

function formatSize(bytes) {
  if (!bytes || bytes <= 0) return '0 B';
  const units = ['B', 'KB', 'MB', 'GB', 'TB', 'PB'];
  const i = Math.min(units.length - 1, Math.floor(Math.log(bytes) / Math.log(1024)));
  const v = bytes / Math.pow(1024, i);
  return (i === 0 ? v : parseFloat(v.toFixed(v >= 100 ? 0 : 1))) + ' ' + units[i];
}

function formatDate(d) {
  if (!d) return '';
  const p = n => String(n).padStart(2, '0');
  return `${d.getFullYear()}/${p(d.getMonth() + 1)}/${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
}

/** 时长格式化（进度条剩余时间 / 已耗时） */
function formatDuration(sec) {
  if (!isFinite(sec) || sec < 0) return '';
  if (sec < 1) return '不到 1 秒';
  sec = Math.ceil(sec);
  if (sec < 60) return `${sec} 秒`;
  if (sec < 3600) { const m = Math.floor(sec / 60), s = sec % 60; return s ? `${m} 分 ${s} 秒` : `${m} 分钟`; }
  const h = Math.floor(sec / 3600), m = Math.round((sec % 3600) / 60);
  return m ? `${h} 小时 ${m} 分` : `${h} 小时`;
}

/* ---------- 文件类型 ---------- */
const EXT = {
  image: new Set(['.jpg', '.jpeg', '.png', '.gif', '.bmp', '.webp', '.svg', '.ico', '.tif', '.tiff', '.heic', '.avif']),
  text: new Set(['.md', '.txt', '.csv', '.tsv', '.json', '.xml', '.yaml', '.yml', '.log', '.ini', '.cfg', '.conf']),
  office: new Set(['.doc', '.docx', '.xls', '.xlsx', '.ppt', '.pptx']),
  pdf: new Set(['.pdf']),
  archive: new Set(['.zip', '.7z', '.rar', '.tar', '.gz', '.bz2', '.xz', '.tgz', '.iso']),
  audio: new Set(['.mp3', '.wav', '.flac', '.aac', '.m4a', '.ogg', '.wma']),
  video: new Set(['.mp4', '.avi', '.mkv', '.mov', '.wmv', '.flv', '.webm', '.m4v']),
  code: new Set(['.js', '.ts', '.jsx', '.tsx', '.py', '.java', '.c', '.cpp', '.h', '.cs', '.go', '.rs', '.php', '.rb', '.sh', '.bat', '.ps1', '.vbs', '.html', '.htm', '.css', '.scss', '.sql', '.vue']),
  exe: new Set(['.exe', '.msi', '.bat', '.cmd', '.com']),
};
const extOf = (name) => extname(String(name || '')).toLowerCase();
const hasExt = (name, set) => set.has(extOf(name));
const isImageFile = (n) => hasExt(n, EXT.image);
const isTextFile = (n) => hasExt(n, EXT.text) || hasExt(n, EXT.code);
const isOfficeFile = (n) => hasExt(n, EXT.office);
const isPDFFile = (n) => hasExt(n, EXT.pdf);
const isArchiveFile = (n) => hasExt(n, EXT.archive);

const KIND_NAMES = {
  '.md': 'Markdown 文档', '.txt': '文本文档', '.pdf': 'PDF 文档',
  '.doc': 'Word 文档', '.docx': 'Word 文档', '.xls': 'Excel 工作表', '.xlsx': 'Excel 工作表',
  '.ppt': 'PowerPoint 演示文稿', '.pptx': 'PowerPoint 演示文稿',
  '.jpg': 'JPEG 图像', '.jpeg': 'JPEG 图像', '.png': 'PNG 图像', '.gif': 'GIF 图像',
  '.webp': 'WebP 图像', '.svg': 'SVG 图像', '.bmp': 'BMP 图像',
  '.zip': 'ZIP 压缩包', '.7z': '7-Zip 压缩包', '.rar': 'RAR 压缩包', '.tar': 'TAR 归档',
  '.mp3': 'MP3 音频', '.wav': 'WAV 音频', '.flac': 'FLAC 音频',
  '.mp4': 'MP4 视频', '.mkv': 'MKV 视频', '.avi': 'AVI 视频', '.mov': 'QuickTime 视频',
  '.exe': '应用程序', '.msi': '安装程序', '.json': 'JSON 文件', '.csv': 'CSV 文件',
  '.html': 'HTML 文档', '.js': 'JavaScript 文件', '.py': 'Python 文件',
};
function fileKind(name, isDir) {
  if (isDir) return '文件夹';
  const e = extOf(name);
  return KIND_NAMES[e] || (e ? `${e.slice(1).toUpperCase()} 文件` : '文件');
}

/** 目标目录里不重名的路径（重名自动加 (1)、(2)…，绝不覆盖已有文件） */
function safeDestPath(srcPath, destDir) {
  const name = basename(srcPath);
  let dest = join(destDir, name);
  if (!existsSync(dest)) return dest;
  const ext = extname(name);
  const base = name.slice(0, -ext.length) || name;
  for (let i = 1; i < 1000; i++) {
    dest = join(destDir, `${base} (${i})${ext}`);
    if (!existsSync(dest)) return dest;
  }
  // 1000 个候选都被占用（极端情况）：加随机段，确保不覆盖任何已有文件
  return join(destDir, `${base} (${Date.now()}_${Math.random().toString(36).slice(2, 6)})${ext}`);
}

/* ===================================================================
   ② 系统集成
   =================================================================== */

/** 解码控制台输出：PowerShell 的 stderr 走控制台代码页（中文系统 = GBK），按 UTF-8 读会乱码 */
function decodeConsoleText(buf) {
  try { return new TextDecoder('utf-8', { fatal: true }).decode(buf); } catch (_) { /* 非 UTF-8 */ }
  try { return new TextDecoder('gbk').decode(buf); } catch (_) { return buf.toString('utf8'); }
}

/* ---------- PowerShell（兜底通道） ---------- */
/**
 * 安全执行 PowerShell：写入临时 .ps1（带 UTF-8 BOM）+ spawn 参数数组执行。
 * 输出经 base64(UTF-8) 回传：powershell.exe 被重定向时 stdout 走控制台代码页（中文系统=GBK），
 * 直接读 stdout 中文必乱码；base64 是纯 ASCII，两端编码完全可控。
 */
function runPowershell(script, { sta = false, timeout = 30000 } = {}) {
  return new Promise((resolve, reject) => {
    const tmpFile = join(os.tmpdir(), `de_ps_${Date.now()}_${Math.random().toString(36).slice(2)}.ps1`);
    const body = [
      "$ProgressPreference = 'SilentlyContinue'",
      '$__out = & {',
      script,
      '} | Out-String',
      '[Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($__out))',
    ].join('\r\n');
    try {
      // UTF-8 BOM 防止 Windows PowerShell 5.1 按 ANSI(GBK) 误读脚本里的中文路径
      writeFileSync(tmpFile, '\uFEFF' + body, 'utf8');
    } catch (e) { return reject(e); }
    const args = ['-ExecutionPolicy', 'Bypass', '-NoProfile', '-NonInteractive'];
    if (sta) args.push('-STA'); // Clipboard API 要求 STA 线程模型
    args.push('-File', tmpFile);
    const ps = spawn('powershell', args, { windowsHide: true, timeout });
    const chunks = [], errChunks = [];
    ps.stdout.on('data', d => chunks.push(d));
    ps.stderr.on('data', d => errChunks.push(d));
    const cleanup = () => { try { unlinkSync(tmpFile); } catch (_) { /* 忽略 */ } };
    ps.on('close', code => {
      cleanup();
      const raw = Buffer.concat(chunks).toString('ascii').trim();
      let out = '';
      if (raw) {
        try { out = Buffer.from(raw, 'base64').toString('utf8').trim(); }
        catch (_) { out = raw; }
      }
      if (code === 0) return resolve(out);
      const errText = errChunks.length ? decodeConsoleText(Buffer.concat(errChunks)).trim() : '';
      reject(new Error(errText || out || `PowerShell 退出码 ${code}`));
    });
    ps.on('error', err => { cleanup(); reject(err); });
  });
}

/* ---------- 常驻 PowerShell 桥 ---------- */
const bridgeError = (msg) => { const e = new Error(msg); e.bridge = true; return e; };

/**
 * 文件级剪贴板必须写系统预定义格式 CF_HDROP（id 15），资源管理器/微信/Word 读的就是它。
 * ⚠️ 2026-12-14 实测（本机 Obsidian 1.12.7）：Electron 的 clipboard.writeFileList / writeBuffer('FileNameW')
 *    写的是私有注册格式 FileNameW（id 49159），CF_HDROP 是空的——微信和资源管理器都看不到文件；
 *    更糟的是用同一个私有格式读回校验会「假通过」。writeBuffer('CF_HDROP') 也不行：
 *    RegisterClipboardFormat("CF_HDROP") 在本机返回的是另一个私有 id（50785），不是 15。
 *    结论：文件级剪贴板只能用 PowerShell 的 SetFileDropList。
 *
 * 但每次冷启动一个 PowerShell 要 1.1~1.5 秒（最初的「复制有延时」就是这么来的），
 * 所以这里起一个常驻的隐藏 PowerShell：首次用时启动（约 1.5 秒，打开文件夹时就在后台预热），
 * 之后每条命令只要几十毫秒；空闲 5 分钟自动退出，插件卸载时也会关掉。
 * 协议：Node 写一行 base64(UTF-8 脚本) → PowerShell 执行后回一行 base64(UTF-8 输出)（出错回 'ERR:'+base64），
 * 全程纯 ASCII，不受控制台代码页（GBK）影响，也不需要临时 JSON 文件。
 */
const BRIDGE_IDLE_MS = 5 * 60 * 1000;
let _bridge = null;
let _bridgeIdleTimer = null;
let _bridgeChain = Promise.resolve();

const BRIDGE_SCRIPT = [
  "$ErrorActionPreference = 'Stop'",
  "$ProgressPreference = 'SilentlyContinue'",
  "[Console]::OutputEncoding = [System.Text.Encoding]::ASCII",
  "Write-Output 'READY'",
  'while ($true) {',
  '  $line = [Console]::In.ReadLine()',
  "  if ($line -eq $null -or $line -eq 'QUIT') { break }",
  "  $res = ''",
  '  try {',
  '    $cmd = [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($line))',
  '    $out = & ([scriptblock]::Create($cmd)) | Out-String',
  '    $res = [System.Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($out))',
  '  } catch {',
  "    $res = 'ERR:' + [System.Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($_.Exception.Message))",
  '  }',
  '  Write-Output $res',
  '}',
].join('\r\n');

function killBridge(b) {
  try { if (b.tmp) unlinkSync(b.tmp); } catch (_) { /* 忽略 */ }
  b.tmp = null;
  try { if (b.proc) b.proc.kill(); } catch (_) { /* 忽略 */ }
}

function stopBridge() {
  if (_bridgeIdleTimer) { clearTimeout(_bridgeIdleTimer); _bridgeIdleTimer = null; }
  const b = _bridge;
  _bridge = null;
  if (!b) return;
  try { b.proc.stdin.write('QUIT\n'); } catch (_) { /* 忽略 */ }
  setTimeout(() => killBridge(b), 500); // 给它一点时间自己退出
}

function resetBridgeIdle() {
  if (_bridgeIdleTimer) clearTimeout(_bridgeIdleTimer);
  _bridgeIdleTimer = setTimeout(stopBridge, BRIDGE_IDLE_MS);
}

function startBridge() {
  if (_bridge) return _bridge.ready;
  const b = { proc: null, ready: null, pending: null, buf: '', tmp: null };
  _bridge = b;
  b.ready = new Promise((resolve, reject) => {
    const tmpFile = join(os.tmpdir(), `de_bridge_${Date.now()}_${Math.random().toString(36).slice(2)}.ps1`);
    try {
      // UTF-8 BOM 防止 Windows PowerShell 5.1 按 ANSI(GBK) 误读脚本
      writeFileSync(tmpFile, '﻿' + BRIDGE_SCRIPT, 'utf8');
    } catch (e) { _bridge = null; return reject(bridgeError(`无法写入桥脚本：${e.message}`)); }
    b.tmp = tmpFile;
    // -STA 必须：Clipboard API 要求 STA 线程模型
    const proc = spawn('powershell', ['-ExecutionPolicy', 'Bypass', '-NoProfile', '-NonInteractive', '-STA', '-File', tmpFile], { windowsHide: true });
    b.proc = proc;
    let settled = false;
    const timer = setTimeout(() => {
      if (settled) return;
      settled = true;
      if (_bridge === b) _bridge = null;
      killBridge(b);
      reject(bridgeError('PowerShell 桥启动超时'));
    }, 20000);
    const fail = (err) => {
      if (_bridge === b) _bridge = null;
      killBridge(b);
      if (!settled) { settled = true; clearTimeout(timer); reject(bridgeError(err && err.message ? err.message : 'PowerShell 桥已退出')); }
      if (b.pending) { const p = b.pending; b.pending = null; p(null); }
    };
    proc.stdout.setEncoding('ascii');
    proc.stdout.on('data', (chunk) => {
      b.buf += chunk;
      let i;
      while ((i = b.buf.indexOf('\n')) >= 0) {
        const line = b.buf.slice(0, i).replace(/\r$/, '');
        b.buf = b.buf.slice(i + 1);
        if (!settled) { if (line === 'READY') { settled = true; clearTimeout(timer); resolve(); } continue; }
        if (b.pending) { const p = b.pending; b.pending = null; p(line); }
      }
    });
    proc.stderr.on('data', () => { /* 错误已通过 ERR: 行回传 */ });
    proc.stdin.on('error', () => { /* 进程已退出，由 close 处理 */ });
    proc.on('error', fail);
    proc.on('close', () => fail(null));
  });
  return b.ready;
}

/** 在常驻桥上执行一段 PowerShell（串行，一次一条）→ UTF-8 输出 */
function bridgeRun(script, timeout = 15000) {
  const run = () => startBridge().then(() => new Promise((resolve, reject) => {
    const b = _bridge;
    if (!b || !b.proc) return reject(bridgeError('PowerShell 桥不可用'));
    const timer = setTimeout(() => {
      if (!b.pending) return;
      b.pending = null;
      if (_bridge === b) _bridge = null;
      killBridge(b);
      reject(bridgeError('PowerShell 桥超时'));
    }, timeout);
    b.pending = (line) => {
      clearTimeout(timer);
      if (line === null) return reject(bridgeError('PowerShell 桥已退出'));
      if (line.startsWith('ERR:')) return reject(new Error(Buffer.from(line.slice(4), 'base64').toString('utf8').trim() || 'PowerShell 执行失败'));
      resolve(Buffer.from(line, 'base64').toString('utf8').trim());
    };
    try { b.proc.stdin.write(Buffer.from(script, 'utf8').toString('base64') + '\n'); }
    catch (e) { clearTimeout(timer); b.pending = null; reject(bridgeError(e.message)); }
    resetBridgeIdle();
  }));
  const p = _bridgeChain.then(run, run);
  _bridgeChain = p.catch(() => {});
  return p;
}

/** 后台预热（打开文件夹时调用，等用户按 Ctrl+C 时桥已经热了） */
function warmBridge() { startBridge().catch(() => {}); }

/** 优先走常驻桥（热态几十毫秒）；桥本身出问题才退回一次性 PowerShell（约 1 秒） */
function psExec(script, opts = {}) {
  return bridgeRun(script, opts.timeout || 15000).catch((err) => {
    if (err && err.bridge) return runPowershell(script, opts);
    throw err; // 脚本自己报的错（如剪贴板被占用）直接抛出，不重复执行
  });
}

/* ---------- 系统剪贴板（CF_HDROP 文件列表） ---------- */
function samePathSet(a, b) {
  if (!a || !b || a.length !== b.length) return false;
  const sa = a.map(normPath).sort(), sb = b.map(normPath).sort();
  return sa.every((p, i) => p === sb[i]);
}

/** 系统剪贴板写入串行队列：连续按 Ctrl+C 时，保证最后一次复制最终生效 */
let _osClipboardChain = Promise.resolve();

/**
 * 把文件写入系统剪贴板（CF_HDROP）：SetFileDropList，带重试，覆盖微信/WPS 对剪贴板的短暂占用。
 * cut = true 时同时写入 Preferred DropEffect = MOVE，资源管理器粘贴时按「移动」处理。
 * 每次写入后都在同一脚本里读回校验：条数不一致即视为失败并重试。
 */
function copyFilesToOsClipboardPS(paths, cut = false) {
  return psExec(`
    Add-Type -AssemblyName System.Windows.Forms
    $list = New-Object System.Collections.Specialized.StringCollection
    ${paths.map(p => `[void]$list.Add('${p.replace(/'/g, "''")}')`).join('\n    ')}
    $ok = $false; $lastErr = ''
    for ($i = 0; $i -lt 6; $i++) {
      try {
        if (${cut ? '$true' : '$false'}) {
          $data = New-Object System.Windows.Forms.DataObject
          $data.SetFileDropList($list)
          $ms = New-Object System.IO.MemoryStream
          $ms.Write([BitConverter]::GetBytes([int]2), 0, 4)
          $data.SetData('Preferred DropEffect', $ms)
          [System.Windows.Forms.Clipboard]::SetDataObject($data, $true)
        } else {
          [System.Windows.Forms.Clipboard]::SetFileDropList($list)
        }
        $back = [System.Windows.Forms.Clipboard]::GetFileDropList()
        if ($back -ne $null -and $back.Count -eq $list.Count) { $ok = $true; break }
        $lastErr = '写入后读回不一致'
      } catch { $lastErr = $_.Exception.Message }
      Start-Sleep -Milliseconds 150
    }
    if ($ok) { Write-Output 'OK' } else { Write-Output ('ERR:' + $lastErr) }
  `, { sta: true, timeout: 20000 }).then(out => {
    if (out.trim() === 'OK') return;
    throw new Error(out.startsWith('ERR:') ? out.slice(4) : (out || '未知错误'));
  });
}

/**
 * 把文件本体写入系统剪贴板（资源管理器/微信/Word 里粘贴出来就是文件）。
 * 只能走 PowerShell（原因见「常驻 PowerShell 桥」注释：Electron 写不出真正的 CF_HDROP）；
 * 常驻桥热态下几十毫秒，桥不可用时退回一次性 PowerShell（约 1 秒）。
 * 串行队列：连续按 Ctrl+C 时，保证最后一次复制最终生效。
 */
function writeOsFileList(paths, { cut = false } = {}) {
  const run = () => {
    if (!paths || paths.length === 0) return Promise.reject(new Error('没有可复制的文件'));
    return copyFilesToOsClipboardPS(paths, cut);
  };
  const p = _osClipboardChain.then(run, run);
  _osClipboardChain = p.catch(() => {});
  return p;
}

/**
 * 读系统剪贴板里的文件列表 + 是否带「剪切」语义 → { files: string[], cut: boolean }
 * （资源管理器 Ctrl+C / Ctrl+X 的内容；纯文本/图片读不到文件）。
 */
function readOsClipboard() {
  return psExec(`
    Add-Type -AssemblyName System.Windows.Forms
    $out = @(); $cut = $false
    try { $files = [System.Windows.Forms.Clipboard]::GetFileDropList() } catch { $files = $null }
    if ($files -ne $null) { foreach ($f in $files) { if ($f) { $out += [string]$f } } }
    try {
      $do = [System.Windows.Forms.Clipboard]::GetDataObject()
      if ($do -ne $null -and $do.GetDataPresent('Preferred DropEffect', $true)) {
        $ms = $do.GetData('Preferred DropEffect', $true)
        if ($ms -ne $null) { $b = New-Object byte[] 4; $n = $ms.Read($b, 0, 4); if ($n -ge 4 -and ($b[0] -band 2)) { $cut = $true } }
      }
    } catch { }
    ConvertTo-Json -InputObject ([pscustomobject]@{ files = $out; cut = $cut }) -Compress
  `, { sta: true, timeout: 20000 }).then(out => {
    try {
      const o = JSON.parse(out || '{}');
      const raw = o.files;
      const files = (Array.isArray(raw) ? raw : (raw ? [raw] : [])).filter(p => typeof p === 'string' && p && existsSync(p));
      return { files, cut: !!o.cut };
    } catch (_) { return { files: [], cut: false }; }
  }).catch(() => ({ files: [], cut: false }));
}

/** 复制纯文本到剪贴板（Electron 同步优先；navigator.clipboard 在窗口失焦时会「假成功」） */
function writeTextToClipboard(text) {
  const cb = electron() && electron().clipboard;
  if (cb && typeof cb.writeText === 'function') {
    try { cb.writeText(text); return true; } catch (_) { /* 继续降级 */ }
  }
  try {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.style.cssText = 'position:fixed;left:-9999px;top:0;opacity:0;';
    document.body.appendChild(ta);
    ta.select();
    const ok = document.execCommand('copy');
    ta.remove();
    return ok;
  } catch (_) { return false; }
}

/* ---------- 回收站 ---------- */
/** 移到回收站：Electron shell.trashItem（原生、即时）→ PowerShell Microsoft.VisualBasic 兜底 */
async function moveToTrash(p) {
  const sh = electron() && electron().shell;
  if (sh && typeof sh.trashItem === 'function') {
    try { await sh.trashItem(p); return; } catch (_) { /* 落到兜底 */ }
  }
  const isDir = lstatSync(p).isDirectory();
  // PowerShell 单引号字符串里反斜杠不是转义符：只把 ' 翻倍即可（UNC \\server\share 才能正确处理）
  const psPath = p.replace(/'/g, "''");
  const out = await runPowershell(`
    Add-Type -AssemblyName Microsoft.VisualBasic
    try {
      [Microsoft.VisualBasic.FileIO.FileSystem]::Delete${isDir ? 'Directory' : 'File'}('${psPath}', 'OnlyErrorDialogs', 'SendToRecycleBin')
      Write-Output 'ok'
    } catch { Write-Output ('ERR:' + $_.Exception.Message) }
  `);
  if (out.trim() !== 'ok') throw new Error(out.replace(/^ERR:/, '') || '删除失败');
}

/* ---------- 打开文件 ---------- */
function openWithSystem(p) {
  const sh = electron() && electron().shell;
  if (sh && typeof sh.openPath === 'function') {
    // shell.openPath 失败时是 resolve 一个错误字符串（不会 reject）
    sh.openPath(p).then(err => { if (err) new Notice(`打开失败：${err}`); }).catch(err => new Notice(`打开失败：${err.message || err}`));
    return;
  }
  spawn('cmd', ['/c', 'start', '', p], { windowsHide: true, detached: true }).unref();
}

/* ---------- 盘符 ---------- */
const DRIVE_TYPE_NAMES = { 1: '未知', 2: '可移动磁盘', 3: '本地磁盘', 4: '网络磁盘', 5: '光盘' };
let _drivesCache = null, _drivesCacheAt = 0;

/**
 * 获取系统盘符（异步、带 30 秒缓存；不阻塞 UI）。
 * 旧实现用 wmic（Win11 24H2 起已被移除）+ 每个盘再 execSync 一次 vol，
 * 既慢（每次打开视图 2~5 秒）又在 Win11 上丢失卷标/类型；现改用 CIM 一次取全。
 */
async function getAvailableDrives(force = false) {
  if (!force && _drivesCache && Date.now() - _drivesCacheAt < 30000) return _drivesCache;
  let drives = [];
  try {
    const out = await runPowershell(`
      $list = @()
      try { $disks = Get-CimInstance Win32_LogicalDisk -ErrorAction Stop } catch { $disks = @() }
      foreach ($d in $disks) {
        $list += [pscustomobject]@{
          path  = [string]$d.DeviceID + '\\'
          type  = [int]$d.DriveType
          label = [string]$d.VolumeName
          size  = [int64]$d.Size
          free  = [int64]$d.FreeSpace
        }
      }
      ConvertTo-Json -InputObject $list -Compress
    `, { timeout: 15000 });
    if (out) {
      const parsed = JSON.parse(out);
      drives = (Array.isArray(parsed) ? parsed : [parsed])
        .filter(d => d && typeof d.path === 'string' && /^[A-Za-z]:\\$/.test(d.path))
        .map(d => ({
          path: d.path,
          type: DRIVE_TYPE_NAMES[d.type] || '磁盘',
          label: (d.label || '').trim(),
          size: Number(d.size) || 0,
          free: Number(d.free) || 0,
        }));
    }
  } catch (_) { /* 走兜底 */ }
  if (drives.length === 0) {
    for (let c = 67; c <= 90; c++) {
      const letter = String.fromCharCode(c) + ':\\';
      try { if (existsSync(letter)) drives.push({ path: letter, type: '本地磁盘', label: '', size: 0, free: 0 }); } catch (_) { /* 忽略 */ }
    }
  }
  drives.sort((a, b) => a.path.localeCompare(b.path));
  _drivesCache = drives;
  _drivesCacheAt = Date.now();
  return drives;
}

/* ---------- 7-Zip ---------- */
let _7zPath; // 字符串 = 已找到路径；undefined/null = 尚未找到（不缓存“未安装”，下次会复查标准路径）
const SEVEN_ZIP_STD_PATHS = [
  'C:\\Program Files\\7-Zip\\7z.exe',
  'C:\\Program Files (x86)\\7-Zip\\7z.exe',
  join(os.homedir(), 'scoop\\apps\\7zip\\current\\7z.exe'),
];
/** 同步取 7z 路径：只查标准安装位置（existsSync，零阻塞）；PATH 里的由后台探测补齐 */
function find7zPath() {
  if (typeof _7zPath === 'string') return _7zPath;
  for (const p of SEVEN_ZIP_STD_PATHS) {
    try { if (existsSync(p)) { _7zPath = p; return _7zPath; } } catch (_) { /* 忽略 */ }
  }
  return null;
}
/** 后台探测 PATH 里的 7z（异步，不阻塞 UI；插件加载后调用一次） */
function probe7zAsync() {
  const std = find7zPath(); // 先查标准安装位置（PATH 里的 where 找不到，但 Program Files 里装了也算）
  if (std) return Promise.resolve(std);
  return new Promise((resolve) => {
    let out = '';
    const ps = spawn('where', ['7z'], { windowsHide: true, timeout: 3000 });
    ps.stdout.on('data', d => { out += d.toString(); });
    ps.on('error', () => resolve(null));
    ps.on('close', () => {
      const first = out.trim().split(/\r?\n/)[0];
      if (first && existsSync(first.trim())) _7zPath = first.trim();
      resolve(_7zPath || null);
    });
  });
}
function is7zInstalled() { return !!find7zPath(); }

function run7z(args, timeout = 10 * 60 * 1000) {
  const bin = find7zPath();
  if (!bin) return Promise.reject(new Error('未安装 7-Zip'));
  return new Promise((resolve, reject) => {
    const ps = spawn(bin, args, { windowsHide: true, timeout });
    const out = [], err = [];
    ps.stdout.on('data', d => out.push(d));
    ps.stderr.on('data', d => err.push(d));
    ps.on('error', reject);
    ps.on('close', code => {
      const stdout = Buffer.concat(out).toString('utf8');
      const stderr = Buffer.concat(err).toString('utf8');
      // 7-Zip 退出码：0 成功 / 1 警告（非致命）/ 2+ 致命错误
      if (code === 0 || code === 1) return resolve(stdout);
      const detail = (stderr || stdout).split(/\r?\n/).map(l => l.trim()).filter(Boolean).slice(-3).join('；');
      reject(new Error(detail || `7-Zip 退出码 ${code}`));
    });
  });
}
const compressWith7z = (targets, archivePath, format = 'zip') =>
  run7z(['a', `-t${format}`, '-y', archivePath, ...targets]);
const extractWith7z = (archivePath, outDir) =>
  run7z(['x', archivePath, `-o${outDir}`, '-y']);

/** Windows 内置 tar 解压（Win10 17063+，比 Expand-Archive 可靠） */
function extractWithTar(archivePath, outDir) {
  return new Promise((resolve, reject) => {
    const ps = spawn('tar', ['-xf', archivePath, '-C', outDir], { windowsHide: true, timeout: 10 * 60 * 1000 });
    const err = [];
    ps.stderr.on('data', d => err.push(d));
    ps.on('error', reject);
    ps.on('close', code => {
      if (code === 0) return resolve();
      reject(new Error(Buffer.concat(err).toString('utf8').trim() || `tar 退出码 ${code}`));
    });
  });
}

/** PowerShell Expand-Archive（最后手段：只支持标准 Deflate） */
function extractWithPowerShell(archivePath, outDir) {
  return runPowershell(`
    try { Expand-Archive -Path '${archivePath.replace(/'/g, "''")}' -DestinationPath '${outDir.replace(/'/g, "''")}' -Force -ErrorAction Stop; Write-Output 'OK' }
    catch { Write-Output ('ERR:' + $_.Exception.Message) }
  `).then(out => {
    const result = out.trim();
    if (result === 'OK') return;
    const errMsg = result.replace(/^ERR:/, '');
    if (/不支持的压缩方法|unsupported compression/i.test(errMsg)) {
      throw new Error('ZIP 使用了不支持的压缩算法，建议安装 7-Zip 后重试');
    }
    throw new Error(errMsg || 'PowerShell 解压失败');
  });
}

/* ---------- 文件复制 / 移动 ---------- */
/** 路径所在卷（同卷「移动」直接 rename、瞬间完成，不需要预扫描/进度） */
function sameVolume(a, b) {
  try { return parse(resolve(a)).root.toLowerCase() === parse(resolve(b)).root.toLowerCase(); }
  catch (_) { return false; }
}

/**
 * 异步统计文件总大小与数量（进度条的分母；跳过符号链接/目录联接，与复制语义一致）。
 * onTick(files, bytes) 用于扫描阶段实时显示「已找到 N 个文件」。
 */
async function scanPathSize(root, onTick) {
  let bytes = 0, files = 0, ticks = 0;
  const walk = async (p) => {
    let st;
    try { st = await fsp.lstat(p); } catch (_) { return; }
    if (st.isSymbolicLink()) return; // 复制也会跳过链接本身
    if (st.isDirectory()) {
      let names;
      try { names = await fsp.readdir(p, { encoding: 'utf8' }); } catch (_) { return; }
      // 分批并发：目录很大时不至于一次创建上万个 Promise
      const CHUNK = 32;
      for (let i = 0; i < names.length; i += CHUNK) {
        await Promise.all(names.slice(i, i + CHUNK).map(n => walk(join(p, n))));
      }
    } else if (st.isFile()) {
      bytes += st.size; files++;
      if (onTick && (++ticks & 63) === 0) onTick(files, bytes);
    }
  };
  await walk(root);
  return { bytes, files };
}

/**
 * robocopy 文件夹复制（异步不阻塞 UI，大目录比逐文件 fs 快 5~10 倍）。
 * onProgress(doneBytes, doneFiles)：解析 robocopy 标准输出里的文件大小列与百分比。
 * 输出是中文（GBK）且随系统语言变化 → 按 latin1 逐字节解析，只取 ASCII 的制表符/数字列，
 * 不依赖状态文字（"新文件"等），不受编码和语言影响。
 */
function copyDirWithRobocopy(src, dest, onProgress) {
  return new Promise((resolve, reject) => {
    // /E 含空目录 /R:1 /W:1 重试 /XJ 不跟随目录联接（防穿出源目录） /NDL /NJH /NJS 精简输出
    // /BYTES：大小列始终输出精确字节数（默认会写成 "4.7 m"）
    // ⚠️ 不能再加 /NFL：加了就没有逐文件记录，进度无从解析
    const args = [src, dest, '/E', '/R:1', '/W:1', '/XJ', '/NDL', '/NJH', '/NJS', '/BYTES'];
    const ps = spawn('robocopy', args, { windowsHide: true });
    let stderr = '', timedOut = false;
    let pending = '';
    let completedBytes = 0, completedFiles = 0;
    let curSize = null, curPct = 0, lastEmit = 0;
    const flushCur = () => {
      if (curSize !== null) { completedBytes += curSize; completedFiles++; curSize = null; curPct = 0; }
    };
    const emit = (force = false) => {
      if (!onProgress) return;
      const now = Date.now();
      if (!force && now - lastEmit < 100) return;
      lastEmit = now;
      const bytes = completedBytes + (curSize !== null ? curSize * Math.min(100, curPct) / 100 : 0);
      onProgress(bytes, completedFiles);
    };
    const handleSeg = (seg) => {
      if (!seg) return;
      // 文件记录行：\t<状态>\t+ <大小>\t<完整源路径>（如 "\t    新文件    \t\t 5000000\tD:\..."）
      const m = /^\t[^\t]*\t+\s*(\d+)\t/.exec(seg);
      if (m) {
        flushCur(); // 上一条没等到 100% 就来了下一条 → 视为已完成
        curSize = Number(m[1]); curPct = 0;
        emit();
        return;
      }
      // 进度百分比段："\r 20%  "
      const p = /^\s*(\d+)\s*%\s*$/.exec(seg);
      if (p && curSize !== null) {
        curPct = Number(p[1]);
        if (curPct >= 100) flushCur();
        emit();
      }
    };
    const feed = (buf) => {
      pending += buf.toString('latin1');
      const parts = pending.split(/\r\n|\r|\n/);
      pending = parts.pop(); // 最后一段可能被 chunk 截断，留到下次拼接
      for (const seg of parts) handleSeg(seg);
      emit();
    };
    ps.stdout.on('data', feed);
    ps.stderr.on('data', d => { stderr += d.toString(); });
    const timer = setTimeout(() => { timedOut = true; ps.kill(); }, 30 * 60 * 1000);
    ps.on('error', err => { clearTimeout(timer); reject(err); }); // robocopy 不存在等
    ps.on('close', (code, signal) => {
      clearTimeout(timer);
      if (pending) { handleSeg(pending); pending = ''; }
      // robocopy 退出码 0~7 表示成功。
      // ⚠️ 被 kill / 超时时 code 为 null 而 signal 有值，必须判失败：
      //    旧写法 `err.code > 7` 对 null / 'ENOENT' 恒为 false，会把半份副本当成功，调用方随后删掉源 → 丢数据
      if (timedOut) return reject(new Error('robocopy 超时（30 分钟），已中止'));
      if (signal || code === null || code > 7) {
        return reject(new Error(`robocopy 退出码 ${code}${signal ? ` (${signal})` : ''} ${stderr.trim()}`.trim()));
      }
      flushCur();
      emit(true);
      resolve();
    });
  });
}

/** 异步流式复制单个文件（失败时清掉半成品）；onProgress(doneBytes, doneFiles) */
function copyFileAsync(src, dest, onProgress) {
  return new Promise((resolve, reject) => {
    let total = 0;
    try { total = statSync(src).size; } catch (_) { /* 取不到大小就按 0 报 */ }
    let copied = 0, lastEmit = 0;
    const report = (force) => {
      if (!onProgress) return;
      const now = Date.now();
      if (!force && now - lastEmit < 100) return;
      lastEmit = now;
      onProgress(copied, copied >= total ? 1 : 0);
    };
    const rs = createReadStream(src);
    const ws = createWriteStream(dest);
    const fail = (err) => {
      rs.destroy(); ws.destroy();
      try { unlinkSync(dest); } catch (_) { /* 忽略 */ }
      reject(err);
    };
    rs.on('error', fail);
    ws.on('error', fail);
    rs.on('data', chunk => { copied += chunk.length; report(false); });
    ws.on('finish', () => { report(true); resolve(); });
    rs.pipe(ws);
  });
}

/**
 * 同步备用方案（robocopy 不可用时）。
 * ⚠️ 任何一项失败都会抛出：调用方（移动/剪切）据此**保留源文件**。
 */
function copyDirRecursiveSync(src, dest) {
  if (!existsSync(dest)) mkdirSync(dest, { recursive: true });
  const failed = [];
  for (const name of readdirSync(src, { encoding: 'utf8' })) {
    const s = join(src, name), d = join(dest, name);
    try {
      const st = lstatSync(s);
      if (st.isSymbolicLink()) continue; // 不跟随符号链接/目录联接
      if (st.isDirectory()) copyDirRecursiveSync(s, d);
      else copyFileSync(s, d);
    } catch (e) {
      failed.push(`${name}: ${e.message}`);
    }
  }
  if (failed.length) throw new Error(`复制失败 ${failed.length} 项（如 ${failed[0]}）`);
}

/**
 * 递归删除目录（不进回收站，仅用于「移动」的删源与清理半成品）。返回未能删除的项数。
 * ⚠️ 必须用 lstatSync：遇到符号链接/目录联接只删链接本身，否则 junction 会把操作引到目录树之外。
 */
function removeDirRecursive(dir) {
  let failed = 0;
  for (const name of readdirSync(dir, { encoding: 'utf8' })) {
    const p = join(dir, name);
    try {
      const st = lstatSync(p);
      if (st.isSymbolicLink()) { unlinkSync(p); continue; }
      if (st.isDirectory()) failed += removeDirRecursive(p);
      else unlinkSync(p);
    } catch (e) {
      failed++;
      console.error(`Drive Opener: 删除失败 ${name}: ${e.message}`);
    }
  }
  if (failed === 0) { try { rmdirSync(dir); } catch (_) { failed++; } }
  return failed;
}

/** 复制单个路径（文件或目录）。失败必抛出，且不留半成品。onProgress(doneBytes, doneFiles) 可选。 */
async function copyPath(src, dest, onProgress) {
  if (!lstatSync(src).isDirectory()) {
    try { await copyFileAsync(src, dest, onProgress); return; }
    catch (_) {
      try { unlinkSync(dest); } catch (_) { /* 忽略 */ }
      if (onProgress) onProgress(0, 0); // 流式复制可能已报过一部分，回退前先清零
      copyFileSync(src, dest); // 同步兜底，失败抛出
      if (onProgress) { let sz = 0; try { sz = statSync(src).size; } catch (_) { /* 忽略 */ } onProgress(sz, 1); }
      return;
    }
  }
  try {
    await copyDirWithRobocopy(src, dest, onProgress);
  } catch (_) {
    try { removeDirRecursive(dest); } catch (_) { /* 忽略 */ } // 清掉 robocopy 的半成品再重来
    if (onProgress) onProgress(0, 0);
    copyDirRecursiveSync(src, dest); // 失败抛出（同步期间 UI 线程被占用，进度由结束后的统计补齐）
  }
}

/** 移动单个路径：同盘 rename → 跨盘/占用时 复制+删源。删源失败会抛出（已复制但源还在）。 */
async function movePath(src, dest, onProgress, onPhase) {
  try { renameSync(src, dest); return; } catch (_) { /* 跨盘符或被占用 */ }
  await copyPath(src, dest, onProgress);
  if (onPhase) { onPhase('cleanup'); await sleep(50); } // 先让「正在清理源文件」画出来，再进入同步删除
  if (lstatSync(src).isDirectory()) {
    const left = removeDirRecursive(src);
    if (left > 0) throw new Error(`已复制到目标，但源目录还有 ${left} 项未能删除（可能被占用或只读）`);
  } else {
    try { unlinkSync(src); } catch (e) { throw new Error(`已复制到目标，但源未删除：${e.message}`); }
  }
}

/**
 * 统一的「复制/移动」入口（粘贴、拖放、系统剪贴板粘贴共用）。
 * items: [{ src, name? }]；mode: 'copy' | 'move'
 * hooks（可选）：
 *   onScan({ files, bytes, currentName, itemIndex, itemCount })
 *   onProgress({ doneBytes, totalBytes, doneFiles, totalFiles, currentName, itemIndex, itemCount, mode })
 *   onPhase('cleanup', name)
 * 返回 { ok, failed: [{name, error}], skipped: [{name, reason}] }
 */
async function transferItems(items, destDir, mode, hooks = {}) {
  const result = { ok: 0, failed: [], skipped: [] };
  const { onScan, onProgress, onPhase } = hooks;
  if (!destDir || !existsSync(destDir)) {
    for (const it of items) result.failed.push({ name: it.name || (it.src ? basename(it.src) : '未知文件'), error: '目标文件夹不存在' });
    return result;
  }

  // ① 预检：源不存在 / 目标在源内部 / 剪切回原目录（空操作）在扫描前先排除
  const jobs = [];
  for (const it of items) {
    const src = it.src;
    const label = it.name || (src ? basename(src) : '未知文件');
    if (!src || !existsSync(src)) { result.failed.push({ name: label, error: '源文件不存在（可能已被移动或删除）' }); continue; }
    if (isPathInside(destDir, src)) { result.skipped.push({ name: label, reason: '不能移动到它自己或它的子目录' }); continue; }
    // 剪切回原目录 = 空操作（否则会被 safeDestPath 改名成 "xxx (1)"，原名消失）
    if (mode === 'move' && samePath(dirname(src), destDir)) { result.skipped.push({ name: label, reason: '已在目标文件夹中' }); continue; }
    jobs.push({ src, label, name: it.name });
  }
  if (!jobs.length) return result;

  // ② 统计总量（进度条分母）：同盘「移动」走 rename 瞬间完成，不扫描；其余任务统计字节与文件数
  const jobSizes = new Array(jobs.length);
  let totalBytes = 0, totalFiles = 0;
  for (let i = 0; i < jobs.length; i++) {
    const job = jobs[i];
    if (mode === 'move' && sameVolume(job.src, destDir)) { jobSizes[i] = { bytes: 0, files: 0 }; continue; }
    const size = await scanPathSize(job.src, (files, bytes) => {
      if (onScan) onScan({ files: totalFiles + files, bytes: totalBytes + bytes, currentName: job.label, itemIndex: i, itemCount: jobs.length });
    });
    jobSizes[i] = size;
    totalBytes += size.bytes;
    totalFiles += size.files;
    if (onScan) onScan({ files: totalFiles, bytes: totalBytes, currentName: job.label, itemIndex: i, itemCount: jobs.length });
  }

  let baseBytes = 0, baseFiles = 0;
  const emitProgress = (i, job, doneBytes, doneFiles) => {
    if (!onProgress) return;
    onProgress({
      mode, currentName: job.label,
      itemIndex: i, itemCount: jobs.length,
      doneBytes: baseBytes + (doneBytes || 0),
      doneFiles: baseFiles + (doneFiles || 0),
      totalBytes, totalFiles,
    });
  };
  emitProgress(0, jobs[0], 0, 0);

  // ③ 逐个执行（dest 在循环内计算：多个同名源时 safeDestPath 的序号要能看到前一项已落盘）
  for (let i = 0; i < jobs.length; i++) {
    const job = jobs[i];
    const size = jobSizes[i] || { bytes: 0, files: 0 };
    try {
      const dest = safeDestPath(job.name ? join(destDir, job.name) : job.src, destDir);
      const onItemProgress = (doneBytes, doneFiles) => emitProgress(i, job, doneBytes, doneFiles);
      if (mode === 'move') {
        await movePath(job.src, dest, onItemProgress, (phase) => { if (onPhase) onPhase(phase, job.label); });
      } else {
        await copyPath(job.src, dest, onItemProgress);
      }
      result.ok++;
    } catch (e) {
      result.failed.push({ name: job.label, error: e.message });
    }
    baseBytes += size.bytes;
    baseFiles += size.files;
    emitProgress(i, job, 0, 0);
  }
  return result;
}

/* ---------- WPS Office（COM） ---------- */
let _wpsInstalled; // undefined = 未探测
let _wpsProbing = null;
/** 同步读取 WPS 探测结果（undefined = 还没探测完；绝不在 UI 线程上同步起 COM） */
function getWpsInstalled() { return _wpsInstalled; }
/** 异步探测 WPS（结果缓存；COM 冷启动可能几秒，所以不阻塞界面） */
function probeWpsAsync() {
  if (_wpsInstalled !== undefined) return Promise.resolve(_wpsInstalled);
  if (_wpsProbing) return _wpsProbing;
  _wpsProbing = runPowershell(`
    try { $a = New-Object -ComObject Kwps.Application; $a.Quit(); Write-Output '1' } catch { Write-Output '0' }
  `, { timeout: 30000 }).then(out => {
    _wpsInstalled = out.trim() === '1';
    return _wpsInstalled;
  }).catch(() => { _wpsInstalled = false; return false; }).finally(() => { _wpsProbing = null; });
  return _wpsProbing;
}

/** WPS COM 统一执行：脚本返回 'ok' 视为成功，否则视为错误信息（finally 保证 Quit，不留隐藏进程锁文件） */
async function runWpsCom(comType, body, { quit = true } = {}) {
  const script = `
    $app = $null
    try {
      $app = New-Object -ComObject ${comType}
      $app.Visible = $false
      ${body}
      Write-Output 'ok'
    } catch { Write-Output ('ERR:' + $_.Exception.Message) }
    finally { if ($app -ne $null) { try { $app.Quit() } catch {} } }
  `;
  const out = (await runPowershell(script, { timeout: 120000 })).trim();
  if (out === 'ok') return;
  throw new Error(out.replace(/^ERR:/, '') || 'WPS 操作失败');
}

const COM = { word: 'Kwps.Application', excel: 'Ket.Application', ppt: 'Kwpp.Application' };
// SaveAs 格式常量是「按应用」的：Word 的 17 是 PDF，Excel 是 0，PowerPoint 是 32（混用会直接报错）
const SAVE_AS = {
  [COM.word]: { pdf: 17, docx: 16, txt: 7 },
  [COM.excel]: { pdf: 0, xlsx: 51, csv: 6 },
  [COM.ppt]: { pdf: 32, pptx: 24 },
};
function officeComOf(ext) {
  if (['.doc', '.docx'].includes(ext)) return COM.word;
  if (['.xls', '.xlsx'].includes(ext)) return COM.excel;
  if (['.ppt', '.pptx'].includes(ext)) return COM.ppt;
  return null;
}
const psq = (p) => `'${String(p).replace(/'/g, "''")}'`;
// 三种应用的对象模型不同：Word 是 Documents，Excel 是 Workbooks，PowerPoint 是 Presentations
const objOf = (com) => (com === COM.excel ? '$wb' : com === COM.ppt ? '$pres' : '$doc');
const collOf = (com) => (com === COM.excel ? 'Workbooks' : com === COM.ppt ? 'Presentations' : 'Documents');
const officeOpen = (com, p) => `${objOf(com)} = $app.${collOf(com)}.Open(${psq(p)})`;
const officeSaveAs = (com, out, fmt) => `${objOf(com)}.SaveAs(${psq(out)}, ${fmt})`;
const officeClose = (com) => `${objOf(com)}.Close()`;

async function convertToPDF(srcPath) {
  const ext = extOf(srcPath);
  const com = officeComOf(ext);
  if (!com) { new Notice('不支持的文件格式'); return false; }
  const pdfPath = srcPath.slice(0, -ext.length) + '.pdf';
  try {
    await runWpsCom(com, `${officeOpen(com, srcPath)}; ${officeSaveAs(com, pdfPath, SAVE_AS[com].pdf)}; ${officeClose(com)}`);
    new Notice(`已转换为 PDF：${basename(pdfPath)}`);
    return true;
  } catch (e) { new Notice(`转换失败：${e.message}`); return false; }
}

async function mergePDFs(filePaths) {
  if (filePaths.length < 2) { new Notice('⚠️ 请选择至少 2 个 PDF 文件'); return; }
  const outPath = join(dirname(filePaths[0]), '合并_' + Date.now() + '.pdf');
  try {
    await runWpsCom(COM.word, `$pdf = $app.PdfMergeDocuments(@(${filePaths.map(psq).join(', ')})); $pdf.SaveAs(${psq(outPath)})`);
    new Notice(`✅ PDF 已合并: ${basename(outPath)}`);
  } catch (e) { new Notice(`❌ 合并失败: ${e.message}\n提示：需要 WPS 专业版`); }
}

/** 无 7-Zip 时用 PowerShell 压缩为 ZIP（5.1 的 Compress-Archive 不接受目录，需先汇总到临时目录） */
function compressWithPowerShell(targets, zipPath) {
  return runPowershell(`
    $sources = @(${targets.map(psq).join(', ')});
    $dest = ${psq(zipPath)};
    $hasDir = $false;
    foreach ($src in $sources) { if (Test-Path $src -PathType Container) { $hasDir = $true; break } }
    if ($hasDir) {
      $tempDir = Join-Path $env:TEMP ('de_zip_' + [System.Guid]::NewGuid().ToString('N'));
      New-Item -ItemType Directory -Path $tempDir -Force | Out-Null;
      try {
        foreach ($src in $sources) {
          $leaf = Split-Path $src -Leaf
          $target = Join-Path $tempDir $leaf
          # 跨文件夹多选时可能撞名：撞名的加序号，避免后一项把前一项悄悄盖掉
          if (Test-Path $target) {
            $base = [System.IO.Path]::GetFileNameWithoutExtension($leaf); $ext = [System.IO.Path]::GetExtension($leaf); $n = 1
            do { $target = Join-Path $tempDir ("$base ($n)$ext"); $n++ } while (Test-Path $target)
          }
          Copy-Item -Path $src -Destination $target -Recurse -Force
        }
        Get-ChildItem -Path $tempDir | Compress-Archive -DestinationPath $dest -Force;
      } finally { Remove-Item -Path $tempDir -Recurse -Force -ErrorAction SilentlyContinue }
    } else {
      Compress-Archive -Path $sources -DestinationPath $dest -Force;
    }
    Write-Output 'ok';
  `, { timeout: 10 * 60 * 1000 }).then(out => {
    if (out.trim() !== 'ok') throw new Error('PowerShell 压缩失败');
  });
}

/* ---------- 文件类型图标（macOS 风格：白色纸张 + 彩色扩展名角标） ---------- */
const ICON_COLORS = {
  pdf: ['#FF3B30', 'PDF'], word: ['#2F6FDE', 'DOC'], excel: ['#34A853', 'XLS'], ppt: ['#FF9500', 'PPT'],
  image: ['#AF52DE', 'IMG'], audio: ['#FF2D55', 'AUD'], video: ['#5856D6', 'VID'],
  archive: ['#B8860B', 'ZIP'], code: ['#30B0C7', 'CODE'], exe: ['#48484A', 'EXE'],
  text: ['#636366', 'TXT'], file: ['#AEAEB2', ''],
};
function iconCategory(name) {
  const ext = extOf(name);
  if (EXT.pdf.has(ext)) return 'pdf';
  if (['.doc', '.docx'].includes(ext)) return 'word';
  if (['.xls', '.xlsx'].includes(ext)) return 'excel';
  if (['.ppt', '.pptx'].includes(ext)) return 'ppt';
  if (EXT.image.has(ext)) return 'image';
  if (EXT.audio.has(ext)) return 'audio';
  if (EXT.video.has(ext)) return 'video';
  if (EXT.archive.has(ext)) return 'archive';
  if (EXT.code.has(ext)) return 'code';
  if (EXT.exe.has(ext)) return 'exe';
  if (ext === '.md') return 'md';
  if (EXT.text.has(ext)) return 'text';
  return 'file';
}

const FOLDER_SVG = '<svg class="de-ficon" viewBox="0 0 24 24" aria-hidden="true">'
  + '<path d="M2 6.2A2.2 2.2 0 0 1 4.2 4h4.3c.6 0 1.2.25 1.6.7l1.1 1.3h8.6A2.2 2.2 0 0 1 22 8.2v9.6a2.2 2.2 0 0 1-2.2 2.2H4.2A2.2 2.2 0 0 1 2 17.8z" fill="#1B7FD6"/>'
  + '<path d="M2 9.4c0-.9.7-1.6 1.6-1.6h16.8c.9 0 1.6.7 1.6 1.6v8.4a2.2 2.2 0 0 1-2.2 2.2H4.2A2.2 2.2 0 0 1 2 17.8z" fill="#4DB8FF"/>'
  + '</svg>';

function pageSvg(color, glyph) {
  const badge = glyph
    ? `<rect x="3.5" y="13" width="17" height="8.2" rx="2.2" fill="${color}"/>`
      + `<text x="12" y="19.3" text-anchor="middle" font-size="${glyph.length > 3 ? 5 : 5.8}" font-weight="700" `
      + 'font-family="-apple-system,\'Segoe UI\',sans-serif" fill="#fff">' + glyph + '</text>'
    : '';
  return '<svg class="de-ficon" viewBox="0 0 24 24" aria-hidden="true">'
    + '<path d="M6.4 2h7.3L19.5 7.8V20a2 2 0 0 1-2 2H6.4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2z" fill="var(--de-icon-page,#fff)" stroke="rgba(128,128,128,.38)" stroke-width=".9"/>'
    + '<path d="M13.6 2.2v5.6h5.6" fill="none" stroke="rgba(128,128,128,.38)" stroke-width=".9"/>'
    + badge + '</svg>';
}

/** 文件/文件夹图标（SVG 字符串） */
function fileIconSvg(name, isDir) {
  if (isDir) return FOLDER_SVG;
  const cat = iconCategory(name);
  if (cat === 'md') return pageSvg('#636366', 'MD');
  const [color, glyph] = ICON_COLORS[cat] || ICON_COLORS.file;
  return pageSvg(color, glyph);
}

/* ===================================================================
   ③ 弹窗
   =================================================================== */
const modalShell = (contentEl, title, subtitle) => {
  contentEl.empty();
  contentEl.addClass('de-modal');
  contentEl.createEl('h2', { text: title, cls: 'de-modal-title' });
  if (subtitle) contentEl.createEl('p', { text: subtitle, cls: 'de-modal-sub' });
  return contentEl;
};

/**
 * 传输进度浮层（右下角卡片，沿用 .de-root 设计变量，macOS 风格）。
 * 大文件夹复制/移动时显示百分比、当前项、已处理大小与剩余时间；
 * 完成后明确显示「已移动/已复制 N 项到「目标」」并保留数秒，失败时红色常驻直到手动关闭。
 */
class TransferPanel {
  constructor(rootEl) {
    this.rootEl = rootEl;
    this.mode = 'copy';
    this.itemCount = 0;
    this.destDir = '';
    this.phase = 'idle'; // preparing | scanning | running | cleanup | done | failed
    this.startedAt = 0;
    this.totalBytes = 0;
    this.totalFiles = 0;
    this.doneBytes = 0;
    this.doneFiles = 0;
    this.itemIndex = 0;
    this.currentName = '';
    this._lastPaint = 0;
    this._paintTimer = null;
    this._autoHideTimer = null;
    this._pending = null;
    this._build();
  }

  _build() {
    const el = this.el = this.rootEl.createDiv({ cls: 'de-transfer' });
    el.setAttr('role', 'status');
    el.setAttr('aria-live', 'polite');
    el.style.display = 'none';

    const head = el.createDiv({ cls: 'de-transfer-head' });
    this.iconEl = head.createSpan({ cls: 'de-transfer-icon' });
    this.titleEl = head.createDiv({ cls: 'de-transfer-title' });
    this.pctEl = head.createDiv({ cls: 'de-transfer-pct' });
    this.closeBtn = head.createEl('button', { cls: 'de-transfer-close', attr: { 'aria-label': '关闭', title: '关闭' } });
    setIcon(this.closeBtn, 'x');
    this.closeBtn.addEventListener('click', () => this.hide());

    const track = el.createDiv({ cls: 'de-transfer-track' });
    this.fillEl = track.createDiv({ cls: 'de-transfer-fill' });
    this.detailEl = el.createDiv({ cls: 'de-transfer-detail' });
    this.statsEl = el.createDiv({ cls: 'de-transfer-stats' });
  }

  _clearTimers() {
    if (this._paintTimer) { clearTimeout(this._paintTimer); this._paintTimer = null; }
    if (this._autoHideTimer) { clearTimeout(this._autoHideTimer); this._autoHideTimer = null; }
  }

  _verb() { return this.mode === 'move' ? '移动' : '复制'; }

  _reset() {
    this._clearTimers();
    this._pending = null;
    this.el.className = 'de-transfer';
    this.el.style.display = '';
    this.closeBtn.style.display = 'none';
    this.fillEl.style.width = '0%';
    this.pctEl.setText('');
    this.detailEl.setText('');
    this.detailEl.removeAttribute('title');
    this.statsEl.setText('');
    this.el.classList.add('is-indeterminate');
  }

  /** 开始一次新任务 */
  start({ mode, itemCount, destDir }) {
    this._reset();
    this.mode = mode === 'move' ? 'move' : 'copy';
    this.itemCount = itemCount;
    this.destDir = destDir;
    this.phase = 'preparing';
    this.startedAt = Date.now();
    this.totalBytes = 0; this.totalFiles = 0;
    this.doneBytes = 0; this.doneFiles = 0;
    this.itemIndex = 0; this.currentName = '';
    setIcon(this.iconEl, this.mode === 'move' ? 'move' : 'copy');
    this.titleEl.setText(`正在${this._verb()} ${itemCount} 项…`);
    this.detailEl.setText('正在计算文件大小…');
  }

  /** 扫描阶段（统计总大小） */
  scan(info) {
    if (this.phase !== 'preparing' && this.phase !== 'scanning') return;
    if (!this.el.isConnected) return;
    this.phase = 'scanning';
    this.el.classList.add('is-indeterminate');
    this.titleEl.setText(`正在统计文件…（${this._verb()} ${this.itemCount} 项）`);
    this.detailEl.setText(info.currentName || '');
    this.statsEl.setText(`已找到 ${Number(info.files || 0).toLocaleString()} 个文件 · ${formatSize(info.bytes || 0)}`);
  }

  /** 复制/移动进行中（约每 100ms 重绘一次，避免刷屏） */
  update(info) {
    if (this.phase === 'failed' || this.phase === 'done') return;
    this._pending = info;
    if (this._paintTimer) return;
    const wait = Math.max(0, 100 - (Date.now() - this._lastPaint));
    this._paintTimer = setTimeout(() => {
      this._paintTimer = null;
      const p = this._pending; this._pending = null;
      if (p) this._paint(p);
    }, wait);
  }

  _paint(info) {
    if (!this.el.isConnected || this.phase === 'cleanup' || this.phase === 'done' || this.phase === 'failed') return;
    this.phase = 'running';
    this._lastPaint = Date.now();
    this.totalBytes = info.totalBytes || 0;
    this.totalFiles = info.totalFiles || 0;
    this.doneBytes = info.doneBytes || 0;
    this.doneFiles = info.doneFiles || 0;
    this.itemIndex = info.itemIndex || 0;
    this.currentName = info.currentName || '';

    let ratio = null;
    if (this.totalBytes > 0) ratio = this.doneBytes / this.totalBytes;
    else if (this.totalFiles > 0) ratio = this.doneFiles / this.totalFiles;
    else if (this.itemCount > 0) ratio = this.itemIndex / this.itemCount;

    const elapsed = (Date.now() - this.startedAt) / 1000;
    let remainTxt = '';
    if (ratio !== null && ratio > 0.005 && ratio < 1 && elapsed > 1) {
      const remain = elapsed * (1 - ratio) / ratio;
      if (isFinite(remain) && remain >= 1) remainTxt = `剩余约 ${formatDuration(remain)}`;
    }

    const multi = this.itemCount > 1;
    this.titleEl.setText(`正在${this._verb()} ${this.itemCount} 项${multi ? `（第 ${Math.min(this.itemIndex + 1, this.itemCount)}/${this.itemCount} 项）` : ''}`);
    this.detailEl.setText(this.currentName);
    if (ratio === null) {
      this.el.classList.add('is-indeterminate');
      this.pctEl.setText('');
    } else {
      const pct = Math.max(0, Math.min(100, ratio * 100));
      this.el.classList.remove('is-indeterminate');
      this.fillEl.style.width = pct.toFixed(1) + '%';
      this.pctEl.setText((pct >= 99.95 ? 100 : Math.floor(pct)) + '%');
    }
    const sizeTxt = this.totalBytes > 0
      ? `${formatSize(this.doneBytes)} / ${formatSize(this.totalBytes)}`
      : (this.totalFiles > 0 ? `${this.doneFiles.toLocaleString()} / ${this.totalFiles.toLocaleString()} 个文件` : '');
    this.statsEl.setText([sizeTxt, remainTxt].filter(Boolean).join(' · '));
  }

  /** 移动任务的删源阶段 */
  cleanup(name) {
    if (this.phase === 'done' || this.phase === 'failed') return;
    if (!this.el.isConnected) return;
    this.phase = 'cleanup';
    this.el.classList.remove('is-indeterminate');
    this.fillEl.style.width = '100%';
    this.pctEl.setText('100%');
    this.titleEl.setText('正在清理源文件…');
    this.detailEl.setText(name || this.currentName || '');
    this.statsEl.setText('复制已完成，正在删除源文件');
  }

  /** 结束：明确显示成功/失败结果（成功 8 秒后自动收起，失败常驻直到关闭） */
  finish(result, { mode, destDir, elapsed }) {
    this._clearTimers();
    this._pending = null;
    if (!this.el.isConnected) return;
    const verb = mode === 'move' ? '移动' : '复制';
    const failed = result.failed || [];
    const skipped = result.skipped || [];
    const ok = result.ok || 0;
    const destName = basename(destDir || '') || destDir || '';
    const timeTxt = `耗时 ${formatDuration((elapsed || 0) / 1000)}`;
    const skipText = skipped.length ? `${skipped.length} 项已跳过：${skipped[0].name}（${skipped[0].reason}）` : '';
    this.detailEl.setText('');
    this.detailEl.removeAttribute('title');
    this.closeBtn.style.display = '';
    this.el.classList.remove('is-indeterminate');

    if (failed.length) {
      this.phase = 'failed';
      this.el.classList.add('is-failed');
      setIcon(this.iconEl, 'alert-triangle');
      this.titleEl.setText(ok ? `已${verb} ${ok} 项，但 ${failed.length} 项失败` : `${verb}失败（${failed.length} 项）`);
      const first = failed[0];
      const detail = first ? `${first.name}：${first.error}` : '';
      this.detailEl.setText(detail);
      if (detail) this.detailEl.setAttribute('title', detail);
      this.statsEl.setText(`${timeTxt}${mode === 'move' && !ok ? ' · 源文件未删除' : ''}`);
      this.pctEl.setText('');
      return; // 失败结果不自动消失，等用户关闭
    }

    this.phase = 'done';
    this.el.classList.add('is-done');
    setIcon(this.iconEl, 'check');
    this.fillEl.style.width = '100%';
    this.pctEl.setText('100%');
    if (!ok) this.titleEl.setText(skipped.length ? `已跳过 ${skipped.length} 项` : '没有可操作的项目');
    else this.titleEl.setText(`已${verb} ${ok} 项到「${destName}」`);
    this.detailEl.setText(skipText);
    if (skipText) this.detailEl.setAttribute('title', skipText);
    this.statsEl.setText(timeTxt);
    this._autoHideTimer = setTimeout(() => { this._autoHideTimer = null; this.hide(); }, 8000);
  }

  hide() {
    this._clearTimers();
    this._pending = null;
    if (this.el && this.el.isConnected) this.el.style.display = 'none';
  }

  destroy() {
    this._clearTimers();
    try { this.el.remove(); } catch (_) { /* 忽略 */ }
  }
}

class ConfirmDeleteModal extends Modal {
  constructor(app, message, onConfirm) {
    super(app);
    this.message = message;
    this.onConfirm = onConfirm;
    this._done = false;
  }

  onOpen() {
    const { contentEl } = this;
    modalShell(contentEl, '确认删除');
    contentEl.createDiv({ cls: 'de-danger-box' }).innerHTML = this.message;
    const row = contentEl.createDiv({ cls: 'de-modal-actions' });
    const cancelBtn = row.createEl('button', { text: '取消' });
    cancelBtn.addEventListener('click', () => this.close());
    const confirmBtn = row.createEl('button', { text: '永久删除', cls: 'mod-warning de-btn-danger' });
    confirmBtn.addEventListener('click', () => this.doDelete());
    setTimeout(() => cancelBtn.focus(), 50);
  }

  doDelete() {
    if (this._done) return;
    this._done = true;
    if (this.onConfirm) this.onConfirm(true);
    this.close();
  }

  onClose() {
    this.contentEl.empty();
    // 用 Esc / 点遮罩关闭时也要回调，否则调用方的 await 永久挂起
    if (!this._done) {
      this._done = true;
      if (this.onConfirm) this.onConfirm(false);
    }
  }
}

class FilePreviewModal extends Modal {
  constructor(app, filePath) {
    super(app);
    this.filePath = filePath;
  }

  onOpen() {
    const { contentEl } = this;
    const name = basename(this.filePath);
    modalShell(contentEl, name, fileKind(name, false));
    const contentArea = contentEl.createDiv({ cls: 'de-preview-body' });
    const ext = extOf(name);

    try {
      if (isImageFile(name)) {
        // 先用 file:// 直接让 Chromium 解码（不进 JS 内存）；个别格式/环境下读不到再退回 base64，再不行显示图标
        const st = statSync(this.filePath);
        const img = contentArea.createEl('img', { cls: 'de-modal-img', attr: { src: fileUrl(this.filePath), alt: name } });
        img.addEventListener('error', () => {
          if (st.size > 20 * 1024 * 1024 || img.dataset.retried) { img.replaceWith(createFragment(fileIconSvg(name, false))); return; }
          img.dataset.retried = '1';
          const mime = { '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.gif': 'image/gif',
            '.bmp': 'image/bmp', '.webp': 'image/webp', '.svg': 'image/svg+xml' };
          try { img.src = `data:${mime[ext] || 'image/png'};base64,${readFileSync(this.filePath).toString('base64')}`; }
          catch (_) { img.replaceWith(createFragment(fileIconSvg(name, false))); }
        });
      } else if (ext === '.pdf') {
        contentArea.createEl('iframe', { attr: { src: fileUrl(this.filePath) }, cls: 'de-modal-frame' });
      } else if (isTextFile(name)) {
        const text = readTextHead(this.filePath);
        const pre = contentArea.createEl('pre', { cls: 'de-modal-text', text: text.slice(0, 50000) });
        if (text.length > 50000) contentArea.createEl('p', { text: '文件较大，仅显示前 50,000 个字符', cls: 'de-modal-sub' });
        void pre;
      } else {
        const s = statSync(this.filePath);
        contentArea.createDiv({ cls: 'de-modal-facts' })
          .createDiv({ cls: 'de-fact', text: `${formatSize(s.size)} · ${formatDate(s.mtime)}` });
        contentArea.createEl('p', { text: '此类型不支持预览，可在系统中打开查看。', cls: 'de-modal-sub' });
      }
    } catch (e) {
      contentArea.createEl('p', { text: `预览失败：${e.message}`, cls: 'de-err' });
    }

    const row = contentEl.createDiv({ cls: 'de-modal-actions' });
    row.createEl('button', { text: '在系统中打开' }).addEventListener('click', () => { openWithSystem(this.filePath); this.close(); });
    row.createEl('button', { text: '关闭', cls: 'mod-cta' }).addEventListener('click', () => this.close());
  }

  onClose() { this.contentEl.empty(); }
}

class BatchRenameModal extends Modal {
  constructor(app, filePaths, onComplete) {
    super(app);
    this.filePaths = filePaths;
    this.onComplete = onComplete;
    this.pattern = '';
    this.replacement = '';
    this.useRegex = false;
    this.previewResults = [];
  }

  onOpen() {
    const { contentEl } = this;
    modalShell(contentEl, '批量重命名', `已选 ${this.filePaths.length} 个文件`);

    new Setting(contentEl)
      .setName('查找')
      .addText(tc => tc.setPlaceholder('要替换的文本或正则').onChange(v => { this.pattern = v; this.updatePreview(); }));
    new Setting(contentEl)
      .setName('替换为')
      .addText(tc => tc.setPlaceholder('替换文本（支持 $1、$2）').onChange(v => { this.replacement = v; this.updatePreview(); }));
    new Setting(contentEl)
      .setName('使用正则表达式')
      .addToggle(tc => tc.setValue(this.useRegex).onChange(v => { this.useRegex = v; this.updatePreview(); }));

    const presets = [
      { label: '序号前缀', fn: () => this.applyPreset('index') },
      { label: '去除空格', fn: () => { this.pattern = '\\s+'; this.replacement = '_'; this.useRegex = true; this.updatePreview(); } },
      { label: '转小写', fn: () => { this.pattern = ''; this.previewResults = this.mapNames(n => n.toLowerCase()); this.renderPreview(); } },
      { label: '日期前缀', fn: () => {
        const d = new Date();
        const stamp = `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}_`;
        this.pattern = '^'; this.replacement = stamp; this.useRegex = false; this.updatePreview();
      } },
    ];
    const presetRow = contentEl.createDiv({ cls: 'de-preset-row' });
    for (const p of presets) presetRow.createEl('button', { text: p.label }).onclick = p.fn;

    this.previewEl = contentEl.createDiv({ cls: 'de-rename-preview' });
    this.updatePreview();

    const row = contentEl.createDiv({ cls: 'de-modal-actions' });
    row.createEl('button', { text: '取消' }).addEventListener('click', () => this.close());
    row.createEl('button', { text: '执行重命名', cls: 'mod-cta' }).addEventListener('click', () => this.executeRename());
  }

  mapNames(fn) {
    return this.filePaths.map(fp => {
      const oldName = basename(fp);
      const newName = fn(oldName);
      return { oldPath: fp, newPath: join(dirname(fp), newName), name: oldName, newName };
    });
  }

  applyPreset(type) {
    if (type === 'index') {
      const sorted = [...this.filePaths].sort((a, b) => a.localeCompare(b, 'zh-CN'));
      const digits = String(sorted.length).length;
      this.previewResults = sorted.map((fp, i) => {
        const oldName = basename(fp);
        const newName = `${String(i + 1).padStart(digits, '0')}_${oldName}`;
        return { oldPath: fp, newPath: join(dirname(fp), newName), name: oldName, newName };
      });
      this.renderPreview();
    }
  }

  updatePreview() {
    if (!this.pattern) {
      this.previewResults = this.mapNames(n => n);
    } else {
      this.previewResults = this.mapNames(oldName => {
        try {
          return this.useRegex
            ? oldName.replace(new RegExp(this.pattern, 'g'), this.replacement)
            : oldName.split(this.pattern).join(this.replacement);
        } catch (_) {
          return oldName + '  [正则错误]';
        }
      });
    }
    this.renderPreview();
  }

  renderPreview() {
    this.previewEl.empty();
    const table = this.previewEl.createEl('table', { cls: 'de-rename-table' });
    const hrow = table.createEl('thead').createEl('tr');
    hrow.createEl('th', { text: '原名称' });
    hrow.createEl('th', { text: '新名称' });
    const tbody = table.createEl('tbody');
    for (const r of this.previewResults) {
      const changed = r.name !== r.newName && r.newName && !r.newName.includes('[正则错误]');
      const row = tbody.createEl('tr');
      row.createEl('td', { text: r.name });
      row.createEl('td', { text: r.newName || '(空)', cls: changed ? 'de-changed' : '' });
    }
  }

  executeRename() {
    let success = 0;
    const failed = [];
    const invalid = (n) => !n || n.includes('[正则错误]') || /[\\/:*?"<>|]/.test(n) || n === '.' || n === '..';
    for (const r of this.previewResults) {
      if (r.name === r.newName) continue;
      try {
        // 仅大小写不同的改名不算撞名（existsSync 在 Windows 上不区分大小写）
        const collides = existsSync(r.newPath) && !samePath(r.oldPath, r.newPath);
        if (invalid(r.newName) || collides) { failed.push(r.name); continue; }
        renameSync(r.oldPath, r.newPath); // 已查重，不会静默覆盖
        success++;
      } catch (_) { failed.push(r.name); }
    }
    new Notice(failed.length ? `重命名完成：${success} 成功，${failed.length} 失败（重名或含非法字符）` : `已重命名 ${success} 个文件`);
    if (this.onComplete) this.onComplete();
    this.close();
  }

  onClose() { this.contentEl.empty(); }
}

/** 剪贴板历史（多点粘贴） */
class PasteSelectModal extends Modal {
  constructor(app, view) {
    super(app);
    this.view = view;
  }

  onOpen() {
    const { contentEl } = this;
    modalShell(contentEl, '剪贴板历史', '选择要粘贴的内容');
    const items = this.view.clipboardItems;

    if (items.length === 0) {
      contentEl.createEl('p', { text: '剪贴板为空', cls: 'de-modal-sub' });
    }
    const list = contentEl.createDiv({ cls: 'de-clip-list' });
    items.forEach((item, i) => {
      const row = list.createDiv({ cls: 'de-clip-row' });
      const info = row.createDiv({ cls: 'de-clip-info' });
      const names = item.sources.slice(0, 3).map(p => basename(p)).join('、');
      info.createDiv({ cls: 'de-clip-title', text: `${item.action === 'cut' ? '剪切' : '复制'} · ${new Date(item.timestamp).toLocaleTimeString()}` });
      info.createDiv({ cls: 'de-clip-desc', text: names + (item.sources.length > 3 ? ` 等 ${item.sources.length} 项` : '') });
      const btns = row.createDiv({ cls: 'de-clip-btns' });
      btns.createEl('button', { text: '粘贴', cls: 'mod-cta' }).addEventListener('click', async () => {
        this.close();
        await this.view.pasteClipboardItem(item);
      });
      const del = btns.createEl('button', { text: '删除' });
      del.addEventListener('click', () => { this.view.removeClipboardItem(item); this.onOpen(); });
    });

    const row = contentEl.createDiv({ cls: 'de-modal-actions' });
    if (items.length) row.createEl('button', { text: '清空' }).addEventListener('click', () => { this.view.clearClipboard(); this.onOpen(); });
    row.createEl('button', { text: '关闭' }).addEventListener('click', () => this.close());
  }

  onClose() { this.contentEl.empty(); }
}

/** 文件工具（WPS / 压缩 / 打印） */
class WPSToolModal extends Modal {
  constructor(app, view, filePaths) {
    super(app);
    this.view = view;
    this.filePaths = filePaths;
    this.wpsInstalled = getWpsInstalled(); // undefined = 探测中（异步补齐后重绘）
    this.sevenZInstalled = is7zInstalled();
  }

  onOpen() {
    const { contentEl } = this;
    modalShell(contentEl, '文件工具', `当前 ${this.filePaths.length} 个文件`);
    if (this.wpsInstalled === undefined) {
      // WPS 的 COM 冷启动可能要几秒：异步探测，完成后重绘，不卡住界面
      contentEl.createEl('p', { text: '正在检测 WPS Office…', cls: 'de-modal-sub' });
      probeWpsAsync().then(ok => { this.wpsInstalled = ok; if (this.contentEl.isConnected) this.onOpen(); });
    } else if (!this.wpsInstalled) {
      contentEl.createEl('p', { text: '未检测到 WPS Office，Office 相关功能不可用', cls: 'de-warn' });
    }

    const allOffice = this.filePaths.every(isOfficeFile);
    const allPDF = this.filePaths.every(isPDFFile);
    const allImage = this.filePaths.every(isImageFile);
    const one = this.filePaths.length === 1;
    const com = one ? officeComOf(extOf(this.filePaths[0])) : null;

    if (allOffice || allPDF) {
      contentEl.createEl('h3', { text: '文档转换' });
      if (allOffice) {
        this.addBtn('转换为 PDF', '批量另存为 PDF', () => { batchConvertToPDF(this.filePaths); this.close(); });
        if (one && com && SAVE_AS[com].txt) this.addBtn('转换为 TXT', '另存为纯文本', () => { convertFormat(this.filePaths[0], 'txt'); this.close(); });
        if (one && com && SAVE_AS[com].csv) this.addBtn('转换为 CSV', '另存为逗号分隔文本', () => { convertFormat(this.filePaths[0], 'csv'); this.close(); });
      }
      if (allPDF) {
        this.addBtn('合并 PDF', `合并 ${this.filePaths.length} 个 PDF`, () => { mergePDFs(this.filePaths); this.close(); });
        if (one) this.addBtn('转为 Word', 'PDF 转 DOCX', () => { convertPdfToWord(this.filePaths[0]); this.close(); });
      }
      if (allOffice && one) {
        this.addBtn('格式互转', '选择目标格式', () => { new FormatConvertModal(this.app, this.filePaths[0]).open(); this.close(); });
      }
    }

    if (allImage && one) {
      contentEl.createEl('h3', { text: '图片' });
      this.addBtn('预览图片', '在弹窗中查看原图', () => { this.view.previewFile(this.filePaths[0]); this.close(); });
    }

    contentEl.createEl('h3', { text: '压缩' });
    this.addBtn('压缩为 ZIP', this.sevenZInstalled ? '使用 7-Zip（兼容性最好）' : '使用 Windows 原生压缩', () => { this.view.compress(this.filePaths, 'zip'); this.close(); });
    if (this.sevenZInstalled) {
      this.addBtn('压缩为 7z', '更高压缩率', () => { this.view.compress(this.filePaths, '7z'); this.close(); });
      // 7-Zip 只能解压 RAR、不能创建 RAR，所以这里不再提供
    } else {
      this.addBtn('安装 7-Zip', '支持 7z / RAR / tar / gz 等格式', () => {
        const sh = electron() && electron().shell;
        if (sh) sh.openExternal('https://7-zip.org/'); else spawn('cmd', ['/c', 'start', '', 'https://7-zip.org/'], { windowsHide: true, detached: true }).unref();
        this.close();
      });
    }

    if (allPDF || allOffice) {
      contentEl.createEl('h3', { text: '打印' });
      this.addBtn('批量打印', `打印 ${this.filePaths.length} 个文件`, () => { batchPrint(this.filePaths); this.close(); });
    }

    const row = contentEl.createDiv({ cls: 'de-modal-actions' });
    row.createEl('button', { text: '关闭' }).addEventListener('click', () => this.close());
  }

  addBtn(label, desc, cb) {
    new Setting(this.contentEl).setName(label).setDesc(desc)
      .addButton(btn => btn.setButtonText('执行').onClick(cb));
  }

  onClose() { this.contentEl.empty(); }
}

class FormatConvertModal extends Modal {
  constructor(app, filePath) {
    super(app);
    this.filePath = filePath;
  }

  onOpen() {
    const { contentEl } = this;
    modalShell(contentEl, '格式互转', basename(this.filePath));
    // 目标格式按应用能力列出（Word/Excel/PowerPoint 支持的另存格式不同）
    const com = officeComOf(extOf(this.filePath));
    const targets = com ? Object.keys(SAVE_AS[com]).filter(t => '.' + t !== extOf(this.filePath)) : [];
    if (!targets.length) contentEl.createEl('p', { text: '此文件类型不支持互转', cls: 'de-modal-sub' });
    for (const t of targets) {
      new Setting(contentEl).setName(`转为 .${t}`)
        .addButton(btn => btn.setButtonText('转换').onClick(() => { convertFormat(this.filePath, t); this.close(); }));
    }
    const row = contentEl.createDiv({ cls: 'de-modal-actions' });
    row.createEl('button', { text: '关闭' }).addEventListener('click', () => this.close());
  }

  onClose() { this.contentEl.empty(); }
}

/* ===================================================================
   ④ 文件浏览器视图
   =================================================================== */

/** 插件内多点剪贴板（跨标签页共享，最多保留 10 条） */
const fileClipboard = {
  items: [],
  push(sources, action) {
    this.items.unshift({ sources: [...sources], action, timestamp: Date.now() });
    if (this.items.length > 10) this.items.pop();
  },
  remove(item) { const i = this.items.indexOf(item); if (i >= 0) this.items.splice(i, 1); },
  clear() { this.items = []; },
};

const collator = new Intl.Collator('zh-CN', { numeric: true, sensitivity: 'base' });
const loadPinned = () => {
  try { const a = JSON.parse(localStorage.getItem(STORAGE_KEY) || '[]'); return Array.isArray(a) ? a.filter(p => typeof p === 'string') : []; }
  catch (_) { return []; }
};
const savePinned = (list) => { try { localStorage.setItem(STORAGE_KEY, JSON.stringify(list)); } catch (_) { /* 忽略 */ } };

/** file:// URL（用 Node 官方转换：盘符、UNC、空格 / # / ? 都正确编码；手拼会把 \\\\server\\share 拼成畸形 URL） */
function fileUrl(p) {
  try { return pathToFileURL(p).href; } catch (_) { return 'file:///' + String(p).replace(/\\/g, '/'); }
}

class DriveExplorerView extends ItemView {
  constructor(leaf) {
    super(leaf);
    this.currentPath = null;
    this.showingDriveSelector = true;
    this.drives = [];
    this.history = [];
    this.historyIndex = -1;
    this.entries = [];            // 当前列表数据
    this.loadError = null;
    this.selectedPaths = new Set();
    this.anchorPath = null;       // Shift 范围选择的锚点
    this.searchQuery = '';
    this.searching = false;
    this.viewMode = 'list';       // 'list' | 'grid'
    this.sortKey = 'name';        // name | mtime | size | kind
    this.sortAsc = true;
    this.showPreview = false;
    this.previewFilePath = null;
    this.sidebarOpen = true;
    this.pinned = loadPinned();
    this.thumbnails = new Map();  // 路径+mtime → 缩略图 data URI
    this._thumbBudget = 0;
    this._thumbQueue = [];
    this._thumbActive = 0;
    this._dirPaths = new Set();
    this._dragSourcePaths = null;
    this._listenersBound = false;
    this._lastPasteAt = 0;
    this._transferPanel = null;   // 传输进度浮层（首次传输时创建）
    this._transferBusy = false;   // 同一时间只允许一个复制/移动任务，防止连续粘贴重复搬运
    // 框选（rubber band）状态
    this._banding = false;
    this._bandStartY = 0;
    this._bandContainer = null;
    this._bandSelection = null;
    this._bandBaseSelection = null;
    this._bandOnMove = null;
    this._bandOnUp = null;
    this._bandRect = null;
    this._suppressClickUntil = 0;
    try {
      const v = localStorage.getItem('drive-opener:view');
      if (v === 'grid' || v === 'list') this.viewMode = v;
      const s = JSON.parse(localStorage.getItem('drive-opener:sort') || 'null');
      if (s && ['name', 'mtime', 'size', 'kind'].includes(s.key)) { this.sortKey = s.key; this.sortAsc = !!s.asc; }
    } catch (_) { /* 忽略 */ }
  }

  getViewType() { return VIEW_TYPE; }
  getIcon() { return 'folder'; }

  getDisplayText() {
    if (this.showingDriveSelector) return '此电脑';
    if (/^[A-Za-z]:\\?$/.test(this.currentPath || '')) return (this.currentPath[0] || '').toUpperCase() + ' 盘';
    return basename(this.currentPath || '') || this.currentPath || '文件浏览器';
  }

  get clipboardItems() { return fileClipboard.items; }
  removeClipboardItem(item) { fileClipboard.remove(item); }
  clearClipboard() { fileClipboard.clear(); }

  updateTabTitle() {
    if (this.leaf && this.leaf.tabHeaderInnerTitleEl) this.leaf.tabHeaderInnerTitleEl.textContent = this.getDisplayText();
  }

  getSelectedPaths() { return [...this.selectedPaths]; }

  /* =============================================================== */
  /*  生命周期                                                       */
  /* =============================================================== */
  /** 视图所在的 document（拖到弹出窗口时是另一个 document） */
  get doc() { return this.containerEl.ownerDocument || document; }

  async onOpen() {
    this.containerEl.addClass('drive-explorer-view');
    this.containerEl.setAttribute('tabindex', '0');
    if (!this.rootEl || !this.rootEl.isConnected) {
      if (this.rootEl) (this.contentEl || this.containerEl).empty();
      this.buildSkeleton();
    }
    // Obsidian 在「标签页被拖到别的分栏/新窗口」时会再次调用 onOpen；
    // 监听器只注册一次，否则一次 Delete/F2/拖放会触发两次（拖放落盘两份文件）
    if (this._listenersBound) { this.refreshDrives(); return; }
    this._listenersBound = true;

    // 视图自己的快捷键作用域：ItemView.scope 默认是 null，必须自己建。
    // 没有它，Obsidian 的全局热键（Ctrl+Shift+N = 新建笔记、F2 = 重命名当前笔记、Alt+←/→ = 切换标签页）
    // 会在 window 捕获阶段先执行并吃掉事件，DOM 层的监听器根本收不到
    if (!this.scope && Scope) this.scope = new Scope(this.app.scope);
    this.registerScopeKeys();
    this.bindEvents();

    // 视图被激活 / 窗口重新获得焦点时把键盘焦点交还给列表，Ctrl+C / Ctrl+V 才能直接生效
    this.registerEvent(this.app.workspace.on('active-leaf-change', (leaf) => {
      if (leaf === this.leaf) this.focusList();
    }));
    const win = this.doc.defaultView || window;
    this.registerDomEvent(win, 'focus', () => { if (this.app.workspace.activeLeaf === this.leaf) this.focusList(); });

    this.render();
    this.refreshDrives();
    this.focusList();
  }

  /**
   * 与 Obsidian 内置热键冲突的组合键必须注册在视图 scope 上（优先级高于全局热键）。
   * 回调返回 false = 已处理，Obsidian 不再执行内置命令；evt.__de 标记让 DOM 层监听器不重复处理。
   */
  registerScopeKeys() {
    const sc = this.scope;
    if (!sc) return;
    const ready = (evt) => {
      evt.__de = true;
      if (this.showingDriveSelector) return false;
      if (this.isTyping(this.doc.activeElement)) return false;            // 输入框里打字时不接管
      if (this.doc.querySelector('.modal-container, .menu')) return false; // 弹窗/菜单开着时不接管
      return true;
    };
    sc.register([], 'F2', (evt) => {
      if (!ready(evt)) return false;
      const sel = this.getSelectedPaths();
      if (sel.length) this.renameItem(sel[0]);
      return false;
    });
    sc.register([], 'Delete', (evt) => {
      if (!ready(evt)) return false;
      if (this.selectedPaths.size) this.deleteToRecycle();
      return false;
    });
    sc.register(['Ctrl', 'Shift'], 'N', (evt) => {
      if (!ready(evt)) return false;
      this.createNewItem('folder');
      return false;
    });
    sc.register(['Alt'], 'ArrowLeft', (evt) => { if (!ready(evt)) return false; this.goBack(); return false; });
    sc.register(['Alt'], 'ArrowRight', (evt) => { if (!ready(evt)) return false; this.goForward(); return false; });
  }

  onClose() {
    try { this._bandCancel(); } catch (_) { /* 忽略 */ }
    this.containerEl.classList.remove('de-drop-active');
    try { if (this._transferPanel) this._transferPanel.hide(); } catch (_) { /* 忽略 */ }
    this._listenersBound = false; // 关闭后 Obsidian 会卸载 registerDomEvent/registerEvent，再打开时要重新注册
  }

  focusList() {
    const ae = this.doc.activeElement;
    if (ae && this.isTyping(ae)) return;                                // 任何输入框里都在打字，不抢焦点
    if (this.doc.querySelector('.modal-container, .menu')) return;      // 弹窗/菜单开着，不抢焦点
    this.containerEl.focus({ preventScroll: true });
  }

  async refreshDrives() {
    this.drives = await getAvailableDrives();
    this.renderSidebar();
    if (this.showingDriveSelector) this.renderMain();
    this.renderStatus();
  }

  /* =============================================================== */
  /*  骨架（只构建一次；之后只重绘各区域，保留滚动位置与输入焦点）        */
  /* =============================================================== */
  buildSkeleton() {
    const root = (this.contentEl || this.containerEl).createDiv({ cls: 'de-root' });
    this.rootEl = root;
    this.toolbarEl = root.createDiv({ cls: 'de-toolbar' });
    this.bodyEl = root.createDiv({ cls: 'de-body' });
    this.sidebarEl = this.bodyEl.createDiv({ cls: 'de-sidebar' });
    this.mainEl = this.bodyEl.createDiv({ cls: 'de-main' });
    this.statusEl = root.createDiv({ cls: 'de-status' });
  }

  bindEvents() {
    const zone = this.containerEl;

    // 点击空白处让容器拿到键盘焦点（否则快捷键不生效）
    zone.addEventListener('mousedown', (e) => {
      if (e.target.closest('input, textarea, button')) return;
      setTimeout(() => this.focusList(), 0);
    });

    // 键盘
    zone.addEventListener('keydown', (e) => this.onKeyDown(e));
    // 文档级兜底：本视图是当前活动标签页、但焦点落在视图外（如刚点过别的面板）时，
    // Ctrl+C / Ctrl+V / Delete 等仍然生效——否则表现为「按了没反应」
    this.registerDomEvent(this.doc, 'keydown', (e) => {
      if (e.defaultPrevented || this.app.workspace.activeLeaf !== this.leaf) return;
      const ae = this.doc.activeElement;
      // 只接管「焦点在视图外且不在任何输入框/弹窗/菜单里」的情况：
      // 有弹窗或右键菜单开着时绝不能触发文件操作（否则在弹窗里按 Delete 会删掉选中的文件）
      if (ae && ae !== this.doc.body) return;
      if (this.doc.querySelector('.modal-container, .menu')) return;
      this.onKeyDown(e);
    });
    // 原生 paste 事件兜底：中文输入法激活时 keydown 的 e.key 可能是 'Process'，
    // 而 paste 事件照常触发；两者用时间戳去重，保证 Ctrl+V 只粘贴一次
    zone.addEventListener('paste', (e) => {
      if (this.isTyping(e.target)) return;
      e.preventDefault();
      this.smartPaste();
    });

    // 空白处右键 = 新建菜单（注册在容器上，覆盖整个视图区域）
    zone.addEventListener('contextmenu', (e) => {
      if (e.target.closest('.de-item, .de-side-item, .de-crumb, input, button')) return;
      e.preventDefault();
      this.showNewMenu(e);
    });

    // 鼠标侧键前进/后退
    zone.addEventListener('mouseup', (e) => {
      if (e.button === 3) { this.goBack(); e.preventDefault(); }
      if (e.button === 4) { this.goForward(); e.preventDefault(); }
    });

    // 列表区事件委托（条目上的监听器从「每行 6 个」降到「整个列表 1 组」）
    const main = this.mainEl;
    main.addEventListener('click', (e) => this.onListClick(e));
    main.addEventListener('dblclick', (e) => this.onListDblClick(e));
    main.addEventListener('contextmenu', (e) => this.onListContextMenu(e));
    main.addEventListener('dragstart', (e) => this.onDragStart(e));
    main.addEventListener('dragend', () => {
      this._dragSourcePaths = null;
      this.rootEl.classList.remove('de-drop-active');
      this._dropHoverEl = null;
      // 拖到插件外或被取消时也要清掉半透明/高亮，否则源行会一直灰到下次重绘
      for (const el of this.rootEl.querySelectorAll('.de-dragging, .de-drag-over')) el.classList.remove('de-dragging', 'de-drag-over');
    });
    main.addEventListener('mousedown', (e) => this._bandMouseDown(e));

    // 外部文件拖放（资源管理器 / 微信 / QQ 等）+ 内部拖到面包屑/侧边栏
    this.bindDropZone(zone);
  }

  isTyping(el) {
    return !!el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA' || el.isContentEditable);
  }

  /* =============================================================== */
  /*  渲染                                                           */
  /* =============================================================== */
  render() {
    this.renderToolbar();
    this.renderSidebar();
    this.renderMain();
    this.renderPreview();
    this.renderStatus();
    this.updateTabTitle();
    // 后台预热 PowerShell 桥：等用户按 Ctrl+C 时桥已经热了（冷启动 1.5 秒挪到打开文件夹的时候）
    if (!this.showingDriveSelector) warmBridge();
  }

  iconBtn(parent, icon, title, onClick, { cls = '' } = {}) {
    const btn = parent.createEl('button', { cls: `de-icon-btn ${cls}`.trim(), attr: { 'aria-label': title, title } });
    setIcon(btn, icon);
    btn.addEventListener('click', (e) => { e.stopPropagation(); onClick(e); });
    return btn;
  }

  renderToolbar() {
    const bar = this.toolbarEl;
    bar.empty();

    // 侧边栏开关 + 导航
    const nav = bar.createDiv({ cls: 'de-seg' });
    this.iconBtn(nav, 'panel-left', this.sidebarOpen ? '隐藏边栏' : '显示边栏', () => { this.sidebarOpen = !this.sidebarOpen; this.render(); });
    nav.createDiv({ cls: 'de-seg-div' });
    const back = this.iconBtn(nav, 'chevron-left', '后退 (Alt+←)', () => this.goBack());
    back.disabled = this.historyIndex <= 0;
    const fwd = this.iconBtn(nav, 'chevron-right', '前进 (Alt+→)', () => this.goForward());
    fwd.disabled = this.historyIndex >= this.history.length - 1;
    const up = this.iconBtn(nav, 'arrow-up', '上一级 (Backspace)', () => this.goUp());
    up.disabled = this.showingDriveSelector || !this.currentPath;

    // 面包屑路径（点击跳转；点空白处可直接输入路径；每一段都是拖放目标）
    this.crumbEl = bar.createDiv({ cls: 'de-breadcrumb' });
    this.renderBreadcrumb();

    // 搜索
    const search = bar.createDiv({ cls: 'de-search' + (this.searchQuery ? ' is-active' : '') });
    const sIcon = search.createSpan({ cls: 'de-search-icon' });
    setIcon(sIcon, 'search');
    const input = search.createEl('input', {
      cls: 'de-search-input',
      attr: { type: 'text', placeholder: '搜索', spellcheck: 'false' },
    });
    input.value = this.searchQuery;
    const clear = this.iconBtn(search, 'x', '清除搜索', () => { this.searchQuery = ''; this.render(); this.focusList(); }, { cls: 'de-search-clear' });
    clear.style.display = this.searchQuery ? '' : 'none';
    let timer = null;
    input.addEventListener('input', () => {
      this.searchQuery = input.value;
      clear.style.display = this.searchQuery ? '' : 'none';
      search.toggleClass('is-active', !!this.searchQuery);
      clearTimeout(timer);
      // 搜索是同步递归遍历，逐键触发会在大目录上把 UI 冻住
      timer = setTimeout(() => {
        if (this.showingDriveSelector || !this.currentPath) return;
        this.loadEntries();
        this.renderRows();
        this.renderStatus();
      }, 220);
    });
    input.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        e.preventDefault(); e.stopPropagation();
        if (this.searchQuery) { this.searchQuery = ''; this.render(); }
        this.focusList();
      } else if (e.key === 'Enter') {
        e.preventDefault(); e.stopPropagation();
        this.focusList();
      }
    });

    // 视图切换
    const tools = bar.createDiv({ cls: 'de-seg' });
    this.iconBtn(tools, 'list', '列表视图', () => this.setViewMode('list'), { cls: this.viewMode === 'list' ? 'is-on' : '' });
    this.iconBtn(tools, 'layout-grid', '图标视图', () => this.setViewMode('grid'), { cls: this.viewMode === 'grid' ? 'is-on' : '' });
    tools.createDiv({ cls: 'de-seg-div' });
    this.iconBtn(tools, 'panel-right', this.showPreview ? '隐藏预览' : '显示预览', () => { this.showPreview = !this.showPreview; this.render(); }, { cls: this.showPreview ? 'is-on' : '' });
    this.iconBtn(tools, 'refresh-cw', '刷新 (F5)', () => this.refresh());
  }

  /** 面包屑：点击跳转；双击或点空白处进入编辑，可直接粘贴路径回车打开 */
  renderBreadcrumb() {
    const el = this.crumbEl;
    if (!el) return;
    el.empty();
    if (this.showingDriveSelector || !this.currentPath) {
      const home = el.createEl('button', { cls: 'de-crumb is-current' });
      setIcon(home, 'monitor');
      home.createSpan({ text: '此电脑' });
      return;
    }
    const path = this.currentPath;
    const crumbs = [];
    const unc = path.match(/^\\\\([^\\]+)\\([^\\]+)/);
    if (unc) {
      crumbs.push({ label: `${unc[1]}\\${unc[2]}`, path: `\\\\${unc[1]}\\${unc[2]}` });
      path.slice(unc[0].length).split(/[\\/]+/).filter(Boolean)
        .forEach(seg => crumbs.push({ label: seg, path: join(crumbs[crumbs.length - 1].path, seg) }));
    } else {
      const segs = path.replace(/[\\/]+$/, '').split(/[\\/]/).filter(Boolean);
      let acc = '';
      segs.forEach((seg, i) => {
        acc = i === 0 ? (/^[A-Za-z]:$/.test(seg) ? seg + '\\' : seg) : join(acc, seg);
        crumbs.push({ label: seg, path: acc });
      });
    }
    crumbs.forEach((c, i) => {
      if (i > 0) {
        const sep = el.createSpan({ cls: 'de-crumb-sep' });
        setIcon(sep, 'chevron-right');
      }
      const btn = el.createEl('button', { cls: 'de-crumb' + (i === crumbs.length - 1 ? ' is-current' : ''), attr: { title: c.path, 'data-path': c.path } });
      if (i === 0) { const ic = btn.createSpan({ cls: 'de-crumb-icon' }); setIcon(ic, /^[A-Za-z]:/.test(c.path) ? 'hard-drive' : 'server'); }
      btn.createSpan({ text: c.label });
      btn.addEventListener('click', (e) => { e.stopPropagation(); if (c.path !== this.currentPath) this.navigateTo(c.path); });
    });
    el.ondblclick = (e) => { if (!e.target.closest('.de-crumb')) this.editPath(); };
  }

  /** 面包屑 → 可编辑路径框（Enter 打开，Esc 取消） */
  editPath() {
    const el = this.crumbEl;
    if (!el || this.showingDriveSelector) return;
    el.empty();
    const input = el.createEl('input', { cls: 'de-path-input', attr: { type: 'text', spellcheck: 'false' } });
    input.value = this.currentPath || '';
    let done = false;
    const finish = (commit) => {
      if (done) return;
      done = true;
      const v = input.value.trim();
      if (commit && v && !samePath(v, this.currentPath)) this.openPath(v);
      else this.renderBreadcrumb();
      this.focusList();
    };
    input.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Enter') { e.preventDefault(); finish(true); }
      else if (e.key === 'Escape') { e.preventDefault(); finish(false); }
    });
    input.addEventListener('blur', () => finish(false));
    input.focus();
    input.select();
  }

  renderSidebar() {
    const sb = this.sidebarEl;
    sb.empty();
    sb.style.display = this.sidebarOpen ? '' : 'none';
    if (!this.sidebarOpen) return;

    sb.createDiv({ cls: 'de-side-title', text: '位置' });
    const home = sb.createDiv({ cls: 'de-side-item' + (this.showingDriveSelector ? ' is-active' : '') });
    setIcon(home.createSpan({ cls: 'de-side-icon' }), 'monitor');
    home.createSpan({ cls: 'de-side-name', text: '此电脑' });
    home.addEventListener('click', () => this.goHome());

    sb.createDiv({ cls: 'de-side-title', text: '驱动器' });
    for (const d of this.drives) {
      const item = sb.createDiv({ cls: 'de-side-item' + (samePath(this.currentPath, d.path) && !this.showingDriveSelector ? ' is-active' : ''), attr: { 'data-path': d.path, title: d.path } });
      setIcon(item.createSpan({ cls: 'de-side-icon' }), d.type === '网络磁盘' ? 'server' : d.type === '光盘' ? 'disc' : 'hard-drive');
      const col = item.createDiv({ cls: 'de-side-col' });
      col.createDiv({ cls: 'de-side-name', text: d.label ? `${d.label} (${d.path[0]})` : `${d.type} (${d.path[0]})` });
      if (d.size > 0) {
        const used = Math.max(0, Math.min(1, 1 - d.free / d.size));
        col.createDiv({ cls: 'de-usage' }).createDiv({ cls: 'de-usage-bar', attr: { style: `width:${(used * 100).toFixed(1)}%` } });
        col.createDiv({ cls: 'de-side-sub', text: `可用 ${formatSize(d.free)}` });
      }
      item.addEventListener('click', () => this.openPath(d.path));
      this.bindDropTarget(item, d.path);
    }

    if (this.pinned.length) {
      sb.createDiv({ cls: 'de-side-title', text: '个人收藏' });
      for (const p of this.pinned) {
        if (!existsSync(p)) continue;
        const item = sb.createDiv({ cls: 'de-side-item' + (samePath(this.currentPath, p) && !this.showingDriveSelector ? ' is-active' : ''), attr: { 'data-path': p, title: p } });
        setIcon(item.createSpan({ cls: 'de-side-icon' }), 'folder');
        item.createSpan({ cls: 'de-side-name', text: basename(p) || p });
        item.addEventListener('click', () => this.openPath(p));
        item.addEventListener('contextmenu', (e) => {
          e.preventDefault(); e.stopPropagation();
          const menu = new Menu();
          menu.addItem(i => i.setTitle('从个人收藏中移除').setIcon('pin-off').onClick(() => this.unpinFolder(p)));
          menu.showAtMouseEvent(e);
        });
        this.bindDropTarget(item, p);
      }
    }
  }

  /** 主区域：此电脑（盘符卡片）或文件列表 */
  renderMain() {
    const main = this.mainEl;
    const saved = main.querySelector('.de-list-wrap');
    const scroll = saved ? saved.scrollTop : 0;
    main.empty();
    main.classList.toggle('is-home', this.showingDriveSelector);
    if (this.showingDriveSelector) { this.renderHome(main); return; }

    this.loadEntries();

    const wrap = main.createDiv({ cls: 'de-list-wrap' });
    if (this.viewMode === 'list') {
      const head = wrap.createDiv({ cls: 'de-colhead' });
      const cols = [
        { key: 'name', label: '名称', cls: 'de-col-name' },
        { key: 'mtime', label: '修改日期', cls: 'de-col-date' },
        { key: 'size', label: '大小', cls: 'de-col-size' },
        { key: 'kind', label: '类型', cls: 'de-col-kind' },
      ];
      for (const c of cols) {
        const th = head.createDiv({ cls: `de-col ${c.cls}` + (this.sortKey === c.key ? ' is-sorted' : '') });
        th.createSpan({ text: c.label });
        const arrow = th.createSpan({ cls: 'de-sort-arrow' });
        setIcon(arrow, this.sortKey === c.key ? (this.sortAsc ? 'chevron-up' : 'chevron-down') : 'chevrons-up-down');
        th.addEventListener('click', () => this.setSort(c.key));
      }
    }
    this.listEl = wrap.createDiv({ cls: 'de-list ' + (this.viewMode === 'grid' ? 'is-grid' : 'is-rows') });
    this.renderRows();
    wrap.scrollTop = scroll;
  }

  /** 此电脑：盘符卡片 + 路径输入 */
  renderHome(main) {
    const wrap = main.createDiv({ cls: 'de-home' });
    wrap.createEl('h2', { text: '此电脑', cls: 'de-home-title' });

    const row = wrap.createDiv({ cls: 'de-path-row' });
    const input = row.createEl('input', {
      cls: 'de-path-input',
      attr: { type: 'text', placeholder: '输入路径，例如 D:\\ 或 \\\\server\\share', spellcheck: 'false' },
    });
    const go = row.createEl('button', { text: '打开', cls: 'mod-cta' });
    const submit = () => { const v = input.value.trim(); if (v) this.openPath(v); };
    go.addEventListener('click', submit);
    input.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Enter') { e.preventDefault(); submit(); }
      if (e.key === 'Escape') { e.preventDefault(); input.value = ''; this.focusList(); }
    });

    const grid = wrap.createDiv({ cls: 'de-drive-grid' });
    if (!this.drives.length) grid.createDiv({ cls: 'de-empty', text: '未检测到驱动器' });
    for (const d of this.drives) {
      const card = grid.createDiv({ cls: 'de-drive-card', attr: { title: d.path } });
      const ic = card.createDiv({ cls: 'de-drive-icon' });
      setIcon(ic, d.type === '网络磁盘' ? 'server' : d.type === '光盘' ? 'disc' : 'hard-drive');
      const info = card.createDiv({ cls: 'de-drive-info' });
      info.createDiv({ cls: 'de-drive-name', text: d.label || d.type });
      info.createDiv({ cls: 'de-drive-sub', text: d.size > 0 ? `${d.path[0]}: · 可用 ${formatSize(d.free)} / 共 ${formatSize(d.size)}` : `${d.path[0]}:` });
      if (d.size > 0) {
        const used = Math.max(0, Math.min(1, 1 - d.free / d.size));
        info.createDiv({ cls: 'de-usage' }).createDiv({ cls: 'de-usage-bar', attr: { style: `width:${(used * 100).toFixed(1)}%` } });
      }
      card.addEventListener('click', () => this.openPath(d.path));
    }
  }

  /** 读取当前目录（或执行递归搜索）→ this.entries */
  loadEntries() {
    this.entries = [];
    this.loadError = null;
    this._dirPaths = new Set();
    const dir = this.currentPath;
    if (!dir) return;
    if (!existsSync(dir)) { this.loadError = '路径不存在或已移动'; return; }

    if (this.searchQuery) {
      const results = this._recursiveSearch(dir, this.searchQuery);
      this.entries = results.slice(0, 2000);
      this.searchTruncated = results.length > 2000;
    } else {
      this.searchTruncated = false;
      let dirents;
      try { dirents = readdirSync(dir, { withFileTypes: true }); }
      catch (err) { this.loadError = `无法读取此文件夹：${err.message}`; return; }
      for (const d of dirents) {
        if (d.name.startsWith('~$')) continue; // Office 临时文件
        const fp = join(dir, d.name);
        try {
          const st = statSync(fp);
          const isDir = st.isDirectory();
          this.entries.push({ name: d.name, path: fp, isDir, size: isDir ? 0 : st.size, mtime: st.mtime, relPath: d.name });
        } catch (_) { /* 无权限/已消失 → 跳过 */ }
      }
    }
    this.sortEntries();
    this._dirPaths = new Set(this.entries.filter(e => e.isDir).map(e => e.path));
  }

  sortEntries() {
    const dir = this.sortAsc ? 1 : -1;
    const key = this.sortKey;
    this.entries.sort((a, b) => {
      if (a.isDir !== b.isDir) return a.isDir ? -1 : 1; // 文件夹永远在前（与资源管理器一致）
      let r = 0;
      if (key === 'mtime') r = a.mtime - b.mtime;
      else if (key === 'size') r = a.size - b.size;
      else if (key === 'kind') r = collator.compare(fileKind(a.name, false), fileKind(b.name, false));
      if (r === 0) r = collator.compare(a.name, b.name);
      return r * dir;
    });
  }

  /** 递归搜索（带深度与条目上限，跳过符号链接/目录联接，避免自环与卡死） */
  _recursiveSearch(rootDir, query) {
    const q = query.toLowerCase();
    const results = [];
    const MAX_DEPTH = 12, MAX_SCAN = 50000;
    let scanned = 0;
    const walk = (dir, depth) => {
      if (depth > MAX_DEPTH || scanned > MAX_SCAN) return;
      let dirents;
      try { dirents = readdirSync(dir, { withFileTypes: true }); } catch (_) { return; }
      for (const d of dirents) {
        if (scanned++ > MAX_SCAN) return;
        if (d.name.startsWith('~$') || d.isSymbolicLink()) continue;
        const fp = join(dir, d.name);
        const isDir = d.isDirectory();
        if (d.name.toLowerCase().includes(q)) {
          try {
            const st = statSync(fp);
            results.push({ name: d.name, path: fp, isDir, size: isDir ? 0 : st.size, mtime: st.mtime,
              relPath: fp.slice(rootDir.length).replace(/^[/\\]/, '') || d.name });
          } catch (_) { /* 忽略 */ }
        }
        if (isDir) walk(fp, depth + 1);
      }
    };
    walk(rootDir, 0);
    return results;
  }

  /** 渲染行（仅列表区域，不动工具栏 → 搜索框焦点与滚动位置都保留） */
  renderRows() {
    const list = this.listEl;
    if (!list) return;
    list.empty();
    this._thumbBudget = 300; // 单次渲染最多新建 300 张缩略图（命中缓存的另算）

    if (this.loadError) { list.createDiv({ cls: 'de-empty de-err', text: this.loadError }); return; }
    if (!this.entries.length) {
      list.createDiv({ cls: 'de-empty', text: this.searchQuery ? '没有匹配的项目' : '此文件夹为空' });
      return;
    }
    if (this.searchTruncated) list.createDiv({ cls: 'de-note', text: '结果过多，仅显示前 2000 项' });

    const frag = document.createDocumentFragment();
    for (const entry of this.entries) this.renderEntry(frag, entry);
    list.appendChild(frag);
  }

  renderEntry(parent, entry) {
    const item = document.createElement('div');
    item.className = 'de-item' + (this.selectedPaths.has(entry.path) ? ' selected' : '');
    item.dataset.path = entry.path;
    item.draggable = true;
    if (entry.isDir) item.classList.add('is-dir');

    const iconWrap = item.createDiv({ cls: 'de-icon-wrap' });
    if (isImageFile(entry.name) && !entry.isDir) {
      const img = iconWrap.createEl('img', { cls: 'de-thumb' });
      const fallback = () => { if (img.isConnected) img.replaceWith(createFragment(fileIconSvg(entry.name, false))); };
      // 旧实现每次 render 对每张图同步 readFileSync + base64，进图片大目录会冻死/OOM
      if (this._thumbBudget > 0) {
        this._thumbBudget--;
        this.buildThumbnail(entry).then(uri => { if (!img.isConnected) return; if (uri) img.src = uri; else fallback(); }).catch(fallback);
      } else fallback();
    } else {
      iconWrap.innerHTML = fileIconSvg(entry.name, entry.isDir);
    }

    const displayName = (this.searchQuery && entry.relPath !== entry.name) ? entry.relPath : entry.name;
    item.createDiv({ cls: 'de-name', text: displayName, attr: { title: entry.path } });

    if (this.viewMode === 'list') {
      item.createDiv({ cls: 'de-col de-col-date', text: formatDate(entry.mtime) });
      item.createDiv({ cls: 'de-col de-col-size', text: entry.isDir ? '—' : formatSize(entry.size) });
      item.createDiv({ cls: 'de-col de-col-kind', text: fileKind(entry.name, entry.isDir) });
    }
    parent.appendChild(item);
  }

  /**
   * 生成 96×96 缩略图 data URI（按 路径+mtime 缓存）。
   * 读盘是异步的（fs.promises），且最多 6 张同时进行：
   * 旧实现同步 readFileSync 每次渲染最多 300 张整文件，进图片大目录会冻住渲染进程、内存暴涨。
   */
  buildThumbnail(entry) {
    const key = `${entry.path}|${entry.mtime ? entry.mtime.getTime() : entry.size}`;
    if (this.thumbnails.has(key)) return Promise.resolve(this.thumbnails.get(key));
    return new Promise((resolve) => {
      this._thumbQueue.push({ entry, key, resolve });
      this._pumpThumbs();
    });
  }

  _pumpThumbs() {
    while (this._thumbActive < 6 && this._thumbQueue.length) {
      const job = this._thumbQueue.shift();
      this._thumbActive++;
      this._makeThumbnail(job.entry, job.key)
        .then(job.resolve, () => job.resolve(null))
        .then(() => { this._thumbActive--; this._pumpThumbs(); });
    }
  }

  async _makeThumbnail(entry, key) {
    if (entry.size > 12 * 1024 * 1024) return null; // 超大图不生成
    const data = await fsp.readFile(entry.path);
    const mime = { '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.gif': 'image/gif',
      '.bmp': 'image/bmp', '.webp': 'image/webp', '.svg': 'image/svg+xml' };
    const url = URL.createObjectURL(new Blob([data], { type: mime[extOf(entry.name)] || 'image/png' }));
    try {
      const probe = await new Promise((resolve, reject) => {
        const im = new Image();
        im.onload = () => resolve(im);
        im.onerror = () => reject(new Error('decode failed'));
        im.src = url;
      });
      const canvas = this.doc.createElement('canvas');
      canvas.width = canvas.height = 96;
      const ctx = canvas.getContext('2d');
      // 等比缩放居中（不变形）
      const scale = Math.min(96 / probe.width, 96 / probe.height);
      const w = probe.width * scale, h = probe.height * scale;
      ctx.drawImage(probe, (96 - w) / 2, (96 - h) / 2, w, h);
      const uri = canvas.toDataURL('image/png');
      this.thumbnails.set(key, uri);
      if (this.thumbnails.size > 400) this.thumbnails.delete(this.thumbnails.keys().next().value);
      return uri;
    } catch (_) {
      return null; // 解码失败 / canvas 被污染等 → 退回图标
    } finally {
      URL.revokeObjectURL(url);
    }
  }

  renderStatus() {
    const el = this.statusEl;
    if (!el) return;
    el.empty();
    if (this.showingDriveSelector) {
      el.createSpan({ text: `${this.drives.length} 个驱动器` });
      return;
    }
    const n = this.entries.length;
    el.createSpan({ text: `${n} 个项目` });
    const sel = this.selectedPaths.size;
    if (sel) {
      let bytes = 0;
      for (const p of this.selectedPaths) {
        const e = this.entries.find(x => x.path === p);
        if (e && !e.isDir) bytes += e.size;
      }
      el.createSpan({ text: `已选择 ${sel} 项${bytes ? `（${formatSize(bytes)}）` : ''}` });
    }
    const drive = this.drives.find(d => this.currentPath && normPath(this.currentPath).startsWith(normPath(d.path)));
    if (drive && drive.free > 0) el.createSpan({ text: `可用空间 ${formatSize(drive.free)}` });
  }

  /** 选中态就地更新（不重绘列表，滚动位置/输入焦点都不受影响） */
  updateSelectionUI() {
    if (this.listEl) {
      for (const el of this.listEl.querySelectorAll('.de-item')) {
        el.classList.toggle('selected', this.selectedPaths.has(el.dataset.path));
      }
    }
    this.renderStatus();
    this.renderPreview();
  }

  renderPreview() {
    const old = this.mainEl.querySelector('.de-preview');
    if (old) old.remove();
    if (!this.showPreview || this.showingDriveSelector) return;
    const pane = this.mainEl.createDiv({ cls: 'de-preview' });
    const path = this.previewFilePath;
    if (!path || !existsSync(path)) {
      pane.createDiv({ cls: 'de-empty', text: '选择文件以查看简介' });
      return;
    }
    const name = basename(path);
    let st;
    try { st = statSync(path); } catch (e) { pane.createDiv({ cls: 'de-empty de-err', text: e.message }); return; }
    const isDir = st.isDirectory();

    const hero = pane.createDiv({ cls: 'de-preview-hero' });
    if (isImageFile(name) && !isDir) {
      const img = hero.createEl('img', { cls: 'de-preview-img', attr: { src: fileUrl(path), alt: name } });
      // file:// 在部分环境下不可读 → 退回 base64（超过 20MB 不读）
      img.addEventListener('error', () => {
        if (st.size > 20 * 1024 * 1024) { img.replaceWith(createFragment(fileIconSvg(name, false))); return; }
        try {
          const mime = { '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.gif': 'image/gif',
            '.bmp': 'image/bmp', '.webp': 'image/webp', '.svg': 'image/svg+xml' };
          img.src = `data:${mime[extOf(name)] || 'image/png'};base64,${readFileSync(path).toString('base64')}`;
        } catch (_) { img.replaceWith(createFragment(fileIconSvg(name, false))); }
      });
    } else {
      hero.innerHTML = fileIconSvg(name, isDir);
    }
    pane.createDiv({ cls: 'de-preview-name', text: name });
    pane.createDiv({ cls: 'de-preview-kind', text: fileKind(name, isDir) });

    const facts = pane.createDiv({ cls: 'de-facts' });
    const fact = (k, v) => { if (!v) return; const r = facts.createDiv({ cls: 'de-fact' }); r.createSpan({ cls: 'de-fact-k', text: k }); r.createSpan({ cls: 'de-fact-v', text: v }); };
    if (!isDir) fact('大小', formatSize(st.size));
    fact('修改时间', formatDate(st.mtime));
    fact('位置', path);

    if (isTextFile(name) && !isDir) {
      try {
        pane.createEl('pre', { cls: 'de-preview-text', text: readTextHead(path, 20000).slice(0, 2000) });
      } catch (_) { /* 忽略 */ }
    }
  }

  setViewMode(mode) {
    if (this.viewMode === mode) return;
    this.viewMode = mode;
    try { localStorage.setItem('drive-opener:view', mode); } catch (_) { /* 忽略 */ }
    this.render();
  }

  setSort(key) {
    if (this.sortKey === key) this.sortAsc = !this.sortAsc;
    else { this.sortKey = key; this.sortAsc = key === 'name' || key === 'kind'; }
    try { localStorage.setItem('drive-opener:sort', JSON.stringify({ key: this.sortKey, asc: this.sortAsc })); } catch (_) { /* 忽略 */ }
    this.sortEntries();
    this.renderMain();
  }

  refresh() {
    if (!this.showingDriveSelector) { this.loadEntries(); this.renderRows(); this.renderPreview(); }
    this.renderStatus();
    getAvailableDrives(true).then(drives => {
      this.drives = drives;
      this.renderSidebar();
      if (this.showingDriveSelector) this.renderMain();
      this.renderStatus();
    });
  }

  /* =============================================================== */
  /*  导航                                                           */
  /* =============================================================== */
  resetViewState() {
    // 先取消框选：_bandCancel 会恢复框选开始前的选择，放到清空之后会把旧目录的路径又塞回来
    try { this._bandCancel(); } catch (_) { /* 忽略 */ }
    this.searchQuery = '';
    this.selectedPaths.clear();
    this.anchorPath = null;
    this.previewFilePath = null;
    this._dragSourcePaths = null; // 导航时清理拖拽状态，防引用已不存在的路径
  }

  goHome() {
    if (this.showingDriveSelector) return;
    this.showingDriveSelector = true;
    this.currentPath = null;
    this.resetViewState();
    this.render();
  }

  /** 路径是否是一个可浏览的文件夹（不存在 / 是文件时给出明确提示） */
  isBrowsableDir(path) {
    if (!existsSync(path)) { new Notice(`路径不存在：${path}`); return false; }
    try {
      if (!statSync(path).isDirectory()) { new Notice(`这是文件，不是文件夹：${basename(path)}`); return false; }
    } catch (e) { new Notice(`无法访问：${e.message}`); return false; }
    return true;
  }

  openPath(path) {
    path = String(path || '').replace(/^"(.*)"$/, '$1').trim();
    if (!path || !this.isBrowsableDir(path)) return;
    if (this.showingDriveSelector || !samePath(path, this.currentPath)) {
      this.history = [path];
      this.historyIndex = 0;
    }
    this.showingDriveSelector = false;
    this.currentPath = path;
    this.resetViewState();
    this.render();
  }

  navigateTo(path) {
    if (!path || samePath(path, this.currentPath) || !this.isBrowsableDir(path)) return;
    this.history = this.history.slice(0, this.historyIndex + 1);
    this.history.push(path);
    this.historyIndex = this.history.length - 1;
    this.currentPath = path;
    this.showingDriveSelector = false;
    this.resetViewState();
    this.render();
  }

  goUp() {
    if (this.showingDriveSelector || !this.currentPath) return;
    const parent = dirname(this.currentPath);
    if (parent && parent !== this.currentPath && existsSync(parent)) this.navigateTo(parent);
  }

  goBack() { if (this.historyIndex > 0) this.jumpHistory(this.historyIndex - 1); }
  goForward() { if (this.historyIndex < this.history.length - 1) this.jumpHistory(this.historyIndex + 1); }

  jumpHistory(index) {
    this.historyIndex = index;
    this.currentPath = this.history[index];
    this.showingDriveSelector = false;
    this.resetViewState();
    this.render();
  }

  /* =============================================================== */
  /*  选择                                                           */
  /* =============================================================== */
  entryAt(path) { return this.entries.find(e => e.path === path) || null; }

  selectOnly(path) {
    this.selectedPaths.clear();
    if (path) this.selectedPaths.add(path);
    this.anchorPath = path || null;
    const e = path && this.entryAt(path);
    this.previewFilePath = e && !e.isDir ? path : null;
  }

  selectRange(toPath) {
    const from = this.anchorPath && this.entryAt(this.anchorPath) ? this.anchorPath : toPath;
    const i = this.entries.findIndex(e => e.path === from);
    const j = this.entries.findIndex(e => e.path === toPath);
    if (i < 0 || j < 0) { this.selectOnly(toPath); return; }
    const [a, b] = i < j ? [i, j] : [j, i];
    this.selectedPaths.clear();
    for (let k = a; k <= b; k++) this.selectedPaths.add(this.entries[k].path);
  }

  selectAll() {
    this.selectedPaths = new Set(this.entries.map(e => e.path));
  }

  /** 键盘上下移动选择（extend = Shift 连选） */
  moveSelection(delta, extend) {
    if (!this.entries.length) return;
    const cur = this.anchorPath && this.entryAt(this.anchorPath) ? this.anchorPath : [...this.selectedPaths].pop();
    let idx = this.entries.findIndex(e => e.path === cur);
    idx = idx < 0 ? 0 : Math.max(0, Math.min(this.entries.length - 1, idx + delta));
    const path = this.entries[idx].path;
    if (extend) this.selectRange(path);
    else { this.selectOnly(path); this.anchorPath = path; }
    this.updateSelectionUI();
    const row = this.rowOf(path);
    if (row) row.scrollIntoView({ block: 'nearest' });
  }

  rowOf(path) {
    if (!this.listEl) return null;
    for (const el of this.listEl.querySelectorAll('.de-item')) if (el.dataset.path === path) return el;
    return null;
  }


  /* =============================================================== */
  /*  列表事件（委托到主区域，条目本身不挂监听器）                       */
  /* =============================================================== */
  onListClick(e) {
    if (this._suppressClickUntil && Date.now() < this._suppressClickUntil) { this._suppressClickUntil = 0; return; }
    if (e.target.closest('input')) return; // 行内重命名输入框
    const row = e.target.closest('.de-item');
    if (!row) {
      if (e.target.closest('.de-colhead, .de-preview, .de-home')) return;
      if (this.selectedPaths.size) {
        this.selectedPaths.clear();
        this.anchorPath = null;
        this.previewFilePath = null;
        this.updateSelectionUI();
      }
      return;
    }
    const path = row.dataset.path;
    if (e.shiftKey) this.selectRange(path);
    else if (e.ctrlKey || e.metaKey) {
      if (this.selectedPaths.has(path)) this.selectedPaths.delete(path);
      else this.selectedPaths.add(path);
      this.anchorPath = path;
    } else this.selectOnly(path);
    this.updateSelectionUI();
  }

  onListDblClick(e) {
    if (e.target.closest('input')) return;
    const row = e.target.closest('.de-item');
    const entry = row && this.entryAt(row.dataset.path);
    if (!entry) return;
    if (entry.isDir) this.navigateTo(entry.path);
    else this.openFile(entry);
  }

  onListContextMenu(e) {
    const row = e.target.closest('.de-item');
    if (!row) return;
    e.preventDefault();
    e.stopPropagation();
    const path = row.dataset.path;
    if (!this.selectedPaths.has(path)) { this.selectOnly(path); this.updateSelectionUI(); }
    const entry = this.entryAt(path);
    if (entry) this.showContextMenu(e, entry);
  }

  onDragStart(e) {
    const row = e.target.closest('.de-item');
    const entry = row && this.entryAt(row.dataset.path);
    const dt = e.dataTransfer;
    if (!entry || !dt) return;
    const uri = fileUrl(entry.path);
    // text/plain 放第一位，兼容性最广（对话框/编辑器优先读此格式）
    dt.setData('text/plain', entry.path);
    dt.setData('text/uri-list', uri + '\r\n');
    // 文件名必须转义：含 <...> 的名字拖进 Word/Outlook/浏览器会被当 HTML 解析
    dt.setData('text/html', `<a href="${escapeHtml(uri)}">${escapeHtml(entry.name)}</a>`);
    dt.effectAllowed = 'all';
    // 拖的是已选项 → 拖全部已选；否则只拖这一项（与资源管理器一致）
    const sources = this.selectedPaths.has(entry.path) && this.selectedPaths.size
      ? new Set(this.selectedPaths) : new Set([entry.path]);
    this._dragSourcePaths = sources;
    row.classList.add('de-dragging');
    if (sources.size > 1 && dt.setDragImage) {
      const canvas = document.createElement('canvas');
      canvas.width = canvas.height = 48;
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = '#0A84FF';
      ctx.beginPath(); ctx.arc(24, 24, 22, 0, Math.PI * 2); ctx.fill();
      ctx.fillStyle = '#fff';
      ctx.font = '600 20px -apple-system, "Segoe UI", sans-serif';
      ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
      ctx.fillText(String(sources.size), 24, 25);
      dt.setDragImage(canvas, 24, 24);
    }
  }

  /* =============================================================== */
  /*  拖放（内部移动 + 外部文件拖入，整视图兜底）                        */
  /* =============================================================== */
  bindDropTarget(el) {
    // 只做悬停高亮；真正的 drop 由容器层统一处理（落点 → 目标目录）
    el.addEventListener('dragover', (e) => {
      if (!this.isDragCandidate(e)) return;
      e.preventDefault();
      el.classList.add('de-drag-over');
    });
    el.addEventListener('dragleave', () => el.classList.remove('de-drag-over'));
  }

  isDragCandidate(e) {
    const dt = e.dataTransfer;
    if (!dt) return false;
    if (this._dragSourcePaths && this._dragSourcePaths.size) return true;
    return Array.from(dt.types || []).includes('Files');
  }

  setDropHover(el) {
    if (this._dropHoverEl === el) return;
    if (this._dropHoverEl) this._dropHoverEl.classList.remove('de-drag-over');
    this._dropHoverEl = el || null;
    if (el) el.classList.add('de-drag-over');
  }

  /**
   * 把整个视图注册为拖放区。
   * ⚠️ dragover 必须 preventDefault，否则 Chromium 判定「不允许放置」（🚫 光标），
   *    连 drop 事件都不会触发，且无任何报错——这是 HTML5 拖拽静默失效的头号原因。
   */
  bindDropZone(zone) {
    zone.addEventListener('dragenter', (e) => {
      if (!this.isDragCandidate(e)) return;
      e.preventDefault();
      this.rootEl.classList.add('de-drop-active');
    });
    zone.addEventListener('dragover', (e) => {
      if (!this.isDragCandidate(e)) return;
      e.preventDefault();
      e.stopPropagation();
      const external = !this._dragSourcePaths || this._dragSourcePaths.size === 0;
      e.dataTransfer.dropEffect = external ? 'copy' : ((e.ctrlKey || e.metaKey) ? 'copy' : 'move');
      const t = e.target.closest ? e.target : null;
      this.setDropHover(t && t.closest('.de-item.is-dir, .de-crumb[data-path], .de-side-item[data-path]'));
    });
    zone.addEventListener('dragleave', (e) => {
      if (!zone.contains(e.relatedTarget)) { this.rootEl.classList.remove('de-drop-active'); this.setDropHover(null); }
    });
    zone.addEventListener('drop', (e) => {
      if (!this.isDragCandidate(e)) return;
      e.preventDefault();
      e.stopPropagation(); // 阻止 Obsidian 全局的「拖入文件进库」处理，避免重复落盘
      this.rootEl.classList.remove('de-drop-active');
      this.setDropHover(null);
      const targetDir = this.resolveDropDir(e);
      if (!targetDir) { new Notice('请先打开一个文件夹，再把文件拖进来'); return; }
      const external = !this._dragSourcePaths || this._dragSourcePaths.size === 0;
      this.handleDrop(targetDir, external || e.ctrlKey || e.metaKey, e);
    });
  }

  /** 拖放落点 → 目标目录（文件夹行 / 面包屑 / 侧边栏项 → 该目录；其余 → 当前目录） */
  resolveDropDir(e) {
    const t = e.target && e.target.closest ? e.target : null;
    if (t) {
      const row = t.closest('.de-item.is-dir');
      if (row) return row.dataset.path;
      const crumb = t.closest('.de-crumb[data-path]');
      if (crumb) return crumb.dataset.path;
      const side = t.closest('.de-side-item[data-path]');
      if (side) return side.dataset.path;
    }
    return this.showingDriveSelector ? null : this.currentPath;
  }

  async handleDrop(targetDir, isCopy, e) {
    const internal = this._dragSourcePaths && this._dragSourcePaths.size ? [...this._dragSourcePaths] : null;
    if (internal) {
      this._dragSourcePaths = null;
      const res = await this.runTransfer(internal.map(src => ({ src })), targetDir, isCopy ? 'copy' : 'move');
      if (!res) return;
      this.reportTransfer(res, isCopy ? '已复制' : '已移动', targetDir);
      this.afterFileChange();
      return;
    }

    const items = this.getExternalDropPaths(e);
    if (!items.length) return;
    let ok = 0;
    const failed = [];
    const withSrc = items.filter(i => i.src).map(i => ({ src: i.src, name: i.name }));
    if (withSrc.length) {
      const res = await this.runTransfer(withSrc, targetDir, 'copy');
      if (!res) return;
      ok += res.ok;
      failed.push(...res.failed);
    }
    // 虚拟文件（微信/Outlook 等拿不到本地路径，只有 File 本体）：按字节流落盘
    for (const it of items.filter(i => !i.src && i.file)) {
      const name = it.name || `拖入文件_${Date.now()}`;
      try {
        if (it.file.size > 300 * 1024 * 1024) throw new Error('文件超过 300 MB，请先保存到本地再拖入');
        const dest = safeDestPath(join(targetDir, name), targetDir);
        writeFileSync(dest, Buffer.from(await it.file.arrayBuffer()));
        ok++;
      } catch (err) { failed.push({ name, error: err.message }); }
    }
    if (failed.length) new Notice(`${failed.length} 项失败：${failed.slice(0, 3).map(f => `${f.name}（${f.error}）`).join('；')}`, 8000);
    if (ok) new Notice(`已复制 ${ok} 项到「${basename(targetDir) || targetDir}」`);
    this.afterFileChange();
  }

  /** 解析从插件外部（资源管理器/微信等）拖入的文件 */
  getExternalDropPaths(e) {
    const items = [];
    const dt = e.dataTransfer;
    if (!dt) return items;
    // ① dataTransfer.files（偶发为空时退回 items，见 electron#41977）
    const fileList = (dt.files && dt.files.length)
      ? Array.from(dt.files)
      : (dt.items ? Array.from(dt.items).filter(i => i.kind === 'file').map(i => i.getAsFile()).filter(Boolean) : []);
    const wu = electron() && electron().webUtils;
    for (const f of fileList) {
      // Electron >= 32 移除了 File.path，改用 webUtils.getPathForFile
      let p = f.path || (wu && wu.getPathForFile ? wu.getPathForFile(f) : null);
      // 微信等虚拟文件：实际路径是缓存目录里的乱码/临时名，File.name 才是聊天里显示的原名
      const name = p && f.name && f.name !== basename(p) ? f.name : null;
      // ② 完全拿不到本地路径：带上 File 本体，落盘时按字节流写入
      items.push({ src: p || null, name: name || f.name || null, file: p ? null : f });
    }
    if (items.length) return items;
    // ③ 兜底：text/uri-list（file:// URL）
    const uriList = dt.getData ? dt.getData('text/uri-list') : '';
    for (const line of uriList.split('\n')) {
      const m = line.trim().match(/^file:\/\/(.+)$/i);
      if (!m) continue;
      let p = m[1];
      try { p = decodeURIComponent(m[1]); } catch (_) { /* 路径含裸 % 时保留原文，避免 URIError 让整个 drop 静默失效 */ }
      items.push({ src: p, name: null, file: null });
    }
    if (!items.length) {
      // ④ 什么都没解析出来：把 dataTransfer 里的真实格式打出来，便于定位
      const types = dt.types ? Array.from(dt.types).join(', ') : '(无)';
      console.warn('[drive-opener] 未能从拖放数据中解析出文件', { types, files: dt.files ? dt.files.length : 0, items: dt.items ? dt.items.length : 0 });
      new Notice(`未能识别拖入的内容（浏览器收到的格式：${types}）`, 10000);
    }
    return items;
  }

  /* =============================================================== */
  /*  框选（Rubber Band Selection）                                     */
  /* =============================================================== */
  _bandMouseDown(e) {
    if (e.button !== 0) return;
    const wrap = this.mainEl.querySelector('.de-list-wrap');
    if (!wrap) return;
    // 必须按在空白区（条目/表头/预览/输入框/按钮都不是）
    if (e.target.closest('.de-item, .de-colhead, .de-preview, .de-home, input, button')) return;
    // 排除滚动条点击
    const cr = wrap.getBoundingClientRect();
    const sbw = wrap.offsetWidth - wrap.clientWidth;
    if (sbw > 0 && e.clientX > cr.right - sbw - 2) return;
    // 上一次框选若没收到 mouseup（在窗口外松手），先清掉，否则监听器会越挂越多
    this._bandCancel();

    const doc = this.doc;
    this._bandContainer = wrap;
    this._bandStartY = e.clientY;
    this._bandBaseSelection = new Set(this.selectedPaths);
    this._banding = false; // 移动超过 5px 才激活，防止误触
    this._bandSelection = new Set();
    this._bandOnMove = (ev) => this._bandMove(ev);
    this._bandOnUp = (ev) => {
      this._bandEnd(ev);
      doc.removeEventListener('mousemove', this._bandOnMove);
      doc.removeEventListener('mouseup', this._bandOnUp);
      this._bandOnMove = this._bandOnUp = null;
    };
    doc.addEventListener('mousemove', this._bandOnMove);
    doc.addEventListener('mouseup', this._bandOnUp);
  }

  _bandMove(e) {
    const wrap = this._bandContainer;
    if (!wrap) return;
    if (!this._banding) {
      if (Math.abs(e.clientY - this._bandStartY) < 5) return;
      this._banding = true;
      this._bandRect = wrap.createDiv({ cls: 'de-band-rect' });
      if (!e.ctrlKey && !e.metaKey) { this.selectedPaths.clear(); this._bandBaseSelection.clear(); }
    }
    // 指示条用「内容坐标」定位：绝对定位子元素挂在滚动容器里会随内容滚动，必须补 scrollTop
    const cr = wrap.getBoundingClientRect();
    const y1 = Math.min(this._bandStartY, e.clientY) - cr.top + wrap.scrollTop;
    const y2 = Math.max(this._bandStartY, e.clientY) - cr.top + wrap.scrollTop;
    this._bandRect.style.top = `${y1}px`;
    this._bandRect.style.height = `${Math.max(1, y2 - y1)}px`;

    const minY = Math.min(this._bandStartY, e.clientY), maxY = Math.max(this._bandStartY, e.clientY);
    const inBand = new Set();
    for (const item of wrap.querySelectorAll('.de-item')) {
      const r = item.getBoundingClientRect();
      const hit = r.bottom > minY && r.top < maxY;
      item.classList.toggle('band-hover', hit);
      if (hit && item.dataset.path) inBand.add(item.dataset.path);
    }
    this._bandSelection = inBand;
    if (e.ctrlKey || e.metaKey) {
      this.selectedPaths = new Set(this._bandBaseSelection);
      for (const p of inBand) { if (this.selectedPaths.has(p)) this.selectedPaths.delete(p); else this.selectedPaths.add(p); }
    } else {
      this.selectedPaths = new Set(inBand);
    }
  }

  _bandEnd() {
    const wrap = this._bandContainer;
    if (this._bandRect) { this._bandRect.remove(); this._bandRect = null; }
    if (wrap) for (const item of wrap.querySelectorAll('.de-item.band-hover')) item.classList.remove('band-hover');
    if (this._banding) {
      const first = this._bandSelection && [...this._bandSelection][0];
      this.previewFilePath = first || null;
      this.anchorPath = first || null;
      this._suppressClickUntil = Date.now() + 300; // 吞掉框选结束后紧随其后的 click（会清空选择）
      this.updateSelectionUI();
    }
    this._banding = false;
    this._bandContainer = null;
    this._bandSelection = null;
    this._bandBaseSelection = null;
  }

  _bandCancel() {
    const doc = this.doc;
    if (this._bandOnMove) { doc.removeEventListener('mousemove', this._bandOnMove); this._bandOnMove = null; }
    if (this._bandOnUp) { doc.removeEventListener('mouseup', this._bandOnUp); this._bandOnUp = null; }
    if (this._bandContainer) {
      for (const item of this._bandContainer.querySelectorAll('.de-item.band-hover')) item.classList.remove('band-hover');
    }
    if (this._bandRect) { this._bandRect.remove(); this._bandRect = null; }
    if (this._bandBaseSelection && this._banding) this.selectedPaths = new Set(this._bandBaseSelection);
    this._banding = false;
    this._bandContainer = null;
    this._bandSelection = null;
    this._bandBaseSelection = null;
  }

  /* =============================================================== */
  /*  键盘                                                           */
  /* =============================================================== */
  gridColumns() {
    const items = this.listEl ? this.listEl.querySelectorAll('.de-item') : [];
    if (items.length < 2) return 1;
    const top = items[0].offsetTop;
    let n = 1;
    while (n < items.length && items[n].offsetTop === top) n++;
    return n;
  }

  onKeyDown(e) {
    if (e.__de) return; // 已由视图 scope 处理（F2 / Delete / Ctrl+Shift+N / Alt+←→），不重复执行
    // ⚠️ 在输入框（搜索框/行内重命名）里打字时，插件快捷键一律不生效：
    //    否则选中文件后再去搜索框按 Delete 删字符，会把文件删进回收站
    if (this.isTyping(e.target)) return;
    const mod = e.ctrlKey || e.metaKey;
    if (e.key === 'F5') { e.preventDefault(); this.refresh(); return; } // 此电脑页也能刷新盘符
    if (e.altKey && e.key === 'ArrowLeft') { e.preventDefault(); this.goBack(); return; }
    if (e.altKey && e.key === 'ArrowRight') { e.preventDefault(); this.goForward(); return; }
    if (e.altKey && e.key === 'ArrowUp') { e.preventDefault(); this.goUp(); return; }
    if (this.showingDriveSelector) return;

    const code = e.code; // 用 e.code 而非 e.key：中文输入法激活时 e.key 可能是 'Process'
    if (e.key === 'F2') { e.preventDefault(); const sel = this.getSelectedPaths(); if (sel.length) this.renameItem(sel[0]); return; }
    if (mod && code === 'KeyC') { e.preventDefault(); if (e.shiftKey) this.copyPathSelected(); else this.copyFiles(this.getSelectedPaths()); return; }
    if (mod && code === 'KeyX') { e.preventDefault(); this.cutFiles(this.getSelectedPaths()); return; }
    if (mod && code === 'KeyV') { e.preventDefault(); if (e.shiftKey) this.pasteFromOsClipboard(); else this.smartPaste(); return; }
    if (mod && code === 'KeyA') { e.preventDefault(); this.selectAll(); this.updateSelectionUI(); return; }
    if (mod && code === 'KeyF') {
      e.preventDefault();
      const s = this.toolbarEl.querySelector('.de-search-input');
      if (s) { s.focus(); s.select(); }
      return;
    }
    if (mod && e.shiftKey && code === 'KeyN') { e.preventDefault(); this.createNewItem('folder'); return; }

    if (e.key === 'Delete') { e.preventDefault(); if (this.selectedPaths.size) this.deleteToRecycle(); return; }
    if (e.key === 'Backspace') { e.preventDefault(); this.goUp(); return; }
    const onButton = e.target && e.target.tagName === 'BUTTON'; // 焦点在工具栏按钮上时，Enter/空格归按钮
    if (e.key === 'Enter') { if (onButton) return; e.preventDefault(); this.openSelected(); return; }
    if (e.key === ' ') { if (onButton) return; e.preventDefault(); this.quickLook(); return; }
    if (e.key === 'Escape') {
      if (this._banding) { this._bandCancel(); this.updateSelectionUI(); }
      else if (this.selectedPaths.size) { this.selectedPaths.clear(); this.anchorPath = null; this.previewFilePath = null; this.updateSelectionUI(); }
      return;
    }

    const cols = this.viewMode === 'grid' ? this.gridColumns() : 1;
    if (e.key === 'ArrowDown') { e.preventDefault(); this.moveSelection(cols, e.shiftKey); return; }
    if (e.key === 'ArrowUp') { e.preventDefault(); this.moveSelection(-cols, e.shiftKey); return; }
    if (this.viewMode === 'grid' && e.key === 'ArrowRight') { e.preventDefault(); this.moveSelection(1, e.shiftKey); return; }
    if (this.viewMode === 'grid' && e.key === 'ArrowLeft') { e.preventDefault(); this.moveSelection(-1, e.shiftKey); return; }
    if (e.key === 'Home' || e.key === 'End') {
      e.preventDefault();
      if (!this.entries.length) return;
      const path = (e.key === 'Home' ? this.entries[0] : this.entries[this.entries.length - 1]).path;
      if (e.shiftKey) this.selectRange(path); else this.selectOnly(path);
      this.updateSelectionUI();
      const row = this.rowOf(path);
      if (row) row.scrollIntoView({ block: 'nearest' });
    }
  }

  openSelected() {
    if (this.selectedPaths.size !== 1) return;
    const entry = this.entryAt([...this.selectedPaths][0]);
    if (!entry) return;
    if (entry.isDir) this.navigateTo(entry.path);
    else this.openFile(entry);
  }

  quickLook() {
    if (this.selectedPaths.size !== 1) return;
    const entry = this.entryAt([...this.selectedPaths][0]);
    if (entry && !entry.isDir) this.previewFile(entry.path);
  }

  /* =============================================================== */
  /*  打开 / 预览                                                     */
  /* =============================================================== */
  openFile(entry) {
    if (extOf(entry.name) === '.md') {
      // 库内 .md → Obsidian 原生打开
      const vaultPath = this.app.vault.adapter.getBasePath ? this.app.vault.adapter.getBasePath() : '';
      if (vaultPath && isPathInside(entry.path, vaultPath)) {
        const rel = entry.path.slice(vaultPath.length).replace(/^[/\\]/, '').replace(/\\/g, '/');
        const file = this.app.vault.getAbstractFileByPath(rel);
        if (file instanceof TFile) { this.app.workspace.getLeaf('tab').openFile(file); return; }
      }
      // 库外 .md：尝试在标签页里直接显示内容；只有内容真的显示出来了才算成功，
      // 否则（Obsidian 不接受 source 状态 / 留下空标签）关掉空标签、改用系统程序打开
      try {
        const content = readFileSync(entry.path, 'utf8');
        const norm = (s) => String(s || '').replace(/\r\n/g, '\n').trim();
        const leaf = this.app.workspace.getLeaf('tab');
        Promise.resolve(leaf.setViewState({ type: 'markdown', state: { mode: 'source', source: content } }))
          .then(() => {
            const v = leaf.view;
            const shown = v && typeof v.getViewData === 'function' ? v.getViewData() : '';
            if (shown && norm(shown) === norm(content)) return;
            if (!v || !v.file) leaf.detach(); // v.file 存在说明打开的是库内笔记，不能替用户关掉
            openWithSystem(entry.path);
            new Notice('Obsidian 无法直接打开库外的 Markdown 文件，已用系统程序打开');
          })
          .catch(() => openWithSystem(entry.path));
        return;
      } catch (_) { /* 读取失败 → 系统打开 */ }
    }
    openWithSystem(entry.path);
  }

  previewFile(path) { new FilePreviewModal(this.app, path).open(); }

  /* =============================================================== */
  /*  剪贴板                                                         */
  /* =============================================================== */
  async copyFiles(sources) {
    if (!sources || !sources.length) return;
    fileClipboard.push(sources, 'copy');
    try {
      await writeOsFileList(sources);
      new Notice(sources.length === 1 ? `已复制「${basename(sources[0])}」，可在任意软件中粘贴` : `已复制 ${sources.length} 项，可在任意软件中粘贴`);
    } catch (err) {
      console.error('Drive Opener: 系统剪贴板写入失败', err);
      new Notice(`系统剪贴板写入失败：${err.message}\n（插件内粘贴仍然可用）`, 8000);
    }
  }

  async cutFiles(sources) {
    if (!sources || !sources.length) return;
    fileClipboard.push(sources, 'cut');
    new Notice(`正在剪切 ${sources.length} 项…`);
    try {
      // 带 MOVE 标记写入系统剪贴板：粘到资源管理器也是「移动」而不是复制
      await writeOsFileList(sources, { cut: true });
      new Notice(`已剪切 ${sources.length} 项，在本插件或资源管理器里粘贴都会移动文件`);
    } catch (err) {
      console.error('Drive Opener: 系统剪贴板写入失败', err);
      new Notice(`已剪切 ${sources.length} 项（仅本插件内粘贴有效；系统剪贴板写入失败：${err.message}）`, 8000);
    }
  }

  copyPathSelected() {
    const paths = this.getSelectedPaths();
    if (!paths.length) return;
    if (writeTextToClipboard(paths.join('\n'))) new Notice(paths.length === 1 ? `已复制路径：${basename(paths[0])}` : `已复制 ${paths.length} 条路径`);
    else new Notice('复制路径失败');
  }

  /**
   * 智能粘贴（Ctrl+V）：
   * - 系统剪贴板里的文件与插件内最近一条相同 → 走插件内条目（保留「剪切 = 移动」语义）
   * - 系统剪贴板里有别的文件（资源管理器/微信里复制的）→ 直接粘贴它们
   * - 系统剪贴板没有文件 → 回退到插件内剪贴板
   * 读系统剪贴板走常驻 PowerShell 桥（热态几十毫秒，不再每次冷启动 1~1.5 秒）。
   */
  async smartPaste(destDir = this.currentPath) {
    const now = Date.now();
    if (now - this._lastPasteAt < 350) return; // keydown 与原生 paste 事件去重
    this._lastPasteAt = now;
    if (this.showingDriveSelector || !destDir) { new Notice('请先打开一个文件夹再粘贴'); return; }

    const os = await readOsClipboard();
    const top = fileClipboard.items[0];
    // 只有「同一批文件 + 语义一致（都是复制 / 都是剪切）」才走插件内条目；
    // 否则以系统剪贴板为准——否则一条旧的内部剪切记录会把用户刚在资源管理器里复制的文件搬走
    if (top && samePathSet(os.files, top.sources) && (top.action === 'cut') === os.cut) return this.pasteClipboardItem(top, destDir);
    if (os.files.length) return this.pasteOsFiles(os.files, os.cut, destDir);
    if (top) return this.pasteClipboardItem(top, destDir);
    new Notice('剪贴板里没有文件（只支持在资源管理器里复制的文件）');
  }

  /** 强制从系统剪贴板粘贴（Ctrl+Shift+V） */
  async pasteFromOsClipboard() {
    const now = Date.now();
    if (now - this._lastPasteAt < 350) return;
    this._lastPasteAt = now;
    if (this.showingDriveSelector || !this.currentPath) { new Notice('请先打开一个文件夹再粘贴'); return; }
    const os = await readOsClipboard();
    if (!os.files.length) { new Notice('系统剪贴板里没有文件（纯文本/图片内容读不到）'); return; }
    return this.pasteOsFiles(os.files, os.cut);
  }

  async pasteOsFiles(files, cut = false, destDir = this.currentPath) {
    // 资源管理器里 Ctrl+X 复制的内容带「剪切」语义 → 粘贴后删除源（与资源管理器一致）
    const res = await this.runTransfer(files.map(src => ({ src })), destDir, cut ? 'move' : 'copy');
    if (!res) return;
    this.reportTransfer(res, cut ? '已移动' : '已粘贴', destDir);
    this.afterFileChange();
  }

  async pasteClipboardItem(item, destDir = this.currentPath) {
    if (this.showingDriveSelector || !destDir) { new Notice('请先打开一个文件夹再粘贴'); return; }
    const cut = item.action === 'cut';
    const res = await this.runTransfer(item.sources.map(src => ({ src })), destDir, cut ? 'move' : 'copy');
    if (!res) return;
    // 剪切条目只有全部成功才消费，失败时保留以便重试（防丢源）
    if (cut && !res.failed.length && !res.skipped.length) fileClipboard.remove(item);
    this.reportTransfer(res, cut ? '已移动' : '已粘贴', destDir);
    this.afterFileChange();
  }

  showPasteMenu() { new PasteSelectModal(this.app, this).open(); }

  /** 传输进度浮层（挂在视图右下角；视图重建后自动重新创建） */
  getTransferPanel() {
    if (!this._transferPanel || !this._transferPanel.el.isConnected) {
      this._transferPanel = new TransferPanel(this.rootEl);
    }
    return this._transferPanel;
  }

  /**
   * 带进度条的复制/移动统一入口（粘贴、拖放、系统剪贴板共用）。
   * 同一时间只跑一个任务：传输进行中再按 Ctrl+V 不会重复启动（避免同一个大文件夹被搬多次）。
   * 返回 transferItems 的结果；正在传输中则返回 null。
   */
  async runTransfer(items, destDir, mode) {
    if (!items || !items.length) return transferItems(items, destDir, mode);
    if (this._transferBusy) { new Notice('正在传输文件，请等待当前操作完成'); return null; }
    if (!destDir || !existsSync(destDir)) return transferItems(items, destDir, mode);
    this._transferBusy = true;
    const panel = this.getTransferPanel();
    const startedAt = Date.now();
    panel.start({ mode, itemCount: items.length, destDir });
    try {
      const res = await transferItems(items, destDir, mode, {
        onScan: (info) => panel.scan(info),
        onProgress: (info) => panel.update(info),
        onPhase: (_phase, name) => panel.cleanup(name),
      });
      panel.finish(res, { mode, destDir, elapsed: Date.now() - startedAt });
      return res;
    } catch (err) {
      const res = { ok: 0, failed: [{ name: basename(destDir) || destDir, error: err.message || String(err) }], skipped: [] };
      panel.finish(res, { mode, destDir, elapsed: Date.now() - startedAt });
      return res;
    } finally {
      this._transferBusy = false;
    }
  }

  reportTransfer(res, verb, destDir) {
    if (res.failed.length) new Notice(`${res.failed.length} 项失败：${res.failed.slice(0, 3).map(f => `${f.name}（${f.error}）`).join('；')}`, 8000);
    if (res.skipped.length) new Notice(`${res.skipped.length} 项已跳过：${res.skipped.slice(0, 3).map(s => `${s.name}（${s.reason}）`).join('；')}`, 6000);
    if (res.ok) new Notice(`${verb} ${res.ok} 项到「${basename(destDir) || destDir}」`);
    if (!res.ok && !res.failed.length && !res.skipped.length) new Notice('没有可操作的项目');
  }

  /** 文件增删改之后：重读目录、清理失效选中、重绘列表 */
  afterFileChange() {
    if (this.showingDriveSelector) { this.render(); return; }
    this.loadEntries();
    this.selectedPaths = new Set([...this.selectedPaths].filter(p => this.entryAt(p)));
    if (this.anchorPath && !this.entryAt(this.anchorPath)) this.anchorPath = null;
    this.renderRows();
    this.renderStatus();
    this.renderPreview();
  }

  /* =============================================================== */
  /*  新建 / 重命名 / 删除 / 压缩                                     */
  /* =============================================================== */
  async createNewItem(type) {
    if (this.showingDriveSelector || !this.currentPath) { new Notice('请先进入一个文件夹再新建'); return; }
    const base = { folder: '新建文件夹', text: '新建文本文档.txt', word: '新建 Word 文档.docx', excel: '新建 Excel 表格.xlsx' }[type];
    if (!base) return;
    const targetPath = safeDestPath(join(this.currentPath, base), this.currentPath);
    try {
      if (type === 'folder') mkdirSync(targetPath);
      else if (type === 'text') writeFileSync(targetPath, '', 'utf8');
      else await createOfficeDoc(targetPath, type === 'word' ? COM.word : COM.excel);
      this.afterFileChange();
      this.selectOnly(targetPath);
      this.updateSelectionUI();
      const row = this.rowOf(targetPath);
      if (row) row.scrollIntoView({ block: 'nearest' });
      this.renameItem(targetPath); // 建完立刻改名（与资源管理器一致）
    } catch (e) {
      new Notice(`创建失败：${e.message}`);
    }
  }

  /** 行内重命名（与资源管理器一致：F2 → 名称变输入框，Enter 确认，Esc 取消） */
  renameItem(path) {
    const row = this.rowOf(path);
    const entry = this.entryAt(path);
    const nameEl = row && row.querySelector('.de-name');
    if (!row || !entry || !nameEl) return;
    const oldName = entry.name;
    const input = this.doc.createElement('input');
    input.className = 'de-rename-input';
    input.type = 'text';
    input.spellcheck = false;
    input.value = oldName;
    nameEl.replaceWith(input);
    row.draggable = false;
    let done = false;
    const finish = (commit) => {
      if (done) return;
      done = true;
      const v = input.value.trim();
      const fail = (msg) => { if (msg) new Notice(msg); this.afterFileChange(); this.focusList(); };
      if (!commit || !v || v === oldName) return fail('');
      if (/[\\/:*?"<>|]/.test(v) || v === '.' || v === '..') return fail('名称含非法字符（\\ / : * ? " < > |）');
      const newPath = join(dirname(path), v);
      // ⚠️ renameSync 在 Windows 上会静默覆盖同名文件，必须先查重；
      //    仅大小写不同的改名不算撞名（existsSync 不区分大小写）
      if (existsSync(newPath) && !samePath(path, newPath)) return fail(`已存在同名项目：${v}`);
      try { renameSync(path, newPath); } catch (err) { return fail(`重命名失败：${err.message}`); }
      this.selectedPaths.delete(path);
      this.selectedPaths.add(newPath);
      this.anchorPath = newPath;
      if (this.previewFilePath === path) this.previewFilePath = newPath;
      this.afterFileChange();
      this.focusList();
    };
    input.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Enter') { e.preventDefault(); finish(true); }
      else if (e.key === 'Escape') { e.preventDefault(); finish(false); }
    });
    input.addEventListener('blur', () => finish(true));
    for (const evt of ['mousedown', 'click', 'dblclick']) input.addEventListener(evt, (e) => e.stopPropagation());
    input.focus();
    // 默认选中主文件名（不含扩展名）
    input.setSelectionRange(0, oldName.length - extname(oldName).length);
  }

  async deleteToRecycle() {
    const targets = this.getSelectedPaths();
    if (!targets.length) return;
    // 按盘符类型判断回收站是否可靠：U 盘 / 网络盘 / 光盘上删除可能是永久的（哪怕盘符是 D:），先确认
    const risky = targets.filter(p => {
      const d = this.drives.find(x => normPath(p).startsWith(normPath(x.path)));
      return d ? d.type !== '本地磁盘' : !/^[CD]:\\/i.test(p);
    });
    if (risky.length) {
      const drives = [...new Set(risky.map(p => p.slice(0, 2)))].join('、');
      const msg = `驱动器 <b>${escapeHtml(drives)}</b> 上的 ${risky.length} 项可能<b>不支持回收站</b>，删除后将<b>永久丢失，无法恢复</b>。`
        + (targets.length > risky.length ? '<br><br>其余项目仍会正常移入回收站。' : '')
        + '<br><br>确定要继续吗？';
      const confirmed = await new Promise((resolve) => { new ConfirmDeleteModal(this.app, msg, resolve).open(); });
      if (!confirmed) { new Notice('已取消删除'); return; }
    }
    let ok = 0;
    const failed = [];
    for (const p of targets) {
      try { await moveToTrash(p); ok++; }
      catch (e) { failed.push(`${basename(p)}（${e.message}）`); }
    }
    new Notice(failed.length ? `已删除 ${ok} 项，${failed.length} 项失败：${failed.slice(0, 3).join('；')}` : `已将 ${ok} 项移入回收站`);
    this.selectedPaths.clear();
    this.anchorPath = null;
    this.previewFilePath = null;
    this.afterFileChange();
  }

  async compress(targets, format = 'zip') {
    if (!targets || !targets.length) return;
    const base = targets.length === 1 ? basename(targets[0]) : `归档_${Date.now()}`;
    const archivePath = safeDestPath(join(this.currentPath, `${base}.${format}`), this.currentPath);
    try {
      if (format === 'zip' && !is7zInstalled()) await compressWithPowerShell(targets, archivePath);
      else await compressWith7z(targets, archivePath, format);
      new Notice(`已压缩为 ${basename(archivePath)}`);
    } catch (e) {
      new Notice(`压缩失败：${e.message}`);
    }
    this.afterFileChange();
  }

  async extractArchive(entry) {
    if (!isArchiveFile(entry.name)) { new Notice(`不支持的压缩格式：${extOf(entry.name)}`); return; }
    // 同名文件夹已存在时另起一个（7z -y / tar / Expand-Archive -Force 都会直接覆盖同名文件）
    const outDir = safeDestPath(join(this.currentPath, basename(entry.name, extOf(entry.name))), this.currentPath);
    try {
      if (is7zInstalled()) {
        await extractWith7z(entry.path, outDir);
      } else if (extOf(entry.name) === '.zip') {
        // 7z → tar → PowerShell 三级降级（Expand-Archive 只支持标准 Deflate）
        if (!existsSync(outDir)) mkdirSync(outDir, { recursive: true });
        try { await extractWithTar(entry.path, outDir); }
        catch (_) { await extractWithPowerShell(entry.path, outDir); }
      } else {
        new Notice('请先安装 7-Zip 以解压此格式');
        return;
      }
      new Notice(`已解压到「${basename(outDir)}」`);
    } catch (e) {
      new Notice(`解压失败：${e.message}`);
    }
    this.afterFileChange();
  }

  /* =============================================================== */
  /*  个人收藏（侧边栏固定文件夹）                                      */
  /* =============================================================== */
  pinFolder(path) {
    if (!this.pinned.includes(path)) { this.pinned.push(path); savePinned(this.pinned); }
    this.renderSidebar();
    new Notice(`已固定「${basename(path) || path}」到侧边栏`);
  }

  unpinFolder(path) {
    this.pinned = this.pinned.filter(p => p !== path);
    savePinned(this.pinned);
    this.renderSidebar();
  }

  /* =============================================================== */
  /*  右键菜单                                                       */
  /* =============================================================== */
  showContextMenu(event, entry) {
    const menu = new Menu();
    const targets = this.selectedPaths.has(entry.path) && this.selectedPaths.size ? [...this.selectedPaths] : [entry.path];
    const single = targets.length === 1;
    const pasteDir = single && entry.isDir ? entry.path : this.currentPath;

    if (single) {
      menu.addItem(i => i.setTitle('打开').setIcon(entry.isDir ? 'folder-open' : 'file').onClick(() => {
        if (entry.isDir) this.navigateTo(entry.path); else this.openFile(entry);
      }));
      if (!entry.isDir) menu.addItem(i => i.setTitle('快速查看').setIcon('eye').onClick(() => this.previewFile(entry.path)));
      menu.addSeparator();
    }

    menu.addItem(i => i.setTitle('复制').setIcon('copy').onClick(() => this.copyFiles(targets)));
    menu.addItem(i => i.setTitle('剪切').setIcon('scissors').onClick(() => this.cutFiles(targets)));
    if (pasteDir) {
      menu.addItem(i => i.setTitle(single && entry.isDir ? '粘贴到此文件夹' : '粘贴到当前文件夹').setIcon('clipboard')
        .onClick(() => this.smartPaste(pasteDir)));
    }
    if (fileClipboard.items.length > 1) {
      menu.addItem(i => i.setTitle('剪贴板历史…').setIcon('clipboard-list').onClick(() => this.showPasteMenu()));
    }
    menu.addItem(i => i.setTitle('复制路径').setIcon('link').onClick(() => this.copyPathSelected()));

    menu.addSeparator();
    if (single) menu.addItem(i => i.setTitle('重命名').setIcon('pencil').onClick(() => this.renameItem(entry.path)));
    if (!single) menu.addItem(i => i.setTitle('批量重命名…').setIcon('pencil').onClick(() => new BatchRenameModal(this.app, targets, () => this.afterFileChange()).open()));
    if (entry.isDir) menu.addItem(i => i.setTitle('固定到侧边栏').setIcon('pin').onClick(() => this.pinFolder(entry.path)));
    menu.addItem(i => i.setTitle('移到回收站').setIcon('trash-2').onClick(() => this.deleteToRecycle()));

    menu.addSeparator();
    menu.addItem(i => i.setTitle('压缩为 ZIP').setIcon('package').onClick(() => this.compress(targets, 'zip')));
    if (is7zInstalled()) {
      // 7-Zip 只能解压 RAR、不能创建 RAR，所以不提供「压缩为 RAR」
      menu.addItem(i => i.setTitle('压缩为 7z').setIcon('package').onClick(() => this.compress(targets, '7z')));
    }
    if (single && isArchiveFile(entry.name)) {
      menu.addItem(i => i.setTitle('解压到当前文件夹').setIcon('folder-plus').onClick(() => this.extractArchive(entry)));
    }

    if (single) {
      menu.addSeparator();
      if (entry.isDir) menu.addItem(i => i.setTitle('插入文件夹索引').setIcon('list').onClick(() => this.insertFolderIndex(entry)));
      else menu.addItem(i => i.setTitle('插入文件引用').setIcon('file-symlink').onClick(() => this.insertFileRef(entry)));
      if (isOfficeFile(entry.name)) menu.addItem(i => i.setTitle('转换为 PDF').setIcon('file-text').onClick(() => convertToPDF(entry.path)));
      if (isPDFFile(entry.name)) menu.addItem(i => i.setTitle('转为 Word').setIcon('file-text').onClick(() => convertPdfToWord(entry.path)));
    }
    if (isOfficeFile(entry.name) || isPDFFile(entry.name) || !single) {
      menu.addItem(i => i.setTitle('文件工具…').setIcon('wrench').onClick(() => new WPSToolModal(this.app, this, targets).open()));
    }
    if (single && !entry.isDir) {
      menu.addSeparator();
      menu.addItem(i => i.setTitle('在系统中打开').setIcon('external-link').onClick(() => openWithSystem(entry.path)));
    }
    menu.showAtMouseEvent(event);
  }

  showNewMenu(event) {
    const menu = new Menu();
    const inDir = !this.showingDriveSelector && !!this.currentPath;
    menu.addItem(i => i.setTitle('新建文件夹').setIcon('folder-plus').onClick(() => this.createNewItem('folder')));
    menu.addItem(i => i.setTitle('新建文本文档').setIcon('file-plus').onClick(() => this.createNewItem('text')));
    menu.addItem(i => i.setTitle('新建 Word 文档').setIcon('file-text').onClick(() => this.createNewItem('word')));
    menu.addItem(i => i.setTitle('新建 Excel 表格').setIcon('table').onClick(() => this.createNewItem('excel')));
    menu.addSeparator();
    menu.addItem(i => i.setTitle(inDir ? '粘贴' : '粘贴（请先打开一个文件夹）').setIcon('clipboard').onClick(() => this.smartPaste()));
    if (fileClipboard.items.length > 1) {
      menu.addItem(i => i.setTitle('剪贴板历史…').setIcon('clipboard-list').onClick(() => this.showPasteMenu()));
    }
    menu.addSeparator();
    menu.addItem(i => i.setTitle('刷新').setIcon('refresh-cw').onClick(() => this.refresh()));
    menu.showAtMouseEvent(event);
  }

  /* =============================================================== */
  /*  插入引用                                                       */
  /* =============================================================== */
  /** 取一个可写入的 Markdown 视图：右键菜单在 DO 视图里触发，它自己才是 active view */
  getMarkdownView() {
    const active = this.app.workspace.getActiveViewOfType(MarkdownView);
    if (active && active.editor) return active;
    for (const leaf of this.app.workspace.getLeavesOfType('markdown')) {
      if (leaf.view instanceof MarkdownView && leaf.view.editor) return leaf.view;
    }
    return null;
  }

  insertFileRef(entry) {
    const mdView = this.getMarkdownView();
    if (!mdView) { new Notice('请先打开一个笔记文件'); return; }
    // 文件名转义 + 路径 URL 编码（文件名含空格/#/括号时裸链接会失效）
    mdView.editor.replaceSelection(`[${escapeMd(entry.name)}](${fileUrl(entry.path)})`);
    new Notice('已插入文件引用');
  }

  insertFolderIndex(entry) {
    const mdView = this.getMarkdownView();
    if (!mdView) { new Notice('请先打开一个笔记文件'); return; }
    let names;
    try { names = readdirSync(entry.path, { encoding: 'utf8' }); }
    catch (_) { new Notice('读取文件夹失败'); return; }
    const items = names.map(n => {
      try { return { name: n, isDir: statSync(join(entry.path, n)).isDirectory() }; } catch (_) { return null; }
    }).filter(Boolean).sort((a, b) => (a.isDir !== b.isDir ? (a.isDir ? -1 : 1) : collator.compare(a.name, b.name)));
    // 文件名统一转义：反引号包裹时文件名含反引号会提前闭合，含 <xxx> 会被当行内 HTML
    let content = `### 📁 ${escapeMd(entry.name)}\n\n`;
    for (const it of items) content += `- ${it.isDir ? '📁' : '📄'} ${escapeMd(it.name)}\n`;
    mdView.editor.replaceSelection(content);
    new Notice('已插入文件夹索引');
  }
}

/** 把 SVG 字符串变成可插入的节点 */
function createFragment(svg) {
  const t = document.createElement('template');
  t.innerHTML = svg;
  return t.content.firstChild || document.createElement('span');
}

/* ===================================================================
   ⑤ 插件入口与样式
   =================================================================== */
module.exports = class DriveOpenerPlugin extends Plugin {
  async onload() {
    this.injectStyles();
    this.registerView(VIEW_TYPE, (leaf) => new DriveExplorerView(leaf));
    this.addRibbonIcon('folder', '文件浏览器', () => this.openNewTab());
    this.addCommand({
      id: 'open-drive-explorer',
      name: '打开文件浏览器',
      callback: () => this.openNewTab(),
    });
    // 7-Zip 是否在 PATH 里：布局就绪后后台探测一次（纯异步，不阻塞启动，也不在右键菜单里同步探测）
    this.app.workspace.onLayoutReady(() => { probe7zAsync(); });
  }

  async openNewTab() {
    const leaf = this.app.workspace.getLeaf('tab');
    await leaf.setViewState({ type: VIEW_TYPE, active: true });
    this.app.workspace.revealLeaf(leaf);
  }

  onunload() {
    // 禁用/重载插件时清理：残留的 explorer 标签 + 注入的样式表 + 常驻 PowerShell 桥
    this.app.workspace.detachLeavesOfType(VIEW_TYPE);
    const style = document.getElementById('drive-opener-style');
    if (style) style.remove();
    stopBridge();
  }

  injectStyles() {
    const old = document.getElementById('drive-opener-style');
    if (old) old.remove(); // 幂等：每次 onload 重新注入且不叠加
    const style = document.createElement('style');
    style.id = 'drive-opener-style';
    style.textContent = CSS;
    document.head.appendChild(style);
  }
};

const CSS = `
/* ---------- 设计变量（macOS 风格：系统蓝强调色 + 半透明材质 + 圆角） ---------- */
.drive-explorer-view { outline: none; }
.drive-explorer-view .view-content { padding: 0; overflow: hidden; }
.de-root {
  --de-accent: #0A84FF;
  --de-accent-soft: color-mix(in srgb, var(--de-accent) 14%, transparent);
  --de-fill: color-mix(in srgb, var(--text-normal) 6%, transparent);
  --de-fill-strong: color-mix(in srgb, var(--text-normal) 10%, transparent);
  --de-hairline: var(--background-modifier-border);
  --de-bar: color-mix(in srgb, var(--background-secondary) 62%, var(--background-primary));
  --de-icon-page: #fff;
  --de-font: -apple-system, BlinkMacSystemFont, "SF Pro Text", "Segoe UI Variable Text", "Segoe UI", "PingFang SC", "Microsoft YaHei UI", system-ui, sans-serif;
  display: flex; flex-direction: column; height: 100%; min-height: 0; position: relative;
  font-family: var(--de-font); font-size: 13px; color: var(--text-normal);
  background: var(--background-primary);
}
.theme-light .de-root { --de-accent: #007AFF; }

/* ---------- 工具栏 ---------- */
.de-toolbar {
  display: flex; align-items: center; gap: 8px; flex-shrink: 0;
  height: 44px; padding: 0 10px;
  background: var(--de-bar);
  border-bottom: 1px solid var(--de-hairline);
}
.de-seg {
  display: flex; align-items: center; gap: 1px; flex-shrink: 0;
  padding: 2px; border-radius: 8px; background: var(--de-fill);
}
.de-seg-div { width: 1px; height: 16px; margin: 0 3px; background: var(--de-hairline); }
.de-icon-btn {
  display: inline-flex; align-items: center; justify-content: center;
  width: 28px; height: 26px; padding: 0; border: none; border-radius: 6px;
  background: transparent; color: var(--text-muted); cursor: pointer;
  transition: background 120ms ease, color 120ms ease;
}
.de-icon-btn svg { width: 16px; height: 16px; }
.de-icon-btn:hover:not(:disabled) { background: var(--de-fill-strong); color: var(--text-normal); }
.de-icon-btn:disabled { opacity: 0.32; cursor: default; }
.de-icon-btn.is-on { background: var(--background-primary); color: var(--text-normal); box-shadow: 0 1px 2px rgba(0,0,0,0.14); }

.de-breadcrumb {
  flex: 1; min-width: 0; height: 28px;
  display: flex; align-items: center; gap: 1px;
  padding: 0 6px; border-radius: 8px; background: var(--de-fill);
  overflow: hidden;
}
.de-crumb {
  display: inline-flex; align-items: center; gap: 5px; flex-shrink: 0;
  max-width: 240px; height: 22px; padding: 0 7px;
  border: none; border-radius: 6px; background: transparent;
  font-family: inherit; font-size: 13px; color: var(--text-muted);
  white-space: nowrap; overflow: hidden; text-overflow: ellipsis; cursor: default;
  transition: background 120ms ease;
}
.de-crumb > span:last-child { overflow: hidden; text-overflow: ellipsis; }
.de-crumb:hover { background: var(--de-fill-strong); color: var(--text-normal); }
.de-crumb.is-current { color: var(--text-normal); font-weight: 500; }
.de-crumb-icon { display: inline-flex; }
.de-crumb-icon svg { width: 14px; height: 14px; }
.de-crumb-sep { display: inline-flex; color: var(--text-faint); flex-shrink: 0; }
.de-crumb-sep svg { width: 12px; height: 12px; }
.de-crumb.de-drag-over, .de-side-item.de-drag-over, .de-item.is-dir.de-drag-over {
  background: var(--de-accent); color: #fff;
}
.de-path-input {
  flex: 1; min-width: 0; height: 24px; padding: 0 6px;
  border: none; outline: none; background: transparent;
  font-family: var(--font-monospace); font-size: 12.5px; color: var(--text-normal);
}

.de-search {
  display: flex; align-items: center; gap: 4px; flex-shrink: 0;
  width: 180px; height: 28px; padding: 0 4px 0 8px;
  border-radius: 8px; background: var(--de-fill);
  transition: background 120ms ease, box-shadow 120ms ease;
}
.de-search:focus-within { background: var(--background-primary); box-shadow: 0 0 0 3px var(--de-accent-soft); }
.de-search.is-active { background: var(--de-accent-soft); }
.de-search-icon { display: inline-flex; color: var(--text-faint); }
.de-search-icon svg { width: 14px; height: 14px; }
.de-search-input {
  flex: 1; min-width: 0; height: 24px; padding: 0;
  border: none; outline: none; background: transparent;
  font-family: inherit; font-size: 13px; color: var(--text-normal);
}
.de-search-input::placeholder { color: var(--text-faint); }
.de-search-clear { width: 18px; height: 18px; border-radius: 50%; }
.de-search-clear svg { width: 12px; height: 12px; }

/* ---------- 主体：侧边栏 + 列表 + 预览 ---------- */
.de-body { flex: 1; min-height: 0; display: flex; }
.de-sidebar {
  width: 196px; flex-shrink: 0; overflow-y: auto;
  padding: 6px 8px 16px;
  background: var(--de-bar);
  border-right: 1px solid var(--de-hairline);
}
.de-side-title {
  padding: 12px 8px 4px; font-size: 11px; font-weight: 600;
  color: var(--text-faint); letter-spacing: 0.02em;
}
.de-side-item {
  display: flex; align-items: center; gap: 8px;
  padding: 6px 8px; border-radius: 7px; cursor: default;
  color: var(--text-muted); transition: background 120ms ease;
}
.de-side-item:hover { background: var(--de-fill); color: var(--text-normal); }
.de-side-item.is-active { background: var(--de-accent-soft); color: var(--text-normal); }
.de-side-icon { display: inline-flex; flex-shrink: 0; color: var(--de-accent); }
.de-side-icon svg { width: 16px; height: 16px; }
.de-side-col { flex: 1; min-width: 0; }
.de-side-name { flex: 1; min-width: 0; font-size: 13px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.de-side-sub { font-size: 11px; color: var(--text-faint); }
.de-usage { height: 3px; margin: 4px 0 2px; border-radius: 2px; background: var(--de-fill-strong); overflow: hidden; }
.de-usage-bar { height: 100%; border-radius: 2px; background: var(--de-accent); }

.de-main { flex: 1; min-width: 0; display: flex; position: relative; }
.de-main.is-home { display: block; overflow: auto; }
.de-list-wrap {
  flex: 1; min-width: 0; overflow: auto; position: relative;
  container-type: inline-size; /* 列表变窄时按容器宽度逐列隐藏（名称列永远保留） */
  /* 底部留白：列表再满也有一条空白可以按下鼠标起框选（框选的前置条件） */
  padding-bottom: 100px;
  animation: de-fade 140ms ease;
}
@keyframes de-fade { from { opacity: 0.35; } to { opacity: 1; } }

/* ---------- 列表视图 ---------- */
.de-colhead {
  position: sticky; top: 0; z-index: 2;
  display: flex; align-items: center; height: 26px; padding: 0 20px;
  font-size: 11.5px; color: var(--text-faint);
  background: var(--background-primary);
  border-bottom: 1px solid var(--de-hairline);
  user-select: none;
}
.de-colhead .de-col { cursor: pointer; }
.de-colhead .de-col:hover { color: var(--text-normal); }
.de-colhead .de-col.is-sorted { color: var(--text-normal); font-weight: 500; }
.de-sort-arrow { display: inline-flex; opacity: 0.7; }
.de-sort-arrow svg { width: 12px; height: 12px; }
.de-col { display: flex; align-items: center; gap: 4px; flex-shrink: 0; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.de-col-name { flex: 1; min-width: 0; padding-right: 12px; }
.de-col-date { width: 150px; }
.de-col-size { width: 108px; justify-content: flex-end; padding-right: 18px; }
.de-col-kind { width: 136px; }
@container (max-width: 760px) { .de-col-kind { display: none; } }
@container (max-width: 540px) { .de-col-date { display: none; } }
@container (max-width: 430px) { .de-col-size { display: none; } }

.de-list.is-rows { padding: 4px 8px; }
.de-list.is-rows .de-item {
  display: flex; align-items: center; height: 28px; padding: 0 12px;
  border-radius: 6px; cursor: default; user-select: none;
}
.de-list.is-rows .de-item:nth-child(even) { background: color-mix(in srgb, var(--text-normal) 1.6%, transparent); }
.de-list.is-rows .de-item:hover { background: var(--de-fill-strong); }
.de-icon-wrap {
  display: inline-flex; align-items: center; justify-content: center;
  width: 20px; height: 20px; margin-right: 8px; flex-shrink: 0;
}
.de-ficon { width: 18px; height: 18px; display: block; }
.de-thumb { width: 20px; height: 20px; object-fit: cover; border-radius: 3px; display: block; }
.de-name { flex: 1; min-width: 0; font-size: 13px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.de-list.is-rows .de-col { color: var(--text-muted); font-size: 12.5px; }

.de-item.selected { background: var(--de-accent) !important; color: #fff; }
.de-item.selected .de-col, .de-item.selected .de-name { color: #fff; }
/* 窗口失焦时选中态变灰（与 macOS 一致） */
/* 窗口失焦时选中态变灰（与 macOS 一致）。注意焦点在 containerEl（.drive-explorer-view）上，
   它是 .de-root 的祖先而不是后代，所以 :focus-within 必须写在容器上，写在 .de-root 上永远不匹配 */
.drive-explorer-view:not(:focus-within) .de-item.selected { background: var(--de-fill-strong) !important; color: var(--text-normal); }
.drive-explorer-view:not(:focus-within) .de-item.selected .de-col,
.drive-explorer-view:not(:focus-within) .de-item.selected .de-name { color: inherit; }
.de-item.de-dragging { opacity: 0.45; }
.de-item.band-hover { background: color-mix(in srgb, var(--de-accent) 20%, transparent) !important; }
.de-band-rect {
  position: absolute; left: 0; width: 100%; z-index: 1; pointer-events: none;
  background: color-mix(in srgb, var(--de-accent) 10%, transparent);
  border-top: 1px solid color-mix(in srgb, var(--de-accent) 50%, transparent);
  border-bottom: 1px solid color-mix(in srgb, var(--de-accent) 50%, transparent);
}
.de-rename-input {
  flex: 1; min-width: 0; height: 22px; padding: 0 6px;
  border: 1.5px solid var(--de-accent); border-radius: 5px; outline: none;
  background: var(--background-primary); color: var(--text-normal);
  font-family: inherit; font-size: 13px;
}

/* ---------- 图标视图 ---------- */
.de-list.is-grid {
  display: grid; grid-template-columns: repeat(auto-fill, minmax(108px, 1fr));
  gap: 6px; padding: 12px;
}
.de-list.is-grid .de-item {
  display: flex; flex-direction: column; align-items: center; gap: 6px;
  height: 108px; padding: 12px 6px 8px; border-radius: 8px;
  text-align: center; cursor: default; user-select: none;
}
.de-list.is-grid .de-item:hover { background: var(--de-fill-strong); }
.de-list.is-grid .de-icon-wrap { width: 48px; height: 48px; margin: 0; }
.de-list.is-grid .de-ficon { width: 44px; height: 44px; }
.de-list.is-grid .de-thumb { width: 48px; height: 48px; border-radius: 6px; }
.de-list.is-grid .de-name {
  max-height: 2.7em; font-size: 12px; line-height: 1.35;
  white-space: normal; word-break: normal; overflow-wrap: anywhere;
  display: -webkit-box; -webkit-line-clamp: 2; -webkit-box-orient: vertical;
}
.de-list.is-grid .de-col { display: none; }
.de-list.is-grid .de-rename-input { width: 100%; text-align: center; font-size: 12px; }

.de-empty { padding: 56px 16px; text-align: center; color: var(--text-faint); font-size: 13px; }
.de-note { padding: 6px 20px; font-size: 12px; color: var(--text-faint); }
.de-err { color: var(--text-error); }
.de-warn { color: var(--text-warning); font-size: 13px; margin: 0 0 10px; }

/* ---------- 外部拖入提示 ---------- */
.de-drop-active .de-list-wrap { outline: 2px dashed var(--de-accent); outline-offset: -4px; }
.de-drop-active .de-main:not(.is-home)::after {
  content: '松开以复制到当前文件夹';
  position: absolute; top: 50%; left: 50%; transform: translate(-50%, -50%); z-index: 5;
  padding: 8px 16px; border-radius: 999px;
  background: var(--de-accent); color: #fff; font-size: 13px;
  pointer-events: none; box-shadow: 0 6px 20px rgba(0,0,0,0.18);
}

/* ---------- 预览面板 ---------- */
.de-preview {
  width: 264px; flex-shrink: 0; overflow: auto;
  padding: 18px 16px; border-left: 1px solid var(--de-hairline);
  background: color-mix(in srgb, var(--background-secondary) 40%, var(--background-primary));
}
.de-preview-hero { display: flex; align-items: center; justify-content: center; height: 112px; margin-bottom: 12px; }
.de-preview-hero .de-ficon { width: 72px; height: 72px; }
.de-preview-hero img { max-width: 100%; max-height: 112px; object-fit: contain; border-radius: 6px; }
.de-preview-name { font-size: 14px; font-weight: 600; text-align: center; word-break: break-all; }
.de-preview-kind { margin: 2px 0 14px; font-size: 12px; text-align: center; color: var(--text-muted); }
.de-facts { display: flex; flex-direction: column; gap: 7px; }
.de-fact { display: flex; gap: 10px; font-size: 12px; }
.de-fact-k { width: 56px; flex-shrink: 0; color: var(--text-faint); }
.de-fact-v { flex: 1; min-width: 0; word-break: break-all; }
.de-preview .de-preview-text {
  margin: 14px 0 0; padding: 8px 10px; max-height: 220px; overflow: auto;
  font-family: var(--font-monospace); font-size: 11px; line-height: 1.5;
  white-space: pre-wrap; word-break: break-all;
  background: var(--de-fill); border-radius: 6px;
}

/* ---------- 状态栏 ---------- */
.de-status {
  display: flex; align-items: center; gap: 16px; flex-shrink: 0;
  height: 24px; padding: 0 12px;
  font-size: 11.5px; color: var(--text-faint);
  background: var(--de-bar); border-top: 1px solid var(--de-hairline);
}

/* ---------- 传输进度浮层（复制 / 移动大文件夹） ---------- */
.de-transfer {
  position: absolute; right: 16px; bottom: 36px; z-index: 60;
  width: 320px; max-width: calc(100% - 32px);
  padding: 12px 14px 11px; border-radius: 12px;
  background: color-mix(in srgb, var(--background-secondary) 88%, var(--background-primary));
  border: 1px solid var(--de-hairline);
  box-shadow: 0 12px 32px rgba(0,0,0,0.22), 0 2px 6px rgba(0,0,0,0.10);
  -webkit-backdrop-filter: blur(18px); backdrop-filter: blur(18px);
  animation: de-transfer-in 160ms ease;
}
@keyframes de-transfer-in {
  from { opacity: 0; transform: translateY(8px) scale(0.98); }
  to { opacity: 1; transform: translateY(0) scale(1); }
}
.de-transfer-head { display: flex; align-items: center; gap: 7px; }
.de-transfer-icon { display: inline-flex; flex-shrink: 0; color: var(--de-accent); }
.de-transfer-icon svg { width: 15px; height: 15px; }
.de-transfer-title { flex: 1; min-width: 0; font-size: 13px; font-weight: 600; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.de-transfer-pct { flex-shrink: 0; font-size: 12px; color: var(--text-muted); font-variant-numeric: tabular-nums; }
.de-transfer-close {
  display: inline-flex; align-items: center; justify-content: center; flex-shrink: 0;
  width: 20px; height: 20px; padding: 0; margin: -2px -4px -2px 0;
  border: none; border-radius: 50%; background: transparent; color: var(--text-muted); cursor: pointer;
}
.de-transfer-close svg { width: 13px; height: 13px; }
.de-transfer-close:hover { background: var(--de-fill-strong); color: var(--text-normal); }
.de-transfer-track {
  position: relative; height: 6px; margin: 10px 0 8px;
  border-radius: 999px; background: var(--de-fill-strong); overflow: hidden;
}
.de-transfer-fill {
  height: 100%; width: 0; border-radius: 999px; background: var(--de-accent);
  transition: width 180ms ease, background 160ms ease;
}
.de-transfer.is-indeterminate .de-transfer-fill {
  width: 38% !important; animation: de-transfer-slide 1.2s ease-in-out infinite;
}
@keyframes de-transfer-slide {
  from { transform: translateX(-110%); }
  to { transform: translateX(280%); }
}
.de-transfer-detail {
  font-size: 12px; color: var(--text-normal);
  white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
}
.de-transfer-detail:empty { display: none; }
.de-transfer-stats {
  margin-top: 3px; font-size: 11.5px; color: var(--text-faint);
  font-variant-numeric: tabular-nums;
  white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
}
.de-transfer.is-done .de-transfer-icon { color: #30D158; }
.de-transfer.is-done .de-transfer-fill { background: #30D158; }
.de-transfer.is-failed { border-color: color-mix(in srgb, #FF3B30 45%, var(--de-hairline)); }
.de-transfer.is-failed .de-transfer-icon { color: #FF3B30; }
.de-transfer.is-failed .de-transfer-fill { background: #FF3B30; }
.de-transfer.is-failed .de-transfer-detail { color: var(--text-error); }

/* ---------- 此电脑 ---------- */
.de-home { padding: 28px 32px 40px; max-width: 960px; }
.de-home-title { margin: 0 0 16px; font-size: 22px; font-weight: 600; letter-spacing: -0.01em; }
.de-path-row { display: flex; gap: 8px; margin-bottom: 24px; }
.de-path-row .de-path-input {
  flex: 1; height: 32px; padding: 0 12px;
  border: 1px solid var(--de-hairline); border-radius: 8px;
  background: var(--background-primary); font-family: var(--de-font); font-size: 13px;
}
.de-path-row .de-path-input:focus { outline: none; border-color: var(--de-accent); box-shadow: 0 0 0 3px var(--de-accent-soft); }
.de-drive-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(250px, 1fr)); gap: 12px; }
.de-drive-card {
  display: flex; align-items: center; gap: 12px; padding: 14px;
  border-radius: 12px; background: var(--de-fill); cursor: pointer;
  transition: background 120ms ease, transform 120ms ease;
}
.de-drive-card:hover { background: var(--de-fill-strong); transform: translateY(-1px); }
.de-drive-icon {
  display: flex; align-items: center; justify-content: center;
  width: 40px; height: 40px; flex-shrink: 0; border-radius: 10px;
  background: var(--de-accent-soft); color: var(--de-accent);
}
.de-drive-icon svg { width: 22px; height: 22px; }
.de-drive-info { flex: 1; min-width: 0; }
.de-drive-name { font-size: 14px; font-weight: 500; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.de-drive-sub { font-size: 12px; color: var(--text-muted); }

/* ---------- 弹窗 ---------- */
.de-modal { padding: 20px 22px 18px; }
.de-modal-title { margin: 0 0 4px; font-size: 17px; font-weight: 600; word-break: break-all; }
.de-modal-sub { margin: 0 0 14px; font-size: 12.5px; color: var(--text-muted); }
.de-modal h3 { margin: 16px 0 4px; font-size: 13px; font-weight: 600; color: var(--text-muted); }
.de-modal-actions { display: flex; justify-content: flex-end; gap: 8px; margin-top: 18px; }
.de-danger-box {
  padding: 12px 14px; border-radius: 8px; line-height: 1.7; font-size: 13.5px;
  background: color-mix(in srgb, #FF3B30 10%, transparent);
  border: 1px solid color-mix(in srgb, #FF3B30 35%, transparent);
}
.de-btn-danger { background: #FF3B30; color: #fff; border: none; }
.de-modal-img { display: block; max-width: 100%; max-height: 64vh; margin: 0 auto; object-fit: contain; border-radius: 6px; }
.de-modal-frame { width: 100%; height: 68vh; border: none; border-radius: 8px; }
.de-modal-text {
  margin: 0; padding: 12px; max-height: 64vh; overflow: auto;
  font-family: var(--font-monospace); font-size: 12px; line-height: 1.5;
  white-space: pre-wrap; word-break: break-all;
  background: var(--de-fill); border-radius: 8px;
}
.de-modal-facts { text-align: center; font-size: 13px; color: var(--text-muted); margin-bottom: 8px; }
.de-clip-list { display: flex; flex-direction: column; gap: 6px; max-height: 50vh; overflow: auto; }
.de-clip-row { display: flex; align-items: center; gap: 10px; padding: 10px 12px; border-radius: 8px; background: var(--de-fill); }
.de-clip-info { flex: 1; min-width: 0; }
.de-clip-title { font-size: 13px; font-weight: 500; }
.de-clip-desc { font-size: 12px; color: var(--text-muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.de-clip-btns { display: flex; gap: 6px; flex-shrink: 0; }
.de-preset-row { display: flex; flex-wrap: wrap; gap: 6px; margin: 12px 0; }
.de-preset-row button {
  padding: 4px 10px; border-radius: 6px; border: 1px solid var(--de-hairline);
  background: transparent; font-size: 12px; cursor: pointer;
}
.de-preset-row button:hover { background: var(--de-fill-strong); }
.de-rename-preview { max-height: 300px; overflow: auto; border: 1px solid var(--de-hairline); border-radius: 8px; }
.de-rename-table { width: 100%; border-collapse: collapse; font-size: 13px; }
.de-rename-table th {
  position: sticky; top: 0; padding: 6px 10px; text-align: left; font-weight: 500;
  color: var(--text-muted); background: var(--background-secondary);
  border-bottom: 1px solid var(--de-hairline);
}
.de-rename-table td { padding: 5px 10px; border-bottom: 1px solid color-mix(in srgb, var(--text-normal) 5%, transparent); word-break: break-all; }
.de-changed { color: var(--de-accent); font-weight: 600; }

/* ---------- 滚动条（细、半透明、悬停加深） ---------- */
.de-root ::-webkit-scrollbar { width: 10px; height: 10px; }
.de-root ::-webkit-scrollbar-thumb {
  background: color-mix(in srgb, var(--text-normal) 18%, transparent);
  border: 3px solid transparent; background-clip: content-box; border-radius: 999px;
}
.de-root ::-webkit-scrollbar-thumb:hover { background-color: color-mix(in srgb, var(--text-normal) 34%, transparent); }
.de-root ::-webkit-scrollbar-corner { background: transparent; }
`;
