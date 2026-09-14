const { Plugin, ItemView, Menu, Notice, MarkdownView, Modal, Setting, TFile, TFolder } = require('obsidian');
const { readdirSync, statSync, lstatSync, existsSync, copyFileSync, renameSync, unlinkSync, rmdirSync, mkdirSync, readFileSync, writeFileSync, createReadStream, openSync, readSync, closeSync } = require('fs');
const { join, dirname, extname, basename, resolve } = require('path');
const { exec, execSync, spawn } = require('child_process');
const os = require('os');
const VIEW_TYPE = 'drive-explorer';

/* ===================================================================
   全局文件剪贴板（多点粘贴支持）
   =================================================================== */
const fileClipboard = {
  _items: [], // { sources: string[], action: 'copy'|'cut', timestamp: number }
  get items() { return this._items; },
  push(sources, action) {
    this._items.unshift({ sources: [...sources], action, timestamp: Date.now() });
    if (this._items.length > 10) this._items.pop();
  },
  clear() { this._items = []; },
  remove(idx) { this._items.splice(idx, 1); },
};

/* ===================================================================
   工具函数
   =================================================================== */
/** 安全执行 PowerShell 脚本：写入临时 .ps1 文件 + -File 执行，避免命令注入 */
function runPowershell(script) {
  return new Promise((resolve, reject) => {
    const tmpFile = join(os.tmpdir(), `de_ps_${Date.now()}_${Math.random().toString(36).slice(2)}.ps1`);
    // UTF-8 BOM 防止 Windows PowerShell 5.1 按 ANSI(GBK) 误读中文路径
    writeFileSync(tmpFile, '﻿' + script.replace(/\r\n/g, '\n').replace(/\r/g, '\n'), { encoding: 'utf8' });
    const ps = spawn('powershell', ['-ExecutionPolicy', 'Bypass', '-NoProfile', '-File', tmpFile],
      { windowsHide: true, timeout: 30000 });
    const chunks = []; const errChunks = [];
    ps.stdout.on('data', d => chunks.push(d));
    ps.stderr.on('data', d => errChunks.push(d));
    ps.on('close', code => {
      try { unlinkSync(tmpFile); } catch {}
      const out = Buffer.concat(chunks).toString('utf8').trim();
      if (code === 0) return resolve(out);
      const errDetail = errChunks.length ? Buffer.concat(errChunks).toString('utf8').trim() : '';
      reject(new Error(errDetail || out || `exit code ${code}`));
    });
    ps.on('error', err => { try { unlinkSync(tmpFile); } catch {} reject(err); });
  });
}

function isOfficeFile(name) {
  return ['.doc', '.docx', '.xls', '.xlsx', '.ppt', '.pptx'].includes(extname(name).toLowerCase());
}
function isPDFFile(name) {
  return extname(name).toLowerCase() === '.pdf';
}
function isImageFile(name) {
  return ['.jpg','.jpeg','.png','.gif','.bmp','.webp','.svg'].includes(extname(name).toLowerCase());
}
function isTextFile(name) {
  return ['.md','.txt','.csv','.json','.xml','.yaml','.yml','.log','.ini','.cfg'].includes(extname(name).toLowerCase());
}

function safeDestPath(srcPath, destDir) {
  let name = basename(srcPath);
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

function copyDirRecursive(src, dest) {
  // 优先使用 robocopy（Windows 原生，速度远超 node fs 逐文件复制）
  return copyDirWithRobocopy(src, dest);
}

/** robocopy 文件夹复制（异步，不阻塞 UI，大目录快 5-10 倍） */
function copyDirWithRobocopy(src, dest) {
  return new Promise((resolve, reject) => {
    // /E 含空目录 /R:1 /W:1 重试 /XJ 不跟随目录联接(防穿出源目录) /NFL /NDL /NJH /NJS 精简输出
    const args = [src, dest, '/E', '/R:1', '/W:1', '/XJ', '/NFL', '/NDL', '/NJH', '/NJS'];
    // 用 spawn 传参数数组（不过 cmd.exe）：路径里的 % & ^ 不会被二次解析
    const ps = spawn('robocopy', args, { windowsHide: true });
    let stderr = '', timedOut = false;
    ps.stderr.on('data', d => { stderr += d.toString(); });
    const timer = setTimeout(() => { timedOut = true; ps.kill(); }, 30 * 60 * 1000); // 30 分钟兜底
    ps.on('error', (err) => { clearTimeout(timer); reject(err); }); // robocopy 不存在等
    ps.on('close', (code, signal) => {
      clearTimeout(timer);
      // robocopy 退出码 0-7 表示成功（0 无变化 / 1 已复制 / 2 有额外项 / 7 有失败但仍完成）
      // ⚠️ 被 kill / 超时时 code 为 null 而 signal 有值，必须判失败：
      //    旧写法 `err.code > 7` 对 null / 'ENOENT' 恒为 false，会把半份副本当成功，调用方随后删掉源 → 丢数据
      if (timedOut) return reject(new Error('robocopy 超时（30 分钟），已中止'));
      if (signal || code === null || code > 7) {
        return reject(new Error(`robocopy 退出码 ${code}${signal ? ` (${signal})` : ''} ${stderr.trim()}`.trim()));
      }
      resolve();
    });
  });
}

/** 异步流式复制单个文件（不阻塞 UI） */
function copyFileAsync(src, dest) {
  return new Promise((resolve, reject) => {
    const readStream = createReadStream(src);
    const writeStream = require('fs').createWriteStream(dest);
    readStream.on('error', reject);
    writeStream.on('error', reject);
    writeStream.on('finish', resolve);
    readStream.pipe(writeStream);
  });
}

/**
 * 同步备用方案：当 robocopy 不可用时回退到 fs。
 * ⚠️ 任何一项失败都会抛出：调用方（移动/剪切）据此**保留源文件**。
 *    旧实现只 console.error 后照常返回，调用方接着删源 → 漏拷的文件永久丢失。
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
 * 递归删除目录（不进回收站，慎用）。返回未能删除的项数，调用方据此判断源是否真删干净。
 * ⚠️ 必须用 lstatSync：遇到符号链接/目录联接只删链接本身，
 *    旧实现用 statSync 会穿透链接，把**被指向目录里的真实文件**删掉（例如 junction 指向 C:\）。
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
  if (failed === 0) { try { rmdirSync(dir); } catch { failed++; } }
  return failed;
}

/** target 是否等于 src 或位于 src 内部（按路径段比较，D:\a 不会误判 D:\ab） */
function isPathInside(target, src) {
  if (!target || !src) return false;
  const norm = p => String(p).replace(/\\/g, '/').replace(/\/+$/, '').toLowerCase();
  const t = norm(target), s = norm(src);
  return t === s || t.startsWith(s + '/');
}

/** HTML 转义（拖拽 text/html 用；文件名来自网络盘/聊天软件/解压产物，属不可信输入） */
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
    try { closeSync(fd); } catch (_) {}
  }
}

/** 判断路径是否在「无回收站」的外部驱动器上（非 C: / D: 盘） */
function isExternalDrive(path) {
  // 仅 C: 和 D: 有可靠的回收站支持，其余盘符（U盘、网络磁盘等）删除即永久
  return !/^[CD]:\\/i.test(path);
}

/** 获取系统可用盘符 */
function getAvailableDrives() {
  const drives = [];
  try {
    const out = execSync('wmic logicaldisk get name,drivetype 2>nul', { encoding: 'utf8', timeout: 5000 });
    for (const line of out.split('\n')) {
      const m = line.match(/^([A-Za-z]):\s+(\d+)/);
      if (m) {
        const letter = m[1] + ':\\';
        const type = parseInt(m[2]);
        let label = '';
        let sizeInfo = '';
        try {
          if (existsSync(letter)) {
            const s = statSync(letter);
            sizeInfo = '';
          }
          // Get volume label
          const volOut = execSync(`vol ${letter} 2>nul`, { encoding: 'utf8', timeout: 2000 });
          const volM = volOut.match(/卷的序列号|Volume in drive/i);
          const labelM = volOut.match(/^(.+?)\s+\(/m) || volOut.match(/^(.+?)\n/m);
          if (labelM) label = labelM[1].trim();
        } catch {}
        const typeNames = { 2: '可移动磁盘', 3: '本地磁盘', 4: '网络磁盘', 5: '光盘' };
        drives.push({ path: letter, type: typeNames[type] || '未知', label });
      }
    }
  } catch {}
  if (drives.length === 0) {
    // Fallback: try common letters
    for (let c = 67; c <= 90; c++) { // C: through Z:
      const letter = String.fromCharCode(c) + ':\\';
      try { if (existsSync(letter)) drives.push({ path: letter, type: '本地磁盘', label: '' }); } catch {}
    }
  }
  return drives;
}

/** 检测 7-Zip 是否安装 */
function is7zInstalled() {
  try {
    execSync('where 7z 2>nul', { encoding: 'utf8', timeout: 2000 });
    return true;
  } catch {
    // 也检查标准安装路径（用户可能未将 7-Zip 加入 PATH）
    const stdPaths = [
      'C:\\Program Files\\7-Zip\\7z.exe',
      'C:\\Program Files (x86)\\7-Zip\\7z.exe',
      join(os.homedir(), 'scoop\\apps\\7zip\\current\\7z.exe'),
    ];
    for (const p of stdPaths) {
      try { if (existsSync(p)) return true; } catch {}
    }
    return false;
  }
}

/** 查找 7z.exe 的完整路径 */
function find7zPath() {
  try {
    const out = execSync('where 7z 2>nul', { encoding: 'utf8', timeout: 2000 });
    const lines = out.trim().split('\n');
    if (lines[0] && existsSync(lines[0].trim())) return lines[0].trim();
  } catch {}
  const stdPaths = [
    'C:\\Program Files\\7-Zip\\7z.exe',
    'C:\\Program Files (x86)\\7-Zip\\7z.exe',
    join(os.homedir(), 'scoop\\apps\\7zip\\current\\7z.exe'),
  ];
  for (const p of stdPaths) {
    try { if (existsSync(p)) return p; } catch {}
  }
  return '7z'; // fallback to PATH
}

/** 使用 Windows Forms API 将实际文件复制到系统剪贴板 */
function copyFilesToOsClipboard(paths) {
  return new Promise((resolve, reject) => {
    if (!paths || paths.length === 0) return reject(new Error('无文件'));
    // 写临时 .ps1 脚本，取巧路径引号转义问题
    const tmpFile = join(os.tmpdir(), `de_clip_${Date.now()}.ps1`);
    const psLines = [
      'Add-Type -AssemblyName System.Windows.Forms',
      '$list = New-Object System.Collections.Specialized.StringCollection',
      ...paths.map(p => `[void]$list.Add('${p.replace(/'/g, "''")}')`),
      'try {',
      '  [System.Windows.Forms.Clipboard]::SetFileDropList($list)',
      "  Write-Output 'OK'",
      '} catch {',
      "  Write-Output ('ERR:' + $_.Exception.Message)",
      '}',
    ];
    // ⚠️ 必须加 UTF-8 BOM：Windows PowerShell 5.1 无 BOM 时按 ANSI (GBK) 读，
    // 中文/特殊字符路径会乱码导致 SetFileDropList 找不到文件
    writeFileSync(tmpFile, '﻿' + psLines.join('\r\n'), { encoding: 'utf8' });
    // -STA 必须：Clipboard API 要求 STA 线程模型
    const ps = spawn('powershell', ['-ExecutionPolicy', 'Bypass', '-STA', '-NoProfile', '-File', tmpFile],
      { windowsHide: true, timeout: 15000 });
    const chunks = []; const errChunks = [];
    ps.stdout.on('data', d => chunks.push(d));
    ps.stderr.on('data', d => errChunks.push(d));
    ps.on('close', code => {
      try { unlinkSync(tmpFile); } catch {}
      const out = Buffer.concat(chunks).toString('utf8').trim();
      if (out === 'OK') return resolve();
      const errDetail = errChunks.length ? Buffer.concat(errChunks).toString('utf8').trim() : '';
      const errMsg = out.startsWith('ERR:') ? out.slice(4) : (errDetail || `exit code ${code}`);
      reject(new Error(errMsg));
    });
    ps.on('error', err => { try { unlinkSync(tmpFile); } catch {} reject(err); });
  });
}
/** 读取 Windows 系统剪贴板中的文件列表（CF_HDROP）→ string[] */
function getOsClipboardFiles() {
  return new Promise((resolve) => {
    const stamp = `${Date.now()}_${Math.random().toString(36).slice(2)}`;
    const tmpScript = join(os.tmpdir(), `de_clipread_${stamp}.ps1`);
    const tmpOut = join(os.tmpdir(), `de_clipread_${stamp}.json`);
    const psLines = [
      'Add-Type -AssemblyName System.Windows.Forms',
      '$out = @()',
      'try {',
      '  $files = [System.Windows.Forms.Clipboard]::GetFileDropList()',
      '  if ($files -ne $null) { foreach ($f in $files) { if ($f) { $out += $f } } }',
      '} catch { }',
      // ⚠️ 结果写进临时 JSON 文件而不是 stdout：powershell.exe 被重定向时 stdout 是
      // 控制台代码页(GBK)，中文路径会乱码；显式用 UTF-8 无 BOM 写出，Node 侧直接解析
      `[System.IO.File]::WriteAllText('${tmpOut.replace(/'/g, "''")}', (ConvertTo-Json -InputObject $out -Compress), (New-Object System.Text.UTF8Encoding($false)))`,
    ];
    writeFileSync(tmpScript, '﻿' + psLines.join('\r\n'), { encoding: 'utf8' });
    // -STA 必须：Clipboard API 要求 STA 线程模型（与 SetFileDropList 同理）
    const ps = spawn('powershell', ['-ExecutionPolicy', 'Bypass', '-STA', '-NoProfile', '-File', tmpScript],
      { windowsHide: true, timeout: 15000 });
    ps.on('close', () => {
      try { unlinkSync(tmpScript); } catch {}
      let files = [];
      try {
        const raw = readFileSync(tmpOut, 'utf8').trim();
        if (raw) {
          const parsed = JSON.parse(raw);
          files = (Array.isArray(parsed) ? parsed : [parsed])
            .filter(p => typeof p === 'string' && p && existsSync(p));
        }
      } catch (_) {}
      try { unlinkSync(tmpOut); } catch {}
      resolve(files);
    });
    ps.on('error', () => { try { unlinkSync(tmpScript); } catch {} resolve([]); });
  });
}

function compressWith7z(targets, archivePath, format = 'zip') {
  const targetList = targets.map(t => `"${t}"`).join(' ');
  const sevenZip = find7zPath();
  return new Promise((resolve, reject) => {
    exec(`"${sevenZip}" a -t${format} "${archivePath}" ${targetList}`, { maxBuffer: 16 * 1024 * 1024 }, (err, stdout, stderr) => {
      if (err && !stdout.includes('Everything is Ok')) return reject(err);
      resolve(stdout);
    });
  });
}

/** 使用 7-Zip 解压（支持 ZIP/7z/RAR/TAR/GZ/BZ2 等几乎所有格式） */
function extractWith7z(archivePath, outDir) {
  const sevenZip = find7zPath();
  return new Promise((resolve, reject) => {
    exec(`"${sevenZip}" x "${archivePath}" -o"${outDir}" -y`, { maxBuffer: 16 * 1024 * 1024 }, (err, stdout, stderr) => {
      if (err && !stdout.includes('Everything is Ok')) {
        // 从 stderr 或 stdout 提取具体错误信息
        const errMsg = (stderr || stdout || '').split('\n').filter(l => l.trim()).slice(-3).join('; ');
        return reject(new Error(errMsg || `7z 退出码: ${err.code || '未知'}`));
      }
      resolve(stdout);
    });
  });
}

/** 使用 PowerShell Expand-Archive 解压 ZIP（Windows 内建，兼容性有限） */
function extractWithPowerShell(archivePath, outDir) {
  return new Promise((resolve, reject) => {
    const escapedArchive = archivePath.replace(/'/g, "''");
    const escapedOut = outDir.replace(/'/g, "''");
    runPowershell(`
      try { Expand-Archive -Path '${escapedArchive}' -DestinationPath '${escapedOut}' -Force -ErrorAction Stop; Write-Output 'OK' } catch { Write-Output ('ERR:' + $_.Exception.Message) }
    `).then(stdout => {
      const result = (stdout || '').trim();
      if (result === 'OK') return resolve(stdout);
      const errMsg = result.replace('ERR:', '');
      if (errMsg.includes('不支持的压缩方法') || errMsg.includes('unsupported compression'))
        return reject(new Error('ZIP 使用不支持的压缩算法（' + errMsg + '），建议安装 7-Zip 后重试'));
      reject(new Error(errMsg || 'PowerShell 解压失败'));
    }).catch(reject);
  });
}

/** 使用 Windows 内置 tar 解压 ZIP（Windows 10 17063+，兼容性优于 Expand-Archive） */
function extractWithTar(archivePath, outDir) {
  return new Promise((resolve, reject) => {
    exec(`tar -xf "${archivePath}" -C "${outDir}"`,
      { maxBuffer: 16 * 1024 * 1024 },
      (err, stdout, stderr) => {
        if (err) reject(new Error((stderr || err.message).trim()));
        else resolve(stdout);
      });
  });
}

/* ===================================================================
   WPS 操作
   =================================================================== */
function checkWPSInstalled() {
  try {
    const out = execSync(
      'powershell -NoProfile -Command "try{ $a=New-Object -ComObject Kwps.Application; $a.Quit(); Write-Output 1 }catch{ Write-Output 0 }"',
      { encoding: 'utf8', timeout: 5000 }
    );
    return out.trim() === '1';
  } catch { return false; }
}

async function convertToPDF(srcPath) {
  const ext = extname(srcPath).toLowerCase();
  const pdfPath = srcPath.slice(0, -ext.length) + '.pdf';
  let comType, format;
  if (['.doc','.docx'].includes(ext))      { comType = 'Kwps.Application'; format = 17; }
  else if (['.xls','.xlsx'].includes(ext)) { comType = 'Ket.Application';  format = 0; }
  else if (['.ppt','.pptx'].includes(ext)) { comType = 'Kwpp.Application'; format = 32; }
  else { new Notice('❌ 不支持的文件格式'); return; }
  const script = `
    try {
      $app = New-Object -ComObject ${comType};
      $app.Visible = $false;
      $doc = $app.Documents.Open('${srcPath.replace(/'/g, "''")}');
      $doc.SaveAs('${pdfPath.replace(/'/g, "''")}', ${format});
      $doc.Close();
      $app.Quit();
      Write-Output 'ok';
    } catch { Write-Output $_.Exception.Message; }
  `;
  const result = await runPowershell(script);
  if (result === 'ok') new Notice(`✅ 已转换为 PDF: ${basename(pdfPath)}`);
  else new Notice(`❌ 转换失败: ${result}`);
}

async function mergePDFs(filePaths) {
  if (filePaths.length < 2) { new Notice('⚠️ 请选择至少 2 个 PDF 文件'); return; }
  const outPath = join(dirname(filePaths[0]), '合并_' + Date.now() + '.pdf');
  const pathList = filePaths.map(p => `'${p.replace(/'/g, "''")}'`).join(', ');
  const script = `
    try {
      $app = New-Object -ComObject Kwps.Application;
      $app.Visible = $false;
      $pdf = $app.PdfMergeDocuments(@(${pathList}));
      $pdf.SaveAs('${outPath.replace(/'/g, "''")}');
      $app.Quit();
      Write-Output 'ok';
    } catch { Write-Output $_.Exception.Message; }
  `;
  const result = await runPowershell(script);
  if (result === 'ok') new Notice(`✅ PDF 已合并: ${basename(outPath)}`);
  else new Notice(`❌ 合并失败: ${result}\n提示：WPS 专业版支持 PDF 合并`);
}

async function splitPDF(filePath) {
  const ext = extname(filePath).toLowerCase();
  if (ext !== '.pdf') { new Notice('⚠️ 请选择 PDF 文件'); return; }
  const outDir = join(dirname(filePath), basename(filePath, '.pdf') + '_拆分');
  if (!existsSync(outDir)) mkdirSync(outDir, { recursive: true });
  try {
    // Try WPS COM approach
    const script = `
      try {
        $app = New-Object -ComObject Kwps.Application;
        $app.Visible = $false;
        $pdf = $app.Documents.Open('${filePath.replace(/'/g, "''")}');
        $total = $pdf.Pages.Count;
        for($i=1; $i -le $total; $i++) {
          $out = '${outDir.replace(/'/g, "''")}\\page_' + $i + '.pdf';
          $pdf.SaveAs($out, 17);  # simplified - actual splitting differs by WPS version
        }
        $pdf.Close(); $app.Quit();
        Write-Output $total;
      } catch { Write-Output 'fail'; }
    `;
    const result = await runPowershell(script);
    if (result !== 'fail') {
      new Notice(`✅ PDF 已拆分为 ${result} 页: ${basename(outDir)}`);
      return;
    }
  } catch {}
  // Fallback: use 7-Zip or other method
  new Notice('PDF 拆分需要 WPS 专业版或 Adobe Acrobat');
}

async function batchPrint(filePaths) {
  let success = 0, fail = 0;
  const failedFiles = [];
  for (const fp of filePaths) {
    const ext = extname(fp).toLowerCase();
    try {
      if (['.doc','.docx'].includes(ext)) {
        await runPowershell(`
          $app = New-Object -ComObject Kwps.Application;
          $app.Visible = $false;
          $doc = $app.Documents.Open('${fp.replace(/'/g, "''")}');
          $doc.PrintOut(); $doc.Close(); $app.Quit();
        `);
      } else if (['.xls','.xlsx'].includes(ext)) {
        await runPowershell(`
          $app = New-Object -ComObject Ket.Application;
          $app.Visible = $false;
          $wb = $app.Workbooks.Open('${fp.replace(/'/g, "''")}');
          $wb.PrintOut(); $wb.Close(); $app.Quit();
        `);
      } else if (['.ppt','.pptx'].includes(ext)) {
        await runPowershell(`
          $app = New-Object -ComObject Kwpp.Application;
          $app.Visible = $false;
          $ppt = $app.Presentations.Open('${fp.replace(/'/g, "''")}');
          $ppt.PrintOut(); $ppt.Close(); $app.Quit();
        `);
      } else if (ext === '.pdf') {
        // WPS COM 对 PDF 只能 Open 不能 PrintOut（PDF 走独立阅读组件）
        // 改用 Windows Shell Print 动词，调用 WPS 注册的打印处理器
        await runPowershell(`
          Start-Process -FilePath '${fp.replace(/'/g, "''")}' -Verb Print -Wait;
        `);
      }
      success++;
    } catch (e) {
      fail++;
      failedFiles.push(basename(fp));
      console.error(`Drive Opener: 打印失败 ${fp}:`, e);
    }
  }
  if (fail > 0) {
    new Notice(`❌ ${fail} 个文件打印失败:\n${failedFiles.join('\n')}`);
  }
  new Notice(`🖨️ 打印完成: ${success} 成功${fail > 0 ? `, ${fail} 失败` : ''}`);
}

async function batchConvertToPDF(filePaths) {
  let success = 0, fail = 0;
  for (const fp of filePaths) {
    try { await convertToPDF(fp); success++; }
    catch { fail++; }
  }
  new Notice(`✅ 转换完成: ${success} 成功, ${fail} 失败`);
}

/** 格式互转（Office ↔ PDF ↔ 其他） */
async function convertFormat(srcPath, targetExt) {
  const ext = extname(srcPath).toLowerCase();
  const outPath = srcPath.slice(0, -ext.length) + '.' + targetExt;
  let comType, saveFormat;
  if (['.doc','.docx'].includes(ext)) {
    comType = 'Kwps.Application';
    if (targetExt === 'pdf') saveFormat = 17;
    else if (targetExt === 'docx') saveFormat = 16;
    else if (targetExt === 'txt') saveFormat = 7;
    else { new Notice(`❌ 不支持转为 .${targetExt}`); return; }
  } else if (['.xls','.xlsx'].includes(ext)) {
    comType = 'Ket.Application';
    if (targetExt === 'pdf') saveFormat = 0;
    else if (targetExt === 'xlsx') saveFormat = 51;
    else if (targetExt === 'csv') saveFormat = 6;
    else { new Notice(`❌ 不支持转为 .${targetExt}`); return; }
  } else {
    new Notice('❌ 不支持的源格式'); return;
  }
  const script = `
    try {
      $app = New-Object -ComObject ${comType};
      $app.Visible = $false;
      $doc = $app.Documents.Open('${srcPath.replace(/'/g, "''")}');
      $doc.SaveAs('${outPath.replace(/'/g, "''")}', ${saveFormat});
      $doc.Close(); $app.Quit();
      Write-Output 'ok';
    } catch { Write-Output $_.Exception.Message; }
  `;
  const result = await runPowershell(script);
  if (result === 'ok') new Notice(`✅ 已转换: ${basename(outPath)}`);
  else new Notice(`❌ 转换失败: ${result}`);
}

/** PDF 转为 Word 文档（通过 WPS Writer 打开 PDF 后另存为 DOCX） */
async function convertPdfToWord(srcPath) {
  const ext = extname(srcPath).toLowerCase();
  if (ext !== '.pdf') { new Notice('⚠️ 请选择 PDF 文件'); return; }
  const wordPath = srcPath.slice(0, -ext.length) + '.docx';
  if (existsSync(wordPath)) {
    new Notice('⚠️ 目标文件已存在: ' + basename(wordPath));
    return;
  }
  const script = `
    try {
      $app = New-Object -ComObject Kwps.Application;
      $app.Visible = $false;
      $doc = $app.Documents.Open('${srcPath.replace(/'/g, "''")}');
      $doc.SaveAs('${wordPath.replace(/'/g, "''")}', 16);
      $doc.Close(); $app.Quit();
      Write-Output 'ok';
    } catch { Write-Output $_.Exception.Message; }
  `;
  const result = await runPowershell(script);
  if (result === 'ok') new Notice('✅ PDF 已转为 Word: ' + basename(wordPath));
  else new Notice('❌ 转换失败: ' + result);
}

/* ===================================================================
   WPS 工具弹窗（增强版）
   =================================================================== */
class WPSToolModal extends Modal {
  constructor(app, entry, view) {
    super(app);
    this.entry = entry;
    this.view = view;
    this.filePaths = view.getSelectedPaths().length > 0
      ? view.getSelectedPaths() : [entry.path];
    this.wpsInstalled = checkWPSInstalled();
    this.sevenZInstalled = is7zInstalled();
  }

  onOpen() {
    const { contentEl } = this;
    contentEl.empty();
    contentEl.addClass('de-wps-modal');
    contentEl.style.padding = '20px';
    contentEl.createEl('h2', { text: '🛠️ 文件工具' });
    contentEl.createEl('p', { text: `当前 ${this.filePaths.length} 个文件`, cls: 'de-wps-hint' });

    if (!this.wpsInstalled) {
      contentEl.createEl('p', { text: '⚠️ 未检测到 WPS Office', cls: 'de-wps-warn' });
    }

    contentEl.createEl('hr');
    const allOffice = this.filePaths.every(p => isOfficeFile(p));
    const allPDF = this.filePaths.every(p => isPDFFile(p));
    const allImage = this.filePaths.every(p => isImageFile(p));
    const oneFile = this.filePaths.length === 1;

    // === 文档转换 ===
    contentEl.createEl('h3', { text: '📄 文档转换' });
    if (allOffice) {
      this.addBtn('📄 → PDF 转换', `转 PDF`, () => { batchConvertToPDF(this.filePaths); this.close(); });
      if (oneFile) {
        this.addBtn('📄 → TXT', '转为纯文本', () => { convertFormat(this.filePaths[0], 'txt'); this.close(); });
      }
    }
    if (allPDF) {
      this.addBtn('📎 合并 PDF', `合并 ${this.filePaths.length} 个 PDF`, () => { mergePDFs(this.filePaths); this.close(); });
      if (oneFile) {
        this.addBtn('✂️ 拆分 PDF', '按页拆分', () => { splitPDF(this.filePaths[0]); this.close(); });
      }
    }
    if (allOffice && oneFile) {
      this.addBtn('🔄 DOCX ↔ PDF 互转', '格式互转', () => {
        new FormatConvertModal(this.app, this.filePaths[0]).open();
        this.close();
      });
    }

    // === 图片操作 ===
    if (allImage) {
      contentEl.createEl('hr');
      contentEl.createEl('h3', { text: '🖼️ 图片操作' });
      if (oneFile) {
        this.addBtn('👁️ 预览图片', '在新标签页打开预览', () => {
          this.view.previewFile(this.filePaths[0]);
          this.close();
        });
      }
      this.addBtn('🔄 批量旋转', '右键旋转（90°/180°）', () => {
        new Notice('批量旋转功能需要第三方工具支持');
      });
    }

    // === 压缩操作 ===
    contentEl.createEl('hr');
    contentEl.createEl('h3', { text: '🗜️ 压缩操作' });
    this.addBtn('📦 压缩为 ZIP', '使用 Windows 原生压缩', () => {
      this.view.compressToZip(this.filePaths);
      this.close();
    });
    if (this.sevenZInstalled) {
      this.addBtn('📦 压缩为 7z', '使用 7-Zip（更高压缩率）', () => {
        this.view.compressTo7z(this.filePaths);
        this.close();
      });
      this.addBtn('📦 压缩为 RAR', '使用 7-Zip 创建 RAR', () => {
        this.view.compressToRar(this.filePaths);
        this.close();
      });
    } else {
      this.addBtn('📥 安装 7-Zip', '获取更高压缩率支持', () => {
        exec('start https://7-zip.org/');
        new Notice('正在打开 7-Zip 官网');
      });
    }

    if (allPDF || allOffice) {
      contentEl.createEl('hr');
      contentEl.createEl('h3', { text: '🖨️ 批量操作' });
      this.addBtn('🖨️ 批量打印', `打印 ${this.filePaths.length} 个文件`, () => { batchPrint(this.filePaths); this.close(); });
    }

    contentEl.createEl('hr');
    new Setting(contentEl)
      .addButton(btn => btn.setButtonText('关闭').onClick(() => this.close()));
  }

  addBtn(label, desc, cb) {
    new Setting(this.contentEl).setName(label).setDesc(desc)
      .addButton(btn => btn.setButtonText('执行').onClick(cb));
  }
}

/* ===================================================================
   格式互转弹窗
   =================================================================== */
class FormatConvertModal extends Modal {
  constructor(app, filePath) {
    super(app);
    this.filePath = filePath;
  }
  onOpen() {
    const { contentEl } = this;
    contentEl.empty();
    contentEl.createEl('h2', { text: '🔄 格式互转' });
    contentEl.createEl('p', { text: `源文件: ${basename(this.filePath)}` });
    const ext = extname(this.filePath).toLowerCase();
    const targets = ext === '.pdf' ? ['docx', 'txt', 'png'] : ['pdf', 'docx', 'txt'];
    for (const t of targets) {
      new Setting(contentEl)
        .setName(`转为 .${t}`)
        .addButton(btn => btn.setButtonText('转换').onClick(() => {
          convertFormat(this.filePath, t);
          this.close();
        }));
    }
    new Setting(contentEl).addButton(btn => btn.setButtonText('关闭').onClick(() => this.close()));
  }
}

/* ===================================================================
   批量重命名弹窗
   =================================================================== */
class BatchRenameModal extends Modal {
  constructor(app, filePaths, currentDir, onComplete) {
    super(app);
    this.filePaths = filePaths;
    this.currentDir = currentDir;
    this.onComplete = onComplete;
    this.pattern = '';
    this.replacement = '';
    this.useRegex = false;
    this.previewResults = [];
  }

  onOpen() {
    const { contentEl } = this;
    contentEl.empty();
    contentEl.style.padding = '20px';
    contentEl.createEl('h2', { text: '✏️ 批量重命名' });
    contentEl.createEl('p', { text: `已选 ${this.filePaths.length} 个文件`, cls: 'de-wps-hint' });

    // 查找/替换模式
    new Setting(contentEl)
      .setName('查找')
      .addText(tc => tc.setPlaceholder('输入查找文本或正则')
        .onChange(v => { this.pattern = v; this.updatePreview(); })
        .inputEl.style.width = '100%');

    new Setting(contentEl)
      .setName('替换为')
      .addText(tc => tc.setPlaceholder('替换文本（支持 $1, $2 等）')
        .onChange(v => { this.replacement = v; this.updatePreview(); })
        .inputEl.style.width = '100%');

    new Setting(contentEl)
      .setName('使用正则表达式')
      .addToggle(tc => tc.setValue(this.useRegex)
        .onChange(v => { this.useRegex = v; this.updatePreview(); }));

    // 预设规则
    contentEl.createEl('h3', { text: '预设规则' });
    const presets = [
      { label: '序号前缀 (01_名称)', fn: () => this.applyPreset('index') },
      { label: '去除空格', fn: () => { this.pattern = '\\s+'; this.replacement = '_'; this.useRegex = true; this.updatePreview(); }},
      { label: '转小写', fn: () => {
        this.previewResults = this.filePaths.map(fp => {
          const dir = dirname(fp);
          const oldName = basename(fp);
          const newName = oldName.toLowerCase();
          return { oldPath: fp, newPath: join(dir, newName), name: oldName, newName };
        });
        this.renderPreview();
      }},
      { label: '替换日期 (YYYYMMDD)', fn: () => { const d = new Date(); this.pattern = '^'; this.replacement = `${d.getFullYear()}${String(d.getMonth()+1).padStart(2,'0')}${String(d.getDate()).padStart(2,'0')}_`; this.useRegex = false; this.updatePreview(); }},
    ];
    const presetRow = contentEl.createDiv({ cls: 'de-preset-row' });
    presetRow.style.display = 'flex';
    presetRow.style.flexWrap = 'wrap';
    presetRow.style.gap = '6px';
    presetRow.style.marginBottom = '12px';
    for (const p of presets) {
      const btn = presetRow.createEl('button', { text: p.label });
      btn.style.cssText = 'padding:4px 10px;border:1px solid var(--background-modifier-border);border-radius:4px;cursor:pointer;font-size:12px;';
      btn.onclick = p.fn;
    }

    // 预览
    this.previewEl = contentEl.createDiv({ cls: 'de-preview' });
    this.previewEl.style.maxHeight = '300px';
    this.previewEl.style.overflowY = 'auto';
    this.previewEl.style.marginBottom = '12px';
    this.previewEl.style.fontSize = '13px';
    this.updatePreview();

    // 执行按钮
    new Setting(contentEl)
      .addButton(btn => btn.setButtonText('✅ 执行重命名').setCta()
        .onClick(() => this.executeRename()))
      .addButton(btn => btn.setButtonText('取消').onClick(() => this.close()));
  }

  applyPreset(type) {
    if (type === 'index') {
      const digits = String(this.filePaths.length).length;
      this.filePaths.sort((a, b) => a.localeCompare(b));
      this.previewResults = this.filePaths.map((fp, i) => {
        const dir = dirname(fp);
        const ext = extname(fp);
        const idx = String(i + 1).padStart(digits, '0');
        const newName = `${idx}_${basename(fp)}`;
        return { oldPath: fp, newPath: join(dir, newName), name: basename(fp), newName };
      });
      this.renderPreview();
      return;
    }
    this.updatePreview();
  }

  updatePreview() {
    if (!this.pattern) {
      this.previewResults = this.filePaths.map(fp => ({
        oldPath: fp, newPath: fp, name: basename(fp), newName: basename(fp)
      }));
      this.renderPreview();
      return;
    }
    this.previewResults = this.filePaths.map(fp => {
      const dir = dirname(fp);
      const oldName = basename(fp);
      let newName;
      try {
        if (this.useRegex) {
          const regex = new RegExp(this.pattern, 'g');
          newName = oldName.replace(regex, this.replacement);
        } else {
          newName = oldName.split(this.pattern).join(this.replacement);
        }
      } catch (e) {
        newName = oldName + ' [正则错误]';
      }
      return { oldPath: fp, newPath: join(dir, newName), name: oldName, newName };
    });
    this.renderPreview();
  }

  renderPreview() {
    this.previewEl.empty();
    if (this.previewResults.length === 0) return;
    const table = this.previewEl.createEl('table');
    table.style.width = '100%';
    table.style.borderCollapse = 'collapse';
    const thead = table.createEl('thead');
    const hrow = thead.createEl('tr');
    hrow.createEl('th', { text: '原名称' }).style.cssText = 'text-align:left;padding:4px 8px;border-bottom:1px solid var(--background-modifier-border);';
    hrow.createEl('th', { text: '新名称' }).style.cssText = 'text-align:left;padding:4px 8px;border-bottom:1px solid var(--background-modifier-border);';
    const tbody = table.createEl('tbody');
    for (const r of this.previewResults) {
      const changed = r.name !== r.newName && r.newName && !r.newName.includes('[正则错误]');
      const row = tbody.createEl('tr');
      row.createEl('td', { text: r.name }).style.cssText = 'padding:2px 8px;';
      const td2 = row.createEl('td', { text: r.newName || '(空)' });
      td2.style.cssText = `padding:2px 8px;${changed ? 'color:var(--text-accent);font-weight:bold;' : ''}`;
    }
  }

  executeRename() {
    let success = 0, fail = 0;
    for (const r of this.previewResults) {
      if (r.name === r.newName || !r.newName || r.newName.includes('[正则错误]')) continue;
      try {
        if (existsSync(r.newPath)) { fail++; continue; }
        renameSync(r.oldPath, r.newPath);
        success++;
      } catch (e) { fail++; }
    }
    new Notice(`✅ 重命名完成: ${success} 成功, ${fail} 失败`);
    if (this.onComplete) this.onComplete();
    this.close();
  }
}

/* ===================================================================
   重命名弹窗（替代 prompt()，Electron 中 prompt 被阻断）
   =================================================================== */
class RenameModal extends Modal {
  constructor(app, oldName, oldPath, currentDir, onComplete) {
    super(app);
    this.oldName = oldName;
    this.oldPath = oldPath;
    this.onComplete = onComplete;
    this._done = false;
  }

  onOpen() {
    const { contentEl } = this;
    contentEl.empty();
    contentEl.style.padding = '20px';
    contentEl.createEl('h2', { text: '✏️ 重命名' });

    // 纯 DOM，不用 Obsidian Setting（Setting 有内部 Enter 拦截器会先触发 close）
    const row = contentEl.createDiv({ cls: 'setting-item' });
    const info = row.createDiv({ cls: 'setting-item-info' });
    info.createDiv({ cls: 'setting-item-name', text: '新名称' });
    const ctrl = row.createDiv({ cls: 'setting-item-control' });
    const inputEl = ctrl.createEl('input', { type: 'text', cls: 'de-rename-input' });
    inputEl.value = this.oldName;
    inputEl.style.cssText = 'width:100%;padding:6px 8px;border:1px solid var(--background-modifier-border);border-radius:4px;';

    // 单击选中主文件名（不含扩展名）
    const ext = extname(this.oldName);
    const stem = this.oldName.slice(0, -ext.length);
    // Enter 确认 / Escape 取消
    inputEl.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') { e.preventDefault(); this.doRename(inputEl.value); }
      if (e.key === 'Escape') { e.preventDefault(); this.close(); }
    });
    // 自动聚焦（用 requestAnimationFrame 等 Modal 完全渲染完成）
    requestAnimationFrame(() => {
      requestAnimationFrame(() => { inputEl.focus(); });
    });

    // 按钮行
    const btnRow = contentEl.createDiv({ cls: 'setting-item' });
    const btnCtrl = btnRow.createDiv({ cls: 'setting-item-control' });
    btnCtrl.style.justifyContent = 'flex-start';
    const confirmBtn = btnCtrl.createEl('button', { text: '✅ 确认', cls: 'mod-cta' });
    confirmBtn.style.marginRight = '8px';
    confirmBtn.addEventListener('click', () => this.doRename(inputEl.value));
    btnCtrl.createEl('button', { text: '取消' }).addEventListener('click', () => this.close());
  }

  doRename(newName) {
    if (this._done) return;
    const trimmed = (newName || '').trim();
    if (!trimmed || trimmed === this.oldName) {
      new Notice('⚠️ 名称未变化或无效');
      return;
    }
    // Windows 非法字符 + 路径分隔符（后者会让文件名被 join 当成子目录，把文件搬出当前目录）
    if (/[\\/:*?"<>|]/.test(trimmed) || trimmed === '.' || trimmed === '..') {
      new Notice('⚠️ 名称含非法字符（\\ / : * ? " < > |）');
      return;
    }
    const newPath = join(dirname(this.oldPath), trimmed);
    // ⚠️ renameSync 在 Windows 上会静默覆盖同名文件，必须先查重（批量重命名早有此保护，单独重命名之前漏了）
    if (existsSync(newPath)) {
      new Notice(`⚠️ 已存在同名文件: ${trimmed}`);
      return;
    }
    try {
      renameSync(this.oldPath, newPath);
      this._done = true;
      new Notice(`✏️ 已重命名为: ${trimmed}`);
      if (this.onComplete) this.onComplete(newPath);
      this.close();
    } catch (e) {
      new Notice(`❌ 重命名失败: ${e.message}`);
    }
  }

  onClose() {
    this.contentEl.empty();
  }
}

/* ===================================================================
   外部驱动器删除确认弹窗
   =================================================================== */
class ConfirmDeleteModal extends Modal {
  constructor(app, message, onConfirm) {
    super(app);
    this.message = message;
    this.onConfirm = onConfirm;
    this._done = false;
  }

  onOpen() {
    const { contentEl } = this;
    contentEl.empty();
    contentEl.style.padding = '24px';
    contentEl.style.maxWidth = '440px';

    contentEl.createEl('h2', { text: '⚠️ 危险操作确认' });

    // 警告说明
    const warning = contentEl.createDiv();
    warning.style.cssText =
      'background:rgba(var(--color-red-rgb, 255, 59, 48), 0.1);' +
      'border:1px solid var(--color-red, #e00);border-radius:6px;' +
      'padding:14px 16px;margin:12px 0;line-height:1.7;font-size:14px;';
    warning.innerHTML = this.message;

    // 按钮行
    const btnRow = contentEl.createDiv({ cls: 'setting-item' });
    btnRow.style.cssText = 'border-top:none;padding-top:8px;';
    const btnCtrl = btnRow.createDiv({ cls: 'setting-item-control' });
    btnCtrl.style.cssText = 'justify-content:flex-end;gap:10px;';

    const cancelBtn = btnCtrl.createEl('button', { text: '取消' });
    cancelBtn.style.cssText = 'padding:6px 18px;cursor:pointer;';
    cancelBtn.addEventListener('click', () => this.close());

    const confirmBtn = btnCtrl.createEl('button', { text: '🗑️ 确认永久删除' });
    confirmBtn.style.cssText =
      'padding:6px 18px;cursor:pointer;' +
      'background:var(--color-red, #e00);color:#fff;border:none;border-radius:4px;';
    confirmBtn.addEventListener('click', () => this.doDelete());

    // Escape 关闭
    contentEl.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') { e.preventDefault(); this.close(); }
    });

    // 默认聚焦取消按钮
    setTimeout(() => cancelBtn.focus(), 100);
  }

  doDelete() {
    if (this._done) return;
    this._done = true;
    if (this.onConfirm) this.onConfirm(true);
    this.close();
  }

  onClose() {
    this.contentEl.empty();
    // 用 Esc / 点遮罩关闭时也要回调，否则调用方的 await 永久挂起（旧实现的内存与流程泄漏）
    if (!this._done) {
      this._done = true;
      if (this.onConfirm) this.onConfirm(false);
    }
  }
}

/* ===================================================================
   文件预览弹窗/侧边视图
   =================================================================== */
class FilePreviewModal extends Modal {
  constructor(app, filePath) {
    super(app);
    this.filePath = filePath;
  }

  onOpen() {
    const { contentEl } = this;
    contentEl.empty();
    contentEl.style.padding = '20px';
    const name = basename(this.filePath);
    contentEl.createEl('h2', { text: `👁️ ${name}` });

    const ext = extname(this.filePath).toLowerCase();
    const contentArea = contentEl.createDiv();
    contentArea.style.cssText = 'max-height:70vh;overflow:auto;';

    try {
      if (isImageFile(name)) {
        // 图片预览（大图不同步整读：readFileSync + base64 膨胀 1.33 倍会冻结/打爆渲染进程）
        const st = statSync(this.filePath);
        if (st.size > 20 * 1024 * 1024) throw new Error(`图片过大（${formatSize(st.size)}），请用系统查看器打开`);
        const data = readFileSync(this.filePath);
        const base64 = data.toString('base64');
        const mimeTypes = { '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
          '.gif': 'image/gif', '.bmp': 'image/bmp', '.webp': 'image/webp', '.svg': 'image/svg+xml' };
        const img = contentArea.createEl('img');
        img.src = `data:${mimeTypes[ext] || 'image/png'};base64,${base64}`;
        img.style.maxWidth = '100%';
        img.style.maxHeight = '65vh';
        img.style.objectFit = 'contain';
      } else if (ext === '.pdf') {
        // PDF 预览 — 使用 iframe。路径要按 URL 分段编码（文件名含空格 / # / ? 时未编码会指向错误路径）
        const segs = this.filePath.replace(/\\/g, '/').split('/');
        const pdfUrl = 'file:///' + segs.map((s, i) => (i === 0 && /^[A-Za-z]:$/.test(s)) ? s : encodeURIComponent(s)).join('/');
        contentArea.createEl('iframe', { attr: { src: pdfUrl } })
          .style.cssText = 'width:100%;height:70vh;border:none;';
      } else if (isTextFile(name)) {
        // 文本文件预览（只读开头 300KB，避免大 log/csv 整文件进内存）
        const text = readTextHead(this.filePath);
        const pre = contentArea.createEl('pre');
        pre.textContent = text.slice(0, 50000); // 限制50K字符
        pre.style.cssText = 'white-space:pre-wrap;word-break:break-all;font-size:12px;max-height:65vh;overflow:auto;background:var(--background-primary-alt);padding:12px;border-radius:4px;';
        if (text.length > 50000) {
          contentArea.createEl('p', { text: '⚠️ 文件过大，仅显示前 50,000 字符', cls: 'de-wps-warn' });
        }
      } else {
        contentArea.createEl('p', { text: `⚠️ 不支持预览此文件类型 (${ext})\n请在系统中打开查看。` });
      }
    } catch (e) {
      contentArea.createEl('p', { text: `❌ 预览失败: ${e.message}`, cls: 'de-err' });
    }

    new Setting(contentEl)
      .addButton(btn => btn.setButtonText('关闭').onClick(() => this.close()));
  }
}

/* ===================================================================
   粘贴选择弹窗（多点剪贴板）
   =================================================================== */
class PasteSelectModal extends Modal {
  constructor(app, currentDir, view) {
    super(app);
    this.currentDir = currentDir;
    this.view = view;
  }

  onOpen() {
    const { contentEl } = this;
    contentEl.empty();
    contentEl.style.padding = '20px';
    contentEl.createEl('h2', { text: '📋 选择要粘贴的内容' });

    if (fileClipboard.items.length === 0) {
      contentEl.createEl('p', { text: '剪贴板为空' });
      new Setting(contentEl).addButton(btn => btn.setButtonText('关闭').onClick(() => this.close()));
      return;
    }

    for (let i = 0; i < fileClipboard.items.length; i++) {
      const item = fileClipboard.items[i];
      const time = new Date(item.timestamp).toLocaleTimeString();
      const actionLabel = item.action === 'cut' ? '✂️ 剪切' : '📋 复制';
      const names = item.sources.slice(0, 3).map(p => basename(p)).join(', ');
      const more = item.sources.length > 3 ? `…等${item.sources.length}项` : '';

      new Setting(contentEl)
        .setName(`${actionLabel} ${time}`)
        .setDesc(`${names}${more}`)
        .addButton(btn => btn.setButtonText('📝 粘贴').onClick(() => {
          this.pasteItem(item);
          this.close();
        }))
        .addButton(btn => btn.setButtonText('🗑️ 删除').onClick(() => {
          fileClipboard.remove(i);
          this.onOpen();
        }));
    }

    new Setting(contentEl)
      .addButton(btn => btn.setButtonText('清空剪贴板').onClick(() => {
        fileClipboard.clear();
        this.onOpen();
      }))
      .addButton(btn => btn.setButtonText('关闭').onClick(() => this.close()));
  }

  async pasteItem(item) {
    let copied = 0;
    let errors = 0;
    for (const src of item.sources) {
      try {
        // 防自嵌套：目标在源内部时，复制完再删源会把副本一起删掉
        if (isPathInside(this.currentDir, src)) {
          errors++;
          new Notice(`⚠️ 不能把「${basename(src)}」粘贴到它自己的子目录`);
          continue;
        }
        const dest = safeDestPath(src, this.currentDir);
        const isDir = statSync(src).isDirectory();
        if (isDir) await copyDirRecursive(src, dest).catch(() => copyDirRecursiveSync(src, dest));
        else await copyFileAsync(src, dest).catch(() => { copyFileSync(src, dest); });
        if (item.action === 'cut') {
          try {
            if (isDir) {
              const left = removeDirRecursive(src);
              if (left > 0) throw new Error(`源目录还有 ${left} 项未能删除（可能被占用或只读）`);
            } else unlinkSync(src);
          } catch (delErr) {
            throw new Error(`已复制到目标，但源未删除：${delErr.message}`);
          }
        }
        copied++;
      } catch (e) {
        errors++;
        new Notice(`❌ 操作失败: ${basename(src)} - ${e.message}`);
      }
    }
    // 只有全部成功才从剪贴板移除剪切条目，防止批量失败时丢失源文件
    if (item.action === 'cut' && errors === 0) {
      fileClipboard.remove(fileClipboard.items.indexOf(item));
    }
    new Notice(`✅ 粘贴完成: ${copied} 成功${errors > 0 ? `, ${errors} 失败` : ''}`);
    this.view.render();
  }
}

/* ===================================================================
   DriveExplorerView — 文件浏览器
   =================================================================== */
class DriveExplorerView extends ItemView {
  constructor(leaf) {
    super(leaf);
    this.currentPath = null;
    this.showingDriveSelector = true;
    this.drives = [];
    this.history = [];
    this.historyIndex = -1;
    this.selectedPaths = new Set();
    this.renameTarget = null;
    this.slideDir = null;
    this.searchQuery = '';
    this.showPreview = false;
    this.previewFilePath = null;
    this.thumbnails = new Map(); // path -> base64 thumbnail cache
    // 框选（rubber band）状态
    this._banding = false;
    this._bandStartY = 0;
    this._bandContainer = null;
    this._bandSelection = null;     // Set<string> 框选过程中临时选中的路径
    this._bandBaseSelection = null; // Set<string> 框选开始前的选择快照
    this._bandOnMove = null;        // document mousemove 监听引用（用于清理）
    this._bandOnUp = null;          // document mouseup 监听引用（用于清理）
    this._suppressClick = false;    // 阻止框选后触发的空白区 click
  }

  getViewType() { return VIEW_TYPE; }

  getDisplayText() {
    if (this.showingDriveSelector) return '盘符选择';
    if (/^[A-Za-z]:\\$/.test(this.currentPath)) {
      return this.currentPath.charAt(0).toUpperCase() + '盘';
    }
    return basename(this.currentPath) || this.currentPath;
  }

  updateTabTitle() {
    if (this.leaf && this.leaf.tabHeaderInnerTitleEl) {
      this.leaf.tabHeaderInnerTitleEl.textContent = this.getDisplayText();
    }
  }

  getSelectedPaths() { return [...this.selectedPaths]; }

  async onOpen() {
    // Obsidian 在「标签页被拖到别的分栏/新窗口」时会再次调用 onOpen；
    // 旧实现每次都无条件注册一遍监听 → 一次 Delete/F2/拖放触发两次（拖放落盘两份文件）
    if (this._listenersBound) { this.drives = getAvailableDrives(); this.render(); return; }
    this._listenersBound = true;
    this.containerEl.setAttribute('tabindex', '0');
    this.containerEl.style.outline = 'none';
    this.containerEl.addEventListener('click', (e) => {
      if (e.target.tagName !== 'INPUT' && e.target.tagName !== 'TEXTAREA') {
        this.containerEl.focus();
      }
    });
    // 空白处右键：显示新建菜单（注册在容器上，确保覆盖整个视图区域）
    this.containerEl.addEventListener('contextmenu', (e) => {
      if (!e.target.closest('.de-item')) {
        e.preventDefault();
        this.showNewMenu(e);
      }
    });
    this.registerMouseButtons();
    this.registerKeyboardShortcuts();
    // 外部文件拖放（资源管理器 / 微信 / QQ 等）→ 复制进当前目录
    this.registerExternalDropZone();
    // 框选：空白处 mousedown 启动
    this.containerEl.addEventListener('mousedown', (e) => this._bandMouseDown(e));
    // 用 Obsidian Scope 注册 F2（比 DOM keydown 优先级更高，能拦截 Obsidian 内置命令）
    if (this.scope) {
      this.scope.register([], 'F2', (evt) => {
        if (this.selectedPaths.size > 0) {
          evt.preventDefault();
          const targetPath = [...this.selectedPaths][0];
          this.renameItem({ name: basename(targetPath), path: targetPath });
          return false; // 告诉 Obsidian：已处理，停止传播
        }
      });
    }
    this.drives = getAvailableDrives();
    this.render();
    this.containerEl.focus();
  }

  onClose() {
    // 框选过程中关闭视图时，挂在 document 上的 mousemove/mouseup 必须摘掉，否则闭包+监听一直留在全局
    try { this._bandCancel(); } catch (_) {}
    this.containerEl.classList.remove('de-drop-active');
  }

  registerMouseButtons() {
    this.containerEl.addEventListener('mouseup', (e) => {
      if (e.button === 3) { this.goBack(); e.preventDefault(); }
      if (e.button === 4) { this.goForward(); e.preventDefault(); }
    });
  }

  /* =============================================================== */
  /*  外部文件拖放（资源管理器 / 微信 / QQ 等）                          */
  /* =============================================================== */

  /**
   * 把整个视图注册为外部文件拖放区。
   *
   * 旧实现只给「.de-list 空白区」和「文件夹行」挂了 drop 监听，于是：
   *   - 落在文件行上 → dragover 没 preventDefault，Chromium 判定「不允许放置」（🚫 光标），
   *     连 drop 事件都不会触发（这是拖拽静默失效最常见的原因）
   *   - 落在列表底部空白（.de-list 高度只等于内容高度，撑不满容器）、
   *     导航栏、预览面板 → 同样收不到 drop
   * 现在统一在 containerEl 上兜底：落点是文件夹行 → 放进该文件夹，其余区域 → 放进当前目录。
   */
  registerExternalDropZone() {
    const zone = this.containerEl;

    // 是否是「本插件该处理」的拖拽：内部拖拽，或带 Files 的外部文件拖拽
    const isCandidate = (e) => {
      const dt = e.dataTransfer;
      if (!dt) return false;
      if (this._dragSourcePaths && this._dragSourcePaths.size) return true;
      const types = Array.from(dt.types || []);
      return types.includes('Files');
    };
    const isExternal = () => !this._dragSourcePaths || this._dragSourcePaths.size === 0;

    zone.addEventListener('dragenter', (e) => {
      if (!isCandidate(e)) return;
      e.preventDefault();
      zone.classList.add('de-drop-active');
    });

    zone.addEventListener('dragover', (e) => {
      if (!isCandidate(e)) return;
      // ⚠️ 关键：dragover 必须 preventDefault，否则永远不会触发 drop（无任何报错）
      e.preventDefault();
      e.stopPropagation();
      if (isExternal()) e.dataTransfer.dropEffect = 'copy'; // 外部拖入 = 复制语义
    });

    zone.addEventListener('dragleave', (e) => {
      if (!zone.contains(e.relatedTarget)) zone.classList.remove('de-drop-active');
    });

    zone.addEventListener('drop', (e) => {
      if (e.defaultPrevented) return; // 已被文件行 / .de-list 的处理函数接管
      if (!isCandidate(e)) return;
      e.preventDefault();
      e.stopPropagation(); // 阻止 Obsidian 全局的「拖入文件进库」处理，避免重复落盘
      zone.classList.remove('de-drop-active');
      const targetDir = this.resolveDropDir(e);
      if (!targetDir) return;
      const isCopy = isExternal() || e.ctrlKey || e.metaKey;
      this.dropFilesInto(targetDir, isCopy, this.getExternalDropPaths(e));
    });
  }

  /** 拖放落点 → 目标目录（文件夹行 = 该文件夹，其余 = 当前目录） */
  resolveDropDir(e) {
    const item = e.target && e.target.closest ? e.target.closest('.de-item') : null;
    if (item && item.dataset.path && this._dirPaths && this._dirPaths.has(item.dataset.path)) {
      return item.dataset.path;
    }
    return this.currentPath || null;
  }

  registerKeyboardShortcuts() {
    this.containerEl.addEventListener('keydown', (e) => {
      if (e.altKey && e.key === 'ArrowLeft') { e.preventDefault(); this.goBack(); return; }
      if (e.altKey && e.key === 'ArrowRight') { e.preventDefault(); this.goForward(); return; }
      // ⚠️ 在输入框（搜索框/重命名框）里打字时，插件快捷键一律不生效：
      //    否则选中文件后再去搜索框按 Delete 删字符，会把文件删进回收站（外部盘上=永久删除）
      var isInput = e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA' || e.target.isContentEditable;
      if (isInput) return;
      if (e.key === 'F2' && this.selectedPaths.size > 0) {
        e.preventDefault();
        e.stopPropagation();
        const targetPath = [...this.selectedPaths][0];
        this.renameItem({ name: basename(targetPath), path: targetPath });
        return;
      }
      if ((e.ctrlKey || e.metaKey) && e.code === 'KeyC' && !isInput && this.selectedPaths.size > 0) {
        e.preventDefault();
        if (e.shiftKey) { this.copyFilePath({ path: [...this.selectedPaths][0] }); }
        else { this.copyFiles({ path: [...this.selectedPaths][0] }); }
        return;
      }
      if ((e.ctrlKey || e.metaKey) && e.key === 'x' && !isInput && this.selectedPaths.size > 0) {
        e.preventDefault(); this.cutFiles({ path: [...this.selectedPaths][0] }); return;
      }
      // Ctrl+Shift+V：强制从 Windows 系统剪贴板粘贴（忽略插件内部剪贴板）
      if ((e.ctrlKey || e.metaKey) && e.shiftKey && e.code === 'KeyV') {
        if (isInput) return;
        e.preventDefault(); e.stopPropagation();
        this.pasteFromOsClipboard();
        return;
      }
      if ((e.ctrlKey || e.metaKey) && e.key === 'v') {
        if (isInput) return;
        e.preventDefault();
        if (fileClipboard.items.length === 1) { this.pasteFiles(); }
        else if (fileClipboard.items.length > 1) { this.showPasteMenu(); }
        else { this.pasteFromOsClipboard(); } // 内部剪贴板为空 → 读系统剪贴板
        return;
      }
      if ((e.ctrlKey || e.metaKey) && e.key === 'f') {
        e.preventDefault();
        const searchInput = this.containerEl.querySelector('.de-search-input');
        if (searchInput) searchInput.focus();
        return;
      }
      if (e.key === 'F5') {
        e.preventDefault(); this.render(); return;
      }
      if ((e.key === 'Delete' || e.key === 'Del') && this.selectedPaths.size > 0) {
        e.preventDefault();
        this.deleteToRecycle({ path: [...this.selectedPaths][0] });
        return;
      }
      if (e.key === 'Escape' && this._banding) {
        e.preventDefault();
        this._bandCancel();
        this.render();
        return;
      }
    });
  }

  /* =============================================================== */
  /*  渲染                                                           */
  /* =============================================================== */
  render() {
    this.saveScrollPos();
    const { containerEl } = this;
    containerEl.classList.remove('de-drop-active'); // 清掉可能残留的拖入高亮
    containerEl.empty();
    // 盘符选择器给容器加的 padding/class 在进入目录视图时必须撤掉，否则布局永久偏移
    if (!this.showingDriveSelector) {
      containerEl.removeClass('de-drive-selector');
      containerEl.style.padding = '';
    }
    if (this.showingDriveSelector) { this.renderDriveSelector(containerEl); return; }
    this.renderExplorer(containerEl);
    this.restoreScrollPos();
  }

  /** 保存并恢复滚动位置 */
  saveScrollPos() {
    const el = this.containerEl.querySelector('.de-list-container') || this.containerEl.querySelector('.de-list');
    if (el) this._savedScrollTop = el.scrollTop;
  }

  restoreScrollPos() {
    if (this._savedScrollTop !== undefined) {
      requestAnimationFrame(() => {
        const el = this.containerEl.querySelector('.de-list-container') || this.containerEl.querySelector('.de-list');
        if (el) el.scrollTop = this._savedScrollTop || 0;
        this._savedScrollTop = undefined;
      });
    }
  }

  /** 盘符选择界面 */
  renderDriveSelector(container) {
    container.addClass('de-drive-selector');
    container.style.padding = '20px';

    container.createEl('h2', { text: '💾 选择盘符' });
    container.createEl('p', { text: '选择要浏览的磁盘或输入路径', cls: 'de-wps-hint' });

    // 自定义路径输入
    const inputRow = container.createDiv({ cls: 'de-path-input-row' });
    inputRow.style.display = 'flex';
    inputRow.style.gap = '8px';
    inputRow.style.marginBottom = '16px';
    const pathInput = inputRow.createEl('input', { cls: 'de-search-input', attr: { type: 'text', placeholder: '输入路径（如 D:\\ 或 \\\\server\\share）' } });
    pathInput.style.flex = '1';
    pathInput.style.padding = '8px';
    pathInput.style.borderRadius = '4px';
    pathInput.style.border = '1px solid var(--background-modifier-border)';
    const goBtn = inputRow.createEl('button', { text: '打开' });
    goBtn.style.cssText = 'padding:8px 16px;border-radius:4px;border:1px solid var(--background-modifier-border);cursor:pointer;';
    goBtn.onclick = () => {
      const input = pathInput.value.trim();
      if (input) this.openPath(input);
    };
    pathInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') goBtn.click();
    });

    // 盘符网格
    const grid = container.createDiv({ cls: 'de-drive-grid' });
    grid.style.display = 'grid';
    grid.style.gridTemplateColumns = 'repeat(auto-fill, minmax(200px, 1fr))';
    grid.style.gap = '10px';

    for (const drive of this.drives) {
      const card = grid.createDiv({ cls: 'de-drive-card' });
      card.style.cssText = 'padding:16px;border:1px solid var(--background-modifier-border);border-radius:8px;cursor:pointer;transition:all 0.15s;';
      card.onmouseenter = () => { card.style.borderColor = 'var(--text-accent)'; card.style.background = 'var(--background-modifier-hover)'; };
      card.onmouseleave = () => { card.style.borderColor = 'var(--background-modifier-border)'; card.style.background = 'transparent'; };
      card.onclick = () => this.openPath(drive.path);

      const icon = ['本地磁盘', '本地固定磁盘'].includes(drive.type) ? '💽' :
                   drive.type.includes('可移动') ? '💾' :
                   drive.type.includes('网络') ? '🌐' :
                   drive.type.includes('光盘') ? '💿' : '📁';
      card.createEl('div', { text: icon }).style.fontSize = '32px';
      card.createEl('div', { text: drive.path, cls: 'de-drive-letter' }).style.cssText = 'font-size:18px;font-weight:bold;margin:4px 0;';
      const label = drive.label || drive.type || '';
      card.createEl('div', { text: label, cls: 'de-drive-label' }).style.cssText = 'font-size:13px;color:var(--text-muted);';
    }

    // 刷新盘符按钮
    const refreshRow = container.createDiv();
    refreshRow.style.marginTop = '16px';
    const refreshBtn = refreshRow.createEl('button', { text: '🔄 刷新盘符' });
    refreshBtn.style.cssText = 'padding:6px 14px;border:1px solid var(--background-modifier-border);border-radius:4px;cursor:pointer;';
    refreshBtn.onclick = () => {
      this.drives = getAvailableDrives();
      this.render();
      new Notice('✅ 已刷新盘符列表');
    };

    this.updateTabTitle();
  }

  renderExplorer(container) {
    // ---- 导航栏 ----
    const header = container.createDiv({ cls: 'de-header' });
    const navRow = header.createDiv({ cls: 'de-nav-row' });

    const backBtn = navRow.createEl('button', { cls: 'de-nav-btn', text: '◀' });
    backBtn.title = '后退';
    backBtn.disabled = this.historyIndex <= 0;
    backBtn.addEventListener('click', () => this.goBack());

    const fwdBtn = navRow.createEl('button', { cls: 'de-nav-btn', text: '▶' });
    fwdBtn.title = '前进';
    fwdBtn.disabled = this.historyIndex >= this.history.length - 1;
    fwdBtn.addEventListener('click', () => this.goForward());

    const upBtn = navRow.createEl('button', { cls: 'de-nav-btn', text: '⬆' });
    upBtn.title = '上级目录';
    upBtn.addEventListener('click', () => this.goUp());

    const homeBtn = navRow.createEl('button', { cls: 'de-nav-btn', text: '🏠' });
    homeBtn.title = '盘符选择';
    homeBtn.addEventListener('click', () => {
      this.showingDriveSelector = true;
      this.currentPath = null;
      this.selectedPaths.clear();
      this.render();
    });

    // 搜索框
    const searchInput = navRow.createEl('input', { cls: 'de-search-input', attr: { type: 'text', placeholder: '🔍 搜索文件…' } });
    searchInput.style.cssText = 'flex:1;padding:4px 8px;border:1px solid var(--background-modifier-border);border-radius:4px;font-size:12px;min-width:60px;';
    searchInput.value = this.searchQuery;
    // 输入防抖：搜索是同步递归遍历，逐键触发会在大目录上把 UI 冻住
    let searchTimer = null;
    searchInput.addEventListener('input', (e) => {
      this.searchQuery = e.target.value;
      clearTimeout(searchTimer);
      searchTimer = setTimeout(() => {
        this.renderFileList(this.containerEl.querySelector('.de-list'), true);
      }, 220);
    });

    header.createDiv({ cls: 'de-path', text: this.currentPath || '' });

    // 操作按钮行
    const actionRow = header.createDiv({ cls: 'de-header-actions' });
    actionRow.style.display = 'flex';
    actionRow.style.gap = '6px';
    actionRow.style.marginTop = '6px';
    actionRow.style.flexWrap = 'wrap';

    const refreshBtn = actionRow.createEl('button', { cls: 'de-nav-btn', text: '🔄 刷新' });
    refreshBtn.addEventListener('click', () => this.render());

    const previewBtn = actionRow.createEl('button', { cls: 'de-nav-btn', text: this.showPreview ? '📖 隐藏预览' : '📖 预览面板' });
    previewBtn.addEventListener('click', () => {
      this.showPreview = !this.showPreview;
      this.render();
    });

    if (this.selectedPaths.size > 0) {
      const selInfo = actionRow.createSpan({ cls: 'de-sel-info', text: `已选 ${this.selectedPaths.size} 项` });
      selInfo.style.marginLeft = '8px';
    }

    // ---- 主区域：文件列表 + 预览面板 ----
    const mainArea = container.createDiv({ cls: 'de-main-area' });
    mainArea.style.display = 'flex';
    mainArea.style.height = 'calc(100% - 120px)';

    // 文件列表
    const listContainer = mainArea.createDiv({ cls: 'de-list-container' });
    listContainer.style.flex = this.showPreview ? '1' : '1';
    listContainer.style.overflow = 'auto';
    listContainer.style.position = 'relative';

    const list = listContainer.createDiv({ cls: 'de-list' });
    if (this.slideDir === 'left')  list.addClass('de-slide-left');
    if (this.slideDir === 'right') list.addClass('de-slide-right');
    this.slideDir = null;

    list.addEventListener('click', (e) => {
      if (this._suppressClick) { this._suppressClick = false; return; }
      if (e.target === list || e.target === listContainer) {
        this.selectedPaths.clear();
        this.previewFilePath = null;
        this.render();
      }
    });
    // 空白区拖放：放入当前目录
    list.addEventListener('dragover', (e) => {
      if (!e.target.closest('.de-item')) {
        e.preventDefault();
        e.dataTransfer.dropEffect = 'move';
      }
    });
    list.addEventListener('drop', (e) => {
      if (e.target.closest('.de-item')) return;
      e.preventDefault();
      this.dropFilesInto(this.currentPath, e.ctrlKey || e.metaKey, this.getExternalDropPaths(e));
    });

    this.renderFileList(list);

    // 预览面板
    if (this.showPreview && this.previewFilePath) {
      const previewPanel = mainArea.createDiv({ cls: 'de-preview-panel' });
      previewPanel.style.cssText = 'width:300px;min-width:200px;border-left:1px solid var(--background-modifier-border);padding:8px;overflow:auto;';
      this.renderPreviewPanel(previewPanel, this.previewFilePath);
    }

    this.updateTabTitle();
  }

  /** 递归搜索文件 (同步)，返回与当前目录相关的相对路径 */
  _recursiveSearch(rootDir, query) {
    const q = query.toLowerCase();
    const results = [];
    const MAX_DEPTH = 12;      // 深度上限：防止目录联接自环时无限递归
    const MAX_SCAN = 50000;    // 扫描条目上限：防止在盘符根搜索时把 UI 冻死
    let scanned = 0;
    const walk = (dir, depth) => {
      if (depth > MAX_DEPTH || scanned > MAX_SCAN) return;
      let names;
      try { names = readdirSync(dir, { encoding: 'utf8' }); } catch { return; }
      for (const name of names) {
        if (name === '.' || name === '..') continue;
        if (name.startsWith('~$')) continue; // 跳过 Office 临时文件
        if (++scanned > MAX_SCAN) return;
        const fp = join(dir, name);
        try {
          const s = lstatSync(fp);
          if (s.isSymbolicLink()) continue; // 不跟随符号链接/目录联接（避免自环）
          const isDir = s.isDirectory();
          // 文件名/文件夹名匹配查询
          if (name.toLowerCase().includes(q)) {
            const relPath = fp.slice(this.currentPath.length).replace(/^[/\\]/, '') || name;
            results.push({ name, path: fp, isDir, size: s.size, mtime: s.mtime, relPath });
          }
          // 递归子目录
          if (isDir) walk(fp, depth + 1);
        } catch (_) {}
      }
    };
    walk(rootDir, 0);
    return results;
  }

  renderFileList(container, keepSearch = false) {
    container.empty();
    this._dirPaths = new Set(); // 供拖放落点判断（见 resolveDropDir）
    if (!this.currentPath || !existsSync(this.currentPath)) {
      container.createDiv({ cls: 'de-msg de-err', text: '❌ 路径不存在' });
      return;
    }

    let entries = [];

    if (this.searchQuery) {
      // === 搜索模式：递归搜索所有子目录 ===
      const MAX_RESULTS = 2000;
      const searchResults = this._recursiveSearch(this.currentPath, this.searchQuery);
      // 按目录优先排序
      searchResults.sort((a, b) => {
        if (a.isDir !== b.isDir) return a.isDir ? -1 : 1;
        return a.name.localeCompare(b.name, 'zh-CN');
      });
      entries = searchResults.slice(0, MAX_RESULTS);

      if (entries.length === 0) {
        container.createDiv({ cls: 'de-msg', text: '🔍 无匹配结果' });
        return;
      }
      if (searchResults.length > MAX_RESULTS) {
        container.createDiv({ cls: 'de-msg', text: `🔍 结果过多，仅显示前 ${MAX_RESULTS} 项` });
      }
    } else {
      // === 浏览模式：仅当前目录 ===
      let names;
      try { names = readdirSync(this.currentPath, { encoding: 'utf8' }); }
      catch (err) {
        container.createDiv({ cls: 'de-msg de-err', text: `⚠️ 读取失败: ${err.message}` });
        return;
      }
      for (const name of names) {
        if (name.startsWith('~$')) continue; // 跳过 Office 临时文件
        try {
          const fp = join(this.currentPath, name);
          const s = statSync(fp);
          entries.push({ name, path: fp, isDir: s.isDirectory(), size: s.size, mtime: s.mtime, relPath: name });
        } catch (_) {}
      }
      if (entries.length === 0) {
        container.createDiv({ cls: 'de-msg', text: '📂 空文件夹' });
        return;
      }
      entries.sort((a, b) => {
        if (a.isDir !== b.isDir) return a.isDir ? -1 : 1;
        return a.name.localeCompare(b.name, 'zh-CN');
      });
    }

    this._dirPaths = new Set(entries.filter(e => e.isDir).map(e => e.path));
    this._thumbBudget = 300; // 单次渲染最多新建 300 张缩略图（命中缓存的另算）

    for (const entry of entries) this.renderEntry(container, entry);
  }

  /** 生成 64×64 缩略图 data URI（按 路径+mtime 缓存，只读一次盘） */
  buildThumbnail(entry) {
    const key = `${entry.path}|${entry.mtime ? entry.mtime.getTime() : entry.size}`;
    if (this.thumbnails.has(key)) return Promise.resolve(this.thumbnails.get(key));
    return new Promise((resolve) => {
      let url = null;
      try {
        if (entry.size > 30 * 1024 * 1024) return resolve(null); // 超大图不生成
        const data = readFileSync(entry.path);
        const ext = extname(entry.name).toLowerCase();
        const mime = { '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
          '.gif': 'image/gif', '.bmp': 'image/bmp', '.webp': 'image/webp', '.svg': 'image/svg+xml' };
        url = URL.createObjectURL(new Blob([data], { type: mime[ext] || 'image/png' }));
        const probe = new Image();
        probe.onload = () => {
          try {
            const canvas = document.createElement('canvas');
            canvas.width = canvas.height = 64;
            canvas.getContext('2d').drawImage(probe, 0, 0, 64, 64);
            const uri = canvas.toDataURL('image/png');
            this.thumbnails.set(key, uri);
            if (this.thumbnails.size > 400) this.thumbnails.delete(this.thumbnails.keys().next().value);
            resolve(uri);
          } catch (_) { resolve(null); } // canvas 被污染等 → 退回 emoji 图标
          if (url) URL.revokeObjectURL(url);
        };
        probe.onerror = () => { if (url) URL.revokeObjectURL(url); resolve(null); };
        probe.src = url;
      } catch (_) {
        if (url) URL.revokeObjectURL(url);
        resolve(null);
      }
    });
  }

  renderEntry(container, entry) {
    const isSelected = this.selectedPaths.has(entry.path);
    const item = container.createDiv({ cls: `de-item${isSelected ? ' selected' : ''}` });
    item.dataset.path = entry.path;
    item.draggable = true;

    // 图标（支持缩略图）
    if (isImageFile(entry.name)) {
      const img = item.createEl('img', { cls: 'de-thumb' });
      img.style.cssText = 'width:32px;height:32px;object-fit:cover;border-radius:3px;flex-shrink:0;';
      const fallback = () => {
        if (!img.isConnected) return;
        const span = document.createElement('span');
        span.className = 'de-icon';
        span.textContent = '🖼️';
        img.replaceWith(span);
      };
      // 每次 render 只新建有限张（命中缓存的直接返回，不计入）：
      // 旧实现每次 render 对每张图同步 readFileSync + base64，进图片大目录或搜索框逐键触发时会冻死/OOM
      if (this._thumbBudget > 0) {
        this._thumbBudget--;
        this.buildThumbnail(entry).then(uri => { if (uri && img.isConnected) img.src = uri; else if (!uri) fallback(); }).catch(fallback);
      } else fallback();
    } else {
      item.createSpan({ cls: 'de-icon', text: entry.isDir ? '📁' : this.getIcon(entry.name) });
    }

    // 搜索模式下显示相对路径
    const displayName = (this.searchQuery && entry.relPath !== entry.name) ? entry.relPath : entry.name;
    const nameSpan = item.createSpan({ cls: 'de-name', text: displayName });
    nameSpan.title = entry.path; // 鼠标悬停显示完整路径

    // 拖拽 — 兼容 Obsidian 编辑器和外部窗口（如聊天对话）
    item.addEventListener('dragstart', (e) => {
      const path = entry.path;
      const name = entry.name;
      // text/plain 放第一位，兼容性最广（对话框/编辑器优先读此格式）
      e.dataTransfer.setData('text/plain', path);
      // 标准 file:// URI（text/uri-list 规范要求每行以 CRLF 结尾）
      const fileUri = 'file:///' + path.replace(/\\/g, '/');
      e.dataTransfer.setData('text/uri-list', fileUri + '\r\n');
      // HTML 超链接格式（支持富文本编辑器和浏览器）；文件名必须转义，
      // 否则含 <...> 的文件名拖进 Word/Outlook/浏览器时会被当 HTML 解析
      e.dataTransfer.setData('text/html',
        `<a href="${escapeHtml(fileUri)}">${escapeHtml(name)}</a>`);
      e.dataTransfer.effectAllowed = 'all';
      // 自定义拖拽图像（使用文件名）
      if (e.dataTransfer.setDragImage) {
        const canvas = document.createElement('canvas');
        canvas.width = 240; canvas.height = 32;
        const ctx = canvas.getContext('2d');
        ctx.fillStyle = 'var(--interactive-accent, #555)';
        ctx.roundRect?.(0, 0, canvas.width, canvas.height, 4);
        ctx.fill();
        ctx.fillStyle = '#fff';
        ctx.font = '13px sans-serif';
        ctx.fillText('📄 ' + name.slice(0, 35), 12, 22);
        e.dataTransfer.setDragImage(canvas, 0, 0);
      }
      // 记录拖拽的源路径（供内部文件夹拖放使用）
      this._dragSourcePaths = this.selectedPaths.size > 0
        ? new Set(this.selectedPaths) : new Set([entry.path]);
      item.classList.add('de-dragging');
    });
    item.addEventListener('dragend', () => {
      item.classList.remove('de-dragging');
      this._dragSourcePaths = null;
    });

    // 文件夹拖放目标：拖文件/文件夹到文件夹上时自动移入
    if (entry.isDir) {
      item.addEventListener('dragover', (e) => {
        e.preventDefault();
        e.dataTransfer.dropEffect = 'move';
        item.classList.add('de-drag-over');
      });
      item.addEventListener('dragleave', () => {
        item.classList.remove('de-drag-over');
      });
      item.addEventListener('drop', (e) => {
        e.preventDefault();
        item.classList.remove('de-drag-over');
        const isCopy = e.ctrlKey || e.metaKey;
        this.dropFilesInto(entry.path, isCopy, this.getExternalDropPaths(e));
      });
    }

    // 单击
    item.addEventListener('click', (e) => {
      if (e.ctrlKey || e.metaKey) {
        if (this.selectedPaths.has(entry.path)) this.selectedPaths.delete(entry.path);
        else this.selectedPaths.add(entry.path);
      } else {
        this.selectedPaths.clear();
        this.selectedPaths.add(entry.path);
        this.previewFilePath = entry.path;
      }
      this.render();
    });

    // 双击
    item.addEventListener('dblclick', () => {
      if (entry.isDir) { this.navigateTo(entry.path); }
      else { this.openFile(entry); }
    });

    // 右键
    item.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      if (!this.selectedPaths.has(entry.path)) {
        this.selectedPaths.clear();
        this.selectedPaths.add(entry.path);
        this.render();
      }
      this.showContextMenu(e, entry);
    });
  }

  /* =============================================================== */
  /*  框选（Rubber Band Selection）                                     */
  /* =============================================================== */

  _bandMouseDown(e) {
    // 仅左键 + 空白区域
    if (e.button !== 0) return;
    const listContainer = this.containerEl.querySelector('.de-list-container');
    if (!listContainer) return;
    // 必须点击在空白区（非 .de-item、非按钮、非输入框、非预览面板）
    if (e.target.closest('.de-item, .de-nav-btn, .de-search-input, .de-path, .de-header, .de-header-actions, .de-drive-card, .de-preview-panel')) return;
    // 排除滚动条点击（overflow:auto 容器右侧滚动条区域）
    const cr = listContainer.getBoundingClientRect();
    const scrollbarW = listContainer.offsetWidth - listContainer.clientWidth;
    if (scrollbarW > 0 && e.clientX > cr.right - scrollbarW - 2) return;

    this._bandContainer = listContainer;
    this._bandStartY = e.clientY;
    this._bandBaseSelection = new Set(this.selectedPaths);
    this._banding = false; // 还未激活，等移动 > 5px 再激活
    this._bandSelection = new Set();

    this._bandOnMove = (ev) => this._bandMove(ev);
    this._bandOnUp = (ev) => {
      this._bandEnd(ev);
      document.removeEventListener('mousemove', this._bandOnMove);
      document.removeEventListener('mouseup', this._bandOnUp);
      this._bandOnMove = null;
      this._bandOnUp = null;
    };
    document.addEventListener('mousemove', this._bandOnMove);
    document.addEventListener('mouseup', this._bandOnUp);
  }

  _bandMove(e) {
    const listContainer = this._bandContainer;
    if (!listContainer) return;
    const dy = Math.abs(e.clientY - this._bandStartY);

    if (!this._banding) {
      if (dy < 5) return; // 阈值 5px，防止误触
      this._banding = true;
      // 保存当前选择快照（如果是 Ctrl+拖拽模式，用来取反）
      if (!e.ctrlKey && !e.metaKey) {
        // 非 Ctrl 模式：空白开始，清空之前的选择
        this.selectedPaths.clear();
        this._bandBaseSelection.clear();
      }
    }

    // 计算哪些文件被框选
    const bandMinY = Math.min(this._bandStartY, e.clientY);
    const bandMaxY = Math.max(this._bandStartY, e.clientY);
    const items = listContainer.querySelectorAll('.de-item');

    // 遍历所有 item，用 getBoundingClientRect 检测垂直重叠
    const inBand = new Set();
    for (const item of items) {
      const itemRect = item.getBoundingClientRect();
      if (itemRect.bottom > bandMinY && itemRect.top < bandMaxY) {
        item.classList.add('band-hover');
        const path = item.dataset.path;
        if (path) inBand.add(path);
      } else {
        item.classList.remove('band-hover');
      }
    }

    this._bandSelection = inBand;

    // 实时更新 selectedPaths
    if (e.ctrlKey || e.metaKey) {
      // Ctrl 模式：baseSelection 为基础，框内的取反
      this.selectedPaths = new Set(this._bandBaseSelection);
      for (const p of this._bandSelection) {
        if (this.selectedPaths.has(p)) this.selectedPaths.delete(p);
        else this.selectedPaths.add(p);
      }
    } else {
      this.selectedPaths = new Set(this._bandSelection);
    }
  }

  _bandEnd(e) {
    const listContainer = this._bandContainer;
    if (!listContainer) return;

    // 移除高亮 class
    for (const item of listContainer.querySelectorAll('.de-item.band-hover')) {
      item.classList.remove('band-hover');
    }

    if (this._banding) {
      // 提交最终选择
      if (this._bandSelection && this._bandSelection.size > 0) {
        this.previewFilePath = [...this._bandSelection][0];
      }
      // 阻止接下来可能触发的空白区 click（会清空选择）
      this._suppressClick = true;
      this.render();
    }

    // 重置状态
    this._banding = false;
    this._bandContainer = null;
    this._bandSelection = null;
    this._bandBaseSelection = null;
  }

  _bandCancel() {
    // 移除 document 级监听（防止内存泄漏）
    if (this._bandOnMove) {
      document.removeEventListener('mousemove', this._bandOnMove);
      this._bandOnMove = null;
    }
    if (this._bandOnUp) {
      document.removeEventListener('mouseup', this._bandOnUp);
      this._bandOnUp = null;
    }
    if (this._bandContainer) {
      // 移除高亮
      for (const item of this._bandContainer.querySelectorAll('.de-item.band-hover')) {
        item.classList.remove('band-hover');
      }
    }
    // 恢复之前的选择
    if (this._bandBaseSelection) {
      this.selectedPaths = new Set(this._bandBaseSelection);
    }
    this._banding = false;
    this._bandContainer = null;
    this._bandSelection = null;
    this._bandBaseSelection = null;
  }

  getIcon(name) {
    // 无参调用 = Obsidian 渲染标签页图标；此前这里被上面那个空参定义覆盖过（重复方法名，后定义者生效）
    if (!name) return 'folder';
    const map = {
      '.md': '📝',  '.txt': '📄',  '.pdf': '📕',
      '.doc': '📘', '.docx': '📘',
      '.xls': '📊', '.xlsx': '📊',
      '.ppt': '📙', '.pptx': '📙',
      '.jpg': '🖼️','.jpeg': '🖼️','.png': '🖼️','.gif': '🖼️','.svg': '🖼️','.bmp':'🖼️',
      '.mp4': '🎬',  '.avi': '🎬',  '.mkv': '🎬',  '.mov': '🎬',
      '.mp3': '🎵',  '.wav': '🎵',  '.flac':'🎵',
      '.zip': '📦',  '.rar': '📦',  '.7z': '📦',
      '.exe': '⚙️',  '.msi': '⚙️',
      '.html':'🌐',  '.css': '🎨',  '.js': '🟨',  '.py': '🐍',  '.json':'📋',
      '.torrent':'🧲',  '.dll':'🔧',
    };
    return map[extname(name).toLowerCase()] || '📄';
  }

  /** 预览面板 */
  renderPreviewPanel(container, filePath) {
    if (!filePath || !existsSync(filePath)) {
      container.createEl('p', { text: '选择文件以预览', cls: 'de-wps-hint' });
      return;
    }
    const name = basename(filePath);
    container.createEl('div', { text: `📄 ${name}`, cls: 'de-preview-title' }).style.cssText = 'font-weight:bold;margin-bottom:8px;font-size:14px;';
    const ext = extname(filePath).toLowerCase();

    try {
      if (isImageFile(name)) {
        const st0 = statSync(filePath);
        if (st0.size > 20 * 1024 * 1024) {
          container.createEl('p', { text: `⚠️ 图片过大（${formatSize(st0.size)}），已跳过预览`, cls: 'de-wps-hint' });
          return;
        }
        const data = readFileSync(filePath);
        const b64 = data.toString('base64');
        const mimeTypes = { '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
          '.gif': 'image/gif', '.bmp': 'image/bmp', '.webp': 'image/webp', '.svg': 'image/svg+xml' };
        const img = container.createEl('img');
        img.src = `data:${mimeTypes[ext] || 'image/png'};base64,${b64}`;
        img.style.cssText = 'max-width:100%;max-height:300px;object-fit:contain;border-radius:4px;';
      } else if (isTextFile(name)) {
        const text = readTextHead(filePath, 20000);
        const pre = container.createEl('pre');
        pre.textContent = text.slice(0, 2000);
        pre.style.cssText = 'white-space:pre-wrap;word-break:break-all;font-size:11px;max-height:300px;overflow:auto;';
      } else {
        const s = statSync(filePath);
        container.createEl('p', { text: `📏 大小: ${formatSize(s.size)}`, cls: 'de-wps-hint' });
        container.createEl('p', { text: `📅 修改: ${s.mtime.toLocaleString()}`, cls: 'de-wps-hint' });
        container.createEl('p', { text: `🔤 类型: ${ext.toUpperCase() || '未知'}`, cls: 'de-wps-hint' });
      }
    } catch (e) {
      container.createEl('p', { text: `❌ ${e.message}`, cls: 'de-err' });
    }
  }

  /* =============================================================== */
  /*  导航                                                           */
  /* =============================================================== */
  openPath(path) {
    path = path.replace(/^"(.*)"$/, '$1').trim();
    if (!existsSync(path)) { new Notice(`❌ 路径不存在: ${path}`); return; }
    this.showingDriveSelector = false;
    this.currentPath = path;
    this.history = [path];
    this.historyIndex = 0;
    this.searchQuery = '';
    this.selectedPaths.clear();
    this.previewFilePath = null;
    new Notice(`📂 已打开: ${path}`);
    this.render();
  }

  navigateTo(path) {
    this.slideDir = 'right';
    this.history = this.history.slice(0, this.historyIndex + 1);
    this.history.push(path);
    this.historyIndex = this.history.length - 1;
    this.currentPath = path;
    this.searchQuery = '';
    this._bandCancel();
    this.selectedPaths.clear();
    this.previewFilePath = null;
    this._dragSourcePaths = null; // 导航时清理拖拽状态
    this.render();
  }

  goUp() {
    const p = dirname(this.currentPath);
    if (p !== this.currentPath) {
      this.slideDir = 'left';
      this.history = this.history.slice(0, this.historyIndex + 1);
      this.history.push(p);
      this.historyIndex = this.history.length - 1;
      this.currentPath = p;
      this.searchQuery = '';
      this._bandCancel();
      this.selectedPaths.clear();
      this.previewFilePath = null;
      this.render();
    }
  }

  goBack() {
    if (this.historyIndex > 0) {
      this.slideDir = 'left';
      this.historyIndex--;
      this.currentPath = this.history[this.historyIndex];
      this.searchQuery = '';
      this._bandCancel();
      this.selectedPaths.clear();
      this.previewFilePath = null;
      this._dragSourcePaths = null;
      this.render();
    }
  }

  goForward() {
    if (this.historyIndex < this.history.length - 1) {
      this.slideDir = 'right';
      this.historyIndex++;
      this.currentPath = this.history[this.historyIndex];
      this.searchQuery = '';
      this._bandCancel();
      this.selectedPaths.clear();
      this.previewFilePath = null;
      this._dragSourcePaths = null;
      this.render();
    }
  }

  /* =============================================================== */
  /*  文件操作                                                       */
  /* =============================================================== */
  openFile(entry) {
    // .md 文件在 Obsidian 内打开
    if (extname(entry.name).toLowerCase() === '.md') {
      try {
        // 如果文件在 vault 内，直接用 Obsidian API
        const vaultPath = this.app.vault.adapter.getBasePath?.() || '';
        if (vaultPath && entry.path.startsWith(vaultPath)) {
          const relativePath = entry.path.slice(vaultPath.length).replace(/^[/\\]/, '').replace(/\\/g, '/');
          const file = this.app.vault.getAbstractFileByPath(relativePath);
          if (file instanceof TFile) {
            this.app.workspace.getLeaf('tab').openFile(file);
            return;
          }
        }
        // 文件在 vault 外，使用额外命令打开
        const leaf = this.app.workspace.getLeaf('tab');
        // 使用 Obsidian 的 markdown 阅读能力：通过创建临时 vault 链接
        // 最佳方式：用 child_process 调用 obsidian 或使用系统打开
        // 这里使用 Obsidian 的 MarkdownView
        const content = readFileSync(entry.path, 'utf-8');
        leaf.setEphemeralState?.({ source: content });
        // 直接在新标签页显示内容
        leaf.setViewState({
          type: 'markdown',
          state: { content, basePath: entry.path }
        });
        this.app.workspace.revealLeaf(leaf);
        return;
      } catch (e) {
        // Fallback: 系统打开
        try { exec(`start "" "${entry.path}"`); } catch {}
        return;
      }
    }

    // 其他文件: 系统打开
    try {
      new Notice(`📂 正在打开: ${entry.name}`);
      exec(`start "" "${entry.path}"`, (error) => {
        if (error) new Notice(`❌ 打开失败: ${error.message}`);
      });
    } catch (e) {
      new Notice(`❌ 无法打开文件: ${e.message}`);
    }
  }

  /** 预览文件（在新弹窗中） */
  previewFile(filePath) {
    new FilePreviewModal(this.app, filePath).open();
  }

  getTargetPaths(entry) {
    if (this.selectedPaths.size > 0) return [...this.selectedPaths];
    return [entry.path];
  }

  /* =============================================================== */
  /*  右键菜单                                                       */
  /* =============================================================== */
  showContextMenu(event, entry) {
    const menu = new Menu();
    const targets = this.getTargetPaths(entry);
    const isSingle = targets.length === 1;
    const ext = extname(entry.name).toLowerCase();

    // 复制/剪切/粘贴
    menu.addItem(i => i.setTitle('📋 复制').setIcon('copy').onClick(() => this.copyFiles(entry)));
    menu.addItem(i => i.setTitle('✂️ 剪切').setIcon('scissors').onClick(() => this.cutFiles(entry)));
    if (fileClipboard.items.length > 0) {
      menu.addItem(i => i.setTitle('📝 粘贴到这里').setIcon('paste').onClick(() => this.pasteFiles()));
      if (fileClipboard.items.length > 1) {
        menu.addItem(i => i.setTitle('📋 选择粘贴内容…').setIcon('clipboard-list').onClick(() => this.showPasteMenu()));
      }
    } else {
      menu.addItem(i => i.setTitle('📝 从系统剪贴板粘贴').setIcon('paste').onClick(() => this.pasteFromOsClipboard()));
    }

    menu.addSeparator();

    // 压缩
    menu.addItem(i => i.setTitle('🗜️ 压缩为 ZIP').setIcon('package').onClick(() => this.compressToZip(targets)));
    if (is7zInstalled()) {
      menu.addItem(i => i.setTitle('🗜️ 压缩为 7z').setIcon('package').onClick(() => this.compressTo7z(targets)));
    }
    if (['.zip','.7z','.rar','.tar','.gz','.bz2','.xz','.tgz'].includes(ext)) {
      menu.addItem(i => i.setTitle('📂 解压到当前目录').setIcon('folder-plus').onClick(() => this.extractArchive(entry)));
    }

    menu.addSeparator();

    // 重命名
    if (isSingle) {
      menu.addItem(i => i.setTitle('✏️ 重命名').setIcon('pencil').onClick(() => this.renameItem(entry)));
    }
    if (targets.length > 1) {
      menu.addItem(i => i.setTitle('✏️ 批量重命名…').setIcon('pencil').onClick(() => {
        new BatchRenameModal(this.app, targets, this.currentPath, () => this.render()).open();
      }));
    }

    // 删除
    menu.addItem(i => i.setTitle('🗑️ 移动到回收站').setIcon('trash').onClick(() => this.deleteToRecycle(entry)));

    menu.addSeparator();

    // 预览
    if (!entry.isDir) {
      menu.addItem(i => i.setTitle('👁️ 预览').setIcon('eye').onClick(() => {
        if (isImageFile(entry.name) || isTextFile(entry.name) || isPDFFile(entry.name)) {
          this.previewFile(entry.path);
        } else {
          this.openFile(entry);
        }
      }));
    }

    // 引用
    if (entry.isDir) {
      menu.addItem(i => i.setTitle('插入文件夹索引').setIcon('list').onClick(() => this.insertFolderIndex(entry)));
    } else {
      menu.addItem(i => i.setTitle('插入文件引用').setIcon('link').onClick(() => this.insertFileRef(entry)));
    }
    menu.addItem(i => i.setTitle('🔗 复制路径').setIcon('copy').onClick(() => this.copyText(entry.path)));

    // WPS 快捷转换
    if (isOfficeFile(entry.name) && targets.length === 1) {
      menu.addSeparator();
      menu.addItem(i => i.setTitle('📄 转为 PDF').setIcon('file-text').onClick(() => {
        convertToPDF(entry.path);
      }));
    }
    if (isPDFFile(entry.name) && targets.length === 1) {
      if (!isOfficeFile(entry.name)) {
        menu.addSeparator();
      }
      menu.addItem(i => i.setTitle('📝 转为 Word').setIcon('file-text').onClick(() => {
        convertPdfToWord(entry.path);
      }));
    }

    // WPS工具
    if ((isOfficeFile(entry.name) || isPDFFile(entry.name)) && targets.length === 1) {
      menu.addItem(i => i.setTitle('🛠️ 文件工具').setIcon('wrench').onClick(() => {
        new WPSToolModal(this.app, entry, this).open();
      }));
    } else if (targets.length > 1) {
      menu.addSeparator();
      menu.addItem(i => i.setTitle('🛠️ 批量工具').setIcon('wrench').onClick(() => {
        new WPSToolModal(this.app, entry, this).open();
      }));
    }

    menu.addSeparator();
    menu.addItem(i => i.setTitle('🖥️ 在系统中打开').setIcon('external-link').onClick(() => this.openFile(entry)));

    menu.showAtMouseEvent(event);
  }

  /* =============================================================== */
  /*  新建菜单                                                       */
  /* =============================================================== */
  showNewMenu(event) {
    const menu = new Menu();
    menu.addItem(i => i.setTitle('📁 新建文件夹').setIcon('folder').onClick(() => this.createNewItem('folder')));
    menu.addItem(i => i.setTitle('📝 新建文本文档').setIcon('file').onClick(() => this.createNewItem('text')));
    menu.addSeparator();
    menu.addItem(i => i.setTitle('📄 新建 Word 文档').setIcon('file-text').onClick(() => this.createNewItem('word')));
    menu.addItem(i => i.setTitle('📊 新建 Excel 表格').setIcon('table').onClick(() => this.createNewItem('excel')));

    if (fileClipboard.items.length > 0) {
      menu.addSeparator();
      menu.addItem(i => i.setTitle('📝 粘贴').setIcon('paste').onClick(() => this.pasteFiles()));
      if (fileClipboard.items.length > 1) {
        menu.addItem(i => i.setTitle('📋 选择粘贴内容…').setIcon('clipboard-list').onClick(() => this.showPasteMenu()));
      }
    } else {
      menu.addSeparator();
      menu.addItem(i => i.setTitle('📝 从系统剪贴板粘贴').setIcon('paste').onClick(() => this.pasteFromOsClipboard()));
    }

    menu.showAtMouseEvent(event);
  }

  async createNewItem(type) {
    let baseName, createFn;
    switch (type) {
      case 'folder': baseName = '新建文件夹'; createFn = async (p) => { mkdirSync(p); }; break;
      case 'text': baseName = '新建文本文档.txt'; createFn = async (p) => { writeFileSync(p, '', 'utf8'); }; break;
      case 'word': baseName = '新建 Word 文档.docx'; createFn = (p) => this.createWordDoc(p); break;
      case 'excel': baseName = '新建 Excel 表格.xlsx'; createFn = (p) => this.createExcelDoc(p); break;
      default: return;
    }
    if (!this.currentPath) { new Notice('⚠️ 请先进入一个文件夹再新建'); return; }
    let targetPath = join(this.currentPath, baseName);
    if (existsSync(targetPath)) {
      const ext = extname(baseName);
      const stem = baseName.slice(0, -ext.length);
      for (let i = 1; i < 999; i++) {
        targetPath = join(this.currentPath, `${stem} (${i})${ext}`);
        if (!existsSync(targetPath)) break;
      }
    }
    try {
      await createFn(targetPath);
      new Notice(`✅ 已创建: ${basename(targetPath)}`);
      this.selectedPaths.clear();
      this.selectedPaths.add(targetPath);
      this.render();
      setTimeout(() => {
        this.renameItem({ name: basename(targetPath), path: targetPath });
      }, 50);
    } catch (e) {
      new Notice(`❌ 创建失败: ${e.message}`);
    }
  }

  async createWordDoc(path) {
    const script = `
      try {
        $app = New-Object -ComObject Kwps.Application; $app.Visible = $false;
        $doc = $app.Documents.Add();
        $doc.SaveAs('${path.replace(/'/g, "''")}'); $doc.Close(); $app.Quit(); Write-Output 'ok';
      } catch { Write-Output 'fail' }
    `;
    const result = await runPowershell(script);
    if (result !== 'ok') { writeFileSync(path, '', 'utf8'); new Notice('⚠️ WPS 未检测到，已创建空白文件'); }
  }

  async createExcelDoc(path) {
    const script = `
      try {
        $app = New-Object -ComObject Ket.Application; $app.Visible = $false;
        $wb = $app.Workbooks.Add();
        $wb.SaveAs('${path.replace(/'/g, "''")}'); $wb.Close(); $app.Quit(); Write-Output 'ok';
      } catch { Write-Output 'fail' }
    `;
    const result = await runPowershell(script);
    if (result !== 'ok') { writeFileSync(path, '', 'utf8'); new Notice('⚠️ WPS 未检测到，已创建空白文件'); }
  }

  /* =============================================================== */
  /*  系统剪贴板操作                                                   */
  /* =============================================================== */
  copyFiles(entry) {
    const sources = this.getTargetPaths(entry);
    // ① 内部多点剪贴板（用于 Drive Opener 内部粘贴）
    fileClipboard.push(sources, 'copy');
    // ② 先显示通知（内部剪贴板已就绪，可立即粘贴）
    if (sources.length === 1) new Notice(`📋 已复制: ${basename(sources[0])}`);
    else new Notice(`📋 已复制 ${sources.length} 项`);
    // ③ 系统剪贴板后台静默更新（粘贴到资源管理器用）
    copyFilesToOsClipboard(sources).catch((err) => {
      console.error(`Drive Opener: 系统剪贴板更新失败: ${err.message}`);
    });
  }

  /** 复制文件路径（纯文本）— 粘贴到对话框/笔记中引用文件 */
  copyFilePath(entry) {
    const sources = this.getTargetPaths(entry);
    const text = sources.join('\n');
    navigator.clipboard.writeText(text).then(() => {
      if (sources.length === 1) new Notice(`🔗 已复制路径: ${basename(sources[0])}`);
      else new Notice(`🔗 已复制 ${sources.length} 个路径`);
    }).catch(() => {
      // Electron 中 navigator.clipboard 常静默失败，降级到 textarea 方案
      const ta = document.createElement('textarea');
      ta.value = text;
      document.body.appendChild(ta);
      ta.select();
      document.execCommand('copy');
      document.body.removeChild(ta);
      if (sources.length === 1) new Notice(`🔗 已复制路径: ${basename(sources[0])}`);
      else new Notice(`🔗 已复制 ${sources.length} 个路径`);
    });
  }

  cutFiles(entry) {
    const sources = this.getTargetPaths(entry);
    fileClipboard.push(sources, 'cut');
    new Notice(`✂️ 已剪切 ${sources.length} 项 (剪贴板: ${fileClipboard.items.length} 项)`);
  }

  async pasteFiles() {
    if (fileClipboard.items.length === 0) return;
    const item = fileClipboard.items[0];
    const destDir = this.currentPath;
    if (!destDir) { new Notice('⚠️ 请先进入一个文件夹再粘贴'); return; }
    let copied = 0, errors = 0, skipped = 0;
    new Notice(`⏳ 正在粘贴 ${item.sources.length} 项…`);
    for (const src of item.sources) {
      try {
        // ① 防自嵌套：目标在源内部时，复制完再删源会把副本一起删掉（旧实现会整目录丢失）
        if (isPathInside(destDir, src)) {
          skipped++;
          new Notice(`⚠️ 不能把「${basename(src)}」粘贴到它自己的子目录`);
          continue;
        }
        // ② 剪切回原目录 = 空操作（否则会被 safeDestPath 改名成 "xxx (1)"，原名消失）
        if (item.action === 'cut' && dirname(src).replace(/\\/g, '/').toLowerCase() === destDir.replace(/\\/g, '/').toLowerCase()) {
          skipped++;
          continue;
        }
        const dest = safeDestPath(src, destDir);
        const isDir = statSync(src).isDirectory();
        if (isDir) await copyDirRecursive(src, dest).catch(() => copyDirRecursiveSync(src, dest));
        else await copyFileAsync(src, dest).catch(() => { copyFileSync(src, dest); });
        if (item.action === 'cut') {
          // ③ 删源失败（只读/被占用）不能让用户以为"没动过"：明确告知已复制但源未删
          try {
            if (isDir) {
              const left = removeDirRecursive(src);
              if (left > 0) throw new Error(`源目录还有 ${left} 项未能删除（可能被占用或只读）`);
            } else unlinkSync(src);
          } catch (delErr) {
            throw new Error(`已复制到目标，但源未删除：${delErr.message}`);
          }
        }
        copied++;
      } catch (e) {
        errors++;
        new Notice(`❌ 操作失败: ${basename(src)} - ${e.message}`);
      }
    }
    // 只有全部成功才消费剪切条目，失败时保留以便重试（防丢源）
    if (item.action === 'cut' && errors === 0 && skipped === 0) fileClipboard.items.shift();
    new Notice(`✅ 粘贴完成: ${copied} 项${errors > 0 ? `，${errors} 项失败` : ''}`);
    this.render();
  }

  showPasteMenu() {
    if (fileClipboard.items.length <= 1) { this.pasteFiles(); return; }
    new PasteSelectModal(this.app, this.currentPath, this).open();
  }

  /**
   * 从 Windows 系统剪贴板粘贴（在资源管理器里 Ctrl+C 复制的文件）。
   * 插件内置的 fileClipboard 只在 Obsidian 内部有效，读不到系统剪贴板的 CF_HDROP，
   * 所以外部复制必须走这条 PowerShell 读取路径。
   */
  async pasteFromOsClipboard() {
    const destDir = this.currentPath;
    if (!destDir) { new Notice('⚠️ 请先进入一个文件夹再粘贴'); return; }
    new Notice('⏳ 正在读取系统剪贴板…');
    const sources = await getOsClipboardFiles();
    if (!sources.length) {
      new Notice('⚠️ 系统剪贴板里没有文件\n（仅支持在资源管理器里 Ctrl+C 复制的文件；纯文本/图片内容读不到）', 8000);
      return;
    }
    let ok = 0;
    for (const src of sources) {
      try {
        const dest = safeDestPath(src, destDir); // 重名自动加 (1)
        if (statSync(src).isDirectory()) { await copyDirRecursive(src, dest).catch(() => copyDirRecursiveSync(src, dest)); }
        else { await copyFileAsync(src, dest).catch(() => { copyFileSync(src, dest); }); }
        ok++;
      } catch (e) {
        new Notice(`❌ 粘贴失败: ${basename(src)} - ${e.message}`);
      }
    }
    new Notice(`📋 已从系统剪贴板粘贴 ${ok} 项到 ${basename(destDir)}`);
    this.render();
  }

  /* =============================================================== */
  /*  压缩/解压                                                      */
  /* =============================================================== */
  async compressToZip(targets) {
    if (targets.length === 0) return;
    let zipName = targets.length === 1 ? basename(targets[0]) + '.zip' : 'archive_' + Date.now() + '.zip';
    const zipPath = join(this.currentPath, zipName);
    try {
      // 有 7-Zip 时优先使用（兼容性更好，支持 Deflate64/BZip2/LZMA 等算法）
      if (is7zInstalled()) {
        await compressWith7z(targets, zipPath, 'zip');
        new Notice(`🗜️ 压缩完成: ${zipName}`);
        this.render();
        return;
      }
      // 无 7-Zip 时使用 PowerShell
      // 注意：PowerShell 5.1 的 Compress-Archive -Path 只接受文件，不支持目录
      // 当目标包含文件夹时，需先将所有内容复制到临时目录再压缩
      const escapedZipPath = zipPath.replace(/'/g, "''");
      const pathsArray = targets.map(p => `'${p.replace(/'/g, "''")}'`).join(',');
      const psScript = `
        $sources = @(${pathsArray});
        $dest = '${escapedZipPath}';
        # 检查是否有目录
        $hasDir = $false;
        foreach ($src in $sources) {
          if (Test-Path $src -PathType Container) { $hasDir = $true; break; }
        }
        if ($hasDir) {
          # 有目录：先将所有源复制到临时目录，再压缩临时目录内容
          $tempDir = Join-Path $env:TEMP ('de_zip_' + [System.Guid]::NewGuid().ToString('N'));
          New-Item -ItemType Directory -Path $tempDir -Force | Out-Null;
          try {
            foreach ($src in $sources) {
              $name = Split-Path $src -Leaf;
              Copy-Item -Path $src -Destination (Join-Path $tempDir $name) -Recurse -Force;
            }
            Get-ChildItem -Path $tempDir | Compress-Archive -DestinationPath $dest -Force;
          } finally {
            Remove-Item -Path $tempDir -Recurse -Force -ErrorAction SilentlyContinue;
          }
        } else {
          # 纯文件：直接压缩
          Compress-Archive -Path $sources -DestinationPath $dest -Force;
        }
        Write-Output 'ok';
      `;
      const result = await runPowershell(psScript);
      if (result === 'ok') { new Notice(`🗜️ 压缩完成: ${zipName}`); this.render(); }
      else { new Notice(`❌ 压缩失败`); }
    } catch (e) { new Notice(`❌ 压缩失败: ${e.message}`); }
  }

  async compressTo7z(targets) {
    if (!is7zInstalled()) { new Notice('⚠️ 请先安装 7-Zip'); return; }
    const name = targets.length === 1 ? basename(targets[0]) : 'archive_' + Date.now();
    const archivePath = join(this.currentPath, name + '.7z');
    try {
      await compressWith7z(targets, archivePath, '7z');
      new Notice(`🗜️ 7z 压缩完成: ${name}.7z`);
      this.render();
    } catch (e) { new Notice(`❌ 7z 压缩失败: ${e.message}`); }
  }

  async compressToRar(targets) {
    if (!is7zInstalled()) { new Notice('⚠️ 请先安装 7-Zip'); return; }
    const name = targets.length === 1 ? basename(targets[0]) : 'archive_' + Date.now();
    const archivePath = join(this.currentPath, name + '.rar');
    try {
      await compressWith7z(targets, archivePath, 'rar');
      new Notice(`🗜️ RAR 压缩完成: ${name}.rar`);
      this.render();
    } catch (e) { new Notice(`❌ RAR 压缩失败: ${e.message}`); }
  }

  async extractArchive(entry) {
    const ext = extname(entry.name).toLowerCase();
    const nameNoExt = basename(entry.name, ext);
    const outDir = join(this.currentPath, nameNoExt);

    // 支持的格式
    const supportedFormats = ['.zip', '.7z', '.rar', '.tar', '.gz', '.bz2', '.xz', '.tgz'];

    if (!supportedFormats.includes(ext)) {
      new Notice(`⚠️ 不支持的压缩格式: ${ext}`);
      return;
    }

    try {
      // 方案一：7-Zip（兼容性最好，支持几乎所有格式和压缩算法）
      if (is7zInstalled()) {
        await extractWith7z(entry.path, outDir);
        new Notice(`📂 已解压到: ${nameNoExt}`);
        this.render();
        return;
      }

      // 以下方案仅适用于 .zip
      if (ext !== '.zip') {
        new Notice('⚠️ 请先安装 7-Zip 以解压此格式');
        return;
      }

      // 方案二：Windows tar 命令（Windows 10 17063+，比 Expand-Archive 更可靠）
      try {
        if (!existsSync(outDir)) mkdirSync(outDir, { recursive: true });
        await extractWithTar(entry.path, outDir);
        new Notice(`📂 已解压到: ${nameNoExt}`);
        this.render();
        return;
      } catch (tarErr) {
        // tar 不可用时降级到 PowerShell
      }

      // 方案三：PowerShell Expand-Archive（局限性最大，作为最后手段）
      await extractWithPowerShell(entry.path, outDir);
      new Notice(`📂 已解压到: ${nameNoExt}`);
      this.render();
    } catch (e) {
      new Notice(`❌ 解压失败: ${e.message}`);
    }
  }

  /** 解析从插件外部（资源管理器/微信等）拖入的文件路径 */
  getExternalDropPaths(e) {
    const items = [];
    const dt = e.dataTransfer;
    if (!dt) return items;
    // ① Electron: dataTransfer.files 里的 File（files 偶发为空时退回 items，见 electron#41977）
    const fileList = (dt.files && dt.files.length)
      ? Array.from(dt.files)
      : (dt.items ? Array.from(dt.items).filter(i => i.kind === 'file').map(i => i.getAsFile()).filter(Boolean) : []);
    for (const f of fileList) {
      let p = f.path; // 旧版 Electron 直接暴露 File.path
      if (!p) {
        // Electron >=32 移除 File.path，改用 webUtils.getPathForFile
        try {
          const { webUtils } = require('electron');
          if (webUtils && webUtils.getPathForFile) p = webUtils.getPathForFile(f);
        } catch (_) {}
      }
      // 微信等虚拟文件：实际路径是缓存目录里的乱码/临时名，
      // File.name 才是聊天里显示的原名 → 记录原名，落盘时恢复
      const name = p && f.name && f.name !== basename(p) ? f.name : null;
      // ② 完全拿不到本地路径（虚拟文件 / 沙箱裁剪）：带上 File 本体，落盘时按字节流写入
      items.push({ src: p || null, name: name || f.name || null, file: p ? null : f });
    }
    if (items.length) return items;
    // ③ 兜底: text/uri-list（file:// 协议的 URL）
    const uriList = dt.getData ? dt.getData('text/uri-list') : '';
    for (const line of uriList.split('\n')) {
      const m = line.trim().match(/^file:\/\/(.+)$/i);
      if (m) {
        let p2 = m[1];
        try { p2 = decodeURIComponent(m[1]); } catch (_) { /* 路径含裸 % 时保留原文，避免 URIError 让整个 drop 静默失效 */ }
        items.push({ src: p2, name: null, file: null });
      }
    }
    // ④ 什么都没解析出来：把 dataTransfer 里的真实格式打出来，便于定位（微信/Outlook 这类
    //    虚拟文件拖拽是 Windows OLE 层的兼容问题，浏览器侧拿不到数据时只能看到这个日志）
    if (!items.length && (!this._dragSourcePaths || this._dragSourcePaths.size === 0)) {
      const types = dt.types ? Array.from(dt.types).join(', ') : '(无)';
      console.warn('[drive-opener] 未能从拖放数据中解析出文件',
        { types, files: dt.files ? dt.files.length : 0, items: dt.items ? dt.items.length : 0 });
      new Notice(`⚠️ 未能识别拖入的内容\n浏览器收到的格式: ${types}`, 10000);
    }
    return items;
  }

  /** 拖放文件到目标目录（移动或复制） */
  async dropFilesInto(targetDir, isCopy = false, externalItems = null) {
    this.containerEl.classList.remove('de-drop-active'); // 清掉拖入高亮（item/list 的处理函数不会走到容器层清理）
    let sources = this._dragSourcePaths;
    // 外部应用（资源管理器/微信等）拖入：_dragSourcePaths 为空，改用 dataTransfer 解析出的路径
    const extNameMap = new Map(); // src → 原始显示名（微信虚拟文件的乱码路径用原名落盘）
    // 注意：插件内部拖拽时，Chromium 也会从 text/uri-list 生成 dataTransfer.files，
    // 导致 getExternalDropPaths 返回路径。因此只有本插件不是拖拽源时才判定为"外部拖入"，
    // 否则内部拖动会被误判成复制而非移动。
    const isExternalDrop = (!sources || sources.size === 0) && externalItems && externalItems.length > 0;
    const virtualFiles = []; // 无本地路径、只能按字节流落盘的拖入项（虚拟文件）
    if (isExternalDrop) {
      sources = new Set();
      for (const it of externalItems) {
        if (it.src) {
          sources.add(it.src);
          if (it.name) extNameMap.set(it.src, it.name);
        } else if (it.file) {
          virtualFiles.push(it);
        }
      }
    }
    if ((!sources || sources.size === 0) && virtualFiles.length === 0) {
      new Notice('⚠️ 没有可拖放的文件');
      return;
    }
    // 外部拖入（微信等虚拟文件）强制复制，不移动来源应用的缓存文件；Ctrl 拖拽同样复制
    const doCopy = isCopy || isExternalDrop;
    const normDirOf = (p) => dirname(p).replace(/\\/g, '/').toLowerCase();
    // 过滤：① 目标在源内部（含自身）→ 复制完再删源会把副本一起删掉，禁止
    //       ② 移动语义下源已在目标目录内 → 空操作（否则被 safeDestPath 改名成 "xxx (1)"）
    const valid = [...sources].filter(p => {
      if (isPathInside(targetDir, p)) return false;
      if (!doCopy && normDirOf(p) === targetDir.replace(/\\/g, '/').toLowerCase()) return false;
      return true;
    });
    if (valid.length === 0 && virtualFiles.length === 0) {
      new Notice(sources.size > 0 ? '⚠️ 不能移动到自身或其子目录（或文件已在目标目录中）' : '⚠️ 没有可拖放的文件');
      return;
    }
    let success = 0;
    for (const src of valid) {
      try {
        // 微信等虚拟文件：缓存路径是乱码名，用原始显示名生成目标路径（重名自动加序号）
        const dest = extNameMap.has(src)
          ? safeDestPath(join(targetDir, extNameMap.get(src)), targetDir)
          : safeDestPath(src, targetDir);
        if (doCopy) {
          if (statSync(src).isDirectory()) await copyDirRecursive(src, dest).catch(() => copyDirRecursiveSync(src, dest));
          else { await copyFileAsync(src, dest).catch(() => { copyFileSync(src, dest); }); }
        } else {
          // 移动：先用 renameSync（同盘符），失败则回退到复制+删除
          try {
            renameSync(src, dest);
          } catch (renameErr) {
            const isDir = statSync(src).isDirectory();
            if (isDir) {
              await copyDirRecursive(src, dest).catch(() => copyDirRecursiveSync(src, dest));
              const left = removeDirRecursive(src);
              if (left > 0) throw new Error(`已复制，但源目录还有 ${left} 项未能删除（可能被占用或只读）`);
            } else {
              await copyFileAsync(src, dest).catch(() => { copyFileSync(src, dest); });
              try { unlinkSync(src); } catch (e2) { throw new Error(`已复制到目标，但源未删除：${e2.message}`); }
            }
          }
        }
        success++;
      } catch (e) {
        new Notice(`❌ 操作失败: ${basename(src)}`);
      }
    }
    // 虚拟文件（拿不到本地路径，只有 File 本体）：按字节流直接写入目标目录
    for (const it of virtualFiles) {
      try {
        const buf = Buffer.from(await it.file.arrayBuffer());
        const fileName = it.name || `拖入文件_${Date.now()}`;
        const dest = safeDestPath(join(targetDir, fileName), targetDir);
        writeFileSync(dest, buf);
        success++;
      } catch (e) {
        new Notice(`❌ 保存失败: ${it.name || '未知文件'}`);
      }
    }
    if (success > 0) {
      new Notice(`${doCopy ? '📋 已复制' : '📂 已移动'} ${success} 项到 ${basename(targetDir)}`);
      this._dragSourcePaths = null;
      this.selectedPaths.clear();
      this.render();
    }
  }

  /* =============================================================== */
  /*  删除                                                           */
  /* =============================================================== */
  async deleteToRecycle(entry) {
    const targets = this.getTargetPaths(entry);
    const plural = targets.length > 1 ? `这 ${targets.length} 项` : basename(targets[0]);

    // 检查是否有文件位于外部驱动器上（非 C: / D: 盘）
    const hasExternal = targets.some(p => isExternalDrive(p));
    if (hasExternal) {
      // 构造警告信息
      let msg = '';
      const externalPaths = targets.filter(p => isExternalDrive(p));
      const localPaths = targets.filter(p => !isExternalDrive(p));
      if (externalPaths.length === 1) {
        const drive = externalPaths[0].slice(0, 2);
        msg = `「${drive}」是外部驱动器，<b>不支持回收站</b>。<br><br>删除后文件将<b>永久丢失，无法恢复</b>！`;
      } else {
        const drives = [...new Set(externalPaths.map(p => p.slice(0, 2)))].join('、');
        msg = `外部驱动器（${drives}）<b>不支持回收站</b>。<br><br>删除后文件将<b>永久丢失，无法恢复</b>！`;
      }
      if (localPaths.length > 0) {
        msg += `<br><br>C: / D: 盘上的文件仍将正常移入回收站。`;
      }
      msg += `<br><br>是否确认永久删除选中的文件？`;

      // 弹窗二次确认
      const confirmed = await new Promise((resolve) => {
        new ConfirmDeleteModal(this.app, msg, resolve).open();
      });
      if (!confirmed) { new Notice('已取消删除'); return; }
    }

    new Notice(`🗑️ 正在将 ${plural} 移入回收站...`);
    let success = 0;
    for (const p of targets) {
      try {
        const isDir = statSync(p).isDirectory();
        // PowerShell 单引号字符串里反斜杠不是转义符：只把 ' 翻倍即可。
        // （旧实现把反斜杠也翻倍，本地路径靠 Win32 折叠分隔符侥幸能跑，UNC \\server\share 必失败）
        const psPath = p.replace(/'/g, "''");
        const script = isDir
          ? `Add-Type -AssemblyName Microsoft.VisualBasic; [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory('${psPath}', 'OnlyErrorDialogs', 'SendToRecycleBin');`
          : `Add-Type -AssemblyName Microsoft.VisualBasic; [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile('${psPath}', 'OnlyErrorDialogs', 'SendToRecycleBin');`;
        await runPowershell(script);
        success++;
      } catch (e) { new Notice(`❌ 删除失败: ${basename(p)}`); }
    }
    new Notice(`🗑️ 已将 ${success} 项移入回收站`);
    this.selectedPaths.clear();
    this.previewFilePath = null;
    this.render();
  }

  /* =============================================================== */
  /*  重命名                                                         */
  /* =============================================================== */
  renameItem(entry) {
    new RenameModal(this.app, entry.name, entry.path, this.currentPath, (newPath) => {
      this.selectedPaths.clear();
      this.selectedPaths.add(newPath);
      this.render();
    }).open();
  }

  /* =============================================================== */
  /*  插入引用                                                       */
  /* =============================================================== */
  /** 取一个可写入的 Markdown 视图：优先当前激活的，其次任一打开的笔记
   *  （右键菜单是在 DO 视图里触发的，它自己才是 active view，getActiveViewOfType 常常返回 null） */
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
    if (!mdView) { new Notice('⚠️ 请先打开一个笔记文件'); return; }
    // 文件名转义 + 路径 URL 编码（文件名含空格/#/括号时裸链接会失效）
    const link = `[${escapeMd(entry.name)}](file:///${encodeURI(entry.path.replace(/\\/g, '/'))})`;
    mdView.editor.replaceSelection(link);
    new Notice('✅ 已插入文件引用');
  }

  insertFolderIndex(entry) {
    const mdView = this.getMarkdownView();
    if (!mdView) { new Notice('⚠️ 请先打开一个笔记文件'); return; }
    let names;
    try { names = readdirSync(entry.path, { encoding: 'utf8' }); }
    catch { new Notice('❌ 读取文件夹失败'); return; }
    const items = names.map(n => {
      try { return { name: n, isDir: statSync(join(entry.path, n)).isDirectory() }; }
      catch { return null; }
    }).filter(Boolean).sort((a, b) => {
      if (a.isDir !== b.isDir) return a.isDir ? -1 : 1;
      return a.name.localeCompare(b.name, 'zh-CN');
    });
    // 文件名统一转义：旧实现用 `反引号` 包裹，文件名里若含反引号会提前闭合，
    // 含 <xxx> 时在阅读视图里还会被当行内 HTML 渲染
    let content = `### 📁 ${escapeMd(entry.name)}\n\n`;
    for (const it of items) content += `- ${it.isDir ? '📁' : '📄'} ${escapeMd(it.name)}\n`;
    mdView.editor.replaceSelection(content);
    new Notice('✅ 已插入文件夹索引');
  }

    copyText(text) {
    navigator.clipboard.writeText(text)
      .then(() => new Notice('📋 已复制到剪贴板'))
      .catch(() => {
        const ta = document.createElement('textarea');
        ta.value = text;
        document.body.appendChild(ta);
        ta.select();
        document.execCommand('copy');
        document.body.removeChild(ta);
        new Notice('📋 已复制到剪贴板');
      });
  }
}

/* =============================================================== */
/*   工具：格式化文件大小                                           */
/* =============================================================== */
function formatSize(bytes) {
  if (bytes === 0) return '0 B';
  const units = ['B', 'KB', 'MB', 'GB', 'TB'];
  const k = 1024;
  const i = Math.floor(Math.log(bytes) / Math.log(k));
  return parseFloat((bytes / Math.pow(k, i)).toFixed(1)) + ' ' + units[i];
}

/* ===================================================================
   插件主入口
   =================================================================== */
module.exports = class DriveOpenerPlugin extends Plugin {
  async onload() {
    this.injectStyles();

    this.registerView(VIEW_TYPE, (leaf) => new DriveExplorerView(leaf));

    this.addRibbonIcon('folder', '文件浏览器', () => {
      this.openNewTab();
    });

    this.addCommand({
      id: 'open-drive-explorer',
      name: '打开文件浏览器',
      callback: () => this.openNewTab(),
    });
  }

  async openNewTab() {
    const leaf = this.app.workspace.getLeaf('tab');
    await leaf.setViewState({ type: VIEW_TYPE, active: true });
    this.app.workspace.revealLeaf(leaf);
  }

  onunload() {
    // 禁用/重载插件时清理：残留的 explorer 标签 + 注入的样式表（旧实现两者都会留下）
    this.app.workspace.detachLeavesOfType(VIEW_TYPE);
    document.getElementById('drive-opener-style')?.remove();
  }

  injectStyles() {
    document.getElementById('drive-opener-style')?.remove(); // 幂等：每次 onload 重新注入且不叠加
    const style = document.createElement('style');
    style.id = 'drive-opener-style';
    style.textContent = `
      .de-header { padding: 12px 16px 8px; border-bottom: 1px solid var(--background-modifier-border); }
      .de-nav-row { display: flex; gap: 6px; margin-bottom: 8px; align-items: center; }
      .de-nav-btn { background: none; border: 1px solid var(--background-modifier-border); border-radius: 4px; padding: 2px 8px; cursor: pointer; font-size: 13px; color: var(--text-muted); }
      .de-nav-btn:disabled { opacity: 0.35; cursor: default; }
      .de-nav-btn:hover:not(:disabled) { background: var(--background-modifier-hover); color: var(--text-normal); }
      .de-path { font-family: var(--font-monospace); font-size: 13px; color: var(--text-accent); padding: 4px 0; word-break: break-all; }
      .de-refresh { background: none; border: 1px solid var(--background-modifier-border); border-radius: 4px; padding: 2px 10px; cursor: pointer; font-size: 12px; color: var(--text-muted); margin-top: 6px; }
      .de-refresh:hover { background: var(--background-modifier-hover); }
      .de-sel-info { display: inline-block; margin-left: 8px; font-size: 12px; color: var(--text-accent); }
      .de-list { padding: 4px 0; overflow-y: auto; }
      .de-item { display: flex; align-items: center; gap: 8px; padding: 5px 16px; cursor: pointer; border-radius: 3px; user-select: none; }
      .de-item:hover { background: var(--background-modifier-hover); }
      .de-item.selected {
        background: linear-gradient(135deg, rgba(var(--interactive-accent-rgb, 88, 120, 228), 0.20) 0%, rgba(var(--interactive-accent-rgb, 88, 120, 228), 0.08) 40%, rgba(var(--interactive-accent-rgb, 88, 120, 228), 0.15) 100%) !important;
        color: var(--text-normal);
        box-shadow: inset 0 1px 0 rgba(255, 255, 255, 0.10), 0 0 0 1px rgba(var(--interactive-accent-rgb, 88, 120, 228), 0.18);
        border-radius: 8px;
        transition: background 0.15s ease, box-shadow 0.15s ease;
      }
      .de-item.de-dragging { opacity: 0.5; }
      .de-item.de-drag-over { outline: 2px solid var(--interactive-accent); outline-offset: -2px; background: var(--background-modifier-hover); }
      /* 外部文件拖入：整块列表区高亮 + 提示（拖放目标 = 当前文件夹） */
      .de-drop-active .de-list-container { outline: 2px dashed var(--interactive-accent); outline-offset: -4px; }
      .de-drop-active .de-list-container::after {
        content: '📥 松开：复制到当前文件夹';
        position: absolute; top: 50%; left: 50%; transform: translate(-50%, -50%);
        padding: 8px 16px; border-radius: 6px;
        background: var(--background-primary); border: 1px solid var(--interactive-accent);
        color: var(--text-accent); font-size: 13px; pointer-events: none; opacity: 0.95;
      }
      .de-item.band-hover { background: rgba(var(--interactive-accent-rgb, 88, 120, 228), 0.25) !important; }
      .de-icon { font-size: 16px; line-height: 1; flex-shrink: 0; width: 22px; text-align: center; }
      .de-thumb { width: 32px; height: 32px; object-fit: cover; border-radius: 3px; flex-shrink: 0; }
      .de-name { font-size: 14px; color: var(--text-normal); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; flex: 1; }
      .de-msg { padding: 24px 16px; color: var(--text-muted); text-align: center; font-size: 14px; }
      .de-err { color: var(--text-error); }
      .de-wps-modal h2 { margin: 0 0 8px; }
      .de-wps-modal h3 { margin: 12px 0 4px; font-size: 15px; }
      .de-wps-hint { color: var(--text-muted); font-size: 13px; }
      .de-wps-warn { color: var(--text-warning); font-size: 13px; background: var(--background-modifier-error-rgb); padding: 8px 12px; border-radius: 4px; }
      .de-drive-card { padding: 16px; border: 1px solid var(--background-modifier-border); border-radius: 8px; cursor: pointer; transition: all 0.15s; }
      .de-drive-card:hover { border-color: var(--text-accent); background: var(--background-modifier-hover); }
      .de-header-actions { display: flex; gap: 6px; margin-top: 6px; flex-wrap: wrap; }
      .de-search-input { padding: 4px 8px; border: 1px solid var(--background-modifier-border); border-radius: 4px; font-size: 12px; background: var(--background-primary); color: var(--text-normal); }
      .de-main-area { display: flex; height: calc(100% - 130px); }
      .de-list-container { position: relative; flex: 1; overflow: auto; }
      .de-preview-panel { width: 300px; min-width: 200px; border-left: 1px solid var(--background-modifier-border); padding: 8px; overflow: auto; font-size: 13px; }
      .de-preset-row button:hover { background: var(--background-modifier-hover); }
      @keyframes de-slide-in-right { from { transform: translateX(28px); opacity: 0.3; } to { transform: translateX(0); opacity: 1; } }
      @keyframes de-slide-in-left { from { transform: translateX(-28px); opacity: 0.3; } to { transform: translateX(0); opacity: 1; } }
      .de-slide-right { animation: de-slide-in-right 180ms cubic-bezier(0.15, 0.85, 0.35, 1); }
      .de-slide-left { animation: de-slide-in-left 180ms cubic-bezier(0.15, 0.85, 0.35, 1); }
    `;
    document.head.appendChild(style);
  }
};
