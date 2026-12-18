# Drive Opener

[English](README.md) | 简体中文

在 Obsidian 侧边栏里的文件管理器。

浏览所有磁盘和文件夹、打开与预览文件、压缩解压、批量重命名、处理 WPS Office 任务——全程不用离开 Obsidian。

![Drive Opener — 此电脑视图](screenshots/this-pc.png)

![Drive Opener — 文件列表与右键菜单](screenshots/file-list-context-menu.png)

## 功能

**📂 文件浏览**
- macOS 风格工具栏，带面包屑路径、侧边栏和状态栏
- 列表视图（名称 / 修改日期 / 大小 / 类型，可排序）和图标视图
- 图形化磁盘选择页，带可用空间进度条；支持手动输入路径与 UNC 路径
- 递归搜索、预览面板、快速查看
- 多选：Ctrl+单击、Shift 连选或鼠标框选
- 行内重命名（F2），完整键盘导航
- 固定文件夹；文件可在文件夹间拖拽移动，也可拖到 Obsidian 外部窗口
- 复制/移动大文件夹时右下角显示进度条（百分比、已处理大小、剩余时间），完成后明确提示成功或失败

**🗜️ 压缩与解压**
- 压缩文件/文件夹为 ZIP 或 7z
- 解压 ZIP / 7z / RAR / TAR / GZ / BZ2 / XZ 等格式
- 已安装 7-Zip 时优先使用（兼容性和压缩率更好），否则回退到 Windows 自带 tar / PowerShell

**🖨️ WPS Office 集成**（需安装 WPS Office；部分功能需 WPS 专业版）
- 一键将 Word / Excel / PPT 转为 PDF
- 多个 PDF 合并为一个
- 批量打印 Office 与 PDF 文件
- 按应用能力转换格式：DOCX ⇄ PDF / TXT，XLSX ⇄ PDF / CSV，PPTX ⇄ PDF

**✏️ 批量重命名**
- 查找替换（支持正则表达式）
- 预设规则：序号前缀、去除空格、转小写、日期前缀
- 执行前实时预览修改结果

**📋 多点剪贴板**
- 保留多次复制/剪切操作，可按需选择粘贴
- 写入真正的 `CF_HDROP` 文件到系统剪贴板——可直接粘贴到资源管理器、微信、Word 等
- 可粘贴在资源管理器中复制的文件（保留复制/剪切语义）

**📎 其他**
- 新建文件夹 / 文本文件 / Word / Excel
- 将文件链接或文件夹索引插入当前笔记
- 删除到回收站（对回收站不可靠的磁盘会给出警告）
- 批量重命名支持正则和预设规则

### 可选依赖

- **7-Zip** — 启用 7z 压缩和更广的解压格式支持（RAR、XZ 等）
- **WPS Office** — 启用文档转换、PDF 合并/拆分、批量打印

## 安装

### 手动安装

1. 从 [最新发布](https://github.com/yushen110/obsidian-drive-opener/releases) 下载 `main.js` 和 `manifest.json`。
2. 在库中创建文件夹 `.obsidian/plugins/drive-opener/`，把两个文件放进去。
3. 重载 Obsidian，在「设置 → 第三方插件」中启用 **Drive Opener**。

### 社区插件市场

在 Obsidian「设置 → 第三方插件 → 浏览」中搜索 **Drive Opener**，点击安装即可。

## 系统要求

- Obsidian ≥ 0.15.0
- 仅支持 Windows

## 许可证

MIT
