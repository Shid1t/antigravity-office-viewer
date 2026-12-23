<div align="center">
  <img src="assets/logo.svg" width="84" height="84" alt="Antigravity Office Viewer Logo" />
  <h1>Antigravity Office Viewer</h1>
  <p><strong>Antigravity Sidecar 右侧面板 Office 文档高保真预览、标注协作与读写插件</strong></p>
  <p>深色/浅色主题自适应 · Excel 原表真实样式还原 · 手动拖拽列宽行高 · 全格式缩放 · 标注直发对话</p>
  <p>
    <a href="https://github.com/Shid1t/antigravity-office-viewer"><img src="https://img.shields.io/badge/Version-v2.4.0-2563eb" height="20" alt="Version v2.4.0" /></a>
    <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-16a34a" height="20" alt="MIT License" /></a>
    <img src="https://img.shields.io/badge/Node.js-%3E%3D22-339933" height="20" alt="Node.js >= 22" />
    <img src="https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-475569" height="20" alt="Platform" />
    <a href="https://github.com/RaidenMeiDes/antigravity-office-viewer"><img src="https://img.shields.io/badge/Based%20on-RaidenMeiDes%2Fantigravity--office--viewer-64748b" height="20" alt="Upstream" /></a>
  </p>
  <p>
    <a href="#界面预览">界面预览</a> ·
    <a href="#增强特性对比">增强对比</a> ·
    <a href="#实战案例">实战案例</a> ·
    <a href="#内置示例文件">示例文件</a> ·
    <a href="#内置-mcp-工具">MCP 工具</a> ·
    <a href="#安装与卸载">安装与卸载</a> ·
    <a href="#架构与开发">架构与开发</a>
  </p>
</div>

> **纯本地运行**：基于 Antigravity 官方 MCP 与 Sidecar 协议工作，只读写你指定的本地文档，不修改客户端安装包，也不上传任何文件到外部服务器。  
> **开源来源**：本仓库基于 [RaidenMeiDes/antigravity-office-viewer](https://github.com/RaidenMeiDes/antigravity-office-viewer)（`v2.3.0`，MIT 协议）二次开发并持续增强，保留原作者版权声明。

---

## 界面预览

### 深色模式 + 标注直发对话 + 列宽拖拽

<p align="center">
  <img src="docs/screenshots/preview-annotate.png" alt="深色模式下 Excel 原样预览与标注直发对话" width="92%" /><br />
  <sub><strong>深色模式 & 标注协作</strong>：原生映射宿主主题变量，点击单元格即可弹出标注框，按 <code>Enter</code> 通过 <code>agentapi</code> 直接发送到当前对话，同时支持实时拖拽列宽（如 <code>列 G: 390px</code>）</sub>
</p>

### 三大格式高保真预览

<table>
  <tr>
    <td align="center" width="50%">
      <img src="docs/screenshots/preview-excel.png" alt="Excel 原表真实样式还原预览" width="100%" /><br />
      <sub><strong>Excel / XLSX 原样还原</strong>：合并标题、主题色/RGB 填充、绿/黄/红状态徽标、双底边框、删除线、自动换行与公式结果完整呈现</sub>
    </td>
    <td align="center" width="50%">
      <img src="docs/screenshots/preview-word.png" alt="Word 文档排版预览" width="100%" /><br />
      <sub><strong>Word / DOCX 排版预览</strong>：标题层级、列表、配色对比表清晰呈现，支持 <code>排版 / 原版 / 纯文</code> 一键切换</sub>
    </td>
  </tr>
  <tr>
    <td align="center" colspan="2">
      <img src="docs/screenshots/preview-pptx.png" alt="PowerPoint 幻灯片预览" width="76%" /><br />
      <sub><strong>PowerPoint / PPTX 预览</strong>：16:9 幻灯片画布、底部缩略图导航、讲稿备注与大纲模式自由切换</sub>
    </td>
  </tr>
</table>

---

## 增强特性对比

| 能力维度 | 原版 v2.3.0 | 本增强版 v2.4.0 |
| :--- | :--- | :--- |
| **Antigravity 深色模式** | 仅读取 `--color-background-primary` 等 MCP App 变量，深色模式下容易出现**白底白字** | 优先映射 Sidecar 原生 CSS Token（`--background` / `--foreground` / `--card` / `--border` 等），并修复 `--border` 自引用循环，深浅色全界面清晰可读 |
| **Excel 字体 / 颜色 / 边框** | 仅显示无样式纯文本表格 | 零新增依赖解析 `xl/styles.xml` 与 `xl/theme/theme1.xml`（兼容 WPS 主题色 + tint 与 Python `openpyxl` 导出的 `00xxxxxx` 颜色），完整还原字体、字号、加粗/斜体/下划线/删除线、背景填充、四周边框、对齐、自动换行、合并边框缝合与隐藏行列；顶栏 **`原样`** 按钮一键切换 |
| **Excel 手动调整列宽与行高** | 不支持 | 拖动列标右边缘 / 行号底边实时调整并显示像素值；双击列边缘自动适配内容宽度；双击行号底边恢复默认高度；双击左上角 `#` 一键重置；按 **`文件 + 工作表`** 自动保存在 `localStorage` |
| **全格式文档缩放** | 仅 Word / PDF 支持，且隐藏在 `⋯` 菜单中 | **Word / PDF / Excel / PPT** 全部支持顶栏 **`－ | 100% | ＋`**、`Cmd/Ctrl + + / - / 0` 与滚轮 / 触控板捏合（`40%–250%`），缩放时拖动列宽行高依然精准跟手 |
| **标注并直接发送到对话** | 不支持 | 顶栏 **`📌 标注`** 模式点击任意单元格/段落/幻灯片元素，或直接划词弹出 **`📌 标注修改`** 悬浮按钮；输入意见按 **`Enter`** 通过官方 `agentapi` 直接发送到当前对话（含剪贴板与批注自动回退） |
| **图标与聊天胶囊样式** | 聊天链接前缀带重复灰色 `📄` emoji | 重绘高对比度 `assets/logo.svg`；聊天链接改为清爽的 **`Word · 文件名`** / **`Excel · 文件名`** / **`PPT · 文件名`**；面板内全面采用分色 **W（蓝）/ X（绿）/ P（橙）** 矢量图标 |

---

## 实战案例

### 案例 1：审阅多配色 Excel 运营看板（原样还原 + 手动调宽）

直接打开内置案例 [`examples/01_运营看板_全样式展示.xlsx`](examples/01_运营看板_全样式展示.xlsx)：
1. 插件会自动识别并渲染合并标题栏、深蓝表头、绿/黄/红状态徽标、等宽编号、`SUM` 汇总双底线与自动换行备注。
2. 点击顶栏 **`原样`** 可随时在「真实样式画布」与「主题简洁网格」之间对比切换。
3. 如果某列文字显示略紧，直接**拖动列标 `G` 右边缘**拉宽，或**双击列边缘**自动适配列宽；下次重新打开仍会保留你的布局。

### 案例 2：精准标注文档位置，让 AI 直接按意见修改

在右侧面板审阅表格或报告时，无需再手动截图或描述「第几行第几列」：
1. 点击顶栏 **`📌 标注`**（或在任意文档中直接选中一段文字后点击 **`📌 标注修改`**）。
2. 在弹出的输入框里写下修改要求，按 **`Enter`**（`Shift+Enter` 换行，兼容中文输入法确认）。
3. 对话框会立刻收到结构化指令，AI 可以直接调用 `office_edit_xlsx` / `office_edit_docx` 精准修改：

```text
请按以下标注修改文档：
- 文件：/path/to/01_运营看板_全样式展示.xlsx
- 位置：工作表「季度KPI看板」单元格 F6
- 原内容：进行中
- 修改意见：这一项已经完成联调并通过验收，请帮我改成「已完成」并把底色换成绿色徽标，同时 E6 实得分值改为 80。
```

### 案例 3：Word 方案汇报与 PPT 演示审阅

- 打开 [`examples/02_项目方案汇报_排版示例.docx`](examples/02_项目方案汇报_排版示例.docx)：在 **`排版`** 模式下保留完整字号、颜色与表格样式；切到 **`纯文`** 可快速通读全文，配合 `Cmd/Ctrl + F` 循环检索定位关键词。
- 打开 [`examples/03_产品复盘_演示文稿.pptx`](examples/03_产品复盘_演示文稿.pptx)：使用键盘 `← / →` 翻页，点顶栏 **`备注`** 查看每页演讲者备注，点 **`＋`** 放大后支持四向滚动查看细节。

### 案例 4：让 AI 生成报告并给出左侧可直开链接

在 Antigravity 对话中可以直接说：

> 帮我整理一份 Q4 项目复盘 Word 报告（`.docx`）和一张 KPI 汇总表（`.xlsx`），生成后给我右侧面板可直接点击预览的链接。

AI 会自动调用 `office_write_docx` / `office_write_xlsx` 并在回复中返回清爽的专属链接，左键点击即可在右侧面板秒开：
- `Word · Q4项目复盘报告.docx`
- `Excel · Q4_KPI汇总表.xlsx`
- `PPT · Q4汇报演示.pptx`

---

## 内置示例文件

仓库 `examples/` 目录自带 3 个纯模拟演示文件（零真实业务数据），安装完成后可直接打开体验全部功能：

| 文件 | 格式 | 覆盖特性 |
| :--- | :---: | :--- |
| [`examples/01_运营看板_全样式展示.xlsx`](examples/01_运营看板_全样式展示.xlsx) | `.xlsx` | 双工作表、合并单元格、深蓝表头、状态徽标、千分位、`SUM` 公式、双底边框、删除线/下划线、自动换行、列宽行高拖拽与标注 |
| [`examples/02_项目方案汇报_排版示例.docx`](examples/02_项目方案汇报_排版示例.docx) | `.docx` | 标题层级、斜体副标题、项目符号、配色对比表、`排版/纯文` 切换、划词标注 |
| [`examples/03_产品复盘_演示文稿.pptx`](examples/03_产品复盘_演示文稿.pptx) | `.pptx` | 3 页 16:9 幻灯片、深色封面、四色特性卡片、演讲者备注、大纲模式与放大滚动 |

---

## 内置 MCP 工具

| 工具名称 | 功能说明 |
| :--- | :--- |
| `office_link` | 校验本地 Office 文件并设为当前预览目标，返回清爽的 `sidecar://` 左键直开链接 |
| `office_read` | 提取 `.docx`/`.doc`、`.xlsx`/`.xls`/`.csv`（支持 `rowStart`/`rowLimit` 分页）、`.pptx` 的结构化 Markdown 文本、表格与演讲者备注，并附带右侧预览链接 |
| `office_write_docx` | 将 Markdown 内容（标题、加粗/斜体、列表、表格）生成并保存为排版整洁的 `.docx` 文档 |
| `office_edit_docx` | 在现有 `.docx` 正文、表格、页眉页脚中执行精确文本替换并保留原有格式 |
| `office_write_xlsx` | 根据二维数组数据生成多工作表的 `.xlsx` 工作簿 |
| `office_edit_xlsx` | 在现有 `.xlsx` 工作簿中精准修改指定单元格（值或公式）或追加新行，完整保留原表样式、边框、列宽与未改动公式 |

---

## 安装与卸载

> **环境要求**：Node.js `>= 22`（或已安装并启动过一次 Antigravity，安装器会自动探测客户端自带的运行环境）。  
> **跨平台说明**：macOS / Linux / Windows 均可直接使用纯 JS 高保真渲染与全部新增功能（深色适配、Excel 原样样式、缩放、拖拽列宽行高、标注直发对话）；Windows 下额外支持通过本机 Microsoft Office COM 生成 Word / PPT 原版保真 PDF 及转换旧版 `.doc`。

### 方式一：发给 Agent 自动安装（推荐）

直接把下面这段话发给 Antigravity：

> 请帮我安装 Antigravity Office Viewer 增强版：https://github.com/Shid1t/antigravity-office-viewer 。先阅读 README.md 和 docs/INSTALL_AGENT.md，使用项目提供的统一安装器 `install.sh`（macOS/Linux）或 `install.ps1`（Windows），保留其他插件、账户设置和聊天记录，不要强制退出当前客户端。安装后核对 `.office-viewer-install.json` 版本并告诉我结果。

### 方式二：命令行安装

```bash
git clone https://github.com/Shid1t/antigravity-office-viewer.git
cd antigravity-office-viewer
```

```sh
# macOS / Linux
sh ./install.sh
```

```powershell
# Windows (PowerShell)
powershell -NoProfile -ExecutionPolicy Bypass -File .\install.ps1
```

安装完成后重启一次 Antigravity 即可加载新的 MCP 工具、右侧 `Office 预览` 面板与新版 `logo.svg`。

### 卸载

```sh
# macOS / Linux（追加 --keep-data 可保留缓存与最近记录）
sh ./uninstall.sh
```

```powershell
# Windows (PowerShell)
powershell -NoProfile -ExecutionPolicy Bypass -File .\uninstall.ps1
```

---

## 架构与开发

```mermaid
flowchart LR
    CHAT["Antigravity 对话区\nsidecar:// 链接 · 标注直收"]
    MCP["MCP Server\noffice_read / link / write / edit"]
    SIDECAR["Sidecar HTTP 服务\nOOXML 样式解析 · /api/send-comment · 短轮询热刷新"]
    UI["右侧 Web 预览面板\ndocx-preview · 原样 Excel · PPT · PDF.js"]
    AGENTAPI["Antigravity agentapi\n(标注直发当前对话)"]

    CHAT <--> MCP
    CHAT <--> UI
    MCP <--> SIDECAR
    UI <--> SIDECAR
    SIDECAR --> AGENTAPI
    AGENTAPI --> CHAT
```

<details>
<summary><strong>展开查看本地开发命令与目录结构</strong></summary>

```bash
npm install         # 安装依赖
npm run typecheck   # TypeScript 类型检查
npm run build       # 构建 MCP Server、Sidecar HTTP 服务与前端静态资源
npm test            # 运行端到端测试（无 Word 环境可加 SKIP_WORD_PDF_TEST=1）
```

```text
antigravity-office-viewer/
├── assets/logo.svg                  # 全新三色叠卡片插件图标
├── docs/
│   ├── INSTALL_AGENT.md             # Agent 自动安装指南
│   └── screenshots/                 # README 2x Retina 实拍界面截图
├── examples/                        # 3 个内置模拟演示文件 (.xlsx/.docx/.pptx)
├── install.sh / install.ps1         # 跨平台统一安装入口
├── uninstall.sh / uninstall.ps1     # 跨平台统一卸载入口
├── mcp_config.json                  # MCP Server 配置模板
├── plugin.json                      # Antigravity 插件清单 (v2.4.0)
├── rules/AGENTS.md                  # 引导 Agent 优先使用 office_* 与 sidecar:// 规则
├── sidecars/viewer/sidecar.json     # Sidecar 入口配置模板
└── src/
    ├── mcp-server.ts                # MCP Server（6 个 office_* 工具）
    ├── sidecar-server.ts            # Sidecar HTTP 服务 + agentapi 标注直发接口
    ├── win-helpers.ts               # 路径校验、状态持久化、sidecar:// 链接生成
    ├── parsers/
    │   ├── xlsx-styles.ts           # OOXML Excel 样式引擎（theme+tint/RGB/边框/列宽行高）
    │   ├── xlsx.ts                  # Excel/CSV 解析、分页筛选与局部无损编辑
    │   ├── docx.ts                  # Word 解析与编辑
    │   └── pptx.ts                  # PowerPoint 幻灯片与备注解析
    └── sidecar-ui/                  # 右侧面板前端（原样表格/拖拽调宽/缩放/标注弹窗/W-X-P 图标）
```

</details>

---

## 致谢与开源协议

- 原项目与核心架构：[RaidenMeiDes/antigravity-office-viewer](https://github.com/RaidenMeiDes/antigravity-office-viewer)
- 本增强版维护：[Shid1t/antigravity-office-viewer](https://github.com/Shid1t/antigravity-office-viewer)
- 开源协议：[MIT License](./LICENSE)（保留 `Copyright (c) 2026 RaidenMeiDes`，新增贡献 `Copyright (c) 2026 Shid1t`）
