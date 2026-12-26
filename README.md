# Gemini Deep Research Exporter (Interactive HTML & Word)

[中文说明](#中文说明) | [English](#english)

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Version](https://img.shields.io/badge/version-3.0.1-047857.svg)](CHANGELOG.md)
[![Install from GreasyFork](https://img.shields.io/badge/GreasyFork-Install-670000?logo=greasyfork)](https://greasyfork.org/zh-CN/scripts/612846-gemini-deep-research-exporter-interactive-html-word)
[![Install from GitHub](https://img.shields.io/badge/GitHub%20Raw-Install-00485B?logo=tampermonkey)](https://raw.githubusercontent.com/w328753671/gemini-deep-research-exporter/main/gemini-deep-research-exporter.user.js)

---

<a id="中文说明"></a>
## 中文说明

一款运行在 **Tampermonkey / Violentmonkey** 上的纯本地油猴脚本，解决 Google Gemini 新版图文混编 **Deep Research** 报告无法正常导出、原生「导出到文档」退化成原始 Markdown 乱码、内置交互看板与图片丢失的问题。

一键导出两种交付格式：
- **离线可交互单文件 `.html`**：完整保留 Gemini `SafeContentFrame` 沙箱内的交互图表/看板（Tab 筛选、复选框排序、动态图表）、离线内嵌图谱、自动生成可折叠目录侧边栏、阅读进度条、深/浅色主题（与看板联动）和图片灯箱放大，双击即可在浏览器离线阅读。
- **出版级排版 Word `.docx`**：原生 H1–H4 标题大纲（支持 Word 导航窗格）、跨页重复表头的斑马纹表格、高清图谱（自动将 WebP/SVG/Canvas 转为 Word 兼容 PNG）、看板数据表提取、页眉页脚页码与文末去重参考来源。

### 为什么需要它？

| 痛点 | Gemini 原生「导出到文档」 | 本插件 (`v3.0.1`) |
| --- | --- | --- |
| 正文排版 | 图文报告常退化为裸露 `**` / `###` 纯文本 | 语义白名单清洗，彻底去除 40,000+ 混淆 class 与样式噪音 |
| 交互图表 / 看板 | 全部丢失 | `document-start` 三重捕获 `SafeContentFrame` 源码，离线完整保留交互 |
| 懒加载 / 虚拟化图片 | 滚出视口即卸载导致丢图 | 导出前自动逐槽位预热并锚定缓存，滚离视口仍 100% 原位还原 |
| 非报告噪音 | 常混入思考进度条、`check_circle` 图标词、重复来源 | 自动剔除思考过程折叠区、图标连字、重复 H1 与重复来源网格 |
| 数据隐私 | 依赖云端转换 | **100% 本地浏览器执行，零服务器上传** |

### 安装方式

1. 确保浏览器已安装 [Tampermonkey](https://www.tampermonkey.net/)（或 Violentmonkey）。
2. 点击一键安装：
   - **GitHub 直装**：[点击安装 `gemini-deep-research-exporter.user.js`](https://raw.githubusercontent.com/w328753671/gemini-deep-research-exporter/main/gemini-deep-research-exporter.user.js)
   - **GreasyFork 社区镜像（推荐）**：[点击前往 GreasyFork 一键安装](https://greasyfork.org/zh-CN/scripts/612846-gemini-deep-research-exporter-interactive-html-word)
3. 打开任意 Google Gemini Deep Research 报告页并 **刷新一次页面（`Cmd+R` / `F5`）**（确保在 `document-start` 阶段捕获所有沙箱交互看板）。
4. 点击报告顶部「文档」按钮旁自动出现的 **`导出交互 HTML`** 或 **`导出 Word`**（也可从 Tampermonkey 菜单触发）。

### 隐私与安全声明

- **100% 客户端本地运行**：脚本不收集任何遥测数据，不向任何第三方服务器发送报告文本、图片或 Cookie。
- **零 `eval` / 零 Trusted Types 违规**：依赖开源库 [`docx@8.5.0`](https://www.npmjs.com/package/docx) 通过标准 `@require`（jsDelivr 白名单 CDN）在安装时本地缓存，全脚本零 `eval`、零 `new Function`、零 `innerHTML =` 赋值。

### 本地测试

```bash
curl -sL "https://cdn.jsdelivr.net/npm/docx@8.5.0/build/index.umd.js" -o /tmp/docx_umd_8_5_0.js
node test/test_export.mjs
```

---

<a id="english"></a>
## English

A **100% client-side** Tampermonkey / Violentmonkey userscript that exports rich **Google Gemini Deep Research** reports—including embedded `SafeContentFrame` interactive charts/dashboards, virtualized lazy-loaded images, multi-column tables, headings, and deduplicated citations—into either:

1. **Offline Interactive Single-File HTML (`.html`)**: Preserves live interactive chart widgets (tabs, checkboxes, sorting, resize convergence), inlines remote/CSS/JS images as Base64, removes Gemini StyleX bloat & non-report thought accordions (`check_circle`), strips 375 KB+ remote Google font bloat per widget, and adds a collapsible TOC sidebar, reading progress bar, image lightbox, and synchronized light/dark theme switching.
2. **Formatted Word Document (`.docx`)**: Native H1–H4 outline headings, repeating-header zebra tables, automatic WebP/SVG/Canvas-to-PNG conversion, cross-frame widget table & graphic extraction, headers/page numbers, and deduplicated clickable reference links.

### Installation

1. Install [Tampermonkey](https://www.tampermonkey.net/) or Violentmonkey.
2. Click to install via [GreasyFork](https://greasyfork.org/scripts/612846-gemini-deep-research-exporter-interactive-html-word) or directly from [GitHub Raw](https://raw.githubusercontent.com/w328753671/gemini-deep-research-exporter/main/gemini-deep-research-exporter.user.js).
3. Open a Gemini Deep Research report and **refresh the page once** so `document-start` hooks capture all embedded `SafeContentFrame` widgets.
4. Click **`导出交互 HTML`** or **`导出 Word`** next to Gemini's native Docs button (or trigger from the Tampermonkey extension menu).

### Privacy & Security

- Runs **100% locally** inside your browser—zero telemetry, zero external API uploads.
- Zero `eval`, zero `new Function`, zero `innerHTML`/`outerHTML` assignments (fully Trusted Types & GreasyFork compliant).
- Uses [`docx@8.5.0`](https://www.npmjs.com/package/docx) declared via standard `@require` from jsDelivr (cached locally on install).

### License

[MIT](LICENSE)
