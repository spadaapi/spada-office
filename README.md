# Spada Office

> AI 办公套件 — 文档问答 · 一句话生成可编辑 .pptx · Markdown / DOCX / HTML 转换 · 办公模板库

[![License: MIT](https://img.shields.io/badge/License-MIT-2f5bff.svg)](LICENSE)
[![Node](https://img.shields.io/badge/Node-%3E%3D18-3c873a.svg)](https://nodejs.org)
[![Dependencies](https://img.shields.io/badge/dependencies-0-blue.svg)](#快速开始)

![Spada Office 文档问答](screenshots/preview-office.png)

![Spada Office 一句话 PPT](screenshots/preview-office-ppt.png)

Spada Office 是一个完全开源的办公 AI 工作台：上传资料即可基于原文问答；输入一句主题生成大纲并**真正导出 .pptx**；Markdown 与 HTML / DOCX 互转；内置 8 类高频办公模板。零 npm 依赖、零构建，`node server.js` 即用；模型接口地址、密钥、模型名与参数全部可在界面内配置，可接任意 OpenAI / Anthropic 兼容服务。

## 融合了哪些项目的优点

| 来源 | 借鉴的优点 | 在 Spada Office 中的落地 |
| --- | --- | --- |
| DocsGPT（MIT） | 文档上传 + 检索增强问答 + 来源引用 | 本地分块索引、中英文混合词元检索 Top 3，回答带 `[1][2]` 来源标签 |
| 一句话生成 PPT 类工具 | 一句话到完整大纲 | 主题 / 页数 / 受众 / 风格四参数生成大纲，逐页可编辑，缩略图实时预览 |
| markitdown（MIT） | 文件格式转换 | Markdown ↔ HTML / DOCX / 纯文本互转，转换结果即点即得 |
| 办公模板站 | 高频模板降低起步成本 | 周报 / 会议纪要 / 立项书 / 述职报告 / 服务合同 / OKR / 复盘 / PRD 共 8 类，一键载入编辑 |
| 同类工具的不足 | 导出要付费、格式受限、强制登录 | 纯前端内置 ZIP 写入器自研 PPTX / DOCX 生成，无任何服务端依赖；文件名与内容完全属于用户 |

## 功能

- **文档问答**：左侧文档库支持粘贴或上传 `.txt / .md / .csv / .json`，自动分块索引；提问走检索增强，回答标注来源片段
- **一句话 PPT**：生成 6–10 页大纲 → 左侧逐页修改标题与要点 → 右侧 3 列缩略图实时预览 → 导出 **真正的 `.pptx`**（OOXML：slideMaster / slideLayout / theme / slides 完整包）或 Markdown 大纲
- **文档转换**：源文档实时预览，一键导出 HTML 文件、DOCX（OOXML wordprocessingml）或纯文本
- **办公模板**：8 类模板，点击「载入并编辑」自动进入转换页并填充内容
- **三种 PPT 视觉主题**：商务简约 / 科技发布 / 清新教学，缩略图与导出的 `.pptx` 同步变化
- **演示模式**：未配置模型时使用内置大纲、模板与本地检索回答，所有导出功能照常可用

## 快速开始

```bash
git clone https://github.com/spadaapi/spada-office.git
cd spada-office
node server.js          # 或 npm start
# 打开 http://127.0.0.1:8785
```

要求 Node.js ≥ 18，无任何 npm 依赖。支持 `?view=docqa|ppt|convert|templates` 直接定位页面。

## 接入外部模型接口

点击左下角 **模型设置** 或右上角 **接口与模型**：

| 配置项 | 说明 | 示例 |
| --- | --- | --- |
| 接口地址 Base URL | 模型服务根地址，可带 `/v1`；只填域名会自动补 `/v1` | `https://spadaapi.com/v1`、`https://api.openai.com/v1`、`https://api.anthropic.com` |
| 协议格式 | OpenAI 兼容（`/chat/completions`）或 Anthropic 兼容（`/messages`） | — |
| API Key | 你的密钥，只保存在本机浏览器 | `sk-…` |
| 模型名称 | 手填或「拉取模型列表」 | `gpt-4o-mini`、`claude-sonnet-4-5`、`deepseek-chat` |
| temperature | 0–2，办公场景建议 0.3–0.5 | `0.4` |
| top_p | 0.1–1 核采样 | `1.0` |
| 最大输出 tokens | 长大纲建议 ≥ 4096 | `4096` |
| 系统提示词 | 追加到每次调用 | `回答使用正式、简洁的书面语` |

也支持 `.env` 默认值（复制 `.env.example` 为 `.env`，密钥不入库）：

```ini
PORT=8785
DEFAULT_BASE_URL=https://spadaapi.com/v1
DEFAULT_API_KEY=
DEFAULT_MODEL=gpt-4o-mini
DEFAULT_API_STYLE=openai
```

## 导出格式说明

- **PPTX**：`ppt/presentation.xml` + `slideMasters` + `slideLayouts` + `theme` + 逐页 `slides/slideN.xml`，16:9（12192000 × 6858000 EMU），文字为可编辑文本框
- **DOCX**：`word/document.xml` + `word/styles.xml`（Normal / Heading1-3 / ListLine / CodeBlock），A4 版面
- 两类文件均由浏览器内 `buildZip()`（ZIP store + CRC32 + UTF-8 文件名）直接打包下载，不经过任何服务器

## 目录结构

```
spada-office/
├── server.js              # 零依赖静态服务 + /api/chat /api/models 代理
├── public/
│   ├── index.html
│   ├── style.css
│   ├── app.js             # 文档问答 / PPT / 转换 / 模板 + ZIP/PPTX/DOCX 生成器
│   └── assets/
├── screenshots/
└── package.json
```

## 开源协议

[MIT](LICENSE) © 2026 spadaapi。项目中的 spadaapi 标志仅用于标识项目来源。
