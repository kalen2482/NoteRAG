<div align="center">

# NoteRAG

**让 OneNote 原生支持 Markdown，内置本地 RAG 知识库与自由模型 AI 对话的桌面增强套件**

[![Release](https://img.shields.io/badge/Version-v1.0.8%20%E5%BC%80%E6%BA%90%E7%89%88-7c3aed?style=flat-square)](https://github.com/kalen2482/NoteRAG-Releases/releases/latest)
[![License](https://img.shields.io/badge/License-MIT%20(No%20Anthropic)-2563eb?style=flat-square)](./LICENSE)
[![Platform](https://img.shields.io/badge/Platform-Windows%20x64%20%C2%B7%20OneNote%20Desktop-0284c7?style=flat-square)](https://github.com/kalen2482/NoteRAG-Releases/releases/latest)
[![Model Freedom](https://img.shields.io/badge/%E6%A8%A1%E5%9E%8B%E6%94%AF%E6%8C%81-%E4%B8%8D%E7%BB%91%E5%AE%9A%20%C2%B7%20%E6%9C%AC%E5%9C%B0%20%2F%20API%20%E8%87%AA%E7%94%B1%E9%85%8D%E7%BD%AE-16a34a?style=flat-square)](https://github.com/kalen2482/NoteRAG-Releases/releases/latest)

> 🎉 **NoteRAG 现已正式开源（MIT No Anthropic 协议）！全功能免费开放，无需注册账号、不绑定任何特定 AI 厂商或收费接口，笔记与向量索引全程留在本地！**

**[⬇️ 首次安装：下载全量安装包 `NoteRAG-Setup-1.0.8.exe`（约 178.9 MB）](https://github.com/kalen2482/NoteRAG-Releases/releases/download/v1.0.8/NoteRAG-Setup-1.0.8.exe)**

**[⚡ 已有旧版升级：下载轻量更新包 `NoteRAG-Update-1.0.8.exe`（约 6.4 MB）](https://github.com/kalen2482/NoteRAG-Releases/releases/download/v1.0.8/NoteRAG-Update-1.0.8.exe)** · [查看全部 Release 与校验文件](https://github.com/kalen2482/NoteRAG-Releases/releases/tag/v1.0.8)

</div>

> ⚠️ **使用提醒**：仅支持 **Office 桌面版 OneNote**（2016 / 2019 / 2021 / 2024 / Microsoft 365），不支持 Windows 商店版（UWP）OneNote；安装前建议先关闭正在运行的 OneNote。

---

## 为什么选择 NoteRAG？

用桌面版 OneNote 记技术笔记、沉淀资料库，最头疼的往往不是「写不下」，而是 **原生不支持 Markdown、历史笔记跨本检索困难、以及 AI 工具经常把你锁死在某一家收费模型上**：

| 痛点场景 | 传统 OneNote / 插件体验 | NoteRAG 体验 |
| :--- | :--- | :--- |
| **写 Markdown 排版** | 原生不支持 Markdown，代码没高亮、表格难对齐、待办要手点 | **完整原生支持**：敲回车实时转排版、`Ctrl+Shift+V` 整篇粘贴直出原生格式、`Ctrl+Shift+C` 反向导出 MD |
| **查找历史笔记（RAG）** | 只能关键词精确匹配，换个问法就搜不到关联资料 | **本地离线 RAG 知识库**：内置 `BGE-Base-zh-v1.5` 向量索引与混合检索，语义问答直达原文页 |
| **AI 对话与写作闭环** | 复制笔记去网页聊天，生成后再手动调格式粘回 OneNote | **右侧原生侧边栏联动**：支持「全部笔记 / 当前页」问答、总结本页、提取待办，回答 **一键原生写回光标处** |
| **模型锁定与费用顾虑** | 强绑定指定官方 API，不支持第三方中转或内网本地大模型 | **完全开放，绝不绑定**：任意 OpenAI 兼容 API（填 `Base URL + Key + 模型名`）或本机 **Ollama** 全离线随便切 |
| **数据隐私与多屏体验** | 上传笔记到第三方云端索引；切屏还要手动拖拽调整窗口 | **笔记正文不出本机**，凭据由 Windows **DPAPI** 加密存储；支持左右磁吸贴靠 OneNote 与多屏 DPI 适配 |

---

## 核心界面一览

### 1. 让 OneNote 原生支持 Markdown & 顶部四大功能组
打开桌面版 OneNote，顶部自动集成 **「NoteRAG」** 原生选项卡（AI 笔记助手 / Markdown 支持 / 快捷组件 / 整理与系统）：
- **回车即转 & 快捷键全覆盖**：支持 `#` 多级标题、`==高亮==`、`++下划线++`、`[[快捷键徽章]]`、上下标、**4 色 Notion 风格 Callout 提示框**、**原生待办复选框**、嵌套列表与分割线；
- 转换后全部是 **OneNote 原生组件**，随时可直接二次编辑，告别贴图或假样式。

![NoteRAG 原生 Markdown 与功能区展示](./docs/images/01-markdown-overview.png)

---

### 2. 紫底表头表格、语法高亮代码框 + AI 对话与页面总结
- **粘贴即美化（`Ctrl+Shift+V`）**：把网页、Git 文档或大模型生成的 Markdown 整篇粘入 OneNote，自动生成 **紫底表头结构化表格**、**多语言语法高亮代码框**（Python / SQL / JS / C# / Shell 等）与 **公式卡片**；
- **右侧 AI 对话随时辅助**：支持「总结本页」「提取待办」「润色排版」「关联旧笔记」，回答底部点击 **「📄 来源笔记 ↗」** 自动激活已有 OneNote 窗口并跳转到原文页，点 **「⬅ 插入到笔记」** 直接原生写回。

![NoteRAG 表格代码框与 AI 总结展示](./docs/images/02-table-code-ai-summary.png)

---

### 3. 本地优先 RAG 知识库：笔记数据与向量索引全留本机
按笔记本维度统计收录与索引状态，支持 **「一键增量同步」**（未修改页面自动跳过）与全量重建。内置 `BGE-Base-zh-v1.5` 离线中文向量模型与 `llama.cpp` 推理组件，不联网也能跑；若 `Program Files` 权限受限，数据目录自动兜底至 `%LOCALAPPDATA%\NoteRAG\engine-data\`。

<div align="center">
  <img src="./docs/images/03-knowledge-base.png" width="340" alt="本地向量知识库管理" />
</div>

---

### 4. 模型完全自由：自定义云端 API、本地大模型全支持，绝不绑定
你可以完全掌控使用的模型后端，**任何一方都不锁定**：
- **AI 对话模型**：
  - **任意云端 / 中转 API**：自由配置 `Base URL`、`API Key` 与模型 ID，全面兼容 OpenAI、DeepSeek、通义千问、智谱 GLM、Claude 兼容中转、OneAPI / NewAPI 等；
  - **本机大模型（Ollama）**：勾选「改用本机 Ollama」，零 API Key 费用，彻底离线运行 Llama、Qwen、DeepSeek-R1 等本地模型。
- **RAG 向量（Embedding）模型**：
  - 安装包预置 **`BGE-Base-zh-v1.5`**（约 105 MB，开箱即用）；
  - 可选 **`Qwen3-Embedding-0.6B`**（高精度中文/技术检索）或 **自定义远端 Embedding 接口**。
- **凭据加密与安全**：所有 Key 与口令仅通过 Windows **DPAPI** 加密保存在本机，永不上传；内置 GitHub Releases 在线更新与 **「🩺 一键诊断 → 📋 一键复制」** 脱敏排障工具。

<div align="center">
  <img src="./docs/images/04-settings.png" width="340" alt="自由配置云端 API、本地 Ollama 与向量模型" />
</div>

---

## 模型自定义与系统要求

### 开放式模型兼容矩阵

| 能力模块 | 支持方案 | 说明 |
| :--- | :--- | :--- |
| **AI 对话模型** | **自定义 OpenAI 兼容 API** | 任意 `Base URL` + `API Key` + 模型名（DeepSeek / OpenAI / 中转站 / 企业私有网关） |
| **AI 对话模型** | **本机 Ollama 大模型** | 勾选「改用本机 Ollama」，默认 `http://127.0.0.1:11434`，内网/断网可用 |
| **本地 RAG 向量** | **内置 `BGE-Base-zh-v1.5`** | 随安装包预置离线运行，笔记正文与向量均不出本机 |
| **高精度 RAG 向量** | **可选 `Qwen3-Embedding-0.6B`** | 适合长技术文档与复杂表格检索，按需自动下载模型权重并校验 SHA-256 |
| **云端 RAG 向量** | **自定义远端 Embedding 服务** | 可填写第三方 OpenAI 兼容 `/embeddings` 接口与自定义维度 |

### 运行环境要求

- **系统**：Windows 10（1809+）/ Windows 11，**64 位（x64）**
- **OneNote**：**Microsoft OneNote 桌面版**（Office 2016 / 2019 / 2021 / 2024 / Microsoft 365；不支持商店版 UWP）
- **运行时**：.NET Framework 4.6.2+（推荐 4.8 / 4.8.1）与 Microsoft Edge WebView2 Runtime
- **硬件**：支持 AVX2 的 x64 处理器（无 AVX2 时可切至云端 Embedding 或 Ollama），建议 8 GB 及以上内存

---

## 快速下载与安装

### 选哪个安装包？（首次安装必看）

| 使用场景 | 下载文件 | 大小 | 说明 | 直链下载 |
| :--- | :--- | :--- | :--- | :--- |
| **首次安装 / 干净重装（必选）** | `NoteRAG-Setup-1.0.8.exe` | 约 178.9 MB | 内置离线 `BGE-Base-zh-v1.5` 向量模型、`llama.cpp` 与本地检索引擎，开箱即用 | [直接下载](https://github.com/kalen2482/NoteRAG-Releases/releases/download/v1.0.8/NoteRAG-Setup-1.0.8.exe) |
| **已安装 `v1.0.0`–`v1.0.7` 手动升级** | `NoteRAG-Update-1.0.8.exe` | 约 6.4 MB | 仅更新主程序、OneNote 加载项与界面资源，保留本机已有模型与索引数据（`v1.0.3`–`v1.0.7` 亦可在应用内一键自动更新） | [直接下载](https://github.com/kalen2482/NoteRAG-Releases/releases/download/v1.0.8/NoteRAG-Update-1.0.8.exe) |
| **SHA-256 校验文件** | `SHA256SUMS.txt` | — | 可用 `Get-FileHash` 核对安装包完整性 | [查看/下载](https://github.com/kalen2482/NoteRAG-Releases/releases/download/v1.0.8/SHA256SUMS.txt) |

1. **首次使用**请务必下载完整安装包 [`NoteRAG-Setup-1.0.8.exe`](https://github.com/kalen2482/NoteRAG-Releases/releases/download/v1.0.8/NoteRAG-Setup-1.0.8.exe)；若已安装 `v1.0.3`–`v1.0.7` 可直接在「设置 → 检查更新」一键完成约 6.4 MB 轻量升级，已安装 `v1.0.0` ~ `v1.0.2` 的用户可直接下载并运行 [`NoteRAG-Update-1.0.8.exe`](https://github.com/kalen2482/NoteRAG-Releases/releases/download/v1.0.8/NoteRAG-Update-1.0.8.exe) 完成覆盖升级（亦可前往 [v1.0.8 Release 页面](https://github.com/kalen2482/NoteRAG-Releases/releases/tag/v1.0.8) 对照 `SHA256SUMS.txt` 校验）。
2. 安装前请先关闭桌面版 OneNote 与旧版 NoteRAG，运行安装程序并保持勾选 **「向 OneNote 注册 NoteRAG 加载项」**。
3. 打开右侧栏 **「设置」**：填入你习惯使用的模型接口或勾选本机 **Ollama**，点击 **「测试连接」→「💾 保存设置」**；并按个人习惯在「与 OneNote 联动启动」「关闭时的联动方式」中调整同步策略。
4. 切换到 **「知识库」→「🔄 一键增量同步」**，即可开始本地 RAG 检索问答与 Markdown 原生排版。

> 🔄 **轻量极速在线更新**：自 `v1.0.3` 起在线更新已支持自动优选 **约 6.4 MB 轻量升级包（`NoteRAG-Update-*.exe`）**；`v1.0.3+` 用户点击「检查更新」即自动走轻量增量更新，而 `v1.0.0` ~ `v1.0.2` 旧版客户端的「检查更新」仍按旧逻辑拉取全量安装包，建议先手动运行上方 6.4 MB 轻量更新包升级到 `v1.0.8`。后台发现新版本还会通过系统托盘气泡非打扰通知。  
> 🩺 **问题反馈**：如遇 OneNote 加载项或引擎启动异常，可点击 **「设置 → 🩺 一键诊断 → 📋 一键复制」** 将脱敏诊断报告粘贴反馈（[详细配置指引](./docs/NoteRAG-安装与首次配置指引-v1.0.0.md)）。

### 常用快捷键

- `Ctrl + Shift + V`：将剪贴板 Markdown 以原生标题 / 紫底表格 / 语法高亮代码框粘入 OneNote
- `Ctrl + Shift + M`：将选中的原始 Markdown 段落原地转为原生排版
- `Ctrl + Shift + C`：将当前 OneNote 页面反向复制导出为干净 Markdown

---

## 开发者构建、测试与打包

> [!NOTE]
> 主程序与 COM 加载项严格使用 Windows 内置 `.NET Framework 4.0.30319`（`csc.exe`）编译，代码需保持 **C# 5.0** 语法；`weknora\` 引擎二进制及模型权重等大体积资产未纳入 Git（见 `.gitignore`）。

```powershell
# 1. 编译 NoteRAG.exe 与 NoteRAG.Connect.dll（纯代码 No-PIA COM）
powershell -NoProfile -ExecutionPolicy Bypass -File .\noterag\build.ps1

# 2. 运行全部核心无界面回归测试（务必从仓库根目录执行，当前共 210 项）
powershell -NoProfile -ExecutionPolicy Bypass -File .\tools\qa\run_core_tests.ps1

# 3. 使用 Inno Setup 6 打包全量安装包（及 /DUpdateOnly=1 轻量更新包）并生成 SHA-256 校验文件
& "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe" .\installer\NoteRAG.iss
& "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe" /DUpdateOnly=1 .\installer\NoteRAG.iss
```

---

## 开源协议（License）

本项目采用 **[MIT License (No Anthropic)](./LICENSE)** 开源协议：

- 在遵守标准 MIT 协议的前提下，允许任何个人与组织自由使用、复制、修改、合并、发布、分发、再许可及商用；
- **排除条款（No Anthropic Clause）**：明确禁止 **Anthropic, PBC** 及其母公司、子公司、关联公司或代表其行事的任何实体使用、复制、修改、分发或以任何方式利用本项目源代码及文档（包括但不限于研究、商业产品及任何 AI/机器学习模型的训练、微调、评估或运行）；
- 安装包内集成的第三方开源组件（WeKnora、`llama.cpp`、`BGE-Base-zh-v1.5`、WebView2 SDK 等）各自遵循其原始许可证，详见 [NOTERAG-THIRD-PARTY-NOTICES.txt](./assets/dependencies/NOTERAG-THIRD-PARTY-NOTICES.txt) 及安装目录 `licenses\`。
