# Exam-Prep Workflow — 通用课程期末复习全自动工作流

[![Antigravity Skill](https://img.shields.io/badge/Antigravity-Skill-2563EB?style=flat-square)](https://antigravity.google)
[![Platform](https://img.shields.io/badge/Platform-Windows%2010%2F11-0D9488?style=flat-square)](#环境要求)
[![Dependencies](https://img.shields.io/badge/Dependencies-Zero%20Third--Party-10B981?style=flat-square)](#环境要求)
[![License: MIT](https://img.shields.io/badge/License-MIT-F59E0B?style=flat-square)](./LICENSE)

一个面向大学课程期末复习场景的 **Antigravity 自定义技能工作流（Skill）**。只需将任意课程的**教材（PDF）、上课课件（PPT/PPTX）及可选的历年期末试卷/题库（PDF）**放入文件夹，即可全自动完成资料盘点、本地免费中文 OCR、多模型分级并行分析、核心原图高清裁剪、三份结构化复习资料编纂与离线精排 A4 PDF 导出。

![Exam-Prep Workflow Architecture](./docs/workflow-architecture.png)

---

## 核心亮点

- **Carbon × Neon 分级协同架构**：由强推理主控（如 Carbon High）统筹全局规划、执行三轮跨源交叉比对（教材 ↔ PPT、试卷 ↔ PPT、预测卷蓝图裁决）并做质量终审；由高性价比并行子代理（Neon / `flash` 层）完成全本精读、超量自动上下拆卷与分篇执笔。
- **有试卷 / 无试卷双模式自动路由**：
  - **完整模式（教材 + PPT + 试卷/题库）**：输出 `00 统筹规划` + `01 PPT对照教材考纲精编` + `02 历年真题与题库考点梳理` + `03 超大容量终极预测卷（上卷纯刷题 / 下卷全详解）`。
  - **无试卷模式（仅教材 + PPT）**：自动跳过真题模块，直接依据 PPT 核心重点与课后思考题命制预测卷。
- **专设「图表高清采集子代理」**：不再依赖粗糙文字描述或 ASCII 简图，直接定位原书/原卷中的结构改错图、零件图、相图与工艺流程图，调用 `.NET` 本地脚本加安全白边高清裁剪并嵌入最终 PDF。
- **Windows 原生零依赖脚本（无需安装 Python / Pandoc）**：
  - `.pptx`（ZipFile XML 秒级解析）与老式 `.ppt`（PowerPoint COM）无损提取；
  - 大体积扫描版 PDF 基于 Windows 原生 WinRT 实现分页渲染 + 本地免费中文 OCR（`zh-Hans-CN`），彻底根治爆上下文与多模态额度消耗；
  - 100% 离线 Markdown $\to$ 精排 A4 PDF 导出（自动目录导航、LaTeX 公式渲染、高清原图居中防断页、跨页表格重复表头、无浏览器页脚水印）。

---

## 目录结构

```text
exam-prep-workflow/
├── SKILL.md                        # Antigravity 技能主控手册（5 阶段 SOP）
├── README.md                       # 项目说明文档
├── LICENSE                         # MIT 开源协议
├── docs/
│   └── workflow-architecture.png   # 工作流架构展示图
├── references/
│   └── subagent_prompts.md         # 6 类子代理标准化提示词模板（含图表裁剪专员）
└── scripts/
    ├── extract_ppts.ps1            # PPT/PPTX 批量提取 + PDF 体积与页数盘点
    ├── pdf_to_ocr.ps1              # WinRT PDF 分页渲染 + 本地免费中文 OCR
    ├── crop_figures.ps1            # 归一化坐标高清原图批量裁剪（含安全边距）
    └── md_to_pdf.ps1               # 离线 Markdown → 精排 A4 PDF 导出与公式自检
```

---

## 快速安装与使用

### 1. 安装到 Antigravity

将本仓库整个文件夹复制到以下任一目录（推荐两处同时放置）：
- **工作区技能目录**：`<你的工作区>\.agents\skills\exam-prep-workflow\`
- **全局技能目录**：`C:\Users\<用户名>\.gemini\config\skills\exam-prep-workflow\`

### 2. 一句话启动期末复习

建议将课程资料文件夹直接放入当前工作区内（全程沙盒运行、零权限弹窗），在 Antigravity 中选择 **Carbon (High)** 后直接发送：

> 「帮我用 `exam-prep-workflow` 整理 `e:\AntigravityWork\<课程文件夹>` 里的资料（第 X、Y 章不考），生成全套复习资料、超大容量预测卷并导出精排 PDF。」

*(如需精确将不同 Worker 分别钉死在 `Neon (High)` / `Neon (Medium)`，可在新对话开头使用 `/swarm` 配合本工作流。)*

---

## 环境要求

- **操作系统**：Windows 10 / 11（已内置简体中文语言包以支持 `zh-Hans-CN` WinRT OCR）
- **浏览器**：Microsoft Edge 或 Google Chrome（用于无头离线打印 A4 PDF）
- **可选组件**：Microsoft PowerPoint（仅当源文件夹包含老式 `.ppt` 二进制文件时需要；`.pptx` 无需安装 Office）
