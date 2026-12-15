---
name: exam-prep-workflow
description: >-
  End-to-end university course exam preparation workflow. Use this skill whenever
  the user provides a folder containing course textbooks (PDF), lecture slides
  (PPT/PPTX), and optional past exam papers or question banks (PDF), and asks to
  organize syllabus-aligned study notes, past-exam frequency summaries, an
  unlimited-length high-frequency prediction exam, or export polished A4 PDFs.
---

# 通用课程期末复习全自动工作流（`exam-prep-workflow`）

本技能将「大型课程资料盘点 $\to$ 本地免费预处理 $\to$ Carbon High 全局把关 $\to$ Neon 并行深读与高清图表裁剪 $\to$ Carbon High 三轮交叉比对裁决 $\to$ Neon 分卷编纂 $\to$ 离线精排 A4 PDF 导出」沉淀为标准可执行流程。

---

## 一、 前置使用规范与模式说明

1. **防弹窗最佳实践**：建议将新课程资料文件夹直接放入当前工作区（如 `e:\AntigravityWork\<课程名>\`），全程可在沙盒内零弹窗跑完；若资料位于桌面等工作区外路径，仅在 Stage 0 首次读取源目录时按规范申请一次沙盒外执行，随后全部产物落盘至工作区与 `scratch/` 内沙盒处理。
2. **尊重用户指定的考纲边界**：若用户明确说明“某几章不考”或“重点以 PPT 为准”，严格遵照用户指示裁剪；不得擅自删减用户要求保留的章节。
3. **双模式自动路由**：
   - **完整模式（有试卷/题库）**：完整执行 Stage 0 $\to$ 1 $\to$ 2 $\to$ 3A（教材↔PPT）$\to$ 3B（试卷↔PPT）$\to$ 3C（超大容量预测卷）$\to$ 4（PDF 导出），产出 `00`、`01`、`02`、`03` 四份 Markdown 及对应精排 PDF。
   - **无试卷模式（仅教材 + PPT）**：自动跳过试卷分析与 `02` 号文件，Stage 3C 由主控依据 `01` 号资料中的 PPT 重点、课堂例题与教材课后思考题制定预测卷蓝图，产出 `00`、`01`、`03` 三份资料及对应 PDF。
4. **模型调度说明**：
   - **常规单控模式（默认推荐）**：主会话使用 **Carbon (High)** 担任统筹规划、三轮交叉比对裁决与质量总审；所有分析层、图表采集层、编写层子代理通过 `invoke_subagent(..., TypeName="self", Model="flash")` 统一调用 **Neon（`flash` 层）** 并通过精细提示词控制深度。
   - **精细配模模式（可选）**：若用户在新对话中显式启用 `/swarm`，可按需将分析 Worker 钉死到 `Gemini 4 Neon (High)`、将编写 Worker 钉死到 `Gemini 4 Neon (Medium)`。

---

## 二、 五阶段标准化执行 SOP

### Stage 0：资料盘点与本地免费预处理
1. **提取全部 PPT/PPTX 并盘点 PDF**：运行 [extract_ppts.ps1](./scripts/extract_ppts.ps1)：
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<SKILL_DIR>\scripts\extract_ppts.ps1" -SourceDir "<源资料目录>" -OutDir "<SCRATCH_DIR>\ppts"
   ```
   记录每个 PDF 的体积、页数与所有 PPT 的 Slide 数。
2. **扫描版大 PDF 分页渲染与本地中文 OCR（彻底防爆上下文）**：
   - 对单文件 **$> 15\text{ MB}$ 或 $> 120\text{ 页}$** 的扫描版教材/题库，严禁让单个子代理直接 `read_file` 整本 PDF！
   - 运行 [pdf_to_ocr.ps1](./scripts/pdf_to_ocr.ps1) 先渲染目录页（如 `-Ranges "1-14"`）确认章节页码偏移，再按目标考纲章节或全本执行分页渲染 + Windows 原生免费 `zh-Hans-CN` OCR：
     ```powershell
     powershell -ExecutionPolicy Bypass -File "<SKILL_DIR>\scripts\pdf_to_ocr.ps1" -PdfPath "<大PDF路径>" -ImgOutDir "<SCRATCH_DIR>\pdf_pages\<书名>" -OcrOutPath "<SCRATCH_DIR>\ocr_<书名>.md" -Ranges "all"
     ```
   - 对结构改错图多、公式密集的历年真题（单份通常 $< 15\text{ 页}$），既可直接 `read_file` 阅读，也可渲染为 PNG 供后续高清原图裁剪。

### Stage 1：Carbon High 全局勘察与统筹规划
1. 主控（Carbon High）阅读：全部 PPT 提取清单、教材目录页、用户指定范围，以及（若有）最新一年期末真题。
2. 编写 `<OUTPUT_DIR>\00_统筹规划与复习策略建议.md`，必须明确给出：
   - 资料全景盘点表与模式判定（完整模式 / 无试卷模式）；
   - **三大必查项**：① 历年真题最新一年是否发生考纲/分值改革；② PPT 章节与教材目录是否存在缺页盲区（需由教材补齐）；③ PPT 末尾是否潜伏教师新增案例题/思考题；
   - 自动拆卷策略与后续子代理分工清单。

### Stage 2：Neon 并行深读（超量自动拆上/下卷）+ 图表高清裁剪
参考 [subagent_prompts.md](./references/subagent_prompts.md) 中的标准模板，并行启动分析层子代理（`Model="flash"`），全部报告落盘至 `<SCRATCH_DIR>\analysis_*.md`：
1. **教材分析员**：单本教材目标页数 $> 60\text{ 页}$ 时，自动拆分为**上半卷 / 下半卷**两个并行子代理，精读 OCR 文本 + 仅对公式/表格页按需 `read_file` 对应 PNG，同时输出**【必留原图页码清单】**。
2. **PPT 分析员**：PPT 超过 6 份或总计超过 500 页 Slide 时，自动按课程模块拆分为**上、下两组**并行分析，完整摘录所有课堂重点、对比表与末尾案例思考题。
3. **历年真题 & 题库分析员**（有试卷模式）：真题逐套逐题转录并还原无答案卷标准解答、构建跨年高频矩阵；题库超过 40 页时自动拆为**上半卷 / 下半卷**并行分析，同时输出**【必留原图页码清单】**（特别是结构工艺性改错图、零件图、相图、工艺流程图）。
4. **图表高清采集子代理（Figure Extractor）**：
   - 待上述分析员汇总出【必留原图页码清单】后，专开 **1 个图表采集子代理**，只读取这些指定页的高清 `.png`，标注每张目标图的归一化边界框 `[x1, y1, x2, y2]`（范围 `0.0~1.0`），生成 `<SCRATCH_DIR>\figures_manifest.json`；
   - 运行 [crop_figures.ps1](./scripts/crop_figures.ps1)（自动加 `3%` 安全白边）批量裁剪出高清原图保存至 `<OUTPUT_DIR>\assets\`，供 Stage 3 编写层直接以 `![图名](./assets/xxx.png)` 嵌入！
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<SKILL_DIR>\scripts\crop_figures.ps1" -ManifestPath "<SCRATCH_DIR>\figures_manifest.json" -OutDir "<OUTPUT_DIR>\assets" -Padding 0.03
   ```

### Stage 3：Carbon High 三轮核心裁决 + Neon 三轮执笔编写
严格执行**「Carbon High 交叉比对定大纲 $\to$ Neon 分卷执笔落盘」**的三轮递进节奏：
1. **第 1 轮（教材 ↔ PPT $\to$ 资料一）**：
   - **Carbon High 裁决**：通读教材与 PPT 分析报告，精准分辨书上哪些内容在 PPT 中提到、哪些是 PPT 缺页/未展开但必考（须教材补齐）、哪些应彻底剔除，形成《资料一精准编写指令》。
   - **Neon 执笔**：输入素材 $> 180\text{ KB}$ 时自动拆为**上半卷 + 下半卷**并行编写，主控合卷并校对目录后输出 `<OUTPUT_DIR>\01_PPT对照教材核心考纲与必考知识精编.md`（正文内直接引用 `./assets/` 高清原图）。
2. **第 2 轮（试卷/题库 ↔ PPT $\to$ 资料二，无试卷模式自动跳过）**：
   - **Carbon High 裁决**：比对真题/题库报告与 PPT 报告，分辨真题中哪些直出 PPT 原话、哪些属跨年高频母题、哪些属改革新增/题库陷阱，形成《资料二精准编写指令》。
   - **Neon 执笔**：分段写入（`Overwrite` + `Append` 防截断）输出 `<OUTPUT_DIR>\02_历年期末真题与题库考点全景梳理.md`（含跨年星级榜、客观题防坑、“×号陷阱”大全、简答背诵库、大题原图全解与空白新卷答案还原）。
3. **第 3 轮（高频考点 + 前期资料 $\to$ 超大容量预测卷）**：
   - **Carbon High 裁决**：综合往年高频考点与前两份资料（无试卷模式则综合 PPT 高频重点与课后思考题），制定**不拘泥于期末卷格式、题量拉满、零重题**的命题蓝图。
   - **Neon 执笔**：自动拆为**「客观题编写专员（单选/判断/填空）」+「主观与综合大题编写专员（辨析/简答/原图改错/工艺路线或计算/前沿工程案例）」**并行编写，且各自严格区分**纯享试题文件**与**标准答案详解文件**；主控合卷为 `<OUTPUT_DIR>\03_高频考点超大容量终极预测卷及详解.md`（【上卷：纯享无剧透刷题版】+【下卷：逐题标准答案、采分点与排雷详解】）。

### Stage 4：离线精排 A4 PDF 批量导出与质量自检
1. 运行 [md_to_pdf.ps1](./scripts/md_to_pdf.ps1) 将 `<OUTPUT_DIR>` 下全部 `.md` 离线转换为 A4 精排 PDF（支持自动目录导航、高清原图居中防断页、LaTeX 公式渲染、表格跨页重复表头、【下卷】强制分页、去除浏览器 URL 页脚）：
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<SKILL_DIR>\scripts\md_to_pdf.ps1" -InputDir "<OUTPUT_DIR>"
   ```
2. 检查脚本自动输出的**页数、体积与 LaTeX 残留质检报告**（要求 `leftover LaTeX = 0`），并用 `read_file` 抽查 1~2 页 PDF 确认排版、图片与公式无异常后正式交付！
