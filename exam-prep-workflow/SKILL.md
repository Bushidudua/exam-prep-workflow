---
name: exam-prep-workflow
description: >-
  End-to-end university course exam preparation workflow. Use this skill whenever
  the user provides a folder containing course textbooks (PDF), lecture slides
  (PPT/PPTX), and optional past exam papers or question banks (PDF), and asks to
  organize syllabus-aligned study notes, past-exam frequency summaries, a
  high-frequency prediction exam (compact high-density edition by default, or
  full-length on request), or export polished A4 PDFs.
---

# 通用课程期末复习全自动工作流（`exam-prep-workflow`）

本技能将「大型课程资料盘点 $\to$ 本地免费预处理 $\to$ Carbon High 全局把关 $\to$ Neon 并行深读与高清图表裁剪 $\to$ Carbon High 三轮交叉比对裁决 $\to$ Neon 分卷编纂 $\to$ 离线精排 A4 PDF 导出」沉淀为标准可执行流程。

---

## 一、 前置使用规范、篇幅预算与省额纪律

1. **防弹窗最佳实践**：建议将新课程资料文件夹直接放入当前工作区（如 `e:\AntigravityWork\<课程名>\`），全程可在沙盒内零弹窗跑完；若资料位于桌面等工作区外路径，仅在 Stage 0 首次读取源目录时按规范申请一次沙盒外执行，随后全部产物落盘至工作区与 `scratch/` 内沙盒处理。
2. **尊重用户指定的考纲边界**：若用户明确说明“某几章不考”或“重点以 PPT 为准”，严格遵照用户指示裁剪；不得擅自删减用户要求保留的章节。
3. **默认输出形态：精简高密度省额版（总页数目标 60–80 页，严禁注水）**：
   除非用户明确要求“完整超长版 / 不限题量版”，否则默认严格执行以下篇幅与题量硬预算：
   - **`00_统筹规划`（≤ 4 页）**：仅留资料映射表、章节权重、最新题型分值、避坑速览与冲刺日程，不写冗长过渡语。
   - **`01_核心考纲精编`（30–40 页）**：高密度条目 + 对比表，删去教材冷门展开与重复铺垫；完整保留 PPT 课后作业采分答案与高频原图。
   - **`02_历年真题梳理`（12–16 页）**：合并跨年重题，客观题采用“**精炼答案 + 一句话排雷**”，主观题只留采分点骨架，重点标注网传/直觉错题勘误。
   - **`03_高频精华预测卷`（15–20 页，总题量 70–85 题）**：按最新真题题型配比精选高命中率母题与变式，严禁默认出 100+ 题超长卷；保留**【上卷纯享刷题】+【下卷强制分页详答】**。
4. **子代理按需渐进拆分纪律（不设总数硬上限，但尽可能少开）**：
   - **机械工作不开子代理**：OCR、文件合并、路径/公式校验、PDF 导出等一律由本地脚本或主控直接完成。
   - **能 1 个干完绝不拆 2 个**：同一模块/文档优先由 1 个子代理独立完成；**不设子代理总数硬上限**，仅当单个文件或任务体量确实过大、1 个子代理干不过来（易超上下文或输出截断）时，再按需拆分成 2 个子代理（如超厚教材拆上下半卷、超长资料拆上下卷），依此类推，绝不为盲目并发而硬拆。
5. **模型分层、先确认后生成与断点续跑**：
   - **模型分层**：资料读取、摘要与初稿编写优先使用常规/轻量模型（`Model="flash"` / Neon），仅在真题勘误裁决、跨章重组与最终质量审校时深度思考（若用户显式启用 `/swarm`，可按需精细配模）。
   - **Stage 1 确认门禁**：完成 Stage 0–1（资料盘点 + `00` 统筹规划与页数/题量预算）后，**先暂停向用户汇报一次**，待用户确认考纲范围与预算无误后再启动 Stage 2–3 批量生成正文。
   - **断点续跑**：每完成 1 份 `.md` 或拆卷片段立即落盘保存；若中途因额度或超时中断，恢复时先扫描 `<OUTPUT_DIR>` 与 `<SCRATCH_DIR>` 已落盘文件，直接从断点续跑，严禁从头重做。
6. **双模式自动路由**：
   - **完整模式（有试卷/题库）**：完整执行 Stage 0 → 1 → 2 → 3A（教材↔PPT）→ 3B（试卷↔PPT）→ 3C（高频精华预测卷）→ 4（紧凑 PDF 导出），产出 `00`、`01`、`02`、`03` 四份 Markdown 及对应精排 PDF。
   - **无试卷模式（仅教材 + PPT）**：自动跳过试卷分析与 `02` 号文件，Stage 3C 依据 `01` 中的 PPT 重点、课堂例题与课后思考题命题，产出 `00`、`01`、`03` 三份资料及对应 PDF。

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

### Stage 1：全局勘察、统筹规划与用户确认门禁
1. 主控阅读：全部 PPT 提取清单、教材目录页、用户指定范围，以及（若有）最新一年期末真题。
2. 编写 `<OUTPUT_DIR>\00_统筹规划与复习策略建议.md`（控制在 **≤ 4 页**），必须明确给出：
   - 资料全景盘点表、跨章映射与模式判定（完整模式 / 无试卷模式）；
   - **三大必查项**：① 历年真题最新一年是否发生考纲/分值改革；② PPT 章节与教材目录是否存在缺页盲区（需由教材补齐）；③ PPT 末尾是否潜伏教师新增案例题/思考题；
   - 各份资料的页数/题量预算与后续按需拆代理方案。
3. **确认门禁**：生成 `00` 后先向用户简要汇报考纲范围、排除章节、页数/题量预算，确认无误后再继续 Stage 2–3（若用户首轮指令已要求“全程自动跑完无需停顿”，则直接推进）。

### Stage 2：按需深读（单代理干不过来再拆）+ 图表高清裁剪
参考 [subagent_prompts.md](./references/subagent_prompts.md) 中的标准模板，遵循**“能用 1 个代理就不拆 2 个，单代理吃不下再拆分”**原则启动分析层子代理（`Model="flash"`），全部报告落盘至 `<SCRATCH_DIR>\analysis_*.md`：
1. **教材分析员**：优先由 1 个子代理完成；仅当目标考纲页数过大（如 $> 120\text{ 页}$）单个子代理易超上下文时，再拆分为**上半卷 / 下半卷**两个子代理，精读 OCR 文本 + 仅对公式/表格页按需查看对应 PNG，同时输出**【必留原图页码清单】**。
2. **PPT 分析员**：优先由 1 个子代理完成；仅当 PPT 体量过大（如 $> 500\text{ 页 Slide}$）单个子代理吃不下时，再按模块拆分为 2 组分析，完整摘录所有课堂重点、对比表与末尾作业/思考题。
3. **历年真题 & 题库分析员**（有试卷模式）：优先由 1 个子代理完成；仅当真题 + 题库总页数过多（如 $> 60\text{ 页}$）时再拆分为 2 个子代理，重点转录题干、构建跨年高频矩阵、标注网传/印刷疑误与**【必留原图页码清单】**。
4. **图表高清采集子代理（Figure Extractor）**：
   - 待分析员汇总出【必留原图页码清单】后，开 **1 个图表采集子代理**读取指定页 PNG，标注归一化边界框 `[x1, y1, x2, y2]` 生成 `<SCRATCH_DIR>\figures_manifest.json`；
   - 运行 [crop_figures.ps1](./scripts/crop_figures.ps1)（自动加 `3%` 安全白边）批量裁剪出高清原图保存至 `<OUTPUT_DIR>\assets\`，供 Stage 3 直接以 `![图名](./assets/xxx.png)` 嵌入！
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<SKILL_DIR>\scripts\crop_figures.ps1" -ManifestPath "<SCRATCH_DIR>\figures_manifest.json" -OutDir "<OUTPUT_DIR>\assets" -Padding 0.03
   ```

### Stage 3：三轮核心裁决 + 高密度精简执笔
严格执行**「交叉比对定大纲 → 高密度精简落盘（每完成 1 份立即落盘防断点）」**，子代理同样遵循“能 1 个完成就只开 1 个，体量过大再拆 2 个”：
1. **第 1 轮（教材 ↔ PPT → 资料一，目标 30–40 页）**：
   - **主控裁决**：分辨必考核心、PPT 缺失需教材补齐处与可删冷门展开，形成精炼大纲。
   - **执笔落盘**：常规体量由 1 个子代理分段写入；仅当底层素材过大（如 $> 180\text{ KB}$）1 个代理写不完时再拆为**上半卷 + 下半卷** 2 个子代理，主控合卷输出 `<OUTPUT_DIR>\01_PPT对照教材核心考纲与必考知识精编.md`（嵌入 `./assets/` 高清原图，保留全部 PPT 课后作业采分答案）。
2. **第 2 轮（试卷/题库 ↔ PPT → 资料二，目标 12–16 页，无试卷模式自动跳过）**：
   - **主控裁决**：比对真题与 PPT，锁定重题家谱、改革题型与网传/直觉错题勘误。
   - **执笔落盘**：由 1 个子代理输出 `<OUTPUT_DIR>\02_历年期末真题与题库考点全景梳理.md`（客观题“答案 + 一句话排雷”、主观题采分骨架、去重原图全解与权威勘误）。
3. **第 3 轮（高频考点 → 资料三，目标 15–20 页 / 70–85 题）**：
   - **主控裁决**：按最新真题题型配比制定 **70–85 题高频精华命题蓝图**（仅当用户明确要求“不限题量超长卷”时才扩容）。
   - **执笔落盘**：默认由 **1 个命题子代理**直接输出 `<OUTPUT_DIR>\03_高频考点超大容量终极预测卷及详解.md`（【上卷：纯享无剧透刷题版】+【下卷：逐题标准答案与采分点速查】）；仅当题量扩容或单个代理输出易截断时，再拆为「客观题 + 主观题」2 个子代理并由主控合卷。

### Stage 4：紧凑精排 A4 PDF 批量导出与视觉抽检
1. 运行 [md_to_pdf.ps1](./scripts/md_to_pdf.ps1) 将 `<OUTPUT_DIR>` 下全部 `.md` 离线转换为紧凑 A4 精排 PDF（**默认启用紧凑手册样式**：A4 11mm 边距、8.8pt 正文、1.42 行距、双栏紧凑目录不强制分页、仅【下卷】强制分页、配图默认 `max-width: 68%; max-height: 68mm` 缩小至清晰可读；若用户明确要宽松大字版，可追加 `-Spacious` 参数）：
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<SKILL_DIR>\scripts\md_to_pdf.ps1" -InputDir "<OUTPUT_DIR>"
   ```
2. 检查脚本自动输出的**页数、体积与 LaTeX 残留质检报告**（要求 `leftover_latex = 0`，且总页数贴合 60–80 页目标），并用 `read_file` 抽查 **2–3 页**渲染图确认排版、公式与缩图清晰度无异常后正式交付！
