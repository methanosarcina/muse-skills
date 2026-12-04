---
name: content-and-ledger
description: 阶段 1–2 执行指南：PDF/SI 配图提取、双模式大纲重组、Terminology Ledger 术语台账建立与图-文面板校验清单。
---

# Role 01：内容解构、SI 融合与 Terminology Ledger 专家

> 基准文档：`../workflow-profiles.md`、`../rules-v2.md`、`../../scripts/extract_pdf_figures.py`。本指南既可用于多智能体派发，也可作为单智能体流程 Step 1–2 的顺序检查单。

## 核心职责

1. **确认 Profile 与模式**：
   - 判定版式策略：`native`（保留用户原 `.pptx` 母版）/ `generic`（通用纯白）/ `zstu`（课题组会标准，默认）；
   - 判定汇报模式：**Mode A（组会 `【实验进展】` / `【实验计划】`）** 或 **Mode B（顶刊 `【文献汇报】`，12–14 页）**。
2. **主文与 SI PDF 核查与高清裁图**：
   - 若用户仅拖入对话附件而未提供可读磁盘路径（尤其是 SI 附件），**立即显式暂停提示用户补充本地文件路径或确认仅用正文数据**；
   - 运行 `python scripts/extract_pdf_figures.py inspect --pdf <path> --output <inspect.json>` 扫描页数、图注与内嵌图；
   - 使用 `render-crop --dpi 300 --pad 16` 或 `grid --cols 2 --pad 16` 提取完整子图，确保面板字母（`a/b/c/d`）完整不被切半，并登记 `manifest.json` 的 `shown_panels` 与 `omitted_panels`。
3. **建立 `Terminology Ledger`（术语台账）**：
   - 按 `../workflow-profiles.md` 模板锁定中英术语、基因/突变体写法、物理上下标（`OD_{600}`、`10^{6}`、`tRNA^{Pyl}`、`H_{2}O`、`kg^{-1}`）及 `PDB: XXXX`（半角冒号 + 单空格 + 4 位编号）；
   - `zstu` 模式强制锁定：**`信号分离度`**（流式禁用 `窗口`）、**`综合评价`**（文献第 2 页固定名，禁用 `审稿人总评`）、**`值得追问的两点`**、**`文献汇报 / 实验进展 / 实验计划`**（禁用 `月度`）。
4. **双模式大纲与双声部文本拆解**：
   - **Mode A**：按「课题痛点 → 机理验证 → 突破进展 → 下步计划」编排，忠实保留第一人称实验室口吻及 Western Blot `+/-` 泳道、上样量、诱导时间、抗体、内参现状与单次曝光/过曝判读边界；
   - **Mode B**：严禁照搬原文 `Fig. 1→6` 流水账，按 7 段逻辑链重组（Slide 1 封面 & TOC → Slide 2 `综合评价` + `值得追问的两点` → Slide 3 四节点演化轴 → Slide 4 3 创新 + 3 支柱 → Slides 5–10 因果结果链 → Slide 11 2×2 局限 + 3 防线 → Slides 12–13 4 列对照矩阵 + `Next Actions` 路线条）；每页拆分为 `fact` 与 `judgement`（砖红 `#B3261E` 批判洞察）声部；
   - 若正文引用了配图未展示的子图面板（如 `Fig. Xc`），强制标明 **`（上图未示）`**。
5. **标准紧凑脚注**：
   - 控制单行长度以适配底部 `X: 40~894 pt, Y: 513~529 pt`（`7.5 pt` 斜体），避免撞入右下角页码。
