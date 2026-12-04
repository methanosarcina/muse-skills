---
name: academic-ppt-studio
description: >-
  端到端学术汇报 PPT 构建、去 AI 味与零信任视觉 QA 便携工作流。支持三种版式策略（保留用户原模板 native、通用纯白科研模板 generic、ZSTU 组会标准模板 zstu），覆盖主文与 SI PDF 高清配图提取、Terminology Ledger 术语锁、双轨中文润色（slides-card 上屏脱水与 speaker-notes 口播讲稿）、960×540 pt OpenXML 渲染及 1920×1080 视觉闭环验收。
compatibility: Python 3.10+, python-pptx, Pillow, PyMuPDF
---

# Academic PPT Studio（端到端学术汇报构建与零信任 QA 工作流）

## Overview

`academic-ppt-studio` 整合了 **PDF/SI 高清裁图、术语台账锁定、科研中文双轨去 AI 味、OpenXML 精校渲染与多模式零信任 QA 验收**，适用于课题组会（`【实验进展】`/`【实验计划】`）与顶刊文献精读（`【文献汇报】`）及通用科研答辩报告。

所有路径均基于技能根目录（`SKILL_ROOT`）相对定位，无本地环境硬编码，可开箱运行于 Windows 桌面与 Linux 无头容器（Muse / Claude Code / Codex / Antigravity）。

---

## 三种版式策略 (`--profile`)

按用户是否提供既有模板及使用场景选择对应策略（详细差异与选择决策树见 [workflow-profiles.md](./references/workflow-profiles.md)）：

| Profile | 适用场景 | 核心约束 |
| :--- | :--- | :--- |
| **`native`** | 用户已提供课题组/院校/会议既有 `.pptx` 模板，要求保留原样式 | 保留原母版、配色、页眉页脚与装饰；重点核验连续页码、`0 \n`、物理上下标、`AR_err <= 1.0%`、DirectWrite 零溢出与 `--forbidden` |
| **`generic`** | 通用学术报告、毕业答辩、公开交流 | `960×540 pt` 纯白全宽画布、透明虚线骑缝卡、`0 Table`、`0 \n`、三声部字体与 `dw_slack >= 7.5 pt`；豁免 ZSTU 校徽与组内专属术语 |
| **`zstu`**（默认） | 浙江理工大学课题组会（Mode A 实验汇报 / Mode B 文献精读） | 全量 V2 严苛标准：左上 ZSTU 校徽精确裁剪、`信号分离度`（禁`窗口`）、`综合评价`（禁`审稿人总评`）、`值得追问的两点`、禁用`月度` |

---

## 6 步端到端工作流

1. **Step 1：PDF/SI 解析与高清配图提取**（详见 [01-content-and-ledger.md](./references/roles/01-content-and-ledger.md)）
   - 使用 `scripts/extract_pdf_figures.py inspect` 扫描主文与 SI PDF；用 `render-crop --dpi 300 --pad 16` 或 `grid --cols 2` 提取并拼接多子图，确保面板字母完整不裁断。
   - **附件未落盘提醒**：若用户仅在对话框拖入 PDF/SI 附件而磁盘路径不可见，**立即显式暂停提示用户提供本地路径或确认仅使用文字定量数据**。
2. **Step 2：`Terminology Ledger` 术语锁与逻辑重组**
   - 建立 `terminology_ledger.json` 锁定核心中英译名、基因/突变体、物理上下标（`OD_{600}`、`10^{6}`、`H_{2}O`、`tRNA^{Pyl}`）及 `PDB: XXXX` 格式。
   - Mode A 按「课题痛点 → 机理验证 → 突破进展 → 下步计划」梳理并严守实验台账第一人称口吻及 WB `+/-` / 内参 / 曝光边界；Mode B 按 7 段因果主线重组（不机械照搬 `Fig. 1→6`），并登记 `manifest.json` 的 `shown_panels` / `omitted_panels`（未示面板正文须标注 **`（上图未示）`**）。
3. **Step 3：双轨去 AI 味与 Speaker Notes**（详见 [02-humanizer-and-notes.md](./references/roles/02-humanizer-and-notes.md)）
   - 依据 [scientific-boundaries.md](./references/scientific-boundaries.md) 与 [de-ai-examples.md](./references/de-ai-examples.md) 执行双轨编辑：`slides-card` 仅做句内脱水保真；`speaker-notes`（若用户需要）清洗主持人套话为自然实验室口语；**若不交付备注，定稿前清空全册 `Speaker Notes`**。
   - 运行 `python scripts/check_de_ai.py --file <draft> --output <report.json> --strict` 校验红线与 AI 腔。
4. **Step 4：几何排版与 `75%–88%` 饱满度均衡**（详见 [geometry-specification.md](./references/geometry-specification.md)）
   - 规划 `960×540 pt` 坐标（或 `native` 原模板内容区坐标），保证 `dw_slack >= 7.5 pt` 且卡片正文填充率处于 **`75% – 88%`**（推荐框底留白 `12–28 pt`，杜绝“框大字小空半截”）。
5. **Step 5：OpenXML 构建与双模态导出**（详见 [03-layout-and-builder.md](./references/roles/03-layout-and-builder.md)）
   - 调用 `scripts/ppt_builder_core.py` 注入 `<a:ea>/<a:latin>/<a:cs>` 三声部字体、物理上下标 `baseline="30000" / "-25000"`、骑缝标签与零拉伸图片（严禁 Run 内 `\n` 与原生 `Table`）。
   - 运行 `scripts/export_rendered_slides.py --mode auto` 导出 `1920×1080` PNG 与伴随预览 PDF（`<= 12.0 MB`）。
6. **Step 6：零信任 QA 与 `1920×1080` 视觉闭环（`<= 3` 轮熔断）**（详见 [04-visual-qa.md](./references/roles/04-visual-qa.md)）
   - 运行 `scripts/audit_ppt_qa.py --profile <zstu|generic|native> --strict` 并逐页目检 `slide_XX.png`；若存在缺陷立即打回修正并复核，**最多 `3` 轮**，超限即熔断汇报阻塞原因。

---

## Muse 单 / 多 Agent 运行时适配

- **多智能体运行时**：按 `references/roles/01` → `04` 依次派发子代理并同步绑定防卡死看门狗定时器；**严禁构建脚本自检代审**，必须由独立 QA 角色执行 Step 6 闭环验收。
- **单智能体运行时（无子代理派发工具）**：主执行器按顺序逐份对照执行 `references/roles/01` → `04` 检查清单，并在构建完成后以独立验收步骤运行 `audit_ppt_qa.py --strict` 与逐页 `1920×1080` PNG 目检。

---

## Scripts CLI 速查

```bash
# 1. PDF/SI 扫描与高精裁图/拼图
python scripts/extract_pdf_figures.py inspect --pdf paper_si.pdf --output out/si_inspect.json
python scripts/extract_pdf_figures.py render-crop --pdf paper_si.pdf --page 3 --bbox 0.08,0.12,0.92,0.68 --dpi 300 --pad 16 --output out/fig_s3.png
python scripts/extract_pdf_figures.py grid --inputs out/p1.png,out/p2.png --cols 2 --pad 16 --gap 16 --output out/fig_grid.png

# 2. 去 AI 味与科研红线检查（支持 .txt/.md/.json/.pptx 与 --include-notes）
python scripts/check_de_ai.py --file out/deck.pptx --include-notes --output out/de_ai.json --strict

# 3. 导出 1920x1080 PNG + 压缩预览 PDF（auto 优先 COM，无头容器自动回退 PIL+DirectWrite）
python scripts/export_rendered_slides.py --pptx out/deck.pptx --out_dir out/pngs --pdf out/preview.pdf --mode auto

# 4. 多模式零信任 QA 审计
python scripts/audit_ppt_qa.py --pptx out/deck.pptx --pdf out/preview.pdf --manifest out/manifest.json --profile zstu --mode lit --check-notes --check-de-ai --strict --output out/qa.json
```

---

## 依赖、限流与异常处理

- **本地无外部限流**：全流程为本地文件处理与渲染，不直接发起外部网络 API 请求（若宿主额外调用文献检索技能，遵从检索技能自身的限流策略）。
- **缺少依赖**：运行前确认已安装 `python-pptx`、`Pillow`、`PyMuPDF`（`fitz`）；缺包时明确提示安装命令并退出（code `2`），不静默降级生成损坏文档。
- **PPTX 文件占用锁**：所有读取一律经 `io.BytesIO(Path.read_bytes())`，遇到桌面 PowerPoint 独占锁返回退出码 `2` 并提示关闭占用窗口。
- **渲染核验边界声明**：在无桌面 PowerPoint COM 及 LibreOffice 的容器环境中，`export_rendered_slides.py --mode auto` 自动切换为 `PIL (1920×1080) + DirectWrite + PyMuPDF` 预览；交付时**必须在总结中如实声明该渲染核验边界**，提醒用户在本地桌面 PowerPoint 双击终验。
