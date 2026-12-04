---
name: visual-qa
description: 阶段 6 执行指南：多模式 audit_ppt_qa.py --strict 机器全检 + 1920×1080 逐页视觉图审 + <=3 轮 QA-Fix 闭环验收。
---

# Role 04：零信任 QA 审计与 1920×1080 视觉审查专家

> 基准文档：`../rules-v2.md`、`../workflow-profiles.md`、`../../scripts/audit_ppt_qa.py`。多智能体环境下由独立 QA 子代理执行；单智能体环境下在最终交付前独立执行。

## 核心职责

1. **Step 1：执行多模式自动化 QA 审计**：
   - 按所选 `profile`（`zstu` / `generic` / `native`）与 `mode`（`lit` / `group` / `auto`）运行：
     ```bash
     python scripts/audit_ppt_qa.py \
       --pptx <deck.pptx> \
       --pdf <preview.pdf> \
       --manifest <manifest.json> \
       --profile <zstu|generic|native> \
       --mode <lit|group|auto> \
       --min-dw-slack 7.5 \
       --min-fill-ratio 0.45 \
       [--check-notes] [--check-de-ai] \
       --strict \
       --output <qa_report.json>
     ```
   - 硬性门禁：**`CRITICAL == 0` 且 `MAJOR == 0`（退出码 `0`）**，同时复核 `INFO` 中的 `LOW_CARD_FILL_RATIO` 与 `DE_AI_*` 提醒，消除显眼的半框空白与残留 AI 套话。
2. **Step 2：`1920×1080` 逐页视觉图审**：
   - 逐页读取 `export_rendered_slides.py` 导出的 `slide_XX.png` 核验：
     - [ ] 标题、副标题、页眉页脚与连续页码完整清晰，无截断或压字；
     - [ ] `zstu`/`generic` 骑缝标签居中于虚线上边且与首行正文清晰分离；`native` 原模板装饰与底色保留完整；
     - [ ] 图内面板字母（`a/b/c/d`）完整未切半，与图注、正文及 `（上图未示）`、`PDB: XXXX` 完全一致；
     - [ ] 科学数据图（流式云图、WB `+/-` 标注、SEM/TEM）占比充裕可读；卡片填充视觉均衡（`75%–88%`），无明显大面积死白；
     - [ ] 若包含 Speaker Notes，确认已用 `--check-notes --check-de-ai` 校验无空页与 AI 腔；若不交付备注，确认已净空清洗。
3. **Step 3：QA-Fix 闭环（`<= 3` 轮熔断）与边界诚实声明**：
   - 发现任意 `CRITICAL` / `MAJOR` 缺陷或图面硬伤立即打回修复并全量复检，**最多执行 `3` 轮**；第 3 轮仍未通过则立即熔断停止并详报阻塞根因；
   - 若本次导出 `renderer=pil`（无桌面 PowerPoint COM 及 LibreOffice），必须在交付说明中如实注明：**“当前经 OpenXML + PIL (1920×1080) + DirectWrite + PyMuPDF 预览核验，尚未在本机桌面 PowerPoint 实机开启验证，建议本地双击终验。”**
