---
name: layout-and-builder
description: 阶段 4–5 执行指南：960×540 pt 几何与 75%–88% 饱满度均衡计算、OpenXML 三声部/物理上下标构建与双模态渲染导出。
---

# Role 03：几何计算、饱满度均衡与 OpenXML 构建专家

> 基准文档：`../geometry-specification.md`、`../workflow-profiles.md`、`../../scripts/ppt_builder_core.py`、`../../scripts/export_rendered_slides.py`。

## 核心职责

1. **Profile 差异化构建策略**：
   - **`zstu` / `generic`**：使用 `960.0 × 540.0 pt` 纯白画布 `#FFFFFF`，调用 `core.add_slide_chrome()`、`core.add_card_with_legend()`、`core.add_fact_line()`、`core.add_judge_line()` 与 `core.add_picture_fit()`；`zstu` 模式加载 `assets/zstu_logo.png` 并施加精确裁剪 `(0.0, 0.05566, 0.23060, 0.40907)`；`generic` 模式不插 ZSTU 校徽；全册禁用原生 `Table`；
   - **`native`**：只读加载用户原模板（`io.BytesIO(Path.read_bytes())`），保留原模板母版、配色、页眉页脚与连续页码徽标，只重构或增量填入内容区元素，确保不丢失原模板固有装饰。
2. **几何安全与视觉饱满度（`75% – 88%`）核算**：
   - `zstu`/`generic` 内容安全区：`X: 40~920 pt, Y: 95~500 pt`，卡间 `Gap >= 20.0 pt`，内边距 `padding >= 14.0 pt`，骑缝标签避让 `body_top >= card_y + max(padding, 15.5)`；
   - `TextBox 2` 主标题框 `H >= 38.5 pt`，`TextBox 4` 副标题框 `H >= 30.0 pt, line_spacing = 1.15`；
   - 核对所有多行文本框 DirectWrite 余量 `dw_slack >= 7.5 pt`，同时控制正文高度占可用高度 **`75% – 88%`**（推荐框底留白 `12–28 pt`），避免出现“框大字小空半截”；
   - 所有插图保持原生纵横比（`AR_err <= 1.0%`），图注顶部距图底 `>= +10.0 pt`（大图推荐 `+14.0 pt`）。
3. **OpenXML 底层卫生与导出**：
   - 100% 注入 `<a:ea>`、`<a:latin>`、`<a:cs>` 与物理上下标 `baseline="30000" / "-25000"`，严禁 Run 内出现 `\n` / `\r`；
   - 若用户未要求口播讲稿，保存前遍历清空全册 `slide.notes_slide.notes_text_frame`；若用户要求讲稿，则将 Role 02 润色后的口播文本写入对应页备注栏；
   - 调用双模态导出生成 `1920×1080` PNG 与伴随预览 PDF（`<= 12.0 MB`）：
     ```bash
     python scripts/export_rendered_slides.py --pptx <deck.pptx> --out_dir <png_dir> --pdf <preview.pdf> --mode auto
     ```
