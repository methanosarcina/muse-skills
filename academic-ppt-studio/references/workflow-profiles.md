# 学术 PPT 三模式策略与术语台账规范 (Workflow Profiles & Terminology Ledger)

本手册定义 `academic-ppt-studio` 支持的三种版式策略（`native` / `generic` / `zstu`）、卡片视觉饱满度基线（`75%–88%`），以及跨页防术语漂移的 **`Terminology Ledger`（术语台账）** 模板。

---

## 一、 三模式对比与选择指南 (`native` vs `generic` vs `zstu`)

| 维度 | `native`（保留原模板） | `generic`（通用纯白科研模板） | `zstu`（ZSTU 课题组会标准模板） |
| :--- | :--- | :--- | :--- |
| **适用场景** | 用户已提供课题组/院校/会议既有 `.pptx` 模板，或要求在原母版上重构排版 | 通用科研报告、毕业答辩、公开学术交流（无特定校徽与组内行话锁定） | 浙江理工大学课题组会（`【文献汇报】` / `【实验进展】` / `【实验计划】`） |
| **画布与母版** | **完整保留原模板母版、配色、页眉页脚与固有装饰**；仅优化内容区几何与可读性 | `960.0 × 540.0 pt` 纯白全宽画布（`#FFFFFF`），清理干扰底图 | `960.0 × 540.0 pt` 纯白全宽画布（`#FFFFFF`），强制 `remove_master_interferences()` |
| **左上角校徽** | 保留原模板徽标（豁免 ZSTU 校徽） | 豁免 ZSTU 校徽 | 强制 `(0, 0, 160.2, 43.0)` 精确裁剪 `crop=(0.0, 0.05566, 0.23060, 0.40907)` |
| **卡片与填充** | 允许沿用原模板实色/渐变卡片、页码样式与侧边胶囊 | 透明无填充 `1.0 pt DASH` 虚线卡 + 骑缝纯白 `▎ 主题` 标签 | 透明无填充 `1.0 pt DASH` 虚线卡 + 骑缝纯白 `▎ 主题` 标签 |
| **术语与板块名** | 不强加组内专属词；仅检查用户 `--forbidden` 指定词与物理上下标 | 不强加 `综合评价` / `信号分离度`（“窗口”仅做 `INFO` 提示），按 `--forbidden` 执行 | 强制 `综合评价`、`值得追问的两点`、`信号分离度`（禁 `月度` / `窗口` / `审稿人总评`） |
| **核心 QA 门禁** | 连续页码（Slides 2..N）、`0 \n`、物理上下标 `baseline`、图像 `AR_err <= 1.0%`、DirectWrite 零溢出、`--forbidden` | `960×540`、`0 Table`、`0 \n`、`100% <a:ea>/<a:latin>`、三声部红字、安全区、间距、DirectWrite `dw_slack >= 7.5 pt` | 全量 V2 零信任标准（含 ZSTU 校徽裁剪、Chrome 高度下限、`dw_slack >= 7.5 pt`、面板一致） |
| **CLI 审计参数** | `--profile native` | `--profile generic` | `--profile zstu`（默认） |

### 模式选择决策树
1. 用户明确提供了母版/模板 `.pptx` 并要求“保留原模板风格/配色/校徽” → **`native`**。
2. 未提供特定模板，且汇报面向外部会议、通用科研课程或非 ZSTU 课题组 → **`generic`**。
3. 未提供模板（或提供 ZSTU 模板），且为本课题组文献精读或实验进展/计划组会 → **`zstu`**。

---

## 二、 卡片视觉饱满度与底缘留白规范 (Visual Fill Balance)

为彻底杜绝“框大字小空 50%”或“字溢压框”两种极端，所有多行卡片必须满足：
- **目标填充率（Fill Ratio）**：正文实际排版高度（DirectWrite 口径 `dw_req_h`）占文本框可用高度（`avail_h`）的 **`75% – 88%`**；
- **框底安全留白**：在保证 `dw_slack >= 7.5 pt` 的前提下，推荐框底留白控制为 **`12.0 – 28.0 pt`**；
- **大块空白防呆**：若单框 `avail_h >= 70.0 pt` 且 `fill_ratio < 0.45`（`--min-fill-ratio 0.45`），`audit_ppt_qa.py` 将触发 `INFO` 级 `LOW_CARD_FILL_RATIO` 预警，提示调整卡片高度或补充关键实证/机制数据（严禁靠编造内容填框）。

---

## 三、 `Terminology Ledger`（术语与事实台账）标准模板

在 Step 2（内容梳理与重组）阶段同步建立并随稿维护 `terminology_ledger.json`（或 Markdown 表格），贯穿 Step 3 去 AI 味与 Step 5 构建脚本，确保全册术语零漂移：

```json
{
  "paper_or_project": "Short Title / DOI or Project Name",
  "profile": "zstu | generic | native",
  "mode": "lit | group",
  "terms": [
    {
      "en": "Signal-to-noise / Gating separation",
      "zh_locked": "信号分离度",
      "forbidden_aliases": ["窗口", "分选窗口"],
      "notes": "流式细胞术评价锁定用词（zstu 模式强制）"
    },
    {
      "en": "MmPylRS / tRNA^Pyl_CUA",
      "zh_locked": "MmPylRS / tRNA^{Pyl} / tRNACUA",
      "forbidden_aliases": ["PylRS野生型简写混用"],
      "notes": "保持 OpenXML baseline='30000'/'-25000' 物理上下标"
    },
    {
      "en": "PDB ID 8X3A",
      "zh_locked": "PDB: 8X3A",
      "forbidden_aliases": ["PDB8X3A", "PDB ID: 8X3A", "PDB：8X3A"],
      "notes": "统一半角冒号 + 单空格 + 4 位编号"
    }
  ],
  "figure_panel_map": [
    {
      "slide": 5,
      "figure": "Fig. 3a–b",
      "shown_panels": ["a", "b"],
      "omitted_panels": ["c"],
      "citation_rule": "正文若提及 Fig. 3c 必须显式标注（上图未示）"
    }
  ]
}
```
