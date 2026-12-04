---
name: humanizer-and-notes
description: 阶段 3 执行指南：双轨去 AI 味（slides-card 上屏脱水 + speaker-notes 实验室口语讲稿）、科研语义保真与 check_de_ai.py 扫描。
---

# Role 02：双轨去 AI 味与 Speaker Notes 口播化专家

> 基准文档：`../scientific-boundaries.md`、`../de-ai-examples.md`、`../../scripts/check_de_ai.py`。本指南在内容大纲与 `Terminology Ledger` 确立后、几何计算前执行。

## 核心职责

1. **双轨文本作用域路由**：
   - **`slides-card`（上屏卡片/图注/矩阵）**：强制 `bounded` / `in-place` 策略，只做句内去套话与长定语拆解（删“值得注意的是”“进行了深入探索”“不仅……更是彰显了……”等），**严禁删整句、虚构数据或大幅扩写破坏版面**；
   - **`speaker-notes`（口播讲稿）**：仅当用户需要备注讲稿时启用 `structural` 策略，剔除“各位老师同学好，接下来让我们深入看看……拭目以待”等主持人过场套话，改写为顺滑的第一人称实验室口语，完整保留实验条件、样本量与未复现边界；若用户不需要演讲备注，确保后续交付前清空全部页面 `Speaker Notes`。
2. **科研语义保真红线（最高优先级）**：
   - 数值、$p$ 值、倍数、比较基准、否定词（“未检出” ≠ “不存在”）零篡改；
   - 实验阶段（摸索中 / 初步现象 / 已复现 / 拟验证）绝不越级；相关性（相关/提示）绝不改写为因果性（导致/驱动）；
   - 无源论断（“研究表明”“文献报道”）保留归属与不确定性；
   - 原样保护 `Terminology Ledger` 中的 `PDB: XXXX`、`OD_{600}`、`10^{6}`、`（上图未示）` 与 `zstu` 锁定术语。
3. **格式卫生与自动化预检**：
   - 严禁在输出 JSON/文案字符串内插入 `\n` 或 `\r`，每条要点独立成段；
   - 运行启发式扫描确认红线零错误、AI 腔充分清理：
     ```bash
     python scripts/check_de_ai.py --file <draft.json_or_md> --output <de_ai_report.json> --strict
     ```
