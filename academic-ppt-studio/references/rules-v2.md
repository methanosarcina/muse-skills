# 学术汇报 PPT 制作与排版格式全量硬性规范 (Rules V2 & Multi-Profile)

本文档定义了 `academic-ppt-studio` 在组会汇报（Mode A）与文献精读汇报（Mode B）PPT 中的底层渲染、排版几何、中英三声部字体、图文一致性、跨平台兼容及零信任视觉质检硬性标准。各类模板策略（`zstu` / `generic` / `native`）的差异化放宽边界详见 [workflow-profiles.md](./workflow-profiles.md)。

---

## 一、 模板基准与母版架构 (Template & Canvas)

1. **三模式模板基准**：
   - **`zstu` 模式（默认严格标准）**：采用纯净白底科研模板（标准宽屏 16:9 画布，`960.0 pt × 540.0 pt`，背景实色 `#FFFFFF`）；左上角保留官方浙江理工大学校徽标识（`left: 0.0, top: 0.0, w: 160.2 pt, h: 43.0 pt`），**必须施加精确裁剪 `crop=(left=0.0, right=0.05566, top=0.23060, bottom=0.40907)`**（独立运行可直接读取技能内置 `assets/zstu_logo.png`，若用户提供既有 ZSTU `.pptx` 模板则调用 `scripts/ppt_builder_core.py` 的 `extract_zstu_logo()`；严禁无 `crop` 直接拉伸原图；若经 LibreOffice 保存引发极微浮点舍入如 `crop_bottom ≈ 0.40896` 且偏差 `<= 0.0003`，审计记为 `INFO` 而非失败）。修改既有模板时调用 `remove_master_interferences()` 清理母版残留干扰几何图形。
   - **`generic` 模式**：采用 `960.0 pt × 540.0 pt` 纯白全宽画布与骑缝透明虚线卡片，豁免 ZSTU 校徽与课题组专属术语词禁令。
   - **`native` 模式**：保留用户原模板 `.pptx` 的母版背景、页眉页脚、连续页码徽标与固有装饰，豁免 ZSTU 校徽、白底安全区与透明卡片限制，重点守护连续页码、`0 \n`、物理上下标、`AR_err <= 1.0%`、DirectWrite 零溢出与 `--forbidden` 禁用词。

2. **全局有效内容安全区（`zstu` / `generic`）**：
   - **水平安全区间**：`X: 40.0 ~ 920.0 pt`（可用安全宽度 $W_{\text{safe}} = 880.0\text{ pt}$）；
   - **垂直安全区间**：`Y: 95.0 ~ 500.0 pt`（可用安全高度 $H_{\text{safe}} = 405.0\text{ pt}$；封面特殊布局可自 `Y = 64.0 pt` 起至 `490.0 pt`）；
   - **底部文献脚注区**：`Y: 513.0 ~ 529.0 pt`，`Left: 40.0 ~ 894.0 pt`（标准文本框 `X=40.0, Y=513.0, W=854.0, H=16.0 pt`，避让右下角页码徽标）。

---

## 二、 页面标题、副标题与页码 Chrome 硬性规范 (Chrome Standards)

1. **大标题命名与分栏准则（`zstu` 模式强制）**：
   - **彻底去除“月度”二字**；
   - 汇报主线严格划分为三大标准科研板块：
     - **【文献汇报】**：针对背景定位、前沿论文精读、技术路线与立论假说；
     - **【实验进展】**：针对分子机理、体外生化、流式/WB/细胞或动物活体验证等具体实验攻关；
     - **【实验计划】**：针对下阶段推进日程、甘特图与组会同行/导师讨论请教。

2. **大标题样式与实测 Chrome 几何容差（`zstu` / `generic`）**：
   - **字号与字体**：**24.0 pt 黑体**（`Microsoft YaHei` 或 `SimHei`），字重必须加粗（`bold=True`），颜色为深海蓝 `#1F4E79` 或深黑 `#000000`；
   - **居中排布与高度余量**：水平必须在页面中轴线**绝对居中**（`alignment = PP_ALIGN.CENTER`, 推荐 `left=200.0, width=560.0 pt`），`top ≈ 8.0 ~ 12.0 pt`。为防止 Windows OpenType DirectWrite 触发截断报警，**`TextBox 2` 24 pt 主标题框实测高度必须满足 `H >= 38.5 pt`**。

3. **页面副标题（小标题）样式与轻量化斜杠（`zstu` / `generic`）**：
   - **轻量化斜杠前置**：在副标题文字左侧设置精致紧凑的科技蓝斜杠 `/ `（字号 `18.0 pt`，科技蓝 `#0070C0` 或 `#00B0F0`），**严禁使用长条形拉伸底色块或横跨页面的彩色条带**；
   - **小标题文字与高度余量**：**16.0 pt 黑体**（`Microsoft YaHei`），字重加粗，颜色为深海蓝 `#1F4E79` 或墨灰 `#1E293B`；
   - **几何定位**：`left ≈ 25.0 ~ 35.0 pt`（标准 `28.0 pt`）、`top ≈ 51.0 pt`（容许区间 `50.0 ~ 58.0 pt`）、**`TextBox 4` 高度必须满足 `H >= 30.0 pt`、`line_spacing = 1.15`**，单行排布消除任何意外折行（文献精读模式单行文字宽度建议 `<= 695.0 pt`）。

4. **右上角状态胶囊与右下角单层页码徽标**：
   - **右上角状态/进度胶囊**（`zstu` Mode B 标准配置）：放置于 `X = 808.0, Y = 12.0, W = 120.0, H = 24.0 pt`（如 `文献精读 · n/N`），浅蓝柔底 `#EFF6FF` + `1.0 pt` `#0070C0` 边框；
   - **右下角单层页码徽标**：`zstu` / `generic` 采用独立单层圆角胶囊（`adj = 0.22`），推荐统一尺寸 **`X = 904.0, Y = 502.0, W = 28.0, H = 24.0 pt`**（组会紧凑兼容位 `top = 498.0, H = 26.0 pt`），`11.0 pt` Times New Roman 加粗纯白数字；`native` 模式保留原模板页码位置与样式并校验第 2..N 页连续递增。

---

## 三、 中英双语三声部与 DrawingML 真上下标规范 (Typography & Sub/Superscript)

1. **三声部字体映射准则（底层 DrawingML `rPr` 严格注入 `<a:ea>`、`<a:latin>` 与 `<a:cs>`）**：
   - **`title`（各级标题/标签/小节头）**：全量统一为 **黑体**（`<a:ea typeface="Microsoft YaHei"/>` + `<a:latin typeface="Microsoft YaHei"/>`），加粗；
   - **`fact`（客观实验/文献正文）**：中文全量统一为 **仿宋**（`<a:ea typeface="仿宋"/>`），西文单词、基因名、化学式与数字全量统一为 **Times New Roman**（`<a:latin typeface="Times New Roman"/>`），常规深灰 `#1E293B`；
   - **`judgement`（文献精读评判 / 痛点洞察声部）**：用于方法漏洞批注、假阳性边界或组内攻坚警示，采用 **专色砖红 `#B3261E`**、中文使用 **微软雅黑加粗**（`<a:ea typeface="Microsoft YaHei"/>`）、西文与数字使用 **Times New Roman 加粗**（`<a:latin typeface="Times New Roman"/>`），严禁将红字评判退化为细仿宋。

2. **OpenXML 真上下标**：
   - 化学式、幂次、光密度与正交符号（如 `10^5`–`10^7`、`OD600`、`IC50`、`CO2`、`H2O`、`tRNACUA`、`tRNA^Pyl`、`13^C`）必须通过 OpenXML `rPr` 属性 `baseline="30000"`（上标）与 `baseline="-25000"`（下标）实现物理上下标，禁止仅以普通平齐字符或裸 `^` 敷衍。

3. **杜绝字号跳跃与失真机制**：
   - **严禁使用 `\n` 或 `\r` 进行 Run 内多行拼接**：每个要点必须通过独立的 `tf.add_paragraph()` 构建，并针对每个 `Run` 分别指定明确的 `font.size` 与 `<a:ea>/<a:latin>/<a:cs>` 映射。

4. **标准字阶梯度表**：
   - **顶部板块大标题**：`24.0 pt`，黑体加粗，水平居中；
   - **页面副标题（小标题）**：`16.0 pt`，黑体加粗（前置 `18.0 pt` 科技蓝 `/`）；
   - **卡片大标题 / 骑缝主题标签**：`10.5 pt ~ 13.0 pt`，加粗黑体（骑缝标签基准 `10.5 pt`）；
   - **卡片子模块头**：`10.5 pt ~ 11.5 pt`，加粗黑体；
   - **要点正文（`fact` / `judgement`）**：`9.0 pt ~ 9.5 pt`（紧凑双栏可用 `8.8 ~ 9.3 pt`），行距 `1.20 ~ 1.24`（基准 `1.22`），全册最低字号硬底线 `>= 7.5 pt`；
   - **右下角页码**：`11.0 pt`，Times New Roman 加粗，居中；
   - **底部文献脚注**：`7.5 pt`，斜体、灰度色 `#94A3B8`。

---

## 四、 卡片、骑缝主题标签与原生可编辑元素规范 (Cards, Legends & Native Primitives)

1. **通透轻盈虚线卡片（`zstu` / `generic`）**：
   - **背景填充**：内容卡片全部采用 **无填充（完全透明，`fill.background()`）**，杜绝笨重的大面积实色块填充（仅封面深海蓝左卡、小尺寸 KPI/表头/状态胶囊允许紧凑实色）；
   - **圆角弧度**：圆角角度调小（`shape.adjustments[0] = 0.04`），呈现精致现代感；
   - **边框线条**：统一为 **1 磅虚线（`line.width = Pt(1.0)`, `line.dash_style = MSO_LINE_DASH_STYLE.DASH`）**。

2. **语义化边框色彩**：
   - 常规中立卡片：岩板灰 `#94A3B8`；
   - 实验痛点/失败/局限质疑卡片：玫瑰红 `#E11D48`；
   - 突破/优化成功/解决方案/防线卡片：翠绿 `#059669`；
   - 核心重点/载体设计/机制卡片：科技蓝 `#0070C0`。

3. **虚线框左上角骑缝主题标签 (`Legend-Straddling Pill`)**：
   - 在透明虚线框左上边框骑缝叠加 **纯白 `#FFFFFF` 不透明无边框矩形标签**：`height = 19.0 pt`、`top = card_y - 9.5 pt`、`left = card_x + 14.0 pt`；
   - 固定以 `▎ ` 前缀领衔，文字用与边框一致的语义色（中性 `#94A3B8` 边框卡统一采用深海蓝 `#1F4E79`）；
   - **防压盖与宽度校验**：标签宽度必须满足 `tag_w <= card_w - 24.0 pt`，卡片内正文区起始高度必须满足 **`body_top >= card_y + max(padding, 15.5)`**，避让标签底缘（`TopClr >= 3.8 pt`）。

4. **严禁原生 `Table` 对象（`zstu` / `generic`）**：
   - 严格禁止使用 `slide.shapes.add_table()`；所有对照表、实验矩阵与泳道注释均须使用原生形状、表头胶囊与垂直虚线组合搭建，保障透明度、双语字体与精确定位可控。

---

## 五、 图文排版、DirectWrite 余量、跨平台与交付防线 (Spacing, Media, Compatibility & Delivery)

1. **图文零重叠、图片零拉伸与科学数据图规范**：
   - 图片严禁拉伸，必须保持原始像素纵横比等比缩放（`scripts/ppt_builder_core.py` 的 `add_picture_fit()`），**纵横比误差 `AR_err <= 1.0%`**；
   - 图片非空白区域严禁与任何文本框、文字说明发生空间相交；图注顶部距图片底部须保留 **`+10.0 pt ~ +14.0 pt`**（高密度大图推荐 `+14.0 pt`）正向净距；
   - 卡片内边距 `padding >= 14.0 pt`、卡片间距 `Gap >= 20.0 pt`；流式云图、Western Blot 灰度条与核心机制图须保证充裕展示占比；
   - **Western Blot `+/-` 与曝光边界**：还原真实灰度条带，旁侧以可编辑矢量标全泳道 `+/-` 组合、上样量、诱导时间、抗体、内参现状与过曝/单次曝光风险边界（缺内参或单次曝光时，严禁据此强下定量掺入率结论）；
   - **视频媒体纵横比与循环播放**：嵌入实验/机制动态视频（`.mp4` 等）须锁定原始像素纵横比（`AR_err <= 1.0%`），按汇报场景规范配置自动播放/循环播放（loop）属性与清晰首帧静态占位图，保障跨平台播放器与 PDF 导出可见；
   - 精密坐标对照详见 [geometry-specification.md](./geometry-specification.md)。

2. **DirectWrite / OpenType 行高余量硬准则**：
   - 多行正文字框在 Windows DirectWrite / OpenType 度量（`Microsoft YaHei × 1.325`、`Times New Roman × 1.115`、`仿宋 × 1.005`）下必须保持充足正向余量，强制 **`dw_slack >= 7.5 pt`**，严禁贴边挤压导致桌面 PowerPoint 打开时末行截断。

3. **图-文面板 100% 一致性与全册术语强校验**：
   - 配图面板编号与图框标题、图注、正文及脚注必须 100% 一致：结合 `manifest.json` 中 `slides[].figures[]` 的 `shown_panels` 与 `omitted_panels`，若配图实际仅展示 `a–b`，文中引用未展示子图（如 `Fig. Xc`）时必须显式标注 **`（上图未示）`**；
   - `zstu` 模式全册专业术语零混用：流式评估统一使用 **`信号分离度`**（禁用 `窗口`）；禁用 **`月度`**；文献汇报第 2 页固定命名 **`综合评价`** 且底部固定设 **`值得追问的两点`**（禁用 `审稿人总评`）；准确核验 `PDB: XXXX` 登录号；绝不篡改原始数值或保留未授权草稿日期。

4. **LibreOffice 与跨平台渲染兼容防线 (Cross-Run / Timing / Repair Safeguards)**：
   - **Cross-Run 防乱码串位**：严禁在单个词/数字中途拆 Run，且每条 Run 均须完整注入 `<a:ea>`、`<a:latin>`、`<a:cs>` 与显式字号，杜绝跨 Run 字体回退错乱与换行符号 `\n`/`\r` 导致的跨引擎行距偏移；
   - **文件锁与转换时序保护**：所有只读读取均通过 `io.BytesIO(Path.read_bytes())` 加载，遇到独占打开锁立即以退出码 `2` 安全退出；调用无头 LibreOffice (`soffice --headless`) 时使用独立临时用户配置与充足超时预算，避免并发锁冲突与超时残缺文件；
   - **零修复弹窗 XML 洁净度**：所有图形、箭头（`<a:tailEnd>`）、图片与属性均通过标准 OpenXML 规范生成，杜绝非标准关系 ID 或损坏节点引发 PowerPoint/LibreOffice“文件需要修复”警告；允许 LibreOffice 保存 ZSTU 校徽时引入 `<= 0.0003` 的微小浮点舍入。

5. **双文件成套交付与 Speaker Notes 策略 (Dual PPTX+PDF & Notes)**：
   - **双交付物**：同步输出 `.pptx` 与伴随压缩预览 `.pdf`（`960.0 × 540.0 pt`、页数严格等于幻灯片数、体积 `<= 12.0 MB`），通过 `scripts/export_rendered_slides.py --mode auto|com|pil` 生成；
   - **Speaker Notes 双态管理**：若用户需要汇报口播讲稿，则通过 `speaker-notes` 策略写入逐页口语化备注并在 `audit_ppt_qa.py` 中启用 `--check-notes --check-de-ai` 核验；若不需要演讲备注，定稿保存前必须遍历并清空全册所有幻灯片的残留/模板/草稿备注，杜绝内部批注外泄。

---

## 六、 汇报口吻、便携协作与独立 QA-Fix 闭环 (Tone, Portable Execution & QA-Fix Loop)

1. **自然真实的实验汇报口吻与三段式主线**：
   - 还原真实第一人称实验室组会汇报语气（如：“摸索出体系”、“送测峰图完全吻合”、“明确失效双重根因”、“针对表达低瓶颈确立攻坚对策”），严禁生搬硬套期刊论文摘要式被动空洞句式；
   - 三段式学术组会主线：**文献汇报**（背景/痛点/假说/全景） → **实验进展**（机理/验证/数据/突破） → **实验计划**（日程/讨论/请教）。

2. **多智能体与单智能体自适应协作 + `<= 3` 轮独立 QA-Fix 闭环**：
   - **具备多智能体调度能力时**：按 `references/roles/` 下 4 份角色规范分工派发，派发即绑定看门狗定时器，超时即排查并纠偏；
   - **单智能体运行时**：主执行器严格按顺序逐项落实 `references/roles/` 的 4 份角色清单（`01-content-and-ledger.md` → `02-humanizer-and-notes.md` → `03-layout-and-builder.md` → `04-visual-qa.md`）；
   - **独立零信任验收（`<= 3` 轮熔断）**：严禁仅凭制作脚本自检通过即交卷，必须调用 `scripts/audit_ppt_qa.py --strict` 与 `scripts/export_rendered_slides.py` 导出 `1920×1080` PNG 逐页目检复核，发现缺陷打回修复，**闭环最多执行 `3` 轮**，第 3 轮仍未通过则熔断汇报阻塞原因；
   - **渲染核验边界诚实声明**：若执行环境无桌面 Microsoft PowerPoint COM 及 LibreOffice，须在交付说明中如实注明“当前通过 OpenXML + PIL 1920×1080 + DirectWrite + PyMuPDF 预览核验，尚未在本机桌面 PowerPoint 实机开启验证”，提醒用户双击终验。
