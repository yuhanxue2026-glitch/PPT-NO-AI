# PPT — No AI v2.0 · 28 套无框大留白高定版式与精确槽位规范

> **单一数据源同步**：所有 `archetype` ID、`content` 槽位字段与字数权重上限均与 `scripts/archetypes/__init__.py` 及 5 个渲染模块（`openers.py` / `narratives.py` / `data_visuals.py` / `frameworks.py` / `closings.py`）**100% 精确一致**。
> **权重计算公式**：全角字符（汉字 / 中文标点）= **2**，半角字符（英文字母 / 数字 / 空格）= **1**（换行符 `\n`/`\r` 不计）。
> **严格禁止静默裁剪**：以下标有 **`[严控短槽]`** 的字段（属于 `STRICT_SHORT_SLOTS`）超权重会直接触发校验报错，请在生成蓝图时一次写准。

## 全篇排版多样性与去方格硬规则
1. **禁止模型手算坐标与字号**：只需选择 `archetype`、可选 `theme`（`light` / `dark` / `hero`），按本表填充 `content` 槽位即可。
2. **版式多样性**：14–18 页 PPT **必须使用 ≥ 8 种不同版式**；8–12 页 ≥ 6 种；20–26 页 ≥ 10 种。
3. **禁止连续重复**：除显式 Morph 接力组（`fan_chart_relay`、`spotlight_steps`）外，严禁连续两页使用同一版式。
4. **破章节奏**：每个大章优先以 `section_hero`（`theme: "hero"`）开启，自动提供 `!!morph_sec_num` 与 `!!morph_hero_panel` 跨页锚点。
5. **活人感花活满幅（默认 `--density rich` + `--wordart-mode all`）**：能用艺术字就全用原生可编辑 DrawingML 艺术字，能不用方框就不用方框，画布利用率拉至 90–95% 少留白，默认采用 4 色协调撞色、斜贴荧光笔划、出血大字水印与微倾拼贴层营造“花和乱”的人味。仅用户明确要极简大师风时传 `--density minimal`。
6. **6 套 Chrome 外框兼容**：所有版式自动适配 `editorial_minimal` / `swiss_index` / `vertical_rail` / `bottom_ticker` / `museum_placard` / `full_bleed_cinema`。
7. **2/5 图片底线 + 首尾实拍艺术字无方框 + Gemini/GPT 绘图红线**：
   - 全篇至少 **`ceil(总页数 × 2 / 5)` 页（40%）**必须插入真实存在的图片文件（原生独立可编辑 `<p:pic>`）。
   - **第 1 页（封面）与最后 1 页（结尾 `gif_ending`）**必须使用**真实摄影图片**作为全出血底图（`content.image_path`），引擎自动渲染**100% 个人可编辑的原生 DrawingML 艺术字**并严格**禁止任何方框/卡片框**（若有 `references_grid` 放倒数第 2 页）。
   - **仅 Gemini 与 GPT** 允许自绘图片，且全篇**最多 2 张**、**严禁用于首尾页**（须标明 `"image_source": "ai_generated", "image_generator": "gemini"|"gpt"`）；其他模型一律使用真实搜索图片。

---

## 一、开篇与章节枢纽（5 套 · `openers.py`）

### 1. `cover_cutout` — 居中无框实拍底图 + 可编辑艺术字封面
- **视觉与主题**：**全出血真实摄影底图（原生可编辑 `<p:pic>`）+ 居中 100% 个人可编辑 DrawingML 艺术字 + 极细强调条**；严禁矩形方框、严禁光栅化死图。
- **Morph 锚点**：`!!backdrop_photo`, `!!morph_hero_panel`, `!!morph_accent_bar` ｜ **推荐转场**：`flythrough_in`, `curtains`, `drape_l`
- **槽位与上限**：
  - `hero_title` **[严控短槽]**：≤ **18**（2–8 字最佳）
  - `eyebrow`：≤ **56**
  - `subtitle`：≤ **52**
  - `tagline`：≤ **88**
  - `seal_text` **[严控短槽]**：≤ **8**（可选，无框竖排印文 2–4 字）
  - `image_path` **（首张封面必填真实摄影图，禁用 AI 生成图）**

### 2. `cover_editorial_split` — 左排版实拍全出血封面（无方框）
- **视觉与主题**：全出血真实摄影底图 + 左侧柔暗渐变蒙版 + 左对齐 100% 可编辑 DrawingML 艺术字，零矩形分栏色块框。
- **Morph 锚点**：`!!backdrop_photo`, `!!morph_accent_bar` ｜ **推荐转场**：`drape_l`, `pan_l`, `reveal_l`
- **槽位与上限**：
  - `hero_title` **[严控短槽]**：≤ **28**（允许 `\n`）
  - `eyebrow`：≤ **52**
  - `subtitle`：≤ **68**
  - `meta_line`（备选 `tagline`）：≤ **76**
  - `issue_tag` **[严控短槽]**（备选 `year_tag`）：≤ **20**
  - `image_path` **（首张封面必填真实摄影图，禁用 AI 生成图）**

### 3. `cover_bold_poster` — 先锋海报无框实拍巨字封面
- **视觉与主题**：全出血真实摄影底图 + 通栏 66–86pt 原生可编辑艺术字 + 顶栏年份标 + 右下角无框落款，彻底去除底右矩形色块框。
- **Morph 锚点**：`!!backdrop_photo`, `!!morph_hero_panel`, `!!morph_accent_bar` ｜ **推荐转场**：`uncover_u`, `morph_diagonal_guillotine`, `doors_vert`
- **槽位与上限**：
  - `hero_title` **[严控短槽]**：≤ **28**
  - `kicker`（备选 `eyebrow`）：≤ **40**
  - `subtitle`：≤ **72**
  - `author_line`（备选 `meta_line` / `tagline`）：≤ **72**
  - `year_tag` **[严控短槽]**（备选 `issue_tag`）：≤ **14**
  - `image_path` **（首张封面必填真实摄影图，禁用 AI 生成图）**

### 4. `section_hero` — 高定章节分隔页
- **视觉与主题**：左侧满高对比色块 + 180–210pt 巨型章号 `!!morph_sec_num` + 右侧开放标题与 0–3 条细线导读；强烈推荐 `hero`。
- **Morph 锚点**：`!!morph_sec_num`, `!!morph_hero_panel`, `!!morph_accent_bar` ｜ **推荐转场**：`doors_vert`, `morph_giant_num_dock`, `morph_hero_panel_sweep`, `pageCurlDouble`
- **槽位与上限**：
  - `section_num` **[严控短槽]**：≤ **10**（如 `01`, `02`, `CH.1`）
  - `title` **[严控短槽]**：≤ **28**
  - `eyebrow`：≤ **48**
  - `subtitle`：≤ **80**
  - `preview_points`（可选，0–3 项字符串数组或含 `title`/`text`/`heading` 对象）：每项 ≤ **44**
  - `image_path`（可选，底图）

### 5. `wave_bridge` — 双面承转枢纽页
- **视觉与主题**：昼夜反转承转页；支持 `split_style: "panel" | "diagonal" | "minimal"` 与 `wave_side: "right" | "left"`。推荐 `contrast_flip`（与前页明暗相反）。
- **Morph 锚点**：`!!morph_hero_panel`, `!!morph_accent_bar` ｜ **推荐转场**：`morph_hero_panel_sweep`, `morph_liquid_wave_sweep`, `switch_l`
- **槽位与上限**：
  - `art_title` **[严控短槽]**（可选）：≤ **16**
  - `left_eyebrow`：≤ **44**
  - `left_heading`：≤ **64**
  - `left_body`：≤ **152**
  - `right_eyebrow`：≤ **40**
  - `right_title` **[严控短槽]**：≤ **28**
  - `right_body`：≤ **84**
  - 可选控制键：`split_style`（默认 `"panel"`）、`wave_side`（默认 `"right"`）、`image_path`

---

## 二、叙事、画册、对比与精选（8 套 · `narratives.py`）

### 6. `three_pillars` — 三栏开放核心观点页
- **视觉与主题**：默认无框开放三栏 + 54pt 巨号 `01/02/03` + 极细竖线分割（仅显式传 `card_style: "framed"` 才启边框）；推荐 `light`。
- **推荐转场**：`pan_l`, `morph_object`, `pageCurlSingle_l`
- **槽位与上限**：
  - `art_title` **[严控短槽]**（与 `title` 二选一）：≤ **18**
  - `title` **[严控短槽]**：≤ **44**
  - `eyebrow`：≤ **56**
  - `subtitle`：≤ **68**
  - `pillars`（严格 3 项，对象数组）：`kicker` ≤ **32**、`title` ≤ **56**、`body` ≤ **210**、`footer_tag` ≤ **24**
  - 可选控制键：`card_style`（`"editorial_columns"` 默认 / `"framed"`）

### 7. `bento_grid` — 精简 3 格 Bento 布局（全套限 ≤ 1 页！）
- **视觉与主题**：左 55% 无框大色块/大图主格（`!!morph_bento_hero`）+ 右 45% 最多 2 格留白次格（渲染器强制最多 3 格）；推荐 `light`。
- **Morph 锚点**：`!!morph_bento_hero` ｜ **推荐转场**：`morph_bento_explode`, `morph_object`, `pan_l`
- **槽位与上限**：
  - `eyebrow`：≤ **52**
  - `title` **[严控短槽]**：≤ **42**
  - `cells`（严格 ≤ 3 项，对象数组）：`tag` ≤ **24**、`metric` ≤ **16**、`heading` ≤ **34**、`body` ≤ **104**；可选布尔/枚举：`span: "hero"`、`accent: true/false`、`image_path`

### 8. `big_statement` — 巨幅核心宣言页
- **视觉与主题**：大留白巨幅引语/观点，支持 `**accent高亮词**` 内联强调 + 底部细线署名与可选右侧大数字 `supporting_stat`；推荐 `hero` 或 `dark`。
- **推荐转场**：`morph_word`, `ripple_center`, `reveal_blk_l`
- **槽位与上限**：
  - `eyebrow`：≤ **48**
  - `statement`（备选 `title`）：≤ **96**（支持 `**强调词**`）
  - `attribution`：≤ **76**
  - `supporting_stat`（可选对象）：`{"value": "37%", "label": "简短说明"}`

### 9. `editorial_gallery` — 全出血画册解读页
- **视觉与主题**：54% 跨边实拍主视觉（`!!morph_media_primary`）+ 46% 无框编号解读列，自动避让 6 套 Chrome 边框；推荐 `light` 或 `dark`。
- **Morph 锚点**：`!!morph_media_primary` ｜ **推荐转场**：`morph_ken_burns_crop`, `pageCurlSingle_l`, `reveal_l`
- **槽位与上限**：
  - `eyebrow`：≤ **48**
  - `title` **[严控短槽]**：≤ **42**
  - `lead`：≤ **136**
  - `caption`：≤ **48**
  - `points`（0–3 项，对象数组）：`heading` ≤ **34**、`body` ≤ **92**
  - 可选控制键：`image_side`（`"left"` 默认 / `"right"`）、`image_path`

### 10. `split_compare` — 左右叙事 + KPI 对比页
- **视觉与主题**：左侧标题导语 + 2 个无框大 KPI；右侧支持双图对比、单图或无图时的建筑感 `Before → After` 对照面；推荐 `light`。
- **Morph 锚点**：`!!morph_media_primary` ｜ **推荐转场**：`pan_l`, `switch_l`, `morph_object`
- **槽位与上限**：
  - `art_title` **[严控短槽]**（可选）：≤ **16**
  - `eyebrow`：≤ **56**
  - `heading` **[严控短槽]**：≤ **56**
  - `lead`：≤ **140**
  - `caption_before`：≤ **32**
  - `caption_after`：≤ **32**
  - `kpis`（2 项，对象数组）：`value` ≤ **16**、`unit` ≤ **10**、`label` ≤ **32**
  - 可选图片键：`image_before`、`image_after`、`image_path`

### 11. `versus_matrix` — 双栏强对比 PK 页
- **视觉与主题**：仅左右两块浅/强调大面，**条目间绝无小框**（仅细横线分隔）+ 中轴圆形徽章 `!!morph_focus_dot`；推荐 `light` 或 `dark`。
- **Morph 锚点**：`!!morph_focus_dot` ｜ **推荐转场**：`switch_l`, `flip_l`, `morph_3d_card_flip`
- **槽位与上限**：
  - `eyebrow`：≤ **52**
  - `title` **[严控短槽]**：≤ **46**
  - `left_title` **[严控短槽]**：≤ **28**
  - `left_badge` **[严控短槽]**：≤ **18**
  - `right_title` **[严控短槽]**：≤ **28**
  - `right_badge` **[严控短槽]**：≤ **18**
  - `center_label` **[严控短槽]**：≤ **8**（默认 `"VS"`）
  - `left_items` / `right_items`（各 2–4 项）：`title` ≤ **34**、`desc` ≤ **86**

### 12. `spotlight_steps` — 全屏聚光灯漫游页
- **视觉与主题**：强制暗场全景底图 + 3 张错落悬浮卡片 + 羽化遮罩 `!!spot_veil` 与光环 `!!spot_ring`；单页使用建议 `spotlight_full: true`，连续 2–4 页递增 `focus_index` 触发聚光灯平滑跳亮。
- **Morph 锚点**：`!!spot_veil`, `!!spot_ring` ｜ **推荐转场**：`morph_focus_spotlight`, `morph_object`
- **槽位与上限**：
  - `art_title` **[严控短槽]**：≤ **16**
  - `eyebrow`：≤ **72**
  - `cards`（严格 3 项）：`tag` ≤ **26**、`title` ≤ **40**、`body` ≤ **140**
  - 可选控制键：`focus_index`（`0 | 1 | 2`）、`spotlight_full`（布尔）、`image_path`

### 13. `polaroid_stack` — 画册 / 拍立得案例矩阵
- **视觉与主题**：严肃流派（学术/咨询/瑞士）默认 `clean_grid` 无框平齐画廊；文化/刊物/创意流派支持 `angled_archive` 微倾档案卡（`!!deal_0..4`）；推荐 `light`。
- **Morph 锚点**：`!!deal_0`..`!!deal_4` ｜ **推荐转场**：`morph_polaroid_deal`, `gallery_l`, `peelOff_l`
- **槽位与上限**：
  - `art_title` **[严控短槽]**（与 `title` 二选一）：≤ **18**
  - `title` **[严控短槽]**：≤ **44**
  - `eyebrow`：≤ **56**
  - `subtitle`：≤ **68**
  - `cards`（4–5 项）：`tag` ≤ **26**、`title` ≤ **40**、`desc` ≤ **120**、`image_path`（可选）
  - 可选控制键：`style`（`"clean_grid"` / `"angled_archive"`）

---

## 三、数据可视化、图表与原生三线表（6 套 · `data_visuals.py`）

### 14. `kpi_dashboard` — 无框超大核心指标页
- **视觉与主题**：零数字框！直接将 2–4 个 62–86pt Bahnschrift 大字排在开放画布上 + 底部左竖条洞察；推荐 `dark` 或 `light`。
- **推荐转场**：`reveal_l`, `pan_l`, `morph_object`
- **槽位与上限**：
  - `eyebrow`：≤ **52**
  - `title` **[严控短槽]**：≤ **46**
  - `kpis`（2–4 项）：`value` ≤ **16**、`unit` ≤ **10**、`delta` ≤ **18**、`label` ≤ **32**、`desc` ≤ **68**
  - `insight_title` **[严控短槽]**（可选）：≤ **28**
  - `insight_body`（可选）：≤ **148**

### 15. `fan_overview` — 折扇多卡片启幕页
- **视觉与主题**：恢复巨幅半透明 `ghost_word` 背景水印 + 4 张扇形展开 `!!fan1..4` 卡片，与下页 `fan_chart_relay` 无缝接力；推荐 `dark`。
- **Morph 锚点**：`!!fan1`, `!!fan2`, `!!fan3`, `!!fan4` ｜ **推荐转场**：`morph_fan_relay`, `morph_object`, `flythrough_in`
- **槽位与上限**：
  - `art_title` **[严控短槽]**：≤ **32**
  - `eyebrow`：≤ **56**
  - `ghost_word` **[严控短槽]**：≤ **12**（2–4 字最佳）
  - `lead`：≤ **164**
  - `fans`（严格 4 项）：`label` ≤ **28**、`image_path`（可选）

### 16. `fan_chart_relay` — 双曲线图 + 折扇接力页
- **视觉与主题**：左 2× 超采样透明 RGBA 双曲线图 + 左下缩叠 3 扇 + 右上拉正当前扇 + 右下无框左竖条结论；推荐 `dark`。
- **Morph 锚点**：`!!fan1`, `!!fan2`, `!!fan3`, `!!fan4` ｜ **推荐转场**：`morph_fan_relay`, `morph_object`
- **槽位与上限**：
  - `eyebrow`：≤ **56**
  - `title` **[严控短槽]**：≤ **60**
  - `takeaway`：≤ **164**
  - `active_fan_index`：`0..3`
  - `fans`（4 项）：`label` ≤ **28**、`image_path`（可选）
  - `chart`（对象）：`kicker`, `title`, `unit`, `x_labels`（数组）, `series_a_name`, `series_a`（数值数组）, `series_b_name`, `series_b`（可选数值数组）, `cross_idx`（可选索引）, `highlight_label`（可选）, `smooth`（布尔）

### 17. `bar_ranking_chart` — 横向排行对比图页
- **视觉与主题**：左 61% 横向排行条形图（透明 RGBA 超采样 PNG，自动降级为原生可改条形）+ 右侧开放巨数 `hero_stat` 与 0–3 条洞察；推荐 `light` 或 `dark`。
- **推荐转场**：`pan_l`, `reveal_l`, `push_l`
- **槽位与上限**：
  - `eyebrow`：≤ **52**
  - `title` **[严控短槽]**：≤ **48**
  - `chart`（对象）：`unit`, `title`（可选）, `items`（最多 8 项：`{"label": str, "value": float, "highlight"?: bool}`）
  - `hero_stat`（可选对象）：`{"value": "88.4%", "label": "简短释义"}`
  - `takeaways`（0–3 项）：`title` ≤ **30**、`body` ≤ **92**

### 18. `donut_breakdown` — 极细圆环构成图页
- **视觉与主题**：左极细 2.4° 呼吸间隙圆环图 + 原生可改中心总数/标签 + 右侧无框圆点百分比图例（最多 5 项）；推荐 `light` 或 `dark`。
- **推荐转场**：`morph_iris_portal`, `reveal_l`, `pan_l`
- **槽位与上限**：
  - `eyebrow`：≤ **52**
  - `title` **[严控短槽]**：≤ **48**
  - `center_value` **[严控短槽]**：≤ **16**
  - `center_label` **[严控短槽]**：≤ **24**
  - `segments`（2–5 项）：`name` ≤ **24**、`value`（数值）、`pct_text` ≤ **12**（可选）、`desc` ≤ **76**

### 19. `data_table_clean` — 极简原生三线对比表
- **视觉与主题**：出版级原生 PowerPoint 三线表（零竖线、零丑蓝底色，支持 `highlight_col` 高亮关键列）+ 底部左竖条洞察；推荐 `light`。
- **推荐转场**：`reveal_l`, `fade_smooth`, `pan_l`
- **槽位与上限**：
  - `eyebrow`：≤ **52**
  - `title` **[严控短槽]**：≤ **48**
  - `headers`（字符串数组，建议 3–6 列）
  - `rows`（二维字符串数组，建议 3–6 行）
  - `highlight_col`（可选整数列索引，如 `2`）
  - `takeaway`（可选）：≤ **140**

---

## 四、框架、时间轴、流程与架构（6 套 · `frameworks.py`）

### 20. `scroll_timeline` — 三阶段演进时间轴 / 卷轴
- **视觉与主题**：自适应流派——仅 `eastern-epigraphy` 绘宣纸双轴卷轴，其余现代/刊物/科技流派自动渲染极简无框横轴轨道；推荐 `light`。
- **推荐转场**：`pan_l`, `conveyor_l`, `pageCurlSingle_l`
- **槽位与上限**：
  - `art_title` **[严控短槽]**（与 `title` 二选一）：≤ **16**
  - `title` **[严控短槽]**：≤ **44**
  - `eyebrow`：≤ **56**
  - `subtitle`：≤ **68**
  - `items`（严格 3 项）：`period` ≤ **36**、`heading` ≤ **52**、`body` ≤ **186**

### 21. `timeline_sequence` — 多阶段交互联动推演页
- **视觉与主题**：完整保留 `p14_s0_*..p14_s5_*` 命名以支持 PowerPoint COM 一键渐进推演（左叙事卡 + 进度条 + 阶段胶囊 + 右同心圆刻度表盘）；无 COM 时静态呈现。
- **推荐转场**：`fade_smooth`, `reveal_l`
- **槽位与上限**：
  - `art_title` **[严控短槽]**（备选 `title`）：≤ **18**
  - `eyebrow`：≤ **52**
  - `pill_title` **[严控短槽]**：≤ **60**
  - `stages`（3–6 项）：`badge` ≤ **56**、`top_label` ≤ **32**、`top_title` ≤ **56**、`top_desc` ≤ **100**、`bottom_label` ≤ **32**、`bottom_title` ≤ **56**、`bottom_desc` ≤ **100**、`chip_label` ≤ **22**、`dial_big` ≤ **12**、`dial_sub` ≤ **24**

### 22. `process_chevron` — 4–5 步水平流程管道页
- **视觉与主题**：无框连续水平细轨 + 圆形编号节点 + 方向小三角 + 开放式步骤列与底部交付物标签线；推荐 `light`。
- **推荐转场**：`conveyor_l`, `pan_l`, `push_l`
- **槽位与上限**：
  - `eyebrow`：≤ **52**
  - `title` **[严控短槽]**：≤ **46**
  - `subtitle`：≤ **72**
  - `steps`（4–5 项）：`num` ≤ **8**、`title` ≤ **24**、`body` ≤ **92**、`output_tag` ≤ **24**

### 23. `quadrant_matrix` — 2×2 战略象限矩阵页
- **视觉与主题**：十字坐标轴 + 仅单个高亮象限淡色洗底（默认右上或指定 `highlight: true`）+ 右侧开放战略总结栏；推荐 `light`。
- **推荐转场**：`prism_content_l`, `pan_l`, `reveal_l`
- **槽位与上限**：
  - `eyebrow`：≤ **52**
  - `title` **[严控短槽]**：≤ **46**
  - `x_axis_low` / `x_axis_high` / `y_axis_low` / `y_axis_high`：各 ≤ **24**
  - `summary_title` **[严控短槽]**：≤ **28**
  - `summary_body`：≤ **140**
  - `quadrants`（严格 4 项，顺序：左上/右上/左下/右下）：`name` ≤ **24**、`tag` ≤ **20**、`items`（字符串或数组，合并后 ≤ **86**）、`highlight`（可选布尔）

### 24. `layered_architecture` — 3–5 层横向架构堆栈页
- **视觉与主题**：左层标块 + 右模块化水平堆栈 + 可选全高右侧垂直治理/安全护栏 `side_pillar`；推荐 `dark` 或 `light`。
- **推荐转场**：`pan_u`, `flythrough_in`, `reveal_l`
- **槽位与上限**：
  - `eyebrow`：≤ **52**
  - `title` **[严控短槽]**：≤ **46**
  - `layers`（3–5 项）：`name`（对应权重字段 `layers` ≤ **22**）、`subtitle` ≤ **36**、`modules`（最多 5 项，每项 `_mod` ≤ **22**）、`accent`（可选布尔）
  - `side_pillar`（可选对象）：`{"title": "全链路治理", "items": ["项1", "项2", "项3", "项4"]}`

### 25. `cycle_flywheel` — 极坐标闭环飞轮页
- **视觉与主题**：精确极坐标矢量闭环（3–5 外围节点 + 顺时针切向箭头 + 实心核心圆）+ 右侧开放加速杠杆列表；推荐 `light` 或 `dark`。
- **推荐转场**：`ferris_l`, `ripple_center`, `morph_object`
- **槽位与上限**：
  - `eyebrow`：≤ **52**
  - `title` **[严控短槽]**：≤ **46**
  - `center_title` **[严控短槽]**：≤ **20**
  - `center_sub`：≤ **28**
  - `nodes`（3–5 项）：`title` ≤ **22**、`desc` ≤ **58**
  - `leverage_points`（0–3 项）：`title` ≤ **28**、`body` ≤ **92**

---

## 五、收束、致谢与文献（3 套 · `closings.py`）

### 26. `summary_takeaways` — 核心结论与行动清单页
- **视觉与主题**：左 61.5% 无框大号 `01..04` 结论细线清单 + 右 34% 单一高对比 CTA 行动碑体；推荐 `light` 或 `dark`。
- **推荐转场**：`reveal_l`, `pan_l`, `prestige`
- **槽位与上限**：
  - `eyebrow`：≤ **52**
  - `title` **[严控短槽]**：≤ **46**
  - `takeaways`（3–4 项，备选 `items`）：`num`（可选）、`heading` ≤ **36**（备选 `title` ≤ **30**）、`body` ≤ **92**
  - `cta_kicker`：≤ **28**
  - `cta_title` **[严控短槽]**：≤ **34**
  - `cta_body`：≤ **120**
  - `cta_meta`（可选，备选 `contact`）：底部等宽联系/落款行

### 27. `gif_ending` — 实拍全出血无框艺术字封底页（尾页固定推荐）
- **视觉与主题**：**全出血真实摄影底图（原生独立可编辑 `<p:pic>`）+ 100% 个人可编辑原生 DrawingML 艺术字致谢 + 零方框落款**，绝不压平成不可编辑死图。
- **推荐转场**：`prestige`, `reveal_blk_l`, `fade_thru_black`
- **槽位与上限**：
  - `eyebrow`：≤ **44**
  - `hero_title` **[严控短槽]**：≤ **22**
  - `subtitle`：≤ **36**
  - `footer_line`：≤ **84**
  - `credits_lines`（可选，最多 6 项字符串数组）
  - `image_path` **（最后尾页必填真实摄影图，禁用 AI 生成图）**

### 28. `references_grid` — 规范参考文献与图源页
- **视觉与主题**：≤ 7 条优雅单栏，**8–14 条自动切换双栏并加极细中缝线**，自动附加 `Image Credits`；推荐 `light`。
- **推荐转场**：`fade_smooth`, `pageCurlSingle_l`
- **槽位与上限**：
  - `eyebrow`：≤ **48**
  - `title` **[严控短槽]**：≤ **76**
  - `items`（最多 14 项）：`num` ≤ **14**（如 `[1]`）、`citation` ≤ **204**

---

## 常用蓝图顶层字段速查
```json
{
  "deck_title": "演示文稿总标题",
  "template_id": "08-monocle-olive",
  "style_family": "editorial-magazine",
  "chrome_style": "editorial_minimal",
  "transition_preset": "editorial_magazine",
  "cinema_bridges": "auto",
  "palette_rhythm": "editorial_wave",
  "anim_mode": "stagger",
  "target_player": "office",
  "register": "cn-course-general",
  "slides": [ ... ]
}
```
> **别名前缀自动兼容**：如误填 `cover` / `section` / `pillars` / `kpi` / `table` / `matrix` / `arch` / `flywheel` / `vs` / `quote` / `donut` / `bar` / `summary` / `ending` / `refs`，引擎均通过 `ARCHETYPE_ALIASES` 零死链映射至上方 28 个标准 ID。
