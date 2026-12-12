# 12 种预校准黄金版式与确定性字数槽位上限

> **给所有 LLM 的铁律（实现国产与海外模型 100% 同质化排版）**：
> 模型 **禁止** 自己计算或输出 `x, y, width, height, font_size`。只需为每一页挑选下方 12 种 `archetype` 之一，严格按字数上限填充 `content` 槽位。字数按 **全角字符（汉字/全角标点）= 2、半角字符（英数字/空格）= 1** 计算权重；推荐同时保持每字段在建议字数内，`validate-blueprint` 会给出精确校对提示。

## 版式清单与槽位上限

### 1. `cover_cutout` — 镂空艺术字封面（强烈建议全套第 1 页使用）
- **视觉机制**：大图摄影铺底 + 居中超大艺术字镂空/主视觉 + 底部副标题与印章角标。
- **必填字段与字数上限**：
  - `hero_title`（主视觉大字）：≤ 8 个汉字 / 16 units（2–6 字最佳，如“中国之治”“智能边界”）
  - `eyebrow`（顶部眉题）：≤ 28 个汉字 / 56 units
  - `subtitle`（核心副标题）：≤ 24 个汉字 / 48 units
  - `tagline`（依据/署名补充行）：≤ 42 个汉字 / 84 units
  - `seal_text`（右上印章，可选，2–4 字）：≤ 4 个汉字 / 8 units
  - `image_path`（背景实拍路径）：必填（若无则使用模板柔和渐变底）

### 2. `scroll_timeline` — 横轴卷轴 / 三栏里程碑演进
- **视觉机制**：顶部艺术标题 + 副标题 + 横向高定卷轴面板，内置 3 栏历史/研究节点对比。
- **必填字段与字数上限**：
  - `art_title`：≤ 6 个汉字 / 12 units
  - `eyebrow`：≤ 24 个汉字 / 48 units
  - `subtitle`：≤ 34 个汉字 / 68 units
  - `items`（严格 3 项，每项含 `period`, `heading`, `body`）：
    - `period`：≤ 20 units（如 `2025.10 · 二十届四中全会`）
    - `heading`：≤ 14 个汉字 / 28 units
    - `body`：≤ 62 个汉字 / 124 units

### 3. `split_compare` — 左右非对称叙事 + 有机浪边实拍对比
- **视觉机制**：左侧标题 + 导语 + 2 个巨大 KPI 数字；右侧有机浪边裁切实拍（支持 1 张或 2 张前后擦除对比）。
- **必填字段与字数上限**：
  - `eyebrow`：≤ 26 个汉字 / 52 units
  - `art_title`：≤ 6 个汉字 / 12 units
  - `heading`（允许 1 个 `\n`）：≤ 24 个汉字 / 48 units
  - `lead`（导语短段）：≤ 62 个汉字 / 124 units
  - `kpis`（2 项，每项 `value`, `unit`, `label`）：`value` ≤ 10 units，`unit` ≤ 6 units，`label` ≤ 18 个汉字 / 36 units
  - `image_after` / `image_before`（可选前图）、`caption_before` / `caption_after`

### 4. `spotlight_steps` — 全屏实拍聚光灯漫游（支持独立高亮或连续 2–4 页 Morph 跳亮）
- **视觉机制**：全屏暗调实拍上叠加 3 张事实卡片；若连续多页切换可用 `focus_index` 移动圆形聚光灯，若全套仅单页使用默认自动开启 `spotlight_full: true` 点亮全部卡片，防止信息被永久压暗。
- **必填字段与字数上限**：
  - `art_title`：≤ 6 个汉字 / 12 units
  - `eyebrow`：≤ 34 个汉字 / 68 units
  - `cards`（严格 3 项，每项 `tag`, `title`, `body`）：
    - `tag`：≤ 16 个汉字 / 32 units
    - `title`：≤ 16 个汉字 / 32 units
    - `body`：≤ 36 个汉字 / 72 units
  - `focus_index`（当前高亮序号 `0` / `1` / `2` / `3` 全场点亮）
  - `image_path`

### 5. `wave_bridge` — 流体浪边承转页（昼夜切换 / 上下篇枢纽）
- **视觉机制**：一侧图文思考，另一侧有机流体大浪潮预告下一篇章主题（与下一页配对自动触发横扫过渡）。
- **必填字段与字数上限**：
  - `left_eyebrow`、`art_title`、`left_heading`（≤ 28 汉字 / 56 units）、`left_body`（≤ 70 汉字 / 140 units）
  - `right_eyebrow`（≤ 16 汉字）、`right_title`（≤ 10 汉字 / 20 units）、`right_body`（≤ 36 汉字 / 72 units）
  - `wave_side`: `"right"`（浅转深）或 `"left"`（深图配浅文，含 `image_path`）

### 6. `fan_overview` — 篇章总览 · 多卡片扇形启幕（2–4 页配对起点）
- **视觉机制**：顶部主标题导语 + 底部呈弧形扇面展开的 4 张实拍卡片，与接下来的 `fan_chart_relay` 无缝 Morph 接力。
- **必填字段与字数上限**：
  - `eyebrow`、`art_title`、`ghost_word`（背景淡字 2 字，如“领跑”“破局”）、`lead`（≤ 76 汉字 / 152 units）
  - `fans`（严格 4 项，每项 `label` ≤ 14 汉字 + `image_path`）

### 7. `fan_chart_relay` — 趋势曲线 + 折扇拉正 + 核心结论页
- **视觉机制**：左半幅自动绘制高 DPI 双线对比/趋势曲线，右上角平滑旋转拉正对应案例实拍卡片，其余 3 扇缩叠左下角，右下角配结论卡片。
- **必填字段与字数上限**：
  - `eyebrow`、`title`（≤ 26 个汉字 / 52 units）
  - `chart`（对象：`kicker`, `title`, `x_labels` (5–8个), `series_a_name`, `series_a` (数值数组), `series_b_name`, `series_b`, `highlight_label`）
  - `takeaway`（结论短段，≤ 74 个汉字 / 148 units）
  - `active_fan_index`（`0..3`）与 4 项 `fans`（自动继承或覆写）

### 8. `polaroid_stack` — 错落档案矩阵（4–5 枚微倾卡片平铺总览）
- **视觉机制**：5 张微倾错落排布的带框实拍档案卡，适合群像成果、方法对比或竞品矩阵。
- **必填字段与字数上限**：
  - `art_title`、`eyebrow`、`subtitle`
  - `cards`（4 或 5 项，每项 `tag` ≤ 12 汉字，`title` ≤ 12 汉字，`desc` ≤ 28 汉字 / 56 units，`image_path`）

### 9. `three_pillars` — 三栏清醒追问 / 并列三大观点
- **视觉机制**：顶部标题 + 3 枚等距高定竖向卡，带编号与顶边色条。
- **必填字段与字数上限**：
  - `art_title`、`eyebrow`、`subtitle`
  - `pillars`（严格 3 项，每项 `kicker` ≤ 16 汉字，`title` ≤ 24 汉字，`body` ≤ 95 汉字 / 190 units，`footer_tag` ≤ 12 汉字）

### 10. `timeline_sequence` — 一键渐进推演页（4–6 阶段联动表盘）
- **视觉机制**：PowerPoint COM 环境下首帧展示第 1 阶段，**点击触发首步后按 `1.45s` 自动依次推进后续阶段**（同步更新左卡内容、进度条与右侧同心圆表盘年份）；无 COM 环境静态呈现完整卡片布局。
- **必填字段与字数上限**：
  - `art_title`、`eyebrow`、`pill_title`（≤ 26 汉字 / 52 units）
  - `stages`（3–6 项，每项含 `badge`, `top_label`, `top_title` (≤ 26 汉字), `top_desc` (≤ 40 汉字), `bottom_label`, `bottom_title` (≤ 26 汉字), `bottom_desc` (≤ 44 汉字), `chip_label` (≤ 8 汉字), `dial_big` (如 `2035`), `dial_sub` (如 `27 岁 · 中坚力量`)）

### 11. `gif_ending` — 电影级无限循环 GIF 结尾页
- **视觉机制**：渲染 32 帧严格 GIF89a 块结构无限循环片尾（暗色氛围摄影 + 星尘流光 + 烫金艺术字 + 上升曲线），PowerPoint 中原生自动循环。
- **必填字段与字数上限**：
  - `eyebrow`（≤ 18 汉字）、`hero_title`（≤ 8 汉字）、`subtitle`（≤ 14 汉字）、`footer_line`（≤ 34 汉字）、`image_path`（底图）

### 12. `references_grid` — 学术规范参考文献与图片署名页
- **视觉机制**：整齐编号的 GB/T 7714 / APA 参考文献表；若本次配图使用了 CC-BY / Unsplash / Pexels 图片，自动在底部追加 `Image Credits`。
- **必填字段与字数上限**：
  - `eyebrow`、`title`
  - `items`（数组，每项 `{ "num": "[1]", "citation": "..." }`，每条 ≤ 95 汉字 / 190 units）
