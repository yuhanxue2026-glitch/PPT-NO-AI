---
name: ppt-no-ai
description: >-
  PPT — No AI v2.0: 当用户要求「做PPT / 生成PPT / 制作幻灯片 / 课程展示 / 组会汇报 / 毕业答辩 /
  路演PPT / 党建PPT / make slides / pptx」时必须使用此技能。不可用于普通闲聊、纯代码编写或非幻灯片任务。
  两段式极速流程：Stage 1 零探索直出 10 题并停手等待；Stage 2 单行命令直出 100% 可编辑 16:9 .pptx
  （默认活人感满幅去方框 + 全页可编辑艺术字 + 2/5 配图与首尾实拍无框门禁 + 10 大流派 70 色板 + 28 版式 + 6 Chrome + 65 原生转场 / 24 AE Morph / 5 两段桥接 / 10 导演流 + 11 维 COM 质检）。
metadata:
  license: Apache-2.0
  version: 2.0.0
  display_name: PPT — No AI v2.0
  compatible_agents: [antigravity, dsh, workbuddy, doubao-work, claude-code, codex]
---

# PPT — No AI v2.0 (`ppt-no-ai`)

## 防空转与可靠性铁律
1. **Stage 1 零额外探索**：用户尚未答完 10 题前，**禁止调用 `read_file`、检索或搜索**。先按首句预填 Q1，一次性输出下方 10 题，然后**立即结束回合**等待回复。
2. **禁读大体积源码/全量 JSON**：严禁裸读 `scripts/*.py`、`scripts/*.ps1`、`references/templates_70.json`、`references/effects_60.json`、`references/transitions_catalog.json`。排障改用 `doctor` / `debug` 子命令。
3. **Windows 固定 `uv run` 且单行无折行**：Windows 裸 `python` 常为 Store 空存根；固定用 `uv run --with python-pptx --with pillow python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" ...`。无 COM 或中文路径受限追加 `--no-com --workdir <ASCII路径>`。
4. **熔断机制**：同一报错最多重试 **2 次**（超 2 次即停手汇报原文）；因审图或用户反馈修订蓝图重编不计入熔断。
5. **不静默截断 + 视觉巡检**：短标题/印章超权重会精准报错而非静默裁剪；`qa_passed: true` 后抽查 `rendered_dir` PNG（确认无空图框/重叠/错位），再交付 `.pptx`。未要求时不额外导出 HTML/PDF/讲稿/视频。
6. **全篇配图硬约束（2/5 密度 + 首尾实拍艺术字无方框 + AI 绘图门控 + 全可编辑）**：
   - **五分之二图片底线**：任何 `N` 页 PPT **至少有 `ceil(N × 2 / 5)` 页（40%）**必须插入真实存在的图片（原生独立可编辑 `<p:pic>`，不得空占位符敷衍）。
   - **首尾实拍底图 + 可编辑艺术字 + 严禁方框**：**第 1 页（封面）与最后 1 页（结尾）必须使用真实摄影图片作为全出血底图**（`content.image_path`），叠加 **100% 个人可编辑的原生 DrawingML 艺术字**，**严禁在首尾页画任何矩形方框/卡片框/色块板**。若有 `references_grid` 参考文献页，请置于倒数第 2 页，最后 1 页固定为真实底图+艺术字的 `gif_ending` 封底页。
   - **AI 自绘模型与数量红线**：图片可搜索获取（`fetch-media` 或模型联网搜高清无水印横图），**也可自绘——但仅限 Gemini 与 GPT 模型可自绘，且全篇自绘最多 2 张，严禁用于第 1 页与最后 1 页**（需在蓝图或 `media.json` 标明 `"image_source": "ai_generated", "image_generator": "gemini"|"gpt"`；其他所有模型一律只准用真实搜图，禁止自绘）。
   - **全篇 100% 个人可编辑**：默认开启原生可编辑艺术字与文本框（`editable_titles=true`），所有底图、插图、标题艺术字、正文与图表均可直接在 PowerPoint/WPS 中单独选中、改字、换图。
   - **中国大陆搜图规则**：最多调 1 次 `fetch-media`；若 `ssl_error`/`timeout`/`network_error` 或空结果，立即停止重试，改由模型自带联网搜图下载高清无水印实景图至 `.ppt-no-ai/media/` 并写 `media.json`（禁水印图、无审图号地图、国徽国旗）。
7. **活人感美学铁律（默认 `--density rich` + `--wordart-mode all` —— 极简只是大师模板，不是通用默认）**：
   - **能用艺术字就用艺术字**：全篇所有标题、章节巨号、KPI 核心数字、金句宣言、分栏小标题与结论标题均默认使用 **100% 个人可编辑的 DrawingML 原生艺术字**（渐变填充 + 轮廓光 + 立体投影 + 中文字体锁定）。
   - **能不用方框就不用方框**：彻底摒弃满屏矩形卡片框、厚重色块板与带边框小模块；改用大字排版、荧光笔划、斜贴纸胶带条、重叠半透明有机色晕与圆环直接落在画布上。
   - **能少留白就少留白（高密满幅 + 花和乱）**：默认 `rich` 档把画布利用率拉至 **90–95%**，放大字号与视觉图面积；通过 4 色协调撞色、跨页出血倾斜大字水印、微倾错落排版与 5 套轮换拼贴装饰层营造真实“活人感”的热闹与层次。只有当用户明确要求极简风/大师性冷淡风时，才切 `--density minimal`。

---

## Stage 1：一次性输出 10 题（出完即停）
先从首句预填 Q1，提示「可简写如 `2A 3C 5E 7B`，或回 **`一键生成`** 全按默认直出」：

- **Q1 基础信息包（已预填，缺项一行补齐）**：主题（及副标题）/ 汇报人或小组成员 / 学校·学院·课程或单位 / 日期
- **Q2 汇报场景**：`A.(推荐默认) 课程展示/期末作业` / `B. 课题组会` / `C. 开题/毕业答辩` / `D. 大创/商业路演` / `E. 党团思政` / `F. 英文 Seminar`
- **Q3 文稿腔调**：`A.(推荐默认) 按 Q2 自动匹配` / `B. 党建严谨官话` / `C. 学术思辨` / `D. 商业金字塔` / `E. 轻松通俗`
- **Q4 页数时长**：`A. 精炼 8–12 页` / `B.(推荐默认) 标准 14–18 页` / `C. 深度 20–26 页`
- **Q5 视觉美学流派（10 大去 AI 味流派 / 70 套色板）**：`A.(推荐默认) 按学科智能选` / `B. editorial-magazine(Monocle/FT纸刊)` / `C. swiss-modernism(苏黎世/包豪斯)` / `D. architectural-monograph(安藤/隈研吾)` / `E. eastern-epigraphy(宋窑/西泠金石)` / `F. keynote-industrial(博朗/徕卡/钛灰)` / `G. academic-prestige(Nature/牛津/IEEE)` / `H. cinema-documentary(柯达/银盐纪实)` / `I. bold-poster-studio(先锋撞色海报)` / `J. museum-botanical(邱园/维米尔博物)` / `K. executive-consulting(深海蓝战略咨询)`
- **Q6 明暗节奏**：`A.(推荐默认) editorial_wave(浅+深+主色满铺)` / `B. light_clean(清爽浅+主色破章)` / `C. dark_keynote(深邃黑+主色破章)` / `D. strict_light(全篇纯浅)` / `E. strict_dark(全篇纯深)`
- **Q7 放映与转场导演流**：`A.(推荐默认) cinema_morph(Keynote平滑全能)` / `B. ae_motion_graphics(炸裂两段桥接)` / `C. editorial_magazine(纸刊翻页画册)` / `D. spatial_3d_stage(3D立方体展台)` / `E. dramatic_theater(剧场大幕仪式)` / `F. restraint_exec(咨询顶刊克制)` / `G. WPS兼容(--player wps 全稳态原生)`
- **Q8 标题可改度**：`A.(推荐默认) 全篇100%个人可编辑原生艺术字+文本框` / `B. 仅正文可改+东方封面手写体样式`
- **Q9 内容与引注**：`A.(推荐默认) 主题撰写+GB/T 7714文献` / `B. 粘贴提纲/论文提炼` / `C. APA/IEEE英文规范` / `D. 简洁无文献页`
- **Q10 特殊要求**：`A.(推荐默认) 无，直接生成 .pptx` / `B. 自定义补充（必含案例/避讳/额外导出）`

> **STOP**：输出 10 题后**立即结束本轮回复**，等待用户作答。

---

## Stage 2：版式铁律与单行直出 `.pptx`
1. **按需读索引写蓝图**：仅按需读取 `<SKILL_DIR>/references/archetypes_28.md`（自定义转场/语域时再按需读 `transitions_guide.md` 或 `register_profiles.md`），输出 `slides_blueprint.json`（上屏短句严守字数权重，口语讲稿写每页 `notes`）。
2. **版式多样性与去方格铁律（硬约束）**：
   - **14–18 页 PPT 必须使用 ≥ 8 种不同版式**，优先覆盖开篇/叙事/数据图表/框架流程/收束五大类。
   - **禁止连续两页重复同一版式**（仅 `fan_chart_relay` / `spotlight_steps` 等显式 Morph 接力组除外）。
   - **每大章优先以 `section_hero` 破章**，配合 `hero` 主色满铺与 `!!morph_sec_num` / `!!morph_hero_panel` 跨页锚点。
   - **配图与首尾铁律（硬门禁，违反将阻断 `auto-build`）**：
     - 全篇含图页数 **≥ `ceil(总页数 × 2/5)`**（如 10 页 ≥ 4 图、14 页 ≥ 6 图、15 页 ≥ 6 图），自然分布于首尾底图及 `editorial_gallery` / `split_compare` / `polaroid_stack` / `big_statement` / `section_hero` / `bento_grid` / `wave_bridge` / `fan_overview` / `spotlight_steps`。
     - **第 1 页封面 & 最后 1 页 `gif_ending` 封底**必须配**真实搜索摄影图**（非 AI 生成图）作为全出血可编辑底图，自动渲染**原生可编辑艺术字**且**零方框**。
     - **仅 Gemini / GPT** 允许自绘插图，且全篇 **≤ 2 张**、**不得用于首尾页**；其余模型必须全部使用真实搜索图片。
     - 调用 `auto-build` 时如使用自绘图，请传 `--agent-model gemini`（或 `gpt`）并在对应页标明 `image_source: "ai_generated", image_generator: "gemini"|"gpt"`。
3. **单行编译 `auto-build`**（中间资产隔离于 `.ppt-no-ai/`，不覆盖原蓝图）：
   ```powershell
   uv run --with python-pptx --with pillow python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" auto-build --blueprint slides_blueprint.json --output presentation.pptx
   ```
   - **常用 v2.0 参数**（拼在同一行末尾）：
     - `--family <流派ID>` / `--template <模板ID>`
     - `--transition-preset cinema_morph|ae_motion_graphics|spatial_3d_stage|tunnel_parallax|editorial_magazine|dramatic_theater|kinetic_swiss|liquid_art|tech_sci_fi|restraint_exec`
     - `--cinema-bridges off|chapters|full`（开启两段式电影桥接连招）
     - `--pace cinema|grand|snappy`（转场与页内动画节拍：`cinema` 默认电影沉稳 1.35–2.2s / `grand` 超慢仪式感 / `snappy` 利落商务）
     - `--density rich|balanced|minimal`（默认 **`rich` 活人感花活满幅少留白**；仅用户明确要求极简大师风时传 `minimal`）
     - `--wordart-mode all|hero|off`（默认 **`all` 能用艺术字就全用艺术字**）
     - `--chrome auto|editorial_minimal|swiss_index|vertical_rail|bottom_ticker|museum_placard|full_bleed_cinema`
     - `--anim-mode stagger|subtle|click|off`（页内 OOXML 错峰微浮/克制淡入/点击揭晓）
     - `--palette-rhythm editorial_wave|light_clean|dark_keynote|strict_light|strict_dark`
     - `--player wps` / `--editable-titles` / `--no-com` / `--media .ppt-no-ai/media.json` / `--task-id <会话ID>` / `--seed <整数>`
4. **交付说明**：提示用户「平滑切换 Morph、两段零停顿桥接及 GIF 动效需在 PowerPoint/WPS **放映模式**查看，编辑态仅显示静态帧」。

## 诊断与辅助命令（均须单行执行）
- 环境预检：`uv run --with python-pptx --with pillow python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" doctor --network`
- 查成稿结构：`uv run --with python-pptx --with pillow python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" debug --pptx presentation.pptx`
- 单页热更新：`uv run --with python-pptx --with pillow python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" patch-slide --pptx presentation.pptx --blueprint slides_blueprint.json --slide 5 --output presentation.pptx`
- 校验蓝图：`uv run --with python-pptx --with pillow python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" validate-blueprint --blueprint slides_blueprint.json --output .ppt-no-ai/validate.json`
- 抓取图片：`uv run --with python-pptx --with pillow python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" fetch-media --query "urban architecture" --limit 4 --output .ppt-no-ai/media.json`
- 额外导出：`uv run --with python-pptx --with pillow --with imageio-ffmpeg python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" export-deliverables --pptx presentation.pptx --blueprint slides_blueprint.json --formats html,script,pdf --output .ppt-no-ai/export.json`
