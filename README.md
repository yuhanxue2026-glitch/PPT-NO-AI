# PPT — No AI v2.0 (`ppt-no-ai`)

> **告别 AI 模板味与性冷淡极简**：面向 Microsoft PowerPoint 2024 / 365（并优雅兼容 WPS）的**活人感电影级 PPT 全自动工程引擎 & Agent Skill**。  
> 默认采用**「花而有序、满幅少留白、能用艺术字就用艺术字、能不用方框就不用方框」**的人类设计师审美，内置 **2/5 配图密度与首尾实拍底图艺术字硬门禁**、**88+ 电影级沉稳慢转场与 AE Morph 魔法**、**70 套 WCAG 合规色板**以及 **11 维 PowerPoint COM 自动质检**，一句话直出 **100% 个人可编辑**的 16:9 `.pptx`。
>
> **Human-Crafted, Zero "AI Slop" Slides**: Turns a single prompt into vibrant, full-canvas, 100% natively editable 16:9 `.pptx` decks—defaulting to rich human-craft visual density (`--density rich`, 90–95% canvas fill), universal DrawingML WordArt (`--wordart-mode all`), borderless box-free layouts, mandatory `≥ 2/5` imagery with real-photo WordArt covers/closings, 65 four-gen OOXML transitions, 24 AE-grade Morph FX, 5 two-stage cinema bridges, 70 WCAG palettes, and an 11-dimension PowerPoint COM QA gate.

---

## 核心升级与特性 / What's New in v2.0

1. **88+ 电影级真实动态转场与动效双引擎（零角落假装饰）**
   - **65 种全四代原生 OOXML 转场**：完整覆盖 `L1 p159:morph`（对象/词/字三粒度）、`L2 p14:*`（32 种 3D/动态内容运镜：`pan`、`reveal`、`flythrough`、`prism(isContent=1)`、`gallery`、`ferris`、`flip`、`switch`、`doors`、`window`、`ripple`、`vortex`、`honeycomb` 等）、`L3 p15:prstTrans`（全部 17 种物理质感变体：`curtains`、`drape`、`pageCurlSingle/Double`、`peelOff`、`wind`、`prestige`、`fallOver`、`fracture`、`origami` 等）与 `L4 p:*` 利落基础转场，**主动剔除土味百叶窗/棋盘格/亮片**。
   - **24 种 AE 级程序化 Morph 魔法（`morph_fx.py`）**：镂空巨字镜头穿洞（650% 放大穿字）、6叶片单反光圈、AE 6条错峰色带拉幕、45° 斜切刀锋、圆形虹膜爆破、三景深视差推镜、Prezi 无限缩放、Ken Burns `<a:srcRect>` 推拉裁切、有机流体大浪席卷、原生 `<a:scene3d>` 3D 透视翻牌与展台倾角、折扇/旋转木马/手风琴展开等。
   - **5 套两段式过场连招（`--cinema-bridges`）**：演讲者只需正常按一次翻页键，自动打出“沉稳遮蔽合拢 → 轻顿定格 → 舒展展开揭示新章”的剪辑大片连招。
   - **10 套导演镜头编排流（`--transition-preset`）+ 3 档电影节拍（`--pace cinema|grand|snappy`）**：默认 `cinema` 沉稳权重（1.35–2.2s 电影节奏，杜绝一闪而过），支持 `grand` 超慢仪式感与 `snappy` 利落商务，并支持 WPS 自动优雅降级。
   - **8 种免 COM 原生 `<p:timing>` 错峰入场动画（`--anim-mode`）**：默认 `stagger` 模式翻页后 600–800ms 柔滑微浮、200ms 错峰就位，零多余鼠标点击，自动避开 `!!` Morph 锚点。

2. **活人感花活满幅美学（默认 `--density rich` + `--wordart-mode all` · 告别性冷淡极简）**
   - **极简只是大师的模板，不是通用默认**：人类做出来的好看 PPT 核心是**花（丰富色系、重叠色晕、荧光笔划、胶带斜贴、出血水印）+ 活/乱（微倾错落、反刻板对称、5 套轮换拼贴底纹）+ 满（少留白、90–95% 画布利用率、大字大图）**。
   - **能用艺术字就用艺术字**：全篇所有标题、章节号、KPI 数字、金句与分栏小标题默认采用 **100% 个人可编辑 DrawingML 原生艺术字**（渐变填充 + 细轮廓光 + 投影）。
   - **能不用方框就不用方框**：彻底清除卡片框、矩阵底板、架构图 20+ 线框模块与飞轮矩形框；仅在用户明确需要时才可选 `--density minimal`。
   - **28 套高精度版式 × 6 套 Chrome 框架**：涵盖封面/章节（5）、叙事/拼贴/对比（8）、数据大屏/图表/三线表（6）、流程/象限/分层架构/闭环飞轮（6）、结论/封底/双栏文献（3）。

3. **去 AI 味 10 大美学流派（70 套色板）+ 双轨真字体排印**
   - **10 大出版与工业美学流派**：`editorial-magazine`、`swiss-modernism`、`architectural-monograph`、`eastern-epigraphy`、`keynote-industrial`、`academic-prestige`、`cinema-documentary`、`bold-poster-studio`、`museum-botanical`、`executive-consulting`（每流派 7 套）。
   - **三态明暗节奏（`--palette-rhythm`）**：`light` + `dark` + **`hero`（品牌主色满铺冲击页）**，色相自动派生分割线，70/70 通过 WCAG 2.1 对比度校验，彻底默认关闭廉价彩虹模糊光斑与满屏网格底纹。
   - **中西文分轨排印（`typography_engine.py`）**：运行时实时探测本机真实已安装字体零幽灵回退，`<a:ea>`（思源黑/宋、华文中宋/行楷）与 `<a:latin>`（`Bahnschrift SemiBold` / `Georgia` / `Consolas`）分轨混排并注入 DrawingML 字距控制（`spc`）。

4. **11 维自动化质检 & 2/5 配图与首尾实拍艺术字硬门禁**
   - **2/5 图片密度红线**：任何 `N` 页 PPT 强制至少 `ceil(N × 2/5)` 页（40%）插入独立可编辑 `<p:pic>` 图片。
   - **AI 自绘模型与配额门控**：仅 **Gemini / GPT** 允许自绘图片，且全篇最多 **2 张**、**严禁用于首尾页**；其余模型全部使用搜索真实图片。
   - **首尾实拍底图 + 可编辑艺术字 + 零方框**：第 1 页封面与最后 1 页结尾强制使用真实摄影全出血底图 + 100% 个人可编辑原生 DrawingML 艺术字，QA 门禁自动扫描并阻断首尾页任何矩形方框。
   - 内置 11 维 QA 门禁（COM 像素级溢出、`<a:ea>` 东亚字体锁定、防提示词泄露、转场真实性、孤立 Morph 锚点、`<p:timing>` 合法性、版式多样性、三态 WCAG 对比度、媒体体积、本机字体真实性、配图与首尾无框规则），支持 `patch-slide` 单页热更新与 HTML / 讲稿 / PDF / 1080p 60fps MP4 导出。

---

## 核心参数速查 / Key CLI Flags

| 参数 | 可选值 | 默认值 | 作用说明 |
|---|---|---|---|
| `--density` | `rich` \| `balanced` \| `minimal` | **`rich`** | `rich` = 活人感满幅花活默认（90–95% 画布填充、去方框、拼贴色晕与微倾层次）；`minimal` = 极简大师模式按需开启 |
| `--wordart-mode` | `all` \| `hero` \| `off` | **`all`** | `all` = 全篇标题/章节号/KPI/金句均用原生可编辑 DrawingML 艺术字；`hero` = 仅首尾与章节页 |
| `--pace` | `cinema` \| `grand` \| `snappy` | **`cinema`** | 转场与入场动画节奏：`cinema` 电影沉稳（1.35–2.2s）、`grand` 超慢仪式感、`snappy` 利落商务 |
| `--transition-preset` | `auto` + 10 套导演流 | **`auto`** | 如 `ae_motion_graphics`、`cinema_morph`、`spatial_3d_stage`、`editorial_magazine` 等 |
| `--cinema-bridges` | `off` \| `chapters` \| `full` | 依导演流 | 两段式 `advTm="0"` 过场连招（翻页一次自动完成合拢 → 定格 → 展开） |
| `--palette-rhythm` | `editorial_wave` \| `light_clean` \| `dark_keynote` 等 | **`editorial_wave`** | 整套 PPT 的亮面 / 暗面 / 品牌主色 `hero` 冲击页明暗呼吸节奏 |
| `--agent-model` | 如 `gemini` \| `gpt` \| 其他模型名 | 空 | 2/5 配图策略校验：仅 Gemini/GPT 允许最多 2 张非首尾页自绘图 |

---

## 快速安装 / Installation

确保本机已安装 [`uv`](https://docs.astral.sh/uv/)（无需提前手动安装 `python-pptx` 或 `Pillow`）。

```powershell
# Windows PowerShell（Antigravity 全局技能目录）
git clone https://github.com/yuhanxue2026-glitch/PPT-NO-AI.git "$env:USERPROFILE\.gemini\config\skills\ppt-no-ai"
```

```bash
# macOS / Linux
git clone https://github.com/yuhanxue2026-glitch/PPT-NO-AI.git ~/.gemini/config/skills/ppt-no-ai
```

### 常用单行命令

```powershell
# 1. 环境与字体自诊
uv run --with python-pptx --with pillow python -B scripts/ppt_no_ai_cli.py doctor

# 2. 查看 28 套版式与 88+ 转场目录
uv run --with python-pptx --with pillow python -B scripts/ppt_no_ai_cli.py list-archetypes
uv run --with python-pptx --with pillow python -B scripts/ppt_no_ai_cli.py list-transitions

# 3. 一键编译 + 11 维 PowerPoint COM 质检（默认 rich 活人感满幅 + all 全页艺术字 + cinema 沉稳节拍）
uv run --with python-pptx --with pillow python -B scripts/ppt_no_ai_cli.py auto-build --blueprint examples/v2_keynote_tech_showcase.json --output showcase.pptx --density rich --wordart-mode all --transition-preset ae_motion_graphics --cinema-bridges chapters --pace cinema --anim-mode stagger --palette-rhythm editorial_wave

# 如需按需切换极简大师风格，可显式追加：--density minimal --wordart-mode hero
```

---

## 目录结构 / Repository Layout

```text
ppt-no-ai/
├── SKILL.md                            # 两段式极速防空转主控指令（v2.0）
├── manifest.yaml                       # v2.0.0 技能元数据清单
├── README.md                           # 项目文档与安装指南
├── LICENSE                             # Apache-2.0
├── scripts/
│   ├── ppt_no_ai_cli.py                # CLI 入口、28 版式校验、auto-build 与 11 维 QA 门禁
│   ├── render_engine.py                # 三阶段总编译门面与 HTML 导出器
│   ├── slide_primitives.py             # OOXML 原语、3D 相机、图像裁切、三线表与动效记录器
│   ├── typography_engine.py            # 本机字体探针与中西文/数字双轨排印引擎
│   ├── design_tokens.py                # 10 流派三态色板解析与 WCAG 对比度守护
│   ├── visual_assets.py                # 镂空文字/有机流体遮罩、纸感底纹、四字朱砂印与 GIF
│   ├── chrome_styles.py                # 6 套差异化页面外框与 SafeBox 坐标系
│   ├── chart_renderer.py               # 4 类 2× 超采样透明底出版级图表渲染器
│   ├── transition_choreographer.py     # 65 种四代原生 OOXML 转场 + 10 套导演编排流
│   ├── morph_fx.py                     # 24 种 AE 级 Morph 魔法 + 5 套 advTm=0 两段桥接
│   ├── animation_engine.py             # 免 COM 原生 <p:timing> 8 种错峰入场引擎
│   ├── win_ppt_com.ps1                 # Windows PowerPoint 2024 COM 质检、导图与 60fps MP4
│   └── archetypes/                     # 28 套去方格高精度版式模块（openers/narratives/data_visuals/frameworks/closings）
├── references/
│   ├── archetypes_28.md                # 28 套版式完整槽位与字数权重规范
│   ├── transitions_catalog.json        # 65 原生 + 24 Morph + 5 桥接 + 8 动画 + 10 导演流注册表
│   ├── transitions_guide.md            # 导演转场与桥接使用手册
│   ├── templates_70.json               # 10 大流派 70 套去 AI 味 WCAG 合规色板
│   ├── effects_60.json / .md           # 60 项特效对齐索引
│   ├── register_profiles.md            # 8 大场景语域写作规范
│   ├── question_banks.md               # 10 题问卷与映射表
│   └── prompt_leak_blacklist.json      # 防提示词泄露黑名单
└── examples/
    ├── golden_blueprint_sample.json    # v1 向后兼容回归样本
    ├── v2_editorial_showcase.json      # v2 标杆：国际杂志风（14 页 / 13 版式）
    ├── v2_keynote_tech_showcase.json   # v2 标杆：AE 科技发布会风 + 两段桥接（14 页 / 13 版式）
    └── v2_consulting_3d_showcase.json  # v2 标杆：瑞士战略咨询 3D 运镜风（14 页 / 13 版式）
```
