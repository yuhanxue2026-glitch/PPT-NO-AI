# PPT — No AI (`ppt-no-ai`)

> **拒绝一眼 AI 模板味**：专为大学生、科研组会与多模型 AI Agent 打造的高定演示文稿与短视频全流水线 Skill。  
> **Zero "AI Slop" Slides**: An open-source Agent Skill that turns a single sentence into publication-grade university `.pptx` decks, interactive HTML prototypes, speaker scripts, and 60fps Douyin/TikTok showcase videos—engineered for equal excellence across US & Chinese LLMs (**MiniMax, Doubao, DeepSeek, Kimi, Gemini, Claude, GPT**).

---

## 核心特性 / Key Features

1. **三档渐进式访谈（先弄清你要什么，再动工）**
   - **简单模式（8 题 · 2 轮）** / **详细模式（15 题 · 3 轮）** / **定制模式（28 题 · 5 轮）**，从一句话中智能预填已知要素。
   - **随时一键生成**：在任意模式或中途轮次回复 `一键生成`，自动按推荐默认值补齐剩余项并输出《需求确认卡》。
2. **8 大语境×场合语域 + 强制【定稿关卡】**
   - 覆盖 **中国党建/思政规范语体、学术课题组会、开题/毕业答辩、通识课程汇报、大创/挑战杯路演、商科金字塔咨询、欧美 English Seminar、日本东亚学会** 8 套语域。
   - 同步输出「上屏精炼短句」+「按 200 字/分钟配速的备注逐字稿」+「小组分工计时」+「老师评分标准（Rubric）逐项核对」。
3. **40 套参数化去 AI 味模板（8 大学科族 × 5 变体）+ 42 个 YouTube/设计界炫技特效库**
   - 告别千篇一律的黑红蓝双栏框！全部采用 **OFL / Apache 免费可商用字体**（思源宋体、思源黑体、霞鹜文楷、得意黑、志莽行书等），艺术字标题自动转 2× 透明 PNG，换到任意教室电脑均 **0 跑版**。
   - 收录来自 **Luis Urrutia / One Skill PPT / PowerPoint School / XelPlus / B站高阶设计** 等精选实证的 **42 个高阶炫技特效**（覆盖 `!!Morph` 跨形追踪、3D 模型环绕、等轴测爆炸视图、羽化聚光灯、放大镜、主体压字穿插、Apple 毛玻璃、流体弥散渐变、胶片噪点颗粒、宽银幕遮幅、HUD 雷达扫线、60fps 流光 GIF 尾页等 7 大体系），并内置 `editorial-east` / `cyber-tech` / `cinematic` / `interactive-lab` / `wps-safe` 一键预设与全兼容 WPS 降级策略。
4. **可商用自动配图 + 中国语境合规红线**
   - 默认免 Key 调用 **Openverse / Wikimedia Commons（CC0 / Public Domain / CC-BY）**，配置环境变量后自动激活 **Pexels / Unsplash**；内置 1 req/s 跨进程限流与自动生成末页 `Image Credits` 署名栏。
   - 自动拦截涉及国界/省界的地图自动配图，保护政务/思政图像的庄重规范。
5. **专门优化国产大模型同质化编译（MiniMax / 豆包 / DeepSeek / Kimi）**
   - **声明式 12 版式槽位填词 + Python 确定性坐标编译器**：彻底消灭模型手算坐标造成的重叠/超框。
   - **`validate-blueprint --auto-fix`**：JSON 容错自愈 + 全半角加权字数拦截 + `--auto-fix` 自动边界微缩。
   - **纯文本 API 友好**：Python 端自动完成高清分辨率、长宽比与清晰度方差过滤。
6. **6 维实机质检闭环 & WPS 兼容降级**
   - Windows + Office 环境调用本机 PowerPoint COM 实测 `BoundWidth / BoundHeight` 防超框、全量 25+ 类提示词穿帮扫描、自动写入 `!!Morph` 与顺序演进动画；选择 WPS 放映自动降级为稳态平滑动画。

---

## 全流程思维导图 / Workflow Architecture

```mermaid
flowchart TD
  Start["🎯 一句话输入选题"] --> Mode["⚙️ 选择提问深度 (简单8题 / 详细15题 / 定制28题 · 均支持随时一键生成)"]
  Mode --> ReqCard["📋 输出《需求确认卡》 requirement_card.json"]
  ReqCard --> Gate1["✍️ Gate 1: 8 大语域匹配 + 上屏短句/逐字讲稿双轨起草"]
  Gate1 --> Lock{"🛑 【文稿定稿关卡】\n用户确认定稿?"}
  Lock -- "修改" --> Gate1
  Lock -- "确认" --> Gate2["🎨 Gate 2: 40 套 OFL 模板择款 + 可商用图库检索 (含清晰度过滤与合规红线)"]
  Gate2 --> Gate3["🧠 Gate 3: 12 版式槽位 JSON + validate-blueprint 自愈 + build-pptx 确定性编译"]
  Gate3 --> Gate4["🛡️ Gate 4: 6 维质检闭环 (防超框 / 0提示词穿帮 / 引注核对 / WPS兼容)"]
  Gate4 --> Gate5["🚀 Gate 5: 多形态交付 (.pptx / .pdf / .html / 讲稿 / 60fps 16:9 & 9:16视频) + patch-slide 单页热改"]
```

---

## 快速安装 / Installation

确保本机已安装 [`uv`](https://docs.astral.sh/uv/)（无需提前手动安装 python-pptx 或 Pillow，`uv run --with` 会自动按需拉取缓存）。

### 方式一：Antigravity 全局安装
```bash
git clone https://github.com/<your-username>/ppt-no-ai.git ~/.gemini/config/skills/ppt-no-ai
```
*(Windows PowerShell)*
```powershell
git clone https://github.com/<your-username>/ppt-no-ai.git "$env:USERPROFILE\.gemini\config\skills\ppt-no-ai"
```

### 方式二：Claude Code / Codex / Gemini CLI 全局安装
- **Claude Code**：`git clone <repo-url> ~/.claude/skills/ppt-no-ai`
- **Codex**：`git clone <repo-url> ~/.agents/skills/ppt-no-ai`
- **Gemini CLI**：`git clone <repo-url> ~/.gemini/skills/ppt-no-ai`

### 可选环境变量（解锁额外高审美可商用摄影图源）
默认已内置免 Key 的 **Openverse + Wikimedia Commons**；如需同时检索 Pexels 或 Unsplash，可设置：
```bash
export PEXELS_API_KEY="your_pexels_key"
export UNSPLASH_ACCESS_KEY="your_unsplash_key"
```

---

## 目录结构 / Repository Layout

```text
ppt-no-ai/
├── SKILL.md                            # 主控 Skill 指令（<260 行，严格 5 门禁状态机）
├── README.md                           # 仓库双语文档与安装指南
├── LICENSE                             # Apache-2.0
├── scripts/
│   ├── ppt_no_ai_cli.py                # 确定性排版编译、自愈校验、特效检索与 6 维质检主 CLI
│   ├── render_engine.py                # 12 版式编译引擎、40 模板/42 特效画廊与 HTML 导出器
│   └── win_ppt_com.ps1                 # Windows PowerPoint COM 实测边界、导图与 60fps 视频引擎
├── references/
│   ├── question_banks.md               # 8 / 15 / 28 题分轮选择题库与一键默认规则
│   ├── register_profiles.md            # 8 大语境写作规范与 ❌反例 / ✅正例黄金样本
│   ├── templates_40.json               # 40 套参数化主题色板、OFL 字体与转场配对库
│   ├── effects_42.json                 # 42 个 YouTube/设计界高阶炫技特效（结构化可查询配置）
│   ├── effects_42.md                   # 42 个炫技特效制作心法、适用版式与 WPS 降级指南
│   ├── archetypes_12.md                # 12 种黄金版式 JSON Schema 与字数槽位上限
│   └── prompt_leak_blacklist.json      # 制作提示词穿帮拦截库与合规红线词典
└── examples/
    ├── requirement_card_sample.json    # 需求确认卡范例
    └── golden_blueprint_sample.json    # 12 版式标准蓝图 JSON 示范（Few-Shot）
```

---

## 许可协议 / License

Licensed under the [Apache License 2.0](./LICENSE).
