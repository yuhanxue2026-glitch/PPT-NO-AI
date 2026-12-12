# PPT — No AI (`ppt-no-ai`)

> **拒绝一眼 AI 模板味**：专为大学生、科研组会与多模型 AI Agent 打造的高定演示文稿与短视频全流水线 Skill。  
> **Zero "AI Slop" Slides**: An open-source Agent Skill that turns a single sentence into publication-grade university `.pptx` decks, interactive HTML prototypes, speaker scripts, and 60fps Douyin/TikTok showcase videos—engineered for equal excellence across US & Chinese LLMs (**MiniMax, Doubao, DeepSeek, Kimi, Gemini, Claude, GPT**).

---

## 核心特性 / Key Features

1. **统一 10 题一次性极速问卷（答完即一路直出 `.pptx`）**
   - 取消繁琐多轮问答，将题目、汇报人/小组成员、学院课程与日期统一归口到 **Q1 基础信息包**（自动从首句预填），其余 **Q2–Q10** 全部收敛为高频单选决策项，单轮一次出齐、一次答完。
   - **随时一键生成**：回复 `一键生成` / `全默认` 或极简码（如 `2A 3C 5D`），立即进入全自动编译并只交付 `.pptx`（除非明确要求导出额外文件）。
2. **8 大语境×场合地道语域 + 备注讲稿双轨直出**
   - 覆盖 **中国党建/思政规范语体、学术课题组会、开题/毕业答辩、通识课程汇报、大创/挑战杯路演、商科金字塔咨询、欧美 English Seminar、日本东亚学会** 8 套语域。
   - 自动将「上屏精炼短句」填入安全字数槽位，将「口语化演讲备注」写入每页 PowerPoint `Notes` 备注栏，并兼顾小组分工与老师评分要点（Rubric）。
3. **70 套参数化去 AI 味模板（40 套基础学科族 + 30 套从全球 1,170 实采色卡精筛的「世界名画 × 建筑艺术 × Top 300 企业」高定色系）+ 60 个五段式智能抽签特效库（54 原生特效 + 6 轻量动效 GIF · 0 RGB 故障）**
   - 告别千篇一律的黑红蓝双栏框！全部采用 **OFL / Apache 免费可商用字体**（思源宋体、思源黑体、霞鹜文楷、得意黑、志莽行书等），锁定 `<a:ea>` 中文字体，换到任意教室电脑均 **0 跑版、0 乱码**。
   - **AI 零思考成本自动抽签**：按「开场 → 铺垫 → 展开 → 高潮 → 结尾」5 个叙事阶段，每个阶段内置 **12 项高审美特效（共 60 项）**，严格区分 **原生 PPT/矢量遮罩/Morph 特效（54 项，如多层曲面剪纸层叠、中式窗格套框、原生渐变蒙版柔化、字母 O 聚光灯扫束、缩放揭示等）** 与 **纯程序化轻量化 GIF 动效（6 项，如流动云雾微动、射线发射进度盘、曲面轮播胶片、旋转黑胶唱片、电影级滚动致谢字幕、60fps 流光尾页）**——零版权素材依赖、零 RGB 错位、自动兼容 Office 与 WPS。
4. **可商用自动配图 + 中国语境合规红线**
   - 默认免 Key 调用 **Openverse / Wikimedia Commons（CC0 / Public Domain / CC-BY）**，配置环境变量后自动激活 **Pexels / Unsplash**；内置 1 req/s 跨进程限流与自动生成末页 `Image Credits` 署名栏。
   - 自动拦截涉及国界/省界的地图自动配图，保护政务/思政图像的庄重规范。
5. **防空转专项适配（dsh / WorkBuddy / 豆包工作版 / DeepSeek / MiniMax / Kimi）**
   - **Stage 1 零工具直出 10 题**：问卷内置于 `SKILL.md`，首轮 0 工具调用、出完即停，彻底消除 dsh / WorkBuddy / 豆包工作版首轮读文件空转。
   - **脚本自引导 + 版式/字数自愈 + 硬熔断**：`ppt_no_ai_cli.py` 支持直接 `python` 执行（自动探测 `uv` 或沙箱 `pip` 补装 `python-pptx`/`pillow`），自动修复别名版式与轻度超字数（原文自动保留进 `notes`），35 秒 COM 超时自动降级纯 Python 质检，单行命令 0 PowerShell 换行报错。
6. **6 维实机质检闭环 & WPS 兼容降级**
   - Windows + Office 环境调用本机 PowerPoint COM 实测 `BoundWidth / BoundHeight` 防超框、全量 25+ 类提示词穿帮扫描、自动写入 `!!Morph` 与顺序演进动画；选择 WPS 放映自动降级为稳态平滑动画。

---

## 全流程思维导图 / Workflow Architecture

```mermaid
flowchart TD
  Start["🎯 一句话输入选题"] --> Q10["📋 统一 10 题一次性问卷 (Q1归口基础信息 · Q2-Q10单选 · 支持一键默认)"]
  Q10 --> Build["🎨 匹配 8 大语域 + 70 套高定模板 + 60 项五段式随机特效 + 12 版式槽位 JSON"]
  Build --> Auto["🛡️ auto-build 一键自愈校验 + 确定性编译 + PowerPoint COM / 几何 6 维质检"]
  Auto --> Out["🚀 直出高定可编辑 .pptx (可选 patch-slide 单页热改或导出 HTML/PDF/视频)"]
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

### 方式二：dsh (DeepSeek Harness) / WorkBuddy / 豆包工作版 / Claude Code / Codex 安装
- **dsh (DeepSeek Harness)**：`git clone <repo-url> ~/.dsh/skills/ppt-no-ai`（已内置 `manifest.yaml` + `SKILL.md`）
- **腾讯 WorkBuddy**：`git clone <repo-url> ~/.workbuddy/skills/ppt-no-ai`（或在客户端 **技能 → 上传技能** 拖入打包 `.zip`）
- **豆包工作版 / 豆包工作台**：将本目录打包为 `.zip`，进入 **我的技能 → 新建 → 上传技能** 拖入上传（云端沙箱自动运行 `--no-com` 模式）
- **Claude Code / Codex / Gemini CLI**：分别克隆至 `~/.claude/skills/ppt-no-ai`、`~/.agents/skills/ppt-no-ai`、`~/.gemini/skills/ppt-no-ai`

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
├── SKILL.md                            # 主控 Skill 指令（防空转：Stage 1 零工具直出 10 题 + 熔断护栏）
├── manifest.yaml                       # dsh / 多平台技能清单描述文件
├── README.md                           # 仓库双语文档与安装指南
├── LICENSE                             # Apache-2.0
├── scripts/
│   ├── ppt_no_ai_cli.py                # 确定性排版编译、自愈校验、特效检索与 6 维质检主 CLI
│   ├── render_engine.py                # 12 版式编译引擎、70 模板/60 特效画廊（原生+GIF）与 HTML 导出器
│   └── win_ppt_com.ps1                 # Windows PowerPoint COM 实测边界、导图与 60fps 视频引擎
├── references/
│   ├── question_banks.md               # 统一 10 题一次性问卷（Q1 基础信息归口 + Q2-Q10 单选 + 一键默认）
│   ├── register_profiles.md            # 8 大语境写作规范与 ❌反例 / ✅正例黄金样本
│   ├── templates_70.json               # 70 套参数化主题色板（40 基础 + 30 全球名画/建筑/Top300企业精筛）与 OFL 字体库
│   ├── effects_60.json                 # 60 个 5 阶段带护栏随机特效（54 原生 + 6 GIF · 零 RGB 错位）
│   ├── effects_60.md                   # 60 个五段式智能抽签特效手册（原生 vs GIF 双轨标注）
│   ├── archetypes_12.md                # 12 种黄金版式 JSON Schema 与字数槽位上限
│   └── prompt_leak_blacklist.json      # 制作提示词穿帮拦截库与合规红线词典
└── examples/
    ├── requirement_card_sample.json    # 需求确认卡范例
    └── golden_blueprint_sample.json    # 12 版式标准蓝图 JSON 示范（Few-Shot）
```

---

## 许可协议 / License

Licensed under the [Apache License 2.0](./LICENSE).
