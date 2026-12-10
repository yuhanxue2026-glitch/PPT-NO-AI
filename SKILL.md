---
name: ppt-no-ai
description: >-
  PPT — No AI: Turn a single sentence into diverse, high-craft university slides
  (.pptx, 1920x1080 HTML, PDF handout, speaker script, and optional 60fps 16:9 /
  9:16 social showcase video). Enforces 3-mode intake (8/15/28 questions with
  1-click fast-track), 8 cultural/academic register profiles with mandatory
  manuscript sign-off, 40 parameterized OFL-font templates, 42 curated YouTube/web
  showstopper effects with WPS fallbacks, commercial-safe photography with compliance
  guardrails, deterministic layout compilation engineered for MiniMax/Doubao/DeepSeek/Kimi
  parity, and 6-dimension automated auditing.
metadata:
  license: Apache-2.0
  display_name: PPT — No AI
---

# PPT — No AI (`ppt-no-ai`)

## Overview
将「一句话选题」转化为去 AI 模板味、文风地道、排版零溢出、图片合规可商用且同时兼容 Microsoft PowerPoint（含原生 `!!Morph` 平滑切换）与 WPS Office 的高质量大学生演示文稿。

核心工程壁垒：**「先懂需求 → 先定文稿 → 最后确定性编译视觉」**。通过声明式 12 版式槽位 JSON、字数上限自愈器与程序端画质硬过滤，让 **MiniMax、豆包（Doubao）、DeepSeek、Kimi** 等模型稳定产出媲美海外旗舰模型的成品。

## Dependencies
- **`frontend-slides`**（推荐）：复用其 `1920×1080` 固定 16:9 舞台缩放与反 AI 庸俗化设计规范。
- **`generative_ui`**（推荐）：支持聊天内联 UI 时用紧凑卡片呈现分轮选择题与风格对照（无内联 UI 的客户端自动降级为编号纯文本）。
- **`tavily-search`**（可选）：优先核查统计公报、政策文件原文与学术文献；未安装时使用内置搜索工具。
- **运行环境**：`uv`（执行 Python CLI 脚本，无需手动配环境）；Windows + Microsoft PowerPoint 2019/365 解锁 COM 实测边界、成组动画注入与 60fps 视频直出；macOS/Linux 自动切换纯 Python 编译与几何测宽兜底。

## Quick Start (Strict 5-Gate State Machine，严禁跳步)

### Gate 1：三档智能访谈与《需求确认卡》锁定
1. 先从用户的一句话中自动提取已知要素（学科、页数、语气、受众等）预填，只问缺失项；读取 `references/question_banks.md`。
2. 请用户选择提问深度（每轮仅展示 **4–5 道选择题**，每题首项标 `(推荐默认)`）：
   - **简单模式（8 题，2 轮）** / **详细模式（15 题，3 轮）** / **定制模式（28 题，5 轮）**。
   - **随时一键生成**：任何轮次只要用户输入「一键生成 / 剩下的你定 / 默认」，立即用智能推荐值补齐剩余字段。
3. 收集完毕后调用 `init-card` 生成 `workspace/requirement_card.json`，若无此文件严禁进入 Gate 2。

### Gate 2：8 大语域双轨文稿起草与【定稿关卡】
1. 读取 `references/register_profiles.md` 中对应的语域规范与正反黄金示范（涵盖：中国党建/思政官话、学术组会、毕业答辩、课程汇报、大创路演、商业咨询、英文学术、东亚学会）。
2. 起草**双轨文稿**并保存为 `workspace/manuscript_draft.md`：
   - **上屏短句**：严格受限于 `references/archetypes_12.md` 规定的字数上限（标题、要点不超限）。
   - **逐字讲稿**：按约 **200 字/分钟** 配速写入，含小组分工与翻页节点。
   - 若用户提供了评分标准，文末附《评分点覆盖核对表》。
3. **强制停下等待用户确认定稿**；用户同意后将锁定稿写入 `workspace/manuscript_locked.json`。**未定稿前严禁下载配图或生成 PPT。**

### Gate 3：40 套模板择款、42 个炫技特效组合与可商用自动配图
1. 调用 `list-templates` 从 `references/templates_40.json`（8 大场景族 × 5 变体，全套 OFL 免费商用字体）匹配 3 套候选模板请用户拍板（或直接按推荐默认款执行）。
2. 按需调用 `list-effects` 从 `references/effects_42.json` / `references/effects_42.md` 选择高阶炫技特效包（如 `editorial-east` / `cyber-tech` / `cinematic` / `interactive-lab` / `wps-safe`），单页主特效克制在 1–2 个且自动提供 WPS 兼容降级。
3. 调用 `fetch-media` 联网检索实拍大图（默认免 Key 的 Openverse + Wikimedia Commons；若环境配置了 `PEXELS_API_KEY` / `UNSPLASH_ACCESS_KEY` 自动激活）：
   - Python 自动过滤低分辨率（`<1200px`）与模糊/图标废图（保护纯文本 API 模型）。
   - 若当前 Agent 支持读图工具，再人工核验一次画面主体契合度。
   - **中国语境红线**：禁止自动配含国界/省界的地图图，禁止对国旗国徽党徽做波形裁切或遮挡。

### Gate 4：跨模型确定性排版编译（Zero Coordinate Guessing）
1. **模型严禁手算 `x/y/w/h` 像素坐标或手写复杂 OpenXML**。参照 `examples/golden_blueprint_sample.json` 将定稿文稿填入 12 种版式槽位，写为 `workspace/slides_blueprint.json`。
2. 运行 `validate-blueprint --auto-fix` 校验字数槽位、评分点覆盖与 JSON 语法；若有超限字段，仅压缩报错页字段后复验至 `valid: true`。
3. 运行 `build-pptx` 编译原生 `16:9` 可编辑 `.pptx`（艺术字自动转 2× 透明 PNG 杜绝缺字跑版；Office 模式开启 `!!Morph` 与顺序推演，WPS 模式自动切换稳态动画；逐字讲稿入备注；末页自动附可商用图片 `Image Credits` 署名栏）。

### Gate 5：6 维质检闭环、单页热修改与多形态交付
1. 运行 `audit-pptx` 完成 6 维实机/几何质检：**防超框挤压**、**0 提示词穿帮**、**引注↔文献表一致**、**术语错别字**、**后排字号与对比度下限**、**WPS 动画兼容**；存在溢出或穿帮必须修正后重跑至归零。
2. 局部修改使用 `patch-slide --slide N`，无需重建整份文件。
3. 按需运行 `export-deliverables` 输出 `.pptx`、`.pdf` 讲义、离线 `.html`、分成员讲稿 `.md` 或 `60fps` 横屏 `16:9` / 抖音 `9:16` `.mp4`。

## Utility Scripts (Always use `uv run`)

> 将 `<SKILL_DIR>` 替换为当前 Skill 安装目录（无需任何硬编码路径）。

```bash
# 1. 初始化并持久化需求确认卡 JSON
uv run python <SKILL_DIR>/scripts/ppt_no_ai_cli.py init-card \
  --input workspace/req_input.json --output workspace/requirement_card.json

# 2. 按学科/明暗筛选 40 套参数化模板并可选导出画廊预览图
uv run --with pillow python <SKILL_DIR>/scripts/ppt_no_ai_cli.py list-templates \
  --discipline civic --output workspace/templates_filtered.json

# 2b. 检索 42 个 YouTube/设计界炫技特效并生成 6x7 可视化预览图
uv run --with pillow python <SKILL_DIR>/scripts/ppt_no_ai_cli.py list-effects \
  --gallery-out workspace/effects_42_gallery.png --output workspace/effects_all.json

# 3. 限流检索可商用高清实拍（自动画质过滤 + 地图红线拦截 + 版权署名采集）
uv run --with pillow python <SKILL_DIR>/scripts/ppt_no_ai_cli.py fetch-media \
  --query "modern bridge mountain china" --limit 5 --output workspace/media_manifest.json

# 4. 蓝图语法自愈与 12 版式字数槽位校验（保障国产大模型 0 超框）
uv run python <SKILL_DIR>/scripts/ppt_no_ai_cli.py validate-blueprint \
  --blueprint workspace/slides_blueprint.json --requirement workspace/requirement_card.json \
  --auto-fix --output workspace/validation_report.json

# 5. 编译原生 16:9 可编辑 PPTX
uv run --with python-pptx --with pillow python <SKILL_DIR>/scripts/ppt_no_ai_cli.py build-pptx \
  --blueprint workspace/slides_blueprint.json --requirement workspace/requirement_card.json \
  --output workspace/presentation.pptx

# 6. 单页局部热更新
uv run --with python-pptx --with pillow python <SKILL_DIR>/scripts/ppt_no_ai_cli.py patch-slide \
  --pptx workspace/presentation.pptx --blueprint workspace/slides_blueprint.json \
  --slide 5 --output workspace/presentation.pptx

# 7. 6 维实机/几何质检闭环
uv run --with python-pptx python <SKILL_DIR>/scripts/ppt_no_ai_cli.py audit-pptx \
  --pptx workspace/presentation.pptx --blueprint workspace/slides_blueprint.json \
  --requirement workspace/requirement_card.json --output workspace/audit_report.json

# 8. 导出多形态交付物（html / pdf / script / video_16x9 / video_9x16）
uv run --with python-pptx --with pillow --with imageio-ffmpeg \
  python <SKILL_DIR>/scripts/ppt_no_ai_cli.py export-deliverables \
  --pptx workspace/presentation.pptx --blueprint workspace/slides_blueprint.json \
  --formats html,script --output workspace/deliverables_manifest.json
```

## Rate Limiting
- `fetch-media` 访问 Wikimedia Commons、Openverse、Pexels、Unsplash 时，通过 `time.monotonic()` 与系统临时目录文件锁强制执行 **≥ 1.0 秒/次** 请求节流。
- 遇到 `HTTP 429` 立即抛出 `RateLimitError` 并按指数退避（1s → 2s → 4s）重试最多 3 次；非重试客户端错误打印响应体前 1000 字符帮助自修正检索词。

## Common Mistakes
1. **绕过【定稿关卡】直接出 PPT**：文风未对（如把党建汇报写成散文，或把组会写成广告）导致整稿返工。必须先锁 `manuscript_locked.json`。
2. **模型手算坐标或生成超长段上屏**：严禁自己写形状位置；单页要点只放短句，长段落全部移进 `notes`（逐字讲稿）。
3. **页面正文出现制作提示词**：严禁正文中出现 `平滑切换`、`按一下`、`折扇接力`、`拒绝套话` 等词（完整清单见 `references/prompt_leak_blacklist.json`）。
4. **误用系统缺失字体或损坏 GIF 头**：标题/正文默认采用可免费商用字体并将艺术大字烘培为透明 PNG；循环 GIF 必须使用内置块级编码器。
