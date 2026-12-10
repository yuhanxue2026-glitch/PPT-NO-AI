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

## Token Budget Guardrails (MUST FOLLOW)
1. **NEVER `read_file` these large machine/script files** (saves ~45,000 tokens): `scripts/*.py`, `scripts/*.ps1`, `references/templates_40.json`, `references/effects_42.json`, `references/effects_42.md`. Always query them via CLI `--compact`.
2. **Lazy-load per Gate**:
   - Gate 1: If user says「一键生成」, skip reading `references/question_banks.md` and run `init-card` directly.
   - Gate 2: Read ONLY the single matching register in `references/register_profiles.md`.
   - Gate 3: Run `list-templates --compact` and `list-effects --compact`; never dump full JSON catalogs into chat.
   - Gate 4: Read `references/archetypes_12.md`; only open `examples/golden_blueprint_sample.json` if `validate-blueprint` reports errors.

## Overview
将「一句话选题」转化为去 AI 味、文风地道、排版零溢出且兼容 PowerPoint（`!!Morph`）与 WPS 的高定大学生演示文稿。核心壁垒：**先懂需求 → 先定文稿 → 零坐标确定性编译**，让 MiniMax / 豆包 / DeepSeek / Kimi 与海外旗舰模型稳定产出同级成品。

## Dependencies
- 必备：`uv`（自动运行 `python-pptx` / `pillow` / `imageio-ffmpeg`，零手动配环境）。
- 可选：`frontend-slides`、`generative_ui`、`tavily-search`；Windows + PowerPoint 解锁 COM 实测边界与 60fps 视频直出，macOS/Linux 自动切纯 Python 几何质检。

## Quick Start (Strict 5-Gate State Machine)
1. **Gate 1 需求锁定**：从一句话预填已知项，请用户选模式（简单 8 题/2 轮 · 详细 15 题/3 轮 · 定制 28 题/5 轮 · 随时「一键生成」），每轮仅问 4–5 道带 `(推荐默认)` 的选择题 → 运行 `init-card` 写入 `workspace/requirement_card.json`。
2. **Gate 2 双轨文稿与【定稿关卡】**：按 `register_profiles.md` 对应语域起草「上屏精简短句 + 200字/分逐字讲稿 + 评分点核对表」写入 `workspace/manuscript_draft.md`。**强制停下等用户确认定稿**再锁 `workspace/manuscript_locked.json`；未定稿严禁配图或建 PPT。
3. **Gate 3 选模、特效与合规配图**：用 `list-templates --compact` 选模板、`list-effects --compact` 选特效套餐（`editorial-east` / `cyber-tech` / `cinematic` / `interactive-lab` / `wps-safe`），用 `fetch-media` 抓可商用高清实拍（自动画质过滤 + 拦截地图/徽标红线 + 自动采集 `Image Credits`）。
4. **Gate 4 确定性编译（严禁手算坐标）**：按 `archetypes_12.md` 将定稿填入 `workspace/slides_blueprint.json` → 跑 `validate-blueprint --auto-fix` 至 `valid: true` → 跑 `build-pptx`（支持 `editable_titles: true` 全可编辑标题，自动锁定 `<a:ea>` 中文字体与微调留白）。
5. **Gate 5 质检、单页热改与多形态交付**：跑 `audit-pptx` 确保 `overflow_count=0`、`leak_hits=0`、`missing_ea_font_count=0`；局部改动用 `patch-slide --slide N`；按需 `export-deliverables` 导出 `html,script,pdf,video_16x9,video_9x16`。

## Utility Scripts (Always use `uv run`, replace `<SKILL_DIR>`)
```bash
# 1. 初始化需求卡
uv run python <SKILL_DIR>/scripts/ppt_no_ai_cli.py init-card --input workspace/req_input.json --output workspace/requirement_card.json
# 2. 省流检索模板 & 42 炫技特效（必加 --compact）
uv run python <SKILL_DIR>/scripts/ppt_no_ai_cli.py list-templates --discipline civic --compact --output workspace/tpls.json
uv run python <SKILL_DIR>/scripts/ppt_no_ai_cli.py list-effects --compact --output workspace/effs.json
# 3. 限流抓可商用高清实拍
uv run --with pillow python <SKILL_DIR>/scripts/ppt_no_ai_cli.py fetch-media --query "modern bridge china" --limit 5 --output workspace/media.json
# 4. 蓝图自愈与槽位校验
uv run python <SKILL_DIR>/scripts/ppt_no_ai_cli.py validate-blueprint --blueprint workspace/slides_blueprint.json --requirement workspace/requirement_card.json --auto-fix --output workspace/val.json
# 5. 编译 PPTX / 单页热改 / 6 维质检 / 多形态导出
uv run --with python-pptx --with pillow python <SKILL_DIR>/scripts/ppt_no_ai_cli.py build-pptx --blueprint workspace/slides_blueprint.json --requirement workspace/requirement_card.json --output workspace/presentation.pptx
uv run --with python-pptx --with pillow python <SKILL_DIR>/scripts/ppt_no_ai_cli.py patch-slide --pptx workspace/presentation.pptx --blueprint workspace/slides_blueprint.json --slide 5 --output workspace/presentation.pptx
uv run --with python-pptx python <SKILL_DIR>/scripts/ppt_no_ai_cli.py audit-pptx --pptx workspace/presentation.pptx --blueprint workspace/slides_blueprint.json --requirement workspace/requirement_card.json --output workspace/audit.json
uv run --with python-pptx --with pillow --with imageio-ffmpeg python <SKILL_DIR>/scripts/ppt_no_ai_cli.py export-deliverables --pptx workspace/presentation.pptx --blueprint workspace/slides_blueprint.json --formats html,script --output workspace/export.json
```

## Rate Limiting
- `fetch-media` 通过 `time.monotonic()` + 文件锁强制 `≥ 1.0s/次` 节流；遇 HTTP 429 抛 `RateLimitError` 并指数退避重试 3 次。

## Common Mistakes
1. **一次性读取所有 `references/` 或 `scripts/`**：白白消耗 4.5 万+ token，必须遵守顶部省流铁律。
2. **跳过 Gate 2 定稿直接出 PPT**：文风不对导致整稿返工。
3. **正文混入制作提示词**（如 `平滑切换`、`按一下`、`折扇接力`）或手算像素坐标导致超框。
