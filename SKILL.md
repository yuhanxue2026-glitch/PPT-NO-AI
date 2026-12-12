---
name: ppt-no-ai
description: >-
  PPT — No AI: Turn a single sentence into diverse, high-craft university .pptx
  presentations. Runs a unified 10-question one-shot multiple-choice intake (with Q1
  consolidating all basic metadata and 1-click default fast-track), then automatically
  compiles end-to-end into an editable 16:9 .pptx in one shot using 8 cultural/academic
  registers, 70 OFL-font templates (including 30 curated palettes from World Paintings,
  World Architecture & Global Top 300 Enterprises), 60 5-stage auto-drawn effects
  (54 native PPT/mask + 6 lightweight GIF loops, WPS-safe), and 6-dimension auditing.
metadata:
  license: Apache-2.0
  display_name: PPT — No AI
---

# PPT — No AI (`ppt-no-ai`)

## Token & Anti-Loop Guardrails (MUST FOLLOW)
1. **NEVER `read_file` these large files** (saves ~50,000 tokens): `scripts/*.py`, `scripts/*.ps1`, `references/templates_70.json`, `references/effects_60.json`, `references/effects_60.md`.
2. **Do NOT waste tokens picking animations/effects**: Python `auto-build` automatically draws 1–2 guarded effects from the **60-effect 5-stage pools** (Opening → Setup → Development → Climax → Ending; 54 native PPT/mask effects + 6 pure procedural GIF loops, rich in fine-art & painting styles, 0 RGB glitch).
3. **Stop cleanly when waiting for user answers**: After outputting multiple-choice questions, **STOP calling any tools immediately and end your turn** so the user can reply.
4. **Only output `.pptx` by default**: Do NOT generate HTML, PDF, speaker script files, or videos unless explicitly requested.

## Overview
将「一句话选题」转化为去 AI 模板味、文风地道、排版零溢出且兼容 PowerPoint（`!!Morph`）与 WPS 的高定大学生 `.pptx`。核心流程：**做完选择题 → 一路自动出到结尾，只交付 `.pptx`**。

## Dependencies
- 必备：`uv`（自动运行 `python-pptx` / `pillow`，无需手动配环境）。
- Windows + PowerPoint 自动启用 COM 实测边界；macOS/Linux 自动切换纯 Python 几何质检。

## Workflow (2-Stage Fast Pipeline)

### Stage 1：统一 10 题一次性问卷（出完即停，严禁跳步）
1. 读取 `references/question_banks.md`，先从用户一句话中预填 **Q1 基础信息包**（题目、汇报人/小组成员、学院课程、日期），**一次性输出全部 10 道选择题**（每题首项标 `(推荐默认)`）。
2. 若用户回复「一键生成 / 全默认」，立刻用智能默认值补齐全部 10 题进入 Stage 2。
3. **一次性出完 10 道题后，立即结束本轮回复等待用户作答（严禁继续调工具）。**

### Stage 2：答完选择题 → 一路全自动直出 `.pptx`（不再停顿审稿）
用户完成选择题后，**不再停下来确认文稿**，直接一口气执行到底：
1. 仅读取 `references/register_profiles.md` 中匹配的 **1 个语域** 与 `references/archetypes_12.md`，直接生成完整 `workspace/slides_blueprint.json`（上屏精炼短句严守字数上限，讲稿直接写入每页 `notes` 备注栏；严禁手算坐标；严禁正文混入提示词）。
2. **仅调用 1 条合体命令 `auto-build`**（内部自动选模/特效、JSON 自愈校验、编译 `.pptx`、6 维质检并锁定 `<a:ea>` 中文字体与微调留白）：
   ```bash
   uv run --with python-pptx --with pillow python <SKILL_DIR>/scripts/ppt_no_ai_cli.py auto-build \
     --blueprint workspace/slides_blueprint.json --output workspace/presentation.pptx
   ```
   - 如用户 Q5 选了特定色系加 `--family world-paintings-master|world-architecture-art|top300-enterprise-design`；如选 WPS 放映加 `--player wps`；如要封面/章节大字也纯文本框可编辑加 `--editable-titles`。
   - 若 `auto-build` 报超字数错误，仅压缩报错页字段并重跑 1 次至 `"ok": true`。
3. 直接交付 `.pptx` 文件路径即可。后续若用户要改某页，用 `patch-slide --slide N` 单页热更新。

## Optional Utility Commands (Only When Explicitly Requested)
```bash
# 局部单页热更新
uv run --with python-pptx --with pillow python <SKILL_DIR>/scripts/ppt_no_ai_cli.py patch-slide \
  --pptx workspace/presentation.pptx --blueprint workspace/slides_blueprint.json --slide 5 --output workspace/presentation.pptx
# 省流查看 70 模板(支持 --family world-paintings-master|world-architecture-art|top300-enterprise-design) / 60 特效 / 抓图 / 额外导出
uv run python <SKILL_DIR>/scripts/ppt_no_ai_cli.py list-templates --discipline civic --compact --output workspace/tpls.json
uv run python <SKILL_DIR>/scripts/ppt_no_ai_cli.py list-effects --compact --output workspace/effs.json
uv run --with pillow python <SKILL_DIR>/scripts/ppt_no_ai_cli.py fetch-media --query "modern bridge china" --limit 5 --output workspace/media.json
uv run --with python-pptx --with pillow --with imageio-ffmpeg python <SKILL_DIR>/scripts/ppt_no_ai_cli.py export-deliverables \
  --pptx workspace/presentation.pptx --blueprint workspace/slides_blueprint.json --formats html,script,pdf --output workspace/export.json
```

## Rate Limiting
- `fetch-media` 通过 `time.monotonic()` + 文件锁强制 `≥ 1.0s/次` 节流；遇 HTTP 429 抛 `RateLimitError` 并指数退避重试 3 次。

## Common Mistakes
1. **读完大文件导致吃 Token**：严禁读取 `scripts/*.py` 与全量 `templates_70.json` / `effects_60.json`。
2. **出完选择题后继续空转调工具**：每轮提问后必须立刻结束回合等用户回复。
3. **答完选择题还停下来审文稿或额外导出 HTML/讲稿文件**：答完选择题直接 `auto-build` 只出 `.pptx`。
