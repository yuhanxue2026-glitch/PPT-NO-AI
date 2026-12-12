---
name: ppt-no-ai
description: >-
  PPT — No AI: 当用户要求「做PPT / 生成PPT / 制作幻灯片 / 课程展示 / 组会汇报 / 毕业答辩 /
  路演PPT / 党建PPT / make slides / pptx」时必须使用此技能。不可用于普通闲聊、纯代码编写或非幻灯片任务。
  采用防空转两段式极速流程：Stage 1 零工具一次性输出 10 题选择题并立即停手等待回复；Stage 2 答完后单条命令
  全自动直出可编辑 16:9 .pptx（8 大语域 + 70 套名画/建筑/Top300企业色板 + 60 项原生/GIF特效，兼容 Office/WPS）。
metadata:
  license: Apache-2.0
  display_name: PPT — No AI
  compatible_agents: [antigravity, dsh, workbuddy, doubao-work, claude-code, codex]
---

# PPT — No AI (`ppt-no-ai`)

## 防空转熔断铁律（dsh / WorkBuddy / 豆包工作版必须严格遵守）
1. **Stage 1 禁止调用任何工具（0 Tool Calls）**：收到用户的一句话选题后，**严禁调用 `read_file`、`run_command`、搜索或任何工具**！直接用下方内置的 10 道题一次性回复用户（先预填 Q1），然后**立刻结束本轮对话**等待用户回答。
2. **严禁读取大文件（省 50,000+ Token）**：任何阶段都**不要读取** `scripts/*.py`、`scripts/*.ps1`、`references/templates_70.json`、`references/effects_60.json`、`references/effects_60.md`。特效与色板由 Python 自动抽选，AI 零思考开销。
3. **单行命令 + 零路径猜测**：Stage 2 必须把命令写成**一行**（**严禁使用 `\` 换行**，防 Windows PowerShell 报错空转）；脚本路径直接用本 `SKILL.md` 所在目录拼接 `scripts/ppt_no_ai_cli.py`。脚本内置自动依赖引导，直接用 `python` 或 `uv run` 均可运行。
4. **硬熔断（Circuit Breaker · 最多重试 1 次）**：`auto-build` 已内置 JSON 自愈、版式别名修复与超字数自动温和裁剪。只要返回 `"ok": true` 就**立刻停手交付 `.pptx`**；若连续 2 次命令报错，**立刻停手把报错原文发给用户**，严禁循环试错烧 Token。
5. **默认只交付 `.pptx`**：除非用户明确要求，否则绝不额外生成 HTML、PDF、独立讲稿文件或视频。

---

## Stage 1：零工具一次性输出 10 题（出完即停）
收到用户选题后，**不调用任何工具**，先从用户首句预填 Q1，直接输出以下 10 题并提示「可一次简写回复如 `2A 3C 5D`，或直接回 **`一键生成`** 全按默认直出」：

- **Q1 基础信息包（已按首句预填，缺项一行补齐或回默认）**：主题（及副标题）/ 汇报人或小组成员 / 学校·学院·课程或单位 / 日期
- **Q2 汇报场景**：`A.(推荐默认) 课程展示/期末作业` / `B. 课题组会` / `C. 开题/毕业答辩` / `D. 大创/路演` / `E. 党团思政` / `F. 英文 Seminar`
- **Q3 文稿腔调**：`A.(推荐默认) 按 Q2 自动匹配` / `B. 党建严谨官话` / `C. 学术思辨` / `D. 商业金字塔` / `E. 轻松通俗`
- **Q4 页数时长**：`A. 精炼 8–12 页(3–5min)` / `B.(推荐默认) 标准 14–18 页(8–10min)` / `C. 深度 20–26 页(12–15min)`
- **Q5 视觉色系（70 套）**：`A.(推荐默认) 按学科智能选` / `B. 世界名画高定` / `C. 世界建筑艺术` / `D. 顶级企业设计(劳力士/无印/徕卡/小米/华为/Figma)` / `E. 顶刊学术` / `F. 瑞士网格/莫兰迪`
- **Q6 明暗基调**：`A.(推荐默认) 昼夜交替` / `B. 全篇浅色` / `C. 全篇深色`
- **Q7 放映软件**：`A.(推荐默认) PowerPoint(含Morph+60特效)` / `B. WPS(全稳态原生+轻量GIF)`
- **Q8 标题可改度**：`A.(推荐默认) 封面艺术字PNG+正文全可改` / `B. 全篇100%纯文本框`
- **Q9 内容与引注**：`A.(推荐默认) 主题精炼撰写+GB/T 7714文献` / `B. 粘贴提纲/论文提炼` / `C. APA/IEEE英文规范` / `D. 简洁无文献页`
- **Q10 特殊要求**：`A.(推荐默认) 无，直接生成 .pptx` / `B. 自定义补充（必含案例/评分点/避讳/额外导出）`

> **STOP**：输出完上面 10 题后**立即结束本轮回复**，等待用户作答。

---

## Stage 2：答完一次直出 `.pptx`（仅 2 步，不停顿审稿）
用户回复答案（或说「一键生成」）后，严格只执行以下 2 步：

1. **生成蓝图 JSON**：仅按需读取本 Skill 目录下的 `references/archetypes_12.md`（若需特定官话/学术/英文语域再读 `references/register_profiles.md` 对应段落），在当前工作区直接写出 `slides_blueprint.json`（上屏短句精炼，口语讲稿写进每页 `notes`；严禁手算坐标；严禁正文写提示词）。
2. **执行单条单行 `auto-build` 命令**（将 `<SKILL_DIR>` 替换为本 `SKILL.md` 所在真实路径，**整条命令保持单行无换行**）：
   ```powershell
   python "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" auto-build --blueprint slides_blueprint.json --output presentation.pptx
   ```
   - 常用附加参数（直接拼在同一行末尾）：
     - Q5 选 B/C/D 时加 `--family world-paintings-master` / `world-architecture-art` / `top300-enterprise-design`
     - Q7 选 WPS 时加 `--player wps`
     - Q8 选纯文本框时加 `--editable-titles`
     - 豆包云端沙箱或无本地 PowerPoint 环境加 `--no-com`（Windows 本机若无 `python` 也可直接改用 `uv run --with python-pptx --with pillow python ...`）
3. 看到 JSON 返回 `"ok": true` 后，**立刻停止调用工具**，直接把 `.pptx` 路径交给用户。

## Optional Commands（仅当用户明确提出时才调用，同样单行执行）
- 单页热更新：`python "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" patch-slide --pptx presentation.pptx --blueprint slides_blueprint.json --slide 5 --output presentation.pptx`
- 省流查看模板/特效：`python "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" list-templates --compact --output tpls.json` 或 `list-effects --delivery gif --compact --output effs.json`
- 联网抓可商用图（内置 1s/次 限流 + 429 重试）：`python "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" fetch-media --query "modern architecture" --limit 5 --output media.json`
- 额外导出 HTML/讲稿/PDF/视频：`python "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" export-deliverables --pptx presentation.pptx --blueprint slides_blueprint.json --formats html,script,pdf --output export.json`
