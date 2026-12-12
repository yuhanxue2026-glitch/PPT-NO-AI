---
name: ppt-no-ai
description: >-
  PPT — No AI: 当用户要求「做PPT / 生成PPT / 制作幻灯片 / 课程展示 / 组会汇报 / 毕业答辩 /
  路演PPT / 党建PPT / make slides / pptx」时必须使用此技能。不可用于普通闲聊、纯代码编写或非幻灯片任务。
  采用防空转两段式极速流程：Stage 1 零额外探索一次性输出 10 题选择题并立即停手等待回复；Stage 2
  答完后单条命令全自动直出可编辑 16:9 .pptx（8 大语域 + 70 套高定色板 + 60 项装饰/转场/GIF/时间轴特效，兼容 Office/WPS）。
metadata:
  license: Apache-2.0
  display_name: PPT — No AI
  compatible_agents: [antigravity, dsh, workbuddy, doubao-work, claude-code, codex]
---

# PPT — No AI (`ppt-no-ai`)

## 防空转与可靠性铁律（dsh / WorkBuddy / 豆包工作版必读）
1. **Stage 1 零额外探索**：技能已加载且用户尚未作答 10 道选择题前，**禁止调用 `read_file`、代码检索或搜索**。直接用下方内置 10 题（先按首句预填 Q1）一次性回复用户，然后**立即结束本轮回合**等待作答。
2. **禁止裸读 90KB 源码与全量色板/特效库**：严禁读取 `scripts/*.py`、`scripts/*.ps1`、`references/templates_70.json`、`references/effects_60.json`。排查环境或成稿异常时，**改用 `doctor` / `debug` 子命令**输出结构化诊断 JSON。
3. **Windows 优先 `uv run`，且命令必须单行无 `\` 折行**：Windows 裸 `python` 常指向空的 WindowsApps Store 占位存根；Windows 下固定用 `uv run --with python-pptx --with pillow python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" ...`（云端纯 Python 沙箱可用 `python`）。若受限沙箱 ACL 阻挡中文路径或无 PowerPoint COM，追加 `--no-com --workdir <ASCII路径>`。
4. **熔断区分「同类报错」与「正常修订」**：同一报错重试最多 **2 次**（超 2 次立刻停手汇报原文）；因审图或用户反馈主动改写蓝图重新编译**不计入**熔断。
5. **不静默截断，先视觉巡检再交付**：短标题/印章超字数时 `auto-build` 会精准报错而非静默裁剪；`qa_passed: true` 后若生成了 `rendered_dir` PNG，**先抽看封面/关键页确认无空图框与视觉瑕疵**，再把 `.pptx` 交给用户。除非明确要求，不额外生成 HTML/PDF/讲稿/视频。
6. **中国大陆网络受限时的自主找图规则（防死循环）**：需要实拍图时最多调用 1 次 `fetch-media`；若返回 `ssl_error` / `timeout` / `network_error` 或空列表，**严禁重复重试 `fetch-media`**。若当前模型自带联网搜索或浏览器能力，**立即改由模型自己从互联网搜索大陆可直连的高清横屏图片**（优先官方机构/高校公开图、Bing/Pixabay/无版权图源；严禁抓取带平台水印图片及无审图号的地图、国徽国旗），下载至 `.ppt-no-ai/media/` 并在 `.ppt-no-ai/media.json` 记录 `local_path` 与简短 `attribution`（或填入蓝图 `image_path`），`auto-build --media .ppt-no-ai/media.json` 会自动压缩尺寸防臃肿；若环境完全断网，直接免图走纯色版式+程序化底纹出稿。

---

## Stage 1：一次性输出 10 题（出完即停）
先从用户首句预填 Q1，直接输出以下 10 题并提示「可一次简写回复如 `2A 3C 5E`，或直接回 **`一键生成`** 全按默认直出」：

- **Q1 基础信息包（已按首句预填，缺项一行补齐或回默认）**：主题（及副标题）/ 汇报人或小组成员 / 学校·学院·课程或单位 / 日期
- **Q2 汇报场景**：`A.(推荐默认) 课程展示/期末作业` / `B. 课题组会` / `C. 开题/毕业答辩` / `D. 大创/路演` / `E. 党团思政` / `F. 英文 Seminar`
- **Q3 文稿腔调**：`A.(推荐默认) 按 Q2 自动匹配` / `B. 党建严谨官话` / `C. 学术思辨` / `D. 商业金字塔` / `E. 轻松通俗`
- **Q4 页数时长**：`A. 精炼 8–12 页(3–5min)` / `B.(推荐默认) 标准 14–18 页(8–10min)` / `C. 深度 20–26 页(12–15min)`
- **Q5 视觉色系（70 套）**：`A.(推荐默认) 按学科智能选` / `B. 世界名画高定` / `C. 世界建筑艺术` / `D. 顶级企业设计(劳力士/无印/徕卡/小米/华为/Figma)` / `E. 顶刊学术` / `F. 极简/纪实/先锋(瑞士/莫兰迪/纪实画册)`
- **Q6 明暗基调**：`A.(推荐默认) 昼夜交替` / `B. 全篇浅色` / `C. 全篇深色`
- **Q7 放映软件**：`A.(推荐默认) PowerPoint(含Morph+60特效)` / `B. WPS(全稳态原生+轻量GIF)`
- **Q8 标题可改度**：`A.(推荐默认) 封面艺术字PNG+正文全可改` / `B. 全篇100%纯文本框`
- **Q9 内容与引注**：`A.(推荐默认) 主题精炼撰写+GB/T 7714文献` / `B. 粘贴提纲/论文提炼` / `C. APA/IEEE英文规范` / `D. 简洁无文献页`
- **Q10 特殊要求**：`A.(推荐默认) 无，直接生成 .pptx` / `B. 自定义补充（必含案例/评分点/避讳/额外导出）`

> **STOP**：输出完上面 10 题后**立即结束本轮回复**，等待用户作答。

---

## Stage 2：答完一次直出 `.pptx`
1. **生成蓝图 JSON**：仅按需读取 `<SKILL_DIR>/references/archetypes_12.md`（若需特定官话/学术/英文语域再读 `references/register_profiles.md` 对应段落），在工作区写出 `slides_blueprint.json`（上屏短句严守字数上限，口语讲稿入每页 `notes`）。
2. **可选预检环境**：首次在新机器运行不确定 Python/Office/ACL 时，先单行跑 `doctor`：
   ```powershell
   uv run --with python-pptx --with pillow python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" doctor
   ```
3. **执行单行 `auto-build`**（不覆盖原 `slides_blueprint.json`，中间资产全部隔离在 `.ppt-no-ai/` 下）：
   ```powershell
   uv run --with python-pptx --with pillow python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" auto-build --blueprint slides_blueprint.json --output presentation.pptx
   ```
   - **Q5 `--family` 显式映射**（拼在同一行末尾）：
     - `A` 不传或按学科；`B -> --family world-paintings-master`；`C -> --family world-architecture-art`；`D -> --family top300-enterprise-design`；`E -> --family academic-journal`；`F -> --family swiss-consulting`（或 `avant-youth` / `documentary-field`）
   - **常用扩展参数**：`--player wps` / `--editable-titles` / `--no-com` / `--media media.json` / `--task-id <会话ID>`（Team 并发隔离）/ `--transition auto|morph|fade|mixed`（不传 `--seed` 时每次自动真随机抽换特效与同系列配色；仅需复现时才传 `--seed <整数>`）。
4. **交付前抽查**：提示用户「**GIF 动效需在 PowerPoint/WPS 放映模式查看，编辑态仅显示首帧**」。

## Optional Diagnostic & Utility Commands（均须单行执行）
- 排查环境：`uv run --with python-pptx --with pillow python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" doctor --network`
- 免读源码查成稿结构：`uv run --with python-pptx --with pillow python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" debug --pptx presentation.pptx`
- 单页热更新：`uv run --with python-pptx --with pillow python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" patch-slide --pptx presentation.pptx --blueprint slides_blueprint.json --slide 5 --output presentation.pptx`
- 抓可商用图（失败则改由模型自带联网搜图或免图出稿）：`uv run --with python-pptx --with pillow python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" fetch-media --query "university library" --limit 4 --output .ppt-no-ai/media.json`
- 只读校验蓝图：`uv run --with python-pptx --with pillow python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" validate-blueprint --blueprint slides_blueprint.json --output .ppt-no-ai/validate.json`
- 额外导出 HTML/讲稿/PDF/视频：`uv run --with python-pptx --with pillow --with imageio-ffmpeg python -B "<SKILL_DIR>/scripts/ppt_no_ai_cli.py" export-deliverables --pptx presentation.pptx --blueprint slides_blueprint.json --formats html,script,pdf --output .ppt-no-ai/export.json`
