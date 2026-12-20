# PPT — No AI v2.0 统一 10 题一次性问卷与直出规则

## 核心执行协议（防空转）
1. **单回合一次性输出全部 10 题**：收到选题后不拆分多轮追问，也不提前读脚本/色板库，先从首句自动提取预填 Q1 后立即输出下方 10 题。
2. **极简回复 & 一键直出**：每题首项标 `(推荐默认)`；用户可简写如 `1:城市更新/林知行/建筑学院 2A 3C 4B 5B 6A 7C 8B 9A 10A`，或直接回 **`一键生成` / `全默认`**。
3. **出完 10 题立刻停手**：禁止再调任何工具，等待用户回复后进入 Stage 2 单行命令直出 `.pptx`。

---

## 统一 10 题标准问卷

- **Q1 · 基础信息包（已按首句预填，缺项一行补充或回默认）**
  - 主题（及副标题） / 汇报人或小组成员姓名 / 学校·学院·课程或单位 / 日期
- **Q2 (`scenario`) 汇报场景与受众**
  - `A. (推荐默认) 大学课程常规展示 / 期末大作业`
  - `B. 学术课题组会 / 文献精读`
  - `C. 开题 / 毕业论文答辩`
  - `D. 大创 / 挑战杯 / 商业路演`
  - `E. 党团思政 / 政务专题汇报`
  - `F. 英文学术 Seminar / 国际会议`
- **Q3 (`register`) 文稿腔调与语域**
  - `A. (推荐默认) 按 Q2 自动匹配`（详见 `register_profiles.md`）
  - `B. 严谨规范官话（cn-party-civic）`
  - `C. 深度学术思辨（cn-academic-group / cn-thesis-defense）`
  - `D. 金字塔结论先行（cn-biz-consulting / cn-comp-pitch）`
  - `E. 轻松通俗故事感（casual-creative）`
- **Q4 (`page_budget`) 页数规模与汇报时长**
  - `A. 精炼版 8–12 页（3–5 分钟，≥ 6 种版式）`
  - `B. (推荐默认) 标准版 14–18 页（8–10 分钟，≥ 8 种版式）`
  - `C. 深度版 20–26 页（12–15 分钟，≥ 10 种版式）`
- **Q5 (`style_family`) 视觉美学流派（10 大去 AI 味流派 × 7 套 = 70 套色板）**
  - `A. (推荐默认) 按学科智能精选`
  - `B. editorial-magazine` — Monocle / FT 鲑鱼纸 / 纽约客 / Kinfolk / Cereal（默认外框：`editorial_minimal`）
  - `C. swiss-modernism` — 苏黎世信号橙 / 巴塞尔克莱因蓝 / 包豪斯 / ETH 旗红（默认外框：`swiss_index`）
  - `D. architectural-monograph` — 安藤清水混凝土 / 卒姆托 / 斯卡帕 / 隈研吾（默认外框：`museum_placard`）
  - `E. eastern-epigraphy` — 北宋汝窑天青 / 敦煌赭石 / 西泠金石 / 京都和纸（默认外框：`vertical_rail`）
  - `F. keynote-industrial` — Dieter Rams 博朗灰 / 徕卡哑黑 / 深空钛灰 / 极星（默认外框：`bottom_ticker`）
  - `G. academic-prestige` — Nature / 牛津典藏蓝 / 剑桥暗红 / MIT / 柳叶刀 / IEEE（默认外框：`swiss_index`）
  - `H. cinema-documentary` — 柯达金胶片 / 国家地理 / 马格南银盐 / 电影青橙（默认外框：`full_bleed_cinema`）
  - `I. bold-poster-studio` — 焦黑烈焰橙 / 电光钴蓝 / 东京酸性柠黄 / 孔版珊瑚（默认外框：`full_bleed_cinema`）
  - `J. museum-botanical` — 邱园苔藓 / 大英博物羊皮 / 维米尔群青 / 维也纳分离派（默认外框：`museum_placard`）
  - `K. executive-consulting` — 战略深海蓝 / 日内瓦私行 / 华尔街松绿 / 伦敦董事会（默认外框：`bottom_ticker`）
- **Q6 (`palette_rhythm`) 全篇明暗与主色满铺节奏**
  - `A. (推荐默认) editorial_wave` — 约 60% 浅底 + 25% 深底 + 15% `hero` 主色满铺破章
  - `B. light_clean` — 约 85% 明亮浅底 + 15% `hero` 章节/宣言冲击页
  - `C. dark_keynote` — 约 85% 深邃暗场 + 15% `hero` 章节/宣言冲击页
  - `D. strict_light` — 100% 纯浅色（适合日间教室或打印）
  - `E. strict_dark` — 100% 纯深色（适合路演剧场大屏）
- **Q7 (`transition_preset` / `player`) 放映软件与转场导演流**
  - `A. (推荐默认) cinema_morph` — Keynote 级平滑全能王（含 Morph + 景深推进）
  - `B. ae_motion_graphics` — AE 动效宣传片（穿洞巨字 + 6 条色带 + 零停顿两段桥接）
  - `C. editorial_magazine` — 顶级纸刊画册（丝绸垂帘 + 双开书卷 + 单角翻页 + 拍立得）
  - `D. spatial_3d_stage` — 3D 空间展台（动态内容立方体 + 博物馆画廊 + 3D 翻牌）
  - `E. dramatic_theater` — 剧场大幕仪式（对开巨门 + 大幕 + 黑场收束，适合答辩/大演讲）
  - `F. restraint_exec` — 战略咨询与顶刊克制流（580ms 利落推镜 + 低噪高效率）
  - `G. WPS 兼容 (--player wps)` — 自动映射为全稳态原生转场（无 Morph 降级闪烁）
  - *(进阶可选：`tunnel_parallax` / `kinetic_swiss` / `liquid_art` / `tech_sci_fi`)*
- **Q8 (`editable_titles`) 标题字效与二次修改度**
  - `A. (推荐默认) 仅东方流派封面/卷轴启用书法艺术字 PNG，其余 100% 可改文本框`
  - `B. 全篇 100% 纯文本框（追加 --editable-titles）`
- **Q9 (`source_and_citation`) 内容来源与引注规范**
  - `A. (推荐默认) 主题精炼撰写 + GB/T 7714 规范引注与末页文献`
  - `B. 基于用户粘贴的论文 / 提纲 / 评分标准提炼`
  - `C. 英文学术引注（APA 7th / IEEE）`
  - `D. 简洁汇报（仅页脚来源，不单设文献页）`
- **Q10 (`extra_notes`) 特殊要求或额外交付（选填）**
  - `A. (推荐默认) 无，直接生成 .pptx`
  - `B. 自定义补充（必含案例、评分点、禁用词、指定 `--chrome` / `--cinema-bridges`、额外导出 HTML/PDF/讲稿/视频）`

---

## 快捷 CLI 映射速查
- Q5 → `--family <ID>`（旧名如 `eastern-civic` / `hardcore-tech` / `swiss-consulting` / `world-paintings-master` 均自动兼容）
- Q6 → `--palette-rhythm editorial_wave|light_clean|dark_keynote|strict_light|strict_dark`
- Q7 → `--transition-preset <预设ID>`（选 G 追加 `--player wps`；若需炸裂两段式章间转场加 `--cinema-bridges chapters`）
- Q8 → 选 B 追加 `--editable-titles`
- 可选外框覆写 → `--chrome auto|editorial_minimal|swiss_index|vertical_rail|bottom_ticker|museum_placard|full_bleed_cinema`
- 可选页内入场动画 → `--anim-mode auto|stagger|click|none`
