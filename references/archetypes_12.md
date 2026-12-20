# 12 种经典版式轻量兼容索引（v1 → v2.0 导览）

> [!IMPORTANT]
> **PPT — No AI 已升级至 v2.0（共 28 套无框大留白高定版式）！**
> 生成新蓝图前，请优先查阅完整规范：[`references/archetypes_28.md`](./archetypes_28.md)。
> 以下 12 套原 v1 经典版式在 v2.0 中 **100% 向下兼容**，且全部完成了去方格、大留白、双轨字体与 Morph 锚点升级。

## v1 经典 12 版式速查表（权重：全角=2，半角=1）

| # | `archetype` | 中文名称 | 所属大类 | v2.0 核心升级 |
|---|---|---|---|---|
| 1 | `cover_cutout` | 居中艺术封面 | 开篇 | 仅东方流派启书法PNG，其余原生可改大字 + `!!morph_hero_panel` 锚点 |
| 2 | `scroll_timeline` | 三阶段演进时间轴/卷轴 | 框架 | 东方流派渲染宣纸卷轴；现代流派自动切换极简无框横轴 |
| 3 | `split_compare` | 左右叙事+KPI对比页 | 叙事 | 无框开放 KPI + 缺图时自动渲染建筑感 `Before → After` 对照面 |
| 4 | `spotlight_steps` | 全屏聚光灯漫游页 | 叙事 | 暗场全景 + `!!spot_veil` / `!!spot_ring` 跨页 Morph 跳亮 |
| 5 | `wave_bridge` | 双面承转枢纽页 | 开篇 | 新增 `split_style: "panel" \| "diagonal" \| "minimal"` 与 `hero` 反转 |
| 6 | `fan_overview` | 折扇多卡片启幕页 | 数据 | 恢复巨幅半透明 `ghost_word` 水印 + `!!fan1..4` 锚点 |
| 7 | `fan_chart_relay` | 双曲线图+折扇接力页 | 数据 | 2× 超采样透明 RGBA 双曲线图 + 左竖条无框结论 |
| 8 | `polaroid_stack` | 画册/拍立得案例矩阵 | 叙事 | 严肃流派默认 `clean_grid` 无倾角画廊，创意流派支持 `angled_archive` |
| 9 | `three_pillars` | 三栏开放核心观点页 | 叙事 | 默认无边框开放栏 + 巨号 `01/02/03`；仅 `card_style: "framed"` 才加框 |
| 10 | `timeline_sequence` | 多阶段交互联动推演页 | 框架 | 完整保留 `p14_s0_*..p14_s5_*` COM 命名 + 升级同心圆刻度表盘 |
| 11 | `gif_ending` | 电影级封底/致谢页 | 收束 | 默认 100% 可编辑纯矢量封底；仅显式激活 `41`/`59` 才生成 GIF |
| 12 | `references_grid` | 规范参考文献与图源页 | 收束 | 超过 7 条自动切优雅双栏，最多容纳 14 条含 `[图源]` |

## v2.0 新增的 16 套王牌版式（详见 `archetypes_28.md`）
- **开篇/破章**：`cover_editorial_split`、`cover_bold_poster`、`section_hero`
- **叙事/对比**：`bento_grid`（限 ≤1 页/3 格）、`big_statement`、`editorial_gallery`、`versus_matrix`
- **数据/表格**：`kpi_dashboard`、`bar_ranking_chart`、`donut_breakdown`、`data_table_clean`
- **框架/流程**：`process_chevron`、`quadrant_matrix`、`layered_architecture`、`cycle_flywheel`
- **收束/行动**：`summary_takeaways`
