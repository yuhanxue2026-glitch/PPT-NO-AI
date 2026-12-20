# PPT — No AI v2.0 转场导演流、AE Morph 魔法与桥接指南

> 数据源：`references/transitions_catalog.json`（`schema_version: 2.0.0`）
> **架构总览**：**65 种四代原生 OOXML 转场** + **24 种 AE 级 Morph 魔法** + **5 套 `advTm="0"` 零停顿两段桥接连招** + **8 种页内动画** + **10 套导演镜头编排流**。
> **黑名单禁用**（杜绝廉价复古感）：`blinds`、`wheel`、`checker`、`comb`、`randomBar`、`glitter`、`shred`、`strips`、`newsflash`。

---

## 一、四代原生 OOXML 转场分层（共 65 种）
- **L1（3 种 · `p159:morph`）**：`morph_object`（对象级平滑）、`morph_word`（词组重组）、`morph_char`（单字拆解）
- **L2（32 种 · `p14:*`）**：无限画布 `pan_l/r/u/d`、电影揭示 `reveal_l/r` 与 `reveal_blk_l/r`、景深穿梭 `flythrough_in/out`、动态立方体 `prism_content_l/u` / `prism_cube_l` / `prism_orbit_l`、画廊 `gallery_l/r`、摩天轮 `ferris_l/r`、翻面 `flip_l/r`、交错 `switch_l/r`、巨门 `doors_vert/horz`、景深百叶 `window_vert`、流水线 `conveyor_l`、水波 `ripple_center/l`、高潮特效 `vortex_l` / `honeycomb` / `warp_in` / `flash_impact`
- **L3（17 种 · `p15:prstTrans`）**：剧场大幕 `curtains`、垂帘 `drape_l/r`、杂志翻页 `pageCurlSingle_l/r` / `pageCurlDouble`、海报撕页 `peelOff_l/r`、微风吹散 `wind_l/r`、典雅微旋 `prestige`、多米诺倒伏 `fallOver_l/r`、碎裂/揉纸/折纸/纸飞机 `fracture` / `crush` / `origami` / `airplane`
- **L4（13 种 · `p:*`）**：`push_l/r/u/d`、`uncover_l/u`、`cover_l/u`、`wipe_l`、`split_vert_out`、`zoom_in`、`fade_smooth`、`fade_thru_black`

---

## 二、10 套导演镜头流（`--transition-preset`）

| 导演流 ID | 风格定位 | 默认页内动画 | 封面出镜 `cover_exit` | 破章 `section_enter` | 推荐桥接 |
|---|---|---|---|---|---|
| `cinema_morph` | 电影平滑全能王（Keynote 风） | `anim_stagger_float` | `flythrough_in` | `morph_hero_panel_sweep` / `morph_giant_num_dock` / `doors_vert` | `bridge_ae_strips` |
| `ae_motion_graphics` | AE 动效宣传片（视觉最炸裂） | `anim_zoom_settle` | `morph_tunnel_text` | `morph_diagonal_guillotine` / `morph_venetian_strips` / `morph_shutter_blades` | `bridge_ae_strips` |
| `spatial_3d_stage` | 3D 空间展台与立体旋转 | `anim_zoom_settle` | `doors_vert` | `prism_cube_l` / `morph_3d_tilt_stage` / `prism_orbit_l` | `bridge_3d_card_turn` |
| `tunnel_parallax` | 纪录片镜头穿梭与无限画布 | `anim_soft_fade` | `morph_tunnel_text` | `flythrough_in` / `morph_tunnel_text` / `morph_infinite_zoom_in` | `bridge_tunnel_dive` |
| `editorial_magazine` | 顶级纸刊与艺术画册翻阅 | `anim_editorial_reveal` | `drape_l` | `pageCurlDouble` / `morph_split_curtain` / `drape_l` | `bridge_iris_pulse` |
| `dramatic_theater` | 大型演讲、毕业答辩与剧场 | `anim_stagger_float` | `curtains` | `doors_vert` / `wind_l` / `morph_iris_portal` | `bridge_iris_pulse` |
| `kinetic_swiss` | 瑞士国际主义动能硬切 | `anim_wipe_left` | `uncover_u` | `morph_diagonal_guillotine` / `pan_u` / `morph_giant_num_dock` | `bridge_ae_strips` |
| `liquid_art` | 东方金石、文化与流动美学 | `anim_editorial_reveal` | `morph_liquid_wave_sweep` | `ripple_center` / `drape_r` / `morph_liquid_wave_sweep` | `bridge_iris_pulse` |
| `tech_sci_fi` | 硬核科技、AI 研发与未来风 | `anim_wipe_up` | `morph_shutter_blades` | `honeycomb` / `morph_shutter_blades` / `warp_in` | `bridge_shutter_snap` |
| `restraint_exec` | 顶级战略咨询与顶刊克制流 | `anim_soft_fade` | `reveal_l` | `morph_giant_num_dock` / `morph_hero_panel_sweep` | `bridge_iris_pulse` |

> **CLI 简写兼容**：`spatial_3d` → `spatial_3d_stage`、`cinema` → `cinema_morph`、`ae` → `ae_motion_graphics`、`editorial` → `editorial_magazine`、`theater` → `dramatic_theater`、`swiss` → `kinetic_swiss`、`exec` → `restraint_exec`。

---

## 三、24 种 AE 级 Morph 魔法（`morph_fx.py`）
> 所有遮罩/色带/光圈形状在静止态均严格停泊于画布视口之外，**绝不遮挡正文**，仅在 PowerPoint 放映插值时掠过全屏。

- **B1 遮罩与光圈（`B1_mask_aperture` · 6 种）**：
  `morph_tunnel_text`（镂空巨字穿洞）、`morph_iris_portal`（圆形虹膜爆破）、`morph_shutter_blades`（6 叶片光圈开合）、`morph_split_curtain`（双扉对开拉幕）、`morph_venetian_strips`（AE 6 条错峰色带）、`morph_diagonal_guillotine`（45° 斜切刀锋）
- **B2 空间运镜（`B2_spatial_camera` · 6 种）**：
  `morph_parallax_3layer`（真三景深视差）、`morph_infinite_zoom_in`（无限画布突入）、`morph_infinite_zoom_out`（广角拉远俯瞰）、`morph_ken_burns_crop`（Ken Burns 推拉摇移）、`morph_liquid_wave_sweep`（有机流体大浪）、`morph_focus_spotlight`（羽化聚光灯漫游）
- **B3 3D 卡片物理（`B3_3d_card_physics` · 6 种）**：
  `morph_3d_card_flip`（真 3D 翻面）、`morph_3d_tilt_stage`（3D 展台摆正）、`morph_fan_relay`（折扇抽卡放大）、`morph_carousel_wheel`（旋转木马转盘）、`morph_polaroid_deal`（拍立得飞牌）、`morph_accordion_unfold`（手风琴横拉）
- **B4 字体与形变炼金（`B4_kinetic_alchemy` · 6 种）**：
  `morph_kinetic_word`（词组重组）、`morph_kinetic_char`（汉字拆字聚合）、`morph_hero_panel_sweep`（主色幕布吞吐）、`morph_giant_num_dock`（220pt 章号归位）、`morph_shape_alchemy`（几何拓扑变形）、`morph_bento_explode`（Bento 主格爆破全屏）

---

## 四、5 套两段式电影桥接连招（`--cinema-bridges chapters`）
在章节衔接处插入 1 张**自动推进过渡帧（无需手动多按一次翻页）**，配合沉稳入场 + 轻顿定格 + 舒展展开，杜绝“一闪而过”的廉价频闪：

| 桥接 ID | 名称 | 入场 / 轻顿 / 展开 | 视觉动作 |
|---|---|---|---|
| `bridge_ae_strips` | AE 6条错峰色带两段连招 | 950 / 140 / 1450 ms | 6 条斜切主题色带错峰扫入满屏，轻顿后舒展扫出揭示新章 |
| `bridge_shutter_snap` | 单反 6 叶片快门闭开连招 | 900 / 180 / 1450 ms | 6 片精密快门旋合闭黑，轻顿后舒展张开定格新页 |
| `bridge_iris_pulse` | 圆形虹膜爆破脉冲连招 | 920 / 160 / 1450 ms | 焦点圆扩张满屏，轻顿后反向收束展开新页 |
| `bridge_tunnel_dive` | 巨字镂空穿洞两段连招 | 1000 / 280 / 1650 ms | 透明镂空大字遮罩沉稳落位，停留可读后放大 650% 穿字飞入 |
| `bridge_3d_card_turn` | 真 3D 180° 无缝翻牌连招 | 880 / 0 / 1000 ms | 旧页卡片旋至 88° 侧棱，无缝换面 -88°→0° 完成真 180° 翻转 |

### 节拍档位（`--pace`）
- `cinema`（默认 `1.0×`）：电影沉稳节拍（常规转场 `1.35–2.2s`、AE Morph `1.55–2.0s`、页内错峰 `0.6–0.8s` + `200ms` 间隔）。
- `grand`（`1.35×`）：超慢大屏仪式感（发布会主舞台 / 画册展陈，约 `1.8–3.0s`）。
- `snappy`（`0.72×`）：利落商务快节奏（轻快但仍不频闪，约 `0.9–1.6s`）。

---

## 五、8 种页内动画（`--anim-mode`）
- `anim_stagger_float`（错峰柔滑微浮，默认 `stagger`）、`anim_soft_fade`（克制淡入）、`anim_wipe_left`（左向擦除）、`anim_wipe_up`（图表底部擦除）、`anim_editorial_reveal`（刊物微落）、`anim_zoom_settle`（微距定焦落位）、`anim_split_open`（中轴展开）、`anim_click_reveal`（点击逐项揭晓，`--anim-mode click`）。
- **Morph 锚点硬保护**：所有 `!!` 前缀形状及旧 COM 序列 `p14_s1_*` 自动跳过页内入场动画，杜绝闪烁冲突。

---

## 六、蓝图单页覆写语法 & WPS 降级
在任意幻灯片对象中可按需写入 `transition`（支持字符串 ID 或对象形式）：
```json
{
  "slide_num": 8,
  "archetype": "section_hero",
  "theme": "hero",
  "transition": { "type": "morph_diagonal_guillotine", "dur_ms": 860 },
  "bridge": "bridge_ae_strips"
}
```
或直接简化为 `"transition": "doors_vert"`。当传入 `--player wps` 时，编排器**不会全部退化成平淡淡入**，而是依据每项的 `wps_fallback` 智能映射为 `push_l` / `uncover_l` / `split_vert_out` / `wipe_l` / `zoom_in` / `fade_thru_black` 等全稳态原生转场。
