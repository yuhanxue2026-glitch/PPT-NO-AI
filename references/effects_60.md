# 60 项五段式特效库（v2.0 原生四代转场 / Morph 魔法 / 桥接连招 × GIF 双轨表）

> **单一数据源**：`references/effects_60.json`（5 阶段 × 12 项 = **60 项**；`native` 原生 **54 项**，`gif` 动图 **6 项**）。
> **v2.0 核心升级**：彻底淘汰廉价弥散光斑（`08` / `14` 已标 `deprecated_aura` 并安全映射），将绝大多数视觉项与 **65 原生转场 / 24 AE Morph 魔法 / 5 零停顿桥接连招** 精确绑定（见 `transition_id` 列）。

## ① 开场（`opening` · 12 项）
| ID | v2.0 名称 | 类别 | `transition_id` | 交付 | WPS | 严肃 |
|---|---|---|---|---|---|---|
| `01-curtain-doors-split` | 对开巨门戏剧揭幕 | `transition` | `doors_vert` | native | ✓ | ✓ |
| `02-cinematic-letterbox` | 电影黑场揭示切入 | `transition` | `reveal_blk_l` | native | ✓ | ✓ |
| `03-brush-calligraphy-mask` | 东方行书笔触艺术字 | `material` | — | native | ✓ | ✓ |
| `04-xuan-paper-fiber` | 宣纸纤维轻肌理底纹 | `material` | — | native | ✓ | ✓ |
| `05-ink-wash-vignette` | 剧场天鹅绒大幕对开 | `transition` | `curtains` | native | ✓ | ✓ |
| `06-fluid-mesh-gradient` | 有机流体大浪席卷（取代旧弥散光斑） | `morph_fx` | `morph_liquid_wave_sweep` | native | ✓ | ✓ |
| `07-gold-foil-filigree` | 丝绸垂帘揭幕·左 | `transition` | `drape_l` | native | ✓ | ✓ |
| `08-impressionist-bokeh` | 已停用旧版柔焦光斑·映射柔和揭示 | `deprecated_aura` | `reveal_r` | native | ✓ | × |
| `09-celadon-mountain-ridge` | 水波纹涟漪中心扩散 | `transition` | `ripple_center` | native | ✓ | ✓ |
| `10-museum-mat-frame` | 美术馆装裱展签画框 | `frame_accent` | — | native | ✓ | ✓ |
| `51-layered-wave-papercut` | AE 色带两段零停顿桥接 | `cinema_bridge` | `bridge_ae_strips` | native | ✓ | ✓ |
| `52-floating-cloud-mist-gif` | 轻柔云雾氛围动图 | `gif_accent` | — | gif | ✓ | ✓ |

## ② 铺垫（`setup` · 12 项）
| ID | v2.0 名称 | 类别 | `transition_id` | 交付 | WPS | 严肃 |
|---|---|---|---|---|---|---|
| `11-infinite-canvas-pan` | 无限画布横向平滑推镜 | `transition` | `pan_l` | native | ✓ | ✓ |
| `12-progress-ribbon-sync` | 主色幕布跨页变形吞吐 | `morph_fx` | `morph_hero_panel_sweep` | native | ✓ | ✓ |
| `13-film-noir-grain` | 暗房胶片微颗粒肌理 | `material` | — | native | ✓ | ✓ |
| `14-watercolor-wash` | 已停用旧版水彩晕斑·映射丝绸垂帘 | `deprecated_aura` | `drape_r` | native | ✓ | × |
| `15-gongbi-ruled-border` | 杂志单角翻页·左翻 | `transition` | `pageCurlSingle_l` | native | ✓ | ✓ |
| `16-scroll-marquee-reel` | 双开书卷对翻 | `transition` | `pageCurlDouble` | native | ✓ | ✓ |
| `17-torn-paper-collage` | 海报撕页揭贴 | `transition` | `peelOff_l` | native | ✓ | ✓ |
| `18-bento-grid-mosaic` | Bento 核心格爆破全屏 | `morph_fx` | `morph_bento_explode` | native | ✓ | ✓ |
| `19-accordion-expand-panel` | 手风琴抽屉横拉展开 | `morph_fx` | `morph_accordion_unfold` | native | × | ✓ |
| `20-oil-canvas-weave` | 建筑亚麻布纹轻肌理 | `material` | — | native | ✓ | ✓ |
| `53-chinese-lattice-window` | 3D 博物馆画廊巡展 | `transition` | `gallery_l` | native | ✓ | ✓ |
| `54-gradient-fade-veil` | 电影柔和擦亮揭示 | `transition` | `reveal_l` | native | ✓ | ✓ |

## ③ 展开（`development` · 12 项）
| ID | v2.0 名称 | 类别 | `transition_id` | 交付 | WPS | 严肃 |
|---|---|---|---|---|---|---|
| `21-frosted-glassmorphism` | 建筑景深百叶窗穿越 | `transition` | `window_vert` | native | ✓ | ✓ |
| `22-origami-panel-fold` | AE 6条错峰色带拉幕 | `morph_fx` | `morph_venetian_strips` | native | ✓ | ✓ |
| `23-polaroid-scatter-deal` | 拍立得飞牌派发散落 | `morph_fx` | `morph_polaroid_deal` | native | ✓ | ✓ |
| `24-woodblock-print-frame` | 版画极细几何套框 | `frame_accent` | — | native | ✓ | ✓ |
| `25-cinnabar-seal-accent` | 朱砂印章篆刻落款 | `frame_accent` | — | native | ✓ | ✓ |
| `26-multi-layer-parallax` | 真·三景深视差推镜 | `morph_fx` | `morph_parallax_3layer` | native | × | ✓ |
| `27-duotone-palette-shift` | 45° 斜切刀锋横扫转场 | `morph_fx` | `morph_diagonal_guillotine` | native | ✓ | ✓ |
| `28-text-subject-interweave` | 镂空巨字镜头穿洞 | `morph_fx` | `morph_tunnel_text` | native | ✓ | ✓ |
| `29-color-crop-magnifier` | 纪录片 Ken Burns 推拉摇移 | `morph_fx` | `morph_ken_burns_crop` | native | × | ✓ |
| `30-phone-screen-scroll` | 工业流水线横向传送 | `transition` | `conveyor_l` | native | × | ✓ |
| `55-sunburst-progress-gif` | 太阳射线放射进度圈动图 | `gif_accent` | — | gif | ✓ | ✓ |
| `56-curved-filmstrip-gif` | 弧形电影胶片横向滚轮动图 | `gif_accent` | — | gif | ✓ | ✓ |

## ④ 高潮（`climax` · 12 项）
| ID | v2.0 名称 | 类别 | `transition_id` | 交付 | WPS | 严肃 |
|---|---|---|---|---|---|---|
| `31-dark-light-toggle` | 双扉几何对开拉幕 | `morph_fx` | `morph_split_curtain` | native | ✓ | ✓ |
| `32-fan-card-relay` | 折扇扑克牌阵抽卡放大 | `morph_fx` | `morph_fan_relay` | native | ✓ | ✓ |
| `33-moving-spotlight-veil` | 羽化聚光灯跨页漫游 | `morph_fx` | `morph_focus_spotlight` | native | ✓ | ✓ |
| `34-camera-shutter-iris` | 6叶片单反光圈开合 | `morph_fx` | `morph_shutter_blades` | native | ✓ | ✓ |
| `35-trigger-stage-deduction` | 错峰微浮入场时间轴 | `animation` | `anim_stagger_float` | native | ✓ | ✓ |
| `36-dunhuang-mineral-halo` | 微风粒子吹散转场 | `transition` | `wind_l` | native | ✓ | ✓ |
| `37-chiaroscuro-spotlight` | 圆形虹膜爆破穿梭 | `morph_fx` | `morph_iris_portal` | native | ✓ | ✓ |
| `38-bang-morph-pair` | !! 双叹号对象级平滑切换 | `transition` | `morph_object` | native | × | ✓ |
| `39-zoom-into-detail` | Prezi 无限画布突入 | `morph_fx` | `morph_infinite_zoom_in` | native | ✓ | ✓ |
| `40-3d-flip-card` | 真 3D 透视卡片翻面 | `morph_fx` | `morph_3d_card_flip` | native | × | ✓ |
| `57-letter-o-spotlight-beam` | 单反快门闭开两段桥接 | `cinema_bridge` | `bridge_shutter_snap` | native | ✓ | ✓ |
| `58-rotating-vinyl-disc-gif` | 极简黑胶圆盘自转动图 | `gif_accent` | — | gif | ✓ | × |

## ⑤ 结尾（`ending` · 12 项）
| ID | v2.0 名称 | 类别 | `transition_id` | 交付 | WPS | 严肃 |
|---|---|---|---|---|---|---|
| `41-gif-luminous-finale` | 60fps 循环发光轨迹片尾 | `gif_accent` | — | gif | ✓ | ✓ |
| `42-ink-calligraphy-seal` | 墨韵落款朱砂印收束 | `frame_accent` | — | native | ✓ | ✓ |
| `43-morph-number-counter` | 220pt 巨型章节号飞檐归位 | `morph_fx` | `morph_giant_num_dock` | native | ✓ | ✓ |
| `44-3d-model-turntable` | 3D 展台斜角迎面摆正 | `morph_fx` | `morph_3d_tilt_stage` | native | × | ✓ |
| `45-double-exposure-silhouette` | 3D 动态内容立方体旋切 | `transition` | `prism_content_l` | native | ✓ | ✓ |
| `46-ink-splash-expand` | 典雅微旋缩放收束 | `transition` | `prestige` | native | ✓ | ✓ |
| `47-word-fragment-assemble` | 词组重组平滑切换 | `morph_fx` | `morph_kinetic_word` | native | × | ✓ |
| `48-video-in-text-knockout` | 穿字镂空两段式桥接 | `cinema_bridge` | `bridge_tunnel_dive` | native | ✓ | ✓ |
| `49-typewriter-char-reveal` | 东方汉字拆字聚合 | `morph_fx` | `morph_kinetic_char` | native | ✓ | ✓ |
| `50-hud-radar-scanline` | 几何拓扑变形魔术 | `morph_fx` | `morph_shape_alchemy` | native | ✓ | ✓ |
| `59-rolling-credits-gif` | 影视演职员表滚动鸣谢动图 | `gif_accent` | — | gif | ✓ | ✓ |
| `60-scroll-zoom-reveal` | 3D 景深穿梭推进 | `transition` | `flythrough_in` | native | ✓ | ✓ |
