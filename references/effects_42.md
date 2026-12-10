# 42 个高阶炫技 PPT 特效库（YouTube × 设计社区实证精选）

> 数据源：`references/effects_42.json`｜由 `list-effects` CLI 检索与生成 42 格可视化画廊，由 `build-pptx` 自动注入对应版式、纹理、转场与动画层（含 WPS 自动兼容降级）。

## 克制使用黄金法则
1. **单页主特效 ≤ 1–2 个**：特效服务于叙事锚点（封面镇场、数据拐点、章节反转、高光片尾），切忌整套幻灯片全页堆砌炫技导致视觉疲劳。
2. **预设特效包（推荐通过 `requirement_card.json` 的 `effect_pack` 一键激活）**：
   - **`editorial-east`**（思政/党建/人文默认）：`20-brush-calligraphy-mask`、`05-fan-card-relay`、`13-moving-spotlight-veil`、`27-film-noir-grain`、`34-trigger-stage-deduction`、`38-progress-ribbon-sync`、`42-gif-luminous-finale`
   - **`cyber-tech`**（理工/AI/计算机/大创路演默认）：`22-neon-outline-glow`、`21-rgb-glitch-offset`、`41-hud-radar-scanline`、`25-frosted-glassmorphism`、`26-fluid-mesh-gradient`、`31-dark-light-toggle`、`38-progress-ribbon-sync`
   - **`cinematic`**（发布会/纪录/视效拉满）：`29-cinematic-letterbox`、`26-fluid-mesh-gradient`、`04-multi-layer-parallax`、`13-moving-spotlight-veil`、`39-camera-shutter-iris`、`40-curtain-doors-split`、`42-gif-luminous-finale`
   - **`interactive-lab`**（答辩推演/交互面板）：`31-dark-light-toggle`、`32-accordion-expand-panel`、`34-trigger-stage-deduction`、`37-morph-number-counter`、`38-progress-ribbon-sync`
   - **`wps-safe`**（WPS 全兼容稳态套件）：`20-brush-calligraphy-mask`、`25-frosted-glassmorphism`、`26-fluid-mesh-gradient`、`27-film-noir-grain`、`38-progress-ribbon-sync`、`40-curtain-doors-split`、`42-gif-luminous-finale`

---

## 七大体系 × 42 项完整清单

### 一、Morph 空间位移与平滑炫技（`morph-motion`）
| 编号 | ID | 中文名 / 英文名 | 核心技巧 | Office / WPS 策略 | 灵感来源 |
|---:|---|---|---|---|---|
| 01 | `01-bang-morph-pair` | `!!` 双叹号跨形平滑追踪 (`!!Prefix Morph Pairing`) | `Selection Pane` 成对命名 `!!id` 强制异形变形 | `p159:morph` / 降级 `p:fade` | Luis Urrutia / Carly |
| 02 | `02-infinite-canvas-pan` | 无限画布全景横移镜 (`Infinite Canvas Camera Pan`) | 画布外预埋元素，翻页整组横移如推镜 | `p159:morph` / `p:push` | One Skill PPT |
| 03 | `03-zoom-into-detail` | 缩放定位局部突入 (`Zoom Into Detail Breakout`) | 焦点卡放大破边、其余组件推离画布 | `Zoom` + `Morph` / `p:zoom` | YouTube Slide Zoom |
| 04 | `04-multi-layer-parallax` | 三景深视差滚动 (`3-Layer Depth Parallax`) | 背景 0.3x、中景 1.0x、前景 1.8x 异速滑动 | 分层位移 Morph / 保留三景深静态层 | PowerPoint School |
| 05 | `05-fan-card-relay` | 多折扇牌阵接力放大 (`Multi-Fan Relay Reveal`) | `!!fan1..4` 四折扇转单张主卡+双曲线趋势图 | `!!fan` Morph / 静态折扇叠放 | PPT — No AI 原创 |
| 06 | `06-rotating-wheel-dial` | 同轴旋转齿轮时间轮 (`Rotating Wheel Agenda Dial`) | 圆盘节点按圆心角旋转对齐读数窗 | 圆心旋转 Morph / 仪表高亮切换 | Md Anamul (YouTube) |

### 二、3D 透视与结构立体炫技（`depth-3d`）
| 编号 | ID | 中文名 / 英文名 | 核心技巧 | Office / WPS 策略 | 灵感来源 |
|---:|---|---|---|---|---|
| 07 | `07-3d-model-turntable` | 原生 3D 模型多角度旋转 (`3D GLB Model Turntable`) | 插入 `.glb` 跨页旋转偏航/俯仰角 | 原生 3D Morph / 透明 PNG 替代 | Luis Urrutia 3D Models |
| 08 | `08-3d-flip-card` | 3D 透视双面翻牌 (`3D Kinetic Card Flip`) | 正反卡设 `X:0° / 180°` 透视对调 | 3D Rotation Morph / 切片对照 | Flipping Card Tutorial |
| 09 | `09-3d-cube-rotation` | 立体魔方六面翻转 (`3D Cube Scene Transition`) | 六面三维空间立方体绕 Y 轴 90° 切换 | 3D Cube Morph / `p:cover` | 3D Cube Morph Tutorial |
| 10 | `10-isometric-exploded-stack` | 等轴测分层爆炸视图 (`Isometric Exploded Diagram`) | 平面矩阵倾斜 `X:35° Z:30°` 并沿垂轴拉开 | Isometric Morph / 错层斜角栈 | Isometric Morph Guide |
| 11 | `11-naked-eye-3d-breakout` | 裸眼 3D 破框冲出 (`Naked-Eye 3D Out-of-Frame`) | 主体下半裁入框内、头部破出画框配软阴影 | 全兼容静态叠加图层 | B站 / AboutPPT |
| 12 | `12-origami-panel-fold` | 折纸多片体翻折转场 (`Origami Multi-Panel Fold`) | 图片切片成竖条并做 Y 轴 45° 折叠 | 折叠 Morph / `p:blinds` | Keynote Origami 复刻 |

### 三、遮罩、裁切与光学蒙版（`mask-optical`）
| 编号 | ID | 中文名 / 英文名 | 核心技巧 | Office / WPS 策略 | 灵感来源 |
|---:|---|---|---|---|---|
| 13 | `13-moving-spotlight-veil` | 聚光灯羽化探照遮罩 (`Feathered Moving Spotlight`) | Pillow 柔边圆孔黑纱+高光圆环跨页移动 | `!!spot_veil` Morph / 静态聚光点 | Moving Spotlight Morph |
| 14 | `14-color-crop-magnifier` | 灰阶底图×彩色局部放大镜 (`Grayscale-to-Color Magnifier Lens`) | 灰底原图上叠加 1.6x 彩色圆裁剪镜片 | 裁剪平移 Morph / 固定放大圆镜 | XelPlus (Leila Gharani) |
| 15 | `15-text-subject-interweave` | 主体压字前后穿插 (`Editorial Text-Behind-Subject`) | 底图 → 超大标题 → 局部抠图前景原位盖顶 | 三层原位叠放全兼容 | B站 / Youyedoc |
| 16 | `16-double-exposure-silhouette` | 剪影双重曝光融合 (`Double Exposure Silhouette Blend`) | 剪影矢量内部填充风景纹理并半透融合 | SVG 转形状 / 预融合成图 | Double Exposure YouTube |
| 17 | `17-video-in-text-knockout` | 文字镂空动态背景 (`Knockout Stencil Video-in-Text`) | 布尔减除文字镂空遮罩盖住流动渐变/视频 | 镂空蒙版全兼容（可配循环 GIF） | One Skill / plsfix |
| 18 | `18-ink-splash-expand` | 水墨飞溅扩张转场 (`Ink Splash Flood Reveal`) | 中心墨渍由 60px 指数爆涨覆盖至 2600px | 墨渍 Morph / 曲线柔淡入 | Ink Splash Reveal |

### 四、动态排版与字体艺术（`kinetic-type`）
| 编号 | ID | 中文名 / 英文名 | 核心技巧 | Office / WPS 策略 | 灵感来源 |
|---:|---|---|---|---|---|
| 19 | `19-word-fragment-assemble` | 拆字碎块磁吸聚合 (`Typographic Fragment Assembly`) | 单字/字母画外散置，Morph（字符）聚合归位 | Morph(Characters) / 平稳显现 | Carly Text Fragmentation |
| 20 | `20-brush-calligraphy-mask` | 东方行书渐变笔刷标题 (`Graded Brush Calligraphy PNG`) | 动态包络测量渲染 2x 双色渐变无锯齿书法 PNG | 2x 透明 PNG 彻底免疫系统缺字 | PPT — No AI 原创 |
| 21 | `21-rgb-glitch-offset` | 赛博 RGB 三色错位闪现 (`RGB Chromatic Glitch Offset`) | 青 `#22D3EE` + 品红 `#F43F5E` 错位微偏移霓虹边条 | 矢量微偏移全端原生呈现 | Glitch Effect YouTube |
| 22 | `22-neon-outline-glow` | 霓虹双层外发光描边 (`Luminous Neon Halo Border`) | 内细高光实线 + 外层宽 5pt 低透明度扩散光晕 | 双层 srgbClr 透明描边全兼容 | CreativePro Neon Text |
| 23 | `23-typewriter-char-reveal` | 逐字打字机律动字幕 (`Kinetic Typewriter By-Letter`) | `byChar` 逐字间隔 40ms 推进浮现核心断语 | OOXML `byChar` / 整段快显 | Typewriter PowerPoint |
| 24 | `24-duotone-palette-shift` | Spotify 级双色调转色 (`Spotify Duotone Color Shift`) | 高对比黑白图叠青/琥珀半透明层跨页渐变色 | 双层滤色叠放跨页切换 | Duotone Shift Tutorial |

### 五、前沿 UI 与质感材质（`ui-material`）
| 编号 | ID | 中文名 / 英文名 | 核心技巧 | Office / WPS 策略 | 灵感来源 |
|---:|---|---|---|---|---|
| 25 | `25-frosted-glassmorphism` | 高级毛玻璃拟态卡片 (`Frosted Glassmorphism UI Card`) | 磨砂半透明容器（76% Alpha）+ 高亮边缘描边 | 双层透明矩形+高亮内边框全兼容 | Slidesgo / Luis Urrutia |
| 26 | `26-fluid-mesh-gradient` | 苹果发布会流体弥散渐变 (`Apple-Style Fluid Mesh Gradient`) | 多枚品牌色柔和光斑经 Pillow 大半径高斯模糊烘焙 | 超清 JPG 底图，全端 0 卡顿 | Mesh Gradient B站 |
| 27 | `27-film-noir-grain` | 电影暗房胶片颗粒质感 (`Analog Film Noise Grain`) | 画布叠入单色微距颗粒噪点彻底祛除扁平廉价感 | 像素级底图微扰编码全兼容 | 噪点磨砂质感教程 |
| 28 | `28-bento-grid-mosaic` | 苹果风便当盒模块网格 (`Apple Bento Box Mosaic`) | 非对称等距圆角模块网格统一承载图数与短评 | 结构化栅格全端 0 错位 | The Point Cria Bento |
| 29 | `29-cinematic-letterbox` | 2.39:1 电影宽银幕遮幅 (`Cinematic Letterbox Matte Bars`) | 画幅上下压入精巧宽银幕遮幅框线聚拢视线 | 对称遮幅黑边条全端兼容 | Cinematic Letterbox |
| 30 | `30-torn-paper-collage` | 手撕纸边缘拼接档案 (`Torn Paper Scrapbook Collage`) | 锯齿撕裂白边与错落投影增强历史人文实感 | 矢量锯齿切边全端呈现 | Torn Paper Tutorial |

### 六、交互控制与推演引擎（`interactive-trigger`）
| 编号 | ID | 中文名 / 英文名 | 核心技巧 | Office / WPS 策略 | 灵感来源 |
|---:|---|---|---|---|---|
| 31 | `31-dark-light-toggle` | Dark/Light 交互模式开关 (`UI Dark/Light Theme Toggle`) | 胶囊模式滑块指示器 + 亮暗主题跨页极性反转 | `Morph` 滑块反转 / 昼夜对切 | Luis Urrutia UI Toggle |
| 32 | `32-accordion-expand-panel` | 手风琴交互抽屉展开 (`Accordion Interactive Drawer`) | 折叠窄标签单击后展开成双栏详尽陈述面 | Morph 展板 / 顺序卡片切换 | Luis Urrutia Accordion |
| 33 | `33-scroll-marquee-reel` | 电影胶片齿孔横向滚轮 (`Perforated Film Strip Marquee`) | 复古胶片齿孔框长廊随翻页横向顺滑推进 | 长幅横移 Morph / 画卷推入 | B站胶片滚轮教程 |
| 34 | `34-trigger-stage-deduction` | 触发器阶段推演引擎 (`Interactive Trigger Stage Engine`) | `p14_s0..sN` 分组单页多次点击现场演进时间线 | COM 分组触发动画 / 稳态单卡 | PPT — No AI COM 引擎 |
| 35 | `35-phone-screen-scroll` | 手机终端丝滑划屏演绎 (`Device Bezel Vertical Scroll`) | 圆角屏幕窗口内长图纵向滚动呈现真实 App 演示 | 裁剪平移 Morph / 静态终端聚焦 | Mikhail Kuznetsov |
| 36 | `36-polaroid-scatter-deal` | 拍立得相纸散落派牌 (`Polaroid Jitter Deck Deal`) | 5 张相纸带 `-2.5°..+2.4°` 错落倾角摆拍布局 | 原生图片旋转角度全端保真 | 拍立得拼接案例 |

### 七、数据叙事、分屏与高光结尾（`data-ending`）
| 编号 | ID | 中文名 / 英文名 | 核心技巧 | Office / WPS 策略 | 灵感来源 |
|---:|---|---|---|---|---|
| 37 | `37-morph-number-counter` | KPI 数字丝滑滚动计数 (`Morph Numeric KPI Counter`) | 同字体等宽字框由初始值滚升至真实统计数值 | 数值滚升 Morph / 大号等宽 KPI | Anand Morph Counter |
| 38 | `38-progress-ribbon-sync` | 顶部/底部全局进度丝带 (`Morphing Deck Progress Ribbon`) | 顶栏进度丝带按 `pg / total` 比例平滑向右延伸 | `!!progress_ribbon` 全端实时绘宽 | Progress Bar Tutorial |
| 39 | `39-camera-shutter-iris` | 机械光圈叶片闭合转场 (`DSLR Aperture Shutter Blades`) | 8 枚扇片绕圆心齐旋转动切入焦点画面 | Morph / `p:wheel spokes='8'` | Camera Shutter Morph |
| 40 | `40-curtain-doors-split` | 对开帷幕/双门戏剧揭示 (`Theatrical Split Doors Reveal`) | 对称双分屏如舞台帷幕向两侧顺滑拉开 | 原生 `p:split`（Office/WPS 通杀） | Doors/Curtains Opener |
| 41 | `41-hud-radar-scanline` | 科幻 HUD 雷达扫描监测 (`Futuristic HUD Radar Overlay`) | 四角 L 型精准靶框 + 等宽遥测坐标标签 | 矢量 L 型瞄准线全端锐利显现 | HUD Radar UI Animation |
| 42 | `42-gif-luminous-finale` | 60fps 循环发光轨迹片尾 (`Looping Luminous Trajectory Finale`) | 严格块封装 GIF89a 贝塞尔星轨动画替代静态致谢 | 标准循环 GIF89a 全端稳态无限播放 | PPT — No AI 原创结尾 |
