# 60 个五段式智能抽签特效库（GIF 动态层 × 原生可编辑特效双轨分离）

> 数据源：`references/effects_60.json`（5 大叙事阶段 × 每段 12 项 = 60 项，零 RGB 错位，含 20 项艺术绘画美学）。
> **双轨工程原则**：
> - **GIF 动态层（6 项，`delivery="gif"`）**：纯氛围云雾、72 线太阳射线进度圈、弧形胶片滚轮、旋转黑胶角标、60fps 流光轨迹尾页、影视演职员表滚动鸣谢——由 Pillow 块级封装 `GIF89a` 置于底/角装饰位，Office 与 WPS 流畅循环不卡死，**绝不把正文烤死成图**。
> - **PPT 原生特效与遮罩层（54 项，`delivery="native"`）**：多层波浪镂空纸雕、中式花窗景深框、渐变透明“图融于底”、柔光扇形光束追踪、`!!Morph`、滚动微距 `p:zoom`、对开拉帘 `p:split` 等——全部保留 **100% 原生可编辑文本框** 与 `<a:ea>` 中文字体锁定。

## 5 大叙事阶段 × 12 项特效池（由 Python 自动带护栏随机抽取，AI 0 Token 消耗）

### ① 开场（`opening` · 12 项）
- 原生：`01-curtain-doors-split` 对开帷幕、`02-cinematic-letterbox` 宽银幕遮幅、`03-brush-calligraphy-mask` 行书渐变、`04-xuan-paper-fiber` 宋代宣纸、`05-ink-wash-vignette` 水墨四隅晕染、`06-fluid-mesh-gradient` 莫兰迪流体、`07-gold-foil-filigree` 鎏金细线框、`08-impressionist-bokeh` 印象派柔焦、`09-celadon-mountain-ridge` 青绿山水、`10-museum-mat-frame` 美术馆画框、`51-layered-wave-papercut` **多层波浪曲线镂空纸雕**
- GIF：`52-floating-cloud-mist-gif` **飘浮云雾水墨氛围动图**

### ② 铺垫（`setup` · 12 项）
- 原生：`11-infinite-canvas-pan` 横向推镜、`12-progress-ribbon-sync` 顶部进度丝带、`13-film-noir-grain` 胶片颗粒、`14-watercolor-wash` 水彩晕染、`15-gongbi-ruled-border` 工笔界画、`16-scroll-marquee-reel` 画卷舒展、`17-torn-paper-collage` 手撕宣纸、`18-bento-grid-mosaic` 便当盒、`19-accordion-expand-panel` 手风琴、`20-oil-canvas-weave` 油画亚麻纹、`53-chinese-lattice-window` **中式花窗多层景深画框**、`54-gradient-fade-veil` **渐变透明遮罩“图融于底”**

### ③ 展开（`development` · 12 项）
- 原生：`21-frosted-glassmorphism` 毛玻璃卡片、`22-origami-panel-fold` 折纸百叶、`23-polaroid-scatter-deal` 拍立得、`24-woodblock-print-frame` 木刻套框、`25-cinnabar-seal-accent` 朱砂角标、`26-multi-layer-parallax` 三景深视差、`27-duotone-palette-shift` 双色调、`28-text-subject-interweave` 主体压字、`29-color-crop-magnifier` 彩色放大镜、`30-phone-screen-scroll` 终端划屏
- GIF：`55-sunburst-progress-gif` **太阳射线放射进度圈动图**、`56-curved-filmstrip-gif` **弧形电影胶片横向滚轮动图**

### ④ 高潮（`climax` · 12 项）
- 原生：`31-dark-light-toggle` 昼夜开关、`32-fan-card-relay` 折扇接力、`33-moving-spotlight-veil` 羽化聚光灯、`34-camera-shutter-iris` 8叶片光圈、`35-trigger-stage-deduction` 触发器推演、`36-dunhuang-mineral-halo` 敦煌岩彩光环、`37-chiaroscuro-spotlight` 伦勃朗明暗、`38-bang-morph-pair` `!!`跨形追踪、`39-zoom-into-detail` 缩放突入、`40-3d-flip-card` 3D翻牌、`57-letter-o-spotlight-beam` **柔光扇形光束聚光灯追踪**
- GIF：`58-rotating-vinyl-disc-gif` **极简黑胶圆盘连续自转动图**

### ⑤ 结尾（`ending` · 12 项）
- 原生：`42-ink-calligraphy-seal` 墨韵朱砂印、`43-morph-number-counter` KPI滚动定格、`44-3d-model-turntable` 3D模型环绕、`45-double-exposure-silhouette` 双重曝光、`46-ink-splash-expand` 水墨飞溅、`47-word-fragment-assemble` 拆字聚合、`48-video-in-text-knockout` 镂空文字、`49-typewriter-char-reveal` 打字机、`50-hud-radar-scanline` 精密四角标尺、`60-scroll-zoom-reveal` **滚动微距推进原生转场 (`p:zoom`)**
- GIF：`41-gif-luminous-finale` 60fps 流光轨迹片尾、`59-rolling-credits-gif` **影视演职员表滚动鸣谢动图**
