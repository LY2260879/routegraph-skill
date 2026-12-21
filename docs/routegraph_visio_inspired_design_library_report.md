# RouteGraph Skill 专项迭代报告：Visio 设计语言、12 类独立设计资源库与科研模板库扩展

> **版本范围**：v1.2.0 → v2.0.0-dev（分支 `antigravity/template-library`，待 Codex 独立审计后决定是否合并发布）  
> **迭代日期**：2026-12-07  
> **安全红线确认**：正式安装目录 `C:\Users\86182\.codex\skills\routegraph` **零修改**（74/74 文件 SHA-256 与升级前备份 100% 一致）；开发前完整检查点已备份至 `E:\文档\Routegraph\backups\checkpoint_v1.2_pre_visio_20261207_185545`（590/590 文件）。

---

## 一、迭代目标与总体架构

针对真实科研汇报反馈（*「颜色、箭头、方框这些可以变一变，可以稍微有点新意，就是太正式了」*）及补充架构要求，本轮在不重构核心绘图引擎、不破坏 v1.2.0 任何已验证规范的前提下，完成三层正交解耦升级：

```
route-spec.v1 (科学内容)
   × Layout Template Library (7 套拓扑结构模板)
   × 12 Independent Design Resource Libraries (65 个独立原子设计资源，统一引用 Base Design Tokens v1.2.0)
   × Optional Composable Style Preset (7 套组合式视觉预设)
   × Explicit User Overrides (--override key.path=value)
   ──► routegraph.diagram.v1 ──► render-plan.v1 ──► PowerPoint COM 原生矢量 PPTX/PNG/PDF ──► OOXML + COM 双重校验
```

### 1.1 统一基础设计参数规范（`assets/design_library/design_tokens.json`）

严格提取自 RouteGraph v1.2.0 实机验证基线，所有 12 类资源库与 7 套组合风格预设均通过 `$tokens.*` 引用，杜绝默认值漂移：
- **框体宽度策略**：`content_driven`（PowerPoint COM 实测最小充分矩形框，`min_width=110 pt`, `max_width=460 pt`, `padding_cm=[0.4, 0.25, 0.4, 0.25]`）；
- **线宽基线**：节点边框 **`1.5 pt`**（常规与核心节点统一）、箭头连接线 **`1.5 pt`**（Stealth `lg/lg` 默认）、辅助分隔线 **`0.75 pt`**（虚线）；
- **字体与符号基线**：中文 **黑体（SimHei）** + 英文/数字 **Times New Roman**，原生 OOXML 上下标，ASCII `-`（`U+002D`）用于范围/复合词，Unicode `−`（`U+2212`）用于数学负号/减号；
- **对象完整性铁律**：零阴影、零渐变、零位图（`pictures=0`）、贯穿直线不拆分、原生肘形优先、节点拖动连接符自动跟随。

---

## 二、12 类独立设计资源库清单与 11 套原生图鉴索引

### 2.1 资源库清单一览（共 65 个独立设计资源）

| 序号 | 资源库 ID | 中文名称 | 资源数量 | 核心职责边界 | 配置文件 |
|---|---|---|---|---|---|
| 01 | `color` | 配色库 | 7 | 仅控制色彩角色（黑白/炭灰/三阶灰度/轻灰/石板蓝/森青绿/暖褐），不改线宽与布局 | `assets/design_library/color_library.json` |
| 02 | `shape` | 节点与方框形态库 | 9 | 仅控制原生 PPT 节点形态（锐角/微圆角/左强调条/顶部标题带/胶囊/菱形/燕尾/虚线/无框） | `assets/design_library/shape_library.json` |
| 03 | `arrow` | 箭头样式库 | 6 | 仅控制箭头类型/尺寸/虚实/双向，继承 `1.5 pt` 线宽基准，不改拓扑 | `assets/design_library/arrow_library.json` |
| 04 | `connector` | 连接符与路由库 | 4 | 控制正交绑定、总线汇聚/分发、外围反馈通道与阶段宽箭头 | `assets/design_library/connector_library.json` |
| 05 | `typography` | 字体与文字排版库 | 4 | 控制黑体+Times 字号阶梯、段落间距、居中/左对齐与横线规范 | `assets/design_library/typography_library.json` |
| 06 | `container` | 模块与容器库 | 5 | 控制底层 `panels` 背景容器（无/虚线框/顶部标题带/无框浅底/泳道带） | `assets/design_library/container_library.json` |
| 07 | `layout` | 布局结构库 | 7 | 索引 7 套去重科研布局拓扑模板 | `assets/design_library/layout_library.json` |
| 08 | `spacing` | 间距与对齐规范库 | 3 | 控制节点/层级/栏间间距与内边距（继承 `content_driven` 基线） | `assets/design_library/spacing_library.json` |
| 09 | `symbol` | 科研符号与图标库 | 6 | 提供大气/统计原生上下标记号与纯原生矢量小图标 | `assets/design_library/symbol_library.json` |
| 10 | `marker` | 编号与阶段标识库 | 5 | 控制可选原生徽标（无 / `01-02` / `S1-S2` / 圆形 `1-3` / `A-C`） | `assets/design_library/marker_library.json` |
| 11 | `annotation` | 辅助标注与分隔库 | 3 | 控制 `0.75 pt` 虚线/点线分隔、实/虚线语义图例与边标签 | `assets/design_library/annotation_library.json` |
| 12 | `canvas` | 画布与版式库 | 6 | 控制自适应紧凑画布、16:9、4:3、期刊横向、A4 横/竖版 | `assets/design_library/canvas_library.json` |

### 2.2 11 套原生可编辑设计资源图鉴（全部 11/11 PASS，`pictures=0`）

输出目录：`build/design-library-atlas/`（每项均含原生 `.pptx` + `.png` + `.render.json`）：
- `01_color_atlas.{pptx,png}` — 配色图鉴（158 原生形状，7 原生连接符）
- `02_shape_atlas.{pptx,png}` — 方框形态图鉴（56 原生形状）
- `03_arrow_atlas.{pptx,png}` — 箭头样式图鉴（64 原生形状，12 原生连接符）
- `04_connector_atlas.{pptx,png}` — 连接路由图鉴（53 原生形状，5 原生连接符）
- `05_container_atlas.{pptx,png}` — 模块容器图鉴（48 原生形状，5 原生连接符）
- `06_typography_atlas.{pptx,png}` — 字体排版图鉴（23 原生形状）
- `07_symbol_atlas.{pptx,png}` — 科研符号与纯原生矢量图标图鉴（50 原生形状）
- `08_marker_atlas.{pptx,png}` — 阶段编号图鉴（51 原生形状）
- `09_annotation_atlas.{pptx,png}` — 辅助标注图鉴（38 原生形状，5 原生连接符）
- `10_layout_atlas.{pptx,png}` — 布局结构图鉴（92 原生形状，9 原生连接符）
- `11_style_presets_atlas.{pptx,png}` — 7 套组合式视觉风格预设图鉴（65 原生形状，7 原生连接符）
- 模板库总览图：`build/visio-library-showcase/template_library_overview.png`

---

## 三、真实 PM₂.₅ 双案例 × 5 套设计方案实战验证

严格复用原版 `pm25_method_comparison.spec.json` 与 `pm25_counterfactual.spec.json`（**零科学内容删改、零公式失真**），共生成 **10 份原生可编辑 PPTX + 10 份 PNG + 2 张统一对比板**，全部 **10/10 自动化校验 PASS 且经人工视觉精修复验**：

1. **案例 1：PM₂.₅ 污染过程驱动因素定量归因方法对比**（`build/visio-library-showcase/pm25_method_comparison/`）
   - 方案 A（`A_classic_monochrome.pptx`）：经典黑白学术基线
   - 方案 B（`B_visio_modular.pptx`）：Visio 风格模块化黑白（虚线分区容器 + 顶部标题带卡片 + 核心深炭标题带 + `S1–S6` 阶段标 + 实心三角箭头）
   - 方案 C（`C_modern_minimal.pptx`）：现代极简黑白/灰度（微圆角炭灰 + 极简开口箭头 + 浅灰共享输入）
   - 方案 D（`D_staged_grayscale.pptx`）：多级灰度阶段层级强调（三阶灰度 + 左侧强调条 + `01–06` 胶囊序号 + 深灰标题带容器）
   - 方案 E（`E_academic_blue.pptx`）：低饱和学术石板蓝点缀（60-30-10 石板蓝 `#2B4C7E` + 淡蓝核心高亮 + 蓝灰容器与箭头）
   - 同题对比板：`build/visio-library-showcase/pm25_method_comparison_5schemes_board.png`

2. **案例 2：PM₂.₅ 污染过程驱动因素定量归因技术路线图**（`build/visio-library-showcase/pm25_roadmap/`）
   - 方案 A（`A_classic_monochrome.pptx`）：经典黑白学术基线（完整保留两侧跨层虚线模型共享）
   - 方案 B（`B_visio_modular.pptx`）：Visio 三阶段虚线容器 + 顶部标题带 + 深炭核心强调
   - 方案 C（`C_modern_minimal.pptx`）：极简细线胶囊起止枢纽 + 开口箭头 + 舒展留白
   - 方案 D（`D_staged_grayscale.pptx`）：三阶段深灰标题带容器 + 三阶灰度底色 + 左侧强调条
   - 方案 E（`E_academic_green.pptx`）：低饱和学术森青绿点缀（`#2A5C52`）+ 三阶段容器 + 左侧强调条
   - 同题对比板：`build/visio-library-showcase/pm25_roadmap_5schemes_board.png`

---

## 四、单维与多维资源组合隔离测试报告

在 `pm25_method_comparison.spec.json` 上运行 8 组受控替换实验（输出目录 `build/composition-tests-001/`，报告 `composition_test_report.json`）：

| 测试组 | 替换维度 | 渲染校验 | 非替换维度不变量验证 |
|---|---|---|---|
| `00_baseline` | 基线对照 | PASS (`pics=0`) | 基准框坐标、锐角、`1.5 pt`、纯黑、Stealth 箭头 |
| `01_color_only_blue` | 仅替换配色 | PASS (`pics=0`) | **PASS**：所有节点坐标、锐角形态、`1.5 pt` 线宽、Stealth 箭头与文字 100% 不变 |
| `02_shape_only_accent_left` | 仅替换方框 | PASS (`pics=0`) | **PASS**：纯黑白颜色、`1.5 pt` 线宽、Stealth 箭头与文字 100% 不变 |
| `03_arrow_only_open` | 仅替换箭头 | PASS (`pics=0`) | **PASS**：所有节点坐标、锐角形态、纯黑白颜色、`1.5 pt` 线宽 100% 不变 |
| `04_container_only_dashed` | 仅增加容器 | PASS (`pics=0`) | **PASS**：新增背景容器面板，节点仍为锐角矩形、Stealth 箭头、纯黑白 |
| `05_typography_only_compact` | 仅替换排版 | PASS (`pics=0`) | **PASS**：仅字号切换至紧凑阶梯（14.5 pt），锐角形态、纯黑白与箭头不变 |
| `06_layout_only_modular` | 仅切换布局 | PASS (`pics=0`) | **PASS**：切换为 `modular-zoned` 分区布局，科学逻辑与文字 100% 保持 |
| `07_multi_resource_combo` | 5 维自由组合 | PASS (`pics=0`) | **PASS**：青绿配色 + 顶部标题带 + 三角箭头 + 顶栏容器 + `01` 序号标无冲突共存 |

---

## 五、6 个独立跨领域泛化测试结果（全部 6/6 PASS）

输出目录：`build/visio-generalization-001/`（总览板 `generalization_6cases_board.png`）：
1. `01_linear_rnaseq_chevron`（生物信息单细胞 RNA-seq — `horizontal-chevron` + `modern-monochrome`）：**PASS**
2. `02_dual_path_catalyst_comparison`（电催化剂 DFT vs 机器学习势函数 — `academic-monochrome` + `visio-modular`）：**PASS**
3. `03_multisource_flood_ipo`（流域多源洪水预报 — `input-process-output` + `academic-blue-accent`）：**PASS**
4. `04_nested_multiomics_zoned`（临床多组学肿瘤早筛 — `modular-zoned` + `grayscale-hierarchy`）：**PASS**
5. `05_parallel_robotics_swimlane`（自主移动机器人多传感器融合 — `research-swimlane` + `academic-green-accent`）：**PASS**
6. `06_iterative_battery_feedback`（固态电池贝叶斯优化闭环 — `iterative-feedback` + `minimal-outline`）：**PASS**

---

## 六、全量自动化与实机回归测试汇总

| 测试项 | 结果 | 产物路径 / 证据 |
|---|---|---|
| Python 单元测试（86 既有 + 7 新增） | **93/93 PASS** (1.21s) | `tests/test_visio_design_library.py` 等 5 个测试模块 |
| 既有模板库 PowerPoint COM 回归 | **7/7 PASS** | `build/visio-v2-tpl-reg-001` |
| 新形态拖动自动跟随 + 保存重开 COM 实测 | **4/4 PASS** | `E_academic_blue.pptx` / `B_visio_modular.pptx` / `05_swimlane.pptx` / `06_feedback.pptx` |
| 既有 Diagram Graph COM 回归 | **PASS** | `build/visio-v2-diag-reg-001` |
| 既有 Instrument & Legacy 全量回归 | **PASS** | `build/visio-v2-full-reg-002` |
| 正式安装 Skill 目录完整性核验 | **74/74 SHA-256 100% 一致** | `C:\Users\86182\.codex\skills\routegraph` 未做任何改动 |

---

## 七、诚实状态分层与已知边界说明

- **已实现且完整实机验证**：
  - 统一 Base Design Tokens v1.2.0、12 类独立设计资源库（65 项）、7 套组合式视觉预设、7 套布局模板、11 套原生图鉴、2×5 PM₂.₅ 实战案例与对比板、8 组组合隔离测试、6 个跨领域泛化案例、AI 自主设计推荐器、新原生形状（`round_rect`/`pill`/`diamond`/`chevron`/`pentagon`）及拖动自动跟随。
- **已实现但建议后续增强的局部点**：
  1. `symbol_library.json` 中的 6 个纯原生矢量小图标（数据库、文档、模型、折线、饼图、靶心）已在 `07_symbol_atlas.pptx` 中以原生形状完整实现并通过校验，后续可进一步增加 `node.icon` 快捷字段以便在普通节点左上角一键嵌入；
  2. `typography_library.json` 中的中英字号独立精细调节目前支持 `typography.font_sizes.*` 全角色覆写；如需对同一段落内中文与英文分别指定不同字号，后续可在 `_parse_inline_runs` 增加逐字符脚本分号选项；
  3. 历史存在的 Windows 剪贴板竞争现象（在连续多个 COM 脚本紧邻运行时，`charging_collection` 的 `NativeReference` 粘贴偶发 `Clipboard is empty`）属于旧版 `render_instrument.ps1` 的已知环境现象，单独顺序运行稳定通过。
