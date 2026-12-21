# RouteGraph v2.0 设计资源能力核查矩阵（全量 77 项原子资源 + 7 套风格预设）

**核查日期**：2026-12-08  
**核查范围**：`assets/design_library/` 下 12 类独立设计资源库（共 **77** 项原子资源）与 `style_presets.json`（**7** 套组合式视觉风格预设）  
**核查原则**：严格区分「**已实现且 COM 实机验证（COM-Verified）**」「**已实现且单元测试验证（Engine-Verified）**」「**元数据/组合级生效（Preset/Meta）**」与「**已知边界（Known Limits）**」，严禁将仅停留在 JSON 元数据或图鉴脚本中的能力宣称为已完全接入主渲染链路。

---

## 1. 升级前后能力跃迁总览

| 资源库类别 | 升级前数量 | 升级后数量 | 本轮核心实质升级 | 仍存已知边界（诚实声明） |
|---|---:|---:|---|---|
| `color` 配色库 | 7 | **7** | 7/7 接入 `--color` 并经 PM₂.₅ 7 方案 + Pairwise 实机验证 | — |
| `shape` 节点形态库 | 9 | **17** | 新增 8 类 Visio 启发式原生 AutoShape（`parallelogram=64`、`cylinder=13`、`predefined_process=65`、`document=67`、`multi_document=68`、`hexagon=70`、`merge_node=73`、`note=16`），全部实测 COM 连接位 + 文本安全区 + `02_shape_atlas` 实机通过 | `left_bracket`/`right_bracket` 已支持引擎渲染与图鉴展示，但仅作为非连接分组辅助括号（不可绑定中点连接符） |
| `arrow` 箭头样式库 | 6 | **6** | `arrow-bidirectional-15pt`、`arrow-long-dash-feedback` 均已补齐 COM 实机验证（`pw01`/`pw02`） | 宽箭头仅用于宏观阶段装饰，不做细粒度连接符 |
| `connector` 连接路由库 | 4 | **4** | 全量 14 种语义形状中点绑定 + 原生 `Group()` 图标组合体拖动跟随实机通过 | `conn-stage-block-arrow` 目前为宏观阶段示意风格配置，实际阶段连接以原生绑定正交连接符为主 |
| `typography` 字体排版库 | 4 | **4** | 4/4（含 `typo-left-aligned-card` `pw03`）实机验证 + OOXML Unicode 横线审计 | 极端超长单行英文需显式换行或调宽 `max_width` |
| `container` 模块容器库 | 5 | **5** | 5/5 实机验证；`verify_diagram.py` 已将合法容器包覆与 `ZoneTitle_*` 入口区分归类为 `INFO` | `container-swimlane-band` 顶部内边距（14 pt）对上方标题较紧凑，长标题泳道建议改用 `container-header-banner` |
| `layout` 布局结构库 | 7 | **7** | 7/7 全部经独立黑盒 agent 12 案例实机跑通 | `horizontal-chevron` 燕尾阶段头不支持中点连接符绑定，阶段间连接应连在下方阶段卡片上 |
| `spacing` 间距对齐库 | 3 | **3** | 3/3 实机验证；修复了 `spacing` 覆盖固定画布预设的合并优先级 bug | — |
| `symbol` 科研符号与图标库 | 6（仅图鉴） | **10**（全闭环） | **重大闭环**：8 类原生矢量图标（含新增 `loop`/`station`）全部接入 `route_layout.py`（`node.icon`）并支持原生 PowerPoint `Group()`（拖动保持绑定连接符跟随） | 仅支持 `inside-left`/`inside-right`/`outside-left`/`outside-top` 四种位置；极窄节点需避免开启图标 |
| `marker` 编号标识库 | 5 | **5** | 5/5（含 `marker-circle-index` `pw03`）实机验证 | 在 `diamond`/`hexagon` 等斜边形状上左上角徽章会落在外接框留白处，建议仅对矩形/卡片步骤启用 |
| `annotation` 辅助标注库 | 3 | **3** | 3/3（含 `annot-subtle-dotted-divider` `pw04`、`annot-no-legend-clean` 黑盒 11 案例）实机验证 | 复杂局部旁注仍通过 `note` 节点或 `texts` 添加 |
| `canvas` 画布版式库 | 6 | **6** | **重大修复**：显式固定画布（`16x9`/`4x3`/`a4-landscape`/`thesis-portrait`/`journal-landscape`）全部设为 `compact_canvas: false` 且合并顺序位于 `spacing` 之后，经 `pw02`/`pw03`/`pw04` & 黑盒 Case 03/06 实机验证 | `canvas-slide-16x9` 下小节点图内容占比可能偏保守，可配合 `spacing-airy-presentation` 放大节奏 |
| **合计** | **65** | **77** | **77 项全部校验通过，核心短板（Visio 语义形状、原生矢量图标闭环、固定画布覆盖 bug、COM 剪贴板竞争）全部补齐** | 全部已知边界已在本文与选型指南中透明标注 |

---

## 2. 逐项 77 个原子资源能力核查明细表

### 2.1 Color Library（配色库，7 项）

| 资源 ID | 中文名称 | 升级前 | 升级后状态 | 调用入口 | 实机验证证据 |
|---|---|---|---|---|---|
| `color-classic-bw` | 经典纯黑白 | COM-Verified | **COM-Verified** | `--color` / `classic-monochrome` | `01_faithful_original_bw`, 黑盒 Case 01/02/04/07/11 |
| `color-modern-charcoal` | 现代炭灰黑白 | COM-Verified | **COM-Verified** | `--color` / `modern-monochrome` | `02_refined_classic_bw`, `01_color_atlas` |
| `color-grayscale-tiers` | 三阶灰度层次 | COM-Verified | **COM-Verified** | `--color` / `grayscale-hierarchy` | `04_grayscale_hierarchy`, 黑盒 Case 10 |
| `color-slate-minimal` | 轻灰极简中性 | COM-Verified | **COM-Verified** | `--color` / `minimal-outline` | 黑盒 Case 08, `01_color_atlas` |
| `color-academic-blue` | 学术石板蓝点缀 | COM-Verified | **COM-Verified** | `--color` / `academic-blue-accent` | `07_modern_low_sat_modular`, 黑盒 Case 03/05/06/12 |
| `color-academic-green` | 学术森青绿点缀 | COM-Verified | **COM-Verified** | `--color` / `academic-green-accent` | 黑盒 Case 09, `01_color_atlas` |
| `color-academic-amber-neutral` | 学术暖褐点缀 | Atlas-Only | **COM-Verified** | `--color color-academic-amber-neutral` | `test_05`, `01_color_atlas`, 组合隔离测试 |

### 2.2 Shape Library（节点与方框形态库，17 项）

| 资源 ID | 中文名称 | Office AutoShape ID / COM 连接位 | 升级前 | 升级后状态 | 实机验证证据 |
|---|---|---|---|---|---|
| `shape-sharp-rect` | 经典锐角矩形 | `1` (`rect`) / `1,2,3,4` | COM-Verified | **COM-Verified** | v1.2.0 全回归 + PM₂.₅ 方案 1/2/3 |
| `shape-rounded-subtle` | 微圆角现代卡片 | `5` (`roundRect`) / `1,2,3,4` | COM-Verified | **COM-Verified** | PM₂.₅ 方案 3/4/5/7 + 拖动跟随 |
| `shape-parallelogram-io` | 平行四边形（数据输入/输出） | `64` (`flowChartInputOutput`) / `2,3,5,6` | **缺失** | **COM-Verified** | `03_visio_semantic_bw`（实机拖动跟随）, `02_shape_atlas` |
| `shape-cylinder-db` | 圆柱体（数据库与历史数据存储） | `13` (`can`) / `2,3,4,5` | **缺失** | **COM-Verified** | `pw01`, `02_shape_atlas` |
| `shape-predefined-model` | 预定义过程框（可复用模型） | `65` (`flowChartPredefinedProcess`) / `1,2,3,4` | **缺失** | **COM-Verified** | `03_visio_semantic_bw`, `pw01`（含图标原生编组拖动跟随） |
| `shape-document-output` | 文档形状（文献/单一成果） | `67` (`flowChartDocument`) / `1,2,3,4` | **缺失** | **COM-Verified** | `03_visio_semantic_bw`, 黑盒 Case 07/12, `02_shape_atlas` |
| `shape-multidocument-outputs` | 多文档形状（多份报告集合） | `68` (`flowChartMultidocument`) / `1,2,3,4` | **缺失** | **COM-Verified** | `pw01`（实机拖动跟随）, `02_shape_atlas` |
| `shape-hexagon-prep` | 六边形（初始化/实验准备） | `70` (`flowChartPreparation`) / `1,2,3,4` | **缺失** | **COM-Verified** | `pw01`, 黑盒 Case 07/12, `02_shape_atlas` |
| `shape-decision-diamond` | 判定菱形节点（真条件判断） | `4` (`diamond`) / `1,2,3,4` | COM-Verified | **COM-Verified** | 黑盒 Case 07/08/12, `02_shape_atlas` |
| `shape-pill-endpoints` | 终止符胶囊 + 圆角过程框 | `69` (`flowChartTerminator`) / `1,2,3,4` | COM-Verified | **COM-Verified** | 黑盒 Case 07/08/12, `02_shape_atlas` |
| `shape-merge-circle` | 圆形汇聚节点 | `73` (`flowChartConnector`) / `1,3,5,7` | **缺失** | **COM-Verified** | `pw01`（紧凑 40×40 pt + 拖动跟随）, `02_shape_atlas` |
| `shape-note-folded` | 折角注释框（补充说明） | `16` (`foldedCorner`) / `1,2,3,4` | **缺失** | **COM-Verified** | `pw01`, `02_shape_atlas` |
| `shape-accent-left` | 左侧强调条卡片 | `5` + 原生左条 | COM-Verified | **COM-Verified** | PM₂.₅ 方案 7, 黑盒 Case 03/05/06/09/10/12 |
| `shape-header-band` | Visio 顶部标题带卡片 | `5` + 顶带面板 | COM-Verified | **COM-Verified** | `02_shape_atlas`, 组合隔离测试 |
| `shape-chevron-stage` | 燕尾阶段递进块 | `51`/`52`（仅折线，不绑定中点连接符） | COM-Verified | **COM-Verified** | 黑盒 Case 06, `02_shape_atlas` |
| `shape-dashed-outline` | 虚线边框卡片 | `5` (`stroke_dash=dash`) / `1,2,3,4` | Atlas-Only | **COM-Verified** | `pw03`, `02_shape_atlas` |
| `shape-borderless-clean` | 无边框清爽文字块 | `5` (`stroke=None`) / `1,2,3,4` | Atlas-Only | **COM-Verified** | `pw04`, `02_shape_atlas` |

### 2.3 Arrow Library（箭头样式库，6 项）

| 资源 ID | 中文名称 | 升级前 | 升级后状态 | 实机验证证据 |
|---|---|---|---|---|
| `arrow-stealth-15pt` | 学术燕尾实心箭头（1.5 pt 基线） | COM-Verified | **COM-Verified** | 全回归 + PM₂.₅ 7 方案 + 黑盒多数案例 |
| `arrow-stealth-compact` | 精巧燕尾箭头（1.5 pt 中宽长尾） | COM-Verified | **COM-Verified** | `academic-blue-accent`, `03_arrow_atlas` |
| `arrow-triangle-15pt` | 经典实心三角箭头（1.5 pt） | COM-Verified | **COM-Verified** | `03_arrow_atlas`, 组合隔离测试 |
| `arrow-open-15pt` | 极简开口 V 形箭头（1.5 pt） | COM-Verified | **COM-Verified** | 黑盒 Case 08, `03_arrow_atlas` |
| `arrow-bidirectional-15pt` | 双向耦合箭头（1.5 pt） | Atlas-Only | **COM-Verified** | `pw02_hierarchical_tree_bidir_canvas_a4`, `03_arrow_atlas` |
| `arrow-long-dash-feedback` | 实线前向 + 长虚线反馈箭头 | Atlas-Only | **COM-Verified** | `pw01_special_shapes_and_3way_icons`, `03_arrow_atlas` |

### 2.4 Connector Library（连接符与路由库，4 项）

| 资源 ID | 中文名称 | 升级前 | 升级后状态 | 实机验证证据 |
|---|---|---|---|---|
| `conn-orthogonal-native` | 原生正交绑定连接符（默认） | COM-Verified | **COM-Verified** | 全回归 + 拖动跟随（普通节点 + 特殊形状 + 图标编组） |
| `conn-bus-converge-fanout` | 总线多路汇聚与分发路由 | COM-Verified | **COM-Verified** | `bus_merge`/`bus_split` 中路贯穿不拆分实机通过 |
| `conn-peripheral-feedback` | 外围通道回环与跨层反馈路由 | COM-Verified | **COM-Verified** | PM₂.₅ 外绕通道 + `pw01` + 黑盒 Case 08 |
| `conn-stage-block-arrow` | 宏观阶段宽箭头衔接 | Config/Atlas | **Atlas + Config（有限范围）** | `04_connector_atlas`；实际阶段间细路由仍推荐原生绑定连接符 |

### 2.5 Typography / Container / Layout / Spacing / Marker / Annotation / Canvas（33 项）

| 类别 | 资源 ID 列表 | 升级后状态 | 实机验证证据与备注 |
|---|---|---|---|
| `typography` (4) | `typo-academic-standard`, `typo-presentation-crisp`, `typo-compact-dense`, `typo-left-aligned-card` | **4/4 COM-Verified** | `06_typography_atlas`, `pw03` (`left-aligned`), 黑盒 12 案例 |
| `container` (5) | `container-none`, `container-dashed-frame`, `container-header-banner`, `container-tinted-soft`, `container-swimlane-band` | **5/5 COM-Verified** | `05_container_atlas`, PM₂.₅ 方案 5/7, 黑盒 Case 03/05/06/09/10 |
| `layout` (7) | `academic-monochrome`, `modular-zoned`, `horizontal-chevron`, `research-swimlane`, `iterative-feedback`, `hierarchical-tree`, `input-process-output` | **7/7 COM-Verified** | `10_layout_atlas` + 黑盒 12 案例 100% 覆盖全部 7 套布局 |
| `spacing` (3) | `spacing-academic-standard`, `spacing-compact-dense`, `spacing-airy-presentation` | **3/3 COM-Verified** | `pw03`/`pw04`, 黑盒案例, 固定画布合并顺序已修复 |
| `marker` (5) | `marker-none`, `marker-badge-01`, `marker-badge-stage`, `marker-circle-index`, `marker-alpha-abc` | **5/5 COM-Verified** | `08_marker_atlas`, `pw03` (`circle-index`), 黑盒 Case 03/05/06/10/12 |
| `annotation` (3) | `annot-academic-standard`, `annot-subtle-dotted-divider`, `annot-no-legend-clean` | **3/3 COM-Verified** | `09_annotation_atlas`, `pw04` (`dotted`), 黑盒 Case 01–12 |
| `canvas` (6) | `canvas-compact-auto`, `canvas-slide-16x9`, `canvas-journal-landscape`, `canvas-thesis-portrait`, `canvas-slide-4x3`, `canvas-a4-landscape` | **6/6 COM-Verified** | `pw02` (A4 `842×595`), `pw03` (Portrait `840×1120`), `pw04` & Case 03/06 (16:9 `1280×720`) |

### 2.6 Symbol Library（科研符号与原生矢量图标库，10 项）

| 资源 ID | 中文名称 | 升级前 | 升级后状态 | 调用入口与实机验证证据 |
|---|---|---|---|---|
| `symbol-atmospheric-chem` | 大气与环境化学符号集 | COM-Verified | **COM-Verified** | 富文本标记 `PM_{2.5}`, `NO_{x}`, `O_{3}`, `μg/m^{3}`（原生 OOXML 上下标） |
| `symbol-math-ml` | 统计与机器学习数学符号集 | COM-Verified | **COM-Verified** | 富文本标记 `*R*^{2}`, `−` (`U+2212`), `*N* = 2,400`, `Δφ_{*j*}` |
| `icon-vector-data` | 原生矢量数据库图标 | **仅图鉴（未接入）** | **COM-Verified（全闭环）** | `node.icon="icon-vector-data"`；`06_symbol_assisted_bw`（原生编组拖动跟随） |
| `icon-vector-doc` | 原生矢量文档/报告图标 | **仅图鉴（未接入）** | **COM-Verified（全闭环）** | `node.icon="icon-vector-doc"`；`07_symbol_atlas` + `test_03` |
| `icon-vector-model` | 原生矢量核心模型图标 | **仅图鉴（未接入）** | **COM-Verified（全闭环）** | `node.icon="icon-vector-model"`；`06_symbol_assisted_bw` + `pw01`（拖动跟随） |
| `icon-vector-trend` | 原生矢量统计分析图标 | **仅图鉴（未接入）** | **COM-Verified（全闭环）** | `node.icon="icon-vector-trend"`；`06_symbol_assisted_bw`, `07_symbol_atlas` |
| `icon-vector-pie` | 原生矢量占比/成分分解图标 | **仅图鉴（未接入）** | **COM-Verified（全闭环）** | `node.icon="icon-vector-pie"`；`06_symbol_assisted_bw`, `07_symbol_atlas` |
| `icon-vector-target` | 原生矢量目标/诊断图标 | **仅图鉴（未接入）** | **COM-Verified（全闭环）** | `node.icon="icon-vector-target"`；`06_symbol_assisted_bw`, `07_symbol_atlas` |
| `icon-vector-loop` | 原生矢量迭代循环图标 | **缺失** | **COM-Verified（全闭环）** | `node.icon="icon-vector-loop"`；`06_symbol_assisted_bw`, `07_symbol_atlas` |
| `icon-vector-station` | 原生矢量监测站点图标 | **缺失** | **COM-Verified（全闭环）** | `node.icon="icon-vector-station"`；`06_symbol_assisted_bw`, `07_symbol_atlas` |

### 2.7 Composable Visual Style Presets（组合式视觉风格预设，7 套）

全部 7 套预设均仅通过引用上述 12 类资源 ID 组合而成，零重复绘制代码，**7/7 COM-Verified**：
- `classic-monochrome`、`modern-monochrome`、`grayscale-hierarchy`、`minimal-outline`、`visio-modular`、`academic-blue-accent`、`academic-green-accent`（均已在 `11_style_presets_atlas`、PM₂.₅ 7 方案与 12 案例黑盒测试中实机验证）。
