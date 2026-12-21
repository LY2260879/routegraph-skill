# RouteGraph 科研技术路线图设计选型与资源组合指南

> 本文档供用户与 AI Agent 在绘制科研技术路线图时作为**自主选型与组合决策规范**使用。所有推荐均严格遵循「语义结构决定布局模板，展示场景决定视觉风格与独立设计资源，用户参数覆盖具有最高优先级」原则。

---

## 一、核心设计架构：12 类独立资源库 × 7 套布局模板 × 7 套视觉预设

RouteGraph 采用正交解耦设计，统一引用 `assets/design_library/design_tokens.json` 中经过实机验证的基础参数（默认中黑英 Times、1.5 pt 框线与箭头、0.75 pt 虚线分隔、内容驱动最小充分矩形框、原生连接符自动跟随）：

1. **7 套布局结构模板（`assets/template_library/`）**——只负责空间拓扑与节点组织：
   - `academic-monochrome`：经典纵向多层级、多源汇聚、左右双路径方法学对比；
   - `modular-zoned`：Visio 模块化分区容器（自动或显式将阶段/对比栏装入带标题浅底容器）；
   - `horizontal-chevron`：横向 3–5 阶段五边形/燕尾递进条 + 阶段详情卡（极适合 16:9 PPT）；
   - `research-swimlane`：科研多泳道协同（水平分带 + 左侧泳道标 + 跨泳道正交交接）；
   - `iterative-feedback`：迭代反馈闭环（前向核心流 + 菱形判定门 + 外围带标签虚线回环）；
   - `hierarchical-tree`：层级树状研究框架（总科学问题 → 子课题 → 具体方法/指标）；
   - `input-process-output`：输入-处理-输出三栏横向框架（Elsevier/Visio 三栏标准）。

2. **12 类独立设计资源库（`assets/design_library/`，共 77 项原子资源）**——彼此职责解耦，支持单维替换与自由组合：
   - `color`（配色库，7 套）
   - `shape`（节点与方框形态库，**17 种**，含 Visio 启发式原生语义形状 `parallelogram`/`cylinder`/`predefined_process`/`document`/`multi_document`/`hexagon`/`merge_node`/`note` 及文本安全区补偿）
   - `arrow`（箭头样式库，6 种）
   - `connector`（连接符与路由库，4 种）
   - `typography`（字体与文字排版库，4 套）
   - `container`（模块与容器库，5 种）
   - `layout`（布局结构库，7 种）
   - `spacing`（间距与对齐规范库，3 套）
   - `symbol`（科研符号与原生矢量图标库，**10 项**：2 套原生上下标科学符号集 + 8 类接入 `node.icon` 的原生矢量图标，默认原生编组且拖动保持连接符跟随）
   - `marker`（编号与阶段标识库，5 种）
   - `annotation`（辅助标注与分隔库，3 套）
   - `canvas`（画布与版式库，6 种）

3. **7 套组合式视觉风格预设（`style_presets.json`）**——纯引用上述资源 ID 组合而成：
   - `classic-monochrome`（经典黑白学术风，等价 v1.2.0 期刊基线）
   - `modern-monochrome`（现代黑白极简风）
   - `grayscale-hierarchy`（多级灰度层次风）
   - `minimal-outline`（极简细线风）
   - `visio-modular`（Visio 风格模块化黑白风）
   - `academic-blue-accent`（学术石板蓝点缀风）
   - `academic-green-accent`（学术森青绿点缀风）

---

## 二、11 种科学语义关系的自动选型决策表

AI Agent 在收到科研文字或 `route-spec.v1` 后，先调用 `python scripts/reconstruction/design_advisor.py` 识别以下语义关系，再匹配对应布局模板：

| 科学语义关系 | 典型科研案例 | 推荐主布局模板 | 推荐备选布局 | 关键路由与节点策略 |
|---|---|---|---|---|
| `sequence`（顺序递进） | 线性实验/数据处理流程 | `horizontal-chevron`（PPT）/ `academic-monochrome`（论文） | `modular-zoned` | 贯穿直连原生连接符 |
| `parallel`（平行并列） | 双路径/多模块并行分析 | `academic-monochrome` / `research-swimlane` | `modular-zoned` | 同行等高协调对齐 |
| `branch`（条件分支） | 质量控制、显著性判定 | `iterative-feedback` | `hierarchical-tree` | `role: "decision"` 原生菱形 + 标注分支 |
| `convergence`（多源汇聚） | 多源观测输入融合入核心模型 | `academic-monochrome` / `input-process-output` | `modular-zoned` | `bus_merge` 贯穿直连不拆分 |
| `comparison`（方法学对比） | 传统方法 vs 本研究方法 | `academic-monochrome` / `modular-zoned` | — | 顶部共享输入 + 对齐双栏 + 0.75 pt 虚线分隔 |
| `hierarchy`（层级分解） | 基金总目标→子课题→方法指标 | `hierarchical-tree` | `modular-zoned` | `bus_split` 对称正交树 |
| `containment`（模块包含） | 多阶段/嵌套子系统架构 | `modular-zoned` | `input-process-output` | Visio 底层 `panels` 容器（保持节点顶层绑定） |
| `feedback`（迭代反馈） | 参数率定、模型-实验闭环 | `iterative-feedback` | `modular-zoned` | 外围独立通道 `feedback` 虚线回环 + 标签 |
| `data_sharing`（数据共享） | 顶部共享输入分流至多路径 | `academic-monochrome` / `modular-zoned` | `input-process-output` | `bus_split` / 侧边外绕通道 |
| `model_sharing`（模型共享） | 同一模型跨层支撑多个下游模块 | `academic-monochrome` / `modular-zoned` | — | 独立非重叠 `peripheral` 虚线外绕 + 图例 |
| `stage_progression`（阶段推进） | WP1–WP4 阶段性科研路线 | `horizontal-chevron` | `modular-zoned` | 五边形/燕尾阶段条 + 阶段编号徽标 |

---

## 三、按汇报/投稿场景推荐视觉风格

| 使用场景 | 首选风格预设 | 备选风格预设 | 避坑原则 |
|---|---|---|---|
| **期刊论文黑白投稿 / 学位论文** | `classic-monochrome` | `modern-monochrome` | 严守锐角/极克制灰度、0 阴影、0 渐变 |
| **科研组会 / 硕博答辩 PPT** | `academic-blue-accent` 或 `academic-green-accent` | `visio-modular` / `grayscale-hierarchy` | 坚持 60-30-10 单一低饱和主题色，避免彩虹多色 |
| **国家自然科学基金申报书** | `grayscale-hierarchy` 或 `visio-modular` | `academic-blue-accent` | 灰度打印仍具清晰层次、阶段编号一眼可读 |
| **高信息密度公式对比图** | `visio-modular` + `typo-compact-dense` | `minimal-outline` | 用顶部标题带或左侧强调条分层，绝不加粗厚黑框 |

---

## 四、单维资源自由替换示例（不改变科学内容与其他规范）

- **保持当前布局与线宽，仅更换配色**：
  `route_layout.py spec.json --template academic-monochrome --color color-academic-blue --out scene.json`
- **保持纯黑白，仅更换节点为左侧强调条微圆角卡片**：
  `route_layout.py spec.json --template academic-monochrome --shape shape-accent-left --out scene.json`
- **保持其他全部不变，仅更换箭头为极简开口箭头**：
  `route_layout.py spec.json --template academic-monochrome --arrow arrow-open-15pt --out scene.json`
- **保持当前黑白风格，仅增加 `01/02` 阶段编号**：
  `route_layout.py spec.json --template academic-monochrome --marker marker-badge-01 --out scene.json`
- **保持科学逻辑与公式不变，重新组织为模块化分区布局**：
  `route_layout.py spec.json --template modular-zoned --visual-style visio-modular --out scene.json`

---

## 五、最小 `route-spec.v1` 结构速查与克制使用红线

### 5.1 7 套布局模板对应的顶层 Schema 键速查

- **纵向层级 / 模块分区 / 迭代反馈 / 树状框架**（`academic-monochrome`、`modular-zoned`、`iterative-feedback`、`hierarchical-tree`）：使用 `tiers`（`row` / `hub` / `columns`）+ `connections`；如需显式模块背景框可加 `zones: [{"id": "...", "title": "...", "members": ["N1", "N2"]}]`。
- **横向燕尾阶段递进（`horizontal-chevron`）**：使用顶层 `stages: [{"id": "s1", "title": "阶段 1\n简短副标题", "nodes": [...]}]` + `connections`（连接符绑在阶段内部节点上，不直接绑在顶部燕尾条上）。
- **多泳道协同（`research-swimlane`）**：使用顶层 `lanes: [{"id": "l1", "title": "观测层", "nodes": [...]}]` + `connections`；若用 `tiers` 手动排泳道行，需配套声明 `zones` 并在长标题时优先用 `container-header-banner`。
- **输入-处理-输出三栏（`input-process-output`）**：使用顶层 `columns: [{"id": "in", "title": "输入", "nodes": [...]}, {"id": "proc", ...}, {"id": "out", ...}]`（或单个 `columns` 类型 tier），不要写成 3 个纵向 `row` tier。

### 5.2 节点级语义形状（`node.kind`）与矢量图标（`node.icon`）克制规范

- **克制红线**：普通过程节点默认保持矩形即可；单张技术路线图中非矩形语义形状建议不超过 **3–4 类**，仅在**真实条件判断**时使用 `diamond`，仅在**明确区分数据输入/数据库/可复用核心模型/文档成果**时使用 `parallelogram` / `cylinder` / `predefined_process` / `document` / `multi_document` / `hexagon` / `merge_node` / `note`。
- **原生矢量图标（可选）**：仅在核心数据端/模型/诊断/成果节点按需添加 `"icon": "icon-vector-model"`（或 `{"id": "icon-vector-data", "placement": "inside-left", "size_pt": 15, "native_group": true}`），绝不强制给所有节点都加图标。
- **徽章与斜边形状避坑**：`marker-badge-01` 等左上角徽标非常适合矩形与微圆角卡片；对于 `diamond`/`hexagon` 等斜边节点，建议省略独立徽标（或改用文本内编号）以免徽标落在外接框左上角空白处。
- **图例克制**：若全图仅包含单一实线箭头语义，建议搭配 `--annotation annot-no-legend-clean` 关闭冗余图例；当存在双语义（如实线前向 + 虚线反馈/外绕）时再开启简洁图例。
