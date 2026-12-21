# RouteGraph Visio 启发式语义形状选型指南

> 本指南定义 17 种原生 PowerPoint 形状的推荐科研语义、文本安全区补偿规则、实机 COM 连接位与禁用反例。**所有语义映射均为推荐策略而非强制规定。**

---

## 一、核心科研语义形状对照表（全部经 PowerPoint COM 实机探测）

| 资源 ID | `kind` | PPT 原生形状常量 | 推荐科研语义 | 实测连接位 (`上/左/下/右`) | 文本安全区补偿 | 典型禁用/慎用场景 |
|---|---|---|---|---|---|---|
| `shape-sharp-rect` | `box` | `msoShapeRectangle (1)` | 通用研究任务、方法、处理步骤（**默认首选**） | `1 / 2 / 3 / 4` | 无（`1.0×`） | 需圆润汇报风格时 |
| `shape-rounded-subtle` | `round_rect` | `msoShapeRoundedRectangle (5)` | 研究阶段、功能模块、现代汇报卡片 | `1 / 2 / 3 / 4` | 无（`r ≤ 0.16`） | 严格锐角黑白投稿稿 |
| `shape-parallelogram-io` | `parallelogram` | `msoShapeFlowchartData (64)` | 多源数据输入、特征集、数据输出 | **`2 / 3 / 5 / 6`** | 左右各 `+14 pt`，宽 `×1.14` | 超长多行公式段落 |
| `shape-cylinder-db` | `cylinder` | `msoShapeCan (13)` | 数据库、历史观测档案、再分析数据集 | **`2 / 3 / 4 / 5`** | 顶部 `+15 pt`，高 `×1.18` | 普通计算步骤 |
| `shape-predefined-model` | `predefined_process` | `msoShapeFlowchartPredefinedProcess (65)` | 可复用核心模型（XGBoost/TreeSHAP/WRF） | `1 / 2 / 3 / 4` | 左右各 `+14 pt`，宽 `×1.08` | 极窄单列小框 |
| `shape-document-output` | `document` | `msoShapeFlowchartDocument (67)` | 文献、报告、单一研究结论产出 | `1 / 2 / 3(波浪偏移) / 4` | 底部 `+10 pt`，高 `×1.16` | 中间高频运算步骤 |
| `shape-multidocument-outputs` | `multi_document` | `msoShapeFlowchartMultidocument (68)` | 多份报告/多维成果集合 | `1 / 2 / 3 / 4` | 上右底补偿，高 `×1.22` | 单一步骤或窄列 |
| `shape-hexagon-prep` | `hexagon` | `msoShapeFlowchartPreparation (70)` | 实验初始化、情景重抽样准备、参数配置 | `1 / 2 / 3 / 4` | 左右各 `+14 pt`，宽 `×1.14` | 超长多行文本 |
| `shape-decision-diamond` | `diamond` | `msoShapeDiamond (4)` | **仅限真实条件判断与分支门** | `1 / 2 / 3 / 4` | 宽 `×1.42`，高 `×1.48` | **严禁作为无分支装饰节点** |
| `shape-pill-endpoints` | `pill` | `msoShapeFlowchartTerminator (69)` | 明确的研究起点与终点/汇总枢纽 | `1 / 2 / 3 / 4` | 左右各 `+10 pt`，宽 `×1.04` | 高密度多行长文本 |
| `shape-merge-circle` | `merge_node` | `msoShapeFlowchartConnector (73)` | 显式多路径逻辑汇聚算子（`+` / `Σ`） | **`1 / 3 / 5 / 7`** | 等宽高圆形（≥34 pt） | 长文字节点 |
| `shape-note-folded` | `note` | `msoShapeFoldedCorner (16)` | 参数补充说明、假设边界注释 | `1 / 2 / 3 / 4` | 右 `+10 pt` 避折角 | 主流程关键节点 |
| `shape-accent-left` | `round_rect` + bar | `5` + 原生左竖条 | 现代汇报核心模块强调 | `1 / 2 / 3 / 4` | 左 `+7.5 pt` 避强调条 | 极简纯线黑白稿 |
| `shape-header-band` | `round_rect` + band | `5` + 底层标题带 | 标题+公式双层模块化卡片 | `1 / 2 / 3 / 4` | 高 `+9 pt` 分层留白 | 单行短标签 |
| `shape-chevron-stage` | `pentagon`/`chevron` | `51` / `52` | 横向 3–5 阶段递进标题条 | `1 / 2 / 3 / 4` | 左右避燕尾尖角 | 需四向绑定连接的主框 |
| `shape-dashed-outline` | `round_rect` (dash) | `5`（虚线框） | 反事实/假设情景、可选步骤 | `1 / 2 / 3 / 4` | 同圆角矩形 | 全图滥用虚线框 |
| `shape-borderless-clean` | `round_rect` (no line) | `5`（无框） | 列底总结、无框减噪说明 | `1 / 2 / 3 / 4` | 同圆角矩形 | 需强锚点连接的核心节点 |

---

## 二、克制选型实战原则（以 PM₂.₅ 归因路线图为例）
在 `Visio 启发式黑白语义形状版` 中，**不要把全部 15 个节点都换成不同异形**，而是控制在 **3–4 种高语义辨识形状** 以内：
- **第 1 层（3 个观测数据输入）**：平行四边形 `parallelogram`（或圆柱体 `cylinder`）表达外部数据输入；
- **第 2 层（XGBoost 响应模型）**：预定义过程 `predefined_process` 突出跨分支可复用的核心算法模型；
- **第 3 层（左右双分支 6 个分析步骤）**：保持最清爽严谨的**标准矩形 `box`**（因为过程步骤多含双行说明，矩形可读性最高，避免视觉杂乱）；
- **第 4 层（定量诊断汇聚枢纽）**：微圆角矩形 `round_rect` 表达汇聚诊断阶段；
- **第 5 层（4 类定量研究成果）**：文档形状 `document` 表达定量分析结论产出。
