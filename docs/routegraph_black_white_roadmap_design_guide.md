# RouteGraph 学术黑白技术路线图设计体系指南

> **定位**：学术黑白技术路线图是 RouteGraph 最核心的科研设计方向之一，面向硕博学位论文、国家自然科学基金（NSFC）申请书、高水平期刊投稿、科研技术报告与开题/中期考核。

---

## 一、不可漂移的基础设计参数基线（实机验证 v1.2.0 Tokens）

所有黑白路线图默认严格继承 `assets/design_library/design_tokens.json`：
- **画布与色彩**：纯白背景 `#FFFFFF`、纯黑文字 `#000000`、纯黑边框 `#000000`（零阴影、零渐变、零透明度）；
- **字体混排**：中文 **黑体（SimHei）** + 英文与数字 **Times New Roman**；
- **统一线宽**：节点边框 **`1.5 pt`**（常规与核心节点一致，核心节点以标题加粗/灰度/形状语义区分而非厚黑边框）、连接线与箭头 **`1.5 pt`**（默认 Stealth `lg/lg`）、辅助虚线分隔 **`0.75 pt`**；
- **内容驱动最小充分框**：`sizing.mode = "content_driven"`，水平内边距 **`0.4 cm`（11.34 pt）**、垂直内边距 **`0.25 cm`（7.09 pt）**，常规 `min_width = 110 pt`、`max_width = 460 pt`；特殊形状（平行四边形、圆柱体、预定义过程、文档、六边形、菱形）自动叠加文本安全区补偿；
- **字符与公式**：原生 OOXML 上下标，严格区分 ASCII 短横线 `-`（`U+002D`，用于 `2021-2025`、`10-12月`、`Counterfactual-SHAP`）与 Unicode 数学负号 `−`（`U+2212`，用于 `PM₂.₅,Obs − PM₂.₅,MN`、`−23.13 μg/m³`）。

---

## 二、学术黑白体系 7 种代表性组合参考（均复用同一底层引擎）

| 组合代号 | 组合名称 | 原子资源组合方式 | 典型科研适用场景 |
|---|---|---|---|
| **A** | 经典黑白矩形技术路线图 | `academic-monochrome` + `classic-monochrome`（锐角 `box`） | 期刊黑白投稿、硕博学位论文标准图 |
| **B** | Visio 启发式黑白语义形状图 | `academic-monochrome` + `color-classic-bw` + 节点级语义 `kind`（`parallelogram`/`predefined_process`/`box`/`document`） | 基金申请书、方法论核心模型与数据/产出角色辨识 |
| **C** | 黑白灰层次化技术路线图 | `academic-monochrome` + `grayscale-hierarchy`（三阶浅灰底色 + 左侧深灰强调条） | 复杂多阶段流程、灰度印刷仍需 3 秒抓重点 |
| **D** | 黑白模块分区技术路线图 | `modular-zoned` + `color-classic-bw` + `container-dashed-frame` | 多阶段/多子系统复杂路线图、方法学分栏对比 |
| **E** | 黑白多阶段研究技术路线图 | `horizontal-chevron` + `modern-monochrome` | 16:9 开题/中期答辩横向阶段总览 |
| **F** | 黑白双分支并行与汇聚路线图 | `academic-monochrome` + `bus_merge`/`bus_split` + `peripheral` 跨层共享 | 双路径归因对比、多源融合→双分支→多维产出 |
| **G** | 黑白科研符号辅助技术路线图 | `academic-monochrome` + `color-classic-bw` + 克制 `node.icon`（原生矢量图标 + 原生 `Group()`） | 需快速视觉锚点区分数据源/核心模型/诊断产出的技术报告 |

---

## 三、学术黑白与现代低饱和汇报风格的无缝转换

遵循「**内容逻辑不变，仅替换设计资源**」原则：
- 从学术黑白转现代蓝灰汇报：`--template modular-zoned --visual-style academic-blue-accent`
- 从现代汇报转期刊黑白投稿：`--template academic-monochrome --visual-style classic-monochrome`
- 切换前后通过 `design_advisor.verify_logical_equivalence()` 验证全部节点、公式、实/虚线语义与有向边拓扑 100% 等价。
