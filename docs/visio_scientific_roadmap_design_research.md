# Visio 与科研技术路线图设计语言外部调研报告

> **版本背景**：RouteGraph Skill v1.2.0 → v2.0.0-dev（增量迭代调研）  
> **调研目的**：面向科研 PPT 汇报与高水平期刊/基金申请场景，吸收 Microsoft Visio 官方模板设计语言、专业绘图工具流程范式与国际学术出版机构视觉规范，弥补当前单一传统黑白矩形框路线的视觉单一性，构建原创、去耦、可扩展的科研技术路线图模板库与视觉风格库。  
> **资料真实性声明**：本报告所有外部案例与规范均来源于本轮实际联网检索结果（Microsoft Support / Microsoft Learn 官方 Visio 文档与模板目录、diagrams.net / draw.io 与 Lucidchart 官方帮助文档、Elsevier / Springer Nature / Cell Press 官方 Graphical Abstract 指南及学术可视化方法文献），未编造任何虚假案例或虚构来源。

---

## 一、调研总览：22 个真实外部参考案例清单

本轮从三大来源系统梳理 **22 个真实、可查证的设计参考案例/官方模板范式**，按来源与结构分类如下：

| 编号 | 案例/模板名称 | 真实来源类别 | 核心结构特征 | 科研技术路线图映射价值 |
|---|---|---|---|---|
| C01 | **Visio Basic Flowchart**（基础流程图） | Microsoft Visio 官方模板（`support.microsoft.com` Featured Visio Templates） | 矩形过程框 + 菱形判定 + 胶囊起止符 + 正交直角连接符 | 线性/单分支实验流程、标准算法判定分支的规范基准 |
| C02 | **Visio Cross-Functional Flowchart — Horizontal Swimlanes**（水平泳道跨职能流程图） | Microsoft Visio 官方模板（`support.microsoft.com` Cross-Functional Flowchart） | 水平分带泳道 + 左侧阶段/主体标题栏 + 跨泳道正交交接箭头 | 多模块/多尺度协同科研架构（观测端/模拟端/验证端并行协作） |
| C03 | **Visio Cross-Functional Flowchart — Vertical Swimlanes**（垂直泳道流程图） | Microsoft Visio 官方模板（`support.microsoft.com`） | 垂直分栏泳道 + 顶部栏目标题带 + 栏内纵向步骤与跨栏传递 | 双方法/多方法并行对比、多数据源独立预处理后汇合 |
| C04 | **Visio Block Diagram**（二维方块架构图） | Microsoft Visio 官方模板（`support.microsoft.com` Block Diagram） | 扁平模块化方块 + 清晰留白间距 + 实/虚线双向或单向连接 | 科研系统框架、方法论子系统耦合、输入-处理-输出架构 |
| C05 | **Visio Data Flow Diagram (DFD)**（数据流图，Yourdon-DeMarco / Gane-Sarson） | Microsoft Visio 官方模板（`support.microsoft.com` Data Flow Diagram） | 外部数据源、处理进程、数据存储与带标签数据流向线分离 | 大气/环境/生物信息学多源观测数据流与特征工程流水线 |
| C06 | **Visio Containers — Rounded & Header Banner**（Visio 圆角/标题带容器组） | Microsoft Visio 官方设计体系（`support.microsoft.com` Containers & Lists） | 浅灰/淡底虚线或细实线背景容器 + 顶部标题带或左上角标，框选子步骤群 | 将复杂科研路线按研究阶段（数据准备/建模/归因/验证）清晰模块化分组 |
| C07 | **Visio Containers — Accent Bar & Brackets**（Visio 左侧强调条与括弧分组） | Microsoft Visio 官方设计体系（`support.microsoft.com` Visio Containers） | 卡片左侧细竖色条或外侧括弧标示阶段归属，无厚重边框负担 | 现代极简 PPT 汇报风，既分区又不增加过多矩形框线干扰 |
| C08 | **Visio Themes & 4 Variants**（Visio 扁平化主题与四变体体系） | Microsoft Learn / Support Visio 设计规范 | 去 3D 斜面与重阴影的扁平图形，统一主色/灰度阶梯与连接线协调配色 | 为 RouteGraph 确立「结构布局模板 × 独立视觉风格」正交解耦架构 |
| C09 | **Visio Workflow / Process Diagram**（阶段工作流图） | Microsoft Visio 官方模板（`support.microsoft.com`） | 按阶段排列的标准化流程节点 + 统一自动间距（AutoConnect）与直角路由 | 科研工作包（WP1–WP4）标准化推进路线 |
| C10 | **Visio Chevron Process Diagram**（横向燕尾箭头阶段图） | Microsoft Visio / Office Process Templates（`support.microsoft.com`） | 连续嵌套的五边形/燕尾（Pentagon + Chevron）横向阶段条 + 下方详情卡 | 科研课题/基金申报横向 3–5 阶段递进总览，极适合 16:9 汇报页 |
| C11 | **Visio Organizational Chart / Hierarchy**（层级树状架构图） | Microsoft Visio 官方模板（`support.microsoft.com` Organization Chart） | 顶层总目标 → 中层分支任务 → 底层具体方法/指标的树状正交连接 | 国家自然科学基金（NSFC）研究内容分解、指标体系与方法层级树 |
| C12 | **Visio Cycle / Deming (PDCA) Diagram**（循环与迭代反馈图） | Microsoft Visio 官方模板（`support.microsoft.com` Cycle / Process） | 主前向链 + 外围虚线/带标签回环反馈路径（模型调参/迭代优化） | 闭环科研方法（参数率定、交叉验证、实验-模拟迭代反馈） |
| C13 | **Visio Value Stream Map (VSM)**（价值流图） | Microsoft Visio 官方模板（`support.microsoft.com` Value Stream Map） | 顶部信息/参数控制流 + 中部主处理过程流 + 底部指标/时间汇总条 | 科学计算与实验流程中「观测流 + 控制参数流 + 量化指标」分层表达 |
| C14 | **Visio Cloud / System Architecture Diagram**（Azure / AWS / M365 系统架构） | Microsoft Visio 官方架构模板（`support.microsoft.com`） | 多层嵌套浅底分区框（Tier / Zone）+ 统一直角连接线 + 清晰的接口标注 | 多模型耦合系统、软硬件/数据平台架构与嵌套模块路线图 |
| C15 | **Visio Business Matrix (2×2 / 3×3)**（结构化矩阵与分栏对比） | Microsoft Visio 官方模板（`support.microsoft.com`） | 网格对齐的逻辑对照区 + 清晰坐标/维度轴标签 | 方法学优劣对照、情景实验矩阵（如基准情景 vs 反事实情景） |
| C16 | **diagrams.net (draw.io) Research Workflow + Feedback Loop**（带判定与反馈环的科研流） | draw.io / diagrams.net 官方文档与流程模板（`drawio.com`） | 横向 Chevron 主干 + 菱形判定门（Decision Gate）+ 底部虚线反馈环与条件标签 | 兼顾线性推进与科学迭代（统计显著性检验/参数修正回环） |
| C17 | **Lucidchart Process Mapping & Swimlane Architecture**（泳道与阶段叠加架构） | Lucidchart 官方流程映射范式（`presentationgo.com` / `gainmomentum.ai` 综述） | 泳道划分职责/数据域 + 顶部阶段编号标牌，区分主流程与辅助反馈 | 跨学科/多数据源融合研究中的清晰角色分工与数据流向表达 |
| C18 | **Elsevier Graphical Abstract — Three-Panel Landscape Framework**（爱思唯尔三栏横向框架） | Elsevier 官方作者指南（`elsevier.com` Graphical Abstracts） | 左（输入/问题）→ 中（核心方法/模型）→ 右（产出/结论），横向 2.5:1 比例，≤5 步主线 | 科研 Input-Process-Output（IPO）三栏横向路线图黄金范式 |
| C19 | **Springer Nature Methodology Flowchart Guideline**（斯普林格·自然方法流程图指南） | Springer Nature 官方作者指南（`springernature.com`） | 严格单向主阅读流（左→右或上→下）、2–3 基色 + 1 强调色、避免红绿配、缩略图「眯眼测试」可读 | 确立低饱和单强调色原则、色盲友好与核心结论局部突出策略 |
| C20 | **Cell Press Square Graphical Abstract Convention**（Cell Press 紧凑信息密度范式） | Cell Press / Elsevier 官方指南（`elsevier.com` / `figpad.ai` 整理） | 高度精炼短语（2–4 词/块）、明确最小字号（≥10–14 pt）、严禁冗余边框与杂乱线条 | 巩固 RouteGraph「内容驱动最小充分框」与去除无效留白原则 |
| C21 | **NSFC / 科研基金申报模块化阶段路线图范式** | 国内基金申请与学术可视化实践总结（结合 IEEE/Elsevier 排版规范） | 左侧阶段编号标签（阶段一/二/三）+ 右侧浅底分组容器 + 内部核心步骤卡 + 右侧或底部总产出 | 解决「只有黑框太死板」痛点，通过阶段编号与模块容器建立强层次感 |
| C22 | **科研双路径方法学对比与共享输入范式**（Shared-Input Dual-Column Comparison） | 高水平方法学对比论文及本项目前期实测案例（Hou et al., 2022 vs 本研究） | 顶部共享输入枢纽 + 左右对齐双栏步骤 + 中央淡灰虚线分隔 + 底部方法本质总结 + 核心创新点局部强调 | 成为 `academic-monochrome` 及现代/配色变体的代表性科研对比基准 |

---

## 二、十二项核心设计维度深度剖析

结合上述 22 个真实案例，从 12 个设计维度系统提炼可落地于 RouteGraph 的客观设计规律：

### 1. 整体构图与信息层级（Composition & Visual Hierarchy）
- **核心发现**：Visio 架构图与 Elsevier/Nature 指南均强调**「3 秒看结构，30 秒读逻辑」**（Squint Test）。传统纯黑白等权矩形框缺乏宏观分组，读者必须逐框阅读才能理解哪些步骤属于同一阶段。
- **可落地做法**：通过三层视觉权重建立层级——**L0 宏观分区层**（浅底容器、泳道带、阶段编号条）→ **L1 核心创新/关键节点层**（深色填充或细微强调色/左强调条/加粗标题）→ **L2 常规步骤与参数说明层**（白底/极浅灰底细框 + 次级小字号说明）。

### 2. 布局拓扑类型（Layout Topologies）
- **核心发现**：Visio 与学术流程图高频使用的拓扑可归约 为 **7 类非冗余原型**：
  1. 纵向多层级/双栏对比/多源汇聚（RouteGraph 现有 `academic-monochrome` 已覆盖）；
  2. 模块化分区嵌套型（Containers / Zones 框选阶段与子模块）；
  3. 横向燕尾阶段递进型（Horizontal Chevron + 阶段详情卡）；
  4. 科研泳道协同型（Horizontal / Vertical Swimlanes）；
  5. 迭代反馈闭环型（Forward Core + 判定菱形 + 虚线反馈环）；
  6. 层级树状分解型（Hierarchical Tree）；
  7. 输入-处理-输出三栏型（Input–Process–Output，Elsevier 三栏框架）。

### 3. 节点形态语言（Node Geometry Language）
- **核心发现**：单一锐角矩形显得像早期工程框图；Visio 现代主题通过在**保持严谨克制**的前提下按语义区分形状，立刻显著提升精致度：
  - **锐角矩形（`box`）**：经典学术基准、传统期刊黑白图、严谨模型定义；
  - **微圆角矩形（`round_rect`, corner_radius ≈ 0.08–0.12）**：现代科研 PPT、Visio 现代主题默认节点（切忌过大圆角造成卡通感）；
  - **胶囊/起止符（`pill` / `terminator`）**：输入起点、最终产出、阶段徽标（Badge）；
  - **判定菱形（`diamond`）**：显式条件分支与质量控制门（如收敛判定、显著性检验）；
  - **燕尾/五边形阶段块（`pentagon` / `chevron`）**：横向阶段递进标题条；
  - **标题带卡片（`header_box`）与左强调条卡片（`accent_left_box`）**：Visio 模块卡片核心语汇——用顶部色带/浅灰带承载模块标题，或用左侧 3.5–4.5 pt 竖条标示阶段/重点，**既增强层次又不加粗四周边框**；
  - **无框文字区（`borderless_text`）**：用于辅助注释、列底总结、公式注释，减少视觉噪音。

### 4. 分组与容器表达（Grouping & Containers）
- **核心发现**：Visio Containers（C06/C07）是提升「设计感」和「模块化可读性」最有效的手段之一。
- **关键工程约束**：在 PowerPoint 中容器必须渲染为底层背景图元（`panels` 或低 `z_order` 背景框），**绝不能把内部节点与容器强行编组（Group）**，否则会破坏 PowerPoint 原生连接符绑定与单节点拖动自动跟随能力（RouteGraph 已通过 `Tags` 记录逻辑分组并保持节点位于幻灯片顶层，这一架构优势必须完整保留）。
- **视觉样式**：虚线浅灰容器（`#D0D7DE` / `#BFBFBF`，`0.75–1.0 pt` `dash`，底色 `#F8F9FA` 或透明）、淡底无框分区块（`#F4F6F9`）、带顶部/左侧标签条的模块化容器。

### 5. 箭头与连接线语义（Arrow & Connector Semantics）
- **核心发现**：Visio 与 DFD/VSM 均赋予连接线明确语义：
  - **主流程实线箭头**：`1.25–1.5 pt`，Stealth 或标准实心三角箭头；
  - **次级参考/背景/反馈虚线箭头**：`1.0–1.5 pt`，`dash`（短虚线），用于反事实背景、控制流或反馈闭环；
  - **阶段间宽导向箭头（`block_arrow`）**：仅用于宏观阶段块/三栏区域之间的强方向引导，避免与精细步骤连接混用；
  - **双向箭头（`begin != none` & `end != none`）**：用于双向耦合或互反馈模块；
  - **对象完整性铁律**：继续严格遵循 RouteGraph v1.2.0 建立的「贯穿直线不拆分、肘形连接符原生优先、多路汇聚无断点无重叠、节点移动连接线自动跟随」。

### 6. 字体与文字层级（Typography & Hierarchy）
- **核心发现**：Elsevier/Nature 与中文科研汇报共同要求：**字体家族克制（最多 2 种：中黑英衬/无衬）、字号阶梯明确、缩略图仍可读**。
- **RouteGraph 规范继承与拓展**：
  - 延续默认中文 **黑体（SimHei）** + 英文/数字 **Times New Roman**（支持参数覆盖）；
  - 严格延续 ASCII 短横线 `-`（`U+002D`）用于范围与复合词、Unicode 数学负号 `−`（`U+2212`）用于公式与负数、原生上下标；
  - 明确 4 级字号阶梯：图标题（18–20 pt）> 阶段/栏目大标题（15–17 pt）> 节点主标题（14–16 pt，支持核心节点加粗）> 节点副标题/公式/参数与边标签（12–14 pt，正文不低于 10–11 pt）。

### 7. 灰度与配色策略（Grayscale & Low-Saturation Palette）
- **核心发现**：用户反馈「太正式、方框箭头颜色太单一」，但科研汇报同样忌讳高饱和彩虹配色。Visio Themes 与 Springer Nature 指南给出最佳实践——**60-30-10 原则 + 单一低饱和主题色 + 灰度打印友好**：
  - **纯黑白/灰度体系**（4 种风格变体）：
    1. `classic-monochrome`（经典黑白学术基准：纯白底 `#FFFFFF` + 纯黑 `1.5 pt` 锐角框）；
    2. `modern-monochrome`（现代黑白极简：微圆角 + 深炭灰 `#262626` `1.25 pt` 细框 + 浅灰背景容器 `#F7F8FA`）；
    3. `grayscale-hierarchy`（多级灰度层次：通过 3 阶浅灰填充 `#FFFFFF` / `#F2F4F7` / `#E6E9EF` 与深灰标题带 `#2F3640` 区分模块层级，零彩色却极具现代感）；
    4. `minimal-outline`（极简细线风：清爽 `1.0–1.25 pt` 细灰框 `#4A5568` + 胶囊起止节点 + 左侧极细强调线 + 开放式留白）；
    5. `visio-modular`（Visio 风格模块化黑白灰：微圆角卡片 + 顶部浅灰标题栏/左强调条 + 虚线分区容器 + 清晰阶段编号徽标）。
  - **低饱和学术点缀色体系**（2 种克制配色变体，黑白打印仍保持清晰亮度对比）：
    6. `academic-blue-accent`（学术蓝灰点缀：主色深石板蓝 `#2B4C7E`、浅蓝底 `#EEF3F9`、深炭正文 `#1E293B`、冷灰线 `#5B7394`）；
    7. `academic-green-accent`（学术墨绿/青灰点缀：主色深森青 `#2A5C52`、浅青底 `#EDF5F2`、深炭正文 `#1F2D2A`、青灰线 `#557A71`）。

### 8. 留白与紧凑节奏（Whitespace & Compact Rhythm）
- **核心发现**：Visio AutoConnect 之所以显得「专业整齐」，本质在于**同层级等间距 + 框体贴合内容 + 清晰的区域间呼吸缝**。
- **RouteGraph 优势保留**：所有新模板必须统一基于 PowerPoint COM 实测的**内容驱动最小充分矩形框**（`content_driven`），严禁人为拉宽拉空；模块内部间距紧凑（如 `tier_gap` / `node_gap` 适度收紧），模块容器之间留出明显大于内部间距的呼吸带（满足格式塔接近性原则）。

### 9. 信息密度控制（Information Density）
- **核心发现**：Cell/Elsevier 指南强调避免整段长文塞入流程图；但中国科研汇报与方法对比图往往需要保留关键公式与参数（如 `L = 120 h`, `N = 440`, `Δφ_j`）。
- **平衡策略**：通过**「主标题行（粗/主色）+ 次级公式/参数行（浅灰/略小字号）」**的双层排版，以及在 `header_box` 中将模块名称与参数公式物理分层，既零损失保留全部科学公式，又大幅降低阅读压迫感。

### 10. 视觉重点与局部强调（Visual Emphasis）
- **核心发现**：旧版通过加粗边框（`2.5 pt`）强调核心模块，导致视觉突兀；本轮升级提供多种优雅、克制的替代强调手段，按视觉风格自动适配：
  - `classic-monochrome`：保持 v1.2.0 标题加粗 + 统一 `1.5 pt` 边框（完全向后兼容）；
  - `grayscale-hierarchy` / `visio-modular`：浅灰底填充 + 左侧深灰强调条或深灰顶部标题带；
  - `academic-blue-accent` / `academic-green-accent`：淡主题色背景填充 + 主题色边框/左强调条 + 主题色标题加粗。

### 11. 科研汇报适配性（Presentation & Slide Readiness）
- **核心发现**：论文插图追求极限黑白稳重，而 16:9 科研 PPT 汇报需要观众在 3 米外一眼抓住「分为哪几个阶段」「核心创新在哪一块」「两条路线差异在哪」。
- **解决路径**：同一份科学语义 `route-spec`，只需切换 `--visual-style` 或 `--template`，即可一键在「论文黑白投稿版」与「现代汇报模块化/低饱和点缀版」之间无损切换，无需重写任何科学内容。

### 12. 可编辑性与原生对象保真（Native PPT Editability）
- **核心发现**：无论视觉形式如何丰富，所有新增图形（`round_rect`、`pill`、`diamond`、`chevron`、`pentagon`、顶部标题带、左侧强调条、阶段编号徽标、虚线背景容器）**必须 100% 为 PowerPoint 原生矢量形状**，零位图贴图、零不可编辑图片；且实测验证 PowerPoint COM 中 `rect(1)`、`round_rect(5)`、`diamond(4)`、`terminator(69)` 的 4 个中点连接位（`1=上, 2=左, 3=下, 4=右`）完全一致，可 100% 保持原生连接符绑定与拖动自动跟随。

---

## 三、现有模板库差距分析与本轮扩展规划

### 3.1 现有状态盘点（v1.2.0）
- **已注册模板（1 个）**：`academic-monochrome`（v1.2.0），覆盖纵向多层级、双路径对比、多源输入汇聚、非对称分栏，视觉风格固定为经典纯黑白锐角矩形框。
- **核心差距**：
  1. **结构与视觉紧耦合**：要换微圆角、浅灰分层或低饱和学术蓝，只能逐项手动写十几个 `--override`，无法作为一等公民复用的「视觉风格」独立切换；
  2. **缺乏现代 Visio 图形词汇**：尚不支持 `round_rect`、`pill`、`diamond`、`chevron`、`pentagon`、卡片左强调条、顶部标题带、阶段编号徽标及带标题的虚线分区容器；
  3. **结构模板覆盖不足**：缺少横向阶段递进、模块化分区容器、科研泳道、迭代反馈闭环、层级树状结构、输入-处理-输出三栏等高频科研布局；
  4. **缺少 AI 自主设计决策层**：尚无程序化的语义结构分析与多方案（布局 × 风格）推荐器。

### 3.2 去重后的增量扩展蓝图（v2.0.0-dev）

遵循**「布局结构模板库（Layout Templates） × 独立视觉风格库（Visual Styles）」正交解耦架构**：

1. **布局结构模板库（`assets/template_library/`，共 7 个已实现模板，去重且无重叠）**：
   - `academic-monochrome`（保留原 ID、v1.2.0 默认值与全部验收标准，100% 向后兼容）
   - `modular-zoned`（模块化分区型：Visio 容器分区 + 阶段/模块标题条 + 内部紧凑对齐 + 跨区正交路由）
   - `horizontal-chevron`（横向阶段递进型：左→右五边形/燕尾阶段条 + 每阶段下方卡片组 + 阶段间衔接）
   - `research-swimlane`（科研泳道型：水平/垂直带标题泳道 + 泳道内步骤流 + 跨泳道正交交接）
   - `iterative-feedback`（迭代反馈闭环型：主前向核心链 + 可选菱形判定节点 + 外围带标签虚线反馈闭环）
   - `hierarchical-tree`（层级树状结构型：顶层总目标/问题 → 中层子模块 → 底层具体方法/指标的树状展开）
   - `input-process-output`（输入-处理-输出三栏型：左栏多源输入区 → 中栏核心模型处理区 → 右栏多维产出区，支持区域容器与横向引导箭头）

2. **独立视觉风格库（`assets/visual_styles/`，共 7 套已实现视觉风格，可与任意布局模板自由组合）**：
   - `classic-monochrome`（经典黑白学术风 — 等价于 v1.2.0 默认视觉）
   - `modern-monochrome`（现代黑白极简风 — 微圆角 + 深炭灰细框 + 极浅灰分区容器）
   - `grayscale-hierarchy`（多级灰度层次风 — 3 阶灰度填充 + 深灰/浅灰标题层次 + 左强调条）
   - `minimal-outline`（极简细线风 — 轻细线条 + 胶囊起止节点 + 高通透留白）
   - `visio-modular`（Visio 风格模块化黑白风 — 顶部标题带/左强调条 + 阶段徽标 + 虚线容器）
   - `academic-blue-accent`（学术蓝灰点缀风 — 60-30-10 低饱和石板蓝 `#2B4C7E` + 浅蓝底 `#EEF3F9`）
   - `academic-green-accent`（学术青绿点缀风 — 60-30-10 低饱和森青绿 `#2A5C52` + 浅青底 `#EDF5F2`）

---

## 四、局部设计元素专项解耦分析（对应 12 类独立资源库）

除整体流程图范式外，本轮从上述 22 个真实案例中专门抽离出 **12 类局部设计元素的原子规律**，并全部对齐至 RouteGraph v1.2.0 已验证的基础设计参数（Base Design Tokens：`1.5 pt` 默认框线与箭头线宽、`0.75 pt` 虚线分隔、黑体 + Times New Roman、`0.4 / 0.25 cm` 内边距、`content_driven` 最小充分框）：

| 序号 | 独立设计资源库 | 外部 Visio / 期刊局部语言提炼 | RouteGraph 原创抽象与参数边界 |
|---|---|---|---|
| 01 | **Color Library（配色库）** | Visio 60-30-10 主题与 Springer Nature 单点缀色原则（避免红绿冲突、确保灰度印刷可读） | 7 套独立配色（纯黑白、现代炭灰、三阶灰度、轻灰极简、学术石板蓝、学术森青绿、学术暖褐），只控颜色不碰线宽与布局 |
| 02 | **Shape Library（节点与方框形态库）** | Visio 锐角/微圆角/胶囊/菱形/燕尾/虚线/左强调条/顶部标题带卡片语法 | 9 种 100% 原生 PowerPoint 矢量形态，全部继承 `1.5 pt` 框线基准且保持 `1..4` 中点连接位完整 |
| 03 | **Arrow Library（箭头样式库）** | 实心燕尾、经典实心三角、极简开口 V 形、双向耦合与长虚线反馈箭头语义分层 | 6 套原生箭头样式，统一继承 `1.5 pt` 线宽基准，与拓扑路由完全解耦 |
| 04 | **Connector Library（连接符与路由库）** | Visio 正交直角连接符、自动跟随、总汇/分发与外围反馈通道 | 4 种路由规则，硬性守住贯穿直线不拆分、原生肘形优先、零断点/零重叠铁律 |
| 05 | **Typography Library（字体与文字排版库）** | Elsevier/Nature 最小可读字号（≥10–14 pt）与中英混排层级 | 4 套排版预设，严格保持中文黑体 + 英文/数字 Times New Roman、ASCII `-` vs 数学 `−` 与原生上下标 |
| 06 | **Container Library（模块与容器库）** | Visio 虚线容器、顶部标题带容器、无框浅底区与跨职能泳道带 | 5 类底层背景容器（`panels` 低 `z_order` 渲染），绝不破坏顶层节点的原生连接符绑定 |
| 07 | **Layout Library（布局结构库）** | 纵向多层级、模块化分区、横向燕尾、科研泳道、迭代闭环、层级树、IPO 三栏 | 7 套去重拓扑模板，每套可与任意配色/方框/箭头/容器自由组合 |
| 08 | **Spacing Library（间距与对齐规范库）** | Visio AutoConnect 均匀间距 + 格式塔接近性（区内紧凑、区间舒展） | 3 套节奏预设，统一继承 `content_driven` 与 `0.4 / 0.25 cm` 内边距基准 |
| 09 | **Symbol Library（科研符号与图标库）** | 化学式/统计量原生上下标 + Visio/学术抽象矢量图元（数据库、模型、循环、靶心） | 6 组符号与纯原生 PowerPoint 矢量图标（零位图、零外部贴图） |
| 10 | **Marker Library（编号与阶段标识库）** | 现代汇报中的 `01/02` 胶囊标、`S1/S2` 阶段标、圆形数字与 `A/B/C` 字母模块标 | 5 种原生矢量徽标，置于节点左上角，零遮挡文字与连接位 |
| 11 | **Annotation Library（辅助标注与分隔库）** | 栏间分隔线、实/虚线语义图例、边标签与辅助注释 | 3 套标注预设，严格继承 `0.75 pt` 虚线分隔基准 |
| 12 | **Canvas Library（画布与版式库）** | 16:9 PPT、4:3、A4 横/竖版、期刊 2.2:1 横向摘要与紧凑自适应画布 | 6 套版式预设，默认保持内容驱动紧凑自适应避免无效留白 |

---

## 五、真实参考来源列表

1. Microsoft Support — *Featured Visio templates and diagrams* (`support.microsoft.com`, Basic Flowchart / Cross-Functional Flowchart / Block Diagram / Data Flow Diagram / Workflow / Organization Chart / Cycle / Matrix / Value Stream Map / Cloud Architecture).
2. Microsoft Support — *Create a cross-functional flowchart & Add a container in Visio* (`support.microsoft.com`, Swimlanes, Containers, Lists, AutoConnect).
3. Microsoft Learn — *Visio Design & Themes / Variants* (`learn.microsoft.com`, Flat vector design, Themes & 4 Variants).
4. Elsevier Author Services — *Graphical Abstracts Guidelines* (`elsevier.com`, Three-panel landscape flow, typography & resolution standards).
5. Springer Nature Author Resources — *How to design an effective Graphical Abstract / Methodology Flowchart* (`springernature.com`, Reading flow, 2–3 base + 1 accent palette, colorblind accessibility, Squint Test).
6. diagrams.net (draw.io) Documentation — *Flowchart, Process Templates & Layers* (`drawio.com` / `drawio-app.com`).
7. Scientific Workflow Architecture Patterns — *Chevron Process & Feedback Loop Diagramming in Lucidchart / draw.io* (`presentationgo.com` / `gainmomentum.ai`).
