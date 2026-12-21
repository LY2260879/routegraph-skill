# RouteGraph v2.0 独立 AI Agent 黑盒能力测试报告

**测试日期**：2026-12-08  
**测试对象**：RouteGraph Skill v2.0.0-dev（开发仓库 `E:\文档\Routegraph\routegraph-skill-repo`，分支 `antigravity/template-library`）  
**测试执行者**：独立全新上下文 subagent（`Independent Black-Box Evaluator`，`conversationId: 22f13953-3cc0-41d9-acfc-0f21f66c692f`）  
**产物目录**：`build/v2-blackbox-agent-001/`  
**结果汇总文件**：`build/v2-blackbox-agent-001/blackbox_results.json`  
**总览拼接图**：`build/v2-blackbox-agent-001/blackbox_12cases_board.png`

---

## 1. 黑盒隔离原则与测试设计

为真实检验 `SKILL.md` 与文档体系能否引导“陌生上下文下的 AI agent”自主完成科研语义理解、设计决策、原子资源组合与 PowerPoint 原生绘制，本测试严格执行以下黑盒约束：

1. **零先验上下文**：通过全新子会话调用独立 agent，不传递主会话任何历史记录、未预写任何 `.spec.json` / `.scene.json` / `.plan.json`。
2. **仅提供自然语言科研需求与 `SKILL.md` 入口**：子 agent 仅收到 12 个陌生跨学科自然语言任务描述，以及“必须阅读 `SKILL.md` 并严格按 skill 流程产出原生可编辑 PPTX + PNG + `verify.py` 验证结果”的任务约束；未指定模板 ID、风格 ID 或底层参数。
3. **跨学科覆盖**：12 个测试案例覆盖 **大气环境、地球科学、水处理、生物医学、人工智能、能源科学、材料科学、人工智能/控制、水环境** 等 8 个科研方向，以及 **新建设计（10 项）、严格规范复刻（1 项）、风格转换 + 局部精准修改（1 项）** 三大任务模式。

---

## 2. 12 案例测试结果总表

| 编号 | 科研主题 | 任务模式 | Agent 自主选型（模板 / 风格 / 关键资源） | 形状/连接符/图片 | `verify.py` | 模板验收 | 人工视觉审查 |
|---|---|---|---|---:|---|---|---|
| Case 01 | 城市臭氧（O₃）前体物敏感性观测分析 | `scientific_design` | `academic-monochrome` / `classic-monochrome` / `annot-no-legend-clean` | 5 / 3 / **0** | PASS（0 err, 0 warn） | PASS | 极简克制，上下标 `O₃`/`NOₓ` 准确 |
| Case 02 | 青藏高原多年冻土退化碳循环影响机制 | `scientific_design` | `academic-monochrome` / `classic-monochrome` / `annot-no-legend-clean` | 20 / 4 / **0** | PASS（0 err, 0 warn） | PASS | 5 层严谨黑白，中路贯穿直线无拆分 |
| Case 03 | 城市污水处理厂智慧曝气节能优化系统 | `scientific_design` | `input-process-output` / `academic-blue-accent` / `canvas-slide-16x9` | 37 / 8 / **0** | PASS（0 err, 0 warn） | PASS | 16:9 三栏 IPO 清晰；内容较紧凑、四周留白偏宽 |
| Case 04 | 肺结节低剂量 CT 良恶性预测方法对比 | `scientific_design` | `academic-monochrome` / `classic-monochrome` / `annot-no-legend-clean` | 19 / 8 / **0** | PASS（0 err, 0 warn） | PASS | 共享队列输入 + 0.75 pt 虚线双栏对比，斜体 *N* = 2,400 规范 |
| Case 05 | 多模态大模型幻觉检测与缓解框架 | `scientific_design` | `modular-zoned` / `academic-blue-accent` | 32 / 6 / **0** | PASS（0 err, 2 warn*） | PASS | 双分支模块化清晰，总线上移避让标题带 |
| Case 06 | 高镍三元锂电池热失控预警与阻隔技术 | `scientific_design` | `horizontal-chevron` / `academic-blue-accent` / `canvas-slide-16x9` | 40 / 4 / **0** | PASS（0 err, 0 warn） | PASS | 4 阶段原生 Chevron + 蓝灰卡片，答辩汇报感强 |
| Case 07 | 钙钛矿光伏吸收层组分高通量筛选 | `scientific_design` | `academic-monochrome` / `classic-monochrome`（六边形+菱形+胶囊+文档） | 9 / 5 / **0** | PASS（0 err, 0 warn） | PASS | 仅在真条件判断/起止/归档处用语义形状，克制准确 |
| Case 08 | 风电场短期功率预测 PINN 率定闭环 | `scientific_design` | `iterative-feedback` / `minimal-outline`（含图例与虚线反馈） | 16 / 6 / **0** | PASS（0 err, 0 warn） | PASS | 开放 V 箭头 + 右侧虚线闭环反馈 + 极简图例，逻辑无歧义 |
| Case 09 | 湖泊蓝藻水华早期监测与应急调控体系 | `scientific_design` | `research-swimlane` / `academic-green-accent` | 24 / 5 / **0** | PASS（0 err, 0 warn） | PASS | 三泳道青绿标题带清晰，跨泳道交接标签清楚 |
| Case 10 | 复合高温干旱对华北粮食产量级联风险 | `scientific_design` | `hierarchical-tree` / `grayscale-hierarchy` | 33 / 4 / **0** | PASS（0 err, 3 warn*） | PASS | 基金申报灰阶层次规范，三子课题与成果纵向严格对齐 |
| Case 11 | GTWR PM₂.₅ 暴露评估框架（严格黑白复刻） | `reference_reconstruction` | `academic-monochrome` / `classic-monochrome` | 10 / 2 / **0** | PASS（0 err, 0 warn） | PASS | 严格纯白直角矩形、1.5 pt 线宽、零多余装饰与上色 |
| Case 12 | Case 07 蓝灰风格转换 + 阈值局部修改 | `style_redesign` + `local_patch` | `academic-monochrome` → `academic-blue-accent` + `scene.py --patch` | 15 / 5 / **0** | PASS（0 err, 0 warn） | PASS | 拓扑 100% 等价（6 节点/5 边），仅更新阈值文本 `24%→25%`、`90%→92%` |

> `*` 注：Case 05 与 Case 10 的 `warnings` 均为 `route intersects text ZoneTitle_col-*`，原因是总线分叉的垂直连接符合法穿过模块容器顶部的深色标题带进入内部首个节点。该问题已在后续 `verify_diagram.py` 质检分级升级中被识别并降级为合法容器入口 `INFO`。

**核心量化统计**：
- **端到端验证通过率**：**12 / 12（100%）**，`errors = 0`，`template_acceptance = pass`；
- **原生可编辑性**：**12 / 12 均为 `pictures = 0`、`graphic_frames = 0`、`media_files = 0`**，全部节点、连接符、容器与文字均为原生可编辑 PowerPoint 对象；
- **资源体系覆盖度**：黑盒 agent 自主覆盖了 **全部 7 套布局模板** 与 **5 套视觉风格**，以及 **六边形、菱形、胶囊、文档、Chevron、模块容器、泳道、图例、局部 Patch** 等核心能力；
- **逻辑等价与局部修改验证**：Case 12 严格通过 SHA-256 校验的 `scene.py --patch` 完成单节点阈值修改，节点 ID 集合（6 个）与连接拓扑（5 条边）与 Case 07 保持 100% 等价。

---

## 3. 八维独立设计评估

| 评估维度 | 评分（5 分制） | 独立评审结论 |
|---|---:|---|
| 1. 科研逻辑准确性 | **5.0 / 5** | 全部 12 案例的输入、建模、分支、汇聚、条件判断、闭环反馈及成果输出与科研需求严格一致；上下标（O₃、NOₓ、PM₂.₅）与斜体统计量（*N* = 2,400）准确。 |
| 2. 图形表达克制性 | **4.8 / 5** | 遵循“最小充分图形表达”原则：简单线性/五层论文路线图（Case 01/02/04/11）全部采用纯矩形黑白风格，零炫技堆砌；仅在真实筛选决策（Case 07/12）与闭环迭代（Case 08）中引入菱形、六边形、胶囊、文档。 |
| 3. 资源库调用合理性 | **4.6 / 5** | 自主区分 16:9 汇报场景（Case 03/06）、论文黑白场景（Case 01/02/04/07/11）、基金灰阶场景（Case 10）与青绿生态泳道（Case 09）；未强行叠加图标。 |
| 4. 布局与空间组织 | **4.5 / 5** | 整体对齐、居中与留白均衡；唯 Case 03 在 `1280×720` 画布下内容占比偏保守，Case 07/09 需经一次微调优化边标签位置。 |
| 5. 视觉美观与学术气质 | **4.7 / 5** | 12 张总览图具备一致的出版/答辩级学术克制感；微小瑕疵为 Case 12 菱形外接框左上角的 `04` 徽章略显悬浮。 |
| 6. PowerPoint 原生可编辑性 | **5.0 / 5** | 12/12 `pictures=0`，全部使用原生 AutoShape 与绑定连接符（除设计上采用原生折线的反馈闭环外），可在 PowerPoint 中直接编辑与拖动。 |
| 7. 局部修改与风格转换稳定性 | **4.8 / 5** | Case 12 证明相同 `spec` 切风格 + `scene.py --patch` 局部改字不会破坏拓扑，但黑盒 agent 首次尝试 patch 时因文档未显式列出 `source_scene_sha256` 键名而踩坑一次。 |
| 8. 是否存在不必要复杂化 | **5.0 / 5** | 零无意义装饰、零强制图标、单语义实线流程（Case 01–07, 09–12）均主动关闭冗余图例，仅双语义（实线前向 + 虚线反馈）的 Case 08 保留简洁图例。 |

---

## 4. 黑盒测试暴露的 5 项真实工程与文档短板

独立黑盒测试的价值不仅在于验证通过率，更在于暴露熟练开发者容易忽略的“陌生用户/陌生 agent 摩擦点”。本次测试真实暴露并记录以下 5 项发现：

1. **容器标题带入口的质检误报（Case 05 / Case 10）**：垂直总线分支进入带顶部深色标题带的模块容器时，`verify_diagram.py` 报告 `route intersects text ZoneTitle_col-*` 警告。**处理计划**：在 `verify_diagram.py` 分级质检升级中，将连接线合法穿过所属容器标题带判定为 `INFO`，同时继续严查非法节点正文碰撞。
2. **局部 Patch Schema 键名文档缺失（Case 12）**：黑盒 agent 首次编写 patch 时猜错键名为 `source_sha256`，查阅示例文件后才确认应为 `source_scene_sha256`。**处理计划**：在 `references/diagram_graph.md` 增补完整的 `scene.py --patch` 最小示例与 `source_scene_sha256` 字段说明。
3. **横向三栏 IPO / 泳道 / Chevron 顶层写法指引不够直观（Case 03 / Case 09）**：黑盒 agent 在 Case 03 首次写成了纵向 3 个 `tier`（导致从上到下排列），在 Case 09 需显式补 `zones` 数组才渲染背景泳道；且 `container-swimlane-band` 顶部 `14 pt` 内边距偏窄，与顶部 `ZoneTitle` 容易贴近。**处理计划**：在 `references/design_selection_guide.md` 补充 7 套模板对应的最小 `route-spec.v1` 结构示例（`columns` / `zones` / `stages`）。
4. **肘形连接符边标签默认偏移（Case 07 / Case 09）**：菱形左侧出口与跨泳道 Z 型折线的边标签默认落在折线中点，紧贴斜边或水平段，黑盒 agent 通过 `scene.py --patch` 人工上移标签解决。**处理计划**：已记为已知布局边界与后续几何优化项，并在文档中提示可通过局部 patch 微调边标签位置。
5. **非矩形节点（菱形/六边形）步骤徽章视觉贴合度（Case 12）**：`marker-step-badge` 默认锚定节点外接矩形左上角，在直角/圆角矩形上贴合极佳，但在菱形上会略微悬浮于斜边外侧空白处。**处理计划**：记入设计选型指南（对菱形判断节点建议关闭独立徽章或仅在矩形/卡片步骤上启用序号徽章）。

---

## 5. 结论

本次独立黑盒测试表明，RouteGraph v2.0.0-dev 的设计原则、文档引导与工具链已具备面向陌生跨学科科研内容的自主设计泛化能力：**12 个陌生案例 100% 产出零图片、原生可编辑、逻辑准确且风格克制的 PowerPoint 技术路线图**；同时黑盒过程精准暴露的 5 项文档/质检/微调问题，为本轮后续质检升级与文档完善提供了直接、可验证的改进依据。
