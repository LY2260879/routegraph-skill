# RouteGraph Skill v2.0.0-dev 科研设计语言与自主设计能力专项升级报告

**日期**：2026-12-08  
**仓库**：`E:\文档\Routegraph\routegraph-skill-repo`（分支：`antigravity/template-library`）  
**安全检查点**：`E:\文档\Routegraph\backups\checkpoint_v2.0_pre_semantic_upgrade_20261208_081219`（完整 125 项源码与 Git 元数据备份）  
**正式安装目录**：`C:\Users\86182\.codex\skills\routegraph`（全程未修改，SHA-256 校验 74/74 字节级一致）

---

## 1. 升级目标与核心指导思想

本轮升级围绕以下北极星原则展开：

> **“RouteGraph 不是为了让 AI agent 使用尽可能多的图形，而是为了让 AI agent 使用最合适的图形，准确、清晰、美观地表达科研逻辑。”**

在继承既有 v1.2.0 实机规范（黑体 + Times New Roman、1.5 pt 默认框线与箭头、0.75 pt 虚线分隔、内容驱动最小充分矩形框、中路贯穿直线不拆分、原生绑定连接符拖动跟随）与前期 12 类设计资源库架构的基础上，本轮建立了完整闭环：

**科研语义理解 → 任务模式判别 → 最小充分图形选型 → 原子资源自由组合 → 原生 PowerPoint COM 绘制 → 分级自动化质检与安全局部修复**。

---

## 2. 按优先级完成的全部核心交付

### P0（核心设计原则、黑白美学、Visio 语义形状、图标闭环与 PM₂.₅ 同逻辑 7 方案）

1. **统一科研设计语言与三大任务模式**
   - 产出设计宪法与专题指南：
     - `docs/routegraph_scientific_design_language.md`（科研逻辑优先、最小充分图形表达、原生可编辑、任务模式判别：`reference_reconstruction` / `scientific_design` / `style_redesign`）；
     - `docs/routegraph_semantic_shape_selection_guide.md`（14 类 Visio 启发式语义形状的推荐场景、禁用/避免场景、实测连接位、文本安全区与克制红线）；
     - `docs/routegraph_black_white_roadmap_design_guide.md`（学术黑白路线图 4 档分级美学体系与 8 条反廉价感铁律）。
   - 在 `scripts/reconstruction/design_advisor.py` 实现 `TASK_MODES`、`classify_task_mode()`、`extract_logical_graph()`、`verify_logical_equivalence()` 与克制版 `recommend_node_semantic_shapes()`。

2. **Visio 启发式语义形状引擎深化（COM 实测驱动）**
   - 通过独立 PowerPoint COM 探针逐一验证 19 种 Office `MsoAutoShapeType` 的真实 OOXML `a:prstGeom` 与 `ConnectionSiteCount`/坐标，纠正了早期枚举偏差（确认 `parallelogram=64`、`predefined_process=65`、`document=67`、`multi_document=68`、`hexagon=70`、`merge_node=73`、`cylinder=13`、`note=16`、`left_bracket=29`、`right_bracket=30`）。
   - 在 `diagram.py`、`render_diagram.ps1`、`templates.py`、`layout_extensions.py`、`route_layout.py` 中接入精确连接位映射（`parallelogram: {2,3,5,6}`、`cylinder: {2,3,4,5}`、`merge_node: {1,3,5,7}`）、特殊形状文本安全区补偿 `SPECIAL_SHAPE_SAFE_AREA` 及紧凑 `merge_node` 尺寸豁免。
   - `assets/design_library/shape_library.json` 从 9 项扩充至 **17 项**，每项补齐完整能力元数据与使用约束。

3. **原生矢量科研图标全链路闭环（`node.icon` + 原生 PowerPoint `Group()`）**
   - 通过 COM 实机探针验证：将图标矢量零件与宿主节点在 PowerPoint 中调用 `.Group()` 编组为 `group/<id>` 后，宿主节点已绑定的原生连接符在**拖动整个编组时依然 100% 自动跟随**！
   - `assets/design_library/symbol_library.json` 扩充至 **10 项**（2 套原生科学符号集 + 8 类原生矢量图标，全部接入 `route_layout.py` 的 `attach_node_icon()`），支持 `inside-left`/`inside-right`/`outside-left`/`outside-top` 四种布局并自动预留文本安全内边距。
   - `verify_diagram.py` 新增 `_register_tree()` 递归解析 `<p:grpSp>` 局部坐标变换，完整校验编组内节点边界、文字与连接符绑定。

4. **真实 PM₂.₅ 反事实归因案例：同内容、同逻辑 7 套方案实机验证**
   - 脚本：`scripts/reconstruction/run_pm25_7schemes.py` → 产物：`build/v2-pm25-7schemes/`（含拼接对比总览 `pm25_7schemes_comparison_board.png`）。
   - 7 套方案覆盖：忠实原图黑白、克制优化黑白、Visio 语义黑白、多级灰度层次、模块化分区黑白、符号辅助黑白（7 组原生矢量图标编组）、低饱和现代石板蓝模块化。
   - 结果：**7/7 全部通过 `verify.py`（`pictures=0, errors=0`）+ 7/7 逻辑图等价性断言 `equiv=True` + 4/4 COM 实时拖动跟随通过**（含 `group/grp-B2_XGBoost` 与 `group/grp-B1b_MN`）。

### P1（成对/三因素兼容性测试、12 案例独立黑盒测试、分级质检与安全自动修复、新版图鉴）

5. **受控成对与高风险三因素组合兼容性测试（Levels A–D）**
   - 单元级（A/B）：`tests/test_pairwise_compatibility.py` 覆盖形状×箭头、形状×排版/长文本、形状×图标×原生连接符、容器×布局×画布×间距、配色×标注×多折虚线、逻辑等价与任务判别、分级质检与安全自动修复、紧凑 `merge_node`（8 大测试集）。
   - 修复了测试暴露的真实架构 bug：`compose_design_resources()` 中将 `"canvas"` 合并顺序移至 `"spacing"` 之后，并为 5 个显式固定画布预设设置 `compact_canvas: false`，彻底消除固定画布被默认紧凑模式覆盖的漂移。
   - COM 实机级（C/D）：`scripts/reconstruction/run_pairwise_com_matrix.py` → `build/v2-pairwise-com-001/`，**4/4 COM 场景 PASS + 3/3 实时拖动跟随 PASS**（覆盖圆柱体/六边形/折角注释/圆形汇聚/图标编组预定义过程框/多文档 + 双向箭头 + A4 横版/论文竖版/16:9 宽屏 + 虚线/无框/点线分隔）。

6. **独立全新上下文 AI Agent 黑盒能力测试（12 个陌生跨学科案例）**
   - 详见专项报告：`docs/routegraph_agent_blackbox_test_report.md` 及 12 案例总览图 `build/v2-blackbox-agent-001/blackbox_12cases_board.png`。
   - 独立子 agent 仅阅读 `SKILL.md` 与自然语言科研需求，**12/12 全部原生零图片通过 `verify.py`（覆盖全部 7 套布局与 5 套视觉风格，Case 12 验证风格转换 + SHA-256 局部修改 100% 拓扑等价）**，并诚实记录了黑盒过程暴露的 5 项工程/文档摩擦点。

7. **分级自动化质量检查与确定性安全几何修复**
   - 在 `scripts/reconstruction/verify_diagram.py` 中升级分级诊断（`ERROR` / `WARNING` / `INFO`），保持对 `errors` / `warnings` / `status` 的完全向后兼容：
     - 合法重叠（容器包覆节点、预留内边距内嵌入图标、垂直连接符穿过 `ZoneTitle_*` 标题带进入容器）归类为 `INFO`；
     - 非法语义正文节点碰撞判为 `ERROR`，特殊形状低于安全区下限判为 `WARNING`；
     - 新增确定性纯几何修复建议器 `suggest_safe_geometry_patch(scene, receipt)`，仅针对实测文本溢出或特殊形状偏小生成带 `source_scene_sha256` 的 `routegraph.diagram-patch.v1` 补丁，严格遵守 `user_locked_boxes`，严禁篡改文字、公式、拓扑或连接关系。
   - 在 14 个真实已渲染 PPTX（12 个黑盒案例 + 2 个 PM₂.₅ 案例）上复验：**14/14 全部 `status=pass, errors=0, warnings=0`**。

8. **新版设计资源图鉴与全量能力核查矩阵**
   - 升级 `build_design_atlas.py` 并通过 COM 实机重绘 `02_shape_atlas`（17 种 Visio 启发式原生形状）与 `07_symbol_atlas`（8 类原生矢量图标 + 嵌入预览 + 2 套原生科学符号集），均 `pictures=0, errors=0`；
   - 产出全量 77 项原子资源 + 7 套预设的诚实能力核查矩阵：`docs/routegraph_design_resource_capability_matrix.md`。

### P2（`charging_collection` PowerPoint COM 剪贴板竞争专项排查与加固）

9. **根因复现与有界不重复重试修复**
   - 5 次连续基线探针（`build/v2-clipboard-probe-before/`）在第 1 次即稳定复现 `Shapes.Paste : Invalid request. Clipboard is empty or contains data which may not be pasted here.`（通过率 4/5）。
   - 根因定位：`scripts/render_instrument.ps1` 第 83–84 行直接紧邻调用 `$sourceGroup.Copy()` 与 `$slide.Shapes.Paste()`，缺少仓库 `scripts/progressive_pptx.py:copy_native_batch()` 中已有的安全剪贴板同步机制。
   - 实施最小可逆局部加固：镜像 `copy_native_batch` 逻辑，在 `render_instrument.ps1` 中加入最多 3 次、渐进等待 `80*(try+1) ms` 的局部重试，**仅在 `$slide.Shapes.Count` 未变化时重试（杜绝重复粘贴）**，3 次均失败则如实抛出原异常，绝不强杀用户 PowerPoint。
   - 修复后 5 次连续探针（`build/v2-clipboard-probe-after/`）：**5/5 连续通过（0 失败）**。

---

## 3. 诚实已知边界与后续建议

1. **核心模块零第三方依赖**：`scripts/reconstruction/` 下全部核心运行模块保持 100% Python 标准库；仅多图对比拼板脚本（`build_showcase_and_tests.py`、`run_pm25_7schemes.py`）使用 `Pillow` 做 PNG 拼板。
2. **局部布局微调边界**：肘形分支边标签默认位于折线中点，对菱形斜边或紧密跨泳道折线偶有紧贴现象，可通过 `scene.py --patch` 微调；非矩形节点（菱形/六边形）不建议开启左上角步骤徽章；`left_bracket`/`right_bracket` 仅用于非连接分组辅助括号。
3. **正式发布与同步**：在 Codex 完成独立技术审计前，**不覆盖** `C:\Users\86182\.codex\skills\routegraph`，**不推送**远端仓库。
