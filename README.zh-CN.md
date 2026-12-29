<p align="left">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="assets/branding/routegraph-banner-dark.svg" />
    <source media="(prefers-color-scheme: light)" srcset="assets/branding/routegraph-banner-light.svg" />
    <img alt="RouteGraph Skill" src="assets/branding/routegraph-banner-light.svg" width="460" />
  </picture>
</p>

[English](README.md) · 简体中文 · [![Release](https://img.shields.io/github/v/release/LY2260879/routegraph-skill?label=Release&color=0F768E)](https://github.com/LY2260879/routegraph-skill/releases/latest) [![Scene unit tests](https://github.com/LY2260879/routegraph-skill/actions/workflows/tests.yml/badge.svg)](https://github.com/LY2260879/routegraph-skill/actions/workflows/tests.yml) [![License: MIT](https://img.shields.io/badge/License-MIT-1F6E5C.svg)](LICENSE)

**RouteGraph** 是一个面向科研与工程场景的 Agent Skill，能够将技术路线图、论文插图、截图、草图或结构化研究描述，直接转化为 **100% 原生可编辑的 PowerPoint（`.pptx`）图表**。

所有输出均由原生 PPT 形状、文本框和自动吸附连接线构成（`pictures == 0`，不贴扁平位图），把 **Visio 级的严谨绘图规范** 直接带进 PowerPoint。

[1 分钟演示](#1-分钟全流程演示) · [技术路线复刻](#科研技术路线复刻示例) · [Visio 组件与模板库](#visio-风格组件与模板库) · [科研仪器示例](#科研仪器外观示例) · [快速安装](#快速安装) · [仓库结构](#仓库结构)

## 1 分钟全流程演示

观看 RouteGraph 如何将论文技术路线、仪器照片与方法描述一键生成为可二次编辑的原生 PPT（中文配音 + 字幕）：

https://github.com/user-attachments/assets/ccf11fa2-99a4-4179-bff0-14cf036f52a4

## 科研技术路线复刻示例

![RouteGraph 参考图到可编辑 PPT 工作流](assets/examples/reconstruction_workflow/preview.png)

[下载可编辑 PowerPoint](assets/examples/reconstruction_workflow/workflow.pptx) · [查看绘图脚本与示例文件](assets/examples/reconstruction_workflow/)

该示例展示了从参考图解析到原生 PPT 生成，再结合视觉核查进行局部定向修正的完整闭环。图中的文本、色块、分组框与箭头均为原生可编辑对象；语义解读与科学逻辑校验始终由 Agent 主导。

## Visio 风格组件与模板库

![RouteGraph Visio 风格组件与模板系统总览](assets/examples/template_showcase/routegraph_design_system_overview.png)

[模板注册表与规范](references/template_library.md) · [设计选型指南](references/design_selection_guide.md) · [Visio 科学路线图设计研究](docs/visio_scientific_roadmap_design_research.md)

### 可复制的原生组件图册

[下载 12 页可编辑图册](assets/stencils/RouteGraph-Stencils.pptx) · [查询组件与模板](references/stencils.md) · [8 套流程源文件](assets/stencils/patterns/)

前 4 页有 28 种原生形状和 8 个科研组合组件。后 8 页包含多源汇聚、并行分析、实验对照、异常复核、分级筛选、参数迭代、跨环节交接和仪器校准。用 `python -X utf8 scripts/reconstruction/stencils.py --search 存储` 检索组件。

### 科研技术路线图库

| 图库 | 适用场景 | 可编辑图册 |
|---|---|---|
| [黑白灰](assets/monochrome/) | 8 套研究结构与 6 组可复用构件 | [黑白灰 PPT](assets/monochrome/RouteGraph-Monochrome.pptx) |
| [绿蓝同题对照](assets/paired-routes/) | 8 个主题，每个主题分别演示纵向分区和横向阶段 | [绿色 PPT](assets/paired-routes/Academic-Green-Modular.pptx) · [蓝色 PPT](assets/paired-routes/Horizontal-Chevron-Blue.pptx) |
| [期刊四联图](assets/journal-abcd/) | 两次拟合及两组情景比较，含建筑节能示例 | [四联图 PPT](assets/journal-abcd/Journal-ABCD.pptx) |

下载仓库后，在浏览器中打开图库目录下的 RouteGraph-Monochrome.html 或 RouteGraph-Paired.html 可离线选择单页。移动绿色版节点后，请复核复杂汇流线与回路线的端点。

除了参考图复刻，RouteGraph 在同一套 PowerPoint COM 管线上提供了解耦的 **12 个 Visio 风格设计资源库（93 项设计资源） × 7 套布局模板 × 7 套视觉风格预设**（`pictures == 0`，无第二套绘图引擎）。同一份语义化的 `route-spec` 可以零改写内容，在严格的期刊黑白规范（`academic-monochrome`）与汇报级 Visio 布局（`modular-zoned`、`horizontal-chevron`、`research-swimlane`、`iterative-feedback`、`hierarchical-tree`、`input-process-output`）之间自由切换，同时保持所有节点与绑定连线 100% 可编辑。

<details>
<summary>6 学科跨领域原生 PPT 泛化效果 & CLI 快速体验命令</summary>

![6 学科跨领域原生 PPT 泛化示例](assets/examples/template_showcase/cross_domain_6cases.png)

```powershell
# 查看内置布局模板、视觉风格与 12 个 Visio 风格设计资源库
python scripts/reconstruction/templates.py --list
python scripts/reconstruction/visual_styles.py --list
python scripts/reconstruction/design_library.py --validate-all

# 根据科研文本或 spec 自动推荐布局与配色方案
python scripts/reconstruction/design_advisor.py `
  --spec assets/template_library/academic-monochrome/examples/pm25_counterfactual.spec.json `
  --scenario presentation

# 编译布局、调用 PowerPoint COM 生成原生 PPTX/PNG，并执行 OOXML 校验
python scripts/reconstruction/route_layout.py `
  assets/template_library/academic-monochrome/examples/pm25_counterfactual.spec.json `
  --template modular-zoned --visual-style academic-green-accent `
  --out build/pm25_green.scene.json --plan build/pm25_green.plan.json
pwsh -NoProfile -ExecutionPolicy Bypass -File scripts/render_instrument.ps1 `
  -PlanPath build/pm25_green.plan.json -OutputPath build/pm25_green.pptx
python scripts/reconstruction/verify.py build/pm25_green.pptx `
  --scene build/pm25_green.scene.json --plan build/pm25_green.plan.json `
  --receipt build/pm25_green.render.json --out build/pm25_green.validation.json
```

省略 `--template` 与 `--visual-style` 时，所有原有工作流与默认行为保持 100% 向后兼容。

</details>

## 科研仪器外观示例

![可编辑 Photonion 仪器外观示意图](assets/examples/photonion_exterior/preview.png)

[下载可编辑 PowerPoint](assets/examples/photonion_exterior/photonion.pptx) · [查看场景 JSON、材质与复现命令](assets/examples/photonion_exterior/)

该 Photonion 外观示意图包含 39 个具名原生组件（机柜、显示器、红色顶板、机架面板、铰链与脚轮等），附带完整场景 JSON、材质调色板与结构验证报告。外观比例与局部细节为示意表达，原始照片仅作视觉参考。

### 逐组件实时构建与多光标集群演示

可在 Windows 桌面会话下启动零闪烁实时播放（全程保留原始坐标、层次与连接线绑定），支持**逐组件顺序构建**与**多光标集群协同绘制**，并通过 `--order` 选择 `source`（默认源层次）、`top-to-bottom`（从上到下逐流程）、`left-to-right`（从左到右分栏逐流程）或 `auto`（自动判断）：

```powershell
python -m pip install pywin32

# 逐元素构建（技术路线图推荐加 --order top-to-bottom 或 --order auto）
python scripts/progressive_pptx.py `
  --source-pptx assets/examples/photonion_exterior/photonion.pptx `
  --output-dir build/photonion-progressive-001 `
  --mode progressive --batch-size 1 --duration 30 --live-only

# 多光标集群模式（多个彩色光标按波次协同绘制，按 Esc 可随时中止）
python scripts/progressive_pptx.py `
  --source-pptx assets/examples/photonion_exterior/photonion.pptx `
  --output-dir build/photonion-swarm-001 `
  --mode swarm --order top-to-bottom --cursors 6 --duration 15 --live-only
```

`--duration` 控制目标构建时长（秒），`--cursors` 控制演示光标数（范围 2–30，纵向路线图推荐 6 个更清爽不叠字）；每次运行请使用新的输出目录。如需同时导出逐帧 PNG 与 `build.gif`，安装 Pillow（`python -m pip install Pillow`）并去掉 `--live-only` 即可。详见 [播放参数与行为说明](references/progressive_pptx.md)。

## 核心能力

- 引导 Agent 明确拆解面板层级、文本、组件与箭头语义（非黑盒 OCR 或图像分割）。
- 显式区分三种任务模式：`reference_reconstruction`（参考图复刻）、`scientific_design`（文本/逻辑驱动设计）、`style_redesign`（保证逻辑图 100% 等价的风格重排）。
- 生成脚本前强制产出箭头拓扑表，通过共享原生 COM 渲染器编译 `routegraph.diagram.v1` / `routegraph.route-spec.v1` 场景。
- 保证每条逻辑箭头对应单一连续的原生 PPT 对象（直连/折线优先使用 `BeginConnect`/`EndConnect` 绑定连接符，拖动节点自动跟随；多折路由用连续开放折线，平滑曲线用真贝塞尔曲线）。
- 提供 7 套解耦布局模板、7 套可组合视觉预设与 12 个 Visio 风格原子设计资源库（共 77 项资源）。
- 支持基于渲染截图的二轮视觉审查与基于稳定 ID 的局部热修复。

## 运行环境

- **操作系统**：Windows（PowerPoint COM 自动化依赖 Windows 桌面环境）
- **软件依赖**：已安装 Microsoft PowerPoint、PowerShell
- **Agent 客户端**：支持本地 Skill 加载与 PowerShell 执行的 Agent（如 Antigravity、Codex、Claude Code 等）
- **Python**：Python 3.10+（场景编译、设计库与 104 项单元测试仅依赖标准库）

## 快速安装

**方式一：让 Agent 一句话自动安装（推荐）**

直接把下面这段话发给你的 Antigravity / Codex / Claude Code：

> 请帮我从 https://github.com/LY2260879/routegraph-skill 安装 RouteGraph Skill 到当前生效的 skills 目录（文件夹名 `routegraph`，如有旧版请先保留备份），确认 `SKILL.md` 加载正常后，运行 `python -m unittest discover -s tests -v` 验证环境。

**方式二：手动复制安装（Windows PowerShell）**

克隆仓库后，在仓库根目录执行：

```powershell
# Antigravity / 通用 .agents 技能目录：
$target = "$env:USERPROFILE\.agents\skills\routegraph"
New-Item -ItemType Directory -Force -Path $target
Copy-Item -Recurse -Force .\* $target

# Windows 版 Codex：
$target = "$env:USERPROFILE\.codex\skills\routegraph"
New-Item -ItemType Directory -Force -Path $target
Copy-Item -Recurse -Force .\* $target
```

完成后按客户端要求重载技能或重启即可。

## 典型用法示例

**参考图复刻为可编辑 PPT：**

```text
使用 routegraph 读取这张论文技术路线图 C:\path\to\figure.png，在桌面输出原生可编辑的 PowerPoint。
```

**按研究方法描述直接生成 Visio 风格路线图：**

```text
使用 routegraph，根据下面这段研究方法描述，采用 horizontal-chevron 布局和 academic-blue-accent 配色设计一张横向技术路线图，导出可编辑 PPTX。
```

## 仓库结构

- `SKILL.md`：Skill 入口、统一科研设计原则与执行规范。
- `assets/branding/`：矢量 SVG 徽标、浅色/深色 README 横幅及 GitHub 分享封面图。
- `assets/template_library/`：7 套解耦布局模板（`academic-monochrome`、`modular-zoned`、`horizontal-chevron`、`research-swimlane`、`iterative-feedback`、`hierarchical-tree`、`input-process-output`）。
- `assets/design_library/`：12 个独立 Visio 风格设计资源库（77 项原子资源、`design_tokens.json` 与 7 套视觉预设）。
- `assets/templates/` & `assets/style_presets/`：可复用 PowerShell COM 绘图模板与样式预设。
- `assets/examples/`：内置可编辑示例工程（`reconstruction_workflow/`、`photonion_exterior/`、`instrument_reconstruction/`、`complex_diagram/`、`template_showcase/`）。
- `docs/` & `references/`：科研设计语言指南、语义形状选型指南、Diagram Graph 与 COM 规范文档。
- `scripts/`：场景验证、布局引擎、设计顾问、OOXML 校验与原生 PowerPoint COM 渲染/逐组件播放脚本。
- `tests/`：104 项标准库单元测试与 Windows/PowerPoint 桌面回归测试。

## 进阶技术文档与测试验证

<details>
<summary>完整架构管线、测试命令与验证范围</summary>

```text
Agent 视觉/语义解析 → Scene / Route-Spec JSON → route_layout.py / scene.py
→ Render Plan JSON → render_instrument.ps1 → 原生 PPTX + PNG + 渲染回执
→ verify.py + 截图复核 → 局部稳定 ID 补丁 → 输出终稿
```

本地测试命令：

```powershell
# 104 项离线单元测试（Linux/Windows 通用，GitHub Actions 已接入 Python 3.10 & 3.12）
python -m unittest discover -s tests -v

# Windows + PowerPoint 实机 COM 回归测试
powershell -NoProfile -ExecutionPolicy Bypass -File tests/run_regressions.ps1 -OutputDirectory build/regression-001 -PythonExecutable python
powershell -NoProfile -ExecutionPolicy Bypass -File tests/run_template_regressions.ps1 -OutputDirectory build/template-reg-001 -PythonExecutable python
```

延伸阅读：[审计与架构文档](references/reconstruction_audit.md) · [Diagram Graph 规范](references/diagram_graph.md) · [仪器重建契约](references/instrument_reconstruction.md) · [照片外观工作流](references/photo_exterior.md)

</details>

## 许可协议

MIT License

## Star History

[![Star History Chart](https://api.star-history.com/svg?repos=LY2260879/routegraph-skill&type=Date)](https://www.star-history.com/#LY2260879/routegraph-skill&Date)
