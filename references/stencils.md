# 可复用的原生 PowerPoint 组件

在项目根目录运行下列命令。Python 查询与编译仅依赖标准库。生成 PowerPoint 文件需要 Windows 桌面版 PowerPoint 和 PowerShell 7。

## 选择单个组件

```powershell
python -X utf8 scripts/reconstruction/stencils.py --list
python -X utf8 scripts/reconstruction/stencils.py --search 存储
python -X utf8 scripts/reconstruction/stencils.py --node sci.model
```

36 个可检索条目包含 12 个常用形状、16 个新增原生流程图形状和 8 个科研组合。组合复用已有的矢量图标，图标与文字框在 PowerPoint 中组成一个组。设计库中的 33 条形状资源另含外观变体，两个统计口径有重合。

在已有的 `routegraph.route-spec.v1` 中给节点加上 `stencil`，保留唯一的 `id` 和原有连接。节点可以覆盖配色、文字和图标。若同时指定不同的 `kind`，编译器会报错。

```json
{"id":"read","stencil":"manual_input","text":"录入样品编号"}
```

```json
{"id":"fit","stencil":"sci.model","text":"校准模型","stroke":"176F68"}
```

三角形提取、合并与离线存储适合短标签。移动、改变尺寸后原生连接符会吸附到连接点。编辑长句后请重新编译并检查文字尺寸。拖动独立标签或多折线不会触发全图重排。改变 Office 黄色控制柄后，预设端点几何可能会改变。

## 选择可直接改写的流程

| ID | 适用结构 |
|---|---|
| fusion | 三路数据对齐后汇聚 |
| fanout | 同一来源分为三个并行分析 |
| contrast | 两组对照后比较指标 |
| quality | 质控条件与异常去向 |
| cascade | 两次筛选，各保留排除记录 |
| feedback | 未达标时回到模型训练 |
| handoff | 两行折返，跨环节交接 |
| calibration | 参考读数与待校读数拟合，独立样本验证 |

每个文件都是可单独编译的完整规范。下面示例使用新的输出目录，重跑前更换目录名。

```powershell
python -X utf8 scripts/reconstruction/stencils.py --pattern feedback --out build/demo/model.spec.json
python -X utf8 scripts/reconstruction/route_layout.py build/demo/model.spec.json --measure-backend com --out build/demo/model.scene.json --plan build/demo/model.plan.json
pwsh -NoProfile -File scripts/render_instrument.ps1 -PlanPath build/demo/model.plan.json -OutputPath build/demo/model.pptx
python -X utf8 scripts/reconstruction/verify.py build/demo/model.pptx --scene build/demo/model.scene.json --plan build/demo/model.plan.json --receipt build/demo/model.render.json --out build/demo/model.validation.json
```

`layout_mode: stencil_grid` 使用 `tiers` 的行节点。网格位置 `cell: [列, 行]` 从零开始，每格一个节点。网格宽高随最长标签扩展。`grid.cell` 设最小格宽与格高，`grid.gap` 设列距和行距，`grid.margins` 按左上右下排列，单位为磅。图册的页眉与注释仅用于展示。原始模板按内容决定画布比例。指定 `connector_type: straight` 可保留斜向吸附连线，改动结构后须检查路径和交叉。选择其他布局引擎时先移除专用的 `layout_mode`，按目标模板调整结构。

## 重建图册与验证

```powershell
pwsh -NoProfile -File scripts/render_stencil_atlas.ps1 -BuildDir build/atlas
python -B -m unittest discover -s tests
pwsh -NoProfile -File tests/test_stencil_editing.ps1
```

图册保留每页的规范编译结果、预览、渲染回执和验证报告，最后合并为 `RouteGraph-Stencils.pptx`。测试仅关闭自己创建的演示文稿。组件采用 Office 原生图形，不包含 Visio 文件或宏。
