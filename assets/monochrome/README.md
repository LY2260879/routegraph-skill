# RouteGraph 黑白灰技术路线图增补集

8 套可独立编译的研究结构，沿用现有 academic-monochrome。01、03–06、08 使用内容驱动的行、核心节点和分栏。02、07 使用第一轮扩建的 stencil_grid。所有研究内容均为排版示例，不代表实验结论。

## 如何选用

| 编号 | 结构 | 适合的问题 | 编辑时要保留的关系 |
|---|---|---|---|
| 01 | 多源输入与共享模型 | 两条路径是否使用同一套已训练参数 | 两条虚线表示共享，不能改成重复训练 |
| 02 | 左栏阶段与右侧任务矩阵 | 哪些阶段依次进行，每一阶段怎样落实 | 左栏纵向推进，右侧每行单独由左向右读 |
| 03 | 三条证据链汇聚 | 多种观测能否共同支持一个判断 | 三列并行，统一对齐后再做外部检验 |
| 04 | 双栏对照与统一评价 | 两种方法在相同数据条件下表现如何 | 输入、评测单位和误差口径相同 |
| 05 | 校准回路与独立验证 | 如何迭代参数，同时避免验证数据泄漏 | 回路在参数锁定前结束，留出数据不回流 |
| 06 | 并行建模与跨栏传递 | 哪一条路径负责拟合，另一条如何应用 | 横向箭头仅传递冻结的参数 |
| 07 | 横向机制框架 | 多类驱动因素如何进入同一个模型 | 连接线明确区分基线、滞后与独立检验 |
| 08 | 实图插槽与综合解释 | 地图、曲线和区间图如何共同支撑结论 | 三个虚线框仅作示意，插入真实图后检查原生连线 |

## 复用构件

打开同目录的 RouteGraph-Monochrome.html 可离线选图并下载单页 PPT。展开底部的局部结构列表可单独下载 6 组可编译 JSON。catalog.json 也收录这些片段。拼接时需要保证 ID 唯一，并同步更新连接引用。

- **阶段栏**采用一列等宽灰底矩形，阶段内并列任务对齐。02 的第一列可直接复制。
- **分流和汇聚**使用 `bus_split` 与 `bus_merge`。03 的中央箭头纵向贯通，左右两侧共用横向总线。
- **分栏与横向传递**使用 `columns` 及具名节点。04 用虚线分隔独立实验，06 在列间留出传参文字的位置。
- **共享与回路**分别使用 `peripheral`、`feedback`。虚线旁标明传递内容或动作。
- **实图插槽**使用有稳定 ID 的虚线矩形。08 的 p1、p2、p3 保留作锚点，替换文字后可在框内放真实图片。此时成品将不再是零图片文件。

## 版式与修改

黑体用于中文，Times New Roman 用于西文。正文约 16 pt，说明约 14 pt。实线边框、流程箭头通常为 1.5 pt。灰阶层级为白色普通节点、浅灰分组和中灰核心节点。仅靠颜色无法区分的语义同时用位置、标签或线型表达。样例中给定的列宽用于保持等宽，替换长文本时可以添加 subtitle、增大 width 或删除固定宽度后重编译。

图册页眉仅用于选型。需要直接插入论文的无页眉版本，在技能根目录使用下列命令。输出目录应为新目录。

```powershell
python -B -X utf8 scripts/reconstruction/route_layout.py assets/monochrome/03-evidence.spec.json --measure-backend com --out build/mono/route.scene.json --plan build/mono/route.plan.json
pwsh -NoProfile -File scripts/render_instrument.ps1 -PlanPath build/mono/route.plan.json -OutputPath build/mono/route.pptx
python -B -X utf8 scripts/reconstruction/verify.py build/mono/route.pptx --scene build/mono/route.scene.json --plan build/mono/route.plan.json --receipt build/mono/route.render.json --out build/mono/route.validation.json
```

重建整册可用 `pwsh -NoProfile -File assets/monochrome/render_gallery.ps1 -BuildDir build/gray-gallery`。编译器逐页测量并居中现有图形，不拉伸文字。超出版心的图应单独按内容编译。原生直线连接符保留绑定，多段总线和外围折线为可编辑自由曲线，移动端点后需要重编译复核。

## 第一批参考与取舍

以下为公开项目的固定版本链接。只记录版式观察与自行设计的取舍，不收录原图、Logo 或第三方脚本。字号和灰度为 RouteGraph 自选值，并未从原图反推。公开示例不能据此认定为基金申请原件或正式期刊插图。

| 参考图 | 结构与构件 | 字号与留白观察 | 配色与采用方式 |
|---|---|---|---|
| [环境科学研究假设](https://github.com/Zhangyi20020929/technical-roadmap-skill/blob/66e86942f2a871537173ce0ca09d5f1e4448e0ef/technical-roadmap/assets/examples/nsfc-environment-teal.png) | 上下单列，中段并行，末端检验 | 标题与内容分行，给分叉留横向空间 | 淡青强调主干，03 改为灰阶三列 |
| [材料研究分层](https://github.com/Zhangyi20020929/technical-roadmap-skill/blob/66e86942f2a871537173ce0ca09d5f1e4448e0ef/technical-roadmap/assets/examples/funded-layered-material-61422503.png) | 两组平行子结构，横向交换 | 主要模块间距大于同组间距 | 保留黑白框，06 用标注替代装饰符号 |
| [工程双路径](https://github.com/Zhangyi20020929/technical-roadmap-skill/blob/66e86942f2a871537173ce0ca09d5f1e4448e0ef/technical-roadmap/assets/examples/funded-bearing-52275119.png) | 局部回路与下游综合验证 | 边缘留作回路，避免在密集节点中折返 | 去掉重复嵌套边框，05 仅保留一条带动作标签的反馈 |
| [研究阶段矩阵](https://github.com/ganlin770/nsfc-nssfc-grant-writing/blob/b591121d83a0cc675e0cc3a331a56e94a871ad39/assets/figures/examples/tech_roadmap.png) | 阶段与任务分列 | 同阶段字数接近，行间留出箭头间隙 | 02 用浅灰侧栏和字重代替深蓝块 |
| [Microsoft ClimaX 总览](https://github.com/microsoft/ClimaX/blob/6d5d354ffb4b91bb684f430b98e8f6f8af7c7f7c/docs/assets/images/climax-coverfigure.png) | 共享核心与不同维度围绕中心组织 | 核心与周边之间有专用引线空间 | 07 以主节点和侧向输入表现多维关系，不使用地球或图标 |
| [PredBench 架构](https://github.com/OpenEarthLab/PredBench/blob/9066d9162f75bb51a059e31b188c3839233990f1/assets/codebase.png) | 数据、模型、评价和控制分区 | 动词标注靠近对应连线 | 01 将共享模型与数据路径分开，控制信息用虚线 |

前三张来自同一个示例项目，不能视为三个独立研究来源。ClimaX 仓库标示 MIT，图片独立权利未核实。其余所列版本未发现明确的根目录 LICENSE，按仅引用链接处理。
