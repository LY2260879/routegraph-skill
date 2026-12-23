# 逐单元构建与鼠标集群

该入口参照 Scientific Illustrator Agent 的逐元素构建和多光标演示设计，接入 RouteGraph 已有的原生 PowerPoint 输出。先用现有流程完成科研图复刻，再使用生成的 PPTX 展示构建过程。

## 运行

需要 Windows、PowerPoint 和带 pywin32 的 Python。录制 GIF 还需要 Pillow，鼠标集群使用 Tkinter。现有场景编译器与普通 COM 渲染器继续使用各自入口。

```powershell
python scripts/progressive_pptx.py --source-pptx FIGURE.pptx --output-dir NEW_STEPS --mode progressive --batch-size 1 --duration 30
python scripts/progressive_pptx.py --source-pptx FIGURE.pptx --output-dir NEW_SWARM --mode swarm --cursors 12 --duration 30
```

从其他目录调用时使用绝对路径。输出目录使用新名称。运行结束默认保留本次新建的 PowerPoint 窗口，可添加 `--close-when-done` 关闭该窗口。按 Esc 取消集群演示，程序在批次之间停止并尝试保存 `partial.pptx`。

## 绘图单元与执行

逐步模式保持源幻灯片的顶层对象顺序，`--batch-size 1` 每次加入一个单元。一个单元可以是独立路径、完整文字块，或含多个面、纹理和文字的原生组件组。

鼠标集群将单元按空间位置分给 2–30 个彩色光标，区域之间按批次共同推进。实际复制由一个 COM 工作线程完成，每轮一次提交原生对象范围。光标沿可读取的原生路径运动，组合单元沿其边界运动。最终层次在每轮后按源文件顺序恢复，已具备端点的原生连接符重新绑定形状和连接位置。

源幻灯片的主题、背景和母版一并复制，新建画布中的图形先清空，再逐批加入真实的原生对象。原文件内容以校验和核对。最终检查对象数量、文字、端点箭头、连接关系、层次和原生边界。

## 参数

| 参数 | 用途 |
|---|---|
| `--slide 1` | 源文稿中的幻灯片序号 |
| `--mode progressive` | 按源顺序逐单元或分批构建 |
| `--mode swarm` | 空间批次与多个演示光标 |
| `--mode instant` | 同一原生复制流程一次加入全部单元 |
| `--order source` | 播放顺序：`source`（源层次）、`top-to-bottom`（从上到下逐流程）、`left-to-right`（从左到右分栏逐流程）、`auto`（按构图自动判断） |
| `--batch-size 1` | 逐步模式每轮单元数 |
| `--cursors 12` | 集群演示光标数，范围 2–30 |
| `--duration 30` | 构建等待节奏目标秒数 |
| `--delay-ms 100` | 每批等待毫秒数，与 duration 互斥 |
| `--start-delay 3` | 画布就绪后的准备时间 |
| `--max-waves 60` | 空间批次上限，较少批次每轮加入更多单元 |
| `--live-only` | 跳过中间帧与 GIF |
| `--preview-width 1280` | 导出预览宽度，保持源画布比例 |
| `--frame-ms 250` | GIF 播放帧间隔 |
| `--canvas-rect X Y W H` | 已知画布的物理屏幕像素坐标 |
| `--validate-only` | 读取原生结构与生成调度，完成离线检查 |

实际耗时包括原生复制、层次恢复、导出和保存，因此可能超过 duration。过程回放由各轮实际导出的幻灯片 PNG 组成。集群 GIF 另外叠加与相应原生路径关联的演示光标。最终干净预览单独导出。

## 画幅与坐标

默认沿用源图的画幅并适应 PowerPoint 视图。需要 16:9 时，先在原生绘图阶段安排宽屏构图。完整纵向图适合保留原比例，以便在视图中尽量放大。

PowerPoint 的 PointsToScreenPixels 返回屏幕坐标。Python 光标层在创建 Tk 窗口之前启用 Per-Monitor V2 DPI 感知，使其坐标使用相同的物理像素。缺少该步骤会在 125% 等缩放环境中发生整体偏移。每轮重新读取幻灯片屏幕矩形，以跟随窗口或视图变化。画布边缘的光标标签可能伸入周边界面，其箭尖以相应路径或边界为准。

输入当前支持原生形状、组、连接符与可编辑文字。照片插图、OLE 和图表框架需要相应的扩展适配。单个顶层组合会作为一个单元加入，可根据所需演示粒度在绘图阶段合理组织组件。
