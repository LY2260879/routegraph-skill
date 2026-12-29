# Journal A–D ｜ 期刊方法四联图

用于展示两次拟合、情景预测与两组差值。公开示例 J03 以建筑节能为例，展示如何比较改造前的基线需求与相同天气条件下的用电需求。示例不包含实测数值，实际分析应注明干预变量的编码、估计方法与差值定义。

![建筑节能四联图](Journal-ABCD.png)

[可编辑 PPT](Journal-ABCD.pptx) · [内容表](J03.content.json) · [完整规范](J03.spec.json)

## 何时选用

- A 在基准期拟合模型，B 用该模型构建另一时段的对照预测，比较情景值和观测值。
- C 用传入的结果重新拟合，D 在约束条件下比较两种情景。A、C 的特征排列一一对应，模型名称可以不同。
- 仅有一次拟合、并行方法互不传值或需要展示统计曲线时，优先使用其他模板。不要为了凑足四栏而虚构再训练或差值。

## 版式与语义

1. 保留超宽白底、左对齐的 A. 至 D. 和双行说明。字母 20 pt，标题 19 pt，节点 13 至 17 pt。字体为 Arial 和微软雅黑。无页眉、图标、阴影或渐变。
2. A、C 用蓝灰底板承载三项特征和响应量，白底蓝框模型紧邻特征。蓝色实线沿用参考图的模型关系方向，波浪号表示拟合关系。
3. B 以浅紫底并列展示情景与实测，黑色短箭头标明外加情景。跨面板的紫色虚线从 MA 到 B1，从 B1 到 C4，再由 MC 分叉到 D1 和 D2。D 底板为暖色。B、D 底部各自标注差值，正负号约定应写入图注。
4. 图内 14 个内容节点、5 个透明连接点、4 个底板、13 个文本框和 10 条原生连接符均可在 PowerPoint 编辑。移动整组结构时请同时选择连接点，检查折线路径。按最终印刷宽度检查字号，窄栏建议拆为两行。

## 新主题的生成方法

将 J03.content.json 复制到自己的工作目录，修改字段，保留数组长度。标题可用 JSON 换行符分成两行，化学下标写作 `PM_{2.5}`。features 依次填入三个共同特征，models 分别填入初次和再次拟合的模型。两组 comparison 均按上、下顺序填写，transferred_response 是 B 传给 C 的量。differences 按 B、D 顺序填写。

在已安装的 RouteGraph 根目录用 PowerShell 7 执行下列命令，输出路径须为空。需 Windows、Python 及桌面版 PowerPoint。

```powershell
pwsh -NoProfile -File assets/journal-abcd/build.ps1 -BuildDir "$env:TEMP/journal-example-01" -ContentFile assets/journal-abcd/J03.content.json
python -B -X utf8 assets/journal-abcd/test_journal.py
```

省略 -ContentFile 则重新生成 J03 样例。单页构建输出 Custom.spec.json、scene、plan、PowerPoint、预览和验证报告。输入过长时应压缩标签并重新核对渲染图。固定版式不会自动增加行列。

journal-abcd.profile.json 单独定义样式、面板、锚点和连线。*.spec.json 以 academic-monochrome 为内部排版基础，由 compile_journal.py 处理 journal 扩展和连接点，再通过 RouteGraph 的原生渲染与验证。不要直接将这些扩展规范送给通用 route_layout.py。此目录通过样例、规则和回归测试复用设计，无需修改全局模板或训练模型权重。
