# PPTX ⇄ Figma

一个 Figma 插件：把 PowerPoint 文件导入为可编辑的图层，也能把 Figma 画框导出成可编辑的 `.pptx`。

[English](README.md)

- **导入**：文字、形状、图片、表格、图表、分组、版式和母版都变成真正的 Figma 图层，位置与 PowerPoint 一致。
- **导出**：每个画框变成一页幻灯片，文字、形状、图片、分组都是 PowerPoint 原生对象。只有 PowerPoint 无法表达的图层才会转成图片，并且会列出是哪些图层。
- **隐私**：文件只在你的电脑上读取和转换，插件不发任何网络请求（manifest 中 `networkAccess: none`）。
- **大文件**：几百 MB 的 PPT 可以导入，视频不会被读进内存。
- 界面支持英文和中文。

本项目 fork 自 [iori73/pptx-to-design](https://github.com/iori73/pptx-to-design)（MIT），见[致谢](#致谢)。

![导入示例 PPT 再导出的演示](docs/demo.gif)

## 还原度

以 PowerPoint 自己渲染的每页图片为基准，统计任一颜色通道相差超过 40/255 的像素占比，越低越好。

| 文件 | 本插件 | 说明 |
| --- | --- | --- |
| 公开示例 PPT，8 页（[test/fixtures/sample](test/fixtures/sample)） | 平均 1.5% | 运行 `npm run test:visual` 可复现 |
| 真实工作 PPT，27 页、430 MB（不在仓库内） | 平均 2.5% | 同样方法测得某商业导入插件为 6.3% |

两行数据都来自本仓库的测试渲染器，它对文字的绘制是近似的。在 Figma 里实际导入并截图测量，示例 PPT 同样是平均 1.5%（各页 0.4%–3.6%），真实 PPT 抽测 6 页为 1.0%–3.1%。一份真实文件只是一个数据点，不是基准测试。

## 安装

插件尚未上架 Figma 社区。从源码运行：

```sh
npm install
npm run build
```

然后在 Figma 桌面版中：**Plugins → Development → Import plugin from manifest…**，选择 `manifest.json`。

## 使用

### PowerPoint → Figma

1. 运行插件，把 `.pptx` 拖进去（或点击选择）。
2. 可选设置：
   - **导入哪些页**：留空导入全部，或填写范围，例如 `1-5, 8`。
   - **导入视频**：默认关闭。关闭时视频以封面图导入，图层名为 `▶ …`。打开后，mp4 / mov / webm（单个不超过 100 MB）会成为可播放的视频填充（需要 Figma 付费版；Figma 拒绝时退回封面图，并在结果里说明）。
   - **每页一个画框**、**保留 PPT 图层名**。
   - **整理图层**：把卡片变成画框，并按文字给图层命名。**卡片使用自动布局**在安全的情况下更进一步。
3. 点击**导入到 Figma**。随时可以取消，已经生成的页会保留。

导入结束后，插件会列出被替换的字体，以及没能精确转换的元素。**复制诊断信息**会把一份简短报告放到剪贴板，方便反馈问题（不含文件名和幻灯片文字）。

在 Figma Slides 文件里，同样的导入会生成真正的幻灯片。

### Figma → PowerPoint

1. 选中要导出的画框（不选则导出当前页面的全部画框）。
2. 打开**导出**标签页，点击**导出 .pptx**。

每个画框一页，幻灯片尺寸取第一个画框。

## 转换内容

| PowerPoint | 在 Figma 中 |
| --- | --- |
| 文字：字体、字号、粗细、斜体、下划线、颜色、渐变、字间距、大写、行距和段距、项目符号、编号、内边距、垂直对齐、自动缩小 | 带分段样式的文字图层 |
| 矩形、圆角矩形（各种圆角变体）、椭圆、直线、连接线（直线、折线、曲线）及箭头 | 原生形状和矢量 |
| 约 60 种预设形状（箭头、星形、标注、括号、流程图、心形、圆环、弧形等）和任意自定义形状 | 按 ECMA-376 几何定义绘制的矢量，调节手柄的值也生效 |
| 纯色和渐变填充、透明度、轮廓、虚线 | 相同色标和角度的填充 |
| 阴影（外、内）、发光、主题效果样式 | 效果 |
| 图片：裁剪、透明度、圆角和椭圆外框、翻转、SVG、内嵌位图的 EMF | 图片填充（SVG 保持矢量） |
| 表格：表格样式（标题行、镶边行、边框）、合并单元格、单元格边距 | 每个单元格一个画框 |
| 图表：柱形、条形、堆积、折线、面积、饼图、圆环图 | 可编辑的形状 |
| SmartArt | 一组可编辑的形状和文字（取自 PowerPoint 随图保存的绘制结果） |
| 分组、旋转、翻转、隐藏的形状、版式和母版上的图形 | 分组、变换、隐藏图层 |

| Figma | 在 PowerPoint 中 |
| --- | --- |
| 混合样式的文字 | 带分段格式的文本框 |
| 矩形、椭圆、直线、多边形、星形、矢量、布尔运算 | 形状和任意多边形（保留曲线和圆弧） |
| 纯色、线性和径向填充，不透明度、描边、圆角、投影和内阴影 | 对应的 DrawingML |
| 带裁剪的图片 | 图片 |
| 分组和画框 | 组合 |
| 蒙版、超出画框被裁掉的内容、模糊、视频 | 该图层的图片（结果里会列出） |

## 已知限制

- 不导入动画和切换效果。
- 不导入音频。视频默认只导入封面图，除非打开**导入视频**。
- 上标和下标只会缩小字号，不会升高或降低：Figma 插件接口无法偏移一段文字的基线。
- 箭头使用 Figma 自带的端点样式，大小固定，比 PowerPoint 的小号、中号箭头大一些。导出回 PowerPoint 后仍是真正的箭头。
- 编号和项目符号段落会保留符号，但换行后的悬挂缩进是近似的。
- 未安装的字体会换成最接近的可用样式，结果里会逐一列出。缺少斜体时，用把文本框倾斜 10° 的方式模拟。
- 不在支持范围内的预设形状会画成矩形并在结果里提示。三维效果、艺术字变形、柔化边缘、映像、图片艺术效果不会还原。
- 同一个文本框里段落对齐方式不同（左、中、右）时，会按对齐方式拆成多个文字图层，因为一个 Figma 文字图层只有一种对齐。
- 散点图、雷达图、气泡图、股价图以及较新的图表类型（漏斗图、树状图等）显示为占位。三维图表按平面绘制。
- 单边超过 4096 px 的图片会缩小到 Figma 的上限。
- 角度渐变和菱形渐变导出到 PowerPoint 时变成径向渐变。
- Figma Slides 文件固定为 16:9，其他比例的 PPT 会缩放以适应。

## 开发

```sh
npm test            # 类型检查 + 所有不需要 PowerPoint 和 Figma 的检查
npm run test:visual # 渲染示例 PPT 并与 PowerPoint 的渲染图对比
npm run build       # 生成 dist/code.js 和 dist/ui.html
npm run watch       # 修改后自动重新构建
```

- `src/parser` 读取文件（OOXML → 普通的元素树），`src/converters` 据此创建 Figma 节点，`src/export` 写出 `.pptx`，`src/ui.*` 是插件窗口。
- `src/zipReader.ts` 和 `src/slimPptx.ts` 在插件窗口里按需读取文件，只把导入用得到的部分交给插件。
- `test/harness` 用一个模拟的 Figma 接口运行真实的解析器和转换器并渲染结果，大部分还原度工作不用打开 Figma 就能验证。
- `test/fixtures/sample` 是用 `test/harness/make-sample-fixture.ps1`（Windows + PowerPoint）生成的示例 PPT，`ground-truth/` 里是 PowerPoint 的渲染图。修复某个问题时在脚本里加一页，重新运行脚本，再执行 `npx tsx test/harness/score.ts sample --update`。
- 测试自己的文件：放到 `test/fixtures/<名字>/<名字>.pptx`（已被 git 忽略），运行 `npx tsx test/harness/convert.ts <名字>`。

每一轮修复的原因、做法和实测结果记录在 [docs/dev-log.zh-CN.md](docs/dev-log.zh-CN.md)。

欢迎反馈问题：请附上插件里**复制诊断信息**的内容，有条件的话再附一个只含一页的示例文件。

## 致谢

Fork 自 Iori 的 [pptx-to-design](https://github.com/iori73/pptx-to-design)，它提供了解析器和转换器的骨架、图表导入、Figma Slides 支持和图层整理选项。原项目的改进记录保留在 [docs/upstream-log.ja.md](docs/upstream-log.ja.md)。

本 fork 新增：导出为 `.pptx`；大文件按需读取、选页导入和取消；预设形状和自定义形状；表格样式；SmartArt；效果、透明度和圆角的还原；翻转和旋转；字体匹配和替换报告；版式 / 母版继承修复；中英文界面；以及示例 PPT 和打分工具。详见 [CHANGELOG.md](CHANGELOG.md)。

依赖：[JSZip](https://stuk.github.io/jszip/) 和 [fast-xml-parser](https://github.com/NaturalIntelligence/fast-xml-parser)。

## 许可证

[MIT](LICENSE)
