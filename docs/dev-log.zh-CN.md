# 开发记录

逐轮修复的原因、做法和实测结果（中文）。面向用户的变更摘要见仓库根目录的 `CHANGELOG.md`。
文中的"实测 PPT"是一份 27 页、约 430 MB 的真实工作文件，不在仓库内；公开可复现的对比见 `test/fixtures/sample/`。

## 2026-12-21 · 箭头线条、斜体、数字文字修复；插件界面改版

**结果**（Figma 实测重新导入 实测 PPT，27 页 / 1332 个元素，约 90 秒）：
- 第 9、10、16、18 页带箭头 / 圆点端点的 6 条线全部恢复（上一轮导入全部丢失）。
- 第 16 页 "+1,000"、"+4,500" 显示正确（之前是 "1,0"、"4,500" 少了 "+"）。
- 第 18 页大号 "1 / 2 / 3" 恢复斜体。
- 受影响的 6 页偏差 1.0–3.1%，每页都低于付费插件（1.5–6.0%）。

**原因与修改**：
- 数字文字：XML 解析器默认把纯数字的元素文字转成数字，"+1" → 1、"000" → 0、"2.0" → 2、".1 " → 0.1（第 15、16 页）。现在 `parseTagValue: false`，文字按原样保留。
- 斜体：原稿用 "Poppins ExtraBold" + `i="1"`，本机 Figma 插件能用的 Poppins 只有正体（Regular / Medium / SemiBold）。过去直接退成正体；现在退成最近的字重并把文本框倾斜 10° 模拟斜体，旋转的文本框也保留倾斜。导出 PPT 时，倾斜的文本框写回 `i="1"`。
- 箭头线条：端点由 `setVectorNetworkAsync` 设置。上一轮导入中这一步在真实 Figma 里失败，而转换器把错误吞掉，整条线被丢弃，没有任何提示。本轮同样的代码没有再失败，原因未能复现。现在：
  - 端点设置失败时退回普通直线，线不会再消失；
  - 任何元素转换失败都会记录，导入结束后在插件里列出（第几页、哪个图层、原因）。
- 缺失字体：导入后列出"请求的字体 → 实际使用的字体"，以及是否用倾斜模拟了斜体。

**界面**：
- 重新设计：顶部"导入 / 导出"两个标签页，按钮固定在底部，结果区可展开查看字体替换和需要注意的元素。配色跟随 Figma 的浅色 / 深色主题。
- 默认英文，右上角"中文 / EN"一键切换，选择会保存在本机（`figma.clientStorage`）。进度文字也会翻译。

**测试**：`test:real-fixes` 新增 6 项：数字文字原样保留、缺失斜体字体时倾斜 10°、字体替换报告、旋转后保留倾斜、箭头端点失败时仍画线并报告。全部测试通过；本地整套 27 页平均偏差 2.5%，与上一版相同。

## 2026-12-20 · 导入即正确、大文件提速、Figma → PPT 导出

**结果**：
- Figma 实测重新导入 实测 PPT 完整版（430 MB，27 页），两边都有的 25 页平均偏差 4.74% → **1.91%**（付费插件 6.35%），最差一页从 60.9% 降到 3.1%。
- 导入耗时约 10 分钟 → 约 2 分钟。
- 新增 Figma → PPT 导出：27 页导出用时约 25 秒，生成 184 MB 的 .pptx，PowerPoint 可直接打开；用 PowerPoint 渲染，和原稿的平均偏差 3.8%。

**修改（导入）**：
- 隐藏形状：`<p:cNvPr hidden="1">` 的形状过去会被画出来。第 23、27 页 75% 黑色遮罩盖住背景，偏差分别为 10.7%、60.9%，付费插件同样画错。现在作为隐藏图层导入（仍可编辑），也不再被当作卡片容器。
- 默认文字大小：读取 `presentation.xml` 的 `<p:defaultTextStyle>`（PowerPoint 文本框用它，而不是母版 otherStyle）。第 18 页 "T+0 / Instant" 从 12pt 改为 18pt。
- 线条：
  - 渐变轮廓（第 18 页 （品牌名） 柱子的白→透明描边）。
  - 预设虚线 `prstDash`，按线宽缩放。
  - 描边居中，和 PowerPoint 一致。
- 文字：字距 `spc`、全部大写 / 小型大写 `cap`、上下标 `baseline`（缩小字号；Figma 无法按字符偏移基线）。
- 速度：
  - `src/slimPptx.ts`（新增）：在 UI 里先去掉视频、音频、wdp 和没有引用的媒体，超过 4096px 的图片并行缩小后再传，430 MB → 217 MB。
  - 文件以 16 MB 的 Uint8Array 分块传输，不再转成数字数组。
  - 同一张图只调用一次 `figma.createImage`（`figmaImage` 缓存）。

**修改（导出，新增 `src/export/`）**：
- `ooxml.ts`：
  - 变换矩阵分解为位置 / 旋转 / 翻转。
  - 线性、径向渐变换算。
  - SVG 路径转 custGeom。
  - 生成最小的 PPTX 包（母版、版式、主题）。
  - 所有换算都是导入公式的逆运算。
- `zipStore.ts`：同步写 ZIP（不压缩）。JSZip 在插件沙箱里每 16 KB 让出一次，200 MB 打包一直没有完成。
- `figmaToPptx.ts`：
  - 选中的每个顶层 Frame 导出为一页。
  - 组 → grpSp；矩形 / 圆角 / 上下同圆角 → 预设形状；其他矢量 → custGeom；图片 → pic（保留裁剪、透明度）；线 → cxnSp（带箭头）。
  - 文字 → 文本框，逐段写字体、字号、颜色、字距、大小写、行距。
  - 透明度、投影、内阴影、发光按导入的逆公式写回。
  - 隐藏图层写成 `hidden="1"`。
  - 蒙版和溢出裁剪的 Frame 导出为图片（SVG + PNG 备用），并在报告里列出；模糊等 PowerPoint 没有的效果也列出。
- 插件界面新增 "Figma → PowerPoint" 区域，显示将导出几页，导出后列出转成图片和丢弃的内容。

**测试**：
- `test:real-fixes` 新增检查：隐藏形状、18pt 默认字号（显式字号优先）、渐变轮廓、sysDot 虚线、上标 / 字距 / 大写解析。
- 新增 `test:export`：变换、渐变往返；生成的包能被我们自己的解析器读回。
- `test:p0`、`test:structure`、`test:slim` 全部通过。
- 测试框架修正：
  - mock 在换页时不再清空图片表，跨页复用的图片之前在本地渲染里会丢失。
  - 序列化场景时带上 `visible`。

## 2026-12-20 · 符号错位：翻转、预设形状、线条、SVG 图标

**结果**：Figma 实测重新导入 实测 PPT 完整版，两边都有的 25 页平均偏差 5.22% → 4.74%（付费插件 6.35%），24 页比付费插件更接近 PowerPoint。

**修改**：
- `src/parser/presetGeometry.ts`（新增）：按 ECMA 预设公式生成 rightArrow、leftArrow、upArrow、downArrow、leftRightArrow、plus、mathPlus、mathMinus、chevron、homePlate、triangle、rtTriangle、parallelogram、trapezoid、bentConnector2/3 的路径，支持 avLst 和翻转。
- `slideParser.ts`：
  - 翻转的组递归镜像子元素（`mirrorElement`）。
  - 翻转形状的渐变跟着镜像（`mirrorFill`）。
  - 读取线端 headEnd/tailEnd（`withLineEnds`）。
  - 肘形连接线转为路径。
  - 只有 SVG 的图片读取 `svgBlip`。
  - 图片裁剪不再因翻转交换。
- `shapeConverter.ts`：线条按"先翻转、再绕中心旋转"计算起点和终点，带线端时用 VectorNode 的 strokeCap。
- `imageConverter.ts`：SVG 图片用 `createNodeFromSvg`（`fitSvgToBox` 补 viewBox 并拉伸到框）。翻转的位图用 `applyPptTransform` 写入镜像矩阵。
- `visualUtils.ts`：新增 `applyPptTransform`。
- `groupConverter.ts`：组绕中心旋转。
- `textConverter.ts`：
  - Poppins 单倍行距 1.5 → 1.2。
  - 每段都写入明确的行高。
  - 自然宽度只超出 8% 以内时放宽文字框，不折行。
- `fontResolver.ts`：Light 等细字重加粗时变为 Medium，不再直接用 Bold。

**测试**：
- `test:real-fixes` 新增翻转与符号检查（组镜像、箭头方向、加号、线条端点、线端、SVG、渐变镜像），全部通过。
- 模拟器支持 relativeTransform 镜像矩阵、`setVectorNetworkAsync` 和 `createNodeFromSvg`。

## 2026-12-20 · 对齐付费插件：实测 PPT 完整版

**结果**：在 Figma 桌面端导入 430 MB、27 页的完整版，一次成功（1328 个元素，约 10 分钟）。两边都有的 25 页里，与 PowerPoint 的平均偏差为我们 5.22%、付费插件 6.35%，我们在 22 页上更接近 PowerPoint。

**修改**：
- `slideParser.ts`：组缩放不再缩放字号、线宽和阴影，只缩放圆角。新增 `parseBodyProps`，读取内边距、换行、垂直对齐、自动缩小字号。段落读取行距和段前段后间距，文字读取渐变填充。
- `layoutParser.ts`：列表样式继承渐变填充和行距。新增 `parseLineSpacing` 和 `parseParagraphSpace`。
- `textConverter.ts`：新增 `createBoxText`，按内边距、换行和垂直对齐排版。行距转成 Figma 的百分比或像素。渐变文字用 `fillToPaints`。
- `visualUtils.ts`：新增 `rotateAboutCenter`。Figma 绕左上角旋转，这里改为绕中心旋转，形状、图片、组、表格和图表都已改用。
- `src/parser/emf.ts`（新增）：从 EMF 中提取位图（EMF+ 图像对象、DIB 记录），输出 PNG 或 JPEG。
- `chartParser.ts` 和 `chartConverter.ts`：读取系列和数据点的填充、数据标签、坐标轴、网格线、gapWidth 和 overlap。新增 `renderStyledBars` 和 `formatValue`，按 Excel 数字格式显示标签。修正小数属性被 `parseInt` 截断的问题。
- `code.ts`：新导入的画框放在页面已有内容的下方，不再与之前的导入重叠。

**测试**：
- `test:real-fixes` 新增组缩放、`bodyPr`、渐变文字、行距、EMF 位图和旋转中心的检查，全部通过。
- 模拟器的文字排版改为支持混合字号和行距，旋转规则与 Figma 一致（绕左上角）。

## 2026-12-20 · Figma 实测：超过 4096 px 的图片

**问题**：在 Figma 桌面端实测导入一份真实 PPT 时，各页背景全部缺失（与 PowerPoint 的偏差为 84 / 49 / 42 / 95%）。原因是 `figma.createImage` 不接受任何一边超过 4096 px 的图片，而这份 PPT 有 8 张背景图在 5000–8192 px 之间。

**修复**：
- `src/parser/imageSize.ts`：从文件头读取 PNG、JPEG、GIF 的尺寸，并计算缩到 4096 以内的目标尺寸。
- `parsePPTX(data, { prepareMedia })`：每个媒体文件在被使用前都会经过这个回调。
- `src/code.ts` 的 `fitImageForFigma`：图片过大时发 `resize-image` 消息给界面，等待 `resize-image-result`（最多 60 秒，失败时退回原图）。
- `src/ui.ts` 的 `resizeImage`：用 canvas 等比缩小。
- 自由形状：补偿 Figma 设置 `vectorPaths` 后的原点平移（`placeVectorOrigin`）。

**测试**：
- 模拟器的 `createImage` 也会拒收超大图片；`convert.ts` 用 resvg 走同样的缩小流程。
- `test:real-fixes` 新增 5 项检查。
- Figma 实测偏差降到 3.6 / 10.5 / 2.9 / 3.6%。

## 2026-12-20 · 真实大文件修复（①→④）

用一份 100 MB、4 页的真实 PPT 和 PowerPoint 自己的导出图逐页对比。修复后，偏差像素的占比变化如下：

| 页 | 修复前 | 修复后 |
|---|---|---|
| 1 | 11.0% | 5.0% |
| 2 | 86.8% | 11.3% |
| 3 | 83.9% | 4.3% |
| 4 | 30.8% | 4.7% |

**修改内容**
- **版式和母版装饰**：版式里的组合、图片以前会被丢掉，现在改为与幻灯片共用元素解析器。同时新增母版装饰，并支持「隐藏背景图形」（showMasterSp）。
- **文本框自带样式**：读取文本框自带的 lstStyle，包括对齐、字号、粗体、斜体、颜色和字体。粗体和斜体按三态处理。整条继承链都没有字体时，使用主题字体。
- **字体名里带字重**：新增 `fontResolver`，把「Poppins SemiBold」这类名字解析为 Poppins / SemiBold。找不到时按最接近的字重降级，最后才退回 Inter。
- **元素顺序**：XML 解析时保留元素的原始顺序。此前叠放顺序、段落内换行和路径命令的顺序都会错乱。
- **自定义形状（custGeom）**：转换为 Figma 矢量，支持参考线公式和 arcTo。
- **图片裁剪（srcRect）**：改用 CROP 模式加 imageTransform，裁剪后的图片会像 PowerPoint 一样拉伸填满图框。
- **测试**：新增 `npm run test:real-fixes`（32 项）。测试工具新增环境变量 `HARNESS_SCALE`、调试脚本 `dump-parsed.ts`，渲染器支持 CROP 模式和数值字重。

## 2026-12-20: P0 细节还原——透明度、圆角、投影

**背景：** 原版在三类细节上与 PowerPoint 明显不一致：半透明全部变成不透明；默认圆角矩形没有圆角；投影、内阴影、发光全部丢失。

**变更：**
- **透明度**（`xmlUtils.ts`）：解析颜色的 `alpha` / `alphaMod` / `alphaOff`，作用于纯色填充、渐变色标、线条、文字、表格单元格、样式引用（fillRef/lnRef）以及阴影颜色。图片的 `alphaModFix` 映射为图片 paint 的 opacity。新增 `scrgbClr` / `hslClr`。
- **渐变**：保留全部色标及各自的 alpha（原版只取第一个色标）。`lin ang` / `scaled` 用正确的 Figma gradientTransform 表示（原版是绕原点旋转，角度不为 0 时会偏移）。`path` 渐变近似为径向渐变。
- **圆角**（`visuals.ts`）：按 OOXML 定义计算 `r = adj/100000 × min(w,h)`，`avLst` 为空时取默认值 16667（原版直接返回无圆角）。支持 round1Rect / round2SameRect / round2DiagRect 的单角、双角，以及 flipH/flipV 对角的影响。圆角以相对值保存，组缩放后依然精确。图片的圆角框、椭圆裁剪也已支持。
- **投影**（`visuals.ts` / `visualUtils.ts`）：`outerShdw` 映射为 DROP_SHADOW，`innerShdw` 映射为 INNER_SHADOW，`glow` 映射为偏移为 0 的 DROP_SHADOW。解析主题的 `effectStyleLst`，`effectRef idx` 指向主题效果，并把 phClr 绑定到引用颜色；显式的空 `<a:effectLst/>` 优先于主题效果。文字投影（rPr/effectLst）、组的投影、图片的投影都已支持。sx/sy 阴影缩放近似为 spread 加锚点偏移。
- **换算系数标定**（用 PowerPoint 自身的渲染测量边缘轮廓）：
  - PowerPoint 阴影边缘是 σ ≈ blurRad/3 的高斯分布 → Figma radius = blurRad × 2/3（按 Figma/CSS 的 σ = radius/2）。
  - 发光 ≈ 外扩 rad/2 后再做 σ ≈ rad/6 的模糊 → spread = rad/2，radius = rad/3。
  - PowerPoint 的内阴影画在方向所指的一侧，Figma 和 CSS inset 相反 → 偏移取反。
  - 半透明形状的阴影能透过填充看到，强度乘以填充 alpha → `showShadowBehindNode = true`。
- **顺带修复（原有 bug）**：显式的 `<a:ln><a:noFill/>`（"无线条"）之前会被主题 lnRef 覆盖，导致 PowerPoint 新建的形状都多出一圈深色描边。

**验证：**
- `npm run test:p0`：30 项断言，基于合成 OOXML，不需要 fixture，任何平台都能跑。
- `test/harness/make-p0-fixture.ps1`（Windows + Office）：由 PowerPoint 生成 4 页测试文件，并导出 PowerPoint 自身的渲染图作为基准。用同一个测试渲染器对比原版和修复后，"误差超过 40/255 的像素占比"：透明度页 45.1% → 4.6%，圆角页 2.8% → 0.2%，投影页 10.3% → 1.5%，图片页 17.8% → 0.5%。剩余差异来自字体（渲染器用替代字体）、`path="rect"` 渐变的近似、图片非等比拉伸（Figma 的 FILL 会裁剪）。
- `npm run test:structure` 全部通过。

**未验证：** 测试渲染器是对 Figma 的近似。Figma 实际的模糊 σ 约定、内阴影方向和 showShadowBehindNode 的表现，还需要在 Figma 里加载插件实测确认。
