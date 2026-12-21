# Figma Community listing

Copy for the publish dialog. Art: `icon-128.png` (icon, 128 × 128), `cover-1920x1080.png` (thumbnail, 1920 × 1080). `figma-render-slide-06.png` is the screenshot of a frame the plugin made in Figma that the cover uses. `carousel-1..3.png` are the carousel pictures. Regenerate all of them with `python store/make_art.py`. Testing video link for reviewers: https://github.com/2427671262/pptx-figma/blob/main/docs/demo.gif

## English

**Name**

PPTX ⇄ Figma

**Tagline** (max 100 characters)

Import PowerPoint as editable layers, export frames back to an editable .pptx. Runs locally.

**Description**

Bring a PowerPoint deck into Figma as real, editable layers, and send Figma frames back to PowerPoint as real, editable slides.

PowerPoint → Figma
• Text, shapes, pictures, tables, charts, SmartArt and groups become Figma layers, placed where PowerPoint draws them.
• Layout and master artwork, table styles, about 60 preset shapes, custom shapes, connectors with arrowheads, gradients, transparency, shadows and glow.
• Built for big decks: hundreds of megabytes import without reading the videos into memory. Pick a slide range, cancel at any time.
• Videos arrive as poster frames, or as playable video fills when you ask for them (paid Figma plans).
• Fonts are matched by family, weight and width; names written by Chinese, Japanese and Korean Office (微软雅黑, 等线, ＭＳ ゴシック) are found under their English names.
• Works in Figma Design and in Figma Slides.

Figma → PowerPoint
• Select frames, press Export. Each frame becomes a slide with native text, shapes, pictures and groups.
• Corner radii, gradients, opacity and shadows are written as PowerPoint's own properties.
• Layers PowerPoint cannot express (masks, blurs, videos) are exported as pictures, and the plugin lists them.

Honest results
• After every import the plugin lists the fonts it had to substitute and anything it could not convert exactly.
• Not converted: animations, transitions, audio, 3-D effects, WordArt warps.

Private
• Your file is read and converted on your computer. The plugin makes no network requests.

Open source (MIT), based on pptx-to-design by Iori. Source, known limits and bug reports: https://github.com/2427671262/pptx-figma

**Tags**

pptx, powerpoint, ppt, import, export, slides, presentation, converter, keynote, deck

**Category**: Import & export (or "File organization" if that is not offered)

**Support contact**: https://github.com/2427671262/pptx-figma/issues

**Network access**: "This plugin makes no network requests" — it is declared in the manifest, so Figma shows it automatically.

## 中文

**名称**

PPTX ⇄ Figma

**一句话介绍**

把 PPT 导入为可编辑图层，把画框导出成可编辑的 .pptx，全程本地处理。

**介绍**

把 PowerPoint 文件导入 Figma，得到真正可编辑的图层；也能把 Figma 画框导出回 PowerPoint，得到真正可编辑的幻灯片。

PowerPoint → Figma
• 文字、形状、图片、表格、图表、SmartArt、分组都变成 Figma 图层，位置与 PowerPoint 一致。
• 支持版式和母版图形、表格样式、约 60 种预设形状、自定义形状、带箭头的连接线、渐变、透明度、阴影和发光。
• 为大文件设计：几百 MB 的 PPT 也能导入，视频不会被读进内存。可以只导入指定页，随时取消。
• 视频默认导入封面图，也可以选择导入为可播放的视频（需要 Figma 付费版）。
• 字体按字族、字重、字宽匹配；中文 Office 写入的字体名（微软雅黑、等线、思源黑体等）会自动对应到 Figma 里的字体。
• 支持 Figma Design 和 Figma Slides。

Figma → PowerPoint
• 选中画框，点击导出。每个画框变成一页，文字、形状、图片、分组都是 PowerPoint 原生对象。
• 圆角、渐变、不透明度、阴影都写成 PowerPoint 自己的属性。
• PowerPoint 无法表达的图层（蒙版、模糊、视频）会导出为图片，并列出是哪些。

如实报告
• 每次导入后，插件会列出被替换的字体，以及没能精确转换的元素。
• 不转换：动画、切换效果、音频、三维效果、艺术字变形。

隐私
• 文件只在你的电脑上读取和转换，插件不发任何网络请求。

开源（MIT），基于 Iori 的 pptx-to-design。源码、已知限制和问题反馈：https://github.com/2427671262/pptx-figma
