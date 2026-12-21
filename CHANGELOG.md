# Changelog

## 2.0.0

First release of this fork of [pptx-to-design](https://github.com/iori73/pptx-to-design). The plugin is renamed **PPTX ⇄ Figma** and gets its own plugin ID.

### New

- **Export Figma → PowerPoint.** Frames become slides with native text, shapes, pictures, groups, gradients, shadows and corner radii. Masks, overflowing clipped content, blurs and videos are exported as pictures, and the result lists them.
- **Large files.** The `.pptx` is read lazily in the plugin window: only the parts the import uses are read from disk, video and audio never enter memory, oversize images are downscaled before they reach Figma, and parts are handed to the plugin a few megabytes at a time. A 430 MB deck that used to take minutes to transfer now starts converting in seconds.
- **Slide range** (`1-5, 8`) and **Cancel** (slides already built are kept).
- **Videos**: poster frames by default, named `▶ …`; optionally real video fills.
- **Import report**: substituted fonts, elements that could not be converted exactly, and a **Copy diagnostics** button for bug reports.
- **SmartArt** is imported as editable shapes and text (it used to be dropped).
- **Table styles**: header row, banded rows, first/last column, borders and text colour from `tableStyles.xml`; cell margins; per-side borders.
- **About 60 preset shapes** drawn from their ECMA-376 definitions, adjust values included: arrows, stars, callouts, brackets and braces, flowchart shapes, heart, donut, pie, arc, block arc, cylinder, snipped rectangles, curved connectors and more. Unsupported presets are reported instead of silently becoming rectangles.
- **Custom geometry** (`custGeom`) including arcs; elbow and curved connectors; arrowheads on lines.
- **Interface** redesigned, follows Figma's light/dark theme, English by default with a 中文 switch.

### Fidelity fixes

- Transparency on fills, lines, gradient stops, text and pictures; all rounded-rectangle variants with their adjust values; outer and inner shadows, glow, theme effect styles.
- Flips and rotation for shapes, pictures, groups and text; mirrored preset shapes.
- Picture crop (`srcRect`) that stretches like PowerPoint; elliptical and rounded picture frames; SVG pictures as vectors; EMF pictures that hold a bitmap.
- Layout and master artwork, `showMasterSp`, hidden shapes (imported as hidden layers).
- Text: list-style inheritance (`lstStyle`, `defaultTextStyle`), tri-state bold/italic, typefaces with the weight in their name ("Poppins SemiBold"), insets and anchors, no-wrap boxes, autofit, letter spacing, caps, text that looks like a number ("+1", "000") kept as text.
- Mixed paragraph alignment in one box: one text layer per alignment.
- Missing italic styles are imitated by slanting the text box; every font substitution is listed.
- `tint` and `shade` colour modifiers are computed in linear light, as PowerPoint does.
- Images over 4096 px are downscaled instead of failing.
- A shape whose arrowheads Figma refuses is still drawn (as a plain line) and reported.
- Fonts: a family with several widths picks the right one (Arial no longer comes out as Arial Narrow); localized font names written by Chinese, Japanese and Korean Office ("微软雅黑", "等线", "ＭＳ ゴシック") are matched to the English names Figma lists.
- Lines: arrowheads on elbow and curved connectors; round and square line caps; round dots stay round; a plain line's stroke is centred where PowerPoint draws it (Figma paints a line layer's stroke on one side); connector layer names are kept.
- Export: straight lines and arrows are written as PowerPoint lines (unrotated box, flips, real arrowheads) and survive PowerPoint → Figma → PowerPoint unchanged; dash patterns with round caps keep their spacing.
- Slide range accepts spaces, full-width digits and Chinese punctuation ("1-3, 8", "１－３，８").

### Project

- Public sample deck with PowerPoint's own renders (`test/fixtures/sample`), a dependency-free visual score (`npm run test:visual`) and structural checks (`npm test`), CI on every push.
- MIT license file; README in English and Chinese.

Earlier history of the original project: [docs/upstream-log.ja.md](docs/upstream-log.ja.md). Detailed notes for each fix in this fork (Chinese): [docs/dev-log.zh-CN.md](docs/dev-log.zh-CN.md).
