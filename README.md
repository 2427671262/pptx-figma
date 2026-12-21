# PPTX ⇄ Figma

A Figma plugin that imports PowerPoint files as editable layers, and exports Figma frames back to an editable `.pptx`.

[中文说明](README.zh-CN.md)

- **Import**: text, shapes, pictures, tables, charts, groups, layouts and masters become real Figma layers, positioned as PowerPoint draws them.
- **Export**: frames become slides with native PowerPoint text, shapes, pictures and groups. Only what PowerPoint cannot express is turned into a picture, and the plugin tells you which layers those were.
- **Private**: files are read and converted on your computer. The plugin makes no network requests (`networkAccess: none` in the manifest).
- **Large files**: decks of several hundred megabytes import without loading their video into memory.
- English and 中文 interface.

This project is a fork of [iori73/pptx-to-design](https://github.com/iori73/pptx-to-design) (MIT). See [Credits](#credits).

![Importing the sample deck and exporting it again](docs/demo.gif)

## How close is it?

Fidelity is measured against PowerPoint's own render of each slide: the share of pixels that differ by more than 40/255 on any channel. Lower is better.

| Deck | This plugin | Notes |
| --- | --- | --- |
| Public sample deck, 8 slides ([test/fixtures/sample](test/fixtures/sample)) | 1.5% mean | Reproduce with `npm run test:visual` |
| Real 27-slide work deck, 430 MB (not in the repository) | 2.5% mean | A commercial importer measured the same way: 6.3% |

Both rows come from the test renderer in this repository, which draws text approximately. Imported in Figma itself and screenshotted there, the sample deck measures 1.5% mean as well (0.4%–3.6% per slide), and six slides of the real deck measured 1.0%–3.1%. One real deck is one data point, not a benchmark.

## Install

The plugin is not on Figma Community yet. To run it from source:

```sh
npm install
npm run build
```

Then in the Figma desktop app: **Plugins → Development → Import plugin from manifest…** and pick `manifest.json`.

## Use

### PowerPoint → Figma

1. Run the plugin and drop a `.pptx` on it (or click to choose one).
2. Optional settings:
   - **Slides to import**: leave empty for all, or a range such as `1-5, 8`.
   - **Import videos**: off by default. Off, a video becomes its poster frame, named `▶ …`. On, mp4 / mov / webm up to 100 MB become playable video fills (this needs a paid Figma plan; when Figma refuses one, the poster frame is used and the result says so).
   - **One frame per slide**, **Keep PowerPoint layer names**.
   - **Organize layers**: turns cards into frames and names layers after their text. **Auto Layout in cards** goes one step further where it is safe.
3. **Import to Figma**. You can cancel at any time; slides already built stay.

When it finishes, the plugin lists fonts it had to substitute and anything it could not convert exactly. **Copy diagnostics** puts a short report on the clipboard for a bug report (no file name, no slide text).

In a Figma Slides file the same import creates real slides.

### Figma → PowerPoint

1. Select the frames to export (nothing selected: every frame on the page).
2. Open the **Export** tab and press **Export .pptx**.

Each frame becomes one slide, sized to the first frame.

## What is converted

| PowerPoint | In Figma |
| --- | --- |
| Text: font, size, weight, italic, underline, colour, gradient, letter spacing, caps, line and paragraph spacing, bullets, numbered lists, insets, anchor, autofit shrink | Text layers with per-range styles |
| Rectangles, rounded rectangles (all corner variants), ellipses, lines, connectors (straight, elbow, curved) with arrowheads | Native shapes and vectors |
| About 60 preset shapes (arrows, stars, callouts, brackets, flowchart, hearts, donuts, arcs …) and any custom geometry | Vectors drawn from the ECMA-376 geometry definitions, adjust handles included |
| Solid and gradient fills, transparency, outlines, dashes | Paints with the same stops and angles |
| Shadows (outer, inner), glow, theme effect styles | Effects |
| Pictures: crop, transparency, rounded and elliptical frames, flips, SVG, EMF with an embedded bitmap | Image fills (SVG stays vector) |
| Tables: table styles (header, banding, borders), merged cells, cell margins | Frames per cell |
| Charts: bar, column, stacked, line, area, pie, doughnut | Editable shapes |
| SmartArt | A group of editable shapes and text (from the drawing PowerPoint saves with the diagram) |
| Groups, rotation, flips, hidden shapes, layout and master artwork | Groups, transforms, hidden layers |

| Figma | In PowerPoint |
| --- | --- |
| Text with mixed styles | Text boxes with runs |
| Rectangles, ellipses, lines, polygons, stars, vectors, boolean operations | Shapes and freeforms (curves and arcs kept) |
| Solid, linear and radial fills, opacity, strokes, corner radii, drop and inner shadows | The matching DrawingML |
| Images with crop | Pictures |
| Groups and frames | Groups |
| Masks, clipped content that overflows, blurs, videos | A picture of that layer (listed in the result) |

## Known limits

- Animations and transitions are not imported.
- Audio is not imported. Video is a poster frame unless **Import videos** is on.
- Superscript and subscript text is made smaller but not raised or lowered: the Figma plugin API cannot shift a text range's baseline.
- Arrowheads use Figma's own end caps, which have one size: they come out larger than PowerPoint's small and medium heads. Exported back to PowerPoint they are real arrowheads again.
- Numbered and bulleted paragraphs keep their markers, but a hanging indent on wrapped lines is approximate.
- A font that is not installed is replaced by the nearest available style, and the result lists every substitution. A missing italic is imitated by slanting the text box 10°.
- Preset shapes outside the supported set are drawn as rectangles and reported. 3-D effects, WordArt warps, soft edges, reflections and artistic picture effects are not reproduced.
- A text box whose paragraphs are aligned differently (left, centre, right) becomes one text layer per alignment, because a Figma text layer has a single alignment.
- Scatter, radar, bubble, stock and the newer chart types (funnel, treemap …) become placeholders. 3-D charts are drawn flat.
- Images larger than 4096 px on a side are downscaled to Figma's limit.
- Angular and diamond gradients export to PowerPoint as radial gradients.
- A Figma Slides file is 16:9: decks in another ratio are scaled to fit.

## Development

```sh
npm test            # type-check + all checks that need neither PowerPoint nor Figma
npm run test:visual # render the sample deck and compare with PowerPoint's renders
npm run build       # dist/code.js and dist/ui.html
npm run watch       # rebuild on change
```

- `src/parser` reads the package (OOXML → a plain element tree), `src/converters` builds Figma nodes from it, `src/export` writes `.pptx`, `src/ui.*` is the plugin window.
- `src/zipReader.ts` and `src/slimPptx.ts` read the file lazily in the plugin window and hand over only the parts the import uses.
- `test/harness` runs the real parser and converters against a mock of the Figma API and renders the result, so most fidelity work can be checked without opening Figma.
- `test/fixtures/sample` is a synthetic deck built by `test/harness/make-sample-fixture.ps1` (Windows + PowerPoint), with PowerPoint's renders in `ground-truth/`. Add a slide there when you fix something, re-run the script, then `npx tsx test/harness/score.ts sample --update`.
- To test a private deck, put it in `test/fixtures/<name>/<name>.pptx` (ignored by git) and run `npx tsx test/harness/convert.ts <name>`.

The Chinese development log in [docs/dev-log.zh-CN.md](docs/dev-log.zh-CN.md) records each fix with its cause and measured effect.

Bug reports are welcome: please paste the plugin's **Copy diagnostics** output, and attach a one-slide file if you can.

## Credits

Forked from [pptx-to-design](https://github.com/iori73/pptx-to-design) by Iori, which provided the parser and converter skeleton, chart import, Figma Slides support and the layer-organizing options. Its improvement log is kept in [docs/upstream-log.ja.md](docs/upstream-log.ja.md).

Added in this fork: export to `.pptx`; the lazy large-file reader, slide ranges and cancel; preset and custom geometry; SmartArt; table styles; effects, transparency and corner fidelity; flips and rotation; font resolution and substitution reports; layout/master inheritance fixes; the English/Chinese interface; and the test decks and scoring tools. Details are in [CHANGELOG.md](CHANGELOG.md).

Dependencies: [JSZip](https://stuk.github.io/jszip/) and [fast-xml-parser](https://github.com/NaturalIntelligence/fast-xml-parser).

## License

[MIT](LICENSE)
