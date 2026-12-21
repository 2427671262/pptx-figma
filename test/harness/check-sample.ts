/**
 * Facts about the public sample deck (test/fixtures/sample/sample.pptx, built
 * by make-sample-fixture.ps1) that must survive every change: table styles,
 * preset shape outlines, mixed paragraph alignment, colour maths.
 *
 * Usage: tsx test/harness/check-sample.ts
 */
import './figma-mock'; // installs globalThis.figma — MUST be first
import { readFileSync, existsSync } from 'fs';
import { parsePPTX } from '../../src/parser/pptxParser';
import { createSlideFrame } from '../../src/converters/slideConverter';
import { hasPresetOutline } from '../../src/parser/presetGeometry';
import { resetIssues, issues } from '../../src/converters/issues';
import { convertShapeElement } from '../../src/converters/shapeConverter';
import { exportFramesToPptx } from '../../src/export/figmaToPptx';
import { resetFigma } from './figma-mock';
import { PPTXShapeElement, PPTXTableElement } from '../../src/types/pptx';

const path = 'test/fixtures/sample/sample.pptx';
if (!existsSync(path)) { console.log(`skip: ${path} not found`); process.exit(0); }

let failed = 0;
const check = (ok: boolean, label: string) => { console.log(`${ok ? '✓' : '✗'} ${label}`); if (!ok) failed++; };
const walk = (n: any, f: (n: any) => void) => { f(n); for (const c of n.children || []) walk(c, f); };

(async () => {
  const b = readFileSync(path);
  const deck = await parsePPTX(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer);
  check(deck.slides.length === 8, `sample deck has 8 slides (${deck.slides.length})`);
  const opts = { separateFrames: false, preserveNames: true };

  // --- Table style (slide 3): the look comes from ppt/tableStyles.xml, not from the cells.
  const table = deck.slides[2].elements.find((e) => e.type === 'table' && e.name === 'Table') as PPTXTableElement;
  const cell = (r: number, c: number) => table.rows[r].cells[c];
  const run = (r: number, c: number) => cell(r, c).content[0].runs[0];
  check(cell(0, 0).backgroundColor?.toUpperCase() === '#156082', `header row takes the style's accent fill (${cell(0, 0).backgroundColor})`);
  check(run(0, 0).color?.toUpperCase() === '#FFFFFF' && run(0, 0).fontWeight === 'bold', 'header text is white and bold from the style');
  check(cell(1, 0).backgroundColor?.toUpperCase() === '#CCD2D8', `banded row: accent1 tint 40% in linear light = #CCD2D8 (${cell(1, 0).backgroundColor})`);
  check(cell(2, 0).backgroundColor?.toUpperCase() === '#E7EAED', `other rows: accent1 tint 20% = #E7EAED (${cell(2, 0).backgroundColor})`);
  check(cell(1, 1).borderLeft?.color.toUpperCase() === '#FFFFFF' && cell(1, 1).borderLeft?.width === 1, 'inner borders: 1 pt white from the style');
  check(cell(1, 0).padding?.left === 7.2 && cell(1, 0).padding?.top === 3.6, "cells use PowerPoint's default margins (0.1 in / 0.05 in)");
  const merged = deck.slides[2].elements.filter((e) => e.type === 'table')[1] as PPTXTableElement;
  check(merged.rows[1].cells[1].backgroundColor?.toUpperCase() === '#FFE696', "a cell's own fill overrides the style");

  resetFigma();
  const frame3 = await createSlideFrame(deck.slides[2], deck.slideWidth, deck.slideHeight, opts, 2) as any;
  const tableNode = frame3.children.find((n: any) => n.name === 'Table');
  const first = tableNode.children[0];
  check(tableNode.x === 60 && tableNode.y === 80 && first.x === 0 && first.y === 0, 'table frame sits at its slide position, cells are placed inside it');
  check(first.strokeAlign === 'CENTER' && first.strokeLeftWeight === 1 && first.strokes[0].color.r === 1, 'cell borders: one white stroke with a weight per side');
  const firstText = first.children.find((n: any) => n.type === 'TEXT');
  check(firstText && Math.abs(firstText.x - 7.2) < 1e-6, 'cell text starts after the left margin');

  // --- Preset shapes (slides 4, 6, 7): drawn from their geometry, never as a plain box.
  const presets = ['diamond', 'pentagon', 'hexagon', 'octagon', 'heart', 'frame', 'donut', 'pie', 'arc', 'blockArc', 'can', 'corner',
    'lightningBolt', 'star4', 'star5', 'star6', 'star8', 'notchedRightArrow', 'upDownArrow', 'snip1Rect', 'snip2SameRect', 'snip2DiagRect',
    'snipRoundRect', 'wedgeRectCallout', 'wedgeRoundRectCallout', 'wedgeEllipseCallout', 'leftBracket', 'rightBracket', 'bracketPair',
    'bracePair', 'leftBrace', 'rightBrace', 'flowChartDecision', 'flowChartTerminator', 'flowChartDocument', 'curvedConnector3'];
  const missing = presets.filter((p) => !hasPresetOutline(p));
  check(missing.length === 0, `${presets.length} preset outlines are defined${missing.length ? ` (missing: ${missing.join(', ')})` : ''}`);
  const shapes = [...deck.slides[5].elements, ...deck.slides[6].elements].filter((e) => e.type === 'shape') as PPTXShapeElement[];
  const boxes = shapes.filter((e) => e.unknownPreset);
  check(shapes.length === 48 && boxes.length === 0, `all ${shapes.length} sample preset shapes have an outline${boxes.length ? ` (fallback: ${boxes.map((e) => e.unknownPreset).join(', ')})` : ''}`);
  const heart = deck.slides[3].elements.find((e) => e.name === 'Heart') as PPTXShapeElement;
  check(heart.shapeType === 'custom' && !!heart.customPaths?.length, 'heart is a vector outline');

  resetFigma();
  const frame6 = await createSlideFrame(deck.slides[5], deck.slideWidth, deck.slideHeight, opts, 5) as any;
  const names = frame6.children.map((n: any) => n.name);
  const can = names.indexOf('Shape 13'), rim = names.indexOf('Shape 13 outline');
  check(can >= 0 && rim > can, "a cylinder's rim line is drawn above its fill");

  // A preset without an outline is drawn as a box and reported, not silently changed.
  resetFigma(); resetIssues();
  await convertShapeElement({ type: 'shape', shapeType: 'rect', x: 0, y: 0, width: 50, height: 50, name: 'Cloud', unknownPreset: 'cloud', fill: { type: 'solid', color: '#FF0000' } } as PPTXShapeElement, figma.createFrame());
  check(issues().some((i) => i.name === 'Cloud' && i.fallback === 'drawn as a rectangle'), 'an unsupported preset shape is reported');

  // --- Mixed alignment (slide 1): one text layer per alignment.
  resetFigma();
  const frame1 = await createSlideFrame(deck.slides[0], deck.slideWidth, deck.slideHeight, opts, 0) as any;
  const group = frame1.children.find((n: any) => n.name === 'Alignment');
  const aligns: string[] = [];
  walk(group, (n) => { if (n.type === 'TEXT') aligns.push(n.textAlignHorizontal); });
  check(aligns.join() === 'LEFT,CENTER,RIGHT', `left / centre / right paragraphs become three aligned layers (${aligns.join()})`);
  const spaced = frame1.children.find((n: any) => n.name === 'Spacing');
  check(spaced.rangeLetterSpacing?.some((r: any) => r.value.unit === 'PIXELS' && r.value.value === 6), 'letter spacing 6 pt is kept');

  // --- Lines (slide 2): arrowheads on an elbow connector, round dots.
  resetFigma();
  const frame2 = await createSlideFrame(deck.slides[1], deck.slideWidth, deck.slideHeight, opts, 1) as any;
  const elbow = frame2.children.find((n: any) => n.name === 'Elbow connector');
  check(elbow?.type === 'VECTOR' && elbow.vertexCaps?.[0] === 'NONE' && elbow.vertexCaps[elbow.vertexCaps.length - 1] === 'ARROW_EQUILATERAL', `an elbow connector keeps the arrowhead at its end (${elbow?.vertexCaps})`);
  check(/L/.test(elbow.vectorPaths[0].data) && elbow.vectorPaths[0].data.split('L').length === 4, 'and stays a three-segment path');
  const dotted = frame2.children.find((n: any) => n.name === 'Dotted');
  check(dotted.strokeCap === 'ROUND' && dotted.dashPattern[0] < 0.1 && dotted.dashPattern[1] === 16, `round "dot" dashes are circles one line width wide, 4 widths apart (${dotted.dashPattern})`);
  const dashed = frame2.children.find((n: any) => n.name === 'Dashed');
  check(dashed.type === 'LINE' && dashed.x === 60 && dashed.y === 282, `a plain line node sits half its weight lower: Figma paints its stroke on one side (y ${dashed.y})`);
  const arrow = frame2.children.find((n: any) => n.name === 'Arrow end');
  check(arrow.type === 'VECTOR' && arrow.y === 80, 'a line with an arrowhead is a vector, whose stroke is centred already');
  check(dashed.strokeCap === 'NONE' && dashed.dashPattern.join() === '16,12', `flat "dash" is 4 on, 3 off (${dashed.dashPattern})`);

  // --- SmartArt (slide 8): imported from the drawing PowerPoint saves with the diagram.
  const smart = deck.slides[7].elements.filter((e) => e.type === 'group') as any[];
  const flow = smart.find((e) => e.name === 'Process');
  const labels: string[] = [];
  for (const g of smart) for (const c of g.children) for (const p of c.text || c.paragraphs || []) labels.push(p.runs.map((r: any) => r.text).join(''));
  check(smart.length === 3 && flow?.children.length === 5, `three diagrams become groups of shapes (Process: ${flow?.children.length} shapes)`);
  check(['Plan', 'Build', 'Ship', 'One', 'Four', 'A', 'C'].every((t) => labels.includes(t)), 'diagram text is kept as text');
  check(flow.children.every((c: any) => c.x >= flow.x - 1 && c.x + c.width <= flow.x + flow.width + 1), "diagram shapes are placed inside the diagram's frame");

  // --- Round trip (slide 2): lines imported into Figma and exported again are
  // PowerPoint lines in the same place, with the same ends and dashes.
  {
    const lineFrame = figma.createFrame() as any;
    lineFrame.resize(deck.slideWidth, deck.slideHeight);
    const originals = (deck.slides[1].elements as any[]).filter((e) => e.type === 'shape' && e.shapeType === 'line');
    for (const e of originals) await convertShapeElement(e, lineFrame);
    const { data } = await exportFramesToPptx([lineFrame]);
    const back = (await parsePPTX(data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength) as ArrayBuffer)).slides[0].elements as any[];
    const close = (x: number, y: number) => Math.abs(x - y) < 0.02;
    const bad: string[] = [];
    for (const o of originals) {
      const r = back.find((e) => e.name === o.name);
      const same = r && r.shapeType === 'line' && close(r.x, o.x) && close(r.y, o.y) && close(r.width, o.width) && close(r.height, o.height) &&
        !!r.flipH === !!o.flipH && !!r.flipV === !!o.flipV && !(r.rotation) &&
        r.stroke?.width === o.stroke?.width && (r.stroke?.cap || '') === (o.stroke?.cap || '') &&
        !!r.stroke?.headEnd === !!o.stroke?.headEnd && !!r.stroke?.tailEnd === !!o.stroke?.tailEnd &&
        (o.stroke?.dash || []).every((d: number, i: number) => Math.abs((r.stroke?.dash?.[i] ?? -9) - d) < 0.02);
      if (!same) bad.push(o.name);
    }
    check(originals.length === 11 && bad.length === 0, `PowerPoint → Figma → PowerPoint: ${originals.length} lines come back as lines, same box, flips, ends and dashes${bad.length ? ` (differs: ${bad.join(', ')})` : ''}`);
  }

  if (failed) { console.error(`\n${failed} check(s) failed`); process.exit(1); }
  console.log('\nAll sample-deck checks passed');
})().catch((e) => { console.error(e); process.exit(1); });
