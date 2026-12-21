/**
 * Harness orchestrator: runs the REAL parser + slide assembly against the mock
 * Figma API, serializes each slide, renders SVG → PNG, and writes a scene JSON.
 *
 * Usage: tsx test/harness/convert.ts <fixtureName>
 * Reads:  test/fixtures/<name>/<name>.pptx
 * Writes: test/fixtures/<name>/out/harness/slide-N.png
 *         test/fixtures/<name>/out/harness/scene.json
 */
import './figma-mock'; // installs globalThis.figma — MUST be first
import * as fs from 'fs';
import * as path from 'path';
import { Resvg } from '@resvg/resvg-js';
import { parsePPTX } from '../../src/parser/pptxParser';
import { createSlideFrame } from '../../src/converters/slideConverter';
import { currentPage, resetFigma, fontRequests, warnings, applyAutoLayouts } from './figma-mock';
import { serializeNode } from './serialize';
import { renderSlideSVG } from './render-svg';
import { loadConfig } from './config';
import { readImageSize, downscaleTarget } from '../../src/parser/imageSize';

async function main() {
  const fixture = process.argv[2];
  if (!fixture) {
    console.error('Usage: tsx test/harness/convert.ts <fixtureName>');
    process.exit(1);
  }
  const cfg = loadConfig();
  const fixtureDir = path.resolve(__dirname, '../fixtures', fixture);
  const pptxPath = findPptx(fixtureDir, fixture);
  const outDir = path.join(fixtureDir, 'out', 'harness');
  fs.mkdirSync(outDir, { recursive: true });

  const buf = fs.readFileSync(pptxPath);
  const arrayBuffer = buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);

  // Same path as the plugin: images over 4096 px are downscaled before Figma sees
// them (the plugin does it on a canvas in its UI; here resvg plays that part).
  const result = await parsePPTX(arrayBuffer as ArrayBuffer, { prepareMedia: downscaleForHarness });
  const scenes: any[] = [];

  for (let i = 0; i < result.slides.length; i++) {
    resetFigma();
    const slide = result.slides[i];
    const frame = await createSlideFrame(
      slide, result.slideWidth, result.slideHeight,
      { separateFrames: false, preserveNames: true, organizeLayers: process.env.ORGANIZE === '1', autoLayout: process.env.AUTOLAYOUT === '1' }, i
    );
    applyAutoLayouts(frame);
    const root = serializeNode(frame as any);
    // HARNESS_GT_WIDTH: render at exactly the width of an existing ground-truth image.
    const gtWidth = Number(process.env.HARNESS_GT_WIDTH);
    const scale = gtWidth > 0 ? gtWidth / result.slideWidth : cfg.scale;
    const svg = renderSlideSVG(root, result.slideWidth, result.slideHeight, scale);
    const n = String(i + 1).padStart(2, '0');
    if (process.env.DUMP_SVG) fs.writeFileSync(path.join(outDir, `slide-${n}.svg`), svg);
    const png = new Resvg(svg, { background: 'white' }).render().asPng();
    fs.writeFileSync(path.join(outDir, `slide-${n}.png`), png);
    scenes.push({
      index: i + 1,
      slideWidth: result.slideWidth,
      slideHeight: result.slideHeight,
      fontRequests: [...fontRequests],
      warnings: [...warnings],
      root,
    });
  }

  fs.writeFileSync(path.join(outDir, 'scene.json'), JSON.stringify({
    fixture, slideWidth: result.slideWidth, slideHeight: result.slideHeight,
    slideCount: result.slides.length, scenes,
  }, null, 2));

  console.log(`✓ Rendered ${result.slides.length} slide(s) → ${outDir}`);
}

function findPptx(dir: string, fixture: string): string {
  const candidates = [
    path.join(dir, `${fixture}.pptx`),
    path.join(dir, 'input.pptx'),
  ];
  for (const c of candidates) if (fs.existsSync(c)) return c;
  // Fall back to first .pptx in the dir.
  if (fs.existsSync(dir)) {
    const f = fs.readdirSync(dir).find((x) => x.toLowerCase().endsWith('.pptx'));
    if (f) return path.join(dir, f);
  }
  throw new Error(`No .pptx found in ${dir}`);
}

main().catch((e) => { console.error(e); process.exit(1); });

async function downscaleForHarness(_path: string, data: Uint8Array): Promise<Uint8Array> {
  const size = readImageSize(data);
  const target = size && downscaleTarget(size.width, size.height);
  if (!size || !target) return data;
  const href = `data:image/${size.format};base64,${Buffer.from(data).toString('base64')}`;
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="${target.width}" height="${target.height}">` +
    `<image width="${target.width}" height="${target.height}" preserveAspectRatio="none" xlink:href="${href}"/></svg>`;
  return new Uint8Array(new Resvg(svg).render().asPng());
}
