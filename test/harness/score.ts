/**
 * Visual regression on the public sample deck: convert it with the real
 * parser + converters (mock Figma), render, and compare each slide with
 * PowerPoint's own render (test/fixtures/<name>/ground-truth/).
 *
 * Score = percentage of pixels that differ by more than 40/255 on any channel.
 * The run fails when a slide is more than 0.5 points worse than the committed
 * baseline (test/fixtures/<name>/baseline.json). `--update` rewrites the
 * baseline after an intended change.
 *
 * Text is drawn by an approximate renderer here, so the absolute numbers are
 * pessimistic for text-heavy slides; the point is catching regressions.
 *
 * Usage: tsx test/harness/score.ts [fixture=sample] [--update]
 */
import * as fs from 'fs';
import * as path from 'path';
import { inflateSync } from 'zlib';
import { execFileSync } from 'child_process';

/** Minimal PNG reader (8-bit, colour types 0/2/3/4/6, no interlace) → RGBA. */
export function readPng(file: string): { width: number; height: number; data: Uint8Array } {
  const b = fs.readFileSync(file);
  let at = 8, width = 0, height = 0, depth = 0, type = 0, interlace = 0;
  const idat: Buffer[] = [];
  let palette: Buffer | null = null, trns: Buffer | null = null;
  while (at < b.length) {
    const len = b.readUInt32BE(at), kind = b.toString('latin1', at + 4, at + 8), body = b.subarray(at + 8, at + 8 + len);
    if (kind === 'IHDR') { width = body.readUInt32BE(0); height = body.readUInt32BE(4); depth = body[8]; type = body[9]; interlace = body[12]; }
    else if (kind === 'PLTE') palette = Buffer.from(body);
    else if (kind === 'tRNS') trns = Buffer.from(body);
    else if (kind === 'IDAT') idat.push(Buffer.from(body));
    else if (kind === 'IEND') break;
    at += 12 + len;
  }
  if (depth !== 8 || interlace) throw new Error(`${file}: only 8-bit non-interlaced PNG is supported`);
  const channels = ({ 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 } as Record<number, number>)[type];
  const raw = inflateSync(Buffer.concat(idat));
  const stride = width * channels;
  const px = new Uint8Array(stride * height);
  for (let y = 0; y < height; y++) {
    const filter = raw[y * (stride + 1)];
    const row = raw.subarray(y * (stride + 1) + 1, (y + 1) * (stride + 1));
    for (let x = 0; x < stride; x++) {
      const a = x >= channels ? px[y * stride + x - channels] : 0;
      const up = y ? px[(y - 1) * stride + x] : 0;
      const c = x >= channels && y ? px[(y - 1) * stride + x - channels] : 0;
      let v = row[x];
      if (filter === 1) v += a;
      else if (filter === 2) v += up;
      else if (filter === 3) v += (a + up) >> 1;
      else if (filter === 4) { const p = a + up - c, pa = Math.abs(p - a), pb = Math.abs(p - up), pc = Math.abs(p - c); v += pa <= pb && pa <= pc ? a : pb <= pc ? up : c; }
      px[y * stride + x] = v & 255;
    }
  }
  const data = new Uint8Array(width * height * 4);
  for (let i = 0; i < width * height; i++) {
    let r = 0, g = 0, bl = 0, al = 255;
    if (type === 0) { r = g = bl = px[i]; }
    else if (type === 2) { r = px[i * 3]; g = px[i * 3 + 1]; bl = px[i * 3 + 2]; }
    else if (type === 3) { const k = px[i]; r = palette![k * 3]; g = palette![k * 3 + 1]; bl = palette![k * 3 + 2]; al = trns && k < trns.length ? trns[k] : 255; }
    else if (type === 4) { r = g = bl = px[i * 2]; al = px[i * 2 + 1]; }
    else { r = px[i * 4]; g = px[i * 4 + 1]; bl = px[i * 4 + 2]; al = px[i * 4 + 3]; }
    // flatten on white, like a slide
    const k = al / 255;
    data[i * 4] = r * k + 255 * (1 - k); data[i * 4 + 1] = g * k + 255 * (1 - k); data[i * 4 + 2] = bl * k + 255 * (1 - k); data[i * 4 + 3] = 255;
  }
  return { width, height, data };
}

export function percentOff(a: ReturnType<typeof readPng>, b: ReturnType<typeof readPng>, threshold = 40): number {
  if (a.width !== b.width || a.height !== b.height) throw new Error(`size mismatch: ${a.width}×${a.height} vs ${b.width}×${b.height}`);
  let off = 0;
  for (let i = 0; i < a.data.length; i += 4) {
    if (Math.abs(a.data[i] - b.data[i]) > threshold || Math.abs(a.data[i + 1] - b.data[i + 1]) > threshold || Math.abs(a.data[i + 2] - b.data[i + 2]) > threshold) off++;
  }
  return (off / (a.width * a.height)) * 100;
}

function main() {
  const args = process.argv.slice(2);
  const update = args.includes('--update');
  const fixture = args.find((a) => !a.startsWith('--')) || 'sample';
  const dir = path.resolve(__dirname, '../fixtures', fixture);
  const gtDir = path.join(dir, 'ground-truth');
  const files = fs.existsSync(gtDir) ? fs.readdirSync(gtDir).filter((f) => /^slide-\d+\.png$/.test(f)).sort() : [];
  if (!files.length) { console.log(`skip: no ground truth in ${gtDir}`); return; }

  // Render at the ground truth's size (slides are measured in points: 1 pt = 1 px at scale 1).
  const first = readPng(path.join(gtDir, files[0]));
  const tsx = path.resolve(__dirname, '../../node_modules/tsx/dist/cli.mjs');
  const out = execFileSync(process.execPath, [tsx, path.join(__dirname, 'convert.ts'), fixture], {
    env: { ...process.env, HARNESS_GT_WIDTH: String(first.width) }, encoding: 'utf8',
  });
  if (process.env.VERBOSE) console.log(out);

  const baselinePath = path.join(dir, 'baseline.json');
  const baseline: Record<string, number> = fs.existsSync(baselinePath) ? JSON.parse(fs.readFileSync(baselinePath, 'utf8')) : {};
  const scores: Record<string, number> = {};
  let failed = 0;
  for (const f of files) {
    const score = +percentOff(readPng(path.join(gtDir, f)), readPng(path.join(dir, 'out', 'harness', f))).toFixed(2);
    scores[f] = score;
    const was = baseline[f];
    const worse = was !== undefined && score > was + 0.5;
    if (worse) failed++;
    console.log(`${worse ? '✗' : '✓'} ${f}: ${score.toFixed(2)}% of pixels differ${was === undefined ? '' : ` (baseline ${was.toFixed(2)}%)`}`);
  }
  const mean = Object.values(scores).reduce((a, b) => a + b, 0) / files.length;
  console.log(`mean ${mean.toFixed(2)}%`);
  if (update || !fs.existsSync(baselinePath)) { fs.writeFileSync(baselinePath, JSON.stringify(scores, null, 2) + '\n'); console.log(`baseline written: ${path.relative(process.cwd(), baselinePath)}`); }
  else if (failed) { console.error(`${failed} slide(s) regressed`); process.exit(1); }
}

if (require.main === module) main();
