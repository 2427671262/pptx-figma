/**
 * The UI-side pre-pass must shrink the file without changing what the parser
 * sees (same slides, same elements, same image references), whether the result
 * is re-zipped (slimPptx) or handed over part by part (slimPackage), and a
 * slide range must keep exactly those slides under their original numbers.
 *
 * Usage: tsx test/harness/check-slim.ts [deck.pptx]
 * Default: the public sample deck; pass a large private deck to time it.
 */
import { readFileSync, existsSync } from 'fs';
import { slimPptx, slimPackage, openPackage, inspectPackage } from '../../src/slimPptx';
import { parsePPTX, PackageFiles } from '../../src/parser/pptxParser';
import { parseSlideRange } from '../../src/slideRange';

const path = process.argv[2] || 'test/fixtures/sample/sample.pptx';
if (!existsSync(path)) { console.log(`skip: ${path} not found`); process.exit(0); }

let failed = 0;
const check = (ok: boolean, label: string) => { console.log(`${ok ? '✓' : '✗'} ${label}`); if (!ok) failed++; };

function summary(r: Awaited<ReturnType<typeof parsePPTX>>) {
  const walk = (els: any[]): string[] => els.flatMap((e) => [
    `${e.type}:${e.name}:${e.type === 'image' ? (e.imageData ? e.imageData.length > 0 : 'none') : ''}`,
    ...(e.children ? walk(e.children) : []),
  ]);
  return r.slides.map((s) => `${s.index}>` + walk(s.elements).join('|'));
}

(async () => {
  // The slide range field.
  const range = (text: string) => JSON.stringify(parseSlideRange(text, 8));
  const rangeOk = range('1-3, 8') === '[1,2,3,8]' && range('8,2-3') === '[2,3,8]' && range(' 2 ') === '[2]' && range('１－３，８') === '[1,2,3,8]' && range('1 - 2；5、6') === '[1,2,5,6]'
    && parseSlideRange('', 8) === null && parseSlideRange('  ', 8) === null
    && parseSlideRange('9', 8) === undefined && parseSlideRange('3-1', 8) === undefined && parseSlideRange('a', 8) === undefined && parseSlideRange('0', 8) === undefined;
  console.log(`${rangeOk ? '✓' : '✗'} slide ranges: "1-3, 8", full-width input, empty = all, out-of-range refused`);
  if (!rangeOk) process.exitCode = 1;

  const input = new Uint8Array(readFileSync(path));
  const mb = (b: number) => (b / 2 ** 20).toFixed(1) + ' MB';
  let t = Date.now();
  const { data, stats } = await slimPptx(input);
  console.log(`slim: ${mb(stats.originalBytes)} → ${mb(stats.slimBytes)} in ${Date.now() - t} ms; left out ${stats.dropped.length} files (${mb(stats.dropped.reduce((a, d) => a + d.bytes, 0))})`);

  t = Date.now(); const a = await parsePPTX(input.buffer.slice(input.byteOffset, input.byteOffset + input.byteLength) as ArrayBuffer); const ta = Date.now() - t;
  t = Date.now(); const b = await parsePPTX(data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength) as ArrayBuffer); const tb = Date.now() - t;
  console.log(`parse: original ${ta} ms, slim ${tb} ms`);
  const sa = summary(a), sb = summary(b);
  check(sa.length === sb.length && sa.every((s, i) => s === sb[i]), `${sa.length} slides parse identically after slimming`);

  // Part-by-part hand-over, as the plugin receives it.
  const zip = await openPackage(new Blob([input]));
  const info = await inspectPackage(zip);
  check(info.slidePaths.length === a.slides.length, `inspectPackage counts ${a.slides.length} slides without reading the deck`);
  const files: PackageFiles = new Map();
  t = Date.now();
  await slimPackage(zip, {}, (part) => { files.set(part.path, part.text ?? part.data!); });
  const c = await parsePPTX(files);
  console.log(`parts: ${files.size} parts read and parsed in ${Date.now() - t} ms`);
  const sc = summary(c);
  check(sa.length === sc.length && sa.every((s, i) => s === sc[i]), 'part-by-part package parses identically');

  if (a.slides.length >= 3) {
    const wanted = [1, a.slides.length];
    const some: PackageFiles = new Map();
    const st = await slimPackage(zip, { slides: wanted }, (part) => { some.set(part.path, part.text ?? part.data!); });
    const d = await parsePPTX(some);
    const sd = summary(d);
    check(d.slides.map((s) => s.index).join() === wanted.join(), `slide range keeps slides ${wanted.join(' and ')} under their own numbers`);
    check(sd[0] === sa[0] && sd[1] === sa[sa.length - 1], 'slides in a range parse like in the full import');
    check(st.dropped.some((x) => x.reason === 'slide'), 'the other slides are left out of the hand-over');
  }

  let cancelledOk = false;
  try { await slimPackage(zip, { isCancelled: () => true }, () => undefined); } catch (e) { cancelledOk = (e as Error).name === 'CancelledError'; }
  check(cancelledOk, 'cancel stops the read');

  if (failed) { console.error(`${failed} check(s) failed`); process.exit(1); }
  console.log('All slim checks passed');
})();
