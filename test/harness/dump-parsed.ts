// Debug helper: prints a compact outline of the parsed element tree of one slide.
// Usage: tsx test/harness/dump-parsed.ts <pptx> <slideNumber> [filter]
import './figma-mock';
import * as fs from 'fs';
import { parsePPTX } from '../../src/parser/pptxParser';
(async () => {
  const [file, slideArg, filter] = process.argv.slice(2);
  const buf = fs.readFileSync(file);
  const res: any = await parsePPTX(buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) as ArrayBuffer);
  const slide = res.slides[Number(slideArg) - 1];
  const out: string[] = [];
  const walk = (els: any[], d: number) => {
    for (const e of els || []) {
      const text = e.paragraphs ? e.paragraphs.map((p: any) => (p.runs || []).map((r: any) => r.text).join('')).join(' | ').slice(0, 70) : '';
      const r0 = e.paragraphs?.[0]?.runs?.[0];
      const line = `${'  '.repeat(d)}${e.type} "${e.name || ''}" @${Math.round(e.x)},${Math.round(e.y)} ${Math.round(e.width)}x${Math.round(e.height)}` +
        (e.shapeType ? ` shape=${e.shapeType}` : '') + (e.fill ? ` fill=${e.fill.type}:${e.fill.color || ''}${e.fill.opacity != null ? '@' + e.fill.opacity : ''}` : '') +
        (text ? ` text="${text}" algn=${e.paragraphs[0].alignment} size=${r0?.fontSize} font=${r0?.fontFamily} color=${r0?.color}${r0?.bold ? ' B' : ''}${r0?.italic ? ' I' : ''}` : '');
      if (!filter || line.includes(filter)) out.push(line);
      if (e.children) walk(e.children, d + 1);
    }
  };
  console.log('layout/master elements:', (slide.layoutElements || slide.backgroundElements || []).length, Object.keys(slide));
  walk(slide.elements, 0);
  console.log(out.join('\n'));
})();
