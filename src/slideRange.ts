/**
 * "1-5, 8" → [1, 2, 3, 4, 5, 8].
 *
 * Returns null for an empty field (= all slides) and undefined when the text
 * is not a valid range for a deck of `count` slides. Accepts what people type
 * with a Chinese or Japanese keyboard too: full-width digits, "，" "、" "；",
 * and the various dashes.
 */
export function parseSlideRange(text: string, count: number): number[] | null | undefined {
  const clean = text
    .replace(/[０-９]/g, (d) => String.fromCharCode(d.charCodeAt(0) - 0xfee0))
    .replace(/[\u2010-\u2015\u2212\uff0d\ufe63~～]|至|到/g, '-')
    .replace(/\s*-\s*/g, '-')
    .replace(/[,，、；;\s]+/g, ',')
    .replace(/^,+|,+$/g, '');
  if (!clean) return null;
  const picked = new Set<number>();
  for (const token of clean.split(',')) {
    const m = /^(\d+)(?:-(\d+))?$/.exec(token);
    if (!m) return undefined;
    const a = +m[1], b = m[2] ? +m[2] : a;
    if (a < 1 || b < a || b > count) return undefined;
    for (let n = a; n <= b; n++) picked.add(n);
  }
  return [...picked].sort((x, y) => x - y);
}
