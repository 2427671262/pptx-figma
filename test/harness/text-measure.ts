/**
 * Deterministic text measurement / wrapping shared between the figma mock
 * (textAutoResize='HEIGHT' height simulation) and the SVG renderer, so the two
 * always agree on line breaks. This is an APPROXIMATION of Figma's real layout
 * engine — good enough to detect layout drift, not pixel-perfect.
 */

export const LINE_HEIGHT_FACTOR = 1.2;

/** Approximate advance width of a single character at a given font size. */
function charWidth(ch: string, fontSize: number): number {
  const code = ch.codePointAt(0) ?? 0;
  // CJK / full-width ranges render roughly square.
  const isWide =
    (code >= 0x1100 && code <= 0x115f) || // Hangul Jamo
    (code >= 0x2e80 && code <= 0xa4cf) || // CJK radicals .. Yi
    (code >= 0xac00 && code <= 0xd7a3) || // Hangul syllables
    (code >= 0xf900 && code <= 0xfaff) || // CJK compat ideographs
    (code >= 0xfe30 && code <= 0xfe4f) || // CJK compat forms
    (code >= 0xff00 && code <= 0xff60) || // Fullwidth forms
    (code >= 0xffe0 && code <= 0xffe6);
  if (isWide) return fontSize * 1.0;
  if (ch === ' ') return fontSize * 0.28;
  if (ch === 'i' || ch === 'l' || ch === '.' || ch === ',' || ch === "'") return fontSize * 0.28;
  if (ch === 'm' || ch === 'w' || ch === 'W' || ch === 'M') return fontSize * 0.82;
  return fontSize * 0.52; // average latin glyph
}

/** Width of a string segment with no wrapping. */
export function measureLine(text: string, fontSize: number): number {
  let w = 0;
  for (const ch of text) w += charWidth(ch, fontSize);
  return w;
}

/**
 * Wrap text into display lines for a fixed box width. Honors explicit "\n".
 * Wraps on spaces where possible, falls back to per-character for long /
 * space-less runs (e.g. CJK).
 */
export function wrapText(text: string, fontSize: number, boxWidth: number): string[] {
  const out: string[] = [];
  const maxW = Math.max(1, boxWidth);
  for (const para of text.split('\n')) {
    if (para.length === 0) {
      out.push('');
      continue;
    }
    let line = '';
    let lineW = 0;
    let wordStart = 0;
    const flush = () => {
      out.push(line);
      line = '';
      lineW = 0;
    };
    // Tokenize keeping spaces attached to preceding word.
    const tokens = para.match(/\S+\s*|\s+/g) ?? [para];
    for (const token of tokens) {
      const tokenW = measureLine(token, fontSize);
      if (lineW > 0 && lineW + tokenW > maxW) {
        flush();
      }
      if (tokenW > maxW) {
        // Token itself too wide — break per character.
        for (const ch of token) {
          const cw = charWidth(ch, fontSize);
          if (lineW > 0 && lineW + cw > maxW) flush();
          line += ch;
          lineW += cw;
        }
      } else {
        line += token;
        lineW += tokenW;
      }
    }
    flush();
    void wordStart;
  }
  return out;
}

/** Simulated height of an auto-height text box. */
export function measureHeight(text: string, fontSize: number, boxWidth: number): number {
  const lines = wrapText(text, fontSize, boxWidth);
  return Math.max(1, lines.length) * fontSize * LINE_HEIGHT_FACTOR;
}

// ---------------------------------------------------------------------------
// Mixed-style layout (per-character size / family / line height), shared by the
// figma mock (auto-size) and the SVG renderer so both agree on line breaks.
// ---------------------------------------------------------------------------

export interface CharStyle {
  size: number;
  family?: string;
  bold?: boolean;
  /** Figma lineHeight of this character's range. */
  lineHeight?: { unit: string; value?: number };
}

/** Figma's AUTO line height for a family, as a multiple of the font size (estimate). */
export function autoLineRatio(family: string | undefined): number {
  const f = (family || '').toLowerCase();
  if (f.startsWith('poppins')) return 1.5;
  if (f.startsWith('montserrat')) return 1.22;
  if (f.includes('yahei') || f.includes('pingfang') || f.includes('hei')) return 1.32;
  return LINE_HEIGHT_FACTOR;
}

function familyWidth(st: CharStyle): number {
  const f = (st.family || '').toLowerCase();
  let k = f.startsWith('poppins') ? 1.12 : f.startsWith('montserrat') ? 1.1 : 1;
  if (st.bold) k *= 1.05;
  return k;
}

function styledCharWidth(ch: string, st: CharStyle): number {
  return charWidth(ch, st.size) * familyWidth(st);
}

function lineAdvance(st: CharStyle): number {
  const lh = st.lineHeight;
  if (lh && lh.unit === 'PIXELS' && lh.value) return lh.value;
  if (lh && lh.unit === 'PERCENT' && lh.value) return (st.size * lh.value) / 100;
  return st.size * autoLineRatio(st.family);
}

export interface LaidLine {
  start: number; // char index (inclusive)
  end: number;   // char index (exclusive, excludes the '\n')
  width: number;
  height: number;   // line advance
  maxSize: number;  // largest font size on the line
  top: number;      // y offset of the line box from the text top
}

export interface TextLayout {
  lines: LaidLine[];
  width: number;
  height: number;
}

/**
 * Lay out mixed-style text. boxWidth = null means no wrapping (Figma
 * WIDTH_AND_HEIGHT). paragraphSpacing is added after every '\n' paragraph.
 */
export function layoutStyled(
  chars: string,
  styleAt: (i: number) => CharStyle,
  boxWidth: number | null,
  paragraphSpacing = 0,
): TextLayout {
  const lines: LaidLine[] = [];
  const arr = [...chars];
  const maxW = boxWidth === null ? Infinity : Math.max(1, boxWidth);
  let y = 0;
  let i = 0;
  const pushLine = (s: number, e: number, endsParagraph: boolean) => {
    let w = 0, h = 0, ms = 0;
    for (let k = s; k < e; k++) {
      const st = styleAt(k);
      w += styledCharWidth(arr[k], st);
      h = Math.max(h, lineAdvance(st));
      ms = Math.max(ms, st.size);
    }
    if (s === e) { const st = styleAt(Math.min(s, arr.length - 1)); h = lineAdvance(st); ms = st.size; }
    // Trailing spaces don't count toward the line's width.
    for (let k = e - 1; k >= s && arr[k] === ' '; k--) w -= styledCharWidth(' ', styleAt(k));
    lines.push({ start: s, end: e, width: Math.max(0, w), height: h, maxSize: ms, top: y });
    y += h + (endsParagraph ? paragraphSpacing : 0);
  };
  while (i <= arr.length) {
    // One paragraph: [i, pe)
    let pe = i;
    while (pe < arr.length && arr[pe] !== '\n') pe++;
    let ls = i, lw = 0, lastBreak = -1;
    for (let k = i; k < pe; k++) {
      const cw = styledCharWidth(arr[k], styleAt(k));
      if (arr[k] === ' ') { lastBreak = k + 1; lw += cw; continue; }
      if (lw + cw > maxW && k > ls) {
        const cut = lastBreak > ls ? lastBreak : k;
        pushLine(ls, cut, false);
        ls = cut; lw = 0; lastBreak = -1;
        for (let q = ls; q < k; q++) lw += styledCharWidth(arr[q], styleAt(q));
      }
      lw += cw;
    }
    pushLine(ls, pe, pe < arr.length);
    if (pe >= arr.length) break;
    i = pe + 1;
  }
  if (lines.length && paragraphSpacing) {
    // No spacing after the last paragraph.
    const last = lines[lines.length - 1];
    y = last.top + last.height;
  }
  return { lines, width: Math.max(0, ...lines.map((l) => l.width)), height: Math.max(1, y) };
}
