/**
 * Maps a PowerPoint font request (typeface + b/i flags) to a Figma font that is
 * actually available.
 *
 * PowerPoint decks, especially ones made on a Mac or with Keynote, often name a
 * weight as part of the typeface: "Poppins Medium", "Poppins SemiBold",
 * "Poppins ExtraBold". Figma has a single "Poppins" family with "Medium",
 * "SemiBold", ... styles, so loading the typeface as written fails and the text
 * falls back to Inter. This resolver:
 *   1. uses the family as written when Figma has it;
 *   2. otherwise strips trailing weight/italic words from the name and uses the
 *      base family, with the weight the name implied;
 *   3. picks the closest available style (weight distance, italic match);
 *   4. falls back to Inter only when nothing matches.
 */

const WEIGHT_WORDS: Array<[string, number]> = [
  ['hairline', 100], ['thin', 100],
  ['extralight', 200], ['ultralight', 200],
  ['light', 300],
  ['regular', 400], ['normal', 400], ['book', 400], ['roman', 400],
  ['medium', 500],
  ['semibold', 600], ['demibold', 600], ['demi', 600],
  ['bold', 700],
  ['extrabold', 800], ['ultrabold', 800],
  ['black', 900], ['heavy', 900],
];
const WEIGHT_BY_WORD = new Map(WEIGHT_WORDS);

/**
 * Width words. Figma files "Arial Narrow" under family "Arial" as style
 * "Narrow", and Noto Sans has "Condensed", "SemiCondensed" ... styles. They
 * have the same weight as "Regular", so width has to be matched on its own or
 * plain text comes out in the narrow face.
 */
const WIDTH_RE = /(ultra|extra|semi)?(condensed|compressed|narrow|expanded|extended|cond|wide)/;

/** Width word of a style or typeface name, normalised ("" = normal width). */
function widthOf(norm: string): string {
  const m = WIDTH_RE.exec(norm);
  if (!m) return '';
  const kind = m[2] === 'cond' || m[2] === 'compressed' ? 'condensed' : m[2] === 'extended' || m[2] === 'wide' ? 'expanded' : m[2];
  return (m[1] === 'ultra' ? 'extra' : m[1] || '') + kind;
}

/** Everything a style name says: weight, slant, width, and whether other words are left ("Display", "Rounded"). */
function styleTraits(style: string): { weight: number; italic: boolean; width: string; other: boolean } {
  let norm = style.toLowerCase().replace(/[\s_-]+/g, '');
  const italic = /italic|oblique/.test(norm);
  norm = norm.replace(/italic|oblique/g, '');
  const width = widthOf(norm);
  norm = norm.replace(WIDTH_RE, '');
  let weight = 400;
  for (const [word, w] of [...WEIGHT_WORDS].sort((a, b) => b[0].length - a[0].length)) {
    if (norm.includes(word)) { weight = w; norm = norm.replace(word, ''); break; }
  }
  return { weight, italic, width, other: norm.length > 0 };
}

export interface ResolvedFont {
  family: string;
  style: string;
}

export interface FontWish {
  family: string;
  /** CSS-like weight 100–900. */
  weight: number;
  italic: boolean;
}

/** Weight and italic flag implied by a Figma style name such as "Semi Bold Italic". */
export function parseStyleName(style: string): { weight: number; italic: boolean } {
  const t = styleTraits(style);
  return { weight: t.weight, italic: t.italic };
}

/**
 * Split "Poppins ExtraBold Italic" into base family "Poppins", weight 800,
 * italic. Names without weight words come back unchanged with weight undefined.
 */
export function splitTypeface(typeface: string): { base: string; weight?: number; italic: boolean; width?: string } {
  const words = typeface.trim().split(/\s+/);
  let weight: number | undefined;
  let italic = false;
  let width: string | undefined;
  while (words.length > 1) {
    const last = words[words.length - 1].toLowerCase().replace(/[-_]/g, '');
    if (last === 'italic' || last === 'oblique') { italic = true; words.pop(); continue; }
    // "Arial Narrow", "Noto Sans Condensed": the width is a style of the base family in Figma.
    if (width === undefined && WIDTH_RE.exec(last)?.[0] === last) { width = widthOf(last); words.pop(); continue; }
    const w = WEIGHT_BY_WORD.get(last);
    if (w !== undefined) { weight ??= w; words.pop(); continue; }
    // "Semi Bold" / "Extra Light" written as two words
    const two = words.length > 2 ? (words[words.length - 2] + words[words.length - 1]).toLowerCase() : '';
    const w2 = two ? WEIGHT_BY_WORD.get(two) : undefined;
    if (w2 !== undefined) { weight ??= w2; words.splice(-2, 2); continue; }
    break;
  }
  return { base: words.join(' '), weight, italic, width };
}

/** The family/weight/italic a PowerPoint run asks for. */
export function fontWish(typeface: string | undefined, bold: boolean, italic: boolean): FontWish {
  const family = typeface?.trim() || 'Inter';
  return { family, weight: bold ? 700 : 400, italic };
}

/** Choose the style in `styles` closest to the requested weight/italic. */
export function pickClosestStyle(styles: string[], weight: number, italic: boolean, width = ''): string | undefined {
  let best: string | undefined;
  let bestScore = Infinity;
  for (const s of styles) {
    const p = styleTraits(s);
    // Italic mismatch costs more than any weight step; the wrong width
    // ("Narrow" for plain Arial) more than both, since it reflows every line.
    let score = Math.abs(p.weight - weight) + (p.italic === italic ? 0 : 1000);
    if (p.width !== width) score += 2000;
    // "Display", "Rounded", "Caption": a different design, used only when nothing plainer exists.
    if (p.other) score += 300;
    // Prefer the heavier side when equidistant for bold requests, lighter otherwise.
    if (p.weight > weight && weight < 600) score += 1;
    if (p.weight < weight && weight >= 600) score += 1;
    if (score < bestScore) { bestScore = score; best = s; }
  }
  return best;
}

/** Figma style name for a weight/italic pair when no font list is available. */
export function styleNameFor(weight: number, italic: boolean): string {
  const names: Record<number, string> = {
    100: 'Thin', 200: 'ExtraLight', 300: 'Light', 400: 'Regular', 500: 'Medium',
    600: 'SemiBold', 700: 'Bold', 800: 'ExtraBold', 900: 'Black',
  };
  const base = names[Math.round(weight / 100) * 100] || 'Regular';
  if (!italic) return base;
  return base === 'Regular' ? 'Italic' : `${base} Italic`;
}

/**
 * Resolve against an index of available fonts (family → styles). Pure; used by
 * the async resolver below and by tests.
 */
/**
 * Office in Chinese, Japanese or Korean writes a font's localized name into the
 * file ("微软雅黑"); Figma lists every font by its English name ("Microsoft
 * YaHei"). Localized name (lower case) → the English names to try, in order.
 */
const LOCALIZED_FAMILIES: Array<[string, string[]]> = ([
  ['等线', ['DengXian']],
  ['微软雅黑 ui', ['Microsoft YaHei UI', 'Microsoft YaHei']],
  ['微软雅黑', ['Microsoft YaHei', 'Microsoft YaHei UI']],
  ['新宋体', ['NSimSun', 'SimSun']],
  ['宋体', ['SimSun', 'NSimSun']],
  ['黑体', ['SimHei']],
  ['楷体_gb2312', ['KaiTi_GB2312', 'KaiTi']],
  ['楷体', ['KaiTi']],
  ['仿宋_gb2312', ['FangSong_GB2312', 'FangSong']],
  ['仿宋', ['FangSong']],
  ['隶书', ['LiSu']],
  ['幼圆', ['YouYuan']],
  ['华文细黑', ['STXihei']],
  ['华文黑体', ['STHeiti']],
  ['华文楷体', ['STKaiti']],
  ['华文宋体', ['STSong']],
  ['华文仿宋', ['STFangsong']],
  ['华文中宋', ['STZhongsong']],
  ['华文彩云', ['STCaiyun']],
  ['华文琥珀', ['STHupo']],
  ['华文隶书', ['STLiti']],
  ['华文行楷', ['STXingkai']],
  ['华文新魏', ['STXinwei']],
  ['方正舒体', ['FZShuTi']],
  ['方正姚体', ['FZYaoTi']],
  ['思源黑体 cn', ['Source Han Sans CN', 'Source Han Sans SC', 'Noto Sans SC', 'Noto Sans CJK SC']],
  ['思源黑体', ['Source Han Sans SC', 'Source Han Sans CN', 'Noto Sans SC', 'Noto Sans CJK SC']],
  ['思源宋体 cn', ['Source Han Serif CN', 'Source Han Serif SC', 'Noto Serif SC', 'Noto Serif CJK SC']],
  ['思源宋体', ['Source Han Serif SC', 'Source Han Serif CN', 'Noto Serif SC', 'Noto Serif CJK SC']],
  ['苹方-简', ['PingFang SC']],
  ['苹方', ['PingFang SC']],
  ['阿里巴巴普惠体 3.0', ['Alibaba PuHuiTi 3.0', 'Alibaba PuHuiTi']],
  ['阿里巴巴普惠体 2.0', ['Alibaba PuHuiTi 2.0', 'Alibaba PuHuiTi']],
  ['阿里巴巴普惠体', ['Alibaba PuHuiTi', 'Alibaba PuHuiTi 2.0', 'Alibaba PuHuiTi 3.0']],
  ['微軟正黑體', ['Microsoft JhengHei']],
  ['新細明體', ['PMingLiU']],
  ['細明體', ['MingLiU']],
  ['標楷體', ['DFKai-SB']],
  ['ｍｓ ｐゴシック', ['MS PGothic']],
  ['ｍｓ ゴシック', ['MS Gothic']],
  ['ｍｓ ｐ明朝', ['MS PMincho']],
  ['ｍｓ 明朝', ['MS Mincho']],
  ['メイリオ', ['Meiryo']],
  ['游ゴシック', ['Yu Gothic']],
  ['游明朝', ['Yu Mincho']],
  ['맑은 고딕', ['Malgun Gothic']],
  ['굴림', ['Gulim']],
  ['돋움', ['Dotum']],
  ['바탕', ['Batang']],
  ['궁서', ['Gungsuh']],
] as Array<[string, string[]]>).sort((a, b) => b[0].length - a[0].length);

/** English names for a localized typeface, keeping what follows the name ("等线 Light" → "DengXian Light"). */
export function englishFamilyNames(typeface: string): string[] {
  const lower = typeface.trim().toLowerCase();
  for (const [local, names] of LOCALIZED_FAMILIES) {
    if (lower === local) return names;
    if (lower.startsWith(local + ' ')) return names.map((n) => n + typeface.trim().slice(local.length));
  }
  return [];
}

export function resolveWithIndex(
  typeface: string | undefined,
  bold: boolean,
  italic: boolean,
  index: Map<string, string[]>,
): ResolvedFont | undefined {
  const found = resolveByName(typeface, bold, italic, index);
  if (found || !typeface) return found;
  for (const name of englishFamilyNames(typeface)) {
    const viaEnglish = resolveByName(name, bold, italic, index);
    if (viaEnglish) return viaEnglish;
  }
  return undefined;
}

function resolveByName(
  typeface: string | undefined,
  bold: boolean,
  italic: boolean,
  index: Map<string, string[]>,
): ResolvedFont | undefined {
  const wish = fontWish(typeface, bold, italic);
  const byLower = new Map<string, string>();
  for (const fam of index.keys()) byLower.set(fam.toLowerCase(), fam);

  const exact = byLower.get(wish.family.toLowerCase());
  if (exact) {
    const style = pickClosestStyle(index.get(exact)!, wish.weight, wish.italic);
    if (style) return { family: exact, style };
  }

  const split = splitTypeface(wish.family);
  const base = byLower.get(split.base.toLowerCase());
  if (base && split.base !== wish.family) {
    const nameWeight = split.weight ?? 400;
    // b=1 on "Poppins Medium" makes PowerPoint embolden it: aim for Bold. A
    // light face ("Poppins Light") emboldened by PowerPoint stays far narrower
    // than the Bold face, so go only two steps up (Light → Medium).
    const weight = !bold ? nameWeight
      : split.weight !== undefined && split.weight < 400 ? split.weight + 200
      : Math.max(700, nameWeight);
    const style = pickClosestStyle(index.get(base)!, weight, italic || split.italic, split.width || '');
    if (style) return { family: base, style };
  }
  return undefined;
}

let indexPromise: Promise<Map<string, string[]>> | null = null;

async function availableFontIndex(): Promise<Map<string, string[]>> {
  if (!indexPromise) {
    indexPromise = (async () => {
      const index = new Map<string, string[]>();
      try {
        const fonts = await figma.listAvailableFontsAsync();
        for (const f of fonts) {
          const list = index.get(f.fontName.family);
          if (list) list.push(f.fontName.style);
          else index.set(f.fontName.family, [f.fontName.style]);
        }
      } catch {
        /* no font list: fall back to guessing below */
      }
      return index;
    })();
  }
  return indexPromise;
}

/** Forget the cached font list (new import session, or tests). */
export function resetFontIndex(): void {
  indexPromise = null;
}

const loaded = new Map<string, Promise<ResolvedFont>>();

/**
 * Resolve and load the Figma font for a run. Always resolves to a loaded font
 * (Inter as the last resort).
 */
export function resolveAndLoadFont(typeface: string | undefined, bold: boolean, italic: boolean): Promise<ResolvedFont> {
  const key = `${typeface ?? ''}|${bold ? 1 : 0}|${italic ? 1 : 0}`;
  let p = loaded.get(key);
  if (!p) {
    p = (async () => {
      const index = await availableFontIndex();
      const candidates: ResolvedFont[] = [];
      const resolved = index.size ? resolveWithIndex(typeface, bold, italic, index) : undefined;
      if (resolved) candidates.push(resolved);
      if (!index.size && typeface) {
        // No font list (e.g. API unavailable): guess the usual names.
        const split = splitTypeface(typeface);
        const nameWeight = split.weight ?? 400;
        const weight = bold ? Math.max(700, nameWeight) : nameWeight;
        candidates.push({ family: split.base, style: styleNameFor(weight, italic || split.italic) });
        if (split.base !== typeface) {
          candidates.push({ family: typeface, style: styleNameFor(bold ? 700 : 400, italic) });
        }
      }
      candidates.push({ family: 'Inter', style: styleNameFor(bold ? 700 : 400, italic).replace('SemiBold', 'Semi Bold').replace('ExtraBold', 'Extra Bold') });
      candidates.push({ family: 'Inter', style: 'Regular' });
      for (const c of candidates) {
        try {
          await figma.loadFontAsync(c);
          noteSubstitution(typeface, bold, italic, c, index);
          return c;
        } catch {
          /* try next */
        }
      }
      noteSubstitution(typeface, bold, italic, { family: 'Inter', style: 'Regular' }, index);
      return { family: 'Inter', style: 'Regular' };
    })();
    loaded.set(key, p);
  }
  return p;
}

/** Forget loaded-font results (tests). */
export function resetLoadedFonts(): void {
  loaded.clear();
  resetFontIndex();
  substitutions.clear();
}

// ---------------------------------------------------------------------------
// Substitutions: fonts the deck asks for that this machine does not have.
// ---------------------------------------------------------------------------

export interface FontSubstitution { requested: string; used: string; italicLost: boolean }
const substitutions = new Map<string, FontSubstitution>();

/** What a run asks for, as family + weight + italic (the same reading as resolveWithIndex). */
export function requestedFont(typeface: string | undefined, bold: boolean, italic: boolean, index: Map<string, string[]>): { family: string; weight: number; italic: boolean } {
  let family = typeface?.trim() || 'Inter';
  const has = (f: string) => [...index.keys()].some((k) => k.toLowerCase() === f.toLowerCase());
  // A localized name ("等线") whose font is installed under its English name is not a substitution.
  if (!has(family) && !has(splitTypeface(family).base)) {
    const english = englishFamilyNames(family).find((n) => has(n) || has(splitTypeface(n).base));
    if (english) family = english;
  }
  if (has(family) || !index.size) {
    const split = splitTypeface(family);
    if (!index.size && split.base !== family) return { family: split.base, weight: bold ? Math.max(700, split.weight ?? 400) : split.weight ?? 400, italic: italic || split.italic };
    return { family, weight: bold ? 700 : 400, italic };
  }
  const split = splitTypeface(family);
  const nameWeight = split.weight ?? 400;
  const weight = !bold ? nameWeight : split.weight !== undefined && split.weight < 400 ? split.weight + 200 : Math.max(700, nameWeight);
  return { family: split.base, weight, italic: italic || split.italic };
}

function noteSubstitution(typeface: string | undefined, bold: boolean, italic: boolean, used: ResolvedFont, index: Map<string, string[]>): void {
  if (!typeface) return;
  const want = requestedFont(typeface, bold, italic, index);
  const got = parseStyleName(used.style);
  const familyLost = used.family.toLowerCase() !== want.family.toLowerCase();
  const italicLost = want.italic && !got.italic;
  if (!familyLost && !italicLost && Math.abs(got.weight - want.weight) < 200) return;
  const requested = `${want.family} ${styleNameFor(want.weight, want.italic)}`;
  substitutions.set(requested, { requested, used: `${used.family} ${used.style}`, italicLost });
}

/** Fonts substituted during this import (cleared by resetLoadedFonts). */
export function fontSubstitutions(): FontSubstitution[] {
  return [...substitutions.values()];
}

/** True when the resolved font for this request is upright although italic was asked for. */
export function isItalicLost(font: ResolvedFont, italicRequested: boolean): boolean {
  return italicRequested && !parseStyleName(font.style).italic;
}
