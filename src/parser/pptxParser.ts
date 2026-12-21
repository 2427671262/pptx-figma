import { parseTableStyles } from './tableStyle';
import JSZip from 'jszip';
import {
  PPTXSlide,
  PPTXTheme,
  SlideLayoutInfo,
  SlideMasterInfo,
  ConversionContext,
  emuToPixels,
} from '../types/pptx';
import { parseSlide } from './slideParser';
import { parseSlideLayout, parseSlideMaster, parseListStyleLevels } from './layoutParser';
import {
  parseXML,
  ParsedElement,
  getElementByLocalName,
  getChildByLocalName,
  getChildrenByLocalName,
  getAttribute,
  getAttributeAsNumber,
  parseColor,
} from './xmlUtils';

export interface PPTXParseResult {
  slides: PPTXSlide[];
  slideWidth: number;
  slideHeight: number;
  theme?: PPTXTheme;
}

/**
 * A package already taken apart (path → XML text or raw bytes). The plugin
 * receives decks this way from its UI, so nothing is unzipped or copied again
 * in the sandbox. Slides that are absent are simply skipped (partial import).
 */
export type PackageFiles = Map<string, string | Uint8Array>;

/** The few JSZip calls the parser makes, served from a PackageFiles map. */
function packageAsZip(files: PackageFiles): JSZip {
  const file = (path: string) => {
    const value = files.get(path);
    if (value === undefined) return null;
    return {
      dir: false,
      async: async (type: 'string' | 'uint8array') => {
        if (type === 'string') return typeof value === 'string' ? value : utf8Decode(value);
        return typeof value === 'string' ? utf8Encode(value) : value;
      },
    };
  };
  const listing: Record<string, { dir: boolean }> = {};
  for (const path of files.keys()) listing[path] = { dir: false };
  return { file, files: listing, folder: () => ({}) } as unknown as JSZip;
}

function utf8Decode(bytes: Uint8Array): string {
  let out = '';
  for (let i = 0; i < bytes.length;) {
    const b = bytes[i++];
    let cp = b;
    if (b >= 0xf0) cp = ((b & 7) << 18) | ((bytes[i++] & 63) << 12) | ((bytes[i++] & 63) << 6) | (bytes[i++] & 63);
    else if (b >= 0xe0) cp = ((b & 15) << 12) | ((bytes[i++] & 63) << 6) | (bytes[i++] & 63);
    else if (b >= 0xc0) cp = ((b & 31) << 6) | (bytes[i++] & 63);
    out += String.fromCodePoint(cp);
  }
  return out;
}

function utf8Encode(text: string): Uint8Array {
  const out: number[] = [];
  for (const ch of text) {
    const cp = ch.codePointAt(0)!;
    if (cp < 0x80) out.push(cp);
    else if (cp < 0x800) out.push(0xc0 | (cp >> 6), 0x80 | (cp & 63));
    else if (cp < 0x10000) out.push(0xe0 | (cp >> 12), 0x80 | ((cp >> 6) & 63), 0x80 | (cp & 63));
    else out.push(0xf0 | (cp >> 18), 0x80 | ((cp >> 12) & 63), 0x80 | ((cp >> 6) & 63), 0x80 | (cp & 63));
  }
  return new Uint8Array(out);
}

export interface ParseOptions {
  /**
   * Called once per media file before anything uses it; may return replacement
   * bytes (the plugin downscales images Figma would refuse, see imageSize.ts).
   */
  prepareMedia?: (path: string, data: Uint8Array) => Promise<Uint8Array>;
}

/**
 * Parse a .pptx file
 */
export async function parsePPTX(fileData: ArrayBuffer | PackageFiles, options: ParseOptions = {}): Promise<PPTXParseResult> {
  const zip = fileData instanceof Map ? packageAsZip(fileData) : await JSZip.loadAsync(fileData);

  // Parse presentation.xml to get slide size and slide list
  const presentationXml = await zip.file('ppt/presentation.xml')?.async('string');
  if (!presentationXml) {
    throw new Error('Invalid PPTX file: presentation.xml not found');
  }

  const { slideWidth, slideHeight, slideRIds } = parsePresentationXml(presentationXml);

  // Parse presentation relationships
  const presRelsXml = await zip.file('ppt/_rels/presentation.xml.rels')?.async('string');
  if (!presRelsXml) {
    throw new Error('Invalid PPTX file: presentation relationships not found');
  }

  const presRelationships = parseRelationships(presRelsXml);

  // Parse theme
  const theme = await parseTheme(zip, presRelationships);

  // Text that names no size, font or colour anywhere in its own chain falls back
  // to presentation.xml's defaultTextStyle (e.g. 18 pt for a plain text box).
  const defaultTextStyleEl = getElementByLocalName(parseXML(presentationXml), 'defaultTextStyle');
  const presentationTextStyle = defaultTextStyleEl ? parseListStyleLevels(defaultTextStyleEl, theme) : undefined;

  // Load all media files (shared across slides, layouts, masters)
  const mediaFiles = await loadMediaFiles(zip, options.prepareMedia);

  const tableStyles = parseTableStyles(await zip.file('ppt/tableStyles.xml')?.async('string'));

  const diagrams = await loadDiagramFiles(zip);

  // Load all chart part XMLs (shared lookup by normalized path)
  const chartFiles = await loadChartFiles(zip);

  // Parse all slide masters
  const masterCache = new Map<string, SlideMasterInfo>();
  for (const [, target] of presRelationships) {
    if (target.includes('slideMaster')) {
      const masterPath = normalizePptPath(target);
      await loadAndCacheMaster(zip, masterPath, theme, masterCache, mediaFiles);
    }
  }

  // Parse all slide layouts and map them to their masters
  const layoutCache = new Map<string, SlideLayoutInfo>();
  const layoutToMasterMap = new Map<string, string>();
  await loadAllLayouts(zip, mediaFiles, theme, layoutCache, layoutToMasterMap);

  // Parse each slide
  const slides: PPTXSlide[] = [];

  for (let i = 0; i < slideRIds.length; i++) {
    const rId = slideRIds[i];
    const slidePath = presRelationships.get(rId);
    if (!slidePath) continue;

    const normalizedPath = normalizePptPath(slidePath);
    const slideXml = await zip.file(normalizedPath)?.async('string');
    if (!slideXml) continue;

    // Load slide relationships
    const slideRelsPath = normalizedPath.replace(
      /slides\/slide(\d+)\.xml/,
      'slides/_rels/slide$1.xml.rels'
    );
    const slideRelsXml = await zip.file(slideRelsPath)?.async('string');
    const slideRelationships = slideRelsXml
      ? parseRelationships(slideRelsXml)
      : new Map<string, string>();

    // Resolve layout and master for this slide
    const { layout, master } = resolveSlideInheritance(
      slideRelationships, layoutCache, layoutToMasterMap, masterCache
    );

    // Create conversion context with inheritance chain
    const context: ConversionContext = {
      slideWidth,
      slideHeight,
      theme,
      mediaFiles,
      relationships: slideRelationships,
      chartFiles,
      diagrams,
      tableStyles,
      layout,
      master,
      presentationTextStyle,
    };

    const slide = parseSlide(slideXml, i + 1, context);
    slides.push(slide);
  }

  return {
    slides,
    slideWidth,
    slideHeight,
    theme,
  };
}

/**
 * Load all chart part XMLs (chartN.xml and chartExN.xml) into a map keyed by
 * their normalized ppt-relative path, so the synchronous slide parser can
 * resolve a chart reference (r:id → relationship path) without async zip reads.
 */
async function loadChartFiles(zip: JSZip): Promise<Map<string, string>> {
  const chartFiles = new Map<string, string>();
  const chartPaths = Object.keys(zip.files).filter(
    (p) => /ppt\/charts\/chart(Ex)?\d+\.xml$/.test(p)
  );
  for (const p of chartPaths) {
    const xml = await zip.file(p)?.async('string');
    // Key by the slide-relative path so it matches a chart relationship target
    // directly (e.g. "../charts/chart1.xml"), mirroring loadMediaFiles.
    if (xml) chartFiles.set(`../charts/${p.split('/').pop()}`, xml);
  }
  return chartFiles;
}

/**
 * SmartArt: PowerPoint saves the drawn result of every diagram next to its
 * data (ppt/diagrams/drawingN.xml). Loaded up front, keyed like chart parts,
 * so the synchronous slide parser can use it.
 */
async function loadDiagramFiles(zip: JSZip): Promise<Map<string, { xml: string; rels?: Map<string, string> }>> {
  const out = new Map<string, { xml: string; rels?: Map<string, string> }>();
  for (const p of Object.keys(zip.files)) {
    const m = /^ppt\/diagrams\/((?:drawing|data)\d+\.xml)$/.exec(p);
    if (!m) continue;
    const xml = await zip.file(p)?.async('string');
    if (!xml) continue;
    const relsXml = await zip.file(`ppt/diagrams/_rels/${m[1]}.rels`)?.async('string');
    out.set(`../diagrams/${m[1]}`, { xml, rels: relsXml ? parseRelationships(relsXml) : undefined });
  }
  return out;
}

/**
 * Normalize a relative path to an absolute ppt/ path.
 */
function normalizePptPath(target: string): string {
  if (target.startsWith('../')) return target.substring(3);
  if (target.startsWith('/')) return target.substring(1);
  return `ppt/${target}`;
}

/**
 * Load and cache a slide master.
 */
async function loadAndCacheMaster(
  zip: JSZip,
  masterPath: string,
  theme: PPTXTheme | undefined,
  cache: Map<string, SlideMasterInfo>,
  mediaFiles: Map<string, Uint8Array>,
): Promise<void> {
  if (cache.has(masterPath)) return;

  const masterXml = await zip.file(masterPath)?.async('string');
  if (!masterXml) return;

  const masterRelsPath = masterPath.replace(/slideMasters\/(slideMaster\d+\.xml)$/, 'slideMasters/_rels/$1.rels');
  const masterRelsXml = await zip.file(masterRelsPath)?.async('string');
  const masterRels = masterRelsXml ? parseRelationships(masterRelsXml) : new Map<string, string>();

  const masterInfo = parseSlideMaster(masterXml, theme, masterRels, mediaFiles);
  cache.set(masterPath, masterInfo);
}

/**
 * Load all slide layouts from the ZIP, parse them, and map each to its parent master.
 */
async function loadAllLayouts(
  zip: JSZip,
  mediaFiles: Map<string, Uint8Array>,
  theme: PPTXTheme | undefined,
  layoutCache: Map<string, SlideLayoutInfo>,
  layoutToMasterMap: Map<string, string>,
): Promise<void> {
  // Find all slideLayout files in the ZIP
  const layoutFiles = Object.keys(zip.files).filter(
    (p) => p.match(/ppt\/slideLayouts\/slideLayout\d+\.xml$/)
  );

  for (const layoutPath of layoutFiles) {
    const layoutXml = await zip.file(layoutPath)?.async('string');
    if (!layoutXml) continue;

    // Load layout relationships
    const layoutRelsPath = layoutPath.replace(
      /slideLayouts\/slideLayout(\d+)\.xml/,
      'slideLayouts/_rels/slideLayout$1.xml.rels'
    );
    const layoutRelsXml = await zip.file(layoutRelsPath)?.async('string');
    const layoutRels = layoutRelsXml
      ? parseRelationships(layoutRelsXml)
      : new Map<string, string>();

    // Find which master this layout belongs to
    for (const [, relTarget] of layoutRels) {
      if (relTarget.includes('slideMaster')) {
        const masterPath = resolveRelativePath(layoutPath, relTarget);
        layoutToMasterMap.set(layoutPath, masterPath);
        break;
      }
    }

    const layoutInfo = parseSlideLayout(layoutXml, layoutRels, mediaFiles, theme);
    layoutCache.set(layoutPath, layoutInfo);
  }
}

/**
 * Resolve a relative path (e.g., "../slideMasters/slideMaster1.xml")
 * against a base path (e.g., "ppt/slideLayouts/slideLayout1.xml").
 */
function resolveRelativePath(basePath: string, relativePath: string): string {
  if (!relativePath.startsWith('..')) {
    return relativePath;
  }
  const baseParts = basePath.split('/');
  baseParts.pop(); // remove filename
  const relParts = relativePath.split('/');

  for (const part of relParts) {
    if (part === '..') {
      baseParts.pop();
    } else {
      baseParts.push(part);
    }
  }
  return baseParts.join('/');
}

/**
 * Resolve the layout and master for a given slide based on its relationships.
 */
function resolveSlideInheritance(
  slideRels: Map<string, string>,
  layoutCache: Map<string, SlideLayoutInfo>,
  layoutToMasterMap: Map<string, string>,
  masterCache: Map<string, SlideMasterInfo>,
): { layout?: SlideLayoutInfo; master?: SlideMasterInfo } {
  // Find layout path from slide relationships
  let layoutPath: string | undefined;
  for (const [, target] of slideRels) {
    if (target.includes('slideLayout')) {
      // Slide rels use paths relative to slides/, e.g. "../slideLayouts/slideLayout1.xml"
      layoutPath = `ppt/slideLayouts/${target.split('/').pop()}`;
      break;
    }
  }

  const layout = layoutPath ? layoutCache.get(layoutPath) : undefined;

  // Resolve master from layout
  let master: SlideMasterInfo | undefined;
  if (layoutPath) {
    const masterPath = layoutToMasterMap.get(layoutPath);
    if (masterPath) {
      master = masterCache.get(masterPath);
    }
  }

  return { layout, master };
}

/**
 * Parse presentation.xml to get slide size and slide list
 */
function parsePresentationXml(xml: string): {
  slideWidth: number;
  slideHeight: number;
  slideRIds: string[];
} {
  const doc = parseXML(xml);

  // Get slide size
  const sldSz = getElementByLocalName(doc, 'sldSz');
  let slideWidth = 960; // Default 10 inches at 96 DPI
  let slideHeight = 540; // Default 7.5 inches at 96 DPI

  if (sldSz) {
    const cx = getAttributeAsNumber(sldSz, 'cx', 9144000);
    const cy = getAttributeAsNumber(sldSz, 'cy', 6858000);
    slideWidth = emuToPixels(cx);
    slideHeight = emuToPixels(cy);
  }

  // Get slide list
  const slideRIds: string[] = [];
  const sldIdLst = getElementByLocalName(doc, 'sldIdLst');
  if (sldIdLst) {
    const sldIds = getChildrenByLocalName(sldIdLst, 'sldId');
    for (const sldId of sldIds) {
      const rId = getAttribute(sldId, 'id', 'r');
      if (rId) {
        slideRIds.push(rId);
      }
    }
  }

  return { slideWidth, slideHeight, slideRIds };
}

/**
 * Parse relationship file
 */
function parseRelationships(xml: string): Map<string, string> {
  const relationships = new Map<string, string>();
  const doc = parseXML(xml);

  // Get all Relationship elements
  const relElements = getChildrenByLocalName(doc, 'Relationship');
  
  // Also check inside Relationships container
  const relationshipsContainer = getChildByLocalName(doc, 'Relationships');
  if (relationshipsContainer) {
    const innerRels = getChildrenByLocalName(relationshipsContainer, 'Relationship');
    relElements.push(...innerRels);
  }
  
  for (const rel of relElements) {
    const id = getAttribute(rel, 'Id');
    const target = getAttribute(rel, 'Target');
    if (id && target) {
      relationships.set(id, target);
    }
  }

  return relationships;
}

/**
 * Parse theme file
 */
async function parseTheme(
  zip: JSZip,
  presRelationships: Map<string, string>
): Promise<PPTXTheme | undefined> {
  // Find theme file
  let themePath: string | undefined;
  for (const [, target] of presRelationships) {
    if (target.includes('theme')) {
      themePath = target.startsWith('../')
        ? target.substring(3)
        : target.startsWith('/')
        ? target.substring(1)
        : `ppt/${target}`;
      break;
    }
  }

  if (!themePath) return undefined;

  const themeXml = await zip.file(themePath)?.async('string');
  if (!themeXml) return undefined;

  const doc = parseXML(themeXml);

  // Parse color scheme
  const colors = new Map<string, string>();
  const clrScheme = getElementByLocalName(doc, 'clrScheme');

  if (clrScheme) {
    const colorNames = [
      'dk1', 'lt1', 'dk2', 'lt2',
      'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6',
      'hlink', 'folHlink',
    ];

    for (const name of colorNames) {
      const colorEl = getChildByLocalName(clrScheme, name);
      if (colorEl) {
        const color = parseColor(colorEl);
        if (color) {
          colors.set(name, color);
        }
      }
    }
  }

  // Parse font scheme (latin + East-Asian typefaces)
  const fontScheme = getElementByLocalName(doc, 'fontScheme');
  let majorFont: string | undefined;
  let minorFont: string | undefined;
  let majorFontEA: string | undefined;
  let minorFontEA: string | undefined;

  if (fontScheme) {
    const majorFontEl = getElementByLocalName(fontScheme, 'majorFont');
    const minorFontEl = getElementByLocalName(fontScheme, 'minorFont');

    if (majorFontEl) {
      const latin = getChildByLocalName(majorFontEl, 'latin');
      if (latin) majorFont = getAttribute(latin, 'typeface') || undefined;
      const ea = getChildByLocalName(majorFontEl, 'ea');
      if (ea) majorFontEA = getAttribute(ea, 'typeface') || undefined;
    }

    if (minorFontEl) {
      const latin = getChildByLocalName(minorFontEl, 'latin');
      if (latin) minorFont = getAttribute(latin, 'typeface') || undefined;
      const ea = getChildByLocalName(minorFontEl, 'ea');
      if (ea) minorFontEA = getAttribute(ea, 'typeface') || undefined;
    }
  }

  // Effect styles (shapes reference them via <p:style><a:effectRef idx>).
  const effectStyleLst = getElementByLocalName(doc, 'effectStyleLst');
  const effectStyles = effectStyleLst ? getChildrenByLocalName(effectStyleLst, 'effectStyle') : [];

  return {
    name: 'Theme',
    colors,
    fonts: { majorFont, minorFont, majorFontEA, minorFontEA },
    effectStyles,
  };
}

/**
 * Load media files from the archive
 */
async function loadMediaFiles(
  zip: JSZip,
  prepareMedia?: ParseOptions['prepareMedia']
): Promise<Map<string, Uint8Array>> {
  const mediaFiles = new Map<string, Uint8Array>();

  // Get all files in ppt/media/
  const mediaFolder = zip.folder('ppt/media');
  if (mediaFolder) {
    const files = Object.keys(zip.files).filter((path) =>
      path.startsWith('ppt/media/')
    );

    for (const filePath of files) {
      const file = zip.file(filePath);
      if (file && !file.dir) {
        let data = await file.async('uint8array');
        // Store with relative path from slides folder
        const relativePath = `../media/${filePath.split('/').pop()}`;
        if (prepareMedia) data = await prepareMedia(relativePath, data);
        mediaFiles.set(relativePath, data);
      }
    }
  }

  return mediaFiles;
}
