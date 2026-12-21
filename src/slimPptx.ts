/**
 * Read a .pptx in the UI iframe and hand the plugin only what the import uses.
 * Work decks are 0.5–1 GB, mostly video; copying all of that into the plugin
 * sandbox (and unzipping it there) was most of the import time and memory.
 *
 * - The file is read lazily (zipReader.ts): only the parts that are kept are
 *   ever read from disk, so video never enters memory.
 * - Video and audio are dropped: Figma shows a video as its poster frame,
 *   which is an ordinary image the slide references separately.
 * - HD Photo (.wdp / .jdr) copies are dropped: they are optional high-quality
 *   duplicates of a PNG/JPEG that the slide already references.
 * - Media no relationship points at is dropped.
 * - When only some slides are imported, the other slides and the media only
 *   they use are dropped too.
 * - Images over Figma's 4096 px limit are downscaled here (the iframe has a
 *   canvas; the main thread does not), several at a time.
 * - Parts are emitted one by one (XML as text, media as bytes): no second zip
 *   is built and nothing has to be unzipped again on the other side.
 */
import JSZip from 'jszip';
import { readImageSize, downscaleTarget } from './parser/imageSize';
import { LazyZip, ZipEntry, openZip, canReadLazily } from './zipReader';
import { zipStore } from './export/zipStore';

const DROP_EXTENSIONS = new Set([
  'mp4', 'm4v', 'mov', 'avi', 'wmv', 'mpg', 'mpeg', 'webm', 'mkv', 'flv', 'asf',
  'mp3', 'wav', 'm4a', 'wma', 'aac', 'ogg', 'mid', 'midi',
  'wdp', 'jdr', 'hdp', 'jxr',
]);
const VIDEO_AUDIO = new Set([...DROP_EXTENSIONS].filter((e) => !['wdp', 'jdr', 'hdp', 'jxr'].includes(e)));

/** What figma.createVideoAsync accepts. */
const FIGMA_VIDEO = new Set(['mp4', 'mov', 'webm']);
export const FIGMA_VIDEO_MAX_BYTES = 100 * 1024 * 1024;

export interface SlimStats {
  originalBytes: number;
  slimBytes: number;
  dropped: Array<{ path: string; bytes: number; reason: 'media' | 'unreferenced' | 'slide' }>;
  downscaled: Array<{ path: string; from: string; to: string }>;
}

export type ResizeFn = (data: Uint8Array, format: string, width: number, height: number) => Promise<Uint8Array | null>;

export interface SlimOptions {
  /** Downscale an image to fit Figma's limit; null/undefined keeps the original. */
  resize?: ResizeFn;
  /** How many images to read / downscale at once. */
  concurrency?: number;
  /** Keep videos Figma can hold as video fills (mp4/mov/webm up to 100 MB). */
  keepVideo?: boolean;
  /** 1-based slide positions to keep; omit for all. */
  slides?: number[];
  onProgress?: (done: number, total: number, label: string) => void;
  /** Checked between parts; return true to stop with a CancelledError. */
  isCancelled?: () => boolean;
}

export class CancelledError extends Error {
  constructor() { super('cancelled'); this.name = 'CancelledError'; }
}

/** One file of the package as the plugin receives it. */
export interface PackagePart {
  path: string;
  /** XML parts travel as text (the plugin sandbox has no TextDecoder). */
  text?: string;
  data?: Uint8Array;
}

export interface PackageInfo {
  /** Slide part paths in presentation order. */
  slidePaths: string[];
  totalBytes: number;
  /** Video and audio in the file: never imported. */
  videoAudioBytes: number;
  videoAudioCount: number;
}

const ext = (path: string) => (path.split('.').pop() || '').toLowerCase();
const isText = (path: string) => /\.(xml|rels|vml)$/i.test(path);

function resolvePath(baseDir: string, target: string): string {
  const parts = (target.startsWith('/') ? target.slice(1) : baseDir + target).split('/');
  const out: string[] = [];
  for (const p of parts) {
    if (p === '..') out.pop();
    else if (p && p !== '.') out.push(p);
  }
  return out.join('/');
}

function safeDecode(s: string): string {
  try { return decodeURIComponent(s); } catch { return s; }
}

/** Every zip path that some relationship part points at. */
export function referencedTargets(relsXml: Map<string, string>): Set<string> {
  const targets = new Set<string>();
  for (const [relsPath, xml] of relsXml) {
    // ppt/slides/_rels/slide1.xml.rels → base dir ppt/slides/
    const baseDir = relsPath.replace(/_rels\/[^/]+$/, '');
    const re = /<Relationship\b[^>]*>/g;
    let m: RegExpExecArray | null;
    while ((m = re.exec(xml))) {
      const tag = m[0];
      if (/TargetMode="External"/.test(tag)) continue;
      const t = /Target="([^"]+)"/.exec(tag);
      if (!t) continue;
      targets.add(resolvePath(baseDir, safeDecode(t[1])));
    }
  }
  return targets;
}

/** Slide part paths in the order the presentation shows them. */
async function slideOrder(zip: LazyZip): Promise<string[]> {
  if (!zip.has('ppt/presentation.xml') || !zip.has('ppt/_rels/presentation.xml.rels')) {
    throw new Error('Not a PowerPoint file (presentation.xml not found)');
  }
  const pres = await zip.text('ppt/presentation.xml');
  const rels = await zip.text('ppt/_rels/presentation.xml.rels');
  const byId = new Map<string, string>();
  for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = /\bId="([^"]+)"/.exec(m[0]);
    const target = /Target="([^"]+)"/.exec(m[0]);
    if (id && target) byId.set(id[1], resolvePath('ppt/', safeDecode(target[1])));
  }
  const list = /<(?:\w+:)?sldIdLst\b[^>]*>([\s\S]*?)<\/(?:\w+:)?sldIdLst>/.exec(pres);
  const out: string[] = [];
  if (list) {
    for (const m of list[1].matchAll(/<(?:\w+:)?sldId\b[^>]*>/g)) {
      const rid = /\b\w+:id="([^"]+)"/.exec(m[0]);
      const path = rid && byId.get(rid[1]);
      if (path) out.push(path);
    }
  }
  return out;
}

/** Cheap look at a deck (central directory + two small XML parts). */
export async function inspectPackage(zip: LazyZip): Promise<PackageInfo> {
  const slidePaths = await slideOrder(zip);
  let totalBytes = 0, videoAudioBytes = 0, videoAudioCount = 0;
  for (const e of zip.entries.values()) {
    totalBytes += e.compressedSize;
    if (e.name.startsWith('ppt/media/') && VIDEO_AUDIO.has(ext(e.name))) { videoAudioBytes += e.compressedSize; videoAudioCount++; }
  }
  return { slidePaths, totalBytes, videoAudioBytes, videoAudioCount };
}

const relsOf = (partPath: string) => partPath.replace(/([^/]+)$/, '_rels/$1.rels');

/**
 * Walk the package and emit every part the import needs. `emit` is awaited, so
 * a slow receiver holds the reading back instead of piling parts up in memory.
 */
export async function slimPackage(
  zip: LazyZip,
  options: SlimOptions,
  emit: (part: PackagePart) => Promise<void> | void,
): Promise<SlimStats> {
  const stats: SlimStats = { originalBytes: 0, slimBytes: 0, dropped: [], downscaled: [] };
  for (const e of zip.entries.values()) stats.originalBytes += e.compressedSize;
  const check = () => { if (options.isCancelled?.()) throw new CancelledError(); };

  // Slides left out of this import, with their relationship parts.
  const skipped = new Set<string>();
  if (options.slides?.length) {
    const keep = new Set(options.slides);
    (await slideOrder(zip)).forEach((path, i) => {
      if (!keep.has(i + 1)) { skipped.add(path); skipped.add(relsOf(path)); }
    });
  }

  const names = [...zip.entries.keys()].filter((p) => !skipped.has(p));
  for (const p of skipped) {
    const e = zip.entries.get(p);
    if (e) stats.dropped.push({ path: p, bytes: e.size, reason: 'slide' });
  }

  // Relationship parts first: they decide which media is used.
  const relsXml = new Map<string, string>();
  for (const p of names.filter((n) => n.endsWith('.rels'))) {
    check();
    relsXml.set(p, await zip.text(p));
  }
  const referenced = referencedTargets(relsXml);

  const media: ZipEntry[] = [];
  const other: string[] = [];
  for (const path of names) {
    const entry = zip.entries.get(path)!;
    if (path.startsWith('ppt/media/')) {
      const keepVideo = options.keepVideo && FIGMA_VIDEO.has(ext(path)) && entry.size <= FIGMA_VIDEO_MAX_BYTES && referenced.has(path);
      if (keepVideo) media.push(entry);
      else if (DROP_EXTENSIONS.has(ext(path))) stats.dropped.push({ path, bytes: entry.size, reason: 'media' });
      else if (!referenced.has(path)) stats.dropped.push({ path, bytes: entry.size, reason: 'unreferenced' });
      else media.push(entry);
    } else if (path.startsWith('ppt/embeddings/')) {
      // Chart workbooks / OLE payloads: the import reads the cached values in the chart XML instead.
      stats.dropped.push({ path, bytes: entry.size, reason: 'unreferenced' });
    } else if (!path.endsWith('.rels')) {
      other.push(path);
    }
  }

  const send = async (part: PackagePart) => {
    stats.slimBytes += part.data ? part.data.length : (part.text as string).length;
    await emit(part);
  };

  for (const [path, text] of relsXml) { check(); await send({ path, text }); }
  for (const path of other) {
    check();
    if (isText(path)) await send({ path, text: await zip.text(path) });
    else await send({ path, data: await zip.bytes(path) });
  }

  // Media: read (and downscale where needed) a few at a time.
  const queue = media.slice();
  let done = 0;
  const worker = async () => {
    for (let entry = queue.shift(); entry; entry = queue.shift()) {
      check();
      let bytes = await zip.bytes(entry.name);
      if (options.resize) {
        const size = readImageSize(bytes);
        const target = size && downscaleTarget(size.width, size.height);
        if (size && target) {
          options.onProgress?.(done, media.length, `Downscaling ${entry.name.split('/').pop()} (${size.width}×${size.height})`);
          const resized = await options.resize(bytes, size.format, target.width, target.height);
          if (resized) {
            bytes = resized;
            stats.downscaled.push({ path: entry.name, from: `${size.width}×${size.height}`, to: `${target.width}×${target.height}` });
          }
        }
      }
      check();
      await send({ path: entry.name, data: bytes });
      done++;
      options.onProgress?.(done, media.length, `Read ${done}/${media.length} images`);
    }
  };
  await Promise.all(Array.from({ length: Math.max(1, options.concurrency ?? 4) }, worker));
  return stats;
}

/** Open a deck lazily; older runtimes without DecompressionStream read it whole. */
export async function openPackage(file: Blob): Promise<LazyZip> {
  if (canReadLazily()) return openZip(file);
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const entries = new Map<string, ZipEntry>();
  for (const [name, f] of Object.entries(zip.files)) {
    if (f.dir) continue;
    const d = (f as any)._data || {};
    entries.set(name, { name, method: 8, compressedSize: d.compressedSize ?? 0, size: d.uncompressedSize ?? 0, offset: 0 });
  }
  return {
    entries,
    has: (name) => entries.has(name),
    bytes: (name) => zip.file(name)!.async('uint8array'),
    text: (name) => zip.file(name)!.async('string'),
  };
}

/** Whole-buffer form (tests, small tools): returns the kept parts as a stored zip. */
export async function slimPptx(input: Uint8Array, options: SlimOptions = {}): Promise<{ data: Uint8Array; stats: SlimStats }> {
  const zip = await openPackage(new Blob([input as Uint8Array<ArrayBuffer>]));
  const parts: Array<{ name: string; data: Uint8Array | string }> = [];
  const stats = await slimPackage(zip, options, (part) => { parts.push({ name: part.path, data: part.text ?? part.data! }); });
  const data = zipStore(parts);
  stats.originalBytes = input.length;
  stats.slimBytes = data.length;
  return { data, stats };
}
