/**
 * Lazy ZIP reader over a Blob/File.
 *
 * A work deck can be 1 GB, most of it video the import never uses. Reading the
 * whole file into memory (File.arrayBuffer + a zip library) costs that 1 GB
 * twice. This reader only reads the central directory, then slices out the
 * entries that are actually asked for and inflates them with the browser's
 * DecompressionStream. Video bytes never enter memory.
 *
 * Supports stored (0) and deflated (8) entries, and ZIP64 sizes/offsets.
 */

export interface ZipEntry {
  name: string;
  /** 0 = stored, 8 = deflate. */
  method: number;
  compressedSize: number;
  size: number;
  /** Offset of the entry's local header. */
  offset: number;
}

export interface LazyZip {
  entries: Map<string, ZipEntry>;
  has(name: string): boolean;
  bytes(name: string): Promise<Uint8Array>;
  text(name: string): Promise<string>;
}

const EOCD = 0x06054b50;
const EOCD64_LOCATOR = 0x07064b50;
const EOCD64 = 0x06064b50;
const CENTRAL = 0x02014b50;
const LOCAL = 0x04034b50;

/** True when this runtime can inflate without a zip library. */
export function canReadLazily(): boolean {
  if (typeof (globalThis as any).DecompressionStream !== 'function' || typeof Blob === 'undefined') return false;
  // Some runtimes have the class but not the raw-deflate format a zip needs.
  try { new (globalThis as any).DecompressionStream('deflate-raw'); return true; } catch { return false; }
}

async function slice(blob: Blob, start: number, end: number): Promise<Uint8Array> {
  return new Uint8Array(await blob.slice(start, end).arrayBuffer());
}

function u64(view: DataView, at: number): number {
  // Safe up to 2^53: far beyond any presentation.
  return view.getUint32(at, true) + view.getUint32(at + 4, true) * 2 ** 32;
}

export async function openZip(blob: Blob): Promise<LazyZip> {
  const size = blob.size;
  // End of central directory: in the last 22 bytes + up to 64 KB of comment.
  const tailStart = Math.max(0, size - (22 + 65535 + 20));
  const tail = await slice(blob, tailStart, size);
  const tv = new DataView(tail.buffer, tail.byteOffset, tail.byteLength);
  let eocd = -1;
  for (let i = tail.length - 22; i >= 0; i--) {
    if (tv.getUint32(i, true) === EOCD) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('Not a .pptx file (no ZIP directory found)');

  let count = tv.getUint16(eocd + 10, true);
  let dirSize = tv.getUint32(eocd + 12, true);
  let dirOffset = tv.getUint32(eocd + 16, true);

  if (count === 0xffff || dirSize === 0xffffffff || dirOffset === 0xffffffff) {
    // ZIP64: the locator sits right before the EOCD record.
    const loc = eocd - 20;
    if (loc < 0 || tv.getUint32(loc, true) !== EOCD64_LOCATOR) throw new Error('Damaged ZIP64 directory');
    const at = u64(tv, loc + 8);
    const rec = await slice(blob, at, at + 56);
    const rv = new DataView(rec.buffer, rec.byteOffset, rec.byteLength);
    if (rv.getUint32(0, true) !== EOCD64) throw new Error('Damaged ZIP64 directory');
    count = u64(rv, 32);
    dirSize = u64(rv, 40);
    dirOffset = u64(rv, 48);
  }

  const dir = await slice(blob, dirOffset, dirOffset + dirSize);
  const dv = new DataView(dir.buffer, dir.byteOffset, dir.byteLength);
  const decoder = new TextDecoder('utf-8');
  const entries = new Map<string, ZipEntry>();
  let p = 0;
  for (let i = 0; i < count && p + 46 <= dir.length; i++) {
    if (dv.getUint32(p, true) !== CENTRAL) break;
    const method = dv.getUint16(p + 10, true);
    let compressedSize = dv.getUint32(p + 20, true);
    let usize = dv.getUint32(p + 24, true);
    const nameLen = dv.getUint16(p + 28, true);
    const extraLen = dv.getUint16(p + 30, true);
    const commentLen = dv.getUint16(p + 32, true);
    let offset = dv.getUint32(p + 42, true);
    const name = decoder.decode(dir.subarray(p + 46, p + 46 + nameLen));

    // ZIP64 extra field (id 0x0001) carries whichever values overflowed, in order.
    let e = p + 46 + nameLen;
    const extraEnd = e + extraLen;
    while (e + 4 <= extraEnd) {
      const id = dv.getUint16(e, true);
      const len = dv.getUint16(e + 2, true);
      if (id === 0x0001) {
        let q = e + 4;
        if (usize === 0xffffffff) { usize = u64(dv, q); q += 8; }
        if (compressedSize === 0xffffffff) { compressedSize = u64(dv, q); q += 8; }
        if (offset === 0xffffffff) { offset = u64(dv, q); }
      }
      e += 4 + len;
    }

    if (!name.endsWith('/')) entries.set(name, { name, method, compressedSize, size: usize, offset });
    p = extraEnd + commentLen;
  }

  const bytes = async (name: string): Promise<Uint8Array> => {
    const entry = entries.get(name);
    if (!entry) throw new Error(`Missing file in package: ${name}`);
    const head = await slice(blob, entry.offset, entry.offset + 30);
    const hv = new DataView(head.buffer, head.byteOffset, head.byteLength);
    if (hv.getUint32(0, true) !== LOCAL) throw new Error(`Damaged entry: ${name}`);
    const start = entry.offset + 30 + hv.getUint16(26, true) + hv.getUint16(28, true);
    const raw = blob.slice(start, start + entry.compressedSize);
    if (entry.method === 0) return new Uint8Array(await raw.arrayBuffer());
    if (entry.method !== 8) throw new Error(`Unsupported compression (${entry.method}) in ${name}`);
    const stream = raw.stream().pipeThrough(new (globalThis as any).DecompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  };

  return {
    entries,
    has: (name) => entries.has(name),
    bytes,
    text: async (name) => decoder.decode(await bytes(name)),
  };
}
