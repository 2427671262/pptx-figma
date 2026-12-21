/**
 * EMF pictures that are really bitmaps.
 *
 * Figma cannot read EMF. Many EMFs in decks (logos pasted from other apps,
 * images saved through GDI+) only wrap a bitmap, either as an EMF+ Image object
 * or as a classic EMR_STRETCHDIBITS record. This pulls the largest such bitmap
 * out and returns it as PNG (or its original PNG/JPEG bytes). EMFs made of
 * vector drawing records return null and keep the placeholder.
 */

const EMR_HEADER = 1;
const EMR_GDICOMMENT = 70;
const EMR_BITBLT = 76;
const EMR_STRETCHBLT = 77;
const EMR_SETDIBITSTODEVICE = 80;
const EMR_STRETCHDIBITS = 81;

const EMFPLUS_OBJECT = 0x4008;
const EMFPLUS_OBJECT_IMAGE = 5;

interface Found { bytes: Uint8Array; area: number }

export function extractEmfBitmap(data: Uint8Array): Uint8Array | null {
  if (data.length < 88) return null;
  const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
  if (dv.getUint32(0, true) !== EMR_HEADER || dv.getUint32(40, true) !== 0x464d4520) return null; // " EMF"

  let best: Found | null = null;
  const consider = (f: Found | null) => { if (f && (!best || f.area > best.area)) best = f; };

  // EMF+ objects can span several records (continued objects).
  let pending: { id: number; total: number; parts: Uint8Array[]; got: number } | null = null;

  let off = 0;
  while (off + 8 <= data.length) {
    const type = dv.getUint32(off, true);
    const size = dv.getUint32(off + 4, true);
    if (size < 8 || off + size > data.length) break;

    if (type === EMR_GDICOMMENT && size >= 16) {
      const dataLen = dv.getUint32(off + 8, true);
      const sig = dv.getUint32(off + 12, true);
      if (sig === 0x2b464d45) { // "EMF+"
        const end = Math.min(off + 12 + dataLen, off + size);
        let p = off + 16;
        while (p + 12 <= end) {
          const rt = dv.getUint16(p, true);
          const flags = dv.getUint16(p + 2, true);
          const rs = dv.getUint32(p + 4, true);
          const ds = dv.getUint32(p + 8, true);
          if (rs < 12 || p + rs > end) break;
          if (rt === EMFPLUS_OBJECT && ((flags >> 8) & 0x7f) === EMFPLUS_OBJECT_IMAGE) {
            const id = flags & 0xff;
            if (flags & 0x8000) {
              // Continued object: 4-byte total size, then a chunk.
              const total = dv.getUint32(p + 12, true);
              const chunk = data.subarray(p + 16, p + 12 + ds);
              if (!pending || pending.id !== id) pending = { id, total, parts: [], got: 0 };
              pending.parts.push(chunk);
              pending.got += chunk.length;
              if (pending.got >= pending.total) {
                consider(parseEmfPlusImage(concat(pending.parts)));
                pending = null;
              }
            } else {
              if (pending && pending.id === id) {
                pending.parts.push(data.subarray(p + 12, p + 12 + ds));
                consider(parseEmfPlusImage(concat(pending.parts)));
                pending = null;
              } else {
                consider(parseEmfPlusImage(data.subarray(p + 12, p + 12 + ds)));
              }
            }
          }
          p += rs;
        }
      }
    } else if (type === EMR_STRETCHDIBITS) {
      consider(parseDib(data, off, dv.getUint32(off + 48, true), dv.getUint32(off + 52, true), dv.getUint32(off + 56, true), dv.getUint32(off + 60, true)));
    } else if (type === EMR_SETDIBITSTODEVICE) {
      consider(parseDib(data, off, dv.getUint32(off + 48, true), dv.getUint32(off + 52, true), dv.getUint32(off + 56, true), dv.getUint32(off + 60, true)));
    } else if (type === EMR_BITBLT && size >= 100) {
      consider(parseDib(data, off, dv.getUint32(off + 84, true), dv.getUint32(off + 88, true), dv.getUint32(off + 92, true), dv.getUint32(off + 96, true)));
    } else if (type === EMR_STRETCHBLT && size >= 108) {
      consider(parseDib(data, off, dv.getUint32(off + 84, true), dv.getUint32(off + 88, true), dv.getUint32(off + 92, true), dv.getUint32(off + 96, true)));
    }
    off += size;
  }
  return best ? (best as Found).bytes : null;
}

function concat(parts: Uint8Array[]): Uint8Array {
  const n = parts.reduce((s, p) => s + p.length, 0);
  const out = new Uint8Array(n);
  let o = 0;
  for (const p of parts) { out.set(p, o); o += p.length; }
  return out;
}

/** EMF+ Image object: version, type (1 = bitmap), then the bitmap. */
function parseEmfPlusImage(b: Uint8Array): Found | null {
  if (b.length < 28) return null;
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  if (dv.getUint32(4, true) !== 1) return null; // not a bitmap (e.g. nested metafile)
  const w = dv.getInt32(8, true);
  const h = dv.getInt32(12, true);
  const stride = dv.getInt32(16, true);
  const format = dv.getUint32(20, true);
  const kind = dv.getUint32(24, true);
  const body = b.subarray(28);
  if (kind === 1) return isImageFile(body) ? { bytes: body.slice(), area: Math.abs(w * h) || 1 } : null;
  if (w <= 0 || h <= 0) return null;
  let bpp = 0, alpha = false, premul = false;
  if (format === 0x0026200a) { bpp = 4; alpha = true; }             // 32bpp ARGB
  else if (format === 0x000e200b) { bpp = 4; alpha = true; premul = true; } // 32bpp PARGB
  else if (format === 0x00022009) bpp = 4;                           // 32bpp RGB
  else if (format === 0x00021808) bpp = 3;                           // 24bpp RGB
  else return null;
  const rowStride = Math.abs(stride) || w * bpp;
  if (body.length < rowStride * h) return null;
  const rgba = new Uint8Array(w * h * 4);
  for (let y = 0; y < h; y++) {
    const src = y * rowStride;
    for (let x = 0; x < w; x++) {
      const s = src + x * bpp, d = (y * w + x) * 4;
      let bl = body[s], g = body[s + 1], r = body[s + 2];
      const a = alpha ? body[s + 3] : 255;
      if (premul && a > 0 && a < 255) {
        r = Math.min(255, Math.round((r * 255) / a));
        g = Math.min(255, Math.round((g * 255) / a));
        bl = Math.min(255, Math.round((bl * 255) / a));
      }
      rgba[d] = r; rgba[d + 1] = g; rgba[d + 2] = bl; rgba[d + 3] = a;
    }
  }
  return { bytes: encodePng(rgba, w, h), area: w * h };
}

/** A device-independent bitmap inside an EMF record (offsets relative to the record). */
function parseDib(data: Uint8Array, rec: number, offBmi: number, cbBmi: number, offBits: number, cbBits: number): Found | null {
  if (!cbBmi || !cbBits || cbBmi < 40) return null;
  const bmiAt = rec + offBmi, bitsAt = rec + offBits;
  if (bitsAt + cbBits > data.length) return null;
  const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const w = dv.getInt32(bmiAt + 4, true);
  const hRaw = dv.getInt32(bmiAt + 8, true);
  const bitCount = dv.getUint16(bmiAt + 14, true);
  const compression = dv.getUint32(bmiAt + 16, true);
  const bits = data.subarray(bitsAt, bitsAt + cbBits);
  const h = Math.abs(hRaw);
  if (compression === 4 || compression === 5) { // BI_JPEG / BI_PNG
    return isImageFile(bits) ? { bytes: bits.slice(), area: Math.abs(w * h) || 1 } : null;
  }
  if (compression !== 0 && compression !== 3) return null;
  if (bitCount !== 24 && bitCount !== 32) return null;
  if (w <= 0 || h <= 0) return null;
  const bpp = bitCount / 8;
  const rowStride = Math.ceil((w * bitCount) / 32) * 4;
  if (bits.length < rowStride * h) return null;
  const bottomUp = hRaw > 0;
  const rgba = new Uint8Array(w * h * 4);
  // 32-bit DIBs usually leave alpha at 0 meaning "opaque".
  let anyAlpha = false;
  if (bpp === 4) for (let i = 3; i < rowStride * h; i += 4) if (bits[i]) { anyAlpha = true; break; }
  for (let y = 0; y < h; y++) {
    const src = (bottomUp ? h - 1 - y : y) * rowStride;
    for (let x = 0; x < w; x++) {
      const s = src + x * bpp, d = (y * w + x) * 4;
      rgba[d] = bits[s + 2]; rgba[d + 1] = bits[s + 1]; rgba[d + 2] = bits[s];
      rgba[d + 3] = bpp === 4 && anyAlpha ? bits[s + 3] : 255;
    }
  }
  return { bytes: encodePng(rgba, w, h), area: w * h };
}

function isImageFile(b: Uint8Array): boolean {
  return (b[0] === 0x89 && b[1] === 0x50) || (b[0] === 0xff && b[1] === 0xd8) || (b[0] === 0x47 && b[1] === 0x49);
}

// ---------------------------------------------------------------------------
// Minimal PNG writer (stored deflate blocks: no compressor needed in the
// plugin's main thread; Figma re-encodes images anyway).
// ---------------------------------------------------------------------------

let crcTable: Uint32Array | null = null;
function crc32(buf: Uint8Array, start: number, end: number): number {
  if (!crcTable) {
    crcTable = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      crcTable[n] = c >>> 0;
    }
  }
  let c = 0xffffffff;
  for (let i = start; i < end; i++) c = crcTable[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

export function encodePng(rgba: Uint8Array, w: number, h: number): Uint8Array {
  const raw = new Uint8Array((w * 4 + 1) * h);
  for (let y = 0; y < h; y++) {
    raw[y * (w * 4 + 1)] = 0; // filter: none
    raw.set(rgba.subarray(y * w * 4, (y + 1) * w * 4), y * (w * 4 + 1) + 1);
  }
  // zlib stream of stored blocks.
  const blocks = Math.max(1, Math.ceil(raw.length / 65535));
  const z = new Uint8Array(2 + raw.length + blocks * 5 + 4);
  z[0] = 0x78; z[1] = 0x01;
  let o = 2;
  for (let i = 0; i < blocks; i++) {
    const s = i * 65535, len = Math.min(65535, raw.length - s);
    z[o++] = i === blocks - 1 ? 1 : 0;
    z[o++] = len & 0xff; z[o++] = len >> 8;
    z[o++] = ~len & 0xff; z[o++] = (~len >> 8) & 0xff;
    z.set(raw.subarray(s, s + len), o); o += len;
  }
  let a = 1, b = 0;
  for (let i = 0; i < raw.length; i++) { a = (a + raw[i]) % 65521; b = (b + a) % 65521; }
  const adler = ((b << 16) | a) >>> 0;
  z[o++] = adler >>> 24; z[o++] = (adler >>> 16) & 0xff; z[o++] = (adler >>> 8) & 0xff; z[o++] = adler & 0xff;

  const chunks: Array<[string, Uint8Array]> = [];
  const ihdr = new Uint8Array(13);
  const hv = new DataView(ihdr.buffer);
  hv.setUint32(0, w); hv.setUint32(4, h);
  ihdr[8] = 8; ihdr[9] = 6; // 8-bit RGBA
  chunks.push(['IHDR', ihdr], ['IDAT', z.subarray(0, o)], ['IEND', new Uint8Array(0)]);
  const total = 8 + chunks.reduce((s, [, d]) => s + 12 + d.length, 0);
  const out = new Uint8Array(total);
  out.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a], 0);
  const ov = new DataView(out.buffer);
  let p = 8;
  for (const [type, d] of chunks) {
    ov.setUint32(p, d.length);
    for (let i = 0; i < 4; i++) out[p + 4 + i] = type.charCodeAt(i);
    out.set(d, p + 8);
    ov.setUint32(p + 8 + d.length, crc32(out, p + 4, p + 8 + d.length));
    p += 12 + d.length;
  }
  return out;
}
