/**
 * Read an image's pixel size from its header, without decoding it.
 *
 * Figma refuses images wider or taller than 4096 px (figma.createImage throws),
 * and PowerPoint decks routinely carry 6000–8000 px backgrounds. The plugin's
 * main thread has no canvas, so it uses this to decide which images to send to
 * the UI iframe for downscaling.
 */

export const FIGMA_MAX_IMAGE_SIZE = 4096;

export interface ImageSize {
  width: number;
  height: number;
  format: 'png' | 'jpeg' | 'gif';
}

export function readImageSize(b: Uint8Array): ImageSize | null {
  if (b.length < 24) return null;
  // PNG: signature, then IHDR width/height as big-endian uint32 at 16 and 20.
  if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) {
    return { width: be32(b, 16), height: be32(b, 20), format: 'png' };
  }
  // GIF: logical screen size, little-endian uint16 at 6 and 8.
  if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) {
    return { width: b[6] | (b[7] << 8), height: b[8] | (b[9] << 8), format: 'gif' };
  }
  // JPEG: walk the segments to the first start-of-frame marker.
  if (b[0] === 0xff && b[1] === 0xd8) {
    let i = 2;
    while (i + 9 < b.length) {
      if (b[i] !== 0xff) { i++; continue; }
      const marker = b[i + 1];
      if (marker === 0xff) { i++; continue; }
      if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) { i += 2; continue; }
      const len = (b[i + 2] << 8) | b[i + 3];
      const isSOF = marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc;
      if (isSOF) {
        return { height: (b[i + 5] << 8) | b[i + 6], width: (b[i + 7] << 8) | b[i + 8], format: 'jpeg' };
      }
      i += 2 + len;
    }
    return null;
  }
  return null;
}

/** Target size that fits inside max×max keeping the aspect ratio, or null if it already fits. */
export function downscaleTarget(width: number, height: number, max = FIGMA_MAX_IMAGE_SIZE): { width: number; height: number } | null {
  if (width <= max && height <= max) return null;
  const k = max / Math.max(width, height);
  return { width: Math.max(1, Math.round(width * k)), height: Math.max(1, Math.round(height * k)) };
}

function be32(b: Uint8Array, o: number): number {
  return ((b[o] << 24) >>> 0) + (b[o + 1] << 16) + (b[o + 2] << 8) + b[o + 3];
}
