// Polyfill for setImmediate (required by JSZip in browser environments)
declare global {
  interface Window {
    setImmediate: (callback: (...args: any[]) => void, ...args: any[]) => number;
    clearImmediate: (handle: number) => void;
  }
}

if (typeof setImmediate === 'undefined') {
  (globalThis as any).setImmediate = (fn: (...args: any[]) => void, ...args: any[]) => {
    return setTimeout(() => fn(...args), 0) as unknown as number;
  };
  (globalThis as any).clearImmediate = (id: number) => {
    clearTimeout(id);
  };
}

import { parsePPTX, PPTXParseResult, PackageFiles } from './parser/pptxParser';
import { readImageSize, downscaleTarget } from './parser/imageSize';
import { resetLoadedFonts, fontSubstitutions } from './converters/fontResolver';
import { createSlideFrame, createSlideNode, ImportOptions } from './converters/slideConverter';
import { PPTXSlide } from './types/pptx';
import { exportFramesToPptx } from './export/figmaToPptx';
import { resetIssues, setIssueSlide, issues, videoCounts } from './converters/issues';

/** Shown in the UI footer and in copied diagnostics. Keep in step with package.json. */
const PLUGIN_VERSION = '2.0.0';

// Show UI
figma.showUI(__html__, {
  width: 400,
  height: 600,
  themeColors: true,
});

// Interface language: English unless the user switched to Chinese before.
// (clientStorage is unavailable for a development plugin without an id: stay on English.)
(async () => {
  let lang = 'en';
  try { if ((await figma.clientStorage.getAsync('lang')) === 'zh') lang = 'zh'; } catch { /* keep English */ }
  figma.ui.postMessage({ type: 'init', lang, version: PLUGIN_VERSION, editor: figma.editorType });
})();

// A deck arrives from the UI already taken apart: XML parts as text, media as
// bytes, a few megabytes per message. Nothing is zipped or unzipped here.
interface IncomingPackage {
  files: PackageFiles;
  /** Pieces of an entry too big for one message, until its last piece arrives. */
  partial: Map<string, Uint8Array[]>;
  options: ImportOptions;
  bytes: number;
}

const incoming = new Map<string, IncomingPackage>();
let cancelRequested = false;

// Handle messages from UI
figma.ui.onmessage = async (msg) => {
  if (msg.type === 'resize-image-result') {
    const pending = pendingResizes.get(msg.id);
    if (pending) {
      pendingResizes.delete(msg.id);
      pending(msg.data ? new Uint8Array(msg.data) : null);
    }
  } else if (msg.type === 'set-lang') {
    try { await figma.clientStorage.setAsync('lang', msg.lang === 'zh' ? 'zh' : 'en'); } catch { /* not persisted */ }
  } else if (msg.type === 'export-pptx') {
    await handleExport();
  } else if (msg.type === 'import-start') {
    cancelRequested = false;
    incoming.clear();
    incoming.set(msg.fileId, { files: new Map(), partial: new Map(), options: msg.options, bytes: 0 });
  } else if (msg.type === 'import-parts') {
    const pkg = incoming.get(msg.fileId);
    if (pkg) {
      for (const part of msg.parts as Array<{ path: string; text?: string; data?: Uint8Array; more?: boolean }>) {
        if (part.text !== undefined) { pkg.files.set(part.path, part.text); pkg.bytes += part.text.length; continue; }
        const data = part.data instanceof Uint8Array ? part.data : new Uint8Array(part.data as any);
        pkg.bytes += data.length;
        const pieces = pkg.partial.get(part.path);
        if (part.more) {
          if (pieces) pieces.push(data); else pkg.partial.set(part.path, [data]);
        } else if (pieces) {
          pieces.push(data);
          const whole = new Uint8Array(pieces.reduce((n, x) => n + x.length, 0));
          let at = 0;
          for (const x of pieces) { whole.set(x, at); at += x.length; }
          pkg.partial.delete(part.path);
          pkg.files.set(part.path, whole);
        } else {
          pkg.files.set(part.path, data);
        }
      }
    }
    // The UI waits for this before sending more, so parts never pile up in transit.
    figma.ui.postMessage({ type: 'import-ack', fileId: msg.fileId, seq: msg.seq });
  } else if (msg.type === 'import-end') {
    const pkg = incoming.get(msg.fileId);
    incoming.delete(msg.fileId);
    if (pkg && !cancelRequested) await handleImport(pkg.files, pkg.options);
  } else if (msg.type === 'import-cancel') {
    cancelRequested = true;
    incoming.clear();
  }
};

// Figma refuses images over 4096 px. The main thread has no canvas, so the UI
// iframe downscales them; each request waits for its 'resize-image-result'.
const pendingResizes = new Map<number, (data: Uint8Array | null) => void>();
let nextResizeId = 1;

async function fitImageForFigma(path: string, data: Uint8Array): Promise<Uint8Array> {
  const size = readImageSize(data);
  const target = size && downscaleTarget(size.width, size.height);
  if (!size || !target) return data;
  const name = path.split('/').pop();
  sendProgress(15, `Downscaling ${name} (${size.width}×${size.height} → ${target.width}×${target.height})...`);
  const id = nextResizeId++;
  const resized = await new Promise<Uint8Array | null>((resolve) => {
    pendingResizes.set(id, resolve);
    figma.ui.postMessage({ type: 'resize-image', id, data, format: size.format, width: target.width, height: target.height });
    setTimeout(() => {
      if (pendingResizes.delete(id)) resolve(null);
    }, 60000);
  });
  if (!resized) console.warn(`Could not downscale ${name}; Figma may refuse it`);
  return resized ?? data;
}

function formatFileSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

/**
 * Handle the PPTX import
 */
async function handleImport(arrayBuffer: ArrayBuffer | PackageFiles, options: ImportOptions): Promise<void> {
  // Fonts may have been installed since the last import: re-read the font list.
  resetLoadedFonts();
  resetIssues();
  try {
    // Update progress
    sendProgress(15, 'Parsing PowerPoint file...');

    // Parse the PPTX file
    let parseResult: PPTXParseResult;
    try {
      parseResult = await parsePPTX(arrayBuffer, { prepareMedia: fitImageForFigma });
    } catch (error) {
      throw new Error(`Failed to parse PPTX file: ${error}`);
    }

    if (parseResult.slides.length === 0) {
      throw new Error('No slides found in the PowerPoint file');
    }

    sendProgress(30, `Found ${parseResult.slides.length} slide(s). Creating Figma elements...`);

    const totalSlides = parseResult.slides.length;
    const started = Date.now();
    let convertedSlides = 0;

    if (figma.editorType === 'slides') {
      // Figma Slides editor: build a SlideNode per slide. The deck handles
      // layout/positioning automatically, so no row layout is needed.
      const createdSlides: SlideNode[] = [];
      for (let i = 0; i < totalSlides; i++) {
        const slide = parseResult.slides[i];
        const progressPercent = 30 + Math.floor((i / totalSlides) * 60);
        if (cancelRequested) break;
        sendProgress(progressPercent, `Converting slide ${i + 1}/${totalSlides}...`);
        setIssueSlide(slide.index);

        const slideNode = await createSlideNode(
          slide,
          parseResult.slideWidth,
          parseResult.slideHeight,
          options,
          i
        );
        createdSlides.push(slideNode);
        convertedSlides++;
      }

      // Focus the first created slide. Selection/viewport APIs behave
      // differently in the Slides editor, so guard against failures — the
      // import itself has already succeeded by this point.
      try {
        if (createdSlides.length > 0) {
          figma.currentPage.selection = [createdSlides[0]];
          figma.viewport.scrollAndZoomIntoView([createdSlides[0]]);
        }
      } catch (e) {
        console.warn('Could not focus created slide:', e);
      }
    } else {
      // Figma Design editor: build a Frame per slide and lay them out in a row.
      const createdFrames: FrameNode[] = [];
      for (let i = 0; i < totalSlides; i++) {
        const slide = parseResult.slides[i];
        const progressPercent = 30 + Math.floor((i / totalSlides) * 60);
        if (cancelRequested) break;
        sendProgress(progressPercent, `Converting slide ${i + 1}/${totalSlides}...`);
        setIssueSlide(slide.index);

        const frame = await createSlideFrame(
          slide,
          parseResult.slideWidth,
          parseResult.slideHeight,
          options,
          i
        );

        createdFrames.push(frame);
        convertedSlides++;
      }

      // Position frames in a row, below whatever is already on the page so a
      // second import never lands on top of an earlier one.
      if (createdFrames.length > 0) {
        const created = new Set<SceneNode>(createdFrames);
        let top = 0;
        let hasOther = false;
        for (const node of figma.currentPage.children) {
          if (created.has(node)) continue;
          hasOther = true;
          top = Math.max(top, node.y + node.height);
        }
        const startY = hasOther ? Math.ceil(top + 200) : 0;
        let offsetX = 0;
        for (const frame of createdFrames) {
          frame.x = offsetX;
          frame.y = startY;
          offsetX += frame.width + 50; // 50px gap between slides
        }
      }

      // Select the created frames
      figma.currentPage.selection = createdFrames;
      figma.viewport.scrollAndZoomIntoView(createdFrames);
    }

    const cancelled = cancelRequested;
    cancelRequested = false;
    sendProgress(100, 'Import complete!');
    
    // Send success message
    const problems = issues();
    figma.ui.postMessage({
      type: 'success',
      message: `Successfully imported ${totalSlides} slide(s) with ${countElements(parseResult.slides)} elements`,
      slides: convertedSlides,
      totalSlides,
      cancelled,
      seconds: Math.round((Date.now() - started) / 1000),
      elements: countElements(cancelled ? parseResult.slides.slice(0, convertedSlides) : parseResult.slides),
      issues: problems,
      fonts: fontSubstitutions(),
      videos: videoCounts(),
    });
  } catch (error) {
    console.error('Import error:', error);
    figma.ui.postMessage({
      type: 'error',
      message: `Import failed: ${error instanceof Error ? error.message : 'Unknown error'}`,
      detail: error instanceof Error ? error.message : 'Unknown error',
    });
  }
}

/**
 * Send progress update to UI
 */
function sendProgress(percent: number, text: string): void {
  figma.ui.postMessage({
    type: 'progress',
    percent,
    text,
  });
}

/**
 * Count total elements across all slides
 */
function countElements(slides: PPTXSlide[]): number {
  let count = 0;
  for (const slide of slides) {
    count += countSlideElements(slide.elements);
  }
  return count;
}

/**
 * Count elements recursively
 */
function countSlideElements(elements: any[]): number {
  let count = elements.length;
  for (const element of elements) {
    if (element.type === 'group' && element.children) {
      count += countSlideElements(element.children);
    }
  }
  return count;
}



// ---------------------------------------------------------------------------
// Figma → PPTX
// ---------------------------------------------------------------------------

type SlideFrame = FrameNode | ComponentNode | InstanceNode;

/** Top-level frames to export: the selected ones (or the frames holding the selection), else every frame on the page, in reading order. */
function framesToExport(): SlideFrame[] {
  const isSlide = (n: BaseNode): n is SlideFrame =>
    (n.type === 'FRAME' || n.type === 'COMPONENT' || n.type === 'INSTANCE') && n.parent?.type === 'PAGE';
  const picked = new Map<string, SlideFrame>();
  for (const n of figma.currentPage.selection) {
    let cur: BaseNode | null = n;
    while (cur && !isSlide(cur)) cur = cur.parent;
    if (cur) picked.set(cur.id, cur as SlideFrame);
  }
  const frames = picked.size ? [...picked.values()] : (figma.currentPage.children.filter(isSlide) as SlideFrame[]);
  return frames.filter((f) => f.visible).sort((a, b) => (Math.abs(a.y - b.y) > 1 ? a.y - b.y : a.x - b.x));
}

function updateExportScope(): void {
  const frames = framesToExport();
  const selected = figma.currentPage.selection.length > 0;
  figma.ui.postMessage({
    type: 'export-scope',
    count: frames.length,
    selected,
    text: frames.length
      ? `${frames.length} ${selected ? 'selected' : ''} frame(s) → ${frames.length} slide(s)${selected ? '' : ' (nothing selected: all frames on this page)'}`
      : 'No frames on this page',
  });
}
figma.on('selectionchange', updateExportScope);
figma.on('currentpagechange', updateExportScope);
updateExportScope();

async function handleExport(): Promise<void> {
  try {
    const frames = framesToExport();
    if (!frames.length) throw new Error('Select one or more frames (one per slide) to export.');
    const started = Date.now();
    const { data, report } = await exportFramesToPptx(frames as FrameNode[], {
      title: figma.root.name,
      onProgress: (text, fraction) => sendProgress(5 + Math.round((fraction ?? 0.5) * 90), text),
    });
    const base = (frames.length === 1 ? frames[0].name : figma.root.name || 'Figma export').replace(/[\\/:*?"<>|]+/g, '_').slice(0, 80);
    console.log(`Exported ${frames.length} slide(s) in ${Date.now() - started} ms, ${data.length} bytes`);
    figma.ui.postMessage({ type: 'export-result', data, fileName: `${base}.pptx`, report, seconds: Math.round((Date.now() - started) / 1000) });
  } catch (error) {
    console.error('Export error:', error);
    figma.ui.postMessage({ type: 'export-error', message: `Export failed: ${error instanceof Error ? error.message : String(error)}`, detail: error instanceof Error ? error.message : String(error) });
  }
}
