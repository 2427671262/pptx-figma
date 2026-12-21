// UI script for the Figma plugin
import { slimPackage, openPackage, inspectPackage, CancelledError, PackageInfo, PackagePart, SlimStats } from './slimPptx';
import { LazyZip } from './zipReader';
import { t, tr, setLang, getLang, applyStatic, Lang } from './i18n';
import { parseSlideRange } from './slideRange';

const $ = <T extends HTMLElement = HTMLElement>(id: string) => document.getElementById(id) as T;

let selectedFile: File | null = null;
let selectedZip: LazyZip | null = null;
let selectedInfo: PackageInfo | null = null;
let cancelled = false;
let lastStats: SlimStats | null = null;
let lastSlides: number[] | null = null;
let pluginVersion = '';
let editorType = '';

const dropZone = $<HTMLDivElement>('dropZone');
const fileInput = $<HTMLInputElement>('fileInput');
const fileInfo = $<HTMLDivElement>('fileInfo');
const fileName = $<HTMLDivElement>('fileName');
const fileSize = $<HTMLDivElement>('fileSize');
const importBtn = $<HTMLButtonElement>('importBtn');
const exportBtn = $<HTMLButtonElement>('exportBtn');
const importProgress = $<HTMLDivElement>('importProgress');
const exportProgress = $<HTMLDivElement>('exportProgress');
const importResult = $<HTMLDivElement>('importResult');
const exportResult = $<HTMLDivElement>('exportResult');
const separateFrames = $<HTMLInputElement>('separateFrames');
const preserveNames = $<HTMLInputElement>('preserveNames');
const organizeLayers = $<HTMLInputElement>('organizeLayers');
const autoLayout = $<HTMLInputElement>('autoLayout');
const autoLayoutRow = $<HTMLLabelElement>('autoLayoutRow');
const langBtn = $<HTMLButtonElement>('langBtn');
const cancelBtn = $<HTMLButtonElement>('cancelBtn');
const slidesInput = $<HTMLInputElement>('slidesInput');
const slidesHint = $<HTMLDivElement>('slidesHint');
const fileNote = $<HTMLDivElement>('fileNote');
const importVideos = $<HTMLInputElement>('importVideos');
importVideos.addEventListener('change', () => renderFile());

// ---------------------------------------------------------------- language
// The last result and scope are kept so switching language re-renders them.
let lastImport: any = null;
let lastExport: any = null;
let lastScope: { count: number; selected: boolean } | null = null;
let busy: 'import' | 'export' | null = null;
let lastProgress = { el: importProgress, text: '' };

function render(): void {
  applyStatic();
  if (busy === 'import') importBtn.textContent = t('importing');
  if (busy === 'export') exportBtn.textContent = t('exporting');
  renderScope();
  renderFile();
  validateSlides();
  if (lastImport) showImport(lastImport);
  if (lastExport) showExport(lastExport);
  if (lastProgress.text) setProgress(lastProgress.el, undefined, lastProgress.text);
}

function switchLang(lang: Lang): void {
  setLang(lang);
  render();
}
langBtn.addEventListener('click', () => {
  const next: Lang = getLang() === 'en' ? 'zh' : 'en';
  switchLang(next);
  parent.postMessage({ pluginMessage: { type: 'set-lang', lang: next } }, '*');
});

// ---------------------------------------------------------------- tabs
document.querySelectorAll<HTMLButtonElement>('.tab').forEach((tab) => {
  tab.addEventListener('click', () => {
    document.querySelectorAll<HTMLButtonElement>('.tab').forEach((x) => x.setAttribute('aria-selected', String(x === tab)));
    document.querySelectorAll<HTMLElement>('.panel').forEach((p) => p.classList.toggle('active', p.id === tab.dataset.panel));
  });
});

// ---------------------------------------------------------------- helpers
function esc(s: unknown): string {
  return String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]!));
}

function setProgress(box: HTMLDivElement, percent: number | undefined, text: string): void {
  box.classList.add('visible');
  if (percent !== undefined) (box.querySelector('.fill') as HTMLDivElement).style.width = `${percent}%`;
  (box.querySelector('.progress-text') as HTMLDivElement).textContent = tr(text);
  lastProgress = { el: box, text };
}
function hideProgress(box: HTMLDivElement): void {
  box.classList.remove('visible');
  (box.querySelector('.fill') as HTMLDivElement).style.width = '0';
  lastProgress = { el: box, text: '' };
}

const ICON_OK = '<svg class="result-icon" viewBox="0 0 14 14" fill="none"><circle cx="7" cy="7" r="6.25" stroke="currentColor" stroke-width="1.5"/><path d="m4.3 7.2 1.8 1.8 3.6-3.8" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg>';
const ICON_ERR = '<svg class="result-icon" viewBox="0 0 14 14" fill="none"><circle cx="7" cy="7" r="6.25" stroke="currentColor" stroke-width="1.5"/><path d="M7 3.8v4M7 10.2v.1" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/></svg>';

function detailsBlock(title: string, items: string[], open = false): string {
  if (!items.length) return '';
  return `<details${open ? ' open' : ''}><summary>${esc(title)}</summary><ul>${items.map((x) => `<li>${x}</li>`).join('')}</ul></details>`;
}

function showResult(box: HTMLDivElement, ok: boolean, head: string, sub: string, extra = ''): void {
  box.className = `result visible ${ok ? 'ok' : 'err'}`;
  box.innerHTML = `<div class="result-head">${ok ? ICON_OK : ICON_ERR}<span>${esc(head)}</span></div>${sub ? `<div class="result-sub">${esc(sub)}</div>` : ''}${extra}`;
}

// ---------------------------------------------------------------- import
function syncAutoLayoutAvailability(): void {
  autoLayout.disabled = !organizeLayers.checked;
  autoLayoutRow.classList.toggle('disabled', !organizeLayers.checked);
}
organizeLayers.addEventListener('change', syncAutoLayoutAvailability);
syncAutoLayoutAvailability();

dropZone.addEventListener('click', () => fileInput.click());
$('changeFile').addEventListener('click', () => fileInput.click());
dropZone.addEventListener('dragover', (e) => { e.preventDefault(); dropZone.classList.add('over'); });
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('over'));
dropZone.addEventListener('drop', (e) => {
  e.preventDefault();
  dropZone.classList.remove('over');
  const files = e.dataTransfer?.files;
  if (files && files.length > 0) handleFileSelect(files[0]);
});
fileInput.addEventListener('change', () => {
  const files = fileInput.files;
  if (files && files.length > 0) handleFileSelect(files[0]);
  fileInput.value = '';
});

function handleFileSelect(file: File): void {
  if (busy) return;
  if (!file.name.toLowerCase().endsWith('.pptx')) {
    lastImport = { error: t('notPptx') };
    showImport(lastImport);
    return;
  }
  selectedFile = file;
  selectedZip = null;
  selectedInfo = null;
  fileName.textContent = file.name;
  fileInfo.classList.add('visible');
  dropZone.style.display = 'none';
  importBtn.disabled = true;
  lastImport = null;
  importResult.className = 'result';
  slidesInput.value = '';
  renderFile();
  // Only the file's directory and two small XML parts are read here.
  openPackage(file).then(async (zip) => {
    const info = await inspectPackage(zip);
    if (selectedFile !== file) return;
    selectedZip = zip;
    selectedInfo = info;
    renderFile();
    validateSlides();
    importBtn.disabled = busy !== null;
  }).catch((error) => {
    if (selectedFile !== file) return;
    selectedFile = null;
    fileInfo.classList.remove('visible');
    dropZone.style.display = '';
    lastImport = { error: t('readError', { e: error instanceof Error ? error.message : String(error) }) };
    showImport(lastImport);
  });
}

function renderFile(): void {
  if (!selectedFile) return;
  const size = formatFileSize(selectedFile.size);
  fileSize.textContent = selectedInfo ? t('fileInfo', { size, n: selectedInfo.slidePaths.length }) : size;
  fileNote.textContent = selectedInfo && selectedInfo.videoAudioBytes > 2 ** 20 && !importVideos.checked
    ? t('fileSkipped', { size: formatFileSize(selectedInfo.videoAudioBytes) }) : '';
}

/** "1-5, 8" → [1,2,3,4,5,8]; empty → null (all); undefined when not understood. */
function validateSlides(): number[] | null | undefined {
  const count = selectedInfo?.slidePaths.length ?? 0;
  const range = selectedInfo ? parseSlideRange(slidesInput.value, count) : null;
  const bad = range === undefined;
  slidesInput.classList.toggle('invalid', bad);
  slidesHint.classList.toggle('err', bad);
  slidesHint.textContent = bad ? t('optSlidesBad', { n: count }) : t('optSlidesHint');
  return range;
}
slidesInput.addEventListener('input', () => { validateSlides(); });

function formatFileSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function setBusy(kind: 'import' | 'export' | null): void {
  busy = kind;
  importBtn.disabled = kind !== null || !selectedZip;
  exportBtn.disabled = kind !== null || !lastScope?.count;
  importBtn.textContent = t(kind === 'import' ? 'importing' : 'importBtn');
  cancelBtn.hidden = kind !== 'import';
  cancelBtn.disabled = false;
  cancelBtn.textContent = t('cancel');
  slidesInput.disabled = kind !== null;
  importVideos.disabled = kind !== null;
  exportBtn.textContent = t(kind === 'export' ? 'exporting' : 'exportBtn');
}

// Parts go to the plugin a few megabytes per message; the next message waits
// for the plugin's acknowledgement, so nothing piles up in transit.
const BATCH_BYTES = 8 * 1024 * 1024;
const PIECE_BYTES = 16 * 1024 * 1024;
const pendingAcks = new Map<number, () => void>();

function createSender(fileId: string) {
  let batch: Array<PackagePart & { more?: boolean }> = [];
  let batchBytes = 0;
  let seq = 0;
  let chain: Promise<void> = Promise.resolve();
  const sendBatch = async () => {
    if (!batch.length) return;
    const parts = batch;
    batch = [];
    batchBytes = 0;
    const n = ++seq;
    const ack = new Promise<void>((resolve) => {
      pendingAcks.set(n, resolve);
      setTimeout(resolve, 30000);
    });
    parent.postMessage({ pluginMessage: { type: 'import-parts', fileId, seq: n, parts } }, '*');
    await ack;
    pendingAcks.delete(n);
  };
  const add = (part: PackagePart): Promise<void> => (chain = chain.then(async () => {
    const data = part.data;
    if (data && data.length > PIECE_BYTES) {
      await sendBatch();
      for (let at = 0; at < data.length; at += PIECE_BYTES) {
        const end = Math.min(at + PIECE_BYTES, data.length);
        // slice(): a view would be cloned together with its whole buffer.
        batch = [{ path: part.path, data: data.slice(at, end), more: end < data.length }];
        await sendBatch();
      }
      return;
    }
    batch.push(part);
    batchBytes += data ? data.length : (part.text as string).length;
    if (batchBytes >= BATCH_BYTES) await sendBatch();
  }));
  return { add, flush: () => (chain = chain.then(sendBatch)) };
}

importBtn.addEventListener('click', async () => {
  if (!selectedFile || !selectedZip || busy) return;
  const slides = validateSlides();
  if (slides === undefined) { slidesInput.focus(); return; }
  cancelled = false;
  setBusy('import');
  lastImport = null;
  lastStats = null;
  lastSlides = slides;
  importResult.className = 'result';
  setProgress(importProgress, 1, 'Opening file...');
  const fileId = Date.now().toString();
  try {
    const options = {
      separateFrames: separateFrames.checked,
      preserveNames: preserveNames.checked,
      organizeLayers: organizeLayers.checked,
      autoLayout: organizeLayers.checked && autoLayout.checked,
    };
    parent.postMessage({ pluginMessage: { type: 'import-start', fileId, options } }, '*');
    const sender = createSender(fileId);
    // Only the parts the import uses are read from disk: video and audio never
    // enter memory, oversize images are downscaled here, XML travels as text.
    const stats = await slimPackage(selectedZip, {
      resize: (data, format, width, height) => resizeImage({ data, format, width, height }),
      concurrency: 4,
      slides: slides ?? undefined,
      keepVideo: importVideos.checked,
      isCancelled: () => cancelled,
      onProgress: (done, total, label) => setProgress(importProgress, 2 + Math.floor((done / Math.max(1, total)) * 13), label),
    }, sender.add);
    await sender.flush();
    if (cancelled) throw new CancelledError();
    lastStats = stats;
    const droppedMB = (stats.originalBytes - stats.slimBytes) / 2 ** 20;
    if (droppedMB > 1) console.log(`Left out ${droppedMB.toFixed(0)} MB (video/audio/unused media/other slides); downscaled ${stats.downscaled.length} images`);
    parent.postMessage({ pluginMessage: { type: 'import-end', fileId } }, '*');
  } catch (error) {
    hideProgress(importProgress);
    setBusy(null);
    parent.postMessage({ pluginMessage: { type: 'import-cancel' } }, '*');
    if (error instanceof CancelledError) {
      lastImport = { note: 'importCancelled' };
    } else {
      lastImport = { error: t('readError', { e: error instanceof Error ? error.message : String(error) }) };
    }
    showImport(lastImport);
  }
});

cancelBtn.addEventListener('click', () => {
  if (busy !== 'import') return;
  cancelled = true;
  cancelBtn.disabled = true;
  cancelBtn.textContent = t('cancelling');
  // Stops the conversion between slides when the plugin already has the file.
  parent.postMessage({ pluginMessage: { type: 'import-cancel' } }, '*');
});

// ---------------------------------------------------------------- diagnostics
// Plain facts for a bug report. No file name and no slide text.
function diagnostics(kind: 'import' | 'export', m: any): string {
  const lines = [`PPTX ⇄ Figma ${pluginVersion || '?'} · ${editorType || 'figma'} · ${navigator.userAgent}`];
  if (kind === 'import') {
    if (selectedFile && selectedInfo) {
      lines.push(`File: ${formatFileSize(selectedFile.size)}, ${selectedInfo.slidePaths.length} slides, video/audio ${formatFileSize(selectedInfo.videoAudioBytes)} in ${selectedInfo.videoAudioCount} file(s)`);
    }
    lines.push(`Slides requested: ${lastSlides ? lastSlides.join(',') : 'all'}`);
    if (m.videos) lines.push(`Videos: ${m.videos.imported} imported, ${m.videos.posters} posters`);
    lines.push(`Options: ${['importVideos', 'separateFrames', 'preserveNames', 'organizeLayers', 'autoLayout'].map((id) => `${id}=${($(id) as HTMLInputElement).checked}`).join(' ')}`);
    if (lastStats) lines.push(`Sent to plugin: ${formatFileSize(lastStats.slimBytes)}; left out ${lastStats.dropped.length} file(s); downscaled ${lastStats.downscaled.length} image(s)`);
    if (m.error) lines.push(`Error: ${m.error}`);
    else if (m.note) lines.push(`Result: ${m.note}`);
    else lines.push(`Result: ${m.slides}/${m.totalSlides ?? m.slides} slides, ${m.elements} elements, ${m.seconds ?? '?'} s${m.cancelled ? ' (cancelled)' : ''}`);
    for (const f of m.fonts || []) lines.push(`Font: ${f.requested} -> ${f.used}${f.italicLost ? ' (slanted)' : ''}`);
    for (const x of m.issues || []) lines.push(`Issue: slide ${x.slide} [${x.type}] ${x.error}${x.fallback ? ` -> ${x.fallback}` : ''}`);
  } else {
    if (m.error) lines.push(`Export error: ${m.error}`);
    else {
      const r = m.report;
      lines.push(`Export: ${r.slides} slides, ${r.shapes} shapes, ${r.pictures} pictures, ${m.seconds ?? '?'} s`);
      for (const x of r.rasterized) lines.push(`Rasterized: [${x.reason}]`);
      for (const reason of Array.from(new Set(r.dropped.map((x: any) => x.reason)))) lines.push(`Dropped: ${reason}`);
      for (const w of Array.from(new Set(r.warnings))) lines.push(`Note: ${w}`);
    }
  }
  return lines.join('\n');
}

function copyText(text: string): boolean {
  // navigator.clipboard is blocked inside plugin iframes; execCommand is not.
  const area = document.createElement('textarea');
  area.value = text;
  area.style.position = 'fixed';
  area.style.opacity = '0';
  document.body.appendChild(area);
  area.select();
  let ok = false;
  try { ok = document.execCommand('copy'); } catch { ok = false; }
  area.remove();
  return ok;
}

function addCopyButton(box: HTMLDivElement, kind: 'import' | 'export', m: any): void {
  const button = document.createElement('button');
  button.className = 'copy';
  button.textContent = t('copyDiag');
  button.addEventListener('click', () => {
    if (copyText(diagnostics(kind, m))) {
      button.textContent = t('copied');
      setTimeout(() => { button.textContent = t('copyDiag'); }, 1500);
    }
  });
  box.appendChild(button);
}

function showImport(m: any): void {
  if (m.note) { showResult(importResult, true, t(m.note), ''); return; }
  if (m.error) { showResult(importResult, false, t('importFailed'), tr(m.error)); addCopyButton(importResult, 'import', m); return; }
  const fonts = (m.fonts || []) as Array<{ requested: string; used: string; italicLost: boolean }>;
  const list = (m.issues || []) as Array<{ slide: number; name: string; type: string; error: string; fallback?: string }>;
  const fontItems = fonts.map((x) => `<b>${esc(x.requested)}</b> → ${esc(x.used)}${x.italicLost ? ` · ${esc(t('slanted'))}` : ''}`);
  const issueItems = list.slice(0, 30).map((x) => `<b>${esc(t('slide', { n: x.slide }))} · ${esc(x.name)}</b> — ${esc(x.fallback ? tr(x.fallback) : t('issueSkipped'))} <span>(${esc(x.error)})</span>`);
  if (list.length > 30) issueItems.push(esc(t('issueMore', { n: list.length - 30 })));
  const head = m.cancelled ? t('importPartial', { slides: m.slides, total: m.totalSlides })
    : m.slides !== undefined ? t('importDone', { slides: m.slides, elements: m.elements, seconds: m.seconds ?? 0 }) : m.message;
  const v = m.videos as { imported: number; posters: number } | undefined;
  showResult(importResult, true, head, v && v.imported + v.posters ? t('videosLine', v) : '',
    detailsBlock(t('fontsTitle', { n: fonts.length }), fontItems) + detailsBlock(t('issuesTitle', { n: list.length }), issueItems, true));
  addCopyButton(importResult, 'import', m);
}

// ---------------------------------------------------------------- export
function renderScope(): void {
  const count = $('scopeCount'), text = $('scopeText'), hint = $('scopeHint');
  if (!lastScope) { count.textContent = '–'; text.textContent = ''; hint.textContent = ''; return; }
  const { count: n, selected } = lastScope;
  count.textContent = String(n);
  text.textContent = !n ? t('scopeNone') : selected ? t('scopeSelected', { n }) : t('scopeAll', { n });
  hint.textContent = n && !selected ? t('scopeAllHint') : '';
  if (!busy) exportBtn.disabled = !n;
}

exportBtn.addEventListener('click', () => {
  if (busy) return;
  setBusy('export');
  lastExport = null;
  exportResult.className = 'result';
  setProgress(exportProgress, 5, 'Collecting frames...');
  parent.postMessage({ pluginMessage: { type: 'export-pptx' } }, '*');
});

function downloadBytes(data: Uint8Array, name: string): void {
  const blob = new Blob([data as Uint8Array<ArrayBuffer>], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}

function showExport(m: any): void {
  if (m.error) { showResult(exportResult, false, t('exportFailed'), tr(m.error)); addCopyButton(exportResult, 'export', m); return; }
  const r = m.report;
  const raster = r.rasterized.map((x: any) => `<b>${esc(x.name)}</b> — ${esc(x.reason)}`);
  const dropped = (Array.from(new Set(r.dropped.map((x: any) => x.reason))) as string[]).map(esc);
  const notes = (Array.from(new Set(r.warnings)) as string[]).slice(0, 12).map(esc);
  showResult(exportResult, true, t('exportDone', { slides: r.slides, shapes: r.shapes, pictures: r.pictures }), t('exportSaved', { file: m.fileName }),
    detailsBlock(t('rasterTitle', { n: raster.length }), raster) + detailsBlock(t('droppedTitle', { n: r.dropped.length }), dropped) + detailsBlock(t('notesTitle'), notes));
  addCopyButton(exportResult, 'export', m);
}

// ---------------------------------------------------------------- messages
window.onmessage = (event) => {
  const message = event.data.pluginMessage;
  if (!message) return;
  switch (message.type) {
    case 'init':
      pluginVersion = message.version || '';
      editorType = message.editor || '';
      $('version').textContent = pluginVersion ? `v${pluginVersion}` : '';
      switchLang(message.lang === 'zh' ? 'zh' : 'en');
      break;
    case 'import-ack':
      pendingAcks.get(message.seq)?.();
      break;
    case 'resize-image':
      resizeImage(message).then((data) => {
        parent.postMessage({ pluginMessage: { type: 'resize-image-result', id: message.id, data } }, '*');
      });
      break;
    case 'export-scope':
      lastScope = { count: message.count ?? 0, selected: !!message.selected };
      renderScope();
      break;
    case 'progress':
      setProgress(busy === 'export' ? exportProgress : importProgress, message.percent, message.text);
      break;
    case 'export-result': {
      hideProgress(exportProgress);
      setBusy(null);
      downloadBytes(new Uint8Array(message.data), message.fileName);
      lastExport = { report: message.report, fileName: message.fileName, seconds: message.seconds };
      showExport(lastExport);
      break;
    }
    case 'export-error':
      hideProgress(exportProgress);
      setBusy(null);
      lastExport = { error: message.detail ?? message.message };
      showExport(lastExport);
      break;
    case 'success':
      hideProgress(importProgress);
      setBusy(null);
      lastImport = message;
      showImport(message);
      break;
    case 'error':
      hideProgress(importProgress);
      setBusy(null);
      lastImport = { error: message.detail ?? message.message };
      showImport(lastImport);
      break;
  }
};

render();

// Downscale an image the plugin found too large for Figma (over 4096 px).
// JPEGs stay JPEG; PNGs and GIFs become PNG (keeps transparency; a GIF that
// big loses its animation, but Figma would not accept it at all otherwise).
async function resizeImage(msg: { data: Uint8Array; format: string; width: number; height: number }): Promise<Uint8Array | null> {
  try {
    const type = msg.format === 'jpeg' ? 'image/jpeg' : 'image/png';
    const source = await createImageBitmap(new Blob([new Uint8Array(msg.data)], { type: `image/${msg.format}` }));
    const canvas = document.createElement('canvas');
    canvas.width = msg.width;
    canvas.height = msg.height;
    const ctx = canvas.getContext('2d');
    if (!ctx) return null;
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(source, 0, 0, msg.width, msg.height);
    source.close();
    const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, type, 0.92));
    return blob ? new Uint8Array(await blob.arrayBuffer()) : null;
  } catch (error) {
    console.error('Image downscale failed:', error);
    return null;
  }
}
