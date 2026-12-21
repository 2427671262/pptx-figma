/**
 * Interface strings, English (default) and Chinese.
 *
 * Static text in ui.html carries data-i18n="key" (textContent) or
 * data-i18n-title="key" (tooltip). Progress lines come from the plugin in
 * English and are translated by pattern, so the plugin code stays English-only.
 */

export type Lang = 'en' | 'zh';

const en = {
  subtitle: 'PowerPoint ⇄ editable Figma layers',
  tabImport: 'Import',
  tabExport: 'Export',
  dropTitle: 'Drop a .pptx file here',
  dropHint: 'or click to browse · large decks are fine',
  change: 'Change',
  optionsTitle: 'Options',
  optSeparate: 'One frame per slide',
  optSeparateHint: 'Each slide becomes its own top-level frame.',
  optNames: 'Keep PowerPoint layer names',
  optNamesHint: 'Use the names from the Selection Pane.',
  optOrganize: 'Organize layers',
  optOrganizeHint: 'Group cards with their contents and name layers from their text.',
  optAutoLayout: 'Auto Layout in cards',
  optAutoLayoutHint: 'Cards reflow when edited. Spacing can shift by up to 3 px; cards that would move more keep exact positions.',
  optVideos: 'Import videos',
  optVideosHint: 'As playable video fills (needs a paid Figma plan; mp4/mov/webm up to 100 MB). Off: poster frames only, much faster.',
  videosLine: 'Videos: {imported} imported, {posters} as poster frames',
  optSlides: 'Slides to import',
  optSlidesHint: 'Leave empty for all, or type a range such as 1-5, 8.',
  optSlidesAll: 'All',
  optSlidesBad: 'Not a valid range. Example: 1-5, 8 (this deck has {n} slides).',
  fileInfo: '{size} · {n} slide(s)',
  fileSkipped: '{size} of video/audio is not imported',
  cancel: 'Cancel',
  cancelling: 'Cancelling…',
  importCancelled: 'Import cancelled',
  importPartial: 'Stopped: {slides} of {total} slide(s) imported',
  copyDiag: 'Copy diagnostics',
  copied: 'Copied',
  importBtn: 'Import to Figma',
  importing: 'Importing…',
  exportTitle: 'Figma → PowerPoint',
  exportIntro: 'Each frame becomes one slide. Groups, masks, gradients, shadows, corner radius and text stay editable where PowerPoint supports them.',
  exportBtn: 'Export to .pptx',
  exporting: 'Exporting…',
  scopeNone: 'No frames on this page',
  scopeSelected: '{n} selected frame(s) → {n} slide(s)',
  scopeAll: 'All {n} frame(s) on this page → {n} slide(s)',
  scopeAllHint: 'Select frames to export only those.',
  notPptx: 'Please choose a .pptx file.',
  readError: 'Could not read the file: {e}',
  importDone: 'Imported {slides} slide(s), {elements} elements in {seconds}s',
  importFailed: 'Import failed',
  exportDone: 'Exported {slides} slide(s) · {shapes} shapes · {pictures} pictures',
  exportSaved: 'Saved as {file}',
  exportFailed: 'Export failed',
  fontsTitle: 'Fonts not installed ({n}) — substituted',
  slanted: 'slanted to look italic',
  issuesTitle: 'Need attention ({n})',
  issueSkipped: 'skipped',
  issueMore: '… and {n} more (see the plugin console)',
  rasterTitle: 'Rendered as pictures ({n})',
  droppedTitle: 'Not supported by PowerPoint ({n})',
  notesTitle: 'Notes',
  slide: 'Slide {n}',
  langLabel: '中文',
  langTitle: '切换到中文',
};

type Key = keyof typeof en;

const zh: Record<Key, string> = {
  subtitle: 'PowerPoint ⇄ 可编辑的 Figma 图层',
  tabImport: '导入',
  tabExport: '导出',
  dropTitle: '把 .pptx 文件拖到这里',
  dropHint: '或点击选择文件 · 大文件也可以',
  change: '更换',
  optionsTitle: '选项',
  optSeparate: '每页一个画框',
  optSeparateHint: '每张幻灯片生成一个独立的顶层画框。',
  optNames: '保留 PPT 图层名',
  optNamesHint: '使用 PPT 选择窗格里的名称。',
  optOrganize: '整理图层',
  optOrganizeHint: '把卡片和其中的内容编组，并用文字给图层命名。',
  optAutoLayout: '卡片使用自动布局',
  optAutoLayoutHint: '编辑时卡片自动重排。间距可能偏差 3 px 以内；偏差更大的卡片保持原位。',
  optVideos: '导入视频',
  optVideosHint: '作为可播放的视频填充（需要 Figma 付费版；mp4/mov/webm，单个不超过 100 MB）。关闭时只导入封面图，速度快很多。',
  videosLine: '视频：{imported} 个已导入，{posters} 个仅封面图',
  optSlides: '导入哪些页',
  optSlidesHint: '留空导入全部，或填写范围，例如 1-5, 8。',
  optSlidesAll: '全部',
  optSlidesBad: '范围格式不对。示例：1-5, 8（本文件共 {n} 页）。',
  fileInfo: '{size} · {n} 页',
  fileSkipped: '其中 {size} 视频/音频不会导入',
  cancel: '取消',
  cancelling: '正在取消…',
  importCancelled: '已取消导入',
  importPartial: '已停止：导入了 {total} 页中的 {slides} 页',
  copyDiag: '复制诊断信息',
  copied: '已复制',
  importBtn: '导入到 Figma',
  importing: '正在导入…',
  exportTitle: 'Figma → PowerPoint',
  exportIntro: '每个画框导出为一页幻灯片。编组、蒙版、渐变、投影、圆角和文字在 PPT 支持的范围内保持可编辑。',
  exportBtn: '导出 .pptx',
  exporting: '正在导出…',
  scopeNone: '当前页面没有画框',
  scopeSelected: '已选 {n} 个画框 → {n} 页幻灯片',
  scopeAll: '当前页面全部 {n} 个画框 → {n} 页幻灯片',
  scopeAllHint: '选中画框即可只导出这些。',
  notPptx: '请选择 .pptx 文件。',
  readError: '无法读取文件：{e}',
  importDone: '已导入 {slides} 页，共 {elements} 个元素，用时 {seconds} 秒',
  importFailed: '导入失败',
  exportDone: '已导出 {slides} 页 · {shapes} 个形状 · {pictures} 张图片',
  exportSaved: '已保存为 {file}',
  exportFailed: '导出失败',
  fontsTitle: '未安装的字体（{n}）— 已替换',
  slanted: '已倾斜模拟斜体',
  issuesTitle: '需要注意（{n}）',
  issueSkipped: '已跳过',
  issueMore: '… 另有 {n} 项（见插件控制台）',
  rasterTitle: '转为图片（{n}）',
  droppedTitle: 'PowerPoint 不支持（{n}）',
  notesTitle: '说明',
  slide: '第 {n} 页',
  langLabel: 'EN',
  langTitle: 'Switch to English',
};

const tables: Record<Lang, Record<Key, string>> = { en, zh };

let lang: Lang = 'en';
export function getLang(): Lang { return lang; }
export function setLang(l: Lang): void { lang = l; }

export function t(key: Key, vars: Record<string, string | number> = {}): string {
  const s = tables[lang][key] ?? en[key];
  return s.replace(/\{(\w+)\}/g, (_, k) => (k in vars ? String(vars[k]) : `{${k}}`));
}

/** Translate the static text of the page (elements marked with data-i18n). */
export function applyStatic(root: ParentNode = document): void {
  root.querySelectorAll<HTMLElement>('[data-i18n]').forEach((el) => { el.textContent = t(el.dataset.i18n as Key); });
  root.querySelectorAll<HTMLInputElement>('[data-i18n-placeholder]').forEach((el) => { el.placeholder = t(el.dataset.i18nPlaceholder as Key); });
  root.querySelectorAll<HTMLElement>('[data-i18n-title]').forEach((el) => { el.title = t(el.dataset.i18nTitle as Key); });
  document.documentElement.lang = lang === 'zh' ? 'zh-CN' : 'en';
}

// Progress / error lines sent by the plugin in English.
const ZH_PATTERNS: Array<[RegExp, string]> = [
  [/^Reading file\.\.\.$/, '正在读取文件…'],
  [/^Preparing file\.\.\.$/, '正在准备文件…'],
  [/^Collecting frames\.\.\.$/, '正在收集画框…'],
  [/^Receiving file \((.+)\)\.\.\.$/, '正在接收文件（$1）…'],
  [/^Received chunk (\d+)\/(\d+)\.\.\.$/, '已接收 $1/$2 块…'],
  [/^Sending (\d+)\/(\d+) MB\.\.\.$/, '正在发送 $1/$2 MB…'],
  [/^Assembling file\.\.\.$/, '正在合并文件…'],
  [/^Read (\d+)\/(\d+) images$/, '已读取 $1/$2 张图片'],
  [/^Opening file\.\.\.$/, '正在打开文件…'],
  [/^Downscaling (.+?) \((.+)\)(\.\.\.)?$/, '正在缩小 $1（$2）…'],
  [/^Parsing PowerPoint file\.\.\.$/, '正在解析 PowerPoint 文件…'],
  [/^Found (\d+) slide\(s\)\. Creating Figma elements\.\.\.$/, '共 $1 页，正在创建 Figma 图层…'],
  [/^Converting slide (\d+)\/(\d+)\.\.\.$/, '正在转换第 $1/$2 页…'],
  [/^Import complete!$/, '导入完成！'],
  [/^Exporting slide (\d+)\/(\d+): (.*)$/, '正在导出第 $1/$2 页：$3'],
  [/^Packaging \.pptx\.\.\.$/, '正在打包 .pptx…'],
  [/^drawn without arrowheads$/, '已画为无箭头直线'],
  [/^poster frame only$/, '仅导入封面图'],
  [/^drawn as a rectangle$/, '已画为矩形'],
  [/^Select one or more frames \(one per slide\) to export\.$/, '请选择要导出的画框（每个画框一页）。'],
];

export function tr(text: string): string {
  if (lang !== 'zh') return text;
  for (const [re, out] of ZH_PATTERNS) if (re.test(text)) return text.replace(re, out);
  return text;
}
