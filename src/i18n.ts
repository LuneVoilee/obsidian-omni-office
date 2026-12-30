import { moment } from "obsidian";
import type { LanguagePref } from "./settings";

type Args = Array<string | number>;
type Entry = string | ((...args: Args) => string);

let languagePref: LanguagePref = "auto";

/** Store the current language preference without retaining any plugin closure. */
export function configureI18n(pref: LanguagePref): void {
  languagePref = pref;
}

export function setI18nLanguage(pref: LanguagePref): void {
  languagePref = pref;
}

export function getCurrentLanguage(): "zh" | "en" {
  const current = languagePref;
  if (current === "zh" || current === "en") return current;
  try {
    return moment.locale().toLowerCase().startsWith("zh") ? "zh" : "en";
  } catch {
    return "zh";
  }
}

/** Replace placeholders like {0}, {1} inside a translated string. */
function fmt(template: string, args: Args): string {
  return template.replace(/\{(\d+)\}/g, (m, idx) => {
    const value = args[Number(idx)];
    return value === undefined ? m : String(value);
  });
}

const en: Record<string, Entry> = {
  // General
  groupGeneral: "General & language",
  langName: "Interface language",
  langDesc: "Language used for Omni Office settings, notices and embed chrome.",
  langAuto: "Follow Obsidian",
  langZh: "简体中文",
  langEn: "English",

  // Appearance
  groupAppearance: "Appearance & skins",
  tabSkinName: "Tab editor skin",
  tabSkinDesc: "Visual preset for full-tab editors (DOCX / XLSX / PPTX / PDF).",
  embedSkinName: "Inline embed skin",
  embedSkinDesc: "Visual preset for ![[...]] embeds inside notes.",
  skinOfficeNative: "Office native (desktop office look)",
  skinObsidianNative: "Follow Obsidian theme",
  skinCompactFlat: "Compact flat (note-friendly)",
  defaultPaperName: "Default paper mode",
  defaultPaperDesc: "Paper background used by editors and embeds. PDF additionally supports sepia.",
  paperLight: "Light",
  paperDark: "Dark",
  paperSepia: "Sepia",
  groupTable: "Table style (editors + embeds)",
  tableStyleName: "Grid / border style",
  tableStyleDesc: "spreadsheet: full grid · horizontal: row rules only · minimal: three-line table.",
  tableStyleSpreadsheet: "Spreadsheet grid",
  tableStyleHorizontal: "Horizontal rules",
  tableStyleMinimal: "Minimal (three-line)",
  tableStripesName: "Zebra stripes",
  tableStripesDesc: "Only affects cells without an explicit source fill.",
  stripesOn: "On",
  stripesOff: "Off",
  densityName: "Cell density",
  densityDesc: "Comfortable or compact padding inside table cells.",
  densityComfortable: "Comfortable",
  densityCompact: "Compact",
  radiusName: "Table corner / frame",
  radiusDesc: "Corner radius and outer frame treatment of tables.",
  radiusDefault: "Default",
  radiusRounded: "Rounded card",
  radiusFlat: "Flat (no shadow)",
  radiusSquare: "Square",
  cellOverrideName: "Cell fill color policy",
  cellOverrideDesc: "preserve keeps source fills; theme hides source fills and fonts for one-click theme blending (never modifies the file).",
  overridePreserve: "Preserve source colors",
  overrideTheme: "Blend with theme (hide source fills)",
  cellOverrideThemeNotice: "Theme blending hides original cell colors visually only — your workbook data is not modified.",
  cellOverrideThemeHint: "Source colors hidden",

  // Embeds
  groupEmbeds: "Inline embeds ![[...]]",
  embedDocxName: "Embed DOCX",
  embedSheetName: "Embed XLSX / CSV / TSV",
  embedPptxName: "Embed PPTX",
  embedPdfName: "Embed PDF",
  embedFormatDesc: "Render inline ![[...]] previews for this format (disabled/failed embeds degrade to an info card).",
  showHeaderName: "Show embed header bar",
  showHeaderDesc: "Filename, fragment badge and open actions above each embed.",
  embedMaxHeightName: "Embed max height (px)",
  embedMaxHeightDesc: "Embeds taller than this scroll internally.",
  maxRowsName: "Embed table row limit",
  maxRowsDesc: "Read-only embed grid renders at most this many rows before showing an open-in-tab hint.",
  maxColsName: "Embed table column limit",
  maxColsDesc: "Read-only embed grid renders at most this many columns.",

  // Formats & PDF
  groupFormats: "File ownership & PDF",
  pdfOwnedName: "Open PDF with Omni Office",
  pdfOwnedDesc: "On: Omni Office opens .pdf tabs (annotations & color schemes). Off: hand .pdf back to Obsidian's native reader. Reload Obsidian if the switch does not take effect immediately.",
  pdfAutoSaveName: "PDF auto-save",
  pdfAutoSaveDesc: "Automatically save PDF annotations and color schemes.",
  pdfDefaultProfileName: "Default PDF color scheme",
  pdfDefaultProfileDesc: "Color scheme and semantic tags used for newly opened PDFs.",
  pdfCmapUrlName: "PDF CMap source URL",
  pdfCmapUrlDesc: "Common CJK CMaps are bundled for offline use. Less common encodings fall back to this URL (directory ending with /). Leave empty or enter off to stay strictly offline (no network requests).",
  pdfProfilesHint: "Per-PDF color schemes and custom profiles can still be managed from the PDF toolbar's color scheme dialog.",

  // PPTX
  groupPptx: "Presentations (.pptx)",
  pptxViewModeName: "Default view mode",
  pptxViewModeDesc: "Single slide, continuous scroll or slide sorter grid.",
  pptxModeSingle: "Single slide",
  pptxModeScroll: "Continuous scroll",
  pptxModeGrid: "Slide sorter grid",
  pptxTransitionName: "Default transition effect",
  pptxTransitionDesc: "Auto reads the transition from the presentation file.",
  pptxTransitionAuto: "Auto (from presentation)",
  pptxTransitionFade: "Fade",
  pptxTransitionPush: "Push",
  pptxTransitionWipe: "Wipe",
  pptxTransitionZoom: "Zoom",
  pptxTransitionFlip: "3D flip",
  pptxTransitionCut: "Cut (instant)",
  pptxSpeedName: "Transition speed",
  pptxSpeedDesc: "Duration of slide transitions.",
  pptxSpeedFast: "Fast (250 ms)",
  pptxSpeedMedium: "Medium (500 ms)",
  pptxSpeedSlow: "Slow (800 ms)",
  pptxBadgeName: "Show slide number badge",
  pptxBadgeDesc: "Overlay the slide number on slides in the tab editor.",

  // Commands
  cmdOpenInOmni: "Open current file in Omni Office",
  menuOpenInOmni: "Open in Omni Office",
  cmdPptxSlideshow: "PPTX: Start fullscreen slideshow",
  cmdPptxNext: "PPTX: Next slide",
  cmdPptxPrev: "PPTX: Previous slide",
  cmdPptxToggleNotes: "PPTX: Toggle speaker notes",
  cmdPptxToggleSidebar: "PPTX: Toggle slide thumbnails",
  cmdPptxExportMd: "PPTX: Export presentation to Markdown",
  cmdPptxCopyLink: "PPTX: Copy deep link to current slide",
  cmdPdfExport: "PDF: Export annotations to Markdown",
  cmdPdfColorScheme: "PDF: Customize color scheme & tags",
  cmdPdfCopyLink: "PDF: Copy Obsidian deep link to current page",
  cmdPdfSave: "PDF: Save changes",
  cmdPdfRotate: "PDF: Rotate current page 90° clockwise",

  // Notices
  noticeOpenFailed: "Cannot open .{0} in Omni Office.",
  noticePdfRestored: "PDF tabs are now handled by Obsidian's native reader. Reload Obsidian if old tabs still open in Omni Office.",
  noticePdfOwned: "Omni Office now handles .pdf tabs. Reload Obsidian if .pdf still opens in the native reader.",
  noticeExtensionConflict: "Omni Office could not claim these file types because another plugin already owns them: {0}. Disable the matching formats in the other plugin (for example Any Viewer) or uninstall it, then reload Obsidian.",
  noticeEmbedConflict: "Another plugin is already rendering one or more inline embeds on this page; Omni Office stopped taking them over to avoid a loop. Check your other preview plugins if embeds look inconsistent.",
  noticePdfCmapFallback: "PDF CMap tables could not be loaded; rendered with embedded fonts only. Some CJK text extraction may be incomplete.",
  noticeRenderFailed: "Failed to preview {0}.",
  noticeFileTooLarge: "{0} is large ({1}); open it in a tab for smooth editing.",
  noticeRedirectToTab: "Opening full file in a tab...",

  // Embed chrome / cards
  embedLoading: "Loading preview...",
  embedOpenInTab: "Open in tab",
  embedOpenExternally: "Open with default app",
  embedTruncated: "Showing first {0} rows × {1} columns of {2} rows × {3} columns.",
  embedOpenFullTable: "Open full table in tab",
  embedPreviewDisabled: "Inline preview is disabled for .{0} in Omni Office settings.",
  embedTooLarge: "File is too large for inline preview ({0}).",
  embedParseFailed: "Could not preview this file: {0}",
  embedFileCardTitle: "Office file",
  embedFileCardOpenTab: "Open in Omni Office tab",
  embedFileCardOpenExternal: "Open with system app",
  embedPrevPage: "Previous",
  embedNextPage: "Next",
  embedPageCounter: "{0} / {1}",
  embedPdfOfflineNote: "CMap fetch failed",
  embedPdfLoading: "Rendering PDF page...",
  embedSheetNoData: "This sheet has no data in the requested range.",
  embedSheetMissing: "Sheet “{0}” was not found; showing “{1}” instead.",
  embedSlideMissing: "Slide not found",
  embedBadgePage: "p.{0}",
  embedBadgePages: "p.{0}–{1}",
  embedBadgeSlide: "slide {0}",
  embedBadgeSlides: "slides {0}–{1}",
  embedBadgeHeading: "§ {0}",
  embedBadgeSheet: "{0}",
  embedBadgeRange: "{0}{1}",
  embedBadgeRows: "rows {0}–{1}",

  // Appearance menu
  appearanceMenuTitle: "Appearance",
  appearanceMenuButton: "Appearance & table style",
  appearanceSectionSkin: "Skin",
  appearanceSectionPaper: "Paper",
  appearanceSectionTable: "Table style",
  appearanceSectionStripes: "Zebra stripes",
  appearanceSectionDensity: "Density",
  appearanceSectionRadius: "Corner / frame",
  appearanceSectionOverride: "Cell colors",
  appearanceFollowed: "Follows Omni Office settings",

  // Document titles
  viewDocx: "Document",
  viewSheet: "Spreadsheet",
  viewPptx: "Presentation",
  viewPdf: "PDF",
};

const zh: Record<string, Entry> = {
  groupGeneral: "通用与语言",
  langName: "界面语言",
  langDesc: "Omni Office 设置页、通知与内嵌顶栏使用的语言。",
  langAuto: "跟随 Obsidian",
  langZh: "简体中文",
  langEn: "English",

  groupAppearance: "外观与皮肤",
  tabSkinName: "标签页编辑器皮肤",
  tabSkinDesc: "独立标签页编辑器（DOCX / XLSX / PPTX / PDF）的视觉预设。",
  embedSkinName: "内嵌预览皮肤",
  embedSkinDesc: "笔记内 ![[...]] 内嵌卡片的视觉预设。",
  skinOfficeNative: "Office 原生（传统桌面办公风）",
  skinObsidianNative: "跟随 Obsidian 主题",
  skinCompactFlat: "紧凑扁平（适合笔记内阅读）",
  defaultPaperName: "默认纸张模式",
  defaultPaperDesc: "编辑器与内嵌使用的纸张底色；PDF 额外支持护眼米色。",
  paperLight: "浅色",
  paperDark: "深色",
  paperSepia: "护眼米色",
  groupTable: "表格样式（编辑器与内嵌共享）",
  tableStyleName: "网格 / 边框风格",
  tableStyleDesc: "spreadsheet：横竖全网格；horizontal：仅横线；minimal：极简三线表。",
  tableStyleSpreadsheet: "经典表格网格",
  tableStyleHorizontal: "仅横线（笔记表风）",
  tableStyleMinimal: "极简三线表",
  tableStripesName: "斑马纹",
  tableStripesDesc: "只作用于未设置源填色的单元格，不覆盖原表配色。",
  stripesOn: "开启",
  stripesOff: "关闭",
  densityName: "单元格密度",
  densityDesc: "表格单元格的内边距松紧。",
  densityComfortable: "舒适",
  densityCompact: "紧凑",
  radiusName: "圆角与外框",
  radiusDesc: "表格外框圆角与卡片边框风格。",
  radiusDefault: "默认",
  radiusRounded: "圆角卡片",
  radiusFlat: "扁平（无阴影）",
  radiusSquare: "直角",
  cellOverrideName: "单元格填色策略",
  cellOverrideDesc: "preserve 保留原表填色（适合编辑）；theme 一键主题融合，临时隐藏源表填色与字色（不会修改文件）。",
  overridePreserve: "保留原表颜色",
  overrideTheme: "主题融合（隐藏源表配色）",
  cellOverrideThemeNotice: "主题融合只会在视觉上隐藏原表单元格配色，不会修改工作簿数据。",
  cellOverrideThemeHint: "已隐藏源色",

  groupEmbeds: "内嵌预览 ![[...]]",
  embedDocxName: "内嵌 DOCX",
  embedSheetName: "内嵌 XLSX / CSV / TSV",
  embedPptxName: "内嵌 PPTX",
  embedPdfName: "内嵌 PDF",
  embedFormatDesc: "是否为该格式渲染 ![[...]] 只读预览（关闭、文件过大或解析失败时降级为 Office 文件信息卡片）。",
  showHeaderName: "显示内嵌顶栏",
  showHeaderDesc: "在嵌入内容上方显示文件名、片段标记与打开按钮。",
  embedMaxHeightName: "内嵌默认最大高度（px）",
  embedMaxHeightDesc: "嵌入内容超过该高度时在卡片内部滚动。",
  maxRowsName: "内嵌表格行数上限",
  maxRowsDesc: "只读表格最多渲染的行数，超出时提示并提供“在标签页打开完整表格”。",
  maxColsName: "内嵌表格列数上限",
  maxColsDesc: "只读表格最多渲染的列数。",

  groupFormats: "格式接管与 PDF",
  pdfOwnedName: "由 Omni Office 打开 PDF",
  pdfOwnedDesc: "开启：由 Omni Office 接管 .pdf 标签页（批注与配色）；关闭：交回 Obsidian 原生 PDF 阅读器。若切换后未立即生效，请重载 Obsidian。",
  pdfAutoSaveName: "PDF 自动保存",
  pdfAutoSaveDesc: "自动保存 PDF 批注与配色方案的修改。",
  pdfDefaultProfileName: "默认 PDF 批注配色档",
  pdfDefaultProfileDesc: "新打开 PDF 时使用的批注配色与语义标签。",
  pdfCmapUrlName: "PDF CMap 资源地址",
  pdfCmapUrlDesc: "常用中日韩 CMap 已内置于插件离线可用；较少见编码回退到此地址（以 / 结尾）。留空或填写 off 表示严格离线（不发起网络请求）。",
  pdfProfilesHint: "单个 PDF 的配色与自定义配色档仍可在 PDF 工具栏的配色方案对话框中管理。",

  groupPptx: "演示文稿（.pptx）",
  pptxViewModeName: "默认视图模式",
  pptxViewModeDesc: "单页、连续滚动或幻灯片浏览网格。",
  pptxModeSingle: "单页",
  pptxModeScroll: "连续滚动",
  pptxModeGrid: "幻灯片浏览",
  pptxTransitionName: "默认切换动画",
  pptxTransitionDesc: "自动：读取演示文稿文件内的切换效果。",
  pptxTransitionAuto: "自动（读取文件）",
  pptxTransitionFade: "淡入淡出",
  pptxTransitionPush: "推入",
  pptxTransitionWipe: "擦除",
  pptxTransitionZoom: "缩放",
  pptxTransitionFlip: "3D 翻转",
  pptxTransitionCut: "直接切换",
  pptxSpeedName: "切换速度",
  pptxSpeedDesc: "幻灯片切换动画时长。",
  pptxSpeedFast: "快（250 ms）",
  pptxSpeedMedium: "中（500 ms）",
  pptxSpeedSlow: "慢（800 ms）",
  pptxBadgeName: "显示页码徽标",
  pptxBadgeDesc: "在标签页编辑器中显示幻灯片页码。",

  cmdOpenInOmni: "在 Omni Office 中打开当前文件",
  menuOpenInOmni: "在 Omni Office 中打开",
  cmdPptxSlideshow: "PPTX：开始全屏放映",
  cmdPptxNext: "PPTX：下一页",
  cmdPptxPrev: "PPTX：上一页",
  cmdPptxToggleNotes: "PPTX：切换演讲者备注",
  cmdPptxToggleSidebar: "PPTX：切换幻灯片缩略图",
  cmdPptxExportMd: "PPTX：导出为 Markdown 笔记",
  cmdPptxCopyLink: "PPTX：复制当前页深链接",
  cmdPdfExport: "PDF：导出批注为 Markdown 笔记",
  cmdPdfColorScheme: "PDF：自定义配色方案与标签",
  cmdPdfCopyLink: "PDF：复制当前页 Obsidian 深链接",
  cmdPdfSave: "PDF：保存修改",
  cmdPdfRotate: "PDF：顺时针旋转当前页 90°",

  noticeOpenFailed: "无法在 Omni Office 中打开 .{0} 文件。",
  noticePdfRestored: "PDF 标签页已交回 Obsidian 原生阅读器。若旧标签页仍由 Omni Office 打开，请重载 Obsidian。",
  noticePdfOwned: "Omni Office 已接管 .pdf 标签页。若仍由原生阅读器打开，请重载 Obsidian。",
  noticeExtensionConflict: "以下扩展名已被其他插件占用，Omni Office 未能接管：{0}。请在冲突插件（如 Any Viewer）设置中关闭对应格式或卸载它，然后重载 Obsidian。",
  noticeEmbedConflict: "检测到其他插件正在渲染本页部分内嵌内容，Omni Office 已停止抢占以避免循环。若预览显示异常，请检查其他预览插件。",
  noticePdfCmapFallback: "PDF CMap 字体映射加载失败，已改用内嵌字体渲染；部分中文文本提取可能不完整。",
  noticeRenderFailed: "无法预览 {0}。",
  noticeFileTooLarge: "{0} 文件较大（{1}），建议在标签页中打开以获得流畅编辑体验。",
  noticeRedirectToTab: "正在标签页中打开完整文件…",

  embedLoading: "正在加载预览…",
  embedOpenInTab: "在标签页打开",
  embedOpenExternally: "用系统默认应用打开",
  embedTruncated: "仅显示前 {0} 行 × {1} 列（共 {2} 行 × {3} 列）。",
  embedOpenFullTable: "在标签页打开完整表格",
  embedPreviewDisabled: "已在 Omni Office 设置中关闭 .{0} 的内嵌预览。",
  embedTooLarge: "文件过大，无法内嵌预览（{0}）。",
  embedParseFailed: "无法预览该文件：{0}",
  embedFileCardTitle: "Office 文件",
  embedFileCardOpenTab: "在 Omni Office 标签页打开",
  embedFileCardOpenExternal: "用系统默认应用打开",
  embedPrevPage: "上一页",
  embedNextPage: "下一页",
  embedPageCounter: "{0} / {1}",
  embedPdfOfflineNote: "CMap 加载失败",
  embedPdfLoading: "正在渲染 PDF 页面…",
  embedSheetNoData: "所选范围内没有数据。",
  embedSheetMissing: "未找到工作表“{0}”，已改为显示“{1}”。",
  embedSlideMissing: "找不到该页幻灯片",
  embedBadgePage: "第 {0} 页",
  embedBadgePages: "第 {0}–{1} 页",
  embedBadgeSlide: "第 {0} 页幻灯片",
  embedBadgeSlides: "第 {0}–{1} 页幻灯片",
  embedBadgeHeading: "§ {0}",
  embedBadgeSheet: "{0}",
  embedBadgeRange: "{0}{1}",
  embedBadgeRows: "第 {0}–{1} 行",

  appearanceMenuTitle: "外观",
  appearanceMenuButton: "外观与表格样式",
  appearanceSectionSkin: "皮肤",
  appearanceSectionPaper: "纸张",
  appearanceSectionTable: "表格风格",
  appearanceSectionStripes: "斑马纹",
  appearanceSectionDensity: "密度",
  appearanceSectionRadius: "圆角 / 外框",
  appearanceSectionOverride: "单元格配色",
  appearanceFollowed: "跟随 Omni Office 设置",

  viewDocx: "文档",
  viewSheet: "表格",
  viewPptx: "演示文稿",
  viewPdf: "PDF",
};

export type I18nKey = keyof typeof en;

export function t(key: string, ...args: Args): string {
  const dict = getCurrentLanguage() === "zh" ? zh : en;
  const entry = dict[key] ?? en[key];
  if (entry === undefined) return key;
  if (typeof entry === "function") return entry(...args);
  return args.length ? fmt(entry, args) : entry;
}
