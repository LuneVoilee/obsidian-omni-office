import { moment } from "obsidian";

const en = {
  settingsRoutingHeading: "Default app for file types",
  settingsRoutingDesc: "Choose which view opens when double-clicking a file in the file explorer. Inline embeds in notes (for example ![[file.docx]]) always use Any Viewer. Right-click a file or use the command palette to open it in the other view at any time. Changes apply immediately.",
  handlerOfficeEditor: "Office Suite editor (edit)",
  handlerOfficePdf: "Office Suite PDF (annotate & color schemes)",
  handlerAnyViewer: "Any Viewer reader (preview & navigate)",
  handlerNativePdf: "Native PDF reader",
  extDesc: (ext: string) => `Opens .${ext} files in the selected view by default.`,
  cmdOpenInOffice: "Open current file in Office Suite editor",
  cmdOpenInAnyViewer: "Open current file in Any Viewer reader",
  menuOpenInOffice: "Open in Office Suite editor",
  menuOpenInAnyViewer: "Open in Any Viewer reader",
  noticeOpenFailed: (ext: string) => `Cannot open .${ext} in that view. Enable the format in the corresponding settings tab first.`,
};

export type I18nKey = keyof typeof en;

const zh: Record<I18nKey, string | ((ext: string) => string)> = {
  settingsRoutingHeading: "默认打开方式",
  settingsRoutingDesc: "设置在文件列表中双击文件时使用的视图。笔记内的嵌入预览（如 ![[file.docx]]）始终由 Any Viewer 负责。随时可以右键文件或通过命令面板切换到另一种视图打开，修改后立即生效，无需重启。",
  handlerOfficeEditor: "Office Suite 编辑器（编辑文档）",
  handlerOfficePdf: "Office Suite PDF（批注与配色）",
  handlerAnyViewer: "Any Viewer 阅读器（预览与导航）",
  handlerNativePdf: "原生 PDF 阅读器",
  extDesc: (ext: string) => `默认用所选视图打开 .${ext} 文件。`,
  cmdOpenInOffice: "用 Office Suite 编辑器打开当前文件 (Open in Office Suite)",
  cmdOpenInAnyViewer: "用 Any Viewer 阅读器打开当前文件 (Open in Any Viewer)",
  menuOpenInOffice: "用 Office Suite 编辑器打开",
  menuOpenInAnyViewer: "用 Any Viewer 阅读器打开",
  noticeOpenFailed: (ext: string) => `无法在所选视图中打开 .${ext} 文件，请先在对应设置页启用该格式。`,
};

function isZh(): boolean {
  try {
    return moment.locale().toLowerCase().startsWith("zh");
  } catch {
    return true;
  }
}

type I18nValue = string | ((ext: string) => string);

export function t(key: I18nKey, arg?: string): string {
  const dict: Record<I18nKey, I18nValue> = isZh() ? zh : en;
  const value: I18nValue = dict[key];
  return typeof value === "function" ? value(arg ?? "") : value;
}
