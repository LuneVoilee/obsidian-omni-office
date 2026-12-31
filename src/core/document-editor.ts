import type { App } from "obsidian";
import { Plugin } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { DocxCommands } from "../../vendor/office-suite/src/presentation/docx/docx-commands";
import { getCurrentLanguage, t } from "../i18n";
import type { AppearanceMenuHost } from "./appearance";
import { editorStatus, fitGroups, zoomControls } from "./editor-ui";
import { colorButton } from "./sheet-colors";
import { styleEditorButton } from "./sheet-ui";

function label(control: HTMLElement, text: string) {
  control.title = text;
  control.setAttribute("aria-label", text);
}

function group(bar: HTMLElement, ...items: HTMLElement[]) {
  const section = bar.createDiv({ cls: "omni-sheet-group" });
  section.append(...items);
  return section;
}

function tools(parent: HTMLElement, names: string[], icons: string[] = []) {
  const buttons = Array.from(parent.querySelectorAll("button"));
  buttons.forEach((button, i) => {
    const name = getCurrentLanguage() === "zh" ? names[i] : button.title;
    styleEditorButton(button, icons[i] ?? "", name || button.title);
  });
  return buttons;
}

// The engine retains its original controls, including change handlers and disabled states.
function navigation(foot: HTMLElement, prev: HTMLElement, counter: HTMLElement, next: HTMLElement, zoom: HTMLSelectElement) {
  const zh = getCurrentLanguage() === "zh";
  const nav = foot.createDiv({ cls: "omni-page-nav" });
  nav.append(prev, counter, next);
  tools(nav, ["上一页", "下一页"]);
  label(counter.querySelector("input")!, zh ? "当前页" : "Current page");
  label(zoom, zh ? "缩放比例" : "Zoom level");
  const less = zoom.previousElementSibling as HTMLElement;
  const more = zoom.nextElementSibling as HTMLElement;
  zoomControls(foot, delta => (delta < 0 ? less : more).click(), zoom);
}

function documentTools(bar: HTMLElement, foot: HTMLElement, app: App, view: EditorView) {
  const zh = getCurrentLanguage() === "zh";
  const [format, family, size, spacing] = Array.from(bar.querySelectorAll("select"));
  label(format, zh ? "段落样式" : "Paragraph style");
  label(family, t("sheetFont"));
  label(size, t("sheetSize"));
  label(spacing, zh ? "行距" : "Line spacing");
  if (zh) for (const option of Array.from(format.options)) {
    option.text = option.value === "p" ? "正文" : option.value === "quote" ? "引用" : `标题 ${option.value.slice(1)}`;
  }
  for (const opt of Array.from(size.options)) opt.text = opt.value;
  const theme = bar.querySelector<HTMLElement>(".docx-view-mode-toggle")!;
  foot.append(theme);
  tools(theme, ["浅色纸张", "深色纸张"], ["sun", "moon"]);
  const buttons = tools(bar, ["撤销 (Ctrl+Z)", "重做 (Ctrl+Y)", "加粗 (Ctrl+B)", "斜体 (Ctrl+I)", "下划线 (Ctrl+U)", "删除线",
    "下标", "上标", "行内代码", "文字颜色", "高亮", "清除格式", "左对齐", "居中", "右对齐", "两端对齐", "减少缩进", "增加缩进",
    "项目符号", "编号", "退出列表", "表格操作", "插入图片", "分页符 (Ctrl+Enter)", "分隔线"],
  ["undo-2", "redo-2", "bold", "italic", "underline", "strikethrough", "subscript", "superscript", "code", "", "", "remove-formatting",
    "align-left", "align-center", "align-right", "align-justify", "indent-decrease", "indent-increase", "list", "list-ordered", "list-minus", "table", "image", "file-plus", "minus"]);
  bar.replaceChildren();
  group(bar, ...buttons.slice(0, 2));
  group(bar, format, family, size);
  const text = group(bar, ...buttons.slice(2, 6));
  for (const fill of [false, true]) {
    colorButton(text, app, fill, color => {
      const { state } = view;
      const mark = state.schema.marks[fill ? "highlight" : "color"];
      const { from, to, empty } = state.selection;
      if (color) DocxCommands.applyMark(view, mark, { color });
      else view.dispatch(empty ? state.tr.removeStoredMark(mark) : state.tr.removeMark(from, to, mark));
      view.focus();
    });
  }
  text.append(buttons[11]);
  group(bar, ...buttons.slice(12, 16), spacing);
  group(bar, buttons[18], buttons[19], buttons[16], buttons[17], buttons[20]);
  group(bar, ...buttons.slice(21));
  group(bar, ...buttons.slice(6, 9));
  // Reflect keyboard shortcuts and cursor movement without changing document state.
  const refresh = () => {
    const { storedMarks, selection: { $from } } = view.state;
    const marks = storedMarks ?? $from.marks();
    const block = $from.parent;
    const hasParent = (name: string) => {
      for (let i = $from.depth; i > 0; i--) if ($from.node(i).type.name === name) return true;
      return false;
    };
    const pressed = (button: HTMLElement, value: boolean) => button.setAttribute("aria-pressed", String(value));
    ["bold", "italic", "underline", "strike", "subscript", "superscript", "code"].forEach((name, i) =>
      pressed(buttons[i + 2], marks.some(mark => mark.type.name === name)));
    const align = String(block.attrs.align || "left");
    ["left", "center", "right", "justify"].forEach((name, i) => pressed(buttons[i + 12], name === (align === "both" ? "justify" : align)));
    pressed(buttons[18], hasParent("bullet_list"));
    pressed(buttons[19], hasParent("ordered_list"));
    format.value = block.type.name === "heading" ? `h${block.attrs.level}` : hasParent("blockquote") ? "quote" : "p";
    family.value = String(marks.find(m => m.type.name === "fontFamily")?.attrs.font ?? "Calibri");
    size.value = String(marks.find(m => m.type.name === "fontSize")?.attrs.pt ?? 11);
    spacing.value = String(block.attrs.lineSpacing ?? 1);
  };
  const selection = new Plugin({ view: () => ({ update: refresh }) });
  view.setProps({ plugins: [...view.props.plugins ?? [], selection] });
  refresh();
  let percent = 100;
  const { less, reset, more } = zoomControls(foot, delta => {
    percent = delta ? Math.max(50, Math.min(200, percent + delta * 10)) : 100;
    view.dom.setCssStyles({ zoom: String(percent / 100) });
    reset.setText(`${percent}%`);
    less.disabled = percent === 50;
    more.disabled = percent === 200;
  });
  reset.setText("100%");
}

function presentationTools(bar: HTMLElement, foot: HTMLElement) {
  const zh = getCurrentLanguage() === "zh";
  const [slides, edit, options] = Array.from(bar.querySelectorAll<HTMLElement>(".office-pptx-toolbar-group"));
  const [sidebar, prev, next, add, copy, del, up, down] = tools(slides,
    ["幻灯片缩略图", "上一页", "下一页", "新建幻灯片", "复制幻灯片", "删除幻灯片", "上移", "下移"]);
  const [text, shape, remove, single, scroll, grid, play] = tools(edit,
    ["插入文本框", "插入形状", "删除所选元素", "单页", "连续滚动", "浏览全部", "开始放映"],
    ["type", "square", "trash-2", "rectangle-horizontal", "rows-2", "layout-grid", "play"]);
  const [replay, , , notes, menu] = tools(options, ["重播切换效果", "缩小", "放大", "演讲者备注", "导出、复制链接或打印"]);
  styleEditorButton(sidebar, "panel-left", sidebar.title);
  styleEditorButton(menu, "ellipsis-vertical", menu.title);
  const [transition, zoom] = Array.from(options.querySelectorAll("select"));
  const search = options.querySelector("input")!;
  search.placeholder = zh ? "搜索幻灯片" : "Find slides";
  label(search, search.placeholder);
  label(transition, zh ? "切换效果" : "Slide transition");
  if (zh) {
    const effects: Record<string, string> = { auto: "自动", fade: "淡入淡出", push: "推进", wipe: "擦除", zoom: "缩放", flip: "翻转", dissolve: "溶解", split: "分割", cut: "直接切换" };
    for (const option of Array.from(transition.options)) option.text = effects[option.value] ?? option.text;
    zoom.options[0].text = "适应";
  }
  for (const [button, caption] of [[add, zh ? "新建" : "New"], [text, zh ? "文本框" : "Text box"],
    [shape, zh ? "形状" : "Shape"], [play, zh ? "放映" : "Present"]] as const) {
    button.createSpan({ text: caption, cls: "omni-action-name" });
  }
  bar.replaceChildren();
  group(bar, sidebar, add, copy, up, down, del);
  group(bar, text, shape, remove);
  group(bar, play, transition, replay);
  group(bar, search, menu);
  navigation(foot, prev, slides.querySelector(".office-pptx-counter-wrap")!, next, zoom);
  const modes = foot.createDiv({ cls: "omni-view-modes" });
  modes.append(notes, single, scroll, grid);
  foot.insertBefore(modes, foot.querySelector(".omni-sheet-zoom"));
}

function pdfTools(bar: HTMLElement, foot: HTMLElement) {
  const zh = getCurrentLanguage() === "zh";
  const [annotate, style, pages, scale, edit, exportGroup, end] = Array.from(foot.querySelectorAll<HTMLElement>(".pdf-toolbar-group"));
  const [undo, redo, save, auto] = tools(end, ["撤销", "重做", "保存 PDF", "自动保存"]);
  tools(annotate, ["选择与平移", "高亮", "下划线", "便签", "文本框", "手绘", "橡皮擦"]);
  tools(style, ["配色方案与语义标签"]);
  const [, , insert] = tools(edit, ["顺时针旋转 90°", "复制当前页", "插入空白页", "删除当前页"]);
  styleEditorButton(insert, "square-plus", insert.title);
  const [, , exportNote] = tools(exportGroup, ["引用", "复制当前页链接", "导出批注到笔记"]);
  const theme = end.querySelector("select")!;
  const zoom = scale.querySelector("select")!;
  label(theme, zh ? "阅读主题" : "Reader theme");
  label(style.querySelector("select")!, zh ? "笔宽" : "Stroke width");
  if (zh) {
    exportNote.querySelector("span")!.setText("导出笔记");
    Array.from(theme.options).forEach((o, i) => o.text = ["浅色", "护眼", "深色"][i]);
    zoom.options[0].text = "适应宽度";
    zoom.options[1].text = "适应页面";
  }
  exportNote.querySelector("span")!.classList.add("omni-action-name");
  group(bar, undo, redo);
  group(bar, ...Array.from(annotate.children) as HTMLElement[]);
  group(bar, ...Array.from(style.children) as HTMLElement[]);
  group(bar, ...Array.from(edit.children) as HTMLElement[]);
  group(bar, ...Array.from(exportGroup.children) as HTMLElement[]);
  group(bar, save, auto, theme);
  // Keep page-total inside the original container for PdfToolbar.setPageData().
  foot.replaceChildren();
  const [prev, counter, next] = Array.from(pages.children) as HTMLElement[];
  navigation(foot, prev, counter, next, zoom);
}

export function mountDocumentEditor(root: HTMLElement, kind: "docx" | "pptx" | "pdf", host: AppearanceMenuHost & { app: App }, view?: EditorView | null) {
  const selectors = { docx: ".docx-editor-toolbar", pptx: ".office-pptx-toolbar", pdf: ".pdf-editor-toolbar-wrap" };
  const container = root.querySelector<HTMLElement>(selectors[kind]);
  const source = container?.querySelector<HTMLElement>(".docx-save-indicator, .office-pptx-save-status, .pdf-toolbar-save-status");
  if (!container || !source || (kind === "docx" && !view)) return;
  const bar = kind === "pdf" ? container.createDiv() : container;
  const foot = kind === "pdf" ? container.querySelector<HTMLElement>(".pdf-editor-toolbar")! : root.createDiv();
  root.append(foot);
  foot.className = "omni-editor-foot";
  bar.classList.add("omni-editor-tools");
  if (kind === "docx" && view) documentTools(bar, foot, host.app, view);
  if (kind === "pptx") presentationTools(bar, foot);
  if (kind === "pdf") pdfTools(bar, foot);
  const groups = Array.from(bar.querySelectorAll<HTMLElement>(":scope > .omni-sheet-group"));
  const { actions, status, indicator } = editorStatus(root, bar, host);
  if (kind === "pptx") {
    label(indicator, getCurrentLanguage() === "zh" ? "保存演示文稿" : "Save presentation");
    indicator.tabIndex = 0;
    indicator.setAttribute("role", "button");
    indicator.onclick = () => source.click();
    indicator.onkeydown = event => {
      if (event.key === "Enter" || event.key === " ") { event.preventDefault(); source.click(); }
    };
  }
  let previous = "";
  const sync = () => {
    const state = (source.querySelector(".office-pptx-save-label") ?? source).textContent ?? "";
    if (previous === state) return;
    previous = state;
    const saved = state === "Saved", failed = state === "Save error";
    status.classList.toggle("is-pending", !saved);
    status.classList.toggle("is-error", failed);
    const zh = getCurrentLanguage() === "zh";
    indicator.setText(saved ? t("saveDone") : failed ? (zh ? "保存失败" : state) : state.startsWith("Saving") ? t("savePending") : (zh ? "未保存" : state));
  };
  const observer = new MutationObserver(sync);
  observer.observe(source, { childList: true, subtree: true, characterData: true });
  sync();
  const disconnectStage = kind === "pptx" ? watchPresentation(root) : undefined;
  const fit = fitGroups(bar, groups, status, actions);
  return () => { fit.disconnect(); observer.disconnect(); disconnectStage?.(); status.remove(); foot.remove(); };
}

function watchPresentation(root: HTMLElement) {
  const sidebar = root.querySelector<HTMLElement>(".office-pptx-sidebar-wrap");
  const stage = root.querySelector<HTMLElement>(".office-pptx-stage-host");
  const translate = () => {
    if (!sidebar || getCurrentLanguage() !== "zh") return;
    const count = sidebar.querySelector<HTMLElement>(".office-pptx-sidebar-count");
    sidebar.querySelector<HTMLElement>(".office-pptx-sidebar-title")?.setText("幻灯片");
    count?.setText(count.textContent?.replace(/ slides$/, " 张") ?? "");
    const add = sidebar.querySelector<HTMLButtonElement>(".office-pptx-sidebar-add-btn");
    if (add) label(add, "新建幻灯片");
    sidebar.querySelectorAll<HTMLElement>(".office-pptx-thumbnail-title").forEach(title => {
      const match = /^Slide (\d+)$/.exec(title.textContent ?? "");
      if (match) title.setText(`幻灯片 ${match[1]}`);
    });
  };
  const thumbnails = new MutationObserver(translate);
  if (sidebar) thumbnails.observe(sidebar, { childList: true });
  translate();
  // CSS transforms don't shrink the scroll area. Size the wrapper to the displayed
  // slide so Fit has no phantom scrollbars and both edges remain reachable at 200%.
  const measure = () => {
    const slide = stage?.querySelector<HTMLElement>(".office-pptx-transition-host");
    if (!slide) return;
    const rect = slide.getBoundingClientRect();
    slide.parentElement?.setCssProps({ "--omni-slide-width": `${rect.width}px`, "--omni-slide-height": `${rect.height}px` });
  };
  const canvas = new MutationObserver(records => {
    if (records.some(r => r.type === "childList" || (r.target as HTMLElement).classList.contains("office-pptx-transition-host"))) measure();
  });
  if (stage) canvas.observe(stage, { childList: true, subtree: true, attributeFilter: ["style"] });
  measure();
  return () => { canvas.disconnect(); thumbnails.disconnect(); };
}
