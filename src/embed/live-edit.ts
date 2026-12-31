import { EditorView } from "@codemirror/view";

export function guardFrameClick(this: HTMLElement, event: MouseEvent): void {
  if (event.target === this) event.stopImmediatePropagation();
}

/** Resolve at click time, since edits above the widget can move its source. */
export function selectEmbedLink(span: HTMLElement): void {
  const editor = span.closest<HTMLElement>(".cm-editor");
  const view = editor && EditorView.findFromDOM(editor);
  if (!view?.contentDOM.contains(span)) return;

  const pos = view.posAtDOM(span);
  const line = view.state.doc.lineAt(pos);
  // Select only the link belonging to this widget, even for adjacent duplicates.
  for (const match of line.text.matchAll(/!\[\[(.+?)\]\]|!\[[^\]]*\]\(([^)]+)\)/g)) {
    const start = line.from + match.index;
    if (pos < start || pos >= start + match[0].length) continue;
    const anchor = start + (match[1] !== undefined ? 3 : match[0].indexOf("](") + 2);
    const head = start + match[0].length - (match[1] !== undefined ? 2 : 1);
    view.dispatch({ selection: { anchor, head }, scrollIntoView: true });
    view.focus();
    return;
  }
}
