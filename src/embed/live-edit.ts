// Only the toolbar's own event may reach the widget's native click handler.
const editClicks = new WeakSet<Event>();

export function guardFrameClick(this: HTMLElement, event: MouseEvent): void {
  if (event.target === this && !editClicks.has(event)) event.stopImmediatePropagation();
}

/** Capture the action before the controller replaces the native embed contents. */
export function captureLiveEdit(span: HTMLElement): (() => void) | undefined {
  const block = span.closest(".cm-embed-block");
  const action = ":scope > .embed-actions > .edit-block-button, :scope > .edit-block-button";
  const button = span.querySelector<HTMLElement>(action) ?? block?.querySelector<HTMLElement>(action);
  if (button) return () => button.click();

  // Ordinary attachment widgets in Live Preview bind selection directly to the
  // internal-embed element. A non-bubbling click keeps this local to that widget.
  const win = span.ownerDocument.defaultView;
  if (!win || !span.closest(".cm-content, .markdown-source-view, .cm-embed-block")) return;
  return () => {
    span.focus({ preventScroll: true });
    const event = new win.MouseEvent("click", { view: win, cancelable: true });
    editClicks.add(event);
    span.dispatchEvent(event);
  };
}
