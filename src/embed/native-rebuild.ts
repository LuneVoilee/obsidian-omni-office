import type { Workspace } from "obsidian";

/** Rebuild only the Markdown views that contain a released embed. */
export function rebuildNativeEmbeds(host: Workspace, spans: HTMLElement[]): void {
  const workspace = host as
    | {
        trigger?: (name: string) => void;
        iterateAllLeaves?: (cb: (leaf: unknown) => void) => void;
      }
    | undefined;
  const rerendered = new Set<object>();
  const containsSpan = (view: { [key: string]: unknown }): boolean => {
    if (!spans.length) return true;
    const candidates: Array<{ contains?: (node: Node) => boolean }> = [];
    const isContainer = (value: unknown): value is { contains: (node: Node) => boolean } =>
      !!value && typeof value === "object" && typeof (value as { contains?: unknown }).contains === "function";
    const push = (value: unknown): void => {
      if (isContainer(value)) candidates.push(value);
    };
    push(view.containerEl);
    push(view.contentEl);
    const preview = view.previewMode as { containerEl?: unknown } | undefined;
    push(preview?.containerEl);
    const editor = view.editor as { cm?: { contentDOM?: unknown } } | undefined;
    push(editor?.cm?.contentDOM);
    return candidates.some((root) => spans.some((span) => root === span || root.contains?.(span)));
  };
  const rerenderView = (view: Record<string, unknown>, preferPreview: boolean): void => {
    if (!view || rerendered.has(view)) return;
    rerendered.add(view);
    const preview = view.previewMode as { rerender?: (full?: boolean) => void } | undefined;
    const editor = view.editor as { refresh?: () => void } | undefined;
    try {
      if (preferPreview && typeof preview?.rerender === "function") {
        preview.rerender(true);
      } else if (typeof editor?.refresh === "function") {
        // Live Preview embeds live in the editor; refresh re-creates widgets.
        editor.refresh();
      } else if (typeof preview?.rerender === "function") {
        preview.rerender(true);
      }
    } catch {
      /* rerender is best-effort */
    }
  };
  try {
    if (workspace && typeof workspace.iterateAllLeaves === "function") {
      workspace.iterateAllLeaves((leaf) => {
        const view = (leaf as { view?: Record<string, unknown> } | null)?.view;
        if (!view || !containsSpan(view)) return;
        const preview = (view as { previewMode?: unknown }).previewMode;
        const getMode = (view as { getMode?: () => string }).getMode;
        const mode =
          typeof getMode === "function"
            ? getMode.call(view)
            : (view as { currentMode?: unknown }).currentMode === preview
              ? "preview"
              : "source";
        rerenderView(view, mode === "preview");
      });
    }
  } catch {
    /* optional workspace iteration */
  }
  try {
    workspace?.trigger?.("layout-change");
  } catch {
    /* ignore */
  }
}
