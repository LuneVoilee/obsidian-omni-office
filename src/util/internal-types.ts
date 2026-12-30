/**
 * Narrow boundary around Obsidian's non-public ViewRegistry methods.
 * Centralized here (no scattered `as any` across the codebase).
 */

export interface ViewRegistryInternal {
  unregisterExtensions?: (extensions: string[]) => void;
  registerExtensions?: (extensions: string[], viewType: string) => void;
}

export function getViewRegistryInternal(app: unknown): ViewRegistryInternal | null {
  if (typeof app !== "object" || app === null || !("viewRegistry" in app)) return null;
  const vr: unknown = app.viewRegistry;
  if (typeof vr !== "object" || vr === null) return null;
  return vr;
}
