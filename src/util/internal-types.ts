/**
 * Narrow boundary around Obsidian's non-public ViewRegistry contract.
 * Centralized here (no scattered `as any` across the codebase).
 *
 * Obsidian 1.16.2's real registry stores `extensionMap` as a plain object
 * (`{}`), not a `Map`, and exposes `getTypeByExtension(ext)` for ownership
 * queries. The public registration API is `registerExtensions` /
 * `unregisterExtensions`.
 */

export interface ViewRegistryInternal {
  extensionMap?: Record<string, string> | Map<string, string>;
  getTypeByExtension?: (extension: string) => string | undefined;
  unregisterExtensions?: (extensions: string[]) => void;
  registerExtensions?: (extensions: string[], viewType: string) => void;
}

export function getViewRegistryInternal(app: unknown): ViewRegistryInternal | null {
  if (typeof app !== "object" || app === null || !("viewRegistry" in app)) return null;
  const vr: unknown = app.viewRegistry;
  if (typeof vr !== "object" || vr === null) return null;
  return vr;
}
