import type { TFile } from "obsidian";
import type OmniOfficePlugin from "../main";
import type { OmniFragmentKind, ParsedFragment } from "./fragment";

export interface EmbedRenderContext {
  plugin: OmniOfficePlugin;
  file: TFile;
  kind: OmniFragmentKind;
  fragment?: ParsedFragment;
  editLink?: () => void;
  /** Container inside the embed frame where the renderer writes its DOM. */
  stage: HTMLElement;
  /** True once the record was disposed or superseded by a newer render. */
  isStale: () => boolean;
  /** Register teardown work (runs LIFO on dispose). */
  registerDispose: (fn: () => void) => void;
  /** Root embed element (appearance attributes already applied). */
  root: HTMLElement;
}

export type EmbedRenderer = (ctx: EmbedRenderContext) => Promise<void>;

/** Element builder that works both with Obsidian's DOM and plain jsdom-like DOM. */
export function el<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  cls?: string,
  text?: string,
): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag);
  if (cls) node.className = cls;
  if (text !== undefined) node.textContent = text;
  return node;
}
