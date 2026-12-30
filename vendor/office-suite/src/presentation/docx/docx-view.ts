import { FileSession } from "../common/file-session";
import { FileView, TFile, WorkspaceLeaf, Notice } from "obsidian";
import { EditorState, Transaction, Selection } from "prosemirror-state";
import { EditorView } from "prosemirror-view";
import { history, undo, redo } from "prosemirror-history";
import { keymap } from "prosemirror-keymap";
import { baseKeymap, toggleMark } from "prosemirror-commands";
import { splitListItem, sinkListItem, liftListItem } from "prosemirror-schema-list";
import { inputRules, wrappingInputRule, textblockTypeInputRule } from "prosemirror-inputrules";
import { docxSchema as schema, docxToProseMirrorDoc, proseMirrorDocToDocxBody } from "../../domain/docx";
import { DocxDocument } from "../../infrastructure/docx/docx-document";
import { DocxToolbar, DocxToolbarDelegate } from "./docx-toolbar";
import { DocxCommands } from "./docx-commands";
import { DocxImageView } from "./docx-image-view";
import type { ViewFragment } from "../view-fragment";

export const VIEW_TYPE_DOCX = "docx-editor-view";

/**
 * Per-editor input rules. Building a fresh ProseMirror plugin for each
 * DocxView instance avoids sharing mutable plugin state between tabs.
 */
function createDocxInputRules(): ReturnType<typeof inputRules> {
  return inputRules({
    rules: [
      wrappingInputRule(/^\s*([-+*])\s$/, schema.nodes.bullet_list),
      wrappingInputRule(
        /^(\d+)\.\s$/,
        schema.nodes.ordered_list,
        (match) => ({ order: +match[1] }),
        (match, node) => node.childCount + (node.attrs.order || 1) == +match[1]
      ),
      wrappingInputRule(/^\s*>\s$/, schema.nodes.blockquote),
      textblockTypeInputRule(/^(#{1,6})\s$/, schema.nodes.heading, (match) => ({
        level: match[1].length,
      })),
    ],
  });
}

export class DocxView extends FileView implements DocxToolbarDelegate {
  allowNoFile = false;
  editorView: EditorView | null = null;
  docxDoc: DocxDocument | null = null;
  toolbarEl: HTMLElement | null = null;
  editorHostEl: HTMLElement | null = null;
  dirty = false;
  readOnly = false;
  paperTheme: "light" | "dark" = "light";

  private toolbar = new DocxToolbar();
  private saveTimer: number | null = null;
  private pendingFragment: ViewFragment | null = null;
  private deepLinkSubpath = "";
  private readonly session = new FileSession();
  private saveChain: Promise<void> = Promise.resolve();
  private editRevision = 0;
  private sessionCleaned = true;
  private fragmentRetryTimer: number | null = null;
  private fragmentRetryCount = 0;

  constructor(leaf: WorkspaceLeaf) {
    super(leaf);
  }

  getViewType(): string {
    return VIEW_TYPE_DOCX;
  }

  getIcon(): string {
    return "file-text";
  }

  getDisplayText(): string {
    return this.file?.basename ?? "Docx";
  }

  canAcceptExtension(extension: string): boolean {
    return extension === "docx";
  }

  async onLoadFile(file: TFile): Promise<void> {
    const token = this.session.invalidate();
    // A leaf reused for another file must flush and release the previous session.
    if (this.editorView || this.docxDoc) await this.cleanupSession(true);
    if (!this.session.current(token)) return;
    this.sessionCleaned = false;
    this.deepLinkSubpath = "";
    this.resetFragmentRetry();
    this.dirty = false;
    this.editRevision = 0;
    this.readOnly = false;
    this.contentEl.empty();
    this.contentEl.addClass("docx-editor-root");

    const status = this.contentEl.createDiv({ cls: "docx-editor-status", text: "Loading document..." });

    let bytes: ArrayBuffer;
    try {
      bytes = await this.app.vault.readBinary(file);
      const doc = await DocxDocument.load(bytes);
      if (!this.session.current(token)) return;
      this.docxDoc = doc;
      this.session.opened(file, bytes);
    } catch (err) {
      status.setText(`Could not open this .docx file: ${(err as Error).message}`);
      console.error(err);
      return;
    }

    const pmDoc = await docxToProseMirrorDoc(this.docxDoc);
    if (!this.session.current(token)) return;
    const readOnlyReasons = this.docxDoc.getReadOnlyReasons();
    this.readOnly = readOnlyReasons.length > 0;
    if (this.readOnly) {
      new Notice(
        `${file.name} opened read-only: ${readOnlyReasons[0]}. Saving would drop content this editor cannot represent.`
      );
    }

    status.remove();
    this.toolbarEl = this.contentEl.createDiv({ cls: "docx-editor-toolbar" });
    this.editorHostEl = this.contentEl.createDiv({ cls: "docx-editor-host" });

    this.setPaperTheme(this.paperTheme);

    const insertPageBreakCmd = (state: EditorState, dispatch?: (tr: Transaction) => void) => {
      return DocxCommands.insertPageBreak(state, dispatch);
    };

    const state = EditorState.create({
      doc: pmDoc,
      schema,
      plugins: [
        history(),
        keymap({
          Enter: splitListItem(schema.nodes.list_item),
          Tab: sinkListItem(schema.nodes.list_item),
          "Shift-Tab": liftListItem(schema.nodes.list_item),
          "Mod-z": undo,
          "Mod-y": redo,
          "Mod-Shift-z": redo,
          "Mod-b": toggleMark(schema.marks.bold),
          "Mod-i": toggleMark(schema.marks.italic),
          "Mod-u": toggleMark(schema.marks.underline),
          "Mod-Shift-s": toggleMark(schema.marks.strike),
          "Mod-`": toggleMark(schema.marks.code),
          "Mod-Enter": insertPageBreakCmd,
        }),
        createDocxInputRules(),
        keymap(baseKeymap),
      ],
    });

    this.editorView = new EditorView(this.editorHostEl, {
      state,
      editable: () => !this.readOnly,
      nodeViews: {
        image: (node, view, getPos) => new DocxImageView(node, view, getPos, this.docxDoc, this.app),
      },
      dispatchTransaction: (tr: Transaction) => {
        if (!this.editorView) return;
        if (this.readOnly && tr.docChanged) return;
        const newState = this.editorView.state.apply(tr);
        this.editorView.updateState(newState);
        if (tr.docChanged) this.scheduleSave();
        this.updateToolbarStatus();
      },
      handleDOMEvents: {
        blur: () => {
          if (this.dirty) void this.saveNow();
          return false;
        },
        paste: (view, event) => {
          if (this.readOnly) return false;
          const files = event.clipboardData?.files;
          if (files && files.length > 0) {
            for (let i = 0; i < files.length; i++) {
              const file = files[i];
              if (file.type.startsWith("image/")) {
                event.preventDefault();
                void DocxCommands.insertImageFile(view, this.docxDoc, file);
                return true;
              }
            }
          }
          return false;
        },
        drop: (view, event) => {
          if (this.readOnly) return false;
          const files = event.dataTransfer?.files;
          if (files && files.length > 0) {
            for (let i = 0; i < files.length; i++) {
              const file = files[i];
              if (file.type.startsWith("image/")) {
                event.preventDefault();
                const coords = { left: event.clientX, top: event.clientY };
                const pos = view.posAtCoords(coords);
                if (pos) {
                  const selTr = view.state.tr.setSelection(
                    Selection.near(view.state.doc.resolve(pos.pos))
                  );
                  view.dispatch(selTr);
                }
                void DocxCommands.insertImageFile(view, this.docxDoc, file);
                return true;
              }
            }
          }
          return false;
        },
      },
    });

    window.addEventListener("blur", this.onWindowBlur);
    this.toolbar.build(this.toolbarEl, this.editorView, this);
    this.setPaperTheme(this.paperTheme);

    // Trigger initial render of pagination decorations after DOM paints
    window.setTimeout(() => {
      if (this.session.current(token) && this.editorView) {
        this.editorView.dispatch(this.editorView.state.tr);
      }
    }, 100);

    // Deep links may arrive through the persisted view state or eState.
    this.handleDeepLinkNavigation();

    if (this.pendingFragment) {
      const pending = this.pendingFragment;
      this.pendingFragment = null;
      this.applyFragment(pending);
    }
  }

  /** Obsidian hands wikilink subpaths (including eState subpaths) to the view here. */
  setEphemeralState(state: { subpath?: string; [key: string]: unknown } | null | undefined): void {
    const subpath = typeof state?.subpath === "string" ? state.subpath : "";
    if (!subpath) return;
    this.handleSubpath(subpath);
  }

  private handleDeepLinkNavigation(): void {
    const state = this.leaf.getViewState();
    let subpath = (state.state as any)?.subpath || this.deepLinkSubpath || "";
    const eState = (typeof (this as any).getEphemeralState === "function"
      ? (this as any).getEphemeralState()
      : undefined) as { subpath?: string } | undefined;
    if (!subpath && eState?.subpath) subpath = String(eState.subpath);
    if (subpath) this.handleSubpath(subpath);
  }

  private handleSubpath(subpath: string): void {
    this.deepLinkSubpath = subpath;
    this.fragmentRetryCount = 0;
    let decoded = subpath;
    try {
      decoded = decodeURIComponent(subpath);
    } catch {
      /* keep raw */
    }
    const pageMatch = decoded.match(/page=(\d+)/i);
    if (pageMatch) {
      const page = parseInt(pageMatch[1], 10);
      if (Number.isFinite(page) && page > 0) {
        this.applyFragment({ type: "pages", start: page, end: page });
        return;
      }
    }
    // Wikilink subpaths normally arrive with a leading "#" (e.g. "#page=2"
    // or "#Heading"); strip it before treating the remainder as a heading.
    const heading = decoded.replace(/^#+/, "").trim();
    if (heading) this.applyFragment({ type: "heading", text: heading });
  }

  /** Scroll to a deep-link target (heading text or 1-based page). */
  applyFragment(fragment: ViewFragment): void {
    if (!this.editorView) {
      this.pendingFragment = fragment;
      return;
    }
    const dom = this.editorView.dom as HTMLElement;
    if (fragment.type === "heading") {
      const needle = fragment.text.trim().toLowerCase();
      if (!needle) return;
      let targetPos: number | null = null;
      this.editorView.state.doc.descendants((node, pos) => {
        if (targetPos !== null) return false;
        if (node.type.name === "heading" && node.textContent.toLowerCase().includes(needle)) {
          targetPos = pos;
          return false;
        }
        return true;
      });
      if (targetPos !== null) {
        try {
          const at = this.editorView.domAtPos(targetPos);
          const el = at.node instanceof HTMLElement ? at.node : at.node.parentElement;
          (el ?? dom).scrollIntoView({ block: "start" });
          return;
        } catch {
          // fall through to document top
        }
      }
      dom.scrollIntoView({ block: "start" });
      return;
    }
    if (fragment.type === "pages") {
      const index = Math.max(0, Math.floor(fragment.start) - 1);
      if (index === 0) {
        this.fragmentRetryCount = 0;
        dom.scrollIntoView({ block: "start" });
        return;
      }
      const breaks = dom.querySelectorAll<HTMLElement>(".docx-page-break");
      const target = breaks[index - 1];
      if (target) {
        this.fragmentRetryCount = 0;
        target.scrollIntoView({ block: "start" });
        return;
      }
      // Pagination decorations are computed asynchronously after first paint;
      // retry briefly rather than dropping the jump to the top.
      this.scheduleFragmentRetry(fragment);
      dom.scrollIntoView({ block: "start" });
    }
  }

  private resetFragmentRetry(): void {
    if (this.fragmentRetryTimer !== null) {
      window.clearTimeout(this.fragmentRetryTimer);
      this.fragmentRetryTimer = null;
    }
    this.fragmentRetryCount = 0;
  }

  private scheduleFragmentRetry(fragment: ViewFragment): void {
    if (this.sessionCleaned || this.fragmentRetryCount >= 20) return;
    this.fragmentRetryCount++;
    if (this.fragmentRetryTimer !== null) window.clearTimeout(this.fragmentRetryTimer);
    this.fragmentRetryTimer = window.setTimeout(() => {
      this.fragmentRetryTimer = null;
      if (this.sessionCleaned || !this.editorView) return;
      this.applyFragment(fragment);
    }, 50);
  }

  private onWindowBlur = () => {
    if (this.dirty) void this.saveNow();
  };

  /**
   * Idempotent teardown: flush pending edits, drop listeners, destroy the
   * ProseMirror view/toolbar and release the document.
   */
  private async cleanupSession(flush: boolean): Promise<void> {
    if (this.saveTimer) {
      window.clearTimeout(this.saveTimer);
      this.saveTimer = null;
    }
    this.resetFragmentRetry();
    await this.session.close(this.app.vault, this.file, () => flush && this.dirty,
      () => this.editRevision, () => this.saveNow(), () => this.releaseSession());
  }

  private releaseSession(): void {
    window.removeEventListener("blur", this.onWindowBlur);
    if (this.saveTimer) window.clearTimeout(this.saveTimer);
    this.saveTimer = null;
    this.sessionCleaned = true;
    try {
      this.toolbar.dispose();
    } catch {
      /* already disposed */
    }
    try {
      this.editorView?.destroy();
    } catch {
      /* already destroyed */
    }
    this.editorView = null;
    this.docxDoc = null;
    this.dirty = false;
    this.pendingFragment = null;
  }

  async onUnloadFile(file: TFile): Promise<void> {
    this.session.invalidate();
    await this.cleanupSession(true);
  }

  async onClose(): Promise<void> {
    this.session.invalidate();
    await this.cleanupSession(true);
    const base = Object.getPrototypeOf(DocxView.prototype) as { onClose?: () => Promise<void> | void };
    if (typeof base.onClose === "function") await base.onClose.call(this);
  }

  setPaperTheme(theme: "light" | "dark"): void {
    this.paperTheme = theme;
    if (theme === "light") {
      this.contentEl.removeClass("docx-theme-dark");
      this.contentEl.addClass("docx-theme-light");
      this.toolbar.lightThemeBtn?.addClass("is-active");
      this.toolbar.darkThemeBtn?.removeClass("is-active");
    } else {
      this.contentEl.removeClass("docx-theme-light");
      this.contentEl.addClass("docx-theme-dark");
      this.toolbar.darkThemeBtn?.addClass("is-active");
      this.toolbar.lightThemeBtn?.removeClass("is-active");
    }
  }

  private scheduleSave(): void {
    if (this.readOnly || this.sessionCleaned) return;
    this.editRevision++;
    this.dirty = true;
    if (this.saveTimer) window.clearTimeout(this.saveTimer);
    this.saveTimer = window.setTimeout(() => {
      this.saveTimer = null;
      void this.saveNow();
    }, 800);
  }

  /** Serialize saves; capture target file + revision at write start. */
  private saveNow(): Promise<void> {
    const run = this.saveChain.then(() => this.performSave());
    this.saveChain = run.catch(() => undefined);
    return run;
  }

  private async performSave(): Promise<void> {
    if (this.readOnly || this.sessionCleaned) return;
    if (!this.dirty || !this.editorView || !this.docxDoc) return;
    const file = this.session.file ?? this.file;
    if (!file) return;
    const doc = this.docxDoc;
    const view = this.editorView;
    const revision = this.editRevision;
    try {
      const bodyChildren = proseMirrorDocToDocxBody(doc, view.state.doc);
      const bytes = await doc.save(bodyChildren);
      await this.session.write(this.app.vault, file, bytes, revision);
      if (revision === this.editRevision) {
        this.dirty = false;
      } else if (!this.sessionCleaned) {
        this.scheduleSave();
      }
    } catch (err) {
      console.error("Failed to save .docx:", err);
      new Notice(`Failed to save ${file.name}: ${(err as Error).message}`);
    } finally {
      this.updateToolbarStatus();
    }
  }

  /** Force an immediate save, e.g. before the leaf/file closes. */
  async requestSave(): Promise<void> {
    if (this.saveTimer) {
      window.clearTimeout(this.saveTimer);
      this.saveTimer = null;
    }
    await this.saveNow();
    await this.saveChain;
  }

  private updateToolbarStatus(): void {
    this.toolbar.updateSaveStatus(this.dirty);
  }
}
