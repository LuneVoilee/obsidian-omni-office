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
  paperTheme: "light" | "dark" = "light";

  private toolbar = new DocxToolbar();
  private saveTimer: number | null = null;
  private pendingFragment: ViewFragment | null = null;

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
    this.contentEl.empty();
    this.contentEl.addClass("docx-editor-root");

    const status = this.contentEl.createDiv({ cls: "docx-editor-status", text: "Loading document..." });

    let bytes: ArrayBuffer;
    try {
      bytes = await this.app.vault.readBinary(file);
      this.docxDoc = await DocxDocument.load(bytes);
    } catch (err) {
      status.setText(`Could not open this .docx file: ${(err as Error).message}`);
      console.error(err);
      return;
    }

    const pmDoc = await docxToProseMirrorDoc(this.docxDoc);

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
      nodeViews: {
        image: (node, view, getPos) => new DocxImageView(node, view, getPos, this.docxDoc, this.app),
      },
      dispatchTransaction: (tr: Transaction) => {
        if (!this.editorView) return;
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
      if (this.editorView) {
        this.editorView.dispatch(this.editorView.state.tr);
      }
    }, 100);

    if (this.pendingFragment) {
      const pending = this.pendingFragment;
      this.pendingFragment = null;
      window.setTimeout(() => this.applyFragment(pending), 60);
    }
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
      const breaks = dom.querySelectorAll<HTMLElement>(".docx-page-break");
      if (index > 0 && breaks[index - 1]) {
        breaks[index - 1].scrollIntoView({ block: "start" });
        return;
      }
      dom.scrollIntoView({ block: "start" });
    }
  }

  private onWindowBlur = () => {
    if (this.dirty) void this.saveNow();
  };

  async onUnloadFile(file: TFile): Promise<void> {
    window.removeEventListener("blur", this.onWindowBlur);
    if (this.saveTimer) window.clearTimeout(this.saveTimer);
    if (this.dirty) await this.saveNow();
    this.toolbar.dispose();
    this.editorView?.destroy();
    this.editorView = null;
    this.docxDoc = null;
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
    this.dirty = true;
    if (this.saveTimer) window.clearTimeout(this.saveTimer);
    this.saveTimer = window.setTimeout(() => {
      void this.saveNow();
    }, 800);
  }

  private async saveNow(): Promise<void> {
    if (!this.editorView || !this.docxDoc || !this.file) return;
    try {
      const bodyChildren = proseMirrorDocToDocxBody(this.docxDoc, this.editorView.state.doc);
      const bytes = await this.docxDoc.save(bodyChildren);
      await this.app.vault.modifyBinary(this.file, bytes);
      this.dirty = false;
    } catch (err) {
      console.error("Failed to save .docx:", err);
      new Notice(`Failed to save ${this.file.name}: ${(err as Error).message}`);
    } finally {
      this.updateToolbarStatus();
    }
  }

  /** Force an immediate save, e.g. before the leaf/file closes. */
  async requestSave(): Promise<void> {
    if (this.saveTimer) window.clearTimeout(this.saveTimer);
    if (this.dirty) await this.saveNow();
  }

  private updateToolbarStatus(): void {
    this.toolbar.updateSaveStatus(this.dirty);
  }
}
