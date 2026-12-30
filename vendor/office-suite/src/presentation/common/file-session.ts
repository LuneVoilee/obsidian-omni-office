import { saveFailure } from "../../../../../src/core/save-failure";
import { t } from "../../../../../src/i18n";
import { Notice, type TFile, type Vault } from "obsidian";

type Content = string | ArrayBuffer;
const writes = new WeakMap<TFile, Promise<void>>();

function equal(a: Content, b: Content): boolean {
  if (typeof a === "string" || typeof b === "string") return a === b;
  if (a.byteLength !== b.byteLength) return false;
  const bytes = new Uint8Array(b);
  return new Uint8Array(a).every((value, i) => value === bytes[i]);
}

/** Serialize the check and write across all views of the same vault file. */
function exclusive(file: TFile, task: () => Promise<void>): Promise<void> {
  const run = (writes.get(file) ?? Promise.resolve()).then(task, task);
  writes.set(file, run.catch(() => undefined));
  return run;
}

/** A session owns the exact file and bytes it opened, even during a leaf switch. */
export class FileSession {
  private baseline?: Content;
  file?: TFile;
  private epoch = 0;
  private failed?: { data: Content; revision: number };
  private conflict = false;
  private closing?: Promise<void>;

  invalidate(): number { return ++this.epoch; }
  current(token: number): boolean { return token === this.epoch; }

  opened(file: TFile, data: Content): void {
    this.file = file;
    this.baseline = data;
    this.failed = undefined;
    this.conflict = false;
  }

  async write(vault: Vault, file: TFile, data: Content, revision: number): Promise<void> {
    this.failed = { data, revision };
    await exclusive(file, async () => {
      if (this.baseline !== undefined) {
        const disk = typeof data === "string" ? await vault.read(file) : await vault.readBinary(file);
        if (!equal(this.baseline, disk)) {
          this.conflict = true;
          throw Object.assign(new Error("File changed on disk. The original will be preserved and a recovery copy created on close."), { code: "DISK_CHANGED" });
        }
      }
      if (typeof data === "string") await vault.modify(file, data);
      else await vault.modifyBinary(file, data);
      this.baseline = data;
      this.failed = undefined;
      this.conflict = false;
    });
  }

  /** Do not release the model until the latest revision is safe on disk. */
  close(vault: Vault, file: TFile | null, dirty: () => boolean, revision: () => number,
        flush: () => Promise<void>, destroy: () => void): Promise<void> {
    if (this.closing) return this.closing;
    this.closing = (async () => {
      while (dirty()) {
        const rev = revision();
        await flush();
        if (!dirty()) break;
        if (rev !== revision()) continue;
        const target = this.file ?? file;
        if (!target || this.failed?.revision !== rev) throw Object.assign(new Error("Cannot serialize the latest edits"), { code: "SERIALIZE_FAILED" });
        const data = this.failed.data;
        await exclusive(target, async () => {
          const base = target.path.slice(0, -target.extension.length - 1);
          const stem = `${base}.recovery-${Date.now()}`;
          let path = `${stem}.${target.extension}`;
          for (let n = 1; vault.getAbstractFileByPath?.(path); n++) path = `${stem}-${n}.${target.extension}`;
          if (typeof data === "string") await vault.create(path, data);
          else await vault.createBinary(path, data);
          new Notice(t(this.conflict ? "saveConflictRecovered" : "saveRecovered", path), 0);
        });
        if (rev === revision()) break;
      }
      destroy();
      this.file = this.baseline = this.failed = undefined;
    })().catch((error) => {
      new Notice(t("saveRecoveryFailed", (this.file ?? file)?.name ?? "", saveFailure(error)), 0);
      throw error;
    }).finally(() => { this.closing = undefined; });
    return this.closing;
  }
}
