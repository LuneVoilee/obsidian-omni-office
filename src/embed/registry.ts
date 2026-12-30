import type { TAbstractFile } from "obsidian";

/** Index live spans by vault file and coalesce repeated modify events. */
export class EmbedRegistry<T extends { span: HTMLElement; file: TAbstractFile; filePath: string }> {
  private readonly spans = new Map<HTMLElement, T>();
  private readonly files = new Map<string, Set<T>>();
  private readonly invalidated = new Set<T>();

  get size(): number { return this.spans.size; }
  has(span: HTMLElement): boolean { return this.spans.has(span); }
  values(): IterableIterator<T> { return this.spans.values(); }

  add(record: T): void {
    this.spans.set(record.span, record);
    const group = this.files.get(record.filePath) ?? new Set<T>();
    group.add(record);
    this.files.set(record.filePath, group);
  }

  delete(span: HTMLElement): void {
    const record = this.spans.get(span);
    if (!record) return;
    this.spans.delete(span);
    this.invalidated.delete(record);
    const group = this.files.get(record.filePath);
    group?.delete(record);
    if (!group?.size) this.files.delete(record.filePath);
  }

  atPath(path: string): T[] {
    return Array.from(this.files.get(path) ?? []);
  }

  invalidate(file: TAbstractFile): boolean {
    const group = this.files.get(file.path);
    if (!group) return false;
    for (const record of group) this.invalidated.add(record);
    return true;
  }

  drainInvalidated(): T[] {
    const pending = Array.from(this.invalidated);
    this.invalidated.clear();
    return pending;
  }

  clear(): void {
    this.spans.clear();
    this.files.clear();
    this.invalidated.clear();
  }
}
