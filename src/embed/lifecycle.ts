/**
 * Pure lifecycle primitives for the read-only embed layer. Kept DOM-free so
 * concurrency limits, stale generation cancellation and takeover circuit
 * breaking can be unit-tested in Node.
 */

interface QueueEntry {
  start: () => void;
  cancel: () => void;
}

/** Bounded-concurrency FIFO task queue. */
export class TaskQueue {
  private active = 0;
  private readonly pending: QueueEntry[] = [];
  private disposed = false;

  constructor(readonly maxConcurrent = 2) {
    if (!Number.isInteger(maxConcurrent) || maxConcurrent < 1) {
      throw new Error(`maxConcurrent must be a positive integer, got ${maxConcurrent}`);
    }
  }

  get activeCount(): number {
    return this.active;
  }

  get pendingCount(): number {
    return this.pending.length;
  }

  run<T>(task: () => Promise<T>): Promise<T> {
    return new Promise<T>((resolve, reject) => {
      if (this.disposed) {
        reject(new Error("TaskQueue disposed"));
        return;
      }
      const entry: QueueEntry = {
        cancel: () => reject(new Error("TaskQueue cancelled")),
        start: () => {
          this.active++;
          let promise: Promise<T>;
          try {
            promise = Promise.resolve(task());
          } catch (err) {
            promise = Promise.reject(err instanceof Error ? err : new Error(String(err)));
          }
          promise.then(
            (value) => {
              this.finish();
              resolve(value);
            },
            (err) => {
              this.finish();
              reject(err instanceof Error ? err : new Error(String(err)));
            },
          );
        },
      };
      if (this.active < this.maxConcurrent) entry.start();
      else this.pending.push(entry);
    });
  }

  private finish(): void {
    this.active--;
    const next = this.pending.shift();
    if (next) next.start();
  }

  /** Reject queued (not yet started) tasks; running tasks finish normally. */
  cancelPending(): void {
    const queued = this.pending.splice(0);
    for (const entry of queued) entry.cancel();
  }

  /** Mark the queue dead: queued tasks reject, running tasks resolve normally. */
  dispose(): void {
    this.disposed = true;
    this.cancelPending();
  }
}

/**
 * Stale-render gate. Each render attempt takes a token with `next()`; when the
 * owning node is disposed or re-rendered, `invalidate()` bumps the generation so
 * every in-flight attempt observes `isStale(token) === true` and must not write
 * back into the DOM.
 */
export class RenderGate {
  private generation = 0;

  next(): number {
    return ++this.generation;
  }

  current(): number {
    return this.generation;
  }

  isStale(token: number): boolean {
    return token !== this.generation;
  }

  invalidate(): void {
    this.generation++;
  }
}

/**
 * Circuit breaker for re-taking a node after Obsidian (or another plugin)
 * rewrote it. A node may be taken over at most `maxTakeovers` times in its
 * lifetime; beyond that the controller stops fighting and yields.
 */
export class TakeoverBudget {
  private readonly counts = new WeakMap<object, number>();

  constructor(readonly maxTakeovers = 2) {}

  allow(node: object): boolean {
    const count = this.counts.get(node) ?? 0;
    if (count >= this.maxTakeovers) return false;
    this.counts.set(node, count + 1);
    return true;
  }

  count(node: object): number {
    return this.counts.get(node) ?? 0;
  }

  remaining(node: object): number {
    return Math.max(0, this.maxTakeovers - this.count(node));
  }

  reset(node: object): void {
    this.counts.delete(node);
  }
}
