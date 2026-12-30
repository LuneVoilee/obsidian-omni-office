import { defaultRoutingSettings, normalizeRoutingSettings, type RoutingSettings } from "./routing";

/**
 * Namespaced persistence shared by host and both upstream sub-plugins.
 * Layout on disk (data.json):
 * {
 *   "format": 1,
 *   "routing": { handlers: { ... } },
 *   "anyViewer": { format: 2, settings: { ... }, readingPositions: { ... } },
 *   "officeSuite": { pdfAutoSave: true, ... }
 * }
 */

export interface HostDataEnvelope {
  format: 1;
  routing: RoutingSettings;
  anyViewer?: unknown;
  officeSuite?: unknown;
}

export type SectionKey = "routing" | "anyViewer" | "officeSuite";

export function cloneJson<T>(value: T): T {
  return value === undefined ? value : JSON.parse(JSON.stringify(value)) as T;
}

/** Build a validated envelope from raw plugin loadData() output. */
export function normalizeHostData(raw: unknown): HostDataEnvelope {
  const envelope: HostDataEnvelope = {
    format: 1,
    routing: defaultRoutingSettings(),
  };
  if (!raw || typeof raw !== "object") return envelope;
  const rec = raw as Record<string, unknown>;
  envelope.routing = normalizeRoutingSettings(rec.routing);
  if (rec.anyViewer !== undefined) envelope.anyViewer = cloneJson(rec.anyViewer);
  if (rec.officeSuite !== undefined) envelope.officeSuite = cloneJson(rec.officeSuite);
  return envelope;
}

export interface RawDataAccess {
  loadData(): Promise<unknown>;
  saveData(data: unknown): Promise<void>;
}

/**
 * Coordinates section reads and serialized writes so two upstream modules
 * calling saveData() concurrently never overwrite each other's section.
 */
export class NamespacedStore {
  private data: HostDataEnvelope = normalizeHostData(null);
  private writeQueue: Promise<void> = Promise.resolve();
  private initialized = false;
  private storedRouting = false;

  constructor(private readonly raw: RawDataAccess) {}

  async init(): Promise<void> {
    if (this.initialized) return;
    const raw = await this.raw.loadData();
    this.storedRouting = Boolean(
      raw && typeof raw === "object" && (raw as Record<string, unknown>).routing !== undefined,
    );
    this.data = normalizeHostData(raw);
    this.initialized = true;
  }

  loadSection(key: "routing"): RoutingSettings;
  loadSection(key: "anyViewer" | "officeSuite"): unknown;
  loadSection(key: SectionKey): unknown {
    if (key === "routing") return cloneJson(this.data.routing);
    return cloneJson(this.data[key]);
  }

  hasSection(key: SectionKey): boolean {
    return this.data[key] !== undefined;
  }

  saveRouting(routing: RoutingSettings): Promise<void> {
    return this.saveValue("routing", normalizeRoutingSettings(routing));
  }

  saveValue(key: SectionKey, value: unknown): Promise<void> {
    if (key === "routing") {
      this.data.routing = normalizeRoutingSettings(value);
    } else {
      this.data[key] = cloneJson(value);
    }
    // Snapshot at execution time: queued writes always include earlier saves.
    const task = this.writeQueue.then(() => this.raw.saveData(cloneJson(this.data)));
    this.writeQueue = task.catch(() => undefined);
    return task;
  }

  /** Seed a section from legacy data only if it has never been written here. */
  seedSectionIfAbsent(key: "anyViewer" | "officeSuite", value: unknown): Promise<void> | null {
    if (this.data[key] !== undefined || value === undefined || value === null) return null;
    return this.saveValue(key, value);
  }

  /** Seed routing from legacy data only if the current data.json had no routing section. */
  seedRoutingIfAbsent(value: unknown): Promise<void> | null {
    if (this.storedRouting || value === undefined || value === null) return null;
    this.storedRouting = true;
    return this.saveValue("routing", value);
  }

  /** Flush all queued writes. */
  flush(): Promise<void> {
    return this.writeQueue;
  }
}
