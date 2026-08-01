/**
 * Calculation audit history.
 *
 * Every version-advancing batch produces one immutable `AuditEntry` capturing:
 *   - the atomic edit batch (batchId) and a DESENSITIZED author pseudonym,
 *   - the direct input changes (before/after value+formula),
 *   - the actually-affected nodes and their recalculation order,
 *   - before/after computed value+error summaries,
 *   - the single shared volatile evaluation context time for that version,
 *   - the full locatable cycle paths (if any), and
 *   - a stable dependency-graph summary + content hash.
 *
 * All node references use stable `sheetId::address` keys, so the audit trail
 * survives sheet renames and never stores a raw collaborator identity.
 *
 * The log also keeps the INITIAL snapshot (version 0). `replayTo(version)`
 * deterministically rebuilds a fresh workbook from that snapshot by re-applying
 * each recorded batch with its recorded volatile context — giving a read-only
 * historical view that never advances the live version nor re-evaluates
 * volatile functions against the current clock.
 */

import {
  Workbook,
  CellEdit,
  SheetMeta,
  ComputedCell,
  DirectChange,
  NodeSummary,
  RecalcResult,
} from './workbook';
import { NodeKey } from './address';

export interface AuditEntry {
  version: number;
  batchId: string;
  /** Desensitized collaborator pseudonym (never a raw client id/UUID). */
  author: string;
  timestamp: string;
  /** Direct input changes carried by this batch, keyed by stable node key. */
  directChanges: Record<NodeKey, DirectChange>;
  /** Nodes actually affected/recomputed, in evaluation order. */
  affectedNodes: NodeKey[];
  recalculationOrder: NodeKey[];
  /** Before/after computed value+error for each affected node. */
  nodeSummaries: Record<NodeKey, NodeSummary>;
  /** Cycle info detected during this version. */
  cyclic: NodeKey[];
  cyclePaths: NodeKey[][];
  /** Whether any volatile function participated, and the shared context time. */
  volatile: boolean;
  volatileContextTime: string;
  /** Stable content hash + dependency-graph summary after this version. */
  contentHash: string;
  graphSummary: { nodeCount: number; edgeCount: number; fingerprint: string };
}

export interface AuditPage {
  total: number;
  offset: number;
  limit: number;
  entries: AuditEntry[];
}

export interface AuditExport {
  sheets: SheetMeta[];
  initialCells: CellEdit[];
  entries: AuditEntry[];
}

/** Recorded batch needed to deterministically replay a version. */
interface RecordedBatch {
  edits: CellEdit[];
  volatileContextTime: string;
}

/** Desensitize a raw collaborator id into a stable, non-reversible pseudonym. */
export function desensitize(clientId: string): string {
  let hash = 2166136261 >>> 0;
  for (let i = 0; i < clientId.length; i++) {
    hash ^= clientId.charCodeAt(i);
    hash = Math.imul(hash, 16777619) >>> 0;
  }
  return `u-${hash.toString(16).padStart(8, '0')}`;
}

export class AuditLog {
  private sheets: SheetMeta[];
  private initialCells: CellEdit[];
  private entries: AuditEntry[] = [];
  private recorded: RecordedBatch[] = [];

  constructor(sheets: SheetMeta[], initialCells: CellEdit[]) {
    // Store deep copies so later mutations cannot corrupt the initial snapshot.
    this.sheets = sheets.map((s) => ({ ...s }));
    this.initialCells = initialCells.map((c) => ({ ...c }));
  }

  get length(): number {
    return this.entries.length;
  }

  /** Latest recorded audit version (0 when only the initial snapshot exists). */
  get currentVersion(): number {
    return this.entries.length ? this.entries[this.entries.length - 1].version : 0;
  }

  /**
   * Record the outcome of a version-advancing batch. No-op / duplicate batches
   * must NOT be passed here (the caller filters them), so every recorded entry
   * corresponds to exactly one distinct calculationVersion.
   */
  record(params: {
    result: RecalcResult & { batchId?: string };
    clientId: string;
    edits: CellEdit[];
    contentHash: string;
    graphSummary: { nodeCount: number; edgeCount: number; fingerprint: string };
  }): AuditEntry {
    const { result, clientId, edits, contentHash, graphSummary } = params;
    const entry: AuditEntry = {
      version: result.version,
      batchId: result.batchId ?? '',
      author: desensitize(clientId),
      timestamp: new Date().toISOString(),
      directChanges: result.directChanges,
      affectedNodes: result.recalculated,
      recalculationOrder: result.recalculated,
      nodeSummaries: result.nodeSummaries,
      cyclic: result.cyclic,
      cyclePaths: result.cyclePaths,
      volatile: result.volatile,
      volatileContextTime: result.volatileContextTime,
      contentHash,
      graphSummary,
    };
    this.entries.push(entry);
    this.recorded.push({ edits: edits.map((e) => ({ ...e })), volatileContextTime: result.volatileContextTime });
    return entry;
  }

  /** Fetch a single version's audit entry. */
  getEntry(version: number): AuditEntry | undefined {
    return this.entries.find((e) => e.version === version);
  }

  /** Paginated newest-first listing of audit entries. */
  list(offset = 0, limit = 20): AuditPage {
    const ordered = [...this.entries].sort((a, b) => b.version - a.version);
    return {
      total: this.entries.length,
      offset,
      limit,
      entries: ordered.slice(offset, offset + limit),
    };
  }

  /** Full locatable cycle paths recorded at a given version. */
  cyclePathsAt(version: number): NodeKey[][] {
    return this.getEntry(version)?.cyclePaths ?? [];
  }

  /** Serializable export of the whole audit trail + initial snapshot. */
  export(): AuditExport {
    return {
      sheets: this.sheets.map((s) => ({ ...s })),
      initialCells: this.initialCells.map((c) => ({ ...c })),
      entries: this.entries.map((e) => structuredClone(e)),
    };
  }

  /** Reconstruct an AuditLog from an exported payload (recorded edits inferred
   *  from directChanges so a re-imported log can still replay). */
  static import(payload: AuditExport): AuditLog {
    const log = new AuditLog(payload.sheets, payload.initialCells);
    for (const entry of payload.entries) {
      log.entries.push(structuredClone(entry));
      const edits: CellEdit[] = [];
      for (const [key, change] of Object.entries(entry.directChanges)) {
        const idx = key.indexOf('::');
        const sheetId = key.slice(0, idx);
        const address = key.slice(idx + 2);
        if (change.after) {
          edits.push({ sheetId, address, value: change.after.value, formula: change.after.formula });
        } else {
          edits.push({ sheetId, address, value: '', formula: null });
        }
      }
      log.recorded.push({ edits, volatileContextTime: entry.volatileContextTime });
    }
    return log;
  }

  /**
   * Deterministically rebuild a fresh, READ-ONLY workbook as of `version` by
   * replaying recorded batches from the initial snapshot. Each batch reuses its
   * recorded volatile context time, so NOW/TODAY reproduce the historical value
   * rather than the current clock. The returned workbook is independent of the
   * live session and its version equals the requested historical version.
   */
  replayTo(version: number): Workbook {
    const wb = new Workbook(this.sheets);
    wb.load(this.initialCells);
    for (const entry of this.entries) {
      if (entry.version > version) break;
      const rec = this.recorded[this.entries.indexOf(entry)];
      const ctx = { now: new Date(rec.volatileContextTime || Date.now()) };
      wb.applyBatch(rec.edits, ctx);
    }
    return wb;
  }
}
