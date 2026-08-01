/**
 * Named scenario branches.
 *
 * A branch is forked from any committed mainline `calculationVersion`. It:
 *   - inherits the workbook snapshot AND the dependency graph of that version
 *     (reconstructed by deterministic audit replay),
 *   - carries its OWN monotonically increasing version sequence, and
 *   - is fully isolated: branch edits never touch the mainline workbook.
 *
 * Branches can be compared against the current mainline (inputs, formulas,
 * values, errors, affected nodes) and merged back as ONE atomic batch. The
 * merge is a 3-way merge bound to the branch's common base version:
 *   - a cell changed only on the branch (relative to base) is auto-applied,
 *   - a cell changed on both branch and mainline to DIFFERENT inputs is a
 *     locatable conflict and is never silently overwritten,
 *   - conflicts may be resolved explicitly ('branch' | 'main') by the caller.
 *
 * The merged batch is applied to the live mainline workbook, so it recomputes
 * incrementally against the mainline's LATEST dependency graph — even if the
 * mainline advanced after the branch was created.
 */

import { Workbook, CellEdit, CellInput, SheetMeta } from './workbook';
import { AuditLog } from './audit';
import { makeKey, splitKey, NodeKey } from './address';

/** One recorded branch-local edit batch (for restart replay). */
export interface BranchBatchRecord {
  batchId: string;
  edits: CellEdit[];
  volatileContextTime: string;
}

/** Serializable branch state for export / restart replay. */
export interface BranchState {
  name: string;
  baseVersion: number;
  createdFromContentHash: string;
  batches: BranchBatchRecord[];
}

export interface CellDiff {
  key: NodeKey;
  base: CellInput | null;
  branch: CellInput | null;
  main: CellInput | null;
  branchValue: string;
  branchError?: string;
  mainValue: string;
  mainError?: string;
  /** Classification relative to the common base version. */
  status: 'branch-only' | 'main-only' | 'both-same' | 'conflict' | 'unchanged';
}

export interface BranchComparison {
  branch: string;
  baseVersion: number;
  mainVersion: number;
  diffs: CellDiff[];
  /** Node keys that diverge on both sides (locatable conflicts). */
  conflicts: NodeKey[];
  /** Node keys changed only on the branch (auto-mergeable). */
  autoMergeable: NodeKey[];
}

export interface MergeConflict {
  key: NodeKey;
  base: CellInput | null;
  branch: CellInput | null;
  main: CellInput | null;
}

export interface MergeResult {
  ok: boolean;
  /** Present when ok: the mainline version produced by the atomic merge batch. */
  version?: number;
  batchId: string;
  applied: NodeKey[];
  conflicts: MergeConflict[];
  /** True when this exact merge batch was already applied (idempotent). */
  duplicate?: boolean;
  /** Nodes actually recomputed on the mainline for this merge. */
  recalculated?: NodeKey[];
}

export type ConflictResolution = 'branch' | 'main';

interface Branch {
  name: string;
  baseVersion: number;
  baseCells: CellEdit[];
  baseSheets: SheetMeta[];
  createdFromContentHash: string;
  wb: Workbook;
  audit: AuditLog;
  batches: BranchBatchRecord[];
}

function inputsEqual(a: CellInput | null, b: CellInput | null): boolean {
  if (a === null && b === null) return true;
  if (a === null || b === null) return false;
  return a.value === b.value && (a.formula ?? null) === (b.formula ?? null);
}

/**
 * Manages all branches of a single workbook session. It replays the mainline
 * audit log to reconstruct base states, and depends on a getter for the live
 * mainline workbook so merges always target the latest mainline graph.
 */
export class BranchManager {
  private branches = new Map<string, Branch>();
  private mainAudit: AuditLog;
  private getMain: () => Workbook;

  constructor(mainAudit: AuditLog, getMain: () => Workbook) {
    this.mainAudit = mainAudit;
    this.getMain = getMain;
  }

  hasBranch(name: string): boolean {
    return this.branches.has(name);
  }

  listBranches(): Array<{ name: string; baseVersion: number; branchVersion: number }> {
    return [...this.branches.values()].map((b) => ({
      name: b.name,
      baseVersion: b.baseVersion,
      branchVersion: b.wb.calculationVersion,
    }));
  }

  /** The common base of a branch: its base version + inherited base cells. */
  getBranchBase(name: string): { baseVersion: number; baseCells: CellEdit[] } {
    const b = this.require(name);
    return { baseVersion: b.baseVersion, baseCells: b.baseCells.map((c) => ({ ...c })) };
  }

  /**
   * Create a named branch from a committed mainline version. The branch
   * inherits that version's snapshot + dependency graph via audit replay and
   * starts its own independent version sequence at `baseVersion`.
   */
  createBranch(name: string, baseVersion: number): Branch {
    if (this.branches.has(name)) {
      throw new Error(`branch already exists: ${name}`);
    }
    const replayed = this.mainAudit.replayTo(baseVersion);
    const baseCells = replayed.snapshot().cells;
    const baseSheets = replayed.getSheets();
    const createdFromContentHash = replayed.contentHash();

    // The branch's working workbook is a fresh, independent copy of the base.
    const wb = new Workbook(baseSheets);
    wb.load(baseCells);
    // Independent monotonic sequence, seeded at the base version so branch
    // versions are always > base and never collide with mainline semantics.
    wb.setVersion(baseVersion);

    const audit = new AuditLog(baseSheets, baseCells);

    const branch: Branch = {
      name,
      baseVersion,
      baseCells: baseCells.map((c) => ({ ...c })),
      baseSheets,
      createdFromContentHash,
      wb,
      audit,
      batches: [],
    };
    this.branches.set(name, branch);
    return branch;
  }

  private require(name: string): Branch {
    const b = this.branches.get(name);
    if (!b) throw new Error(`no such branch: ${name}`);
    return b;
  }

  /**
   * Apply an edit batch to a branch ONLY. Uses the branch's independent version
   * sequence and never affects the mainline. Records the batch for restart
   * replay. Returns the branch's new version.
   */
  branchEdit(name: string, batchId: string, edits: CellEdit[], ctxTime?: string): number {
    const branch = this.require(name);
    const now = ctxTime ? new Date(ctxTime) : new Date();
    const result = branch.wb.applyBatch(edits, { now });
    if (!result.isNoOp) {
      const rec: BranchBatchRecord = {
        batchId,
        edits: edits.map((e) => ({ ...e })),
        volatileContextTime: result.volatileContextTime,
      };
      branch.batches.push(rec);
    }
    return branch.wb.calculationVersion;
  }

  getBranchWorkbook(name: string): Workbook {
    return this.require(name).wb;
  }

  /**
   * Compare a branch against the CURRENT mainline. Reports, per cell, the base
   * / branch / main inputs, branch & main computed values+errors, and a status
   * classification relative to the common base version.
   */
  compare(name: string): BranchComparison {
    const branch = this.require(name);
    const main = this.getMain();

    const baseInputs = new Map<NodeKey, CellInput>();
    for (const c of branch.baseCells) {
      baseInputs.set(makeKey(c.sheetId, c.address), { value: c.value, formula: c.formula });
    }
    const branchInputs = branch.wb.getInputs();
    const mainInputs = main.getInputs();

    const keys = new Set<NodeKey>([
      ...baseInputs.keys(),
      ...branchInputs.keys(),
      ...mainInputs.keys(),
    ]);

    const diffs: CellDiff[] = [];
    const conflicts: NodeKey[] = [];
    const autoMergeable: NodeKey[] = [];

    for (const key of [...keys].sort()) {
      const base = baseInputs.get(key) ?? null;
      const br = branchInputs.get(key) ?? null;
      const mn = mainInputs.get(key) ?? null;
      const branchChanged = !inputsEqual(base, br);
      const mainChanged = !inputsEqual(base, mn);

      let status: CellDiff['status'];
      if (!branchChanged && !mainChanged) {
        status = 'unchanged';
      } else if (branchChanged && !mainChanged) {
        status = 'branch-only';
        autoMergeable.push(key);
      } else if (!branchChanged && mainChanged) {
        status = 'main-only';
      } else if (inputsEqual(br, mn)) {
        status = 'both-same';
      } else {
        status = 'conflict';
        conflicts.push(key);
      }

      // Only surface cells that actually differ somewhere.
      if (status === 'unchanged') continue;

      const { sheetId, address } = splitKey(key);
      const brComputed = branch.wb.getComputed(sheetId, address);
      const mnComputed = main.getComputed(sheetId, address);
      diffs.push({
        key,
        base,
        branch: br,
        main: mn,
        branchValue: brComputed?.value ?? '',
        branchError: brComputed?.error,
        mainValue: mnComputed?.value ?? '',
        mainError: mnComputed?.error,
        status,
      });
    }

    return {
      branch: name,
      baseVersion: branch.baseVersion,
      mainVersion: main.calculationVersion,
      diffs,
      conflicts,
      autoMergeable,
    };
  }

  /** Export all branch state for persistence / restart replay. */
  exportBranches(): BranchState[] {
    return [...this.branches.values()].map((b) => ({
      name: b.name,
      baseVersion: b.baseVersion,
      createdFromContentHash: b.createdFromContentHash,
      batches: b.batches.map((r) => ({
        batchId: r.batchId,
        edits: r.edits.map((e) => ({ ...e })),
        volatileContextTime: r.volatileContextTime,
      })),
    }));
  }

  /**
   * Restore branches from exported state by re-creating each from its base
   * version and replaying its recorded batches with their volatile contexts.
   * Deterministic: reproduces identical branch workbooks and content hashes.
   */
  restoreBranches(states: BranchState[]): void {
    for (const st of states) {
      this.createBranch(st.name, st.baseVersion);
      for (const rec of st.batches) {
        this.branchEdit(st.name, rec.batchId, rec.edits, rec.volatileContextTime);
      }
    }
  }

  /** Content hash of a branch's current workbook (for restart verification). */
  branchContentHash(name: string): string {
    return this.require(name).wb.contentHash();
  }

  /**
   * Merge a branch back into the mainline as ONE atomic batch, bound to the
   * branch's common base version.
   *
   * - Cells changed only on the branch are applied.
   * - Cells changed on both sides to different inputs are conflicts. Without an
   *   explicit resolution they are returned (locatable, no silent overwrite)
   *   and NOTHING is applied. With resolutions the chosen side is applied.
   *
   * The batch is applied to the live mainline workbook via `applyMerge`, so it
   * recomputes incrementally against the mainline's latest dependency graph.
   * The merge batchId is deterministic so a repeated merge is idempotent.
   */
  prepareMerge(
    name: string,
    resolutions: Record<NodeKey, ConflictResolution> = {}
  ): { batchId: string; edits: CellEdit[]; conflicts: MergeConflict[] } {
    const branch = this.require(name);
    const cmp = this.compare(name);

    const baseInputs = new Map<NodeKey, CellInput>();
    for (const c of branch.baseCells) {
      baseInputs.set(makeKey(c.sheetId, c.address), { value: c.value, formula: c.formula });
    }
    const branchInputs = branch.wb.getInputs();
    const mainInputs = this.getMain().getInputs();

    const edits: CellEdit[] = [];
    const unresolved: MergeConflict[] = [];

    const toEdit = (key: NodeKey, input: CellInput | null): CellEdit => {
      const { sheetId, address } = splitKey(key);
      return input
        ? { sheetId, address, value: input.value, formula: input.formula }
        : { sheetId, address, value: '', formula: null };
    };

    // Auto-mergeable (branch-only) changes.
    for (const key of cmp.autoMergeable) {
      edits.push(toEdit(key, branchInputs.get(key) ?? null));
    }

    // Conflicts: require explicit resolution, else report as locatable.
    for (const key of cmp.conflicts) {
      const res = resolutions[key];
      if (res === 'branch') {
        edits.push(toEdit(key, branchInputs.get(key) ?? null));
      } else if (res === 'main') {
        // Keep mainline value: no edit needed (it is already there).
      } else {
        unresolved.push({
          key,
          base: baseInputs.get(key) ?? null,
          branch: branchInputs.get(key) ?? null,
          main: mainInputs.get(key) ?? null,
        });
      }
    }

    // Deterministic batchId bound to the branch's common base and its current
    // content — independent of the mainline state. A repeated merge of an
    // unchanged branch therefore yields the SAME id and is deduped by the
    // collaboration layer (no duplicate mainline version).
    const batchId = `merge:${name}@${branch.baseVersion}:${branch.wb.contentHash()}`;

    return { batchId, edits, conflicts: unresolved };
  }
}
