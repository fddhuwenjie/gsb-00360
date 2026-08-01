import { describe, it, expect } from 'vitest';
import {
  CalcEngine,
  AuditHistory,
  redactIdentity,
  makeKey,
  CIRCULAR_ERROR,
  type SheetInfo,
} from '../src';

const sheets: SheetInfo[] = [
  { id: 's1', name: 'Sheet1' },
  { id: 's2', name: 'Sheet2' },
];

function setupEngineWithBaseline(): CalcEngine {
  const e = new CalcEngine(sheets);
  e.applyBatch([
    { sheetId: 's1', address: 'A1', value: '10', formula: null },
    { sheetId: 's1', address: 'A2', value: '', formula: '=A1+5' },
  ], { now: 1000 });
  e.version = 0;
  e.auditHistory.reset();
  e.auditHistory.setBaseline(e.cells, e.sheets, e.graph, 1000);
  return e;
}

function recordFromResult(
  engine: CalcEngine,
  result: ReturnType<CalcEngine['applyBatch'] extends (...args: any) => infer R ? () => R : never> | any,
  origin = 'client-abc'
) {
  engine.auditHistory.record({
    version: result.version,
    batchId: `batch-${result.version}`,
    origin,
    changes: result.changes,
    results: result.results,
    result: {
      recalculatedKeys: result.recalculatedKeys,
      recalculationOrder: result.recalculationOrder,
      affectedCount: result.affectedCount,
      cyclePaths: result.cyclePaths,
      beforeStates: result.beforeStates,
      afterStates: result.afterStates,
      directChangeKeys: result.directChangeKeys,
      volatileNow: result.volatileNow,
      graphSummary: result.graphSummary,
    },
  });
}

describe('AuditHistory - entry fields', () => {
  it('records version, direct changes with before/after, affected nodes, recalc order, volatile context, graph summary', () => {
    const e = setupEngineWithBaseline();
    const result = e.applyBatch(
      [{ sheetId: 's1', address: 'A1', value: '20', formula: null }],
      { now: 5000 }
    );
    e.auditHistory.record({
      version: result.version,
      batchId: 'b1',
      origin: 'user-123',
      changes: result.changes,
      results: result.results,
      result: {
        recalculatedKeys: result.recalculatedKeys,
        recalculationOrder: result.recalculationOrder,
        affectedCount: result.affectedCount,
        cyclePaths: result.cyclePaths,
        beforeStates: result.beforeStates,
        afterStates: result.afterStates,
        directChangeKeys: result.directChangeKeys,
        volatileNow: result.volatileNow,
        graphSummary: result.graphSummary,
      },
    });

    const entry = e.auditHistory.getEntry(1)!;
    expect(entry).toBeDefined();
    expect(entry.version).toBe(1);
    expect(entry.batchId).toBe('b1');
    expect(entry.volatileNow).toBe(5000);
    expect(entry.affectedCount).toBe(2);
    expect(entry.affectedNodes).toContain(makeKey('s1', 'A2'));
    expect(entry.recalculationOrder.length).toBeGreaterThan(0);
    expect(entry.recalculationOrder.indexOf(makeKey('s1', 'A2'))).toBeGreaterThanOrEqual(0);
    expect(entry.graphSummary.nodeCount).toBeGreaterThan(0);
    expect(entry.graphSummary.edgeCount).toBeGreaterThan(0);

    expect(entry.directChanges.length).toBe(1);
    const dc = entry.directChanges[0];
    expect(dc.sheetId).toBe('s1');
    expect(dc.address).toBe('A1');
    expect(dc.before?.computed).toBe('10');
    expect(dc.after?.computed).toBe('20');

    expect(e.getComputedValue('s1', 'A2')).toBe('25');
  });

  it('records complete cycle paths in audit entry', () => {
    const e = setupEngineWithBaseline();
    const result = e.applyBatch([
      { sheetId: 's1', address: 'A1', value: '', formula: '=A1+1' },
    ], { now: 2000 });
    e.auditHistory.record({
      version: result.version,
      batchId: 'b-cycle',
      origin: 'user-x',
      changes: result.changes,
      results: result.results,
      result: {
        recalculatedKeys: result.recalculatedKeys,
        recalculationOrder: result.recalculationOrder,
        affectedCount: result.affectedCount,
        cyclePaths: result.cyclePaths,
        beforeStates: result.beforeStates,
        afterStates: result.afterStates,
        directChangeKeys: result.directChangeKeys,
        volatileNow: result.volatileNow,
        graphSummary: result.graphSummary,
      },
    });

    const entry = e.auditHistory.getEntry(1)!;
    expect(entry.cyclePaths.length).toBeGreaterThan(0);
    const path = entry.cyclePaths[0];
    expect(path[0]).toBe(makeKey('s1', 'A1'));
    expect(path[path.length - 1]).toBe(makeKey('s1', 'A1'));
    expect(e.getComputedValue('s1', 'A1')).toBe(CIRCULAR_ERROR);
  });
});

describe('AuditHistory - identity redaction', () => {
  it('redacts raw client IDs into consistent pseudonyms', () => {
    const p1 = redactIdentity('550e8400-e29b-41d4-a716-446655440000');
    const p2 = redactIdentity('550e8400-e29b-41d4-a716-446655440000');
    const p3 = redactIdentity('different-client-id');

    expect(p1).toMatch(/^u-[0-9a-f]{8}$/);
    expect(p1).toBe(p2);
    expect(p1).not.toBe(p3);
    expect(p1).not.toContain('550e8400');
  });

  it('returns null for null/undefined origin', () => {
    expect(redactIdentity(null)).toBeNull();
    expect(redactIdentity(undefined)).toBeNull();
  });

  it('audit entry stores redacted origin, never raw client ID', () => {
    const e = setupEngineWithBaseline();
    const result = e.applyBatch(
      [{ sheetId: 's1', address: 'A1', value: '99', formula: null }],
      { now: 3000 }
    );
    e.auditHistory.record({
      version: result.version,
      batchId: 'b-redact',
      origin: 'secret-client-uuid-12345',
      changes: result.changes,
      results: result.results,
      result: {
        recalculatedKeys: result.recalculatedKeys,
        recalculationOrder: result.recalculationOrder,
        affectedCount: result.affectedCount,
        cyclePaths: result.cyclePaths,
        beforeStates: result.beforeStates,
        afterStates: result.afterStates,
        directChangeKeys: result.directChangeKeys,
        volatileNow: result.volatileNow,
        graphSummary: result.graphSummary,
      },
    });

    const entry = e.auditHistory.getEntry(1)!;
    expect(entry.origin).toMatch(/^u-[0-9a-f]{8}$/);
    expect(entry.origin).not.toContain('secret-client-uuid');
  });
});

describe('AuditHistory - stable keys survive sheet rename', () => {
  it('uses stable sheetId::address keys that do not change when display name changes', () => {
    const e = setupEngineWithBaseline();
    const result = e.applyBatch([
      { sheetId: 's2', address: 'B1', value: '', formula: '=Sheet1!A1' },
    ], { now: 4000 });
    e.auditHistory.record({
      version: result.version,
      batchId: 'b-rename',
      origin: 'u1',
      changes: result.changes,
      results: result.results,
      result: {
        recalculatedKeys: result.recalculatedKeys,
        recalculationOrder: result.recalculationOrder,
        affectedCount: result.affectedCount,
        cyclePaths: result.cyclePaths,
        beforeStates: result.beforeStates,
        afterStates: result.afterStates,
        directChangeKeys: result.directChangeKeys,
        volatileNow: result.volatileNow,
        graphSummary: result.graphSummary,
      },
    });

    const entry = e.auditHistory.getEntry(1)!;
    const allKeys = [
      ...entry.affectedNodes,
      ...entry.directChanges.map((d) => makeKey(d.sheetId, d.address)),
    ];
    for (const key of allKeys) {
      expect(key).toMatch(/^s[12]::[A-Z]+\d+$/);
      expect(key).not.toContain('Sheet1');
      expect(key).not.toContain('Sheet2');
    }

    e.setSheets([{ id: 's1', name: 'Renamed' }, { id: 's2', name: 'AlsoRenamed' }]);
    const mat = e.auditHistory.materialize(1);
    const matKeys = Object.keys(mat.cells);
    for (const key of matKeys) {
      expect(key).toMatch(/^s[12]::/);
      expect(key).not.toContain('Renamed');
    }
    expect(mat.cells[makeKey('s2', 'B1')]?.computed).toBe('10');
  });
});

describe('AuditHistory - no-op and duplicate dedup', () => {
  it('does not create an audit version for no-change edits', () => {
    const e = setupEngineWithBaseline();
    const before = e.version;
    const result = e.applyBatch(
      [{ sheetId: 's1', address: 'A1', value: '10', formula: null }],
      { now: 5000 }
    );
    expect(result.isNoOp).toBe(true);
    expect(e.version).toBe(before);
    expect(e.auditHistory.size).toBe(0);
  });

  it('does not create a duplicate audit entry for the same batchId', () => {
    const e = setupEngineWithBaseline();
    const r1 = e.applyBatch(
      [{ sheetId: 's1', address: 'A1', value: '30', formula: null }],
      { now: 5000 }
    );
    const input = {
      version: r1.version,
      batchId: 'dup-batch',
      origin: 'u1',
      changes: r1.changes,
      results: r1.results,
      result: {
        recalculatedKeys: r1.recalculatedKeys,
        recalculationOrder: r1.recalculationOrder,
        affectedCount: r1.affectedCount,
        cyclePaths: r1.cyclePaths,
        beforeStates: r1.beforeStates,
        afterStates: r1.afterStates,
        directChangeKeys: r1.directChangeKeys,
        volatileNow: r1.volatileNow,
        graphSummary: r1.graphSummary,
      },
    };
    const first = e.auditHistory.record(input);
    const second = e.auditHistory.record(input);
    expect(first).not.toBeNull();
    expect(second).toBeNull();
    expect(e.auditHistory.size).toBe(1);
  });

  it('volatile formula re-evaluation creates a new version (not a no-op)', () => {
    const e = setupEngineWithBaseline();
    e.applyBatch(
      [{ sheetId: 's1', address: 'D1', value: '', formula: '=NOW()' }],
      { now: 1000 }
    );
    const before = e.version;
    const r = e.applyBatch(
      [{ sheetId: 's1', address: 'D1', value: '', formula: '=NOW()' }],
      { now: 99999 }
    );
    expect(r.isNoOp).toBe(false);
    expect(e.version).toBeGreaterThan(before);
  });
});

describe('AuditHistory - pagination', () => {
  it('paginates entries with offset, limit, total, and hasMore', () => {
    const e = setupEngineWithBaseline();
    for (let i = 0; i < 5; i++) {
      const r = e.applyBatch(
        [{ sheetId: 's1', address: 'A1', value: String(i + 1), formula: null }],
        { now: 6000 + i }
      );
      e.auditHistory.record({
        version: r.version,
        batchId: `p${i}`,
        origin: 'u1',
        changes: r.changes,
        results: r.results,
        result: {
          recalculatedKeys: r.recalculatedKeys,
          recalculationOrder: r.recalculationOrder,
          affectedCount: r.affectedCount,
          cyclePaths: r.cyclePaths,
          beforeStates: r.beforeStates,
          afterStates: r.afterStates,
          directChangeKeys: r.directChangeKeys,
          volatileNow: r.volatileNow,
          graphSummary: r.graphSummary,
        },
      });
    }

    const page1 = e.auditHistory.listVersions({ offset: 0, limit: 2 });
    expect(page1.entries.length).toBe(2);
    expect(page1.total).toBe(5);
    expect(page1.hasMore).toBe(true);
    expect(page1.entries[0].version).toBe(1);

    const page3 = e.auditHistory.listVersions({ offset: 4, limit: 2 });
    expect(page3.entries.length).toBe(1);
    expect(page3.hasMore).toBe(false);

    const desc = e.auditHistory.listVersionsDesc({ offset: 0, limit: 3 });
    expect(desc.entries[0].version).toBe(5);
    expect(desc.entries[2].version).toBe(3);
  });
});

describe('AuditHistory - export', () => {
  it('exports baseline and all entries with no raw identity', () => {
    const e = setupEngineWithBaseline();
    const r = e.applyBatch(
      [{ sheetId: 's1', address: 'A1', value: '77', formula: null }],
      { now: 7000 }
    );
    e.auditHistory.record({
      version: r.version,
      batchId: 'exp1',
      origin: 'raw-secret-id',
      changes: r.changes,
      results: r.results,
      result: {
        recalculatedKeys: r.recalculatedKeys,
        recalculationOrder: r.recalculationOrder,
        affectedCount: r.affectedCount,
        cyclePaths: r.cyclePaths,
        beforeStates: r.beforeStates,
        afterStates: r.afterStates,
        directChangeKeys: r.directChangeKeys,
        volatileNow: r.volatileNow,
        graphSummary: r.graphSummary,
      },
    });

    const exported = e.auditHistory.exportAll();
    expect(exported.baseline).not.toBeNull();
    expect(exported.baseline!.version).toBe(0);
    expect(exported.entries.length).toBe(1);
    expect(exported.exportedAt).toBeGreaterThan(0);
    expect(exported.entries[0].origin).not.toBe('raw-secret-id');
    expect(exported.entries[0].origin).toMatch(/^u-/);
  });
});

describe('AuditHistory - read-only materialization and replay', () => {
  it('materializes any version without advancing the live version or triggering volatile recalc', () => {
    const e = setupEngineWithBaseline();
    const r1 = e.applyBatch(
      [{ sheetId: 's1', address: 'D1', value: '', formula: '=NOW()' }],
      { now: 1111 }
    );
    e.auditHistory.record({
      version: r1.version,
      batchId: 'v1',
      origin: 'u1',
      changes: r1.changes,
      results: r1.results,
      result: {
        recalculatedKeys: r1.recalculatedKeys,
        recalculationOrder: r1.recalculationOrder,
        affectedCount: r1.affectedCount,
        cyclePaths: r1.cyclePaths,
        beforeStates: r1.beforeStates,
        afterStates: r1.afterStates,
        directChangeKeys: r1.directChangeKeys,
        volatileNow: r1.volatileNow,
        graphSummary: r1.graphSummary,
      },
    });
    const r2 = e.applyBatch(
      [{ sheetId: 's1', address: 'A1', value: '50', formula: null }],
      { now: 2222 }
    );
    recordFromResult(e, r2);

    const liveVersion = e.version;
    const liveNow = e.volatile.now;

    const mat = e.auditHistory.materialize(1);
    expect(mat.version).toBe(1);
    expect(mat.cells[makeKey('s1', 'D1')]?.computed).toBe('1111');

    expect(e.version).toBe(liveVersion);
    expect(e.volatile.now).toBe(liveNow);
    expect(mat.cells[makeKey('s1', 'A1')]?.computed).toBe('10');
  });

  it('replaying from baseline through all versions produces same values, errors, and graph summary as live', () => {
    const e = setupEngineWithBaseline();

    const edits: { sheetId: string; address: string; value: string; formula: string | null }[] = [
      { sheetId: 's1', address: 'A1', value: '5', formula: null },
      { sheetId: 's1', address: 'B1', value: '', formula: '=A1*3' },
      { sheetId: 's1', address: 'C1', value: '', formula: '=B1+A1' },
      { sheetId: 's2', address: 'A1', value: '', formula: '=SUM(Sheet1!A1:C1)' },
      { sheetId: 's1', address: 'A1', value: '8', formula: null },
    ];

    for (let i = 0; i < edits.length; i++) {
      const r = e.applyBatch([edits[i]], { now: 10000 + i * 100 });
      e.auditHistory.record({
        version: r.version,
        batchId: `replay-${i}`,
        origin: 'replayer',
        changes: r.changes,
        results: r.results,
        result: {
          recalculatedKeys: r.recalculatedKeys,
          recalculationOrder: r.recalculationOrder,
          affectedCount: r.affectedCount,
          cyclePaths: r.cyclePaths,
          beforeStates: r.beforeStates,
          afterStates: r.afterStates,
          directChangeKeys: r.directChangeKeys,
          volatileNow: r.volatileNow,
          graphSummary: r.graphSummary,
        },
      });
    }

    const latestVersion = e.version;
    const mat = e.auditHistory.materialize(latestVersion);

    for (const [key, liveState] of e.cells) {
      const matCell = mat.cells[key];
      expect(matCell).toBeDefined();
      expect(matCell!.computed).toBe(liveState.computed);
      expect(matCell!.error).toBe(liveState.error);
      expect(matCell!.formula).toBe(liveState.formula);
      expect(matCell!.value).toBe(liveState.value);
    }

    const liveSummary = e.graph.summary();
    expect(mat.graphSummary.nodeCount).toBe(liveSummary.nodeCount);
    expect(mat.graphSummary.edgeCount).toBe(liveSummary.edgeCount);
    expect(mat.graphSummary.formulaNodeCount).toBe(liveSummary.formulaNodeCount);
  });

  it('replay preserves cycle errors at the version where they existed', () => {
    const e = setupEngineWithBaseline();
    const r1 = e.applyBatch(
      [{ sheetId: 's1', address: 'A1', value: '', formula: '=A2+1' }],
      { now: 100 }
    );
    e.auditHistory.record({
      version: r1.version,
      batchId: 'cyc1',
      origin: 'u1',
      changes: r1.changes,
      results: r1.results,
      result: {
        recalculatedKeys: r1.recalculatedKeys,
        recalculationOrder: r1.recalculationOrder,
        affectedCount: r1.affectedCount,
        cyclePaths: r1.cyclePaths,
        beforeStates: r1.beforeStates,
        afterStates: r1.afterStates,
        directChangeKeys: r1.directChangeKeys,
        volatileNow: r1.volatileNow,
        graphSummary: r1.graphSummary,
      },
    });
    const r2 = e.applyBatch(
      [{ sheetId: 's1', address: 'A2', value: '', formula: '=A1+1' }],
      { now: 200 }
    );
    e.auditHistory.record({
      version: r2.version,
      batchId: 'cyc2',
      origin: 'u1',
      changes: r2.changes,
      results: r2.results,
      result: {
        recalculatedKeys: r2.recalculatedKeys,
        recalculationOrder: r2.recalculationOrder,
        affectedCount: r2.affectedCount,
        cyclePaths: r2.cyclePaths,
        beforeStates: r2.beforeStates,
        afterStates: r2.afterStates,
        directChangeKeys: r2.directChangeKeys,
        volatileNow: r2.volatileNow,
        graphSummary: r2.graphSummary,
      },
    });

    const mat = e.auditHistory.materialize(2);
    expect(mat.cells[makeKey('s1', 'A1')]?.error).toBe(CIRCULAR_ERROR);
    expect(mat.cells[makeKey('s1', 'A2')]?.error).toBe(CIRCULAR_ERROR);
    expect(mat.cyclePaths.length).toBeGreaterThan(0);
  });
});
