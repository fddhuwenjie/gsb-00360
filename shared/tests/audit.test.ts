import { describe, it } from 'node:test';
import assert from 'node:assert';
import {
  createWorkbook,
  applyBatch,
  queryAuditLog,
  getAuditEntry,
  getWorkbookSnapshotAtVersion,
  exportAuditLog,
} from '../src/serverCollab';
import { verifyReplay, replayFromInitial } from '../src/replay';
import type { SheetLike } from '../src/types';

function makeWorkbook() {
  const s1: SheetLike = {
    id: 's1',
    name: 'Sheet1',
    cells: {
      A1: { value: '1', formula: null },
      A2: { value: '', formula: '=A1+1' },
      A3: { value: '', formula: '=A2+1' },
      A4: { value: '', formula: '=A3+1' },
      B1: { value: '10', formula: null },
    },
  };
  return createWorkbook('wb-audit', [s1]);
}

describe('calculation audit history', () => {
  it('records initial version with graph summary and empty deltas', () => {
    const wb = makeWorkbook();
    const page = queryAuditLog(wb, {});
    assert.strictEqual(page.total, 1);
    const initial = page.entries[0];
    assert.strictEqual(initial.version, 1);
    assert.strictEqual(initial.noOp, false);
    assert.strictEqual(Object.keys(initial.directInputChanges).length, 0);
    assert.ok(initial.graphSummaryAfter.nodeCount >= 3, 'should have formula nodes');
    assert.ok(initial.graphSummaryAfter.edgeCount >= 3, 'should have dependency edges');
    assert.ok(initial.volatileContext.today.length > 0);
    assert.ok(initial.volatileContext.nowIso.length > 0);
  });

  it('records each atomic batch with direct input changes, affected nodes, recalc order and value deltas', () => {
    const wb = makeWorkbook();
    const beforeVersion = wb.version;

    const { auditEntry, ack } = applyBatch(wb, {
      sheetId: 's1',
      cells: { A1: { value: '10', formula: null } },
      clientOpId: 'op-1',
      baseVersion: beforeVersion,
    });

    assert.ok(auditEntry);
    assert.strictEqual(auditEntry!.version, ack.version);
    assert.strictEqual(auditEntry!.baseVersion, beforeVersion);
    assert.strictEqual(auditEntry!.clientOpId, 'op-1');

    assert.ok(auditEntry!.directInputChanges['s1!A1']);
    assert.strictEqual(auditEntry!.directInputChanges['s1!A1'].before.value, '1');
    assert.strictEqual(auditEntry!.directInputChanges['s1!A1'].after.value, '10');

    assert.ok(auditEntry!.affectedNodes.includes('s1!A2'));
    assert.ok(auditEntry!.affectedNodes.includes('s1!A3'));
    assert.ok(auditEntry!.affectedNodes.includes('s1!A4'));

    assert.ok(auditEntry!.valueDeltas['s1!A1']);
    assert.ok(auditEntry!.valueDeltas['s1!A2']);
    assert.ok(auditEntry!.valueDeltas['s1!A3']);
    assert.ok(auditEntry!.valueDeltas['s1!A4']);
    assert.strictEqual(auditEntry!.valueDeltas['s1!A4'].after.value, '13');

    assert.ok(auditEntry!.recalculationOrder.length >= 3);
    assert.ok(!auditEntry!.recalculationOrder.includes('s1!B1'), 'unrelated cell must not appear');

    assert.ok(auditEntry!.graphSummaryBefore.nodeCount > 0);
    assert.ok(auditEntry!.graphSummaryAfter.nodeCount > 0);
  });

  it('supports pagination via limit/offset and sinceVersion', () => {
    const wb = makeWorkbook();
    for (let i = 0; i < 5; i++) {
      applyBatch(wb, {
        sheetId: 's1',
        cells: { B1: { value: String(100 + i), formula: null } },
        clientOpId: `op-${i}`,
      });
    }

    const page1 = queryAuditLog(wb, { limit: 2, offset: 0 });
    assert.strictEqual(page1.entries.length, 2);
    assert.strictEqual(page1.hasMore, true);
    assert.strictEqual(page1.total, 6);

    const page2 = queryAuditLog(wb, { limit: 2, offset: 2 });
    assert.strictEqual(page2.entries.length, 2);
    assert.strictEqual(page2.entries[0].version > page1.entries[1].version, true);

    const since = queryAuditLog(wb, { sinceVersion: page1.entries[1].version });
    assert.ok(since.entries.every((e) => e.version > page1.entries[1].version));
    assert.strictEqual(since.entries.length, 4);
  });

  it('exports audit entries as JSON-serializable range', () => {
    const wb = makeWorkbook();
    applyBatch(wb, { sheetId: 's1', cells: { A1: { value: '5', formula: null } }, clientOpId: 'exp1' });
    applyBatch(wb, { sheetId: 's1', cells: { A1: { value: '6', formula: null } }, clientOpId: 'exp2' });

    const all = exportAuditLog(wb);
    assert.strictEqual(all.length, 3);

    const range = exportAuditLog(wb, 1, 2);
    assert.strictEqual(range.length, 1);
    assert.strictEqual(range[0].version, 2);

    const json = JSON.stringify(all);
    assert.ok(json.length > 0);
    const parsed = JSON.parse(json);
    assert.strictEqual(parsed.length, 3);
  });

  it('duplicate clientOpId does not create a new audit version', () => {
    const wb = makeWorkbook();
    const op = { sheetId: 's1', cells: { A1: { value: '50', formula: null } }, clientOpId: 'dup-op' };

    const first = applyBatch(wb, op);
    assert.strictEqual(first.skipped, false);
    assert.ok(first.auditEntry);
    const versionAfterFirst = wb.version;

    const second = applyBatch(wb, op);
    assert.strictEqual(second.skipped, true);
    assert.strictEqual(second.skipReason, 'duplicate-client-op');
    assert.strictEqual(second.auditEntry, null);
    assert.strictEqual(wb.version, versionAfterFirst, 'version must not advance on duplicate');

    const entries = queryAuditLog(wb, {});
    assert.strictEqual(entries.total, 2, 'initial + one real batch');
  });

  it('no-op edit (same value/formula) does not create a new audit version or advance version', () => {
    const wb = makeWorkbook();
    const versionBefore = wb.version;

    const result = applyBatch(wb, {
      sheetId: 's1',
      cells: { A1: { value: '1', formula: null } },
      clientOpId: 'noop-1',
    });

    assert.strictEqual(result.skipped, true);
    assert.strictEqual(result.skipReason, 'no-op');
    assert.strictEqual(wb.version, versionBefore, 'version must not advance for no-op edit');

    const entries = queryAuditLog(wb, {});
    assert.strictEqual(entries.total, 1, 'only initial entry remains');
  });

  it('provides read-only historical snapshot at any version without advancing current state', () => {
    const wb = makeWorkbook();
    applyBatch(wb, { sheetId: 's1', cells: { A1: { value: '10', formula: null } }, clientOpId: 'v2' });
    applyBatch(wb, { sheetId: 's1', cells: { A1: { value: '20', formula: null } }, clientOpId: 'v3' });

    const currentVersion = wb.version;
    const snapshot = getWorkbookSnapshotAtVersion(wb, 2);

    assert.ok(snapshot);
    assert.strictEqual(snapshot!.version, 2);
    assert.strictEqual(snapshot!.values['s1!A4'], '13');
    assert.strictEqual(snapshot!.auditVersion, 2);

    assert.strictEqual(wb.version, currentVersion, 'viewing history must not advance live version');
    assert.strictEqual(getWorkbookSnapshotAtVersion(wb, 3)!.values['s1!A4'], '23');
  });

  it('replays from initial snapshot and matches current values, errors and graph summary', () => {
    const wb = makeWorkbook();
    applyBatch(wb, { sheetId: 's1', cells: { A1: { value: '10', formula: null } }, clientOpId: 'r1' });
    applyBatch(wb, { sheetId: 's1', cells: { B1: { value: '=A4', formula: '=A4' } }, clientOpId: 'r2' });
    applyBatch(wb, { sheetId: 's1', cells: { A1: { value: '25', formula: null } }, clientOpId: 'r3' });

    const entries = exportAuditLog(wb);
    const currentSnapshot = getWorkbookSnapshotAtVersion(wb, wb.version)!;

    const verification = verifyReplay(wb.initialSnapshot.sheets, entries, currentSnapshot);
    assert.strictEqual(verification.matches, true, `mismatches: values=${verification.mismatchedValues.join(',')}, errors=${verification.mismatchedErrors.join(',')}, graph=${verification.graphSummaryMatches}`);
    assert.strictEqual(verification.targetVersion, wb.version);
  });

  it('replay reproduces cycle errors at the version where they exist', () => {
    const wb = createWorkbook('wb-cycle', [{
      id: 's1',
      name: 'Sheet1',
      cells: {
        A1: { value: '1', formula: null },
        A2: { value: '', formula: '=A1+1' },
      },
    }]);

    applyBatch(wb, { sheetId: 's1', cells: { A1: { value: '', formula: '=A2' } }, clientOpId: 'cycle1' });
    const entry = getAuditEntry(wb, wb.version);
    assert.ok(entry);
    assert.ok(entry!.cycles.length >= 1, 'cycle must be recorded in audit entry');

    const snapshot = getWorkbookSnapshotAtVersion(wb, wb.version);
    assert.strictEqual(snapshot!.errors['s1!A1'], '#CIRCULAR!');
    assert.strictEqual(snapshot!.errors['s1!A2'], '#CIRCULAR!');

    const replay = replayFromInitial(wb.initialSnapshot.sheets, exportAuditLog(wb), wb.version);
    assert.strictEqual(replay.errors['s1!A1'], '#CIRCULAR!');
    assert.strictEqual(replay.errors['s1!A2'], '#CIRCULAR!');
  });

  it('audit entries use stable sheetId+cellAddress and survive sheet rename', () => {
    const s1: SheetLike = {
      id: 'sheet-stable-id',
      name: 'OriginalName',
      cells: { A1: { value: '5', formula: null }, B1: { value: '', formula: '=A1*2' } },
    };
    const wb = createWorkbook('wb-rename', [s1]);

    wb.engine.updateSheetName('sheet-stable-id', 'RenamedSheet');
    applyBatch(wb, { sheetId: 'sheet-stable-id', cells: { A1: { value: '8', formula: null } }, clientOpId: 'rename-op' });

    const entry = getAuditEntry(wb, wb.version);
    assert.ok(entry);
    assert.ok(entry!.directInputChanges['sheet-stable-id!A1'], 'key must use sheetId not display name');
    assert.ok(entry!.valueDeltas['sheet-stable-id!B1']);
    assert.ok(!JSON.stringify(entry).includes('OriginalName!A1'), 'must not use old display name as key');
  });
});
