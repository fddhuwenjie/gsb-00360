import { describe, it } from 'node:test';
import assert from 'node:assert';
import {
  createWorkbook,
  applyBatch,
  subscribe,
  getSnapshot,
} from '../src/serverCollab';
import { ClientCollabState } from '../src/clientCollab';
import type { SheetLike, BatchAck } from '../src/types';

function initialWorkbook() {
  const s1: SheetLike = {
    id: 's1',
    name: 'Sheet1',
    cells: {
      A1: { value: '1', formula: null },
      A2: { value: '', formula: '=A1+1' },
      A3: { value: '', formula: '=A2+1' },
      B1: { value: '10', formula: null },
    },
  };
  return createWorkbook('wb1', [s1]);
}

describe('collaboration version protocol', () => {
  it('duplicate and out-of-order broadcasts never regress values or versions', () => {
    const wb = initialWorkbook();
    const client = new ClientCollabState(getSnapshot(wb).sheets, getSnapshot(wb).version);

    const receivedAcks: BatchAck[] = [];
    subscribe(wb, (ack) => receivedAcks.push(ack));

    const { op: op1 } = client.prepareLocalBatch({
      sheetId: 's1',
      cells: { A1: { value: '5', formula: null } },
      clientOpId: 'op1',
    });
    const { ack: ack1 } = applyBatch(wb, op1);

    const { op: op2 } = client.prepareLocalBatch({
      sheetId: 's1',
      cells: { B1: { value: '20', formula: null } },
      clientOpId: 'op2',
    });
    const { ack: ack2 } = applyBatch(wb, op2);

    const first = client.applyServerAck(ack2);
    const second = client.applyServerAck(ack1);
    const duplicate = client.applyServerAck(ack2);

    assert.strictEqual(first.applied, true);
    assert.strictEqual(second.applied, true);
    assert.strictEqual(duplicate.applied, false);
    assert.strictEqual(duplicate.reason, 'duplicate');
    assert.strictEqual(client.getVersion(), ack2.version);
    assert.strictEqual(client.getValue('s1!A3'), '7');
    assert.strictEqual(client.getValue('s1!B1'), '20');
  });

  it('reconnect rebuilds graph from server snapshot then replays unconfirmed local ops', () => {
    const wb = initialWorkbook();
    const snapshot0 = getSnapshot(wb);
    const client = new ClientCollabState(snapshot0.sheets, snapshot0.version);

    const { op: unconfirmedOp } = client.prepareLocalBatch({
      sheetId: 's1',
      cells: { B1: { value: '999', formula: null } },
      clientOpId: 'local-unconfirmed',
    });

    const serverIntermediate = applyBatch(wb, {
      sheetId: 's1',
      cells: { A1: { value: '7', formula: null } },
      clientOpId: 'other-client',
    }).ack;

    const replayed = client.reconnectFromSnapshot({
      version: serverIntermediate.version,
      sheets: getSnapshot(wb).sheets,
    });

    assert.strictEqual(replayed.length, 1, 'unconfirmed local op must be replayed');
    assert.strictEqual(client.getValue('s1!A3'), '9');
    assert.strictEqual(client.getValue('s1!B1'), '999');
    assert.strictEqual(client.hasPending(unconfirmedOp.clientOpId!), true);
  });

  it('two clients editing same cell: server version wins, later write overwrites earlier', () => {
    const wb = initialWorkbook();
    const snapshot = getSnapshot(wb);
    const clientA = new ClientCollabState(snapshot.sheets, snapshot.version);
    const clientB = new ClientCollabState(snapshot.sheets, snapshot.version);

    const { op: opA } = clientA.prepareLocalBatch({
      sheetId: 's1',
      cells: { B1: { value: 'AAA', formula: null } },
      clientOpId: 'A1',
    });
    const { op: opB } = clientB.prepareLocalBatch({
      sheetId: 's1',
      cells: { B1: { value: 'BBB', formula: null } },
      clientOpId: 'B1',
    });

    const ackA = applyBatch(wb, opA).ack;
    const ackB = applyBatch(wb, opB).ack;

    assert.strictEqual(ackA.version < ackB.version, true);
    assert.strictEqual(getSnapshot(wb).values['s1!B1'], 'BBB');

    clientA.applyServerAck(ackA);
    clientA.applyServerAck(ackB);
    clientB.applyServerAck(ackA);
    clientB.applyServerAck(ackB);

    assert.strictEqual(clientA.getValue('s1!B1'), 'BBB');
    assert.strictEqual(clientB.getValue('s1!B1'), 'BBB');
  });

  it('two clients editing different cells merges both changes', () => {
    const wb = initialWorkbook();
    const snapshot = getSnapshot(wb);
    const clientA = new ClientCollabState(snapshot.sheets, snapshot.version);
    const clientB = new ClientCollabState(snapshot.sheets, snapshot.version);

    const { op: opA } = clientA.prepareLocalBatch({
      sheetId: 's1',
      cells: { A1: { value: '100', formula: null } },
      clientOpId: 'A',
    });
    const { op: opB } = clientB.prepareLocalBatch({
      sheetId: 's1',
      cells: { B1: { value: '200', formula: null } },
      clientOpId: 'B',
    });

    const ackA = applyBatch(wb, opA).ack;
    const ackB = applyBatch(wb, opB).ack;

    clientA.applyServerAck(ackA);
    const rebaseResult = clientA.applyServerAck(ackB);
    clientB.applyServerAck(ackA);
    clientB.applyServerAck(ackB);

    assert.strictEqual(rebaseResult.applied, true);
    assert.strictEqual(clientA.getValue('s1!A1'), '100');
    assert.strictEqual(clientA.getValue('s1!B1'), '200');
    assert.strictEqual(clientA.getValue('s1!A3'), '102');
    assert.strictEqual(clientB.getValue('s1!A1'), '100');
    assert.strictEqual(clientB.getValue('s1!B1'), '200');
  });

  it('stale broadcast with lower version is ignored', () => {
    const wb = initialWorkbook();
    const client = new ClientCollabState(getSnapshot(wb).sheets, getSnapshot(wb).version);

    const { op: op1 } = client.prepareLocalBatch({
      sheetId: 's1',
      cells: { A1: { value: '10', formula: null } },
      clientOpId: 'op1',
    });
    const ack1 = applyBatch(wb, op1).ack;
    client.applyServerAck(ack1);

    const stale: BatchAck = {
      batchId: 'stale-batch',
      baseVersion: 0,
      version: 1,
      result: ack1.result,
      appliedCells: { 's1!A1': { value: '0', formula: null } },
    };
    const result = client.applyServerAck(stale);
    assert.strictEqual(result.applied, false);
    assert.strictEqual(result.reason, 'stale');
    assert.strictEqual(client.getValue('s1!A1'), '10');
  });
});
