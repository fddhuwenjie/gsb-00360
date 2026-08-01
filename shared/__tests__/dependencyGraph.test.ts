import { describe, it, expect } from 'vitest';
import { DependencyGraph } from '../src/dependencyGraph';
import { makeKey } from '../src/cellKey';

const k = (sheet: string, addr: string) => makeKey(sheet, addr);

describe('DependencyGraph', () => {
  it('maintains forward dependencies and reverse dependents', () => {
    const g = new DependencyGraph();
    g.setDependencies(k('s1', 'A1'), [k('s1', 'B1'), k('s1', 'C1')]);
    expect(g.getDependencies(k('s1', 'A1')).size).toBe(2);
    expect(g.getDependents(k('s1', 'B1')).has(k('s1', 'A1'))).toBe(true);
    expect(g.getDependents(k('s1', 'C1')).has(k('s1', 'A1'))).toBe(true);
  });

  it('removes old dependency edges when deps change', () => {
    const g = new DependencyGraph();
    g.setDependencies(k('s1', 'A1'), [k('s1', 'B1')]);
    g.setDependencies(k('s1', 'A1'), [k('s1', 'C1')]);
    expect(g.getDependencies(k('s1', 'A1')).has(k('s1', 'B1'))).toBe(false);
    expect(g.getDependents(k('s1', 'B1')).has(k('s1', 'A1'))).toBe(false);
    expect(g.getDependents(k('s1', 'C1')).has(k('s1', 'A1'))).toBe(true);
  });

  it('computes transitive dependents', () => {
    const g = new DependencyGraph();
    g.setDependencies(k('s1', 'A2'), [k('s1', 'A1')]);
    g.setDependencies(k('s1', 'A3'), [k('s1', 'A2')]);
    g.setDependencies(k('s1', 'A4'), [k('s1', 'A3')]);
    const td = g.getTransitiveDependents([k('s1', 'A1')]);
    expect(td.size).toBe(3);
    expect(td.has(k('s1', 'A2'))).toBe(true);
    expect(td.has(k('s1', 'A4'))).toBe(true);
  });

  it('produces topological order with cycle members excluded', () => {
    const g = new DependencyGraph();
    g.setDependencies(k('s1', 'A2'), [k('s1', 'A1')]);
    g.setDependencies(k('s1', 'A3'), [k('s1', 'A2'), k('s1', 'A4')]);
    g.setDependencies(k('s1', 'A4'), [k('s1', 'A3')]);
    g.setDependencies(k('s1', 'A5'), [k('s1', 'A4')]);

    const { cycleMembers } = g.findCycles([k('s1', 'A1')]);
    expect(cycleMembers.has(k('s1', 'A3'))).toBe(true);
    expect(cycleMembers.has(k('s1', 'A4'))).toBe(true);

    const order = g.topologicalOrder([k('s1', 'A1')], cycleMembers);
    const i1 = order.indexOf(k('s1', 'A1'));
    const i2 = order.indexOf(k('s1', 'A2'));
    const i5 = order.indexOf(k('s1', 'A5'));
    expect(i1).toBeGreaterThanOrEqual(0);
    expect(i2).toBeGreaterThan(i1);
    expect(i5).toBeGreaterThanOrEqual(0);
    expect(order).not.toContain(k('s1', 'A3'));
    expect(order).not.toContain(k('s1', 'A4'));
  });

  it('detects a self-loop as a cycle with locatable path', () => {
    const g = new DependencyGraph();
    g.setDependencies(k('s1', 'A1'), [k('s1', 'A1')]);
    const { cycleMembers, cyclePaths } = g.findCycles([k('s1', 'A1')]);
    expect(cycleMembers.has(k('s1', 'A1'))).toBe(true);
    expect(cyclePaths.length).toBeGreaterThan(0);
    expect(cyclePaths[0][0]).toBe(k('s1', 'A1'));
    expect(cyclePaths[0][cyclePaths[0].length - 1]).toBe(k('s1', 'A1'));
  });

  it('uses stable sheetId+address keys independent of display names', () => {
    const g = new DependencyGraph();
    g.setDependencies(k('sheet-uuid-1', 'A1'), [k('sheet-uuid-2', 'B2')]);
    const deps = g.getDependencies(k('sheet-uuid-1', 'A1'));
    expect([...deps]).toContain(k('sheet-uuid-2', 'B2'));
    expect([...deps].some((d) => d.includes('Sheet1') || d.includes('Sheet2'))).toBe(false);
  });

  it('serializes and restores via snapshot', () => {
    const g = new DependencyGraph();
    g.setDependencies(k('s1', 'A1'), [k('s1', 'B1')]);
    g.setDependencies(k('s1', 'C1'), [k('s1', 'A1')]);
    const snap = g.toSnapshot();
    const g2 = new DependencyGraph();
    g2.loadSnapshot(snap);
    expect(g2.getDependents(k('s1', 'B1')).has(k('s1', 'A1'))).toBe(true);
    expect(g2.getDependencies(k('s1', 'C1')).has(k('s1', 'A1'))).toBe(true);
  });
});
