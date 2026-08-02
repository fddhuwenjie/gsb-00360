import type { CellKey } from './types';
import { parseFormula, FormulaParseError } from './formulaParser';
import { expandRange } from './cellRef';

export interface CellFormulaInfo {
  formula: string;
  dependencies: CellKey[];
  volatile: boolean;
  parseError?: string;
  sheetName?: string;
}

export type SheetResolver = (nameOrId: string) => { id: string; name: string } | undefined;

export class DependencyGraph {
  private outgoing = new Map<CellKey, Set<CellKey>>();
  private incoming = new Map<CellKey, Set<CellKey>>();
  private formulaInfo = new Map<CellKey, CellFormulaInfo>();
  private sheetResolver: SheetResolver;

  constructor(sheetResolver: SheetResolver) {
    this.sheetResolver = sheetResolver;
  }

  setSheetResolver(resolver: SheetResolver): void {
    this.sheetResolver = resolver;
  }

  hasNode(key: CellKey): boolean {
    return this.formulaInfo.has(key);
  }

  getFormulaInfo(key: CellKey): CellFormulaInfo | undefined {
    return this.formulaInfo.get(key);
  }

  getDependents(key: CellKey): CellKey[] {
    const set = this.incoming.get(key);
    return set ? Array.from(set) : [];
  }

  getDependencies(key: CellKey): CellKey[] {
    const set = this.outgoing.get(key);
    return set ? Array.from(set) : [];
  }

  getAllFormulaKeys(): CellKey[] {
    return Array.from(this.formulaInfo.keys());
  }

  removeNode(key: CellKey): void {
    const oldDeps = this.outgoing.get(key);
    if (oldDeps) {
      for (const dep of oldDeps) {
        this.incoming.get(dep)?.delete(key);
      }
      oldDeps.clear();
    }
    this.outgoing.delete(key);
    const dependents = this.incoming.get(key);
    if (dependents) {
      for (const dep of dependents) {
        this.outgoing.get(dep)?.delete(key);
      }
      dependents.clear();
    }
    this.incoming.delete(key);
    this.formulaInfo.delete(key);
  }

  setFormula(key: CellKey, formula: string, currentSheetId: string, force = false): { error?: string } {
    const existing = this.formulaInfo.get(key);
    if (!force && existing && existing.formula === formula) {
      return {};
    }

    let info: CellFormulaInfo;
    try {
      const parsed = parseFormula(formula);
      const deps = this.resolveDependencies(parsed.dependencies, currentSheetId);
      info = {
        formula,
        dependencies: deps,
        volatile: parsed.volatile,
      };
    } catch (e) {
      const code = e instanceof FormulaParseError ? e.code : '#VALUE!';
      info = {
        formula,
        dependencies: [],
        volatile: false,
        parseError: code,
      };
    }

    if (existing) {
      for (const dep of existing.dependencies) {
        this.incoming.get(dep)?.delete(key);
      }
    }

    this.formulaInfo.set(key, info);

    const depSet = new Set<CellKey>();
    for (const dep of info.dependencies) {
      depSet.add(dep);
      let inSet = this.incoming.get(dep);
      if (!inSet) {
        inSet = new Set();
        this.incoming.set(dep, inSet);
      }
      inSet.add(key);
    }
    this.outgoing.set(key, depSet);

    return { error: info.parseError };
  }

  private resolveDependencies(
    raw: { sheetName?: string; ref?: string; range?: string }[],
    currentSheetId: string
  ): CellKey[] {
    const result: CellKey[] = [];
    const seen = new Set<CellKey>();
    for (const item of raw) {
      let sheetId = currentSheetId;
      if (item.sheetName) {
        const resolved = this.sheetResolver(item.sheetName);
        if (!resolved) {
          continue;
        }
        sheetId = resolved.id;
      }
      if (item.range) {
        const cells = expandRange(item.range);
        for (const addr of cells) {
          const key = `${sheetId}!${addr}`;
          if (!seen.has(key)) {
            seen.add(key);
            result.push(key);
          }
        }
      } else if (item.ref) {
        const key = `${sheetId}!${item.ref}`;
        if (!seen.has(key)) {
          seen.add(key);
          result.push(key);
        }
      }
    }
    return result;
  }

  getTransitiveDependents(keys: CellKey[]): { keys: CellKey[]; cycles: { path: CellKey[]; nodes: CellKey[] }[] } {
    const visited = new Set<CellKey>();
    const queue: CellKey[] = [];
    for (const key of keys) {
      const dependents = this.incoming.get(key);
      if (dependents) {
        for (const d of dependents) {
          if (!visited.has(d)) {
            visited.add(d);
            queue.push(d);
          }
        }
      }
    }
    let head = 0;
    while (head < queue.length) {
      const current = queue[head++];
      const dependents = this.incoming.get(current);
      if (!dependents) continue;
      for (const d of dependents) {
        if (!visited.has(d)) {
          visited.add(d);
          queue.push(d);
        }
      }
    }
    return { keys: queue, cycles: [] };
  }

  topologicalOrder(keys: CellKey[]): { order: CellKey[]; cycles: { path: CellKey[]; nodes: CellKey[] }[] } {
    const inSubgraph = new Set(keys);
    const indegree = new Map<CellKey, number>();
    for (const key of keys) {
      let count = 0;
      const deps = this.outgoing.get(key);
      if (deps) {
        for (const dep of deps) {
          if (inSubgraph.has(dep)) {
            count++;
          }
        }
      }
      indegree.set(key, count);
    }
    const queue: CellKey[] = [];
    for (const [key, deg] of indegree) {
      if (deg === 0) queue.push(key);
    }
    const order: CellKey[] = [];
    let head = 0;
    while (head < queue.length) {
      const current = queue[head++];
      order.push(current);
      const dependents = this.incoming.get(current);
      if (!dependents) continue;
      for (const dependent of dependents) {
        if (!inSubgraph.has(dependent)) continue;
        const newDeg = (indegree.get(dependent) ?? 0) - 1;
        indegree.set(dependent, newDeg);
        if (newDeg === 0) queue.push(dependent);
      }
    }

    const cycles: { path: CellKey[]; nodes: CellKey[] }[] = [];
    if (order.length < keys.length) {
      const remaining = keys.filter((k) => !order.includes(k));
      const foundCycles = this.findCyclesInSubgraph(remaining);
      cycles.push(...foundCycles);
    }
    return { order, cycles };
  }

  private findCyclesInSubgraph(nodes: CellKey[]): { path: CellKey[]; nodes: CellKey[] }[] {
    const nodeSet = new Set(nodes);
    const cycles: { path: CellKey[]; nodes: CellKey[] }[] = [];
    const cycleNodes = new Set<CellKey>();
    const state = new Map<CellKey, 0 | 1 | 2>();
    const stack: CellKey[] = [];

    const dfs = (node: CellKey): void => {
      state.set(node, 1);
      stack.push(node);
      const deps = this.outgoing.get(node);
      if (deps) {
        for (const dep of deps) {
          if (!nodeSet.has(dep)) continue;
          const s = state.get(dep) ?? 0;
          if (s === 0) {
            dfs(dep);
          } else if (s === 1) {
            const idx = stack.indexOf(dep);
            if (idx >= 0) {
              const cyclePath = stack.slice(idx);
              cyclePath.push(dep);
              const uniqueNodes = Array.from(new Set(cyclePath));
              if (!uniqueNodes.some((n) => cycleNodes.has(n))) {
                cycles.push({ path: cyclePath, nodes: uniqueNodes });
              }
              for (const n of uniqueNodes) cycleNodes.add(n);
            }
          }
        }
      }
      stack.pop();
      state.set(node, 2);
    };

    for (const node of nodes) {
      if (!state.has(node)) {
        dfs(node);
      }
    }
    return cycles;
  }

  serialize(): Record<string, { formula: string; dependencies: CellKey[]; volatile: boolean; parseError?: string }> {
    const result: Record<string, { formula: string; dependencies: CellKey[]; volatile: boolean; parseError?: string }> = {};
    for (const [key, info] of this.formulaInfo) {
      result[key] = {
        formula: info.formula,
        dependencies: info.dependencies,
        volatile: info.volatile,
        parseError: info.parseError,
      };
    }
    return result;
  }

  size(): number {
    return this.formulaInfo.size;
  }
}
