import { makeKey } from './cellKey';
import type { CellAddress } from './types';

export class DependencyGraph {
  private dependencies: Map<string, Set<string>> = new Map();
  private dependents: Map<string, Set<string>> = new Map();
  private nodes: Set<string> = new Set();

  addNode(key: string): void {
    this.nodes.add(key);
    if (!this.dependencies.has(key)) this.dependencies.set(key, new Set());
    if (!this.dependents.has(key)) this.dependents.set(key, new Set());
  }

  hasNode(key: string): boolean {
    return this.nodes.has(key);
  }

  clear(): void {
    this.dependencies.clear();
    this.dependents.clear();
    this.nodes.clear();
  }

  removeNode(key: string): void {
    const deps = this.dependencies.get(key);
    if (deps) {
      for (const dep of deps) {
        this.dependents.get(dep)?.delete(key);
      }
    }
    const dependents = this.dependents.get(key);
    if (dependents) {
      for (const dep of dependents) {
        this.dependencies.get(dep)?.delete(key);
      }
    }
    this.dependencies.delete(key);
    this.dependents.delete(key);
    this.nodes.delete(key);
  }

  setDependencies(key: string, deps: Iterable<string>): void {
    this.addNode(key);
    const oldDeps = this.dependencies.get(key)!;
    for (const dep of oldDeps) {
      if (!contains(deps, dep)) {
        this.dependents.get(dep)?.delete(key);
      }
    }
    const newSet = new Set<string>();
    for (const dep of deps) {
      newSet.add(dep);
      this.addNode(dep);
      if (!oldDeps.has(dep)) {
        this.dependents.get(dep)!.add(key);
      }
    }
    for (const dep of oldDeps) {
      if (!newSet.has(dep)) {
        this.dependents.get(dep)?.delete(key);
      }
    }
    this.dependencies.set(key, newSet);
  }

  getDependencies(key: string): ReadonlySet<string> {
    return this.dependencies.get(key) ?? new Set();
  }

  getDependents(key: string): ReadonlySet<string> {
    return this.dependents.get(key) ?? new Set();
  }

  getTransitiveDependents(keys: Iterable<string>): Set<string> {
    const result = new Set<string>();
    const stack = [...keys];
    while (stack.length) {
      const key = stack.pop()!;
      const direct = this.dependents.get(key);
      if (!direct) continue;
      for (const dep of direct) {
        if (!result.has(dep)) {
          result.add(dep);
          stack.push(dep);
        }
      }
    }
    return result;
  }

  allNodes(): IterableIterator<string> {
    return this.nodes.values();
  }

  findCycles(seedKeys: Iterable<string>): {
    cycleMembers: Set<string>;
    cyclePaths: string[][];
  } {
    const affected = new Set<string>(seedKeys);
    for (const s of seedKeys) {
      const trans = this.getTransitiveDependents([s]);
      for (const t of trans) affected.add(t);
    }

    const sccs = this.tarjanSCC(affected);
    const cycleMembers = new Set<string>();
    const cyclePaths: string[][] = [];

    for (const scc of sccs) {
      if (scc.length === 1) {
        const node = scc[0];
        if (this.dependencies.get(node)?.has(node)) {
          cycleMembers.add(node);
          cyclePaths.push([node, node]);
        }
      } else {
        for (const n of scc) cycleMembers.add(n);
        const path = this.extractCyclePath(scc, affected);
        if (path) cyclePaths.push(path);
      }
    }

    return { cycleMembers, cyclePaths };
  }

  private extractCyclePath(scc: string[], affected: Set<string>): string[] | null {
    const sccSet = new Set(scc);
    const start = scc[0];
    const path: string[] = [];
    const visited = new Set<string>();

    const dfs = (node: string): boolean => {
      path.push(node);
      visited.add(node);
      const deps = this.dependencies.get(node);
      if (deps) {
        for (const dep of deps) {
          if (!affected.has(dep) || !sccSet.has(dep)) continue;
          if (dep === start && path.length > 1) {
            path.push(start);
            return true;
          }
          if (!visited.has(dep)) {
            if (dfs(dep)) return true;
          }
        }
      }
      path.pop();
      return false;
    };

    if (dfs(start)) return path;
    return scc.concat(scc[0]);
  }

  private tarjanSCC(nodeSet: Set<string>): string[][] {
    let index = 0;
    const indices = new Map<string, number>();
    const lowlink = new Map<string, number>();
    const stack: string[] = [];
    const onStack = new Set<string>();
    const result: string[][] = [];

    const strongConnect = (v: string) => {
      const iterativeStack: { node: string; iter: Iterator<string> | undefined }[] = [];
      indices.set(v, index);
      lowlink.set(v, index);
      index++;
      stack.push(v);
      onStack.add(v);
      iterativeStack.push({ node: v, iter: this.dependents.get(v)?.[Symbol.iterator]() });

      while (iterativeStack.length) {
        const frame = iterativeStack[iterativeStack.length - 1];
        if (!frame.iter) {
          iterativeStack.pop();
          continue;
        }
        const next = frame.iter.next();
        if (next.done) {
          if (lowlink.get(frame.node) === indices.get(frame.node)) {
            const component: string[] = [];
            let w: string;
            do {
              w = stack.pop()!;
              onStack.delete(w);
              component.push(w);
            } while (w !== frame.node);
            result.push(component);
          }
          iterativeStack.pop();
          if (iterativeStack.length) {
            const parent = iterativeStack[iterativeStack.length - 1].node;
            lowlink.set(
              parent,
              Math.min(lowlink.get(parent)!, lowlink.get(frame.node)!)
            );
          }
          continue;
        }
        const w = next.value;
        if (!nodeSet.has(w)) continue;
        if (!indices.has(w)) {
          indices.set(w, index);
          lowlink.set(w, index);
          index++;
          stack.push(w);
          onStack.add(w);
          iterativeStack.push({ node: w, iter: this.dependents.get(w)?.[Symbol.iterator]() });
        } else if (onStack.has(w)) {
          lowlink.set(frame.node, Math.min(lowlink.get(frame.node)!, indices.get(w)!));
        }
      }
    };

    for (const node of nodeSet) {
      if (!indices.has(node)) strongConnect(node);
    }
    return result;
  }

  topologicalOrder(seedKeys: Iterable<string>, cycleMembers: Set<string>): string[] {
    const affected = new Set<string>(seedKeys);
    for (const s of seedKeys) {
      const trans = this.getTransitiveDependents([s]);
      for (const t of trans) affected.add(t);
    }
    for (const s of seedKeys) affected.add(s);

    const indegree = new Map<string, number>();
    for (const node of affected) {
      if (cycleMembers.has(node)) {
        indegree.set(node, -1);
        continue;
      }
      let count = 0;
      const deps = this.dependencies.get(node);
      if (deps) {
        for (const dep of deps) {
          if (affected.has(dep) && !cycleMembers.has(dep)) {
            count++;
          }
        }
      }
      indegree.set(node, count);
    }

    const queue: string[] = [];
    for (const node of affected) {
      if (indegree.get(node) === 0) queue.push(node);
    }

    const order: string[] = [];
    while (queue.length) {
      const node = queue.shift()!;
      order.push(node);
      const dependents = this.dependents.get(node);
      if (!dependents) continue;
      for (const dep of dependents) {
        if (!affected.has(dep)) continue;
        if (cycleMembers.has(dep)) continue;
        const remaining = (indegree.get(dep) ?? 0) - 1;
        indegree.set(dep, remaining);
        if (remaining === 0) queue.push(dep);
      }
    }

    return order;
  }

  toSnapshot(): { dependencies: Record<string, string[]> } {
    const dependencies: Record<string, string[]> = {};
    for (const [key, deps] of this.dependencies) {
      dependencies[key] = [...deps];
    }
    return { dependencies };
  }

  summary(): { nodeCount: number; edgeCount: number; formulaNodeCount: number } {
    let edgeCount = 0;
    for (const deps of this.dependencies.values()) {
      edgeCount += deps.size;
    }
    let formulaNodeCount = 0;
    for (const deps of this.dependencies.values()) {
      if (deps.size > 0) formulaNodeCount++;
    }
    return {
      nodeCount: this.nodes.size,
      edgeCount,
      formulaNodeCount,
    };
  }

  static fromSnapshot(snapshot: { dependencies: Record<string, string[]> }): DependencyGraph {
    const graph = new DependencyGraph();
    for (const [key, deps] of Object.entries(snapshot.dependencies)) {
      graph.setDependencies(key, deps);
    }
    return graph;
  }

  loadSnapshot(snapshot: { dependencies: Record<string, string[]> }): void {
    this.clear();
    for (const [key, deps] of Object.entries(snapshot.dependencies)) {
      this.setDependencies(key, deps);
    }
  }
}

function contains<T>(iter: Iterable<T>, value: T): boolean {
  for (const v of iter) if (v === value) return true;
  return false;
}

export function keyFor(sheetId: string, address: CellAddress): string {
  return makeKey(sheetId, address);
}
