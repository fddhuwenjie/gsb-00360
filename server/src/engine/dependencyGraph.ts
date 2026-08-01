/**
 * Dependency graph for spreadsheet formulas.
 *
 * Nodes are stable `sheetId::address` keys. An edge A -> B means "B depends on
 * A" (A is a precedent of B, B is a dependent of A). The graph maintains both
 * directions so we can:
 *   - recompute only the transitive dependents of a changed cell, and
 *   - detect cycles and return their full, locatable node paths.
 *
 * The module is pure TypeScript with no engine-evaluation logic: it only knows
 * about edges, ordering, and cycles. This keeps it independent of the value
 * layer, the React UI, and the network.
 */

import { NodeKey } from './address';

export interface CycleInfo {
  /** Every node that participates in at least one cycle. */
  nodes: Set<NodeKey>;
  /** One representative full path per detected cycle, e.g. [A, B, C, A]. */
  paths: NodeKey[][];
}

export class DependencyGraph {
  /** precedents.get(X) = set of nodes X reads (X depends on these). */
  private precedents = new Map<NodeKey, Set<NodeKey>>();
  /** dependents.get(X) = set of nodes that read X (these depend on X). */
  private dependents = new Map<NodeKey, Set<NodeKey>>();

  /** Replace the full precedent set of `node`, updating reverse edges. */
  setDependencies(node: NodeKey, deps: Set<NodeKey>): void {
    const previous = this.precedents.get(node);
    if (previous) {
      for (const p of previous) {
        this.dependents.get(p)?.delete(node);
      }
    }
    if (deps.size === 0) {
      this.precedents.delete(node);
    } else {
      this.precedents.set(node, new Set(deps));
      for (const p of deps) {
        let set = this.dependents.get(p);
        if (!set) {
          set = new Set();
          this.dependents.set(p, set);
        }
        set.add(node);
      }
    }
  }

  /** Remove a node entirely (e.g. formula replaced by a constant/cleared). */
  clearDependencies(node: NodeKey): void {
    this.setDependencies(node, new Set());
  }

  getPrecedents(node: NodeKey): Set<NodeKey> {
    return this.precedents.get(node) ?? new Set();
  }

  getDependents(node: NodeKey): Set<NodeKey> {
    return this.dependents.get(node) ?? new Set();
  }

  /** True if `node` has an outgoing precedent edge (is itself a formula). */
  hasNode(node: NodeKey): boolean {
    return this.precedents.has(node);
  }

  /** All nodes participating in any edge, sorted for determinism. */
  allNodes(): NodeKey[] {
    const set = new Set<NodeKey>();
    for (const n of this.precedents.keys()) set.add(n);
    for (const n of this.dependents.keys()) set.add(n);
    return [...set].sort();
  }

  /**
   * Every dependency edge as a deterministic `precedent->dependent` string,
   * sorted. Used to build a stable dependency-graph summary/fingerprint.
   */
  edgeList(): string[] {
    const edges: string[] = [];
    for (const [dependent, precedents] of this.precedents) {
      for (const p of precedents) {
        edges.push(`${p}->${dependent}`);
      }
    }
    edges.sort();
    return edges;
  }

  /**
   * Compute the set of nodes affected by a change to any node in `seeds`:
   * the seeds themselves plus all transitive dependents. Returned in
   * topological order (a node appears after every precedent that is also in
   * the affected set), so evaluating in this order respects data flow.
   *
   * Nodes that lie on a cycle cannot be topologically ordered; they are
   * appended at the end and reported via `cyclic` so the caller can flag them
   * with a uniform error without blocking the acyclic portion.
   */
  computeRecalcOrder(seeds: Iterable<NodeKey>): {
    order: NodeKey[];
    cyclic: Set<NodeKey>;
  } {
    // 1. Collect the affected set (seeds + transitive dependents).
    const affected = new Set<NodeKey>();
    const stack: NodeKey[] = [];
    for (const s of seeds) {
      if (!affected.has(s)) {
        affected.add(s);
        stack.push(s);
      }
    }
    while (stack.length) {
      const cur = stack.pop()!;
      for (const dep of this.getDependents(cur)) {
        if (!affected.has(dep)) {
          affected.add(dep);
          stack.push(dep);
        }
      }
    }

    // 2. Kahn's algorithm restricted to the affected subgraph. Edge direction
    //    for ordering: precedent -> dependent. In-degree counts precedents
    //    that are themselves in the affected set.
    const indegree = new Map<NodeKey, number>();
    for (const node of affected) {
      let deg = 0;
      for (const p of this.getPrecedents(node)) {
        if (affected.has(p)) deg++;
      }
      indegree.set(node, deg);
    }

    // Deterministic ordering: sort the zero-indegree frontier lexicographically.
    const ready: NodeKey[] = [];
    for (const [node, deg] of indegree) {
      if (deg === 0) ready.push(node);
    }
    ready.sort();

    const order: NodeKey[] = [];
    while (ready.length) {
      const node = ready.shift()!;
      order.push(node);
      const nextReady: NodeKey[] = [];
      for (const dep of this.getDependents(node)) {
        if (!affected.has(dep)) continue;
        const deg = indegree.get(dep)! - 1;
        indegree.set(dep, deg);
        if (deg === 0) nextReady.push(dep);
      }
      if (nextReady.length) {
        nextReady.sort();
        // merge maintaining sorted order
        for (const n of nextReady) {
          let lo = 0;
          let hi = ready.length;
          while (lo < hi) {
            const mid = (lo + hi) >> 1;
            if (ready[mid] < n) lo = mid + 1;
            else hi = mid;
          }
          ready.splice(lo, 0, n);
        }
      }
    }

    // 3. Anything not emitted is part of (or downstream of) a cycle.
    const cyclic = new Set<NodeKey>();
    if (order.length !== affected.size) {
      for (const node of affected) {
        if (!order.includes(node)) cyclic.add(node);
      }
    }

    return { order, cyclic };
  }

  /**
   * Find all cycles reachable from the graph and return, for each, a full
   * locatable path. Uses iterative Tarjan SCC, then for every SCC with a real
   * cycle reconstructs a concrete path via DFS within that component.
   */
  findCycles(): CycleInfo {
    const index = new Map<NodeKey, number>();
    const low = new Map<NodeKey, number>();
    const onStack = new Set<NodeKey>();
    const stack: NodeKey[] = [];
    let counter = 0;
    const sccs: NodeKey[][] = [];

    const allNodes = new Set<NodeKey>();
    for (const n of this.precedents.keys()) allNodes.add(n);
    for (const n of this.dependents.keys()) allNodes.add(n);

    // Iterative Tarjan to avoid stack overflow on long chains.
    for (const start of allNodes) {
      if (index.has(start)) continue;
      const work: { node: NodeKey; iter: Iterator<NodeKey> }[] = [];
      index.set(start, counter);
      low.set(start, counter);
      counter++;
      stack.push(start);
      onStack.add(start);
      work.push({ node: start, iter: this.getPrecedents(start).values() });

      while (work.length) {
        const frame = work[work.length - 1];
        const next = frame.iter.next();
        if (!next.done) {
          const w = next.value;
          if (!index.has(w)) {
            index.set(w, counter);
            low.set(w, counter);
            counter++;
            stack.push(w);
            onStack.add(w);
            work.push({ node: w, iter: this.getPrecedents(w).values() });
          } else if (onStack.has(w)) {
            low.set(frame.node, Math.min(low.get(frame.node)!, index.get(w)!));
          }
        } else {
          work.pop();
          if (work.length) {
            const parent = work[work.length - 1].node;
            low.set(parent, Math.min(low.get(parent)!, low.get(frame.node)!));
          }
          if (low.get(frame.node) === index.get(frame.node)) {
            const comp: NodeKey[] = [];
            let w: NodeKey;
            do {
              w = stack.pop()!;
              onStack.delete(w);
              comp.push(w);
            } while (w !== frame.node);
            sccs.push(comp);
          }
        }
      }
    }

    const cycleNodes = new Set<NodeKey>();
    const paths: NodeKey[][] = [];

    for (const comp of sccs) {
      const isCycle =
        comp.length > 1 ||
        (comp.length === 1 && this.getPrecedents(comp[0]).has(comp[0]));
      if (!isCycle) continue;
      for (const n of comp) cycleNodes.add(n);
      paths.push(this.reconstructCyclePath(comp));
    }

    return { nodes: cycleNodes, paths };
  }

  /** Build a concrete cyclic path A -> ... -> A within a strongly-connected set. */
  private reconstructCyclePath(component: NodeKey[]): NodeKey[] {
    const inComp = new Set(component);
    const start = [...component].sort()[0];
    const parent = new Map<NodeKey, NodeKey>();
    const visited = new Set<NodeKey>();
    const stack: NodeKey[] = [start];
    visited.add(start);

    // DFS along precedent edges staying inside the component until we return
    // to `start`, then walk parents back to form the path.
    while (stack.length) {
      const cur = stack.pop()!;
      for (const p of this.getPrecedents(cur)) {
        if (!inComp.has(p)) continue;
        if (p === start) {
          // Found a cycle cur -> ... -> start -> cur (edge cur depends on start? )
          const path: NodeKey[] = [cur];
          let node = cur;
          while (node !== start) {
            node = parent.get(node)!;
            path.push(node);
          }
          path.reverse(); // start ... cur
          path.push(start); // close the loop
          return path;
        }
        if (!visited.has(p)) {
          visited.add(p);
          parent.set(p, cur);
          stack.push(p);
        }
      }
    }

    // Fallback (should not happen for a real SCC): just close on itself.
    return [start, start];
  }
}
