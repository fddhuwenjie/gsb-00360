/**
 * 公式依赖图。节点使用稳定的 sheetId + cellAddress（NodeId），
 * 与工作表显示名、React、网络层完全解耦。
 *
 * - 单元格引用：精确的有向边 dep -> dependent
 * - 范围引用：按 sheetId 维护范围索引，变更时按坐标命中
 */

import { addrToPos, rangeContains } from './refs';
import type { NodeId, RangeRef } from './refs';

export interface NodeDependencies {
  /** 该节点直接引用的单元格 */
  cellDeps: Set<NodeId>;
  /** 该节点引用的范围（已解析为稳定 sheetId） */
  rangeDeps: RangeRef[];
}

export class DependencyGraph {
  /** dep -> dependents（仅精确单元格边） */
  private directDependents = new Map<NodeId, Set<NodeId>>();
  /** dependent -> 其依赖声明，用于删除/更新边 */
  private nodeDeps = new Map<NodeId, NodeDependencies>();
  /** sheetId -> (dependent -> 该 dependent 在此表上的范围列表) */
  private rangeIndex = new Map<string, Map<NodeId, RangeRef[]>>();

  /** 全量替换某节点的依赖边（公式变更/粘贴/删除时调用）。 */
  setDependencies(node: NodeId, deps: NodeDependencies): void {
    this.removeNode(node);
    this.nodeDeps.set(node, deps);

    for (const dep of deps.cellDeps) {
      let set = this.directDependents.get(dep);
      if (!set) {
        set = new Set();
        this.directDependents.set(dep, set);
      }
      set.add(node);
    }

    for (const range of deps.rangeDeps) {
      let sheetMap = this.rangeIndex.get(range.sheetId);
      if (!sheetMap) {
        sheetMap = new Map();
        this.rangeIndex.set(range.sheetId, sheetMap);
      }
      let list = sheetMap.get(node);
      if (!list) {
        list = [];
        sheetMap.set(node, list);
      }
      list.push(range);
    }
  }

  /** 删除某节点的全部出边（公式改常量、单元格被清除时调用）。 */
  removeNode(node: NodeId): void {
    const deps = this.nodeDeps.get(node);
    if (!deps) return;

    for (const dep of deps.cellDeps) {
      const set = this.directDependents.get(dep);
      if (set) {
        set.delete(node);
        if (set.size === 0) this.directDependents.delete(dep);
      }
    }
    for (const range of deps.rangeDeps) {
      const sheetMap = this.rangeIndex.get(range.sheetId);
      if (!sheetMap) continue;
      const list = sheetMap.get(node);
      if (list) {
        const next = list.filter((r) => r !== range);
        if (next.length === 0) sheetMap.delete(node);
        else sheetMap.set(node, next);
      }
      if (sheetMap.size === 0) this.rangeIndex.delete(range.sheetId);
    }
    this.nodeDeps.delete(node);
  }

  /** 某个单元格内容变化后，其全部直接下游（精确边 + 范围命中）。 */
  dependentsOf(changed: NodeId): Set<NodeId> {
    const result = new Set<NodeId>();
    const direct = this.directDependents.get(changed);
    if (direct) for (const d of direct) result.add(d);

    const { sheetId, addr } = splitId(changed);
    const sheetMap = this.rangeIndex.get(sheetId);
    if (sheetMap) {
      const pos = addrToPos(addr);
      for (const [dependent, ranges] of sheetMap) {
        for (const range of ranges) {
          if (rangeContains(range, pos.row, pos.col)) {
            result.add(dependent);
            break;
          }
        }
      }
    }
    return result;
  }

  /** 收集从 sources 出发的全部传递下游（不含 sources 自身，除非存在环回边）。 */
  transitiveDependents(sources: Iterable<NodeId>): Set<NodeId> {
    const visited = new Set<NodeId>();
    const queue: NodeId[] = [];
    for (const s of sources) {
      for (const d of this.dependentsOf(s)) {
        if (!visited.has(d)) {
          visited.add(d);
          queue.push(d);
        }
      }
    }
    while (queue.length > 0) {
      const current = queue.shift()!;
      for (const d of this.dependentsOf(current)) {
        if (!visited.has(d)) {
          visited.add(d);
          queue.push(d);
        }
      }
    }
    return visited;
  }

  getDependencies(node: NodeId): NodeDependencies | undefined {
    return this.nodeDeps.get(node);
  }

  /** 断言/测试用：某依赖边是否存在（dep -> dependent）。 */
  hasEdge(dep: NodeId, dependent: NodeId): boolean {
    if (this.directDependents.get(dep)?.has(dependent)) return true;
    const { sheetId, addr } = splitId(dep);
    const sheetMap = this.rangeIndex.get(sheetId);
    if (!sheetMap) return false;
    const list = sheetMap.get(dependent);
    if (!list) return false;
    const pos = addrToPos(addr);
    return list.some((r) => rangeContains(r, pos.row, pos.col));
  }

  /** 某 dependent 声明的全部依赖（dep -> dependent 方向求反）。 */
  dependenciesOf(dependent: NodeId): Set<NodeId> {
    const result = new Set<NodeId>();
    const deps = this.nodeDeps.get(dependent);
    if (!deps) return result;
    for (const d of deps.cellDeps) result.add(d);
    for (const range of deps.rangeDeps) {
      // 范围依赖在“求上游”语义下以范围身份记录；调用方需要精确单元格时应结合坐标展开
      result.add(`${range.sheetId}@${range.startRow},${range.startCol}:${range.endRow},${range.endCol}`);
    }
    return result;
  }

  clear(): void {
    this.directDependents.clear();
    this.nodeDeps.clear();
    this.rangeIndex.clear();
  }

  /** 全部依赖边的稳定摘要（字典序排序）。范围边表示为 sheetId@[r1,c1:r2,c2]->dependent。 */
  edges(): string[] {
    const edges: string[] = [];
    for (const [dep, dependents] of this.directDependents) {
      for (const d of dependents) edges.push(`${dep}->${d}`);
    }
    for (const [sheetId, sheetMap] of this.rangeIndex) {
      for (const [dependent, ranges] of sheetMap) {
        for (const r of ranges) {
          edges.push(
            `${sheetId}@[${r.startRow},${r.startCol}:${r.endRow},${r.endCol}]->${dependent}`
          );
        }
      }
    }
    return edges.sort();
  }

  edgeCount(): number {
    let count = 0;
    for (const set of this.directDependents.values()) count += set.size;
    for (const sheetMap of this.rangeIndex.values()) {
      for (const list of sheetMap.values()) count += list.length;
    }
    return count;
  }
}

function splitId(id: NodeId): { sheetId: string; addr: string } {
  const idx = id.indexOf('!');
  return { sheetId: id.slice(0, idx), addr: id.slice(idx + 1) };
}
