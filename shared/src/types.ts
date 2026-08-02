export interface Cell {
  value: string;
  formula: string | null;
}

export interface SheetMeta {
  id: string;
  name: string;
  index?: number;
}

export interface SheetLike {
  id: string;
  name: string;
  cells: Record<string, Cell>;
}

export type CellKey = string;

export function makeCellKey(sheetId: string, address: string): CellKey {
  return `${sheetId}!${address.toUpperCase()}`;
}

export function parseCellKey(key: CellKey): { sheetId: string; address: string } {
  const idx = key.indexOf('!');
  if (idx < 0) {
    throw new Error(`Invalid cell key: ${key}`);
  }
  return { sheetId: key.substring(0, idx), address: key.substring(idx + 1).toUpperCase() };
}

export interface CalculationResult {
  values: Record<CellKey, string>;
  errors: Record<CellKey, string>;
  calculationVersion: number;
  recalculatedKeys: CellKey[];
  cycles: CycleInfo[];
  changedKeys: CellKey[];
  durationMs: number;
}

export interface CycleInfo {
  path: CellKey[];
  nodes: CellKey[];
}

export interface BatchOperation {
  sheetId: string;
  cells: Record<string, { value: string; formula: string | null }>;
  clientOpId?: string;
  baseVersion?: number;
}

export interface BatchAck {
  batchId: string;
  clientOpId?: string;
  baseVersion: number;
  version: number;
  result: CalculationResult;
  appliedCells: Record<CellKey, { value: string; formula: string | null }>;
}

export interface CellDelta {
  before: { value: string; formula: string | null; error?: string };
  after: { value: string; formula: string | null; error?: string };
}

export interface DependencyGraphSummary {
  nodeCount: number;
  edgeCount: number;
  formulaCount: number;
  volatileCount: number;
}

export interface VolatileContextSnapshot {
  nowIso: string;
  today: string;
}

export interface AuditEntry {
  version: number;
  batchId: string;
  clientOpId?: string;
  baseVersion: number;
  timestamp: string;
  directInputChanges: Record<CellKey, CellDelta>;
  affectedNodes: CellKey[];
  recalculationOrder: CellKey[];
  cycles: CycleInfo[];
  valueDeltas: Record<CellKey, CellDelta>;
  changedValueKeys: CellKey[];
  graphSummaryBefore: DependencyGraphSummary;
  graphSummaryAfter: DependencyGraphSummary;
  volatileContext: VolatileContextSnapshot;
  durationMs: number;
  noOp: boolean;
}

export interface AuditQuery {
  sinceVersion?: number;
  limit?: number;
  offset?: number;
  includeNoOp?: boolean;
}

export interface AuditPage {
  entries: AuditEntry[];
  total: number;
  offset: number;
  limit: number;
  hasMore: boolean;
  oldestVersion: number;
  latestVersion: number;
}

export interface WorkbookSnapshot {
  version: number;
  sheets: SheetLike[];
  values: Record<CellKey, string>;
  errors: Record<CellKey, string>;
  graphSummary: DependencyGraphSummary;
  cycles: CycleInfo[];
  auditVersion: number;
}

export type BranchStatus = 'open' | 'merged' | 'abandoned';

export interface BranchOperation {
  opId: string;
  timestamp: string;
  sheetId: string;
  cells: Record<string, { value: string; formula: string | null }>;
}

export interface ScenarioBranchMeta {
  id: string;
  name: string;
  baseVersion: number;
  createdAt: string;
  status: BranchStatus;
  mergedAt?: string;
  mergedIntoVersion?: number;
  headVersion: number;
  operationCount: number;
  fingerprint: string;
}

export interface BranchCellDiff {
  key: CellKey;
  base?: { value: string; formula: string | null };
  main?: { value: string; formula: string | null };
  branch?: { value: string; formula: string | null };
  kind: 'added-on-branch' | 'removed-on-branch' | 'changed-on-branch' | 'added-on-main' | 'removed-on-main' | 'changed-on-main' | 'conflict' | 'same';
}

export interface BranchComparison {
  branchId: string;
  branchName: string;
  baseVersion: number;
  mainVersion: number;
  branchVersion: number;
  diffs: BranchCellDiff[];
  branchOnlyChanges: CellKey[];
  mainOnlyChanges: CellKey[];
  conflicts: CellKey[];
  branchValues: Record<CellKey, string>;
  branchErrors: Record<CellKey, string>;
  mainValues: Record<CellKey, string>;
  mainErrors: Record<CellKey, string>;
  affectedNodes: CellKey[];
}

export interface MergeConflict {
  key: CellKey;
  base: { value: string; formula: string | null };
  main: { value: string; formula: string | null };
  branch: { value: string; formula: string | null };
}

export interface MergeResult {
  ok: boolean;
  conflicts: MergeConflict[];
  mergedVersion?: number;
  branch: ScenarioBranchMeta;
  recalculatedKeys: CellKey[];
  affectedNodes: CellKey[];
  appliedChanges: Record<CellKey, { value: string; formula: string | null }>;
}

export interface BranchEvent {
  type: 'branch-created' | 'branch-edited' | 'branch-merged' | 'branch-abandoned';
  branchId: string;
  branchName: string;
  baseVersion?: number;
  timestamp: string;
  fromVersion?: number;
  toVersion?: number;
  operation?: BranchOperation;
  conflicts?: MergeConflict[];
  mergedIntoVersion?: number;
  fingerprint?: string;
}

export interface ProtectedRange {
  id: string;
  sheetId: string;
  startAddress: string;
  endAddress: string;
  label?: string;
  createdAt: string;
}

export type ProposalStatus =
  | 'pending'
  | 'approved'
  | 'rejected'
  | 'withdrawn'
  | 'expired'
  | 'conflict'
  | 'superseded';

export interface ProposalChange {
  key: CellKey;
  sheetId: string;
  address: string;
  before: { value: string; formula: string | null };
  after: { value: string; formula: string | null };
}

export interface ProposalImpact {
  affectedNodes: CellKey[];
  recalculatedKeys: CellKey[];
  cyclesAfter: CycleInfo[];
  cyclesBefore: CycleInfo[];
  newCycles: CycleInfo[];
  resolvedCycles: CycleInfo[];
  valueChanges: Record<CellKey, { before: string; after: string; beforeError?: string; afterError?: string }>;
  errorChanges: Record<CellKey, { before?: string; after?: string }>;
  protectedRangeTouches: ProtectedRange[];
}

export interface ApprovalRecord {
  approverId: string;
  timestamp: string;
  action: 'approve' | 'reject';
  comment?: string;
  baseVersionAtApproval: number;
}

export interface FormulaApprovalProposal {
  id: string;
  branchId: string;
  branchName: string;
  baseVersion: number;
  proposedAt: string;
  status: ProposalStatus;
  changes: ProposalChange[];
  impact: ProposalImpact;
  protectedRangeIds: string[];
  createdBy: string;
  approvals: ApprovalRecord[];
  rejection?: ApprovalRecord;
  withdrawal?: { timestamp: string; reason?: string };
  expiration?: { timestamp: string; reason: string };
  mergedIntoVersion?: number;
  resolvedAt?: string;
  conflictDetails?: MergeConflict[];
  supersededBy?: string;
}

export interface ApprovalEvent {
  type: 'proposal-created' | 'proposal-approved' | 'proposal-rejected' | 'proposal-withdrawn' | 'proposal-expired' | 'proposal-conflict' | 'proposal-superseded';
  proposalId: string;
  branchId: string;
  timestamp: string;
  baseVersion: number;
  status: ProposalStatus;
  approverId?: string;
  mergedIntoVersion?: number;
  conflicts?: MergeConflict[];
  supersededBy?: string;
  comment?: string;
}



