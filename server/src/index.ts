import express from 'express';
import cors from 'cors';
import Database from 'better-sqlite3';
import { v4 as uuidv4 } from 'uuid';
import path from 'path';
import fs from 'fs';
import { CollabRoom, OpBatch, AuditPayload, EventLogDump } from './collabRoom';

const app = express();
const PORT = 8360;

const dbPath = path.join(__dirname, '..', 'data', 'spreadsheet.db');
const dbDir = path.dirname(dbPath);
if (!fs.existsSync(dbDir)) {
  fs.mkdirSync(dbDir, { recursive: true });
}

const db = new Database(dbPath);

interface Cell {
  value: string;
  formula: string | null;
}

interface Format {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  bgColor?: string;
  fontSize?: number;
  fontFamily?: string;
  textAlign?: string;
  numberFormat?: string;
}

interface MergedCell {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

interface Chart {
  id: string;
  type: string;
  sheetId: string;
  range: string;
  title: string;
  position: { x: number; y: number };
  size: { width: number; height: number };
}

interface Sheet {
  id: string;
  name: string;
  index: number;
  cells: Record<string, Cell>;
  formats: Record<string, Format>;
  mergedCells: MergedCell[];
  columnWidths: Record<string, number>;
  rowHeights: Record<string, number>;
  frozenRows: number;
  frozenCols: number;
  charts: Chart[];
}

interface SpreadsheetData {
  sheets: Sheet[];
}

interface Spreadsheet {
  id: string;
  name: string;
  data: string;
  created_at: string;
  updated_at: string;
}

interface ShareLink {
  id: string;
  spreadsheet_id: string;
  token: string;
  permission: 'read' | 'edit';
  created_at: string;
  expires_at: string | null;
}

function initDatabase() {
  db.exec(`
    CREATE TABLE IF NOT EXISTS spreadsheets (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      data TEXT NOT NULL,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
    );

    CREATE TABLE IF NOT EXISTS share_links (
      id TEXT PRIMARY KEY,
      spreadsheet_id TEXT NOT NULL,
      token TEXT UNIQUE NOT NULL,
      permission TEXT NOT NULL CHECK(permission IN ('read', 'edit')),
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      expires_at DATETIME,
      FOREIGN KEY (spreadsheet_id) REFERENCES spreadsheets(id) ON DELETE CASCADE
    );
  `);
}

function colIndexToLetter(index: number): string {
  let letter = '';
  while (index >= 0) {
    letter = String.fromCharCode(65 + (index % 26)) + letter;
    index = Math.floor(index / 26) - 1;
  }
  return letter;
}

function createSampleData(): SpreadsheetData {
  const products = ['产品A', '产品B', '产品C', '产品D', '产品E'];
  const headers = ['产品', '一月', '二月', '三月', '季度总计', '平均月销'];
  const cells: Record<string, Cell> = {};
  const formats: Record<string, Format> = {};

  for (let col = 0; col < headers.length; col++) {
    const cellRef = `${colIndexToLetter(col)}1`;
    cells[cellRef] = { value: headers[col], formula: null };
    formats[cellRef] = {
      bold: true,
      textAlign: 'center',
      bgColor: '#ADD8E6'
    };
  }

  for (let row = 0; row < products.length; row++) {
    const cellRef = `A${row + 2}`;
    cells[cellRef] = { value: products[row], formula: null };
  }

  for (let row = 0; row < products.length; row++) {
    for (let col = 1; col <= 3; col++) {
      const cellRef = `${colIndexToLetter(col)}${row + 2}`;
      const value = Math.floor(Math.random() * 5000) + 1000;
      cells[cellRef] = { value: value.toString(), formula: null };
    }
  }

  for (let row = 0; row < products.length; row++) {
    const eCell = `E${row + 2}`;
    cells[eCell] = { value: '', formula: `=SUM(B${row + 2}:D${row + 2})` };
    formats[eCell] = { numberFormat: '#,##0' };

    const fCell = `F${row + 2}`;
    cells[fCell] = { value: '', formula: `=AVERAGE(B${row + 2}:D${row + 2})` };
    formats[fCell] = { numberFormat: '#,##0.00' };
  }

  for (let col = 1; col <= 4; col++) {
    const cellRef = `${colIndexToLetter(col)}7`;
    const colLetter = colIndexToLetter(col);
    cells[cellRef] = { value: '', formula: `=SUM(${colLetter}2:${colLetter}6)` };
    formats[cellRef] = { numberFormat: '#,##0', bold: true };
  }

  const columnWidths: Record<string, number> = {};
  for (let i = 0; i < 6; i++) {
    columnWidths[i.toString()] = 120;
  }

  return {
    sheets: [
      {
        id: 'sheet1',
        name: 'Sheet1',
        index: 0,
        cells,
        formats,
        mergedCells: [],
        columnWidths,
        rowHeights: {},
        frozenRows: 0,
        frozenCols: 0,
        charts: [
          {
            id: 'chart1',
            type: 'bar',
            sheetId: 'sheet1',
            range: 'A1:E6',
            title: '销售数据',
            position: { x: 500, y: 50 },
            size: { width: 400, height: 300 }
          }
        ]
      }
    ]
  };
}

function seedSampleData() {
  const existing = db.prepare('SELECT COUNT(*) as count FROM spreadsheets').get() as { count: number };
  if (existing.count === 0) {
    const id = uuidv4();
    const name = '销售数据示例';
    const data = JSON.stringify(createSampleData());
    
    db.prepare(`
      INSERT INTO spreadsheets (id, name, data, created_at, updated_at)
      VALUES (?, ?, ?, CURRENT_TIMESTAMP, CURRENT_TIMESTAMP)
    `).run(id, name, data);
    
    console.log('示例数据已创建');
  }
}

app.use(cors());
app.use(express.json());

app.get('/api/health', (req, res) => {
  res.json({ message: 'Server is running on port 8360' });
});

app.post('/api/spreadsheets', (req, res) => {
  const { name } = req.body;
  const id = uuidv4();
  const finalName = typeof name === 'string' && name.trim() ? name : '未命名表格';
  const defaultData: SpreadsheetData = {
    sheets: [
      {
        id: 'sheet1',
        name: 'Sheet1',
        index: 0,
        cells: {},
        formats: {},
        mergedCells: [],
        columnWidths: {},
        rowHeights: {},
        frozenRows: 0,
        frozenCols: 0,
        charts: []
      }
    ]
  };
  const dataStr = JSON.stringify(defaultData);

  db.prepare(`
    INSERT INTO spreadsheets (id, name, data, created_at, updated_at)
    VALUES (?, ?, ?, CURRENT_TIMESTAMP, CURRENT_TIMESTAMP)
  `).run(id, finalName, dataStr);

  const result = db.prepare('SELECT id, name, data FROM spreadsheets WHERE id = ?').get(id) as Spreadsheet;
  res.json({
    id: result.id,
    name: result.name,
    data: JSON.parse(result.data)
  });
});

app.get('/api/spreadsheets/:id', (req, res) => {
  const { id } = req.params;
  const result = db.prepare('SELECT id, name, data FROM spreadsheets WHERE id = ?').get(id) as Spreadsheet | undefined;
  
  if (!result) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }

  res.json({
    id: result.id,
    name: result.name,
    data: JSON.parse(result.data)
  });
});

app.put('/api/spreadsheets/:id', (req, res) => {
  const { id } = req.params;
  const { name, data } = req.body;

  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id) as Spreadsheet | undefined;
  if (!existing) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }

  if (name !== undefined) {
    db.prepare('UPDATE spreadsheets SET name = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?').run(name, id);
  }

  if (data !== undefined) {
    const dataStr = typeof data === 'string' ? data : JSON.stringify(data);
    db.prepare('UPDATE spreadsheets SET data = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?').run(dataStr, id);
  }

  const result = db.prepare('SELECT id, name, data FROM spreadsheets WHERE id = ?').get(id) as Spreadsheet;
  res.json({
    id: result.id,
    name: result.name,
    data: JSON.parse(result.data)
  });
});

app.get('/api/spreadsheets', (req, res) => {
  const results = db.prepare('SELECT id, name, data, created_at, updated_at FROM spreadsheets ORDER BY updated_at DESC').all() as Spreadsheet[];
  const list = results.map(r => ({
    id: r.id,
    name: r.name,
    created_at: r.created_at,
    updated_at: r.updated_at
  }));
  res.json(list);
});

app.delete('/api/spreadsheets/:id', (req, res) => {
  const { id } = req.params;
  
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id) as Spreadsheet | undefined;
  if (!existing) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }

  db.prepare('DELETE FROM share_links WHERE spreadsheet_id = ?').run(id);
  db.prepare('DELETE FROM spreadsheets WHERE id = ?').run(id);
  
  res.json({ message: 'Spreadsheet deleted successfully' });
});

app.post('/api/spreadsheets/:id/share', (req, res) => {
  const { id } = req.params;
  const { permission } = req.body;

  if (permission !== 'read' && permission !== 'edit') {
    res.status(400).json({ error: 'Permission must be "read" or "edit"' });
    return;
  }

  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id) as Spreadsheet | undefined;
  if (!existing) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }

  const shareId = uuidv4();
  const token = uuidv4();

  db.prepare(`
    INSERT INTO share_links (id, spreadsheet_id, token, permission, created_at)
    VALUES (?, ?, ?, ?, CURRENT_TIMESTAMP)
  `).run(shareId, id, token, permission);

  const url = `/share/${token}`;
  res.json({
    token,
    permission,
    url
  });
});

app.get('/api/share/:token', (req, res) => {
  const { token } = req.params;

  const shareLink = db.prepare(`
    SELECT s.*, sl.permission
    FROM share_links sl
    JOIN spreadsheets s ON sl.spreadsheet_id = s.id
    WHERE sl.token = ?
  `).get(token) as (Spreadsheet & { permission: 'read' | 'edit' }) | undefined;

  if (!shareLink) {
    res.status(404).json({ error: 'Share link not found or expired' });
    return;
  }

  res.json({
    spreadsheet: {
      id: shareLink.id,
      name: shareLink.name,
      data: JSON.parse(shareLink.data)
    },
    permission: shareLink.permission
  });
});

initDatabase();
seedSampleData();

// ---------------------------------------------------------------------------
// 协作版本协议：每个工作簿一个 CollabRoom，服务端分配单调递增 calculationVersion
// ---------------------------------------------------------------------------

const rooms = new Map<string, CollabRoom>();

db.exec(`
  CREATE TABLE IF NOT EXISTS room_events (
    spreadsheet_id TEXT PRIMARY KEY,
    events TEXT NOT NULL,
    updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
  );
`);

function persistRoom(spreadsheetId: string, room: CollabRoom): void {
  db.prepare(`
    INSERT INTO room_events (spreadsheet_id, events, updated_at)
    VALUES (?, ?, CURRENT_TIMESTAMP)
    ON CONFLICT(spreadsheet_id) DO UPDATE SET events = excluded.events, updated_at = CURRENT_TIMESTAMP
  `).run(spreadsheetId, JSON.stringify(room.exportEventLog()));
}

function getRoom(spreadsheetId: string): CollabRoom | null {
  const cached = rooms.get(spreadsheetId);
  if (cached) return cached;

  // 服务重启后：优先从持久化事件日志重放恢复（含分支与审计）
  const eventRow = db
    .prepare('SELECT events FROM room_events WHERE spreadsheet_id = ?')
    .get(spreadsheetId) as { events: string } | undefined;
  if (eventRow) {
    const room = CollabRoom.restoreEventLog(JSON.parse(eventRow.events) as EventLogDump);
    rooms.set(spreadsheetId, room);
    return room;
  }

  const row = db.prepare('SELECT data FROM spreadsheets WHERE id = ?').get(spreadsheetId) as
    | { data: string }
    | undefined;
  if (!row) return null;

  const data = JSON.parse(row.data) as SpreadsheetData;
  const room = new CollabRoom();
  room.loadSheets(
    data.sheets.map((s) => ({
      id: s.id,
      name: s.name,
      cells: Object.fromEntries(
        Object.entries(s.cells).map(([addr, c]) => [addr, { value: c.value, formula: c.formula }])
      ),
    }))
  );
  rooms.set(spreadsheetId, room);
  persistRoom(spreadsheetId, room);
  return room;
}

app.get('/api/spreadsheets/:id/collab/snapshot', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  res.json(room.getSnapshot());
});

app.get('/api/spreadsheets/:id/collab/batches', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  const since = parseInt(String(req.query.since ?? '0'), 10) || 0;
  res.json(room.getBatchesSince(since));
});

app.post('/api/spreadsheets/:id/collab/batches', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  const batch = req.body as OpBatch & { audit?: AuditPayload };
  if (!batch || typeof batch.batchId !== 'string' || !Array.isArray(batch.ops)) {
    res.status(400).json({ error: 'Invalid batch: batchId and ops are required' });
    return;
  }
  const result = room.applyBatch(
    {
      batchId: batch.batchId,
      clientId: String(batch.clientId ?? ''),
      baseVersion: Number(batch.baseVersion ?? 0),
      ops: batch.ops,
    },
    batch.audit
  );
  persistRoom(req.params.id, room);
  res.json(result);
});

// ---------------------------------------------------------------------------
// 计算审计：版本查询 / 分页 / 导出 / 重放基线（历史视图只读）
// ---------------------------------------------------------------------------

app.get('/api/spreadsheets/:id/audit/base', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  res.json(room.getBaseSnapshot());
});

app.get('/api/spreadsheets/:id/audit', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  if (req.query.from !== undefined || req.query.to !== undefined) {
    const from = parseInt(String(req.query.from ?? '1'), 10) || 1;
    const to = parseInt(String(req.query.to ?? String(room.currentVersion())), 10);
    res.json(room.getAuditRange(from, to));
    return;
  }
  const page = parseInt(String(req.query.page ?? '1'), 10) || 1;
  const pageSize = parseInt(String(req.query.pageSize ?? '20'), 10) || 20;
  res.json(room.getAuditPage(page, pageSize));
});

app.get('/api/spreadsheets/:id/audit/export', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  res.setHeader('Content-Disposition', `attachment; filename="audit-${req.params.id}.json"`);
  res.json({ spreadsheetId: req.params.id, exportedAt: Date.now(), records: room.exportAudit() });
});

app.get('/api/spreadsheets/:id/audit/versions/:version', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  const version = parseInt(req.params.version, 10);
  const record = room.getAuditVersion(version);
  if (!record) {
    res.status(404).json({ error: `No audit record for version ${version}` });
    return;
  }
  res.json(record);
});

// ---------------------------------------------------------------------------
// 场景分支：创建 / 分支批次 / 对比 / 合并（事件日志持久化，重启可重放恢复）
// ---------------------------------------------------------------------------

app.post('/api/spreadsheets/:id/branches', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  const { name, fromVersion } = req.body ?? {};
  if (typeof name !== 'string' || !name.trim()) {
    res.status(400).json({ error: 'Branch name is required' });
    return;
  }
  try {
    const result = room.createBranch(name.trim(), Number(fromVersion ?? room.currentVersion()));
    persistRoom(req.params.id, room);
    res.json(result);
  } catch (e) {
    res.status(400).json({ error: e instanceof Error ? e.message : 'Failed to create branch' });
  }
});

app.get('/api/spreadsheets/:id/branches', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  res.json(room.listBranches());
});

app.get('/api/spreadsheets/:id/branches/:branchId', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    res.json(room.branchSnapshot(req.params.branchId));
  } catch (e) {
    res.status(404).json({ error: e instanceof Error ? e.message : 'Branch not found' });
  }
});

app.post('/api/spreadsheets/:id/branches/:branchId/batches', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  const batch = req.body as OpBatch & { audit?: AuditPayload };
  if (!batch || typeof batch.batchId !== 'string' || !Array.isArray(batch.ops)) {
    res.status(400).json({ error: 'Invalid batch' });
    return;
  }
  try {
    const result = room.applyBranchBatch(
      req.params.branchId,
      {
        batchId: batch.batchId,
        clientId: String(batch.clientId ?? ''),
        baseVersion: Number(batch.baseVersion ?? 0),
        ops: batch.ops,
      },
      batch.audit
    );
    persistRoom(req.params.id, room);
    res.json(result);
  } catch (e) {
    res.status(404).json({ error: e instanceof Error ? e.message : 'Branch not found' });
  }
});

app.get('/api/spreadsheets/:id/branches/:branchId/diff', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    res.json(room.getBranchDiff(req.params.branchId));
  } catch (e) {
    res.status(404).json({ error: e instanceof Error ? e.message : 'Branch not found' });
  }
});

app.post('/api/spreadsheets/:id/branches/:branchId/merge/preview', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    res.json(room.previewMerge(req.params.branchId, req.body?.resolutions ?? {}));
  } catch (e) {
    res.status(404).json({ error: e instanceof Error ? e.message : 'Branch not found' });
  }
});

app.post('/api/spreadsheets/:id/branches/:branchId/merge', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  const { mergeBatchId, resolutions, audit, clientId } = req.body ?? {};
  if (typeof mergeBatchId !== 'string' || !mergeBatchId) {
    res.status(400).json({ error: 'mergeBatchId is required' });
    return;
  }
  try {
    const result = room.mergeBranch(req.params.branchId, {
      mergeBatchId,
      clientId: clientId ? String(clientId) : 'merge',
      resolutions: resolutions ?? {},
      audit,
    });
    if (result.status !== 'conflict') {
      persistRoom(req.params.id, room);
    }
    res.status(result.status === 'conflict' ? 409 : 200).json(result);
  } catch (e) {
    res.status(404).json({ error: e instanceof Error ? e.message : 'Branch not found' });
  }
});

app.get('/api/spreadsheets/:id/events', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  res.json(room.exportEventLog());
});

// ---------------------------------------------------------------------------
// 关键公式审批：受保护区域 / 提案 / 批准 / 拒绝 / 撤回
// ---------------------------------------------------------------------------

app.post('/api/spreadsheets/:id/regions', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  const { sheetId, range, label } = req.body ?? {};
  if (typeof sheetId !== 'string' || !sheetId) {
    res.status(400).json({ error: 'sheetId is required' });
    return;
  }
  const region = room.protectRegion({ sheetId, range, label });
  persistRoom(req.params.id, room);
  res.json(region);
});

app.get('/api/spreadsheets/:id/regions', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  res.json(room.listRegions());
});

app.post('/api/spreadsheets/:id/proposals', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  const { title, branchId, proposerId, expiresAtMainVersion, staleAfterMainVersion, impact } =
    req.body ?? {};
  if (typeof title !== 'string' || !title.trim() || typeof branchId !== 'string') {
    res.status(400).json({ error: 'title and branchId are required' });
    return;
  }
  try {
    const proposal = room.createProposal({
      title: title.trim(),
      branchId,
      proposerId: String(proposerId ?? ''),
      expiresAtMainVersion,
      staleAfterMainVersion,
      impact,
    });
    persistRoom(req.params.id, room);
    res.json(proposal);
  } catch (e) {
    res.status(400).json({ error: e instanceof Error ? e.message : 'Failed to create proposal' });
  }
});

app.get('/api/spreadsheets/:id/proposals', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  res.json(room.listProposals());
});

app.get('/api/spreadsheets/:id/proposals/:proposalId', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    res.json(room.getProposal(req.params.proposalId));
  } catch (e) {
    res.status(404).json({ error: e instanceof Error ? e.message : 'Proposal not found' });
  }
});

app.post('/api/spreadsheets/:id/proposals/:proposalId/approve', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    const result = room.approveProposal(
      req.params.proposalId,
      String(req.body?.approverId ?? ''),
      req.body?.audit
    );
    if (result.outcome !== 'conflict') {
      persistRoom(req.params.id, room);
    }
    res.status(result.outcome === 'conflict' ? 409 : 200).json(result);
  } catch (e) {
    res.status(404).json({ error: e instanceof Error ? e.message : 'Proposal not found' });
  }
});

app.post('/api/spreadsheets/:id/proposals/:proposalId/reject', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    const result = room.rejectProposal(
      req.params.proposalId,
      String(req.body?.approverId ?? ''),
      req.body?.reason
    );
    persistRoom(req.params.id, room);
    res.json(result);
  } catch (e) {
    res.status(404).json({ error: e instanceof Error ? e.message : 'Proposal not found' });
  }
});

app.post('/api/spreadsheets/:id/proposals/:proposalId/withdraw', (req, res) => {
  const room = getRoom(req.params.id);
  if (!room) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    const result = room.withdrawProposal(req.params.proposalId, String(req.body?.actorId ?? ''));
    persistRoom(req.params.id, room);
    res.json(result);
  } catch (e) {
    res.status(404).json({ error: e instanceof Error ? e.message : 'Proposal not found' });
  }
});

app.listen(PORT, () => {
  console.log(`Server is running on port ${PORT}`);
  console.log(`Database: ${dbPath}`);
});
