import express from 'express';
import cors from 'cors';
import Database from 'better-sqlite3';
import { v4 as uuidv4 } from 'uuid';
import path from 'path';
import fs from 'fs';
import http from 'http';
import { WebSocketServer, WebSocket } from 'ws';
import { CollaborationServer, BatchOp } from './engine/collaboration';
import { CellEdit, SheetMeta } from './engine/workbook';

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

// ---------------------------------------------------------------------------
// Collaboration: per-spreadsheet incremental calculation session + WebSocket
// ---------------------------------------------------------------------------

interface EditPayloadCell {
  sheetId: string;
  address: string;
  value: string;
  formula: string | null;
}

/** Build the initial engine edits + sheet metadata from stored sheet data. */
function toEngineInputs(sheets: Sheet[]): { sheetMeta: SheetMeta[]; edits: CellEdit[] } {
  const sheetMeta: SheetMeta[] = sheets.map((s) => ({ id: s.id, name: s.name }));
  const edits: CellEdit[] = [];
  for (const sheet of sheets) {
    for (const [address, cell] of Object.entries(sheet.cells)) {
      edits.push({
        sheetId: sheet.id,
        address,
        value: cell.value,
        formula: cell.formula,
      });
    }
  }
  return { sheetMeta, edits };
}

const sessions = new Map<string, CollaborationServer>();
const sessionClients = new Map<string, Set<WebSocket>>();

function getSession(spreadsheetId: string): CollaborationServer | null {
  let session = sessions.get(spreadsheetId);
  if (session) return session;

  const row = db
    .prepare('SELECT id, name, data FROM spreadsheets WHERE id = ?')
    .get(spreadsheetId) as Spreadsheet | undefined;
  if (!row) return null;

  const data = JSON.parse(row.data) as SpreadsheetData;
  const { sheetMeta, edits } = toEngineInputs(data.sheets);
  session = new CollaborationServer(sheetMeta, edits);
  sessions.set(spreadsheetId, session);
  return session;
}

/** Persist current cell values/formulas back into the stored sheet JSON. */
function persistSession(spreadsheetId: string, session: CollaborationServer): void {
  const row = db
    .prepare('SELECT data FROM spreadsheets WHERE id = ?')
    .get(spreadsheetId) as { data: string } | undefined;
  if (!row) return;
  const data = JSON.parse(row.data) as SpreadsheetData;
  const snap = session.workbook.snapshot();

  // Reset cells then re-apply snapshot inputs so deletions are reflected.
  for (const sheet of data.sheets) sheet.cells = {};
  const sheetById = new Map(data.sheets.map((s) => [s.id, s]));
  for (const cell of snap.cells) {
    const sheet = sheetById.get(cell.sheetId);
    if (sheet) {
      const computed = session.workbook.getComputed(cell.sheetId, cell.address);
      sheet.cells[cell.address] = {
        value: cell.formula ? (computed?.value ?? '') : cell.value,
        formula: cell.formula,
      };
    }
  }
  db.prepare('UPDATE spreadsheets SET data = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?').run(
    JSON.stringify(data),
    spreadsheetId
  );
}

// REST: current collaboration snapshot (version + computed values).
app.get('/api/spreadsheets/:id/snapshot', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  res.json(session.snapshot());
});

// REST fallback for applying a batch (WebSocket is the primary path).
app.post('/api/spreadsheets/:id/batch', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  const { batchId, clientId, baseVersion, edits } = req.body as {
    batchId?: string;
    clientId?: string;
    baseVersion?: number;
    edits?: EditPayloadCell[];
  };
  if (!batchId || !clientId || !Array.isArray(edits)) {
    res.status(400).json({ error: 'batchId, clientId and edits are required' });
    return;
  }
  const op: BatchOp = {
    batchId,
    clientId,
    baseVersion: baseVersion ?? session.version,
    edits: edits.map((e) => ({
      sheetId: e.sheetId,
      address: e.address,
      value: e.value,
      formula: e.formula,
    })),
  };
  const result = session.submit(op);
  persistSession(req.params.id, session);
  broadcast(req.params.id, { type: 'batch-result', result });
  res.json(result);
});

// REST: paginated audit history (newest first).
app.get('/api/spreadsheets/:id/audit', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  const offset = Math.max(0, parseInt(String(req.query.offset ?? '0'), 10) || 0);
  const limit = Math.min(200, Math.max(1, parseInt(String(req.query.limit ?? '20'), 10) || 20));
  res.json(session.listAudit(offset, limit));
});

// REST: export the full audit trail + initial snapshot.
app.get('/api/spreadsheets/:id/audit/export', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  res.json(session.exportAudit());
});

// REST: a single version's audit entry.
app.get('/api/spreadsheets/:id/audit/:version', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  const entry = session.getAudit(parseInt(req.params.version, 10));
  if (!entry) {
    res.status(404).json({ error: 'Audit version not found' });
    return;
  }
  res.json(entry);
});

// REST: read-only historical calculation view as of a version (replay).
app.get('/api/spreadsheets/:id/versions/:version/view', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  const version = parseInt(req.params.version, 10);
  const before = session.version;
  const view = session.viewAt(version);
  // Defensive: confirm the live version was not advanced by the view.
  if (session.version !== before) {
    res.status(500).json({ error: 'historical view advanced live version' });
    return;
  }
  res.json({ ...view, liveVersion: session.version });
});

// ---- Named scenario branches ----------------------------------------------

// List branches.
app.get('/api/spreadsheets/:id/branches', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  res.json({ mainVersion: session.version, branches: session.listBranches() });
});

// Create a branch from a committed version.
app.post('/api/spreadsheets/:id/branches', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  const { name, baseVersion } = req.body as { name?: string; baseVersion?: number };
  if (!name || typeof baseVersion !== 'number') {
    res.status(400).json({ error: 'name and baseVersion are required' });
    return;
  }
  if (session.hasBranch(name)) {
    res.status(409).json({ error: 'branch already exists' });
    return;
  }
  try {
    res.json(session.createBranch(name, baseVersion));
  } catch (e) {
    res.status(400).json({ error: e instanceof Error ? e.message : 'bad request' });
  }
});

// Apply an edit batch to a branch (branch-local, does not touch mainline).
app.post('/api/spreadsheets/:id/branches/:name/edit', (req, res) => {
  const session = getSession(req.params.id);
  if (!session || !session.hasBranch(req.params.name)) {
    res.status(404).json({ error: 'Branch not found' }); return;
  }
  const { batchId, edits } = req.body as { batchId?: string; edits?: EditPayloadCell[] };
  if (!batchId || !Array.isArray(edits)) {
    res.status(400).json({ error: 'batchId and edits are required' }); return;
  }
  const version = session.branchEdit(req.params.name, batchId, edits.map((e) => ({
    sheetId: e.sheetId, address: e.address, value: e.value, formula: e.formula,
  })));
  res.json({ branch: req.params.name, branchVersion: version });
});

// Compare a branch against the current mainline.
app.get('/api/spreadsheets/:id/branches/:name/compare', (req, res) => {
  const session = getSession(req.params.id);
  if (!session || !session.hasBranch(req.params.name)) {
    res.status(404).json({ error: 'Branch not found' }); return;
  }
  res.json(session.compareBranch(req.params.name));
});

// Merge a branch back into the mainline as one atomic batch.
app.post('/api/spreadsheets/:id/branches/:name/merge', (req, res) => {
  const session = getSession(req.params.id);
  if (!session || !session.hasBranch(req.params.name)) {
    res.status(404).json({ error: 'Branch not found' }); return;
  }
  const { clientId, resolutions } = req.body as {
    clientId?: string;
    resolutions?: Record<string, 'branch' | 'main'>;
  };
  const result = session.mergeBranch(req.params.name, clientId ?? 'merge', resolutions ?? {});
  if (!result.ok) {
    // Locatable conflicts; nothing applied.
    res.status(409).json(result);
    return;
  }
  persistSession(req.params.id, session);
  if (result.version !== undefined) {
    const entry = session.getAudit(result.version);
    if (entry) broadcast(req.params.id, { type: 'batch-result', result: { ...entry, values: session.snapshot().values } });
  }
  res.json(result);
});

// ---- Critical-formula approvals -------------------------------------------

// Mark a protected calculation region (whole sheet or a range).
app.post('/api/spreadsheets/:id/protected-regions', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  const { sheetId, range } = req.body as { sheetId?: string; range?: { start: string; end: string } };
  if (!sheetId) { res.status(400).json({ error: 'sheetId is required' }); return; }
  session.markProtected({ sheetId, range });
  res.json({ regions: session.listProtectedRegions() });
});

app.get('/api/spreadsheets/:id/protected-regions', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  res.json({ regions: session.listProtectedRegions() });
});

// List proposals.
app.get('/api/spreadsheets/:id/proposals', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  res.json({ proposals: session.listProposals() });
});

// Create a change proposal from a branch that carries the protected edits.
app.post('/api/spreadsheets/:id/proposals', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  const { proposalId, branch, proposer, requiredApprovals } = req.body as {
    proposalId?: string; branch?: string; proposer?: string; requiredApprovals?: number;
  };
  if (!proposalId || !branch || !session.hasBranch(branch)) {
    res.status(400).json({ error: 'proposalId and an existing branch are required' }); return;
  }
  try {
    res.json(session.propose({ id: proposalId, branch, proposer: proposer ?? 'anon', requiredApprovals }));
  } catch (e) {
    res.status(400).json({ error: e instanceof Error ? e.message : 'bad request' });
  }
});

app.get('/api/spreadsheets/:id/proposals/:pid', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  const p = session.getProposal(req.params.pid);
  if (!p) { res.status(404).json({ error: 'Proposal not found' }); return; }
  res.json(p);
});

// Approve / reject / withdraw / expire a proposal.
app.post('/api/spreadsheets/:id/proposals/:pid/approve', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  const { approver, revision } = req.body as { approver?: string; revision?: string };
  if (!approver) { res.status(400).json({ error: 'approver is required' }); return; }
  const outcome = session.approveProposal(req.params.pid, approver, revision);
  if (outcome.status === 'merged' && outcome.mergedVersion !== undefined && !outcome.noop) {
    persistSession(req.params.id, session);
    const entry = session.getAudit(outcome.mergedVersion);
    if (entry) broadcast(req.params.id, { type: 'batch-result', result: { ...entry, values: session.snapshot().values } });
  }
  res.json(outcome);
});

app.post('/api/spreadsheets/:id/proposals/:pid/reject', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  const { approver, reason } = req.body as { approver?: string; reason?: string };
  res.json(session.rejectProposal(req.params.pid, approver ?? 'anon', reason));
});

app.post('/api/spreadsheets/:id/proposals/:pid/withdraw', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  const { by } = req.body as { by?: string };
  res.json(session.withdrawProposal(req.params.pid, by ?? 'anon'));
});

app.post('/api/spreadsheets/:id/proposals/:pid/expire', (req, res) => {
  const session = getSession(req.params.id);
  if (!session) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  res.json(session.expireProposal(req.params.pid));
});

initDatabase();
seedSampleData();

const server = http.createServer(app);
const wss = new WebSocketServer({ server, path: '/ws' });

function broadcast(spreadsheetId: string, message: unknown): void {
  const clients = sessionClients.get(spreadsheetId);
  if (!clients) return;
  const payload = JSON.stringify(message);
  for (const client of clients) {
    if (client.readyState === WebSocket.OPEN) {
      client.send(payload);
    }
  }
}

wss.on('connection', (ws: WebSocket, req) => {
  const url = new URL(req.url ?? '', 'http://localhost');
  const spreadsheetId = url.searchParams.get('spreadsheet');
  if (!spreadsheetId) {
    ws.close(1008, 'spreadsheet query param required');
    return;
  }
  const session = getSession(spreadsheetId);
  if (!session) {
    ws.close(1008, 'spreadsheet not found');
    return;
  }

  let clients = sessionClients.get(spreadsheetId);
  if (!clients) {
    clients = new Set();
    sessionClients.set(spreadsheetId, clients);
  }
  clients.add(ws);

  // Send an initial snapshot so the client can rebuild its dependency view.
  ws.send(JSON.stringify({ type: 'snapshot', snapshot: session.snapshot() }));

  ws.on('message', (raw) => {
    let msg: { type?: string; op?: BatchOp; sinceVersion?: number };
    try {
      msg = JSON.parse(raw.toString());
    } catch {
      return;
    }

    if (msg.type === 'batch' && msg.op) {
      const result = session.submit(msg.op);
      persistSession(spreadsheetId, session);
      // Broadcast to everyone (including sender for ack + dedupe).
      broadcast(spreadsheetId, { type: 'batch-result', result });
    } else if (msg.type === 'resync') {
      // Reconnect: send snapshot; client replays unacknowledged local ops.
      ws.send(JSON.stringify({ type: 'snapshot', snapshot: session.snapshot() }));
    } else if (msg.type === 'catch-up') {
      const results = session.resultsSince(msg.sinceVersion ?? 0);
      ws.send(JSON.stringify({ type: 'catch-up', results }));
    }
  });

  ws.on('close', () => {
    clients?.delete(ws);
  });
});

server.listen(PORT, () => {
  console.log(`Server is running on port ${PORT}`);
  console.log(`WebSocket collaboration on ws://localhost:${PORT}/ws`);
  console.log(`Database: ${dbPath}`);
});
