import express from 'express';
import cors from 'cors';
import Database from 'better-sqlite3';
import { v4 as uuidv4 } from 'uuid';
import path from 'path';
import fs from 'fs';
import http from 'http';
import { WebSocketServer } from 'ws';
import { SessionManager, WorkbookSession } from './collaboration';
import type { ClientMessage } from '../../shared/src/protocol';

const app = express();
const DEFAULT_PORT = 8360;

const isDist = __dirname.includes(`${path.sep}dist${path.sep}`);
const dataRel = isDist
  ? path.join('..', '..', '..', 'data')
  : path.join('..', 'data');
const defaultDbPath = path.join(__dirname, dataRel, 'spreadsheet.db');

let db: Database.Database;
let sessionManager: SessionManager;

export function bootstrap(options: { port?: number; dbPath?: string } = {}) {
  const PORT = options.port ?? Number(process.env.PORT) ?? DEFAULT_PORT;
  const dbPath = options.dbPath ?? process.env.DB_PATH ?? defaultDbPath;
  const dbDir = path.dirname(dbPath);
  if (!fs.existsSync(dbDir)) {
    fs.mkdirSync(dbDir, { recursive: true });
  }

  db = new Database(dbPath);
  sessionManager = new SessionManager(db);

  initDatabase();
  seedSampleData();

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

app.get('/api/spreadsheets/:id/audit', (req, res) => {
  const { id } = req.params;
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  const offset = parseInt(req.query.offset as string, 10) || 0;
  const limit = parseInt(req.query.limit as string, 10) || 50;
  const desc = req.query.desc === '1' || req.query.desc === 'true';
  try {
    const session = sessionManager.getSession(id);
    const page = session.queryAuditList({ offset, limit, desc });
    res.json(page);
  } catch (e) {
    res.status(500).json({ error: String(e) });
  }
});

app.get('/api/spreadsheets/:id/audit/export', (req, res) => {
  const { id } = req.params;
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    const session = sessionManager.getSession(id);
    const data = session.exportAudit();
    res.setHeader('Content-Type', 'application/json');
    res.setHeader('Content-Disposition', `attachment; filename="audit-${id}.json"`);
    res.send(JSON.stringify(data, null, 2));
  } catch (e) {
    res.status(500).json({ error: String(e) });
  }
});

app.get('/api/spreadsheets/:id/audit/:version', (req, res) => {
  const { id } = req.params;
  const version = parseInt(req.params.version, 10);
  if (isNaN(version) || version < 0) {
    res.status(400).json({ error: 'Invalid version' });
    return;
  }
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    const session = sessionManager.getSession(id);
    if (version === 0) {
      const baseline = session.engine.auditHistory.getBaseline();
      if (!baseline) {
        res.status(404).json({ error: 'No baseline' });
        return;
      }
      res.json({ version: 0, entry: null, baseline });
      return;
    }
    const entry = session.queryAuditVersion(version);
    if (!entry) {
      res.status(404).json({ error: `Version ${version} not found` });
      return;
    }
    res.json({ version, entry });
  } catch (e) {
    res.status(500).json({ error: String(e) });
  }
});

app.get('/api/spreadsheets/:id/materialize/:version', (req, res) => {
  const { id } = req.params;
  const version = parseInt(req.params.version, 10);
  if (isNaN(version) || version < 0) {
    res.status(400).json({ error: 'Invalid version' });
    return;
  }
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    const session = sessionManager.getSession(id);
    const materialized = session.materializeVersion(version);
    res.json(materialized);
  } catch (e) {
    res.status(500).json({ error: String(e) });
  }
});

app.post('/api/spreadsheets/:id/branches', (req, res) => {
  const { id } = req.params;
  const { name, baseVersion } = req.body;
  if (!name || typeof name !== 'string') {
    res.status(400).json({ error: 'Branch name required' });
    return;
  }
  const version = typeof baseVersion === 'number' ? baseVersion : 0;
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    const session = sessionManager.getSession(id);
    const branch = session.createBranch(name, version);
    res.json({
      id: branch.id,
      name: branch.name,
      baseVersion: branch.baseVersion,
      version: branch.version,
      createdAt: branch.createdAt,
      contentHash: branch.contentHash(),
    });
  } catch (e) {
    res.status(400).json({ error: String(e) });
  }
});

app.get('/api/spreadsheets/:id/branches', (req, res) => {
  const { id } = req.params;
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    const session = sessionManager.getSession(id);
    res.json({ branches: session.listBranches(), mainHash: session.mainContentHash() });
  } catch (e) {
    res.status(500).json({ error: String(e) });
  }
});

app.get('/api/spreadsheets/:id/branches/:branchId', (req, res) => {
  const { id, branchId } = req.params;
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    const session = sessionManager.getSession(id);
    const detail = session.getBranchDetail(branchId);
    if (!detail) {
      res.status(404).json({ error: 'Branch not found' });
      return;
    }
    res.json(detail);
  } catch (e) {
    res.status(500).json({ error: String(e) });
  }
});

app.post('/api/spreadsheets/:id/branches/:branchId/batch', (req, res) => {
  const { id, branchId } = req.params;
  const { changes, batchId } = req.body;
  if (!Array.isArray(changes)) {
    res.status(400).json({ error: 'changes array required' });
    return;
  }
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    const session = sessionManager.getSession(id);
    const result = session.applyBranchBatch(branchId, changes, {
      batchId: batchId ?? null,
    });
    if (!result) {
      res.status(404).json({ error: 'Branch not found' });
      return;
    }
    res.json(result);
  } catch (e) {
    res.status(500).json({ error: String(e) });
  }
});

app.get('/api/spreadsheets/:id/branches/:branchId/compare', (req, res) => {
  const { id, branchId } = req.params;
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    const session = sessionManager.getSession(id);
    const diff = session.compareBranch(branchId);
    if (!diff) {
      res.status(404).json({ error: 'Branch not found' });
      return;
    }
    res.json(diff);
  } catch (e) {
    res.status(500).json({ error: String(e) });
  }
});

app.post('/api/spreadsheets/:id/branches/:branchId/merge', (req, res) => {
  const { id, branchId } = req.params;
  const { batchId, force } = req.body ?? {};
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    const session = sessionManager.getSession(id);
    const result = session.mergeBranch(branchId, {
      batchId: batchId ?? null,
      force: force === true,
    });
    if (!result) {
      res.status(404).json({ error: 'Branch not found' });
      return;
    }
    res.json(result);
  } catch (e) {
    res.status(500).json({ error: String(e) });
  }
});

app.post('/api/spreadsheets/:id/branches/:branchId/resolve', (req, res) => {
  const { id, branchId } = req.params;
  const { resolutions, batchId } = req.body;
  if (!resolutions || typeof resolutions !== 'object') {
    res.status(400).json({ error: 'resolutions object required' });
    return;
  }
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    const session = sessionManager.getSession(id);
    const result = session.resolveConflictsAndMerge(branchId, resolutions, {
      batchId: batchId ?? null,
    });
    if (!result) {
      res.status(404).json({ error: 'Branch not found' });
      return;
    }
    res.json(result);
  } catch (e) {
    res.status(500).json({ error: String(e) });
  }
});

app.delete('/api/spreadsheets/:id/branches/:branchId', (req, res) => {
  const { id, branchId } = req.params;
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) {
    res.status(404).json({ error: 'Spreadsheet not found' });
    return;
  }
  try {
    const session = sessionManager.getSession(id);
    const deleted = session.deleteBranch(branchId);
    if (!deleted) {
      res.status(404).json({ error: 'Branch not found' });
      return;
    }
    res.json({ deleted: true });
  } catch (e) {
    res.status(500).json({ error: String(e) });
  }
});

app.get('/api/spreadsheets/:id/protected-ranges', (req, res) => {
  const { id } = req.params;
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  try {
    const session = sessionManager.getSession(id);
    res.json({ ranges: session.getProtectedRanges() });
  } catch (e) { res.status(500).json({ error: String(e) }); }
});

app.post('/api/spreadsheets/:id/protected-ranges', (req, res) => {
  const { id } = req.params;
  const { sheetId, startRow, startCol, endRow, endCol, description } = req.body;
  if (!sheetId || typeof sheetId !== 'string') {
    res.status(400).json({ error: 'sheetId required' });
    return;
  }
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  try {
    const session = sessionManager.getSession(id);
    const range = session.addProtectedRange({
      sheetId, startRow, startCol, endRow, endCol, description,
    });
    res.json(range);
  } catch (e) { res.status(400).json({ error: String(e) }); }
});

app.delete('/api/spreadsheets/:id/protected-ranges/:rangeId', (req, res) => {
  const { id, rangeId } = req.params;
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  try {
    const session = sessionManager.getSession(id);
    const removed = session.removeProtectedRange(rangeId);
    if (!removed) { res.status(404).json({ error: 'Range not found' }); return; }
    res.json({ removed: true });
  } catch (e) { res.status(500).json({ error: String(e) }); }
});

app.post('/api/spreadsheets/:id/proposals', (req, res) => {
  const { id } = req.params;
  const { branchId, proposer, title, description, requiredApprovals, changes } = req.body;
  if (!branchId || !title || !Array.isArray(changes)) {
    res.status(400).json({ error: 'branchId, title, and changes array required' });
    return;
  }
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  try {
    const session = sessionManager.getSession(id);
    const proposal = session.createProposal({
      branchId,
      proposer: proposer ?? 'anonymous',
      title,
      description,
      requiredApprovals,
      changes,
    });
    res.json(proposal);
  } catch (e) { res.status(400).json({ error: String(e) }); }
});

app.get('/api/spreadsheets/:id/proposals', (req, res) => {
  const { id } = req.params;
  const status = req.query.status as string | undefined;
  const branchId = req.query.branchId as string | undefined;
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  try {
    const session = sessionManager.getSession(id);
    const proposals = session.listProposals({
      status: status as any,
      branchId,
    });
    res.json({ proposals });
  } catch (e) { res.status(500).json({ error: String(e) }); }
});

app.get('/api/spreadsheets/:id/proposals/:proposalId', (req, res) => {
  const { id, proposalId } = req.params;
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  try {
    const session = sessionManager.getSession(id);
    const proposal = session.getProposal(proposalId);
    if (!proposal) { res.status(404).json({ error: 'Proposal not found' }); return; }
    res.json(proposal);
  } catch (e) { res.status(500).json({ error: String(e) }); }
});

app.post('/api/spreadsheets/:id/proposals/:proposalId/approve', (req, res) => {
  const { id, proposalId } = req.params;
  const { approver, batchId, force } = req.body ?? {};
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  try {
    const session = sessionManager.getSession(id);
    const result = session.approveProposal(proposalId, approver ?? 'anonymous', {
      batchId: batchId ?? null,
      force: force === true,
    });
    res.json(result);
  } catch (e) { res.status(400).json({ error: String(e) }); }
});

app.post('/api/spreadsheets/:id/proposals/:proposalId/reject', (req, res) => {
  const { id, proposalId } = req.params;
  const { rejecter, reason } = req.body ?? {};
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  try {
    const session = sessionManager.getSession(id);
    const proposal = session.rejectProposal(proposalId, rejecter ?? 'anonymous', reason);
    res.json(proposal);
  } catch (e) { res.status(400).json({ error: String(e) }); }
});

app.post('/api/spreadsheets/:id/proposals/:proposalId/withdraw', (req, res) => {
  const { id, proposalId } = req.params;
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  try {
    const session = sessionManager.getSession(id);
    const proposal = session.withdrawProposal(proposalId);
    res.json(proposal);
  } catch (e) { res.status(400).json({ error: String(e) }); }
});

app.post('/api/spreadsheets/:id/proposals/:proposalId/expire', (req, res) => {
  const { id, proposalId } = req.params;
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  try {
    const session = sessionManager.getSession(id);
    const proposal = session.expireProposal(proposalId);
    res.json(proposal);
  } catch (e) { res.status(400).json({ error: String(e) }); }
});

app.post('/api/spreadsheets/:id/proposals/:proposalId/rebase', (req, res) => {
  const { id, proposalId } = req.params;
  const { newBranchId } = req.body;
  if (!newBranchId) { res.status(400).json({ error: 'newBranchId required' }); return; }
  const existing = db.prepare('SELECT id FROM spreadsheets WHERE id = ?').get(id);
  if (!existing) { res.status(404).json({ error: 'Spreadsheet not found' }); return; }
  try {
    const session = sessionManager.getSession(id);
    const proposal = session.rebaseProposal(proposalId, newBranchId);
    res.json(proposal);
  } catch (e) { res.status(400).json({ error: String(e) }); }
});

  const server = http.createServer(app);
  const wss = new WebSocketServer({ server, path: '/ws' });

  wss.on('connection', (ws, req) => {
    const url = new URL(req.url || '', `http://${req.headers.host || 'localhost'}`);
    const spreadsheetId = url.searchParams.get('spreadsheetId');
    if (!spreadsheetId) {
      ws.close(4000, 'spreadsheetId required');
      return;
    }

    let session: WorkbookSession;
    try {
      session = sessionManager.getSession(spreadsheetId);
    } catch (e) {
      ws.close(4004, 'spreadsheet not found');
      return;
    }

    ws.on('message', (data) => {
      try {
        const msg = JSON.parse(data.toString()) as ClientMessage;
        if (msg.spreadsheetId !== spreadsheetId) return;
        session.handleMessage(ws, msg);
      } catch (e) {
        console.error('Failed to handle message:', e);
      }
    });

    ws.on('close', () => {
      session.removeSubscriber(ws);
    });
  });

  const cleanupInterval = setInterval(() => sessionManager.cleanup(), 60000);

  server.listen(PORT, () => {
    console.log(`Server is running on port ${PORT}`);
    console.log(`Database: ${dbPath}`);
    console.log(`WebSocket: ws://localhost:${PORT}/ws?spreadsheetId=<id>`);
  });

  return { app, server, wss, db, sessionManager, cleanupInterval };
}

export { app };

if (require.main === module) {
  bootstrap();
}


