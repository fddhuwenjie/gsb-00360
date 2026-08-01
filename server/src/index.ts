import express from 'express';
import cors from 'cors';
import Database from 'better-sqlite3';
import { v4 as uuidv4 } from 'uuid';
import path from 'path';
import fs from 'fs';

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

app.listen(PORT, () => {
  console.log(`Server is running on port ${PORT}`);
  console.log(`Database: ${dbPath}`);
});
