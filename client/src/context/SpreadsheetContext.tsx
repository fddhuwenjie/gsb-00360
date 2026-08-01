import React, { createContext, useContext, useReducer, useCallback, useEffect, useRef } from 'react';
import { v4 as uuidv4 } from 'uuid';
import axios from 'axios';
import type {
  Sheet,
  Selection,
  HistoryState,
  Format,
  MergedCell,
  Chart,
  Spreadsheet,
  ConditionFormat,
  DataValidation,
  Comment,
} from '../types';
import {
  ROW_COUNT,
  COL_COUNT,
} from '../types';
import {
  positionToCellRef,
  cellRefToPosition,
  cloneSheets,
  adjustFormulaRef,
  validateCellValue,
} from '../utils/cellUtils';
import { CalcBridge } from '../utils/calcBridge';
import { CollabClient, buildWebSocketUrl, type ConnectionStatus } from '../collab/collabClient';
import type { CellChange } from '@shared/index';

const calcBridge = new CalcBridge();

interface SpreadsheetState {
  spreadsheetId: string | null;
  spreadsheetName: string;
  sheets: Sheet[];
  activeSheetId: string;
  selection: Selection | null;
  editingCell: string | null;
  clipboard: { cells: Record<string, { value: string; formula: string | null }>; startRow: number; startCol: number; endRow: number; endCol: number } | null;
  history: HistoryState[];
  historyIndex: number;
  isReadOnly: boolean;
  sharePermission: 'read' | 'edit' | null;
  calculatedValues: Record<string, string>;
  errors: Record<string, string>;
  loading: boolean;
  lastSaved: Date | null;
  connectionStatus: ConnectionStatus;
  collabEnabled: boolean;
}

type SpreadsheetAction =
  | { type: 'SET_SPREADSHEET'; payload: Spreadsheet }
  | { type: 'SET_ACTIVE_SHEET'; payload: string }
  | { type: 'SET_SELECTION'; payload: Selection | null }
  | { type: 'SET_EDITING_CELL'; payload: string | null }
  | { type: 'UPDATE_CELL'; payload: { sheetId: string; cellRef: string; value: string; formula: string | null; fromCollab?: boolean } }
  | { type: 'BATCH_UPDATE_CELLS'; payload: { sheetId: string; updates: Record<string, { value: string; formula: string | null }>; fromCollab?: boolean } }
  | { type: 'SERVER_APPLY'; payload: { values: Record<string, string>; errors: Record<string, string>; sheets?: Sheet[] } }
  | { type: 'SET_CONNECTION_STATUS'; payload: ConnectionStatus }
  | { type: 'SET_COLLAB_ENABLED'; payload: boolean }
  | { type: 'SET_FORMAT'; payload: { sheetId: string; cellRefs: string[]; format: Partial<Format> } }
  | { type: 'MERGE_CELLS'; payload: { sheetId: string; range: { startRow: number; startCol: number; endRow: number; endCol: number } } }
  | { type: 'UNMERGE_CELLS'; payload: { sheetId: string; cellRef: string } }
  | { type: 'SET_COLUMN_WIDTH'; payload: { sheetId: string; col: number; width: number } }
  | { type: 'SET_ROW_HEIGHT'; payload: { sheetId: string; row: number; height: number } }
  | { type: 'SET_FROZEN_ROWS'; payload: { sheetId: string; count: number } }
  | { type: 'SET_FROZEN_COLS'; payload: { sheetId: string; count: number } }
  | { type: 'INSERT_ROW'; payload: { sheetId: string; atIndex: number } }
  | { type: 'DELETE_ROW'; payload: { sheetId: string; rowIndex: number } }
  | { type: 'INSERT_COLUMN'; payload: { sheetId: string; atIndex: number } }
  | { type: 'DELETE_COLUMN'; payload: { sheetId: string; colIndex: number } }
  | { type: 'COPY'; payload: { sheetId: string; startRow: number; startCol: number; endRow: number; endCol: number } }
  | { type: 'PASTE'; payload: { sheetId: string; targetRow: number; targetCol: number } }
  | { type: 'UNDO' }
  | { type: 'REDO' }
  | { type: 'ADD_SHEET'; payload: { name: string } }
  | { type: 'DELETE_SHEET'; payload: string }
  | { type: 'RENAME_SHEET'; payload: { id: string; name: string } }
  | { type: 'REORDER_SHEETS'; payload: string[] }
  | { type: 'ADD_CHART'; payload: Chart }
  | { type: 'UPDATE_CHART'; payload: Chart }
  | { type: 'DELETE_CHART'; payload: { sheetId: string; chartId: string } }
  | { type: 'ADD_CONDITION_FORMAT'; payload: { sheetId: string; conditionFormat: ConditionFormat } }
  | { type: 'UPDATE_CONDITION_FORMAT'; payload: { sheetId: string; conditionFormat: ConditionFormat } }
  | { type: 'DELETE_CONDITION_FORMAT'; payload: { sheetId: string; conditionFormatId: string } }
  | { type: 'SET_DATA_VALIDATION'; payload: { sheetId: string; cellRef: string; validation: DataValidation | null } }
  | { type: 'BATCH_SET_DATA_VALIDATION'; payload: { sheetId: string; cellRefs: string[]; validation: DataValidation | null } }
  | { type: 'ADD_COMMENT'; payload: { sheetId: string; cellRef: string; comment: Comment } }
  | { type: 'UPDATE_COMMENT'; payload: { sheetId: string; cellRef: string; comment: Comment } }
  | { type: 'DELETE_COMMENT'; payload: { sheetId: string; cellRef: string } }
  | { type: 'RECALCULATE' }
  | { type: 'SET_READ_ONLY'; payload: boolean }
  | { type: 'SET_SHARE_PERMISSION'; payload: 'read' | 'edit' | null }
  | { type: 'SET_SPREADSHEET_NAME'; payload: string }
  | { type: 'SET_LAST_SAVED'; payload: Date };

const MAX_HISTORY = 50;

function incrementalCalc(sheets: Sheet[], changes: CellChange[]): { values: Record<string, string>; errors: Record<string, string> } {
  calcBridge.setSheets(sheets);
  const result = calcBridge.applyChanges(changes);
  return { values: result.values, errors: result.errors };
}

function rebuildCalc(sheets: Sheet[]): { values: Record<string, string>; errors: Record<string, string> } {
  const result = calcBridge.reset(sheets);
  return { values: result.values, errors: result.errors };
}

function initialState(): SpreadsheetState {
  return {
    spreadsheetId: null,
    spreadsheetName: '未命名表格',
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
        charts: [],
        conditionFormats: [],
        dataValidations: {},
        comments: {},
      },
    ],
    activeSheetId: 'sheet1',
    selection: null,
    editingCell: null,
    clipboard: null,
    history: [],
    historyIndex: -1,
    isReadOnly: false,
    sharePermission: null,
    calculatedValues: {},
    errors: {},
    loading: true,
    lastSaved: null,
    connectionStatus: 'disconnected',
    collabEnabled: true,
  };
}

function saveToHistory(state: SpreadsheetState): SpreadsheetState {
  const historyEntry: HistoryState = {
    sheets: cloneSheets(state.sheets),
    activeSheetId: state.activeSheetId,
  };
  
  const newHistory = state.history.slice(0, state.historyIndex + 1);
  newHistory.push(historyEntry);
  
  if (newHistory.length > MAX_HISTORY) {
    newHistory.shift();
    return {
      ...state,
      history: newHistory,
      historyIndex: newHistory.length - 1,
    };
  }
  
  return {
    ...state,
    history: newHistory,
    historyIndex: newHistory.length - 1,
  };
}

function reducer(state: SpreadsheetState, action: SpreadsheetAction): SpreadsheetState {
  switch (action.type) {
    case 'SET_SPREADSHEET': {
      const { id, name, data } = action.payload;
      const recalc = rebuildCalc(data.sheets);
      const historyEntry: HistoryState = {
        sheets: cloneSheets(data.sheets),
        activeSheetId: data.sheets[0]?.id || '',
      };
      return {
        ...state,
        spreadsheetId: id,
        spreadsheetName: name,
        sheets: data.sheets,
        activeSheetId: data.sheets[0]?.id || state.activeSheetId,
        calculatedValues: recalc.values,
        errors: recalc.errors,
        loading: false,
        history: [historyEntry],
        historyIndex: 0,
      };
    }

    case 'SET_SPREADSHEET_NAME': {
      return { ...state, spreadsheetName: action.payload };
    }

    case 'SET_ACTIVE_SHEET': {
      return { ...state, activeSheetId: action.payload };
    }

    case 'SET_SELECTION': {
      return { ...state, selection: action.payload };
    }

    case 'SET_EDITING_CELL': {
      return { ...state, editingCell: action.payload };
    }

    case 'UPDATE_CELL': {
      if (state.isReadOnly) return state;
      const { sheetId, cellRef, value, formula, fromCollab } = action.payload;
      let newState = {
        ...state,
        sheets: state.sheets.map((sheet) =>
          sheet.id === sheetId
            ? {
                ...sheet,
                cells: {
                  ...sheet.cells,
                  [cellRef]: { value, formula },
                },
              }
            : sheet
        ),
      };
      if (!fromCollab) {
        const changes: CellChange[] = [{ sheetId, address: cellRef, value, formula }];
        const recalc = incrementalCalc(newState.sheets, changes);
        newState = { ...newState, calculatedValues: recalc.values, errors: recalc.errors };
        return saveToHistory(newState);
      }
      return newState;
    }

    case 'BATCH_UPDATE_CELLS': {
      if (state.isReadOnly) return state;
      const { sheetId, updates, fromCollab } = action.payload;
      let newState = {
        ...state,
        sheets: state.sheets.map((sheet) =>
          sheet.id === sheetId
            ? {
                ...sheet,
                cells: {
                  ...sheet.cells,
                  ...updates,
                },
              }
            : sheet
        ),
      };
      if (!fromCollab) {
        const changes: CellChange[] = Object.entries(updates).map(([address, c]) => ({
          sheetId,
          address,
          value: c.value,
          formula: c.formula,
        }));
        const recalc = incrementalCalc(newState.sheets, changes);
        newState = { ...newState, calculatedValues: recalc.values, errors: recalc.errors };
        return saveToHistory(newState);
      }
      return newState;
    }

    case 'SERVER_APPLY': {
      const { values, errors, sheets } = action.payload;
      return {
        ...state,
        calculatedValues: values,
        errors,
        sheets: sheets ?? state.sheets,
      };
    }

    case 'SET_CONNECTION_STATUS': {
      return { ...state, connectionStatus: action.payload };
    }

    case 'SET_COLLAB_ENABLED': {
      return { ...state, collabEnabled: action.payload };
    }

    case 'SET_FORMAT': {
      if (state.isReadOnly) return state;
      const { sheetId, cellRefs, format } = action.payload;
      let newState = {
        ...state,
        sheets: state.sheets.map((sheet) => {
          if (sheet.id !== sheetId) return sheet;
          const newFormats = { ...sheet.formats };
          for (const ref of cellRefs) {
            newFormats[ref] = { ...newFormats[ref], ...format };
          }
          return { ...sheet, formats: newFormats };
        }),
      };
      return saveToHistory(newState);
    }

    case 'MERGE_CELLS': {
      if (state.isReadOnly) return state;
      const { sheetId, range } = action.payload;
      let newState = {
        ...state,
        sheets: state.sheets.map((sheet) => {
          if (sheet.id !== sheetId) return sheet;
          const newMerged: MergedCell[] = sheet.mergedCells.filter(
            (m) =>
              !(
                m.startRow >= range.startRow &&
                m.endRow <= range.endRow &&
                m.startCol >= range.startCol &&
                m.endCol <= range.endCol
              )
          );
          newMerged.push(range);
          return { ...sheet, mergedCells: newMerged };
        }),
      };
      return saveToHistory(newState);
    }

    case 'UNMERGE_CELLS': {
      if (state.isReadOnly) return state;
      const { sheetId, cellRef } = action.payload;
      const pos = cellRefToPosition(cellRef);
      let newState = {
        ...state,
        sheets: state.sheets.map((sheet) => {
          if (sheet.id !== sheetId) return sheet;
          return {
            ...sheet,
            mergedCells: sheet.mergedCells.filter(
              (m) =>
                !(
                  pos.row >= m.startRow &&
                  pos.row <= m.endRow &&
                  pos.col >= m.startCol &&
                  pos.col <= m.endCol
                )
            ),
          };
        }),
      };
      return saveToHistory(newState);
    }

    case 'SET_COLUMN_WIDTH': {
      if (state.isReadOnly) return state;
      const { sheetId, col, width } = action.payload;
      return {
        ...state,
        sheets: state.sheets.map((sheet) =>
          sheet.id === sheetId
            ? {
                ...sheet,
                columnWidths: { ...sheet.columnWidths, [col.toString()]: width },
              }
            : sheet
        ),
      };
    }

    case 'SET_ROW_HEIGHT': {
      if (state.isReadOnly) return state;
      const { sheetId, row, height } = action.payload;
      return {
        ...state,
        sheets: state.sheets.map((sheet) =>
          sheet.id === sheetId
            ? {
                ...sheet,
                rowHeights: { ...sheet.rowHeights, [row.toString()]: height },
              }
            : sheet
        ),
      };
    }

    case 'SET_FROZEN_ROWS': {
      if (state.isReadOnly) return state;
      const { sheetId, count } = action.payload;
      return saveToHistory({
        ...state,
        sheets: state.sheets.map((sheet) =>
          sheet.id === sheetId ? { ...sheet, frozenRows: count } : sheet
        ),
      });
    }

    case 'SET_FROZEN_COLS': {
      if (state.isReadOnly) return state;
      const { sheetId, count } = action.payload;
      return saveToHistory({
        ...state,
        sheets: state.sheets.map((sheet) =>
          sheet.id === sheetId ? { ...sheet, frozenCols: count } : sheet
        ),
      });
    }

    case 'INSERT_ROW': {
      if (state.isReadOnly) return state;
      const { sheetId, atIndex } = action.payload;
      let newState = {
        ...state,
        sheets: state.sheets.map((sheet) => {
          if (sheet.id !== sheetId) return sheet;
          const newCells: Record<string, any> = {};
          const newFormats: Record<string, any> = {};
          for (const [ref, cell] of Object.entries(sheet.cells)) {
            const pos = cellRefToPosition(ref);
            if (pos.row >= atIndex) {
              const newRef = positionToCellRef(pos.row + 1, pos.col);
              newCells[newRef] = cell;
            } else {
              newCells[ref] = cell;
            }
          }
          for (const [ref, fmt] of Object.entries(sheet.formats)) {
            const pos = cellRefToPosition(ref);
            if (pos.row >= atIndex) {
              const newRef = positionToCellRef(pos.row + 1, pos.col);
              newFormats[newRef] = fmt;
            } else {
              newFormats[ref] = fmt;
            }
          }
          const newRowHeights: Record<string, number> = {};
          for (const [r, h] of Object.entries(sheet.rowHeights)) {
            const rowNum = parseInt(r, 10);
            if (rowNum >= atIndex) {
              newRowHeights[(rowNum + 1).toString()] = h;
            } else {
              newRowHeights[r] = h;
            }
          }
          const newMerged = sheet.mergedCells.map((m) => ({
            ...m,
            startRow: m.startRow >= atIndex ? m.startRow + 1 : m.startRow,
            endRow: m.endRow >= atIndex ? m.endRow + 1 : m.endRow,
          }));
          return {
            ...sheet,
            cells: newCells,
            formats: newFormats,
            rowHeights: newRowHeights,
            mergedCells: newMerged,
          };
        }),
      };
      const recalc = rebuildCalc(newState.sheets);
      newState = { ...newState, calculatedValues: recalc.values, errors: recalc.errors };
      return saveToHistory(newState);
    }

    case 'DELETE_ROW': {
      if (state.isReadOnly) return state;
      const { sheetId, rowIndex } = action.payload;
      let newState = {
        ...state,
        sheets: state.sheets.map((sheet) => {
          if (sheet.id !== sheetId) return sheet;
          const newCells: Record<string, any> = {};
          const newFormats: Record<string, any> = {};
          for (const [ref, cell] of Object.entries(sheet.cells)) {
            const pos = cellRefToPosition(ref);
            if (pos.row === rowIndex) continue;
            if (pos.row > rowIndex) {
              const newRef = positionToCellRef(pos.row - 1, pos.col);
              newCells[newRef] = cell;
            } else {
              newCells[ref] = cell;
            }
          }
          for (const [ref, fmt] of Object.entries(sheet.formats)) {
            const pos = cellRefToPosition(ref);
            if (pos.row === rowIndex) continue;
            if (pos.row > rowIndex) {
              const newRef = positionToCellRef(pos.row - 1, pos.col);
              newFormats[newRef] = fmt;
            } else {
              newFormats[ref] = fmt;
            }
          }
          const newRowHeights: Record<string, number> = {};
          for (const [r, h] of Object.entries(sheet.rowHeights)) {
            const rowNum = parseInt(r, 10);
            if (rowNum === rowIndex) continue;
            if (rowNum > rowIndex) {
              newRowHeights[(rowNum - 1).toString()] = h;
            } else {
              newRowHeights[r] = h;
            }
          }
          const newMerged = sheet.mergedCells
            .filter((m) => !(m.startRow <= rowIndex && m.endRow >= rowIndex))
            .map((m) => ({
              ...m,
              startRow: m.startRow > rowIndex ? m.startRow - 1 : m.startRow,
              endRow: m.endRow > rowIndex ? m.endRow - 1 : m.endRow,
            }));
          return {
            ...sheet,
            cells: newCells,
            formats: newFormats,
            rowHeights: newRowHeights,
            mergedCells: newMerged,
          };
        }),
      };
      const recalc = rebuildCalc(newState.sheets);
      newState = { ...newState, calculatedValues: recalc.values, errors: recalc.errors };
      return saveToHistory(newState);
    }

    case 'INSERT_COLUMN': {
      if (state.isReadOnly) return state;
      const { sheetId, atIndex } = action.payload;
      let newState = {
        ...state,
        sheets: state.sheets.map((sheet) => {
          if (sheet.id !== sheetId) return sheet;
          const newCells: Record<string, any> = {};
          const newFormats: Record<string, any> = {};
          for (const [ref, cell] of Object.entries(sheet.cells)) {
            const pos = cellRefToPosition(ref);
            if (pos.col >= atIndex) {
              const newRef = positionToCellRef(pos.row, pos.col + 1);
              newCells[newRef] = cell;
            } else {
              newCells[ref] = cell;
            }
          }
          for (const [ref, fmt] of Object.entries(sheet.formats)) {
            const pos = cellRefToPosition(ref);
            if (pos.col >= atIndex) {
              const newRef = positionToCellRef(pos.row, pos.col + 1);
              newFormats[newRef] = fmt;
            } else {
              newFormats[ref] = fmt;
            }
          }
          const newColWidths: Record<string, number> = {};
          for (const [c, w] of Object.entries(sheet.columnWidths)) {
            const colNum = parseInt(c, 10);
            if (colNum >= atIndex) {
              newColWidths[(colNum + 1).toString()] = w;
            } else {
              newColWidths[c] = w;
            }
          }
          const newMerged = sheet.mergedCells.map((m) => ({
            ...m,
            startCol: m.startCol >= atIndex ? m.startCol + 1 : m.startCol,
            endCol: m.endCol >= atIndex ? m.endCol + 1 : m.endCol,
          }));
          return {
            ...sheet,
            cells: newCells,
            formats: newFormats,
            columnWidths: newColWidths,
            mergedCells: newMerged,
          };
        }),
      };
      const recalc = rebuildCalc(newState.sheets);
      newState = { ...newState, calculatedValues: recalc.values, errors: recalc.errors };
      return saveToHistory(newState);
    }

    case 'DELETE_COLUMN': {
      if (state.isReadOnly) return state;
      const { sheetId, colIndex } = action.payload;
      let newState = {
        ...state,
        sheets: state.sheets.map((sheet) => {
          if (sheet.id !== sheetId) return sheet;
          const newCells: Record<string, any> = {};
          const newFormats: Record<string, any> = {};
          for (const [ref, cell] of Object.entries(sheet.cells)) {
            const pos = cellRefToPosition(ref);
            if (pos.col === colIndex) continue;
            if (pos.col > colIndex) {
              const newRef = positionToCellRef(pos.row, pos.col - 1);
              newCells[newRef] = cell;
            } else {
              newCells[ref] = cell;
            }
          }
          for (const [ref, fmt] of Object.entries(sheet.formats)) {
            const pos = cellRefToPosition(ref);
            if (pos.col === colIndex) continue;
            if (pos.col > colIndex) {
              const newRef = positionToCellRef(pos.row, pos.col - 1);
              newFormats[newRef] = fmt;
            } else {
              newFormats[ref] = fmt;
            }
          }
          const newColWidths: Record<string, number> = {};
          for (const [c, w] of Object.entries(sheet.columnWidths)) {
            const colNum = parseInt(c, 10);
            if (colNum === colIndex) continue;
            if (colNum > colIndex) {
              newColWidths[(colNum - 1).toString()] = w;
            } else {
              newColWidths[c] = w;
            }
          }
          const newMerged = sheet.mergedCells
            .filter((m) => !(m.startCol <= colIndex && m.endCol >= colIndex))
            .map((m) => ({
              ...m,
              startCol: m.startCol > colIndex ? m.startCol - 1 : m.startCol,
              endCol: m.endCol > colIndex ? m.endCol - 1 : m.endCol,
            }));
          return {
            ...sheet,
            cells: newCells,
            formats: newFormats,
            columnWidths: newColWidths,
            mergedCells: newMerged,
          };
        }),
      };
      const recalc = rebuildCalc(newState.sheets);
      newState = { ...newState, calculatedValues: recalc.values, errors: recalc.errors };
      return saveToHistory(newState);
    }

    case 'COPY': {
      const { sheetId, startRow, startCol, endRow, endCol } = action.payload;
      const sheet = state.sheets.find((s) => s.id === sheetId);
      if (!sheet) return state;
      const cells: Record<string, { value: string; formula: string | null }> = {};
      for (let r = startRow; r <= endRow; r++) {
        for (let c = startCol; c <= endCol; c++) {
          const ref = positionToCellRef(r, c);
          const cell = sheet.cells[ref];
          if (cell) {
            cells[ref] = { value: cell.value, formula: cell.formula };
          }
        }
      }
      return { ...state, clipboard: { cells, startRow, startCol, endRow, endCol } };
    }

    case 'PASTE': {
      if (state.isReadOnly || !state.clipboard) return state;
      const { sheetId, targetRow, targetCol } = action.payload;
      const { cells, startRow, startCol } = state.clipboard;
      const rowOffset = targetRow - startRow;
      const colOffset = targetCol - startCol;
      const updates: Record<string, { value: string; formula: string | null }> = {};
      for (const [ref, cell] of Object.entries(cells)) {
        const pos = cellRefToPosition(ref);
        const newRow = pos.row + rowOffset;
        const newCol = pos.col + colOffset;
        if (newRow >= 0 && newRow < ROW_COUNT && newCol >= 0 && newCol < COL_COUNT) {
          const newRef = positionToCellRef(newRow, newCol);
          if (cell.formula) {
            updates[newRef] = {
              value: '',
              formula: adjustFormulaRef(cell.formula, rowOffset, colOffset),
            };
          } else {
            updates[newRef] = { value: cell.value, formula: null };
          }
        }
      }
      let newState = {
        ...state,
        sheets: state.sheets.map((sheet) =>
          sheet.id === sheetId
            ? {
                ...sheet,
                cells: { ...sheet.cells, ...updates },
              }
            : sheet
        ),
      };
      const pasteChanges: CellChange[] = Object.entries(updates).map(([address, c]) => ({
        sheetId,
        address,
        value: c.value,
        formula: c.formula,
      }));
      const recalc = incrementalCalc(newState.sheets, pasteChanges);
      newState = { ...newState, calculatedValues: recalc.values, errors: recalc.errors };
      return saveToHistory(newState);
    }

    case 'UNDO': {
      if (state.isReadOnly || state.historyIndex <= 0) return state;
      const prevIndex = state.historyIndex - 1;
      const prevState = state.history[prevIndex];
      const recalc = rebuildCalc(prevState.sheets);
      return {
        ...state,
        sheets: cloneSheets(prevState.sheets),
        activeSheetId: prevState.activeSheetId,
        historyIndex: prevIndex,
        calculatedValues: recalc.values,
        errors: recalc.errors,
      };
    }

    case 'REDO': {
      if (state.isReadOnly || state.historyIndex >= state.history.length - 1) return state;
      const nextIndex = state.historyIndex + 1;
      const nextState = state.history[nextIndex];
      const recalc = rebuildCalc(nextState.sheets);
      return {
        ...state,
        sheets: cloneSheets(nextState.sheets),
        activeSheetId: nextState.activeSheetId,
        historyIndex: nextIndex,
        calculatedValues: recalc.values,
        errors: recalc.errors,
      };
    }

    case 'ADD_SHEET': {
      if (state.isReadOnly) return state;
      const newSheet: Sheet = {
        id: uuidv4(),
        name: action.payload.name,
        index: state.sheets.length,
        cells: {},
        formats: {},
        mergedCells: [],
        columnWidths: {},
        rowHeights: {},
        frozenRows: 0,
        frozenCols: 0,
        charts: [],
        conditionFormats: [],
        dataValidations: {},
        comments: {},
      };
      let newState = {
        ...state,
        sheets: [...state.sheets, newSheet],
        activeSheetId: newSheet.id,
      };
      const recalc = rebuildCalc(newState.sheets);
      newState = { ...newState, calculatedValues: recalc.values, errors: recalc.errors };
      return saveToHistory(newState);
    }

    case 'ADD_CONDITION_FORMAT': {
      if (state.isReadOnly) return state;
      const { sheetId, conditionFormat } = action.payload;
      return saveToHistory({
        ...state,
        sheets: state.sheets.map((sheet) =>
          sheet.id === sheetId
            ? {
                ...sheet,
                conditionFormats: [...sheet.conditionFormats, conditionFormat],
              }
            : sheet
        ),
      });
    }

    case 'UPDATE_CONDITION_FORMAT': {
      if (state.isReadOnly) return state;
      const { sheetId, conditionFormat } = action.payload;
      return saveToHistory({
        ...state,
        sheets: state.sheets.map((sheet) =>
          sheet.id === sheetId
            ? {
                ...sheet,
                conditionFormats: sheet.conditionFormats.map((cf) =>
                  cf.id === conditionFormat.id ? conditionFormat : cf
                ),
              }
            : sheet
        ),
      });
    }

    case 'DELETE_CONDITION_FORMAT': {
      if (state.isReadOnly) return state;
      const { sheetId, conditionFormatId } = action.payload;
      return saveToHistory({
        ...state,
        sheets: state.sheets.map((sheet) =>
          sheet.id === sheetId
            ? {
                ...sheet,
                conditionFormats: sheet.conditionFormats.filter(
                  (cf) => cf.id !== conditionFormatId
                ),
              }
            : sheet
        ),
      });
    }

    case 'SET_DATA_VALIDATION': {
      if (state.isReadOnly) return state;
      const { sheetId, cellRef, validation } = action.payload;
      return saveToHistory({
        ...state,
        sheets: state.sheets.map((sheet) => {
          if (sheet.id !== sheetId) return sheet;
          const newValidations = { ...sheet.dataValidations };
          if (validation) {
            newValidations[cellRef] = validation;
          } else {
            delete newValidations[cellRef];
          }
          return { ...sheet, dataValidations: newValidations };
        }),
      });
    }

    case 'BATCH_SET_DATA_VALIDATION': {
      if (state.isReadOnly) return state;
      const { sheetId, cellRefs, validation } = action.payload;
      return saveToHistory({
        ...state,
        sheets: state.sheets.map((sheet) => {
          if (sheet.id !== sheetId) return sheet;
          const newValidations = { ...sheet.dataValidations };
          for (const cellRef of cellRefs) {
            if (validation) {
              newValidations[cellRef] = validation;
            } else {
              delete newValidations[cellRef];
            }
          }
          return { ...sheet, dataValidations: newValidations };
        }),
      });
    }

    case 'ADD_COMMENT':
    case 'UPDATE_COMMENT': {
      if (state.isReadOnly) return state;
      const { sheetId, cellRef, comment } = action.payload;
      return saveToHistory({
        ...state,
        sheets: state.sheets.map((sheet) =>
          sheet.id === sheetId
            ? {
                ...sheet,
                comments: { ...sheet.comments, [cellRef]: comment },
              }
            : sheet
        ),
      });
    }

    case 'DELETE_COMMENT': {
      if (state.isReadOnly) return state;
      const { sheetId, cellRef } = action.payload;
      return saveToHistory({
        ...state,
        sheets: state.sheets.map((sheet) => {
          if (sheet.id !== sheetId) return sheet;
          const newComments = { ...sheet.comments };
          delete newComments[cellRef];
          return { ...sheet, comments: newComments };
        }),
      });
    }

    case 'DELETE_SHEET': {
      if (state.isReadOnly || state.sheets.length <= 1) return state;
      const remaining = state.sheets.filter((s) => s.id !== action.payload);
      const newActive = remaining[0].id;
      let newState = { ...state, sheets: remaining, activeSheetId: newActive };
      const recalc = rebuildCalc(newState.sheets);
      newState = { ...newState, calculatedValues: recalc.values, errors: recalc.errors };
      return saveToHistory(newState);
    }

    case 'RENAME_SHEET': {
      if (state.isReadOnly) return state;
      return {
        ...state,
        sheets: state.sheets.map((sheet) =>
          sheet.id === action.payload.id ? { ...sheet, name: action.payload.name } : sheet
        ),
      };
    }

    case 'REORDER_SHEETS': {
      if (state.isReadOnly) return state;
      const ordered = action.payload.map((id) => state.sheets.find((s) => s.id === id)!).filter(Boolean);
      return saveToHistory({ ...state, sheets: ordered.map((s, i) => ({ ...s, index: i })) });
    }

    case 'ADD_CHART': {
      if (state.isReadOnly) return state;
      const chart = action.payload;
      return saveToHistory({
        ...state,
        sheets: state.sheets.map((sheet) =>
          sheet.id === chart.sheetId ? { ...sheet, charts: [...sheet.charts, chart] } : sheet
        ),
      });
    }

    case 'UPDATE_CHART': {
      if (state.isReadOnly) return state;
      const chart = action.payload;
      return saveToHistory({
        ...state,
        sheets: state.sheets.map((sheet) =>
          sheet.id === chart.sheetId
            ? { ...sheet, charts: sheet.charts.map((c) => (c.id === chart.id ? chart : c)) }
            : sheet
        ),
      });
    }

    case 'DELETE_CHART': {
      if (state.isReadOnly) return state;
      const { sheetId, chartId } = action.payload;
      return saveToHistory({
        ...state,
        sheets: state.sheets.map((sheet) =>
          sheet.id === sheetId
            ? { ...sheet, charts: sheet.charts.filter((c) => c.id !== chartId) }
            : sheet
        ),
      });
    }

    case 'RECALCULATE': {
      const recalc = rebuildCalc(state.sheets);
      return { ...state, calculatedValues: recalc.values, errors: recalc.errors };
    }

    case 'SET_READ_ONLY': {
      return { ...state, isReadOnly: action.payload };
    }

    case 'SET_SHARE_PERMISSION': {
      return { ...state, sharePermission: action.payload };
    }

    case 'SET_LAST_SAVED': {
      return { ...state, lastSaved: action.payload };
    }

    default:
      return state;
  }
}

interface SpreadsheetContextType extends SpreadsheetState {
  dispatch: React.Dispatch<SpreadsheetAction>;
  loadSpreadsheet: (id: string) => Promise<void>;
  loadSharedSpreadsheet: (token: string) => Promise<void>;
  createNewSpreadsheet: (name?: string) => Promise<string>;
  saveSpreadsheet: () => Promise<void>;
  generateShareLink: (permission: 'read' | 'edit') => Promise<{ token: string; permission: string; url: string }>;
  getCellDisplayValue: (sheetId: string, cellRef: string) => string;
  getSelectedCellRefs: () => string[];
  getDataValidationError: (sheetId: string, cellRef: string) => string | null;
  commitCellEdit: (sheetId: string, cellRef: string, value: string, formula: string | null) => void;
  commitBatchCells: (sheetId: string, updates: Record<string, { value: string; formula: string | null }>) => void;
  collabClient: CollabClient | null;
}

const SpreadsheetContext = createContext<SpreadsheetContextType | null>(null);

export const SpreadsheetProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const [state, dispatch] = useReducer(reducer, undefined, initialState);
  const saveTimeoutRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const isSavingRef = useRef(false);
  const collabClientRef = useRef<CollabClient | null>(null);
  const stateRef = useRef(state);
  stateRef.current = state;

  const syncFromEngine = useCallback(() => {
    const snap = calcBridge.snapshot();
    dispatch({
      type: 'SERVER_APPLY',
      payload: { values: snap.values, errors: snap.errors },
    });
  }, []);

  useEffect(() => {
    if (!state.spreadsheetId || state.isReadOnly || !state.collabEnabled) {
      if (collabClientRef.current) {
        collabClientRef.current.destroy();
        collabClientRef.current = null;
        dispatch({ type: 'SET_CONNECTION_STATUS', payload: 'disconnected' });
      }
      return;
    }
    const sheets = state.sheets.map((s) => ({ id: s.id, name: s.name }));
    calcBridge.setSheets(state.sheets);
    const client = new CollabClient(
      {
        spreadsheetId: state.spreadsheetId,
        getUrl: () => buildWebSocketUrl(state.spreadsheetId!),
        onUpdate: syncFromEngine,
        onStatus: (status) => dispatch({ type: 'SET_CONNECTION_STATUS', payload: status }),
      },
      sheets,
      calcBridge.getEngine()
    );
    collabClientRef.current = client;
    client.connect();
    return () => {
      client.destroy();
      collabClientRef.current = null;
    };
  }, [state.spreadsheetId, state.isReadOnly, state.collabEnabled, syncFromEngine]);

  const commitCellEdit = useCallback(
    (sheetId: string, cellRef: string, value: string, formula: string | null) => {
      const connected =
        !!collabClientRef.current && stateRef.current.connectionStatus === 'connected';
      dispatch({
        type: 'UPDATE_CELL',
        payload: { sheetId, cellRef, value, formula, fromCollab: connected },
      });
      if (connected) {
        const changes: CellChange[] = [{ sheetId, address: cellRef, value, formula }];
        collabClientRef.current!.localEdit(changes);
      }
    },
    []
  );

  const commitBatchCells = useCallback(
    (sheetId: string, updates: Record<string, { value: string; formula: string | null }>) => {
      const connected =
        !!collabClientRef.current && stateRef.current.connectionStatus === 'connected';
      dispatch({
        type: 'BATCH_UPDATE_CELLS',
        payload: { sheetId, updates, fromCollab: connected },
      });
      if (connected) {
        const changes: CellChange[] = Object.entries(updates).map(([address, c]) => ({
          sheetId,
          address,
          value: c.value,
          formula: c.formula,
        }));
        collabClientRef.current!.localEdit(changes);
      }
    },
    []
  );

  const autoSave = useCallback(() => {
    if (!state.spreadsheetId || state.isReadOnly || isSavingRef.current) return;
    
    if (saveTimeoutRef.current) {
      clearTimeout(saveTimeoutRef.current);
    }
    
    saveTimeoutRef.current = setTimeout(async () => {
      isSavingRef.current = true;
      try {
        await axios.put(`/api/spreadsheets/${state.spreadsheetId}`, {
          name: state.spreadsheetName,
          data: { sheets: state.sheets },
        });
        dispatch({ type: 'SET_LAST_SAVED', payload: new Date() });
      } catch (error) {
        console.error('Auto-save failed:', error);
      } finally {
        isSavingRef.current = false;
      }
    }, 1000);
  }, [state.spreadsheetId, state.spreadsheetName, state.sheets, state.isReadOnly]);

  useEffect(() => {
    autoSave();
    return () => {
      if (saveTimeoutRef.current) {
        clearTimeout(saveTimeoutRef.current);
      }
    };
  }, [autoSave]);

  const loadSpreadsheet = useCallback(async (id: string) => {
    try {
      const response = await axios.get(`/api/spreadsheets/${id}`);
      dispatch({ type: 'SET_SPREADSHEET', payload: response.data });
    } catch (error) {
      console.error('Failed to load spreadsheet:', error);
      throw error;
    }
  }, []);

  const loadSharedSpreadsheet = useCallback(async (token: string) => {
    try {
      const response = await axios.get(`/api/share/${token}`);
      const { spreadsheet, permission } = response.data;
      dispatch({ type: 'SET_SPREADSHEET', payload: spreadsheet });
      dispatch({ type: 'SET_SHARE_PERMISSION', payload: permission });
      dispatch({ type: 'SET_READ_ONLY', payload: permission === 'read' });
    } catch (error) {
      console.error('Failed to load shared spreadsheet:', error);
      throw error;
    }
  }, []);

  const createNewSpreadsheet = useCallback(async (name: string = '未命名表格') => {
    try {
      const response = await axios.post('/api/spreadsheets', { name });
      dispatch({ type: 'SET_SPREADSHEET', payload: response.data });
      return response.data.id;
    } catch (error) {
      console.error('Failed to create spreadsheet:', error);
      throw error;
    }
  }, []);

  const saveSpreadsheet = useCallback(async () => {
    if (!state.spreadsheetId || state.isReadOnly) return;
    isSavingRef.current = true;
    try {
      await axios.put(`/api/spreadsheets/${state.spreadsheetId}`, {
        name: state.spreadsheetName,
        data: { sheets: state.sheets },
      });
      dispatch({ type: 'SET_LAST_SAVED', payload: new Date() });
    } finally {
      isSavingRef.current = false;
    }
  }, [state.spreadsheetId, state.spreadsheetName, state.sheets, state.isReadOnly]);

  const generateShareLink = useCallback(async (permission: 'read' | 'edit') => {
    if (!state.spreadsheetId) throw new Error('No spreadsheet loaded');
    const response = await axios.post(`/api/spreadsheets/${state.spreadsheetId}/share`, { permission });
    return response.data;
  }, [state.spreadsheetId]);

  const getCellDisplayValue = useCallback(
    (sheetId: string, cellRef: string) => {
      const fullRef = `${sheetId}!${cellRef}`;
      if (state.errors[fullRef]) {
        return state.errors[fullRef];
      }
      return state.calculatedValues[fullRef] ?? '';
    },
    [state.calculatedValues, state.errors]
  );

  const getSelectedCellRefs = useCallback(() => {
    if (!state.selection) return [];
    const refs: string[] = [];
    const { start, end } = state.selection;
    const minRow = Math.min(start.row, end.row);
    const maxRow = Math.max(start.row, end.row);
    const minCol = Math.min(start.col, end.col);
    const maxCol = Math.max(start.col, end.col);
    for (let r = minRow; r <= maxRow; r++) {
      for (let c = minCol; c <= maxCol; c++) {
        refs.push(positionToCellRef(r, c));
      }
    }
    return refs;
  }, [state.selection]);

  const getDataValidationError = useCallback(
    (sheetId: string, cellRef: string): string | null => {
      const sheet = state.sheets.find((s) => s.id === sheetId);
      if (!sheet) return null;

      const validation = sheet.dataValidations[cellRef];
      if (!validation) return null;

      const cellValue = state.calculatedValues[`${sheetId}!${cellRef}`] ?? sheet.cells[cellRef]?.value ?? '';
      
      const result = validateCellValue(cellValue, validation);
      return result.valid ? null : result.errorMessage || '输入无效';
    },
    [state.sheets, state.calculatedValues]
  );

  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if (state.editingCell) return;
      
      if ((e.metaKey || e.ctrlKey) && e.key === 'z') {
        e.preventDefault();
        if (e.shiftKey) {
          dispatch({ type: 'REDO' });
        } else {
          dispatch({ type: 'UNDO' });
        }
      } else if ((e.metaKey || e.ctrlKey) && e.key === 'c') {
        if (state.selection) {
          dispatch({
            type: 'COPY',
            payload: {
              sheetId: state.activeSheetId,
              startRow: Math.min(state.selection.start.row, state.selection.end.row),
              startCol: Math.min(state.selection.start.col, state.selection.end.col),
              endRow: Math.max(state.selection.start.row, state.selection.end.row),
              endCol: Math.max(state.selection.start.col, state.selection.end.col),
            },
          });
        }
      } else if ((e.metaKey || e.ctrlKey) && e.key === 'v') {
        if (state.selection) {
          dispatch({
            type: 'PASTE',
            payload: {
              sheetId: state.activeSheetId,
              targetRow: state.selection.start.row,
              targetCol: state.selection.start.col,
            },
          });
        }
      }
    };

    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [state.editingCell, state.selection, state.activeSheetId]);

  const value: SpreadsheetContextType = {
    ...state,
    dispatch,
    loadSpreadsheet,
    loadSharedSpreadsheet,
    createNewSpreadsheet,
    saveSpreadsheet,
    generateShareLink,
    getCellDisplayValue,
    getSelectedCellRefs,
    getDataValidationError,
    commitCellEdit,
    commitBatchCells,
    collabClient: collabClientRef.current,
  };

  return <SpreadsheetContext.Provider value={value}>{children}</SpreadsheetContext.Provider>;
};

export const useSpreadsheet = (): SpreadsheetContextType => {
  const context = useContext(SpreadsheetContext);
  if (!context) {
    throw new Error('useSpreadsheet must be used within a SpreadsheetProvider');
  }
  return context;
};
