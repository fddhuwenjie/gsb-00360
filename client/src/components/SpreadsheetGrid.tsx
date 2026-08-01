import React, { useState, useRef, useEffect, useCallback } from 'react';
import { useSpreadsheet } from '../context/SpreadsheetContext';
import { ROW_COUNT, COL_COUNT, HEADER_WIDTH, HEADER_HEIGHT } from '../types';
import type { Comment, DataValidation } from '../types';
import {
  colIndexToLetter,
  positionToCellRef,
  formatValue,
  isInMergedCell,
  getColumnWidth,
  getRowHeight,
  getCellConditionFormat,
  validateCellValue,
} from '../utils/cellUtils';

const SpreadsheetGrid: React.FC = () => {
  const {
    sheets,
    activeSheetId,
    selection,
    editingCell,
    dispatch,
    getCellDisplayValue,
    errors,
    isReadOnly,
  } = useSpreadsheet();

  const activeSheet = sheets.find((s) => s.id === activeSheetId);
  const gridRef = useRef<HTMLDivElement>(null);
  const [editValue, setEditValue] = useState('');
  const [isDragging, setIsDragging] = useState(false);
  const [isResizing, setIsResizing] = useState(false);
  const [resizeCol, setResizeCol] = useState<number | null>(null);
  const [resizeStartX, setResizeStartX] = useState(0);
  const [resizeStartWidth, setResizeStartWidth] = useState(0);

  const [contextMenu, setContextMenu] = useState<{ x: number; y: number; cellRef: string } | null>(null);
  const [showCommentDialog, setShowCommentDialog] = useState<{ cellRef: string; comment?: Comment } | null>(null);
  const [showValidationDialog, setShowValidationDialog] = useState<{ cellRefs: string[] } | null>(null);
  const [showConditionFormatDialog, setShowConditionFormatDialog] = useState<{ range: string } | null>(null);

  const scrollLeftRef = useRef(0);
  const scrollTopRef = useRef(0);

  useEffect(() => {
    const grid = gridRef.current;
    if (!grid) return;
    const handleScroll = () => {
      scrollLeftRef.current = grid.scrollLeft;
      scrollTopRef.current = grid.scrollTop;
    };
    grid.addEventListener('scroll', handleScroll);
    return () => grid.removeEventListener('scroll', handleScroll);
  }, []);

  const getCellPosition = useCallback(
    (row: number, col: number) => {
      if (!activeSheet) return { left: 0, top: 0 };
      let left = HEADER_WIDTH;
      let top = HEADER_HEIGHT;
      for (let c = 0; c < col; c++) {
        left += getColumnWidth(activeSheet.columnWidths, c);
      }
      for (let r = 0; r < row; r++) {
        top += getRowHeight(activeSheet.rowHeights, r);
      }
      return { left, top };
    },
    [activeSheet]
  );

  const getTotalWidth = useCallback(() => {
    if (!activeSheet) return HEADER_WIDTH;
    let width = HEADER_WIDTH;
    for (let c = 0; c < COL_COUNT; c++) {
      width += getColumnWidth(activeSheet.columnWidths, c);
    }
    return width;
  }, [activeSheet]);

  const getTotalHeight = useCallback(() => {
    if (!activeSheet) return HEADER_HEIGHT;
    let height = HEADER_HEIGHT;
    for (let r = 0; r < ROW_COUNT; r++) {
      height += getRowHeight(activeSheet.rowHeights, r);
    }
    return height;
  }, [activeSheet]);

  const getFrozenWidth = useCallback(() => {
    if (!activeSheet || activeSheet.frozenCols === 0) return 0;
    let width = 0;
    for (let c = 0; c < activeSheet.frozenCols; c++) {
      width += getColumnWidth(activeSheet.columnWidths, c);
    }
    return width;
  }, [activeSheet]);

  const getFrozenHeight = useCallback(() => {
    if (!activeSheet || activeSheet.frozenRows === 0) return 0;
    let height = 0;
    for (let r = 0; r < activeSheet.frozenRows; r++) {
      height += getRowHeight(activeSheet.rowHeights, r);
    }
    return height;
  }, [activeSheet]);

  const isCellSelected = useCallback(
    (row: number, col: number) => {
      if (!selection) return false;
      const minRow = Math.min(selection.start.row, selection.end.row);
      const maxRow = Math.max(selection.start.row, selection.end.row);
      const minCol = Math.min(selection.start.col, selection.end.col);
      const maxCol = Math.max(selection.start.col, selection.end.col);
      return row >= minRow && row <= maxRow && col >= minCol && col <= maxCol;
    },
    [selection]
  );

  const isActiveCell = useCallback(
    (row: number, col: number) => {
      if (!selection) return false;
      return selection.start.row === row && selection.start.col === col;
    },
    [selection]
  );

  const handleCellMouseDown = (row: number, col: number, e: React.MouseEvent) => {
    if (isReadOnly || isResizing) return;
    e.preventDefault();
    setIsDragging(true);
    const cellRef = positionToCellRef(row, col);
    if (editingCell && editingCell !== cellRef) {
      commitEdit();
    }
    dispatch({
      type: 'SET_SELECTION',
      payload: { start: { row, col }, end: { row, col } },
    });
  };

  const handleCellMouseEnter = (row: number, col: number) => {
    if (!isDragging || isReadOnly || isResizing) return;
    dispatch({
      type: 'SET_SELECTION',
      payload: selection
        ? { start: selection.start, end: { row, col } }
        : { start: { row, col }, end: { row, col } },
    });
  };

  const handleMouseUp = useCallback(() => {
    setIsDragging(false);
    setIsResizing(false);
    setResizeCol(null);
  }, []);

  useEffect(() => {
    document.addEventListener('mouseup', handleMouseUp);
    return () => document.removeEventListener('mouseup', handleMouseUp);
  }, [handleMouseUp]);

  const handleCellDoubleClick = (row: number, col: number) => {
    if (isReadOnly) return;
    startEditing(row, col);
  };

  const startEditing = (row: number, col: number) => {
    const cellRef = positionToCellRef(row, col);
    const cell = activeSheet?.cells[cellRef];
    const value = cell?.formula || cell?.value || '';
    setEditValue(value);
    dispatch({ type: 'SET_EDITING_CELL', payload: cellRef });
  };

  const commitEdit = useCallback(() => {
    if (!editingCell || !activeSheet) return;
    const value = editValue.trim();
    const formula = value.startsWith('=') ? value : null;
    const cellValue = formula ? '' : value;
    dispatch({
      type: 'UPDATE_CELL',
      payload: {
        sheetId: activeSheetId,
        cellRef: editingCell,
        value: cellValue,
        formula,
      },
    });
    dispatch({ type: 'SET_EDITING_CELL', payload: null });
  }, [editingCell, editValue, activeSheet, activeSheetId, dispatch]);

  const cancelEdit = useCallback(() => {
    dispatch({ type: 'SET_EDITING_CELL', payload: null });
    setEditValue('');
  }, [dispatch]);

  const handleKeyDown = (e: React.KeyboardEvent) => {
    if (!editingCell) return;
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      commitEdit();
      if (selection) {
        const nextRow = Math.min(selection.start.row + 1, ROW_COUNT - 1);
        dispatch({
          type: 'SET_SELECTION',
          payload: { start: { row: nextRow, col: selection.start.col }, end: { row: nextRow, col: selection.start.col } },
        });
      }
    } else if (e.key === 'Escape') {
      e.preventDefault();
      cancelEdit();
    } else if (e.key === 'Tab') {
      e.preventDefault();
      commitEdit();
      if (selection) {
        const nextCol = e.shiftKey
          ? Math.max(selection.start.col - 1, 0)
          : Math.min(selection.start.col + 1, COL_COUNT - 1);
        dispatch({
          type: 'SET_SELECTION',
          payload: { start: { row: selection.start.row, col: nextCol }, end: { row: selection.start.row, col: nextCol } },
        });
      }
    }
  };

  useEffect(() => {
    const handleGridKeyDown = (e: KeyboardEvent) => {
      if (editingCell || !selection || isReadOnly) return;
      const { start } = selection;
      let newRow = start.row;
      let newCol = start.col;

      if (e.key === 'ArrowUp') {
        e.preventDefault();
        newRow = Math.max(0, start.row - 1);
      } else if (e.key === 'ArrowDown') {
        e.preventDefault();
        newRow = Math.min(ROW_COUNT - 1, start.row + 1);
      } else if (e.key === 'ArrowLeft') {
        e.preventDefault();
        newCol = Math.max(0, start.col - 1);
      } else if (e.key === 'ArrowRight') {
        e.preventDefault();
        newCol = Math.min(COL_COUNT - 1, start.col + 1);
      } else if (e.key === 'Enter' || e.key === 'F2') {
        e.preventDefault();
        startEditing(start.row, start.col);
        return;
      } else if (e.key === 'Delete' || e.key === 'Backspace') {
        e.preventDefault();
        const cellRefs: string[] = [];
        const minRow = Math.min(selection.start.row, selection.end.row);
        const maxRow = Math.max(selection.start.row, selection.end.row);
        const minCol = Math.min(selection.start.col, selection.end.col);
        const maxCol = Math.max(selection.start.col, selection.end.col);
        for (let r = minRow; r <= maxRow; r++) {
          for (let c = minCol; c <= maxCol; c++) {
            cellRefs.push(positionToCellRef(r, c));
          }
        }
        const updates: Record<string, { value: string; formula: string | null }> = {};
        for (const ref of cellRefs) {
          updates[ref] = { value: '', formula: null };
        }
        dispatch({
          type: 'BATCH_UPDATE_CELLS',
          payload: { sheetId: activeSheetId, updates },
        });
        return;
      } else if (e.key.length === 1 && !e.metaKey && !e.ctrlKey && !e.altKey) {
        e.preventDefault();
        startEditing(start.row, start.col);
        setEditValue(e.key);
        return;
      }

      if (newRow !== start.row || newCol !== start.col) {
        dispatch({
          type: 'SET_SELECTION',
          payload: { start: { row: newRow, col: newCol }, end: { row: newRow, col: newCol } },
        });
      }
    };

    window.addEventListener('keydown', handleGridKeyDown);
    return () => window.removeEventListener('keydown', handleGridKeyDown);
  }, [editingCell, selection, isReadOnly, activeSheetId, dispatch]);

  const handleResizeMouseDown = (col: number, e: React.MouseEvent) => {
    if (isReadOnly) return;
    e.preventDefault();
    e.stopPropagation();
    setIsResizing(true);
    setResizeCol(col);
    setResizeStartX(e.clientX);
    if (activeSheet) {
      setResizeStartWidth(getColumnWidth(activeSheet.columnWidths, col));
    }
  };

  const handleMouseMove = useCallback(
    (e: MouseEvent) => {
      if (!isResizing || resizeCol === null || !activeSheet) return;
      const diff = e.clientX - resizeStartX;
      const newWidth = Math.max(50, resizeStartWidth + diff);
      dispatch({
        type: 'SET_COLUMN_WIDTH',
        payload: { sheetId: activeSheetId, col: resizeCol, width: newWidth },
      });
    },
    [isResizing, resizeCol, resizeStartX, resizeStartWidth, activeSheet, activeSheetId, dispatch]
  );

  useEffect(() => {
    if (isResizing) {
      document.addEventListener('mousemove', handleMouseMove);
      return () => document.removeEventListener('mousemove', handleMouseMove);
    }
  }, [isResizing, handleMouseMove]);

  const getCellStyle = (row: number, col: number) => {
    if (!activeSheet) return {};
    const cellRef = positionToCellRef(row, col);
    const format = activeSheet.formats[cellRef];
    const fullRef = `${activeSheetId}!${cellRef}`;
    const hasError = !!errors[fullRef];
    const displayValue = getCellDisplayValue(activeSheetId, cellRef);
    
    const conditionFormat = getCellConditionFormat(activeSheet, cellRef, displayValue);

    const style: React.CSSProperties = {
      fontWeight: format?.bold ? 'bold' : 'normal',
      fontStyle: format?.italic ? 'italic' : 'normal',
      textDecoration: format?.underline ? 'underline' : 'none',
      color: hasError ? '#dc2626' : conditionFormat.fontColor || format?.color || '#1f2937',
      backgroundColor: conditionFormat.bgColor || format?.bgColor || 'transparent',
      fontSize: format?.fontSize ? `${format.fontSize}px` : '13px',
      fontFamily: format?.fontFamily || 'inherit',
      textAlign: format?.textAlign || 'left',
    };

    return style;
  };

  const handleContextMenu = (e: React.MouseEvent, cellRef: string) => {
    e.preventDefault();
    e.stopPropagation();
    setContextMenu({ x: e.clientX, y: e.clientY, cellRef });
  };

  const handleCommentClick = (cellRef: string, comment?: Comment) => {
    setShowCommentDialog({ cellRef, comment });
    setContextMenu(null);
  };

  const handleValidationClick = (cellRefs: string[]) => {
    setShowValidationDialog({ cellRefs });
    setContextMenu(null);
  };

  const handleConditionFormatClick = (range: string) => {
    setShowConditionFormatDialog({ range });
    setContextMenu(null);
  };

  const getValidationError = (cellRef: string): string | null => {
    if (!activeSheet) return null;
    const validation = activeSheet.dataValidations[cellRef];
    if (!validation) return null;
    const displayValue = getCellDisplayValue(activeSheetId, cellRef);
    const result = validateCellValue(displayValue, validation);
    return result.valid ? null : result.errorMessage || '输入无效';
  };

  const renderCell = (row: number, col: number) => {
    if (!activeSheet) return null;

    const mergeResult = isInMergedCell(row, col, activeSheet.mergedCells);
    if (mergeResult.isMerged && !mergeResult.isMain) {
      return null;
    }

    const cellRef = positionToCellRef(row, col);
    const { left, top } = getCellPosition(row, col);
    const colWidth = getColumnWidth(activeSheet.columnWidths, col);
    const rowHeight = getRowHeight(activeSheet.rowHeights, row);

    let width = colWidth;
    let height = rowHeight;

    if (mergeResult.isMain && mergeResult.mergeInfo) {
      const { startCol, endCol, startRow, endRow } = mergeResult.mergeInfo;
      width = 0;
      for (let c = startCol; c <= endCol; c++) {
        width += getColumnWidth(activeSheet.columnWidths, c);
      }
      height = 0;
      for (let r = startRow; r <= endRow; r++) {
        height += getRowHeight(activeSheet.rowHeights, r);
      }
    }

    const format = activeSheet.formats[cellRef];
    const fullRef = `${activeSheetId}!${cellRef}`;
    const hasError = !!errors[fullRef];
    const displayValue = getCellDisplayValue(activeSheetId, cellRef);
    const formattedValue = formatValue(displayValue, format);
    const isSelected = isCellSelected(row, col);
    const isActive = isActiveCell(row, col);
    const isEditing = editingCell === cellRef;

    const isFrozenRow = activeSheet.frozenRows > 0 && row < activeSheet.frozenRows;
    const isFrozenCol = activeSheet.frozenCols > 0 && col < activeSheet.frozenCols;

    const hasComment = !!activeSheet.comments[cellRef];
    const validationError = getValidationError(cellRef);
    const hasValidationError = !!validationError;
    const comment = activeSheet.comments[cellRef];

    const cellStyle: React.CSSProperties = {
      position: 'absolute',
      left,
      top,
      width,
      height,
      borderRight: '1px solid #e5e7eb',
      borderBottom: '1px solid #e5e7eb',
      padding: '0 6px',
      overflow: 'hidden',
      textOverflow: 'ellipsis',
      whiteSpace: 'nowrap',
      boxSizing: 'border-box',
      cursor: 'cell',
      outline: 'none',
      ...getCellStyle(row, col),
      ...(isSelected && {
        backgroundColor: '#eff6ff',
      }),
      ...(isActive && {
        outline: '2px solid #3b82f6',
        outlineOffset: '-2px',
        zIndex: 20,
      }),
      ...(isFrozenRow && {
        position: 'sticky',
        top: HEADER_HEIGHT,
        zIndex: isFrozenCol ? 40 : 30,
      }),
      ...(isFrozenCol && {
        position: 'sticky',
        left: HEADER_WIDTH,
        zIndex: isFrozenRow ? 40 : 30,
      }),
      ...(hasError && {
        color: '#dc2626',
      }),
    };

    const tooltipContent = () => {
      if (hasComment) {
        return `${comment.author} (${new Date(comment.createdAt).toLocaleString()}): ${comment.content}`;
      }
      if (hasValidationError) {
        return validationError;
      }
      return displayValue;
    };

    return (
      <div
        key={cellRef}
        style={cellStyle}
        onMouseDown={(e) => handleCellMouseDown(row, col, e)}
        onMouseEnter={() => handleCellMouseEnter(row, col)}
        onDoubleClick={() => handleCellDoubleClick(row, col)}
        onContextMenu={(e) => handleContextMenu(e, cellRef)}
        title={tooltipContent()}
      >
        {isEditing ? (
          <textarea
            value={editValue}
            onChange={(e) => setEditValue(e.target.value)}
            onKeyDown={handleKeyDown}
            onBlur={commitEdit}
            autoFocus
            style={{
              width: '100%',
              height: '100%',
              border: 'none',
              outline: 'none',
              resize: 'none',
              fontFamily: 'inherit',
              fontSize: 'inherit',
              fontWeight: 'inherit',
              fontStyle: 'inherit',
              color: 'inherit',
              backgroundColor: '#ffffff',
              padding: '0 6px',
              margin: 0,
              boxSizing: 'border-box',
            }}
          />
        ) : (
          <span style={{ lineHeight: `${rowHeight}px` }}>{formattedValue}</span>
        )}
        {hasComment && (
          <div
            style={{
              position: 'absolute',
              top: 0,
              right: 0,
              width: 0,
              height: 0,
              borderTop: '6px solid #3b82f6',
              borderLeft: '6px solid transparent',
            }}
          />
        )}
        {hasValidationError && (
          <div
            style={{
              position: 'absolute',
              top: 0,
              right: hasComment ? '8px' : 0,
              width: 0,
              height: 0,
              borderTop: '6px solid #dc2626',
              borderLeft: '6px solid transparent',
            }}
          />
        )}
      </div>
    );
  };

  const renderColumnHeaders = () => {
    if (!activeSheet) return null;
    const headers = [];
    let left = HEADER_WIDTH;

    for (let col = 0; col < COL_COUNT; col++) {
      const colWidth = getColumnWidth(activeSheet.columnWidths, col);
      const isFrozen = activeSheet.frozenCols > 0 && col < activeSheet.frozenCols;

      headers.push(
        <div
          key={`header-col-${col}`}
          style={{
            position: 'absolute',
            left,
            top: 0,
            width: colWidth,
            height: HEADER_HEIGHT,
            borderRight: '1px solid #e5e7eb',
            borderBottom: '1px solid #e5e7eb',
            backgroundColor: '#f9fafb',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            fontWeight: 500,
            fontSize: '12px',
            color: '#374151',
            userSelect: 'none',
            ...(isFrozen && {
              position: 'sticky',
              left: HEADER_WIDTH + (col > 0 ? getFrozenWidth() - getColumnWidth(activeSheet.columnWidths, col) : 0),
              zIndex: 50,
            }),
          }}
        >
          {colIndexToLetter(col)}
          <div
            style={{
              position: 'absolute',
              right: -3,
              top: 0,
              width: 6,
              height: '100%',
              cursor: 'col-resize',
              zIndex: 100,
            }}
            onMouseDown={(e) => handleResizeMouseDown(col, e)}
          />
        </div>
      );
      left += colWidth;
    }

    return headers;
  };

  const renderRowHeaders = () => {
    if (!activeSheet) return null;
    const headers = [];
    let top = HEADER_HEIGHT;

    for (let row = 0; row < ROW_COUNT; row++) {
      const rowHeight = getRowHeight(activeSheet.rowHeights, row);
      const isFrozen = activeSheet.frozenRows > 0 && row < activeSheet.frozenRows;

      headers.push(
        <div
          key={`header-row-${row}`}
          style={{
            position: 'absolute',
            left: 0,
            top,
            width: HEADER_WIDTH,
            height: rowHeight,
            borderRight: '1px solid #e5e7eb',
            borderBottom: '1px solid #e5e7eb',
            backgroundColor: '#f9fafb',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            fontWeight: 500,
            fontSize: '12px',
            color: '#374151',
            userSelect: 'none',
            ...(isFrozen && {
              position: 'sticky',
              top: HEADER_HEIGHT + (row > 0 ? getFrozenHeight() - getRowHeight(activeSheet.rowHeights, row) : 0),
              zIndex: 50,
            }),
          }}
        >
          {row + 1}
        </div>
      );
      top += rowHeight;
    }

    return headers;
  };

  const renderCornerHeader = () => (
    <div
      style={{
        position: 'sticky',
        left: 0,
        top: 0,
        width: HEADER_WIDTH,
        height: HEADER_HEIGHT,
        backgroundColor: '#f3f4f6',
        borderRight: '1px solid #e5e7eb',
        borderBottom: '1px solid #e5e7eb',
        zIndex: 100,
      }}
    />
  );

  const renderSelectionFillHandle = () => {
    if (!selection || editingCell || !activeSheet) return null;

    const { start, end } = selection;
    const maxRow = Math.max(start.row, end.row);
    const maxCol = Math.max(start.col, end.col);

    const { left, top } = getCellPosition(maxRow, maxCol);
    const colWidth = getColumnWidth(activeSheet.columnWidths, maxCol);
    const rowHeight = getRowHeight(activeSheet.rowHeights, maxRow);

    return (
      <div
        style={{
          position: 'absolute',
          left: left + colWidth - 4,
          top: top + rowHeight - 4,
          width: 8,
          height: 8,
          backgroundColor: '#3b82f6',
          border: '1px solid #ffffff',
          cursor: 'crosshair',
          zIndex: 1000,
        }}
      />
    );
  };

  const renderCells = () => {
    const cells = [];
    for (let row = 0; row < ROW_COUNT; row++) {
      for (let col = 0; col < COL_COUNT; col++) {
        const cell = renderCell(row, col);
        if (cell) {
          cells.push(cell);
        }
      }
    }
    return cells;
  };

  const [commentContent, setCommentContent] = useState('');
  const [validationType, setValidationType] = useState<'number' | 'textLength' | 'list' | 'date'>('number');
  const [validationMin, setValidationMin] = useState('');
  const [validationMax, setValidationMax] = useState('');
  const [validationOptions, setValidationOptions] = useState('');
  const [conditionType, setConditionType] = useState<'greaterThan' | 'lessThan' | 'equal' | 'between' | 'contains'>('greaterThan');
  const [conditionValues, setConditionValues] = useState<string[]>(['']);
  const [conditionBgColor, setConditionBgColor] = useState('#fef3c7');
  const [conditionFontColor, setConditionFontColor] = useState('');

  const handleSaveComment = () => {
    if (!showCommentDialog || !activeSheetId) return;
    const { cellRef, comment } = showCommentDialog;
    const now = new Date().toISOString();
    const newComment = {
      id: comment?.id || `comment-${Date.now()}`,
      author: '当前用户',
      content: commentContent,
      createdAt: comment?.createdAt || now,
      updatedAt: now,
    };
    dispatch({
      type: comment ? 'UPDATE_COMMENT' : 'ADD_COMMENT',
      payload: { sheetId: activeSheetId, cellRef, comment: newComment },
    });
    setShowCommentDialog(null);
    setCommentContent('');
  };

  const handleDeleteComment = () => {
    if (!showCommentDialog || !activeSheetId) return;
    dispatch({
      type: 'DELETE_COMMENT',
      payload: { sheetId: activeSheetId, cellRef: showCommentDialog.cellRef },
    });
    setShowCommentDialog(null);
    setCommentContent('');
  };

  const handleSaveValidation = () => {
    if (!showValidationDialog || !activeSheetId) return;
    const validation: DataValidation = {
      type: validationType,
      min: validationMin || undefined,
      max: validationMax || undefined,
      options: validationType === 'list' ? validationOptions.split(',').map(s => s.trim()).filter(Boolean) : undefined,
    };
    dispatch({
      type: 'BATCH_SET_DATA_VALIDATION',
      payload: { sheetId: activeSheetId, cellRefs: showValidationDialog.cellRefs, validation },
    });
    setShowValidationDialog(null);
    setValidationMin('');
    setValidationMax('');
    setValidationOptions('');
  };

  const handleRemoveValidation = () => {
    if (!showValidationDialog || !activeSheetId) return;
    dispatch({
      type: 'BATCH_SET_DATA_VALIDATION',
      payload: { sheetId: activeSheetId, cellRefs: showValidationDialog.cellRefs, validation: null },
    });
    setShowValidationDialog(null);
  };

  const handleSaveConditionFormat = () => {
    if (!showConditionFormatDialog || !activeSheetId) return;
    const newCondition = {
      id: `cf-${Date.now()}`,
      type: conditionType,
      range: showConditionFormatDialog.range,
      values: conditionValues.filter(Boolean),
      bgColor: conditionBgColor || undefined,
      fontColor: conditionFontColor || undefined,
      priority: activeSheet?.conditionFormats.length || 0,
    };
    dispatch({
      type: 'ADD_CONDITION_FORMAT',
      payload: { sheetId: activeSheetId, conditionFormat: newCondition },
    });
    setShowConditionFormatDialog(null);
    setConditionValues(['']);
  };

  useEffect(() => {
    const handleClickOutside = () => {
      setContextMenu(null);
    };
    document.addEventListener('click', handleClickOutside);
    return () => document.removeEventListener('click', handleClickOutside);
  }, []);

  const getSelectedRange = (): string => {
    if (!selection) return 'A1:A1';
    const { start, end } = selection;
    const minRow = Math.min(start.row, end.row);
    const maxRow = Math.max(start.row, end.row);
    const minCol = Math.min(start.col, end.col);
    const maxCol = Math.max(start.col, end.col);
    return `${positionToCellRef(minRow, minCol)}:${positionToCellRef(maxRow, maxCol)}`;
  };

  const getSelectedCellRefs = (): string[] => {
    if (!selection) return [contextMenu?.cellRef || 'A1'];
    const refs: string[] = [];
    const { start, end } = selection;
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
  };

  const frozenWidth = getFrozenWidth();
  const frozenHeight = getFrozenHeight();

  return (
    <div
      ref={gridRef}
      style={{
        position: 'relative',
        width: '100%',
        height: '100%',
        overflow: 'auto',
        backgroundColor: '#ffffff',
      }}
    >
      <div
        style={{
          position: 'relative',
          width: getTotalWidth(),
          height: getTotalHeight(),
        }}
      >
        {frozenWidth > 0 && (
          <div
            style={{
              position: 'sticky',
              left: 0,
              width: HEADER_WIDTH + frozenWidth,
              height: '100%',
              pointerEvents: 'none',
              zIndex: 25,
              boxShadow: '2px 0 4px rgba(0,0,0,0.1)',
            }}
          />
        )}
        {frozenHeight > 0 && (
          <div
            style={{
              position: 'sticky',
              top: 0,
              width: '100%',
              height: HEADER_HEIGHT + frozenHeight,
              pointerEvents: 'none',
              zIndex: 25,
              boxShadow: '0 2px 4px rgba(0,0,0,0.1)',
            }}
          />
        )}

        {renderCornerHeader()}
        {renderColumnHeaders()}
        {renderRowHeaders()}
        {renderCells()}
        {renderSelectionFillHandle()}
      </div>

      {contextMenu && (
        <div
          style={{
            position: 'fixed',
            left: contextMenu.x,
            top: contextMenu.y,
            backgroundColor: '#ffffff',
            border: '1px solid #e5e7eb',
            borderRadius: '4px',
            boxShadow: '0 2px 8px rgba(0,0,0,0.15)',
            zIndex: 10000,
            minWidth: '180px',
          }}
          onClick={(e) => e.stopPropagation()}
        >
          <div
            style={{
              padding: '8px 12px',
              cursor: 'pointer',
              fontSize: '13px',
              borderBottom: '1px solid #f3f4f6',
            }}
            onClick={() => {
              const comment = activeSheet?.comments[contextMenu.cellRef];
              setCommentContent(comment?.content || '');
              handleCommentClick(contextMenu.cellRef, comment);
            }}
          >
            {activeSheet?.comments[contextMenu.cellRef] ? '编辑批注' : '添加批注'}
          </div>
          {activeSheet?.comments[contextMenu.cellRef] && (
            <div
              style={{
                padding: '8px 12px',
                cursor: 'pointer',
                fontSize: '13px',
                color: '#dc2626',
                borderBottom: '1px solid #f3f4f6',
              }}
              onClick={() => {
                dispatch({
                  type: 'DELETE_COMMENT',
                  payload: { sheetId: activeSheetId, cellRef: contextMenu.cellRef },
                });
                setContextMenu(null);
              }}
            >
              删除批注
            </div>
          )}
          <div
            style={{
              padding: '8px 12px',
              cursor: 'pointer',
              fontSize: '13px',
              borderBottom: '1px solid #f3f4f6',
            }}
            onClick={() => handleValidationClick(getSelectedCellRefs())}
          >
            数据验证
          </div>
          <div
            style={{
              padding: '8px 12px',
              cursor: 'pointer',
              fontSize: '13px',
            }}
            onClick={() => handleConditionFormatClick(getSelectedRange())}
          >
            条件格式
          </div>
        </div>
      )}

      {showCommentDialog && (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            backgroundColor: 'rgba(0,0,0,0.5)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 20000,
          }}
          onClick={() => setShowCommentDialog(null)}
        >
          <div
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '8px',
              padding: '20px',
              minWidth: '400px',
              boxShadow: '0 4px 20px rgba(0,0,0,0.2)',
            }}
            onClick={(e) => e.stopPropagation()}
          >
            <h3 style={{ margin: '0 0 16px 0', fontSize: '16px', fontWeight: 600 }}>
              {showCommentDialog.comment ? '编辑批注' : '添加批注'}
            </h3>
            <textarea
              value={commentContent}
              onChange={(e) => setCommentContent(e.target.value)}
              placeholder="输入批注内容..."
              style={{
                width: '100%',
                height: '120px',
                padding: '10px',
                border: '1px solid #d1d5db',
                borderRadius: '4px',
                fontSize: '14px',
                resize: 'vertical',
                marginBottom: '16px',
              }}
              autoFocus
            />
            <div style={{ display: 'flex', gap: '8px', justifyContent: 'flex-end' }}>
              {showCommentDialog.comment && (
                <button
                  onClick={handleDeleteComment}
                  style={{
                    padding: '8px 16px',
                    border: '1px solid #dc2626',
                    backgroundColor: '#ffffff',
                    color: '#dc2626',
                    borderRadius: '4px',
                    cursor: 'pointer',
                    fontSize: '14px',
                  }}
                >
                  删除
                </button>
              )}
              <button
                onClick={() => setShowCommentDialog(null)}
                style={{
                  padding: '8px 16px',
                  border: '1px solid #d1d5db',
                  backgroundColor: '#f9fafb',
                  borderRadius: '4px',
                  cursor: 'pointer',
                  fontSize: '14px',
                }}
              >
                取消
              </button>
              <button
                onClick={handleSaveComment}
                style={{
                  padding: '8px 16px',
                  border: 'none',
                  backgroundColor: '#3b82f6',
                  color: '#ffffff',
                  borderRadius: '4px',
                  cursor: 'pointer',
                  fontSize: '14px',
                }}
              >
                保存
              </button>
            </div>
          </div>
        </div>
      )}

      {showValidationDialog && (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            backgroundColor: 'rgba(0,0,0,0.5)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 20000,
          }}
          onClick={() => setShowValidationDialog(null)}
        >
          <div
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '8px',
              padding: '20px',
              minWidth: '450px',
              boxShadow: '0 4px 20px rgba(0,0,0,0.2)',
            }}
            onClick={(e) => e.stopPropagation()}
          >
            <h3 style={{ margin: '0 0 16px 0', fontSize: '16px', fontWeight: 600 }}>数据验证</h3>
            <div style={{ marginBottom: '12px' }}>
              <label style={{ display: 'block', marginBottom: '6px', fontSize: '14px', fontWeight: 500 }}>验证类型</label>
              <select
                value={validationType}
                onChange={(e) => setValidationType(e.target.value as any)}
                style={{
                  width: '100%',
                  padding: '8px 10px',
                  border: '1px solid #d1d5db',
                  borderRadius: '4px',
                  fontSize: '14px',
                }}
              >
                <option value="number">数字范围</option>
                <option value="textLength">文本长度</option>
                <option value="list">下拉列表</option>
                <option value="date">日期范围</option>
              </select>
            </div>
            {validationType !== 'list' && (
              <>
                <div style={{ marginBottom: '12px' }}>
                  <label style={{ display: 'block', marginBottom: '6px', fontSize: '14px', fontWeight: 500 }}>最小值</label>
                  <input
                    type="text"
                    value={validationMin}
                    onChange={(e) => setValidationMin(e.target.value)}
                    placeholder={validationType === 'date' ? 'YYYY-MM-DD' : '输入最小值'}
                    style={{
                      width: '100%',
                      padding: '8px 10px',
                      border: '1px solid #d1d5db',
                      borderRadius: '4px',
                      fontSize: '14px',
                    }}
                  />
                </div>
                <div style={{ marginBottom: '12px' }}>
                  <label style={{ display: 'block', marginBottom: '6px', fontSize: '14px', fontWeight: 500 }}>最大值</label>
                  <input
                    type="text"
                    value={validationMax}
                    onChange={(e) => setValidationMax(e.target.value)}
                    placeholder={validationType === 'date' ? 'YYYY-MM-DD' : '输入最大值'}
                    style={{
                      width: '100%',
                      padding: '8px 10px',
                      border: '1px solid #d1d5db',
                      borderRadius: '4px',
                      fontSize: '14px',
                    }}
                  />
                </div>
              </>
            )}
            {validationType === 'list' && (
              <div style={{ marginBottom: '12px' }}>
                <label style={{ display: 'block', marginBottom: '6px', fontSize: '14px', fontWeight: 500 }}>选项（用逗号分隔）</label>
                <input
                  type="text"
                  value={validationOptions}
                  onChange={(e) => setValidationOptions(e.target.value)}
                  placeholder="选项1,选项2,选项3"
                  style={{
                    width: '100%',
                    padding: '8px 10px',
                    border: '1px solid #d1d5db',
                    borderRadius: '4px',
                    fontSize: '14px',
                  }}
                />
              </div>
            )}
            <div style={{ display: 'flex', gap: '8px', justifyContent: 'flex-end', marginTop: '16px' }}>
              <button
                onClick={handleRemoveValidation}
                style={{
                  padding: '8px 16px',
                  border: '1px solid #dc2626',
                  backgroundColor: '#ffffff',
                  color: '#dc2626',
                  borderRadius: '4px',
                  cursor: 'pointer',
                  fontSize: '14px',
                }}
              >
                清除验证
              </button>
              <button
                onClick={() => setShowValidationDialog(null)}
                style={{
                  padding: '8px 16px',
                  border: '1px solid #d1d5db',
                  backgroundColor: '#f9fafb',
                  borderRadius: '4px',
                  cursor: 'pointer',
                  fontSize: '14px',
                }}
              >
                取消
              </button>
              <button
                onClick={handleSaveValidation}
                style={{
                  padding: '8px 16px',
                  border: 'none',
                  backgroundColor: '#3b82f6',
                  color: '#ffffff',
                  borderRadius: '4px',
                  cursor: 'pointer',
                  fontSize: '14px',
                }}
              >
                保存
              </button>
            </div>
          </div>
        </div>
      )}

      {showConditionFormatDialog && (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            backgroundColor: 'rgba(0,0,0,0.5)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            zIndex: 20000,
          }}
          onClick={() => setShowConditionFormatDialog(null)}
        >
          <div
            style={{
              backgroundColor: '#ffffff',
              borderRadius: '8px',
              padding: '20px',
              minWidth: '450px',
              boxShadow: '0 4px 20px rgba(0,0,0,0.2)',
            }}
            onClick={(e) => e.stopPropagation()}
          >
            <h3 style={{ margin: '0 0 16px 0', fontSize: '16px', fontWeight: 600 }}>条件格式</h3>
            <div style={{ marginBottom: '12px' }}>
              <label style={{ display: 'block', marginBottom: '6px', fontSize: '14px', fontWeight: 500 }}>条件类型</label>
              <select
                value={conditionType}
                onChange={(e) => {
                  setConditionType(e.target.value as any);
                  setConditionValues(e.target.value === 'between' ? ['', ''] : ['']);
                }}
                style={{
                  width: '100%',
                  padding: '8px 10px',
                  border: '1px solid #d1d5db',
                  borderRadius: '4px',
                  fontSize: '14px',
                }}
              >
                <option value="greaterThan">大于</option>
                <option value="lessThan">小于</option>
                <option value="equal">等于</option>
                <option value="between">介于</option>
                <option value="contains">文本包含</option>
              </select>
            </div>
            <div style={{ marginBottom: '12px' }}>
              <label style={{ display: 'block', marginBottom: '6px', fontSize: '14px', fontWeight: 500 }}>
                {conditionType === 'between' ? '值范围' : conditionType === 'contains' ? '包含文本' : '比较值'}
              </label>
              {conditionType === 'between' ? (
                <div style={{ display: 'flex', gap: '8px' }}>
                  <input
                    type="text"
                    value={conditionValues[0] || ''}
                    onChange={(e) => setConditionValues([e.target.value, conditionValues[1] || ''])}
                    placeholder="最小值"
                    style={{
                      flex: 1,
                      padding: '8px 10px',
                      border: '1px solid #d1d5db',
                      borderRadius: '4px',
                      fontSize: '14px',
                    }}
                  />
                  <input
                    type="text"
                    value={conditionValues[1] || ''}
                    onChange={(e) => setConditionValues([conditionValues[0] || '', e.target.value])}
                    placeholder="最大值"
                    style={{
                      flex: 1,
                      padding: '8px 10px',
                      border: '1px solid #d1d5db',
                      borderRadius: '4px',
                      fontSize: '14px',
                    }}
                  />
                </div>
              ) : (
                <input
                  type="text"
                  value={conditionValues[0] || ''}
                  onChange={(e) => setConditionValues([e.target.value])}
                  placeholder={conditionType === 'contains' ? '输入关键词' : '输入值'}
                  style={{
                    width: '100%',
                    padding: '8px 10px',
                    border: '1px solid #d1d5db',
                    borderRadius: '4px',
                    fontSize: '14px',
                  }}
                />
              )}
            </div>
            <div style={{ marginBottom: '12px' }}>
              <label style={{ display: 'block', marginBottom: '6px', fontSize: '14px', fontWeight: 500 }}>背景颜色</label>
              <div style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
                <input
                  type="color"
                  value={conditionBgColor || '#ffffff'}
                  onChange={(e) => setConditionBgColor(e.target.value)}
                  style={{ width: '40px', height: '32px', border: 'none', cursor: 'pointer' }}
                />
                <input
                  type="text"
                  value={conditionBgColor}
                  onChange={(e) => setConditionBgColor(e.target.value)}
                  placeholder="#ffffff"
                  style={{
                    flex: 1,
                    padding: '8px 10px',
                    border: '1px solid #d1d5db',
                    borderRadius: '4px',
                    fontSize: '14px',
                  }}
                />
              </div>
            </div>
            <div style={{ marginBottom: '12px' }}>
              <label style={{ display: 'block', marginBottom: '6px', fontSize: '14px', fontWeight: 500 }}>字体颜色</label>
              <div style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
                <input
                  type="color"
                  value={conditionFontColor || '#000000'}
                  onChange={(e) => setConditionFontColor(e.target.value)}
                  style={{ width: '40px', height: '32px', border: 'none', cursor: 'pointer' }}
                />
                <input
                  type="text"
                  value={conditionFontColor}
                  onChange={(e) => setConditionFontColor(e.target.value)}
                  placeholder="可选"
                  style={{
                    flex: 1,
                    padding: '8px 10px',
                    border: '1px solid #d1d5db',
                    borderRadius: '4px',
                    fontSize: '14px',
                  }}
                />
              </div>
            </div>
            <div style={{ display: 'flex', gap: '8px', justifyContent: 'flex-end', marginTop: '16px' }}>
              <button
                onClick={() => setShowConditionFormatDialog(null)}
                style={{
                  padding: '8px 16px',
                  border: '1px solid #d1d5db',
                  backgroundColor: '#f9fafb',
                  borderRadius: '4px',
                  cursor: 'pointer',
                  fontSize: '14px',
                }}
              >
                取消
              </button>
              <button
                onClick={handleSaveConditionFormat}
                style={{
                  padding: '8px 16px',
                  border: 'none',
                  backgroundColor: '#3b82f6',
                  color: '#ffffff',
                  borderRadius: '4px',
                  cursor: 'pointer',
                  fontSize: '14px',
                }}
              >
                添加规则
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

export default SpreadsheetGrid;
