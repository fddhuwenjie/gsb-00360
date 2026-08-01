import React, { useState, useRef } from 'react';
import { useSpreadsheet } from '../context/SpreadsheetContext';

interface ContextMenuState {
  visible: boolean;
  x: number;
  y: number;
  sheetId: string;
}

export const SheetTabs: React.FC = () => {
  const { sheets, activeSheetId, isReadOnly, dispatch } = useSpreadsheet();
  const [renamingSheetId, setRenamingSheetId] = useState<string | null>(null);
  const [renameValue, setRenameValue] = useState('');
  const [contextMenu, setContextMenu] = useState<ContextMenuState>({
    visible: false,
    x: 0,
    y: 0,
    sheetId: '',
  });
  const [draggedSheetId, setDraggedSheetId] = useState<string | null>(null);
  const [dragOverSheetId, setDragOverSheetId] = useState<string | null>(null);
  const inputRef = useRef<HTMLInputElement>(null);

  const orderedSheets = [...sheets].sort((a, b) => a.index - b.index);

  const handleSheetClick = (sheetId: string) => {
    if (renamingSheetId === sheetId || isReadOnly) return;
    dispatch({ type: 'SET_ACTIVE_SHEET', payload: sheetId });
    hideContextMenu();
  };

  const handleAddSheet = () => {
    if (isReadOnly) return;
    const existingNames = sheets.map((s) => s.name);
    let newIndex = sheets.length + 1;
    let newName = `Sheet${newIndex}`;
    while (existingNames.includes(newName)) {
      newIndex++;
      newName = `Sheet${newIndex}`;
    }
    dispatch({ type: 'ADD_SHEET', payload: { name: newName } });
  };

  const handleDeleteSheet = (sheetId: string) => {
    if (isReadOnly || sheets.length <= 1) return;
    dispatch({ type: 'DELETE_SHEET', payload: sheetId });
    hideContextMenu();
  };

  const handleDoubleClick = (sheetId: string, sheetName: string, e: React.MouseEvent) => {
    e.stopPropagation();
    if (isReadOnly) return;
    setRenamingSheetId(sheetId);
    setRenameValue(sheetName);
    hideContextMenu();
    setTimeout(() => {
      inputRef.current?.focus();
      inputRef.current?.select();
    }, 0);
  };

  const handleRenameSubmit = () => {
    if (renamingSheetId && renameValue.trim()) {
      dispatch({
        type: 'RENAME_SHEET',
        payload: { id: renamingSheetId, name: renameValue.trim() },
      });
    }
    setRenamingSheetId(null);
    setRenameValue('');
  };

  const handleRenameKeyDown = (e: React.KeyboardEvent) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      handleRenameSubmit();
    } else if (e.key === 'Escape') {
      e.preventDefault();
      setRenamingSheetId(null);
      setRenameValue('');
    }
  };

  const handleRenameBlur = () => {
    handleRenameSubmit();
  };

  const handleContextMenu = (e: React.MouseEvent, sheetId: string) => {
    e.preventDefault();
    e.stopPropagation();
    if (isReadOnly) return;
    setContextMenu({
      visible: true,
      x: e.clientX,
      y: e.clientY,
      sheetId,
    });
  };

  const hideContextMenu = () => {
    setContextMenu((prev) => ({ ...prev, visible: false }));
  };

  const handleDragStart = (e: React.DragEvent, sheetId: string) => {
    if (isReadOnly) {
      e.preventDefault();
      return;
    }
    setDraggedSheetId(sheetId);
    e.dataTransfer.effectAllowed = 'move';
    e.dataTransfer.setData('text/plain', sheetId);
  };

  const handleDragOver = (e: React.DragEvent, sheetId: string) => {
    e.preventDefault();
    if (isReadOnly || draggedSheetId === sheetId) return;
    e.dataTransfer.dropEffect = 'move';
    setDragOverSheetId(sheetId);
  };

  const handleDragLeave = () => {
    setDragOverSheetId(null);
  };

  const handleDrop = (e: React.DragEvent, targetSheetId: string) => {
    e.preventDefault();
    if (isReadOnly || !draggedSheetId || draggedSheetId === targetSheetId) {
      setDraggedSheetId(null);
      setDragOverSheetId(null);
      return;
    }

    const newOrder = orderedSheets.map((s) => s.id);
    const draggedIndex = newOrder.indexOf(draggedSheetId);
    const targetIndex = newOrder.indexOf(targetSheetId);

    if (draggedIndex !== -1 && targetIndex !== -1) {
      newOrder.splice(draggedIndex, 1);
      newOrder.splice(targetIndex, 0, draggedSheetId);
      dispatch({ type: 'REORDER_SHEETS', payload: newOrder });
    }

    setDraggedSheetId(null);
    setDragOverSheetId(null);
  };

  const handleDragEnd = () => {
    setDraggedSheetId(null);
    setDragOverSheetId(null);
  };

  const tabsContainerStyle: React.CSSProperties = {
    display: 'flex',
    alignItems: 'flex-end',
    backgroundColor: '#f1f3f4',
    borderBottom: '1px solid #e0e0e0',
    padding: '0 8px',
    minHeight: '36px',
    overflowX: 'auto',
    overflowY: 'hidden',
    userSelect: 'none',
  };

  const tabStyle = (sheetId: string): React.CSSProperties => {
    const isActive = sheetId === activeSheetId;
    const isDragging = sheetId === draggedSheetId;
    const isDragOver = sheetId === dragOverSheetId;

    return {
      display: 'flex',
      alignItems: 'center',
      padding: '8px 16px',
      marginRight: '2px',
      backgroundColor: isActive ? '#ffffff' : '#e8eaed',
      border: `1px solid ${isActive ? '#dadce0' : 'transparent'}`,
      borderBottom: isActive ? '1px solid #ffffff' : '1px solid transparent',
      borderRadius: '4px 4px 0 0',
      cursor: isReadOnly ? 'default' : 'pointer',
      minWidth: '80px',
      maxWidth: '200px',
      height: '32px',
      position: 'relative',
      opacity: isDragging ? 0.5 : 1,
      boxShadow: isDragOver ? 'inset 0 0 0 2px #1a73e8' : 'none',
      transition: 'background-color 0.2s',
      flexShrink: 0,
    };
  };

  const tabTextStyle: React.CSSProperties = {
    fontSize: '13px',
    fontWeight: 500,
    color: '#202124',
    whiteSpace: 'nowrap',
    overflow: 'hidden',
    textOverflow: 'ellipsis',
  };

  const inputStyle: React.CSSProperties = {
    fontSize: '13px',
    fontWeight: 500,
    color: '#202124',
    border: '1px solid #1a73e8',
    borderRadius: '2px',
    padding: '2px 4px',
    outline: 'none',
    minWidth: '80px',
    maxWidth: '180px',
  };

  const addButtonStyle: React.CSSProperties = {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    width: '32px',
    height: '32px',
    marginLeft: '4px',
    marginBottom: '1px',
    backgroundColor: 'transparent',
    border: 'none',
    borderRadius: '4px',
    cursor: isReadOnly ? 'not-allowed' : 'pointer',
    fontSize: '20px',
    color: isReadOnly ? '#9aa0a6' : '#5f6368',
    opacity: isReadOnly ? 0.5 : 1,
  };

  const contextMenuStyle: React.CSSProperties = {
    position: 'fixed',
    top: contextMenu.y,
    left: contextMenu.x,
    backgroundColor: '#ffffff',
    border: '1px solid #dadce0',
    borderRadius: '4px',
    boxShadow: '0 2px 8px rgba(0,0,0,0.15)',
    zIndex: 1000,
    minWidth: '120px',
  };

  const contextMenuItemStyle: React.CSSProperties = {
    padding: '8px 16px',
    fontSize: '13px',
    color: '#202124',
    cursor: 'pointer',
    display: 'flex',
    alignItems: 'center',
    gap: '8px',
  };

  const disabledMenuItemStyle: React.CSSProperties = {
    ...contextMenuItemStyle,
    color: '#9aa0a6',
    cursor: 'not-allowed',
  };

  const overlayStyle: React.CSSProperties = {
    position: 'fixed',
    top: 0,
    left: 0,
    right: 0,
    bottom: 0,
    zIndex: 999,
  };

  return (
    <div style={tabsContainerStyle} onClick={hideContextMenu}>
      {orderedSheets.map((sheet) => (
        <div
          key={sheet.id}
          draggable={!isReadOnly}
          onDragStart={(e) => handleDragStart(e, sheet.id)}
          onDragOver={(e) => handleDragOver(e, sheet.id)}
          onDragLeave={handleDragLeave}
          onDrop={(e) => handleDrop(e, sheet.id)}
          onDragEnd={handleDragEnd}
          style={tabStyle(sheet.id)}
          onClick={() => handleSheetClick(sheet.id)}
          onDoubleClick={(e) => handleDoubleClick(sheet.id, sheet.name, e)}
          onContextMenu={(e) => handleContextMenu(e, sheet.id)}
          title={sheet.name}
        >
          {renamingSheetId === sheet.id ? (
            <input
              ref={inputRef}
              type="text"
              value={renameValue}
              onChange={(e) => setRenameValue(e.target.value)}
              onKeyDown={handleRenameKeyDown}
              onBlur={handleRenameBlur}
              onClick={(e) => e.stopPropagation()}
              style={inputStyle}
            />
          ) : (
            <span style={tabTextStyle}>{sheet.name}</span>
          )}
        </div>
      ))}
      <button
        style={addButtonStyle}
        onClick={handleAddSheet}
        disabled={isReadOnly}
        title={isReadOnly ? '只读模式下无法新建' : '新建工作表'}
      >
        +
      </button>

      {contextMenu.visible && (
        <>
          <div style={overlayStyle} onClick={hideContextMenu} />
          <div style={contextMenuStyle} onClick={(e) => e.stopPropagation()}>
            <div
              style={contextMenuItemStyle}
              onClick={() => {
                const sheet = sheets.find((s) => s.id === contextMenu.sheetId);
                if (sheet) {
                  handleDoubleClick(contextMenu.sheetId, sheet.name, { stopPropagation: () => {} } as React.MouseEvent);
                }
              }}
            >
              <span>✏️</span> 重命名
            </div>
            <div
              style={sheets.length <= 1 ? disabledMenuItemStyle : contextMenuItemStyle}
              onClick={() => sheets.length > 1 && handleDeleteSheet(contextMenu.sheetId)}
            >
              <span>🗑️</span> 删除
            </div>
          </div>
        </>
      )}
    </div>
  );
};

export default SheetTabs;
