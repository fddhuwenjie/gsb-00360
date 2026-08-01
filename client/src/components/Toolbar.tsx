import React, { useState } from 'react';
import { useSpreadsheet } from '../context/SpreadsheetContext';
import type { Format } from '../types';

const toolbarStyle: React.CSSProperties = {
  display: 'flex',
  alignItems: 'center',
  gap: '8px',
  padding: '8px 12px',
  backgroundColor: '#f8f9fa',
  borderBottom: '1px solid #dee2e6',
  flexWrap: 'wrap',
};

const buttonStyle: React.CSSProperties = {
  padding: '6px 12px',
  border: '1px solid #dee2e6',
  borderRadius: '4px',
  backgroundColor: '#ffffff',
  cursor: 'pointer',
  fontSize: '14px',
  minWidth: '36px',
  display: 'flex',
  alignItems: 'center',
  justifyContent: 'center',
};

const disabledButtonStyle: React.CSSProperties = {
  ...buttonStyle,
  opacity: 0.5,
  cursor: 'not-allowed',
};

const activeButtonStyle: React.CSSProperties = {
  ...buttonStyle,
  backgroundColor: '#e7f1ff',
  borderColor: '#4d90fe',
};

const separatorStyle: React.CSSProperties = {
  width: '1px',
  height: '24px',
  backgroundColor: '#dee2e6',
  margin: '0 4px',
};

const inputStyle: React.CSSProperties = {
  padding: '4px 8px',
  border: '1px solid #dee2e6',
  borderRadius: '4px',
  fontSize: '14px',
};

const selectStyle: React.CSSProperties = {
  ...inputStyle,
  cursor: 'pointer',
};

const colorPickerContainerStyle: React.CSSProperties = {
  position: 'relative',
  display: 'inline-block',
};

const colorPickerStyle: React.CSSProperties = {
  width: '36px',
  height: '32px',
  padding: '2px',
  border: '1px solid #dee2e6',
  borderRadius: '4px',
  cursor: 'pointer',
  backgroundColor: '#ffffff',
};

const colorIndicatorStyle: React.CSSProperties = {
  position: 'absolute',
  bottom: '2px',
  left: '50%',
  transform: 'translateX(-50%)',
  width: '20px',
  height: '3px',
  borderRadius: '1px',
  pointerEvents: 'none',
};

const modalOverlayStyle: React.CSSProperties = {
  position: 'fixed',
  top: 0,
  left: 0,
  right: 0,
  bottom: 0,
  backgroundColor: 'rgba(0, 0, 0, 0.5)',
  display: 'flex',
  alignItems: 'center',
  justifyContent: 'center',
  zIndex: 1000,
};

const modalStyle: React.CSSProperties = {
  backgroundColor: '#ffffff',
  padding: '24px',
  borderRadius: '8px',
  minWidth: '320px',
  boxShadow: '0 4px 12px rgba(0, 0, 0, 0.15)',
};

const nameInputStyle: React.CSSProperties = {
  padding: '6px 10px',
  border: '1px solid #dee2e6',
  borderRadius: '4px',
  fontSize: '16px',
  fontWeight: 600,
  minWidth: '200px',
};

const saveStatusStyle: React.CSSProperties = {
  fontSize: '12px',
  color: '#6c757d',
  marginLeft: '8px',
};

export const Toolbar: React.FC = () => {
  const {
    dispatch,
    isReadOnly,
    selection,
    activeSheetId,
    sheets,
    spreadsheetName,
    lastSaved,
    historyIndex,
    history,
    getSelectedCellRefs,
    generateShareLink,
  } = useSpreadsheet();

  const [showFontColorPicker, setShowFontColorPicker] = useState(false);
  const [showBgColorPicker, setShowBgColorPicker] = useState(false);
  const [showChartModal, setShowChartModal] = useState(false);
  const [showShareModal, setShowShareModal] = useState(false);
  const [shareLink, setShareLink] = useState('');
  const [shareError, setShareError] = useState('');
  const [editingName, setEditingName] = useState(spreadsheetName);
  const [isEditingName, setIsEditingName] = useState(false);

  const activeSheet = sheets.find((s) => s.id === activeSheetId);
  const canUndo = historyIndex > 0;
  const canRedo = historyIndex < history.length - 1;
  const hasSelection = selection !== null;

  const getButtonStyle = (disabled: boolean, active?: boolean) => {
    if (disabled) return disabledButtonStyle;
    if (active) return activeButtonStyle;
    return buttonStyle;
  };

  const handleUndo = () => {
    if (!isReadOnly && canUndo) {
      dispatch({ type: 'UNDO' });
    }
  };

  const handleRedo = () => {
    if (!isReadOnly && canRedo) {
      dispatch({ type: 'REDO' });
    }
  };

  const handleFormat = (format: Partial<Format>) => {
    if (isReadOnly || !hasSelection) return;
    const cellRefs = getSelectedCellRefs();
    dispatch({
      type: 'SET_FORMAT',
      payload: { sheetId: activeSheetId, cellRefs, format },
    });
  };

  const handleBold = () => handleFormat({ bold: true });
  const handleItalic = () => handleFormat({ italic: true });
  const handleUnderline = () => handleFormat({ underline: true });

  const handleAlignLeft = () => handleFormat({ textAlign: 'left' });
  const handleAlignCenter = () => handleFormat({ textAlign: 'center' });
  const handleAlignRight = () => handleFormat({ textAlign: 'right' });

  const handleFontColorChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    handleFormat({ color: e.target.value });
    setShowFontColorPicker(false);
  };

  const handleBgColorChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    handleFormat({ bgColor: e.target.value });
    setShowBgColorPicker(false);
  };

  const handleNumberFormatChange = (e: React.ChangeEvent<HTMLSelectElement>) => {
    const value = e.target.value as Format['numberFormat'];
    if (value) {
      handleFormat({ numberFormat: value });
    }
  };

  const handleMergeCells = () => {
    if (isReadOnly || !hasSelection) return;
    const { start, end } = selection!;
    dispatch({
      type: 'MERGE_CELLS',
      payload: {
        sheetId: activeSheetId,
        range: {
          startRow: Math.min(start.row, end.row),
          startCol: Math.min(start.col, end.col),
          endRow: Math.max(start.row, end.row),
          endCol: Math.max(start.col, end.col),
        },
      },
    });
  };

  const handleUnmergeCells = () => {
    if (isReadOnly || !hasSelection) return;
    const { start } = selection!;
    const cellRef = String.fromCharCode(65 + start.col) + (start.row + 1);
    dispatch({
      type: 'UNMERGE_CELLS',
      payload: { sheetId: activeSheetId, cellRef },
    });
  };

  const handleInsertRow = () => {
    if (isReadOnly || !hasSelection) return;
    dispatch({
      type: 'INSERT_ROW',
      payload: { sheetId: activeSheetId, atIndex: selection!.start.row },
    });
  };

  const handleDeleteRow = () => {
    if (isReadOnly || !hasSelection) return;
    dispatch({
      type: 'DELETE_ROW',
      payload: { sheetId: activeSheetId, rowIndex: selection!.start.row },
    });
  };

  const handleInsertColumn = () => {
    if (isReadOnly || !hasSelection) return;
    dispatch({
      type: 'INSERT_COLUMN',
      payload: { sheetId: activeSheetId, atIndex: selection!.start.col },
    });
  };

  const handleDeleteColumn = () => {
    if (isReadOnly || !hasSelection) return;
    dispatch({
      type: 'DELETE_COLUMN',
      payload: { sheetId: activeSheetId, colIndex: selection!.start.col },
    });
  };

  const handleFreezeFirstRow = () => {
    if (isReadOnly || !activeSheet) return;
    const newCount = activeSheet.frozenRows === 1 ? 0 : 1;
    dispatch({
      type: 'SET_FROZEN_ROWS',
      payload: { sheetId: activeSheetId, count: newCount },
    });
  };

  const handleFreezeFirstColumn = () => {
    if (isReadOnly || !activeSheet) return;
    const newCount = activeSheet.frozenCols === 1 ? 0 : 1;
    dispatch({
      type: 'SET_FROZEN_COLS',
      payload: { sheetId: activeSheetId, count: newCount },
    });
  };

  const handleCreateChart = (type: 'bar' | 'line' | 'pie') => {
    if (isReadOnly || !hasSelection) return;
    const { start, end } = selection!;
    const minRow = Math.min(start.row, end.row);
    const maxRow = Math.max(start.row, end.row);
    const minCol = Math.min(start.col, end.col);
    const maxCol = Math.max(start.col, end.col);
    const startRef = String.fromCharCode(65 + minCol) + (minRow + 1);
    const endRef = String.fromCharCode(65 + maxCol) + (maxRow + 1);
    const range = `${startRef}:${endRef}`;

    const chart = {
      id: `chart-${Date.now()}`,
      type,
      sheetId: activeSheetId,
      range,
      title: `${type === 'bar' ? '柱状图' : type === 'line' ? '折线图' : '饼图'}`,
      position: { x: 100, y: 100 },
      size: { width: 400, height: 300 },
    };

    dispatch({ type: 'ADD_CHART', payload: chart });
    setShowChartModal(false);
  };

  const handleGenerateShareLink = async (permission: 'read' | 'edit') => {
    try {
      setShareError('');
      const result = await generateShareLink(permission);
      setShareLink(result.url);
    } catch (error) {
      setShareError('生成分享链接失败，请重试');
    }
  };

  const handleNameChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    setEditingName(e.target.value);
  };

  const handleNameBlur = () => {
    setIsEditingName(false);
    if (editingName.trim() && editingName !== spreadsheetName) {
      dispatch({ type: 'SET_SPREADSHEET_NAME', payload: editingName.trim() });
    } else {
      setEditingName(spreadsheetName);
    }
  };

  const handleNameKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Enter') {
      handleNameBlur();
    } else if (e.key === 'Escape') {
      setEditingName(spreadsheetName);
      setIsEditingName(false);
    }
  };

  const formatSaveTime = () => {
    if (!lastSaved) return '未保存';
    const now = new Date();
    const diff = now.getTime() - lastSaved.getTime();
    if (diff < 60000) return '刚刚保存';
    if (diff < 3600000) return `${Math.floor(diff / 60000)} 分钟前保存`;
    if (diff < 86400000) return `${Math.floor(diff / 3600000)} 小时前保存`;
    return lastSaved.toLocaleString();
  };

  const copyToClipboard = () => {
    navigator.clipboard.writeText(shareLink);
  };

  return (
    <div style={toolbarStyle}>
      {!isEditingName ? (
        <input
          type="text"
          value={editingName}
          readOnly
          style={nameInputStyle}
          onClick={() => !isReadOnly && setIsEditingName(true)}
        />
      ) : (
        <input
          type="text"
          value={editingName}
          onChange={handleNameChange}
          onBlur={handleNameBlur}
          onKeyDown={handleNameKeyDown}
          style={nameInputStyle}
          autoFocus
        />
      )}

      <span style={saveStatusStyle}>{formatSaveTime()}</span>

      <div style={separatorStyle} />

      <button
        onClick={handleUndo}
        disabled={isReadOnly || !canUndo}
        style={getButtonStyle(isReadOnly || !canUndo)}
        title="撤销"
      >
        ↶
      </button>
      <button
        onClick={handleRedo}
        disabled={isReadOnly || !canRedo}
        style={getButtonStyle(isReadOnly || !canRedo)}
        title="重做"
      >
        ↷
      </button>

      <div style={separatorStyle} />

      <button
        onClick={handleBold}
        disabled={isReadOnly || !hasSelection}
        style={getButtonStyle(isReadOnly || !hasSelection)}
        title="加粗"
      >
        <strong>B</strong>
      </button>
      <button
        onClick={handleItalic}
        disabled={isReadOnly || !hasSelection}
        style={getButtonStyle(isReadOnly || !hasSelection)}
        title="斜体"
      >
        <em>I</em>
      </button>
      <button
        onClick={handleUnderline}
        disabled={isReadOnly || !hasSelection}
        style={getButtonStyle(isReadOnly || !hasSelection)}
        title="下划线"
      >
        <u>U</u>
      </button>

      <div style={separatorStyle} />

      <button
        onClick={handleAlignLeft}
        disabled={isReadOnly || !hasSelection}
        style={getButtonStyle(isReadOnly || !hasSelection)}
        title="左对齐"
      >
        ☰
      </button>
      <button
        onClick={handleAlignCenter}
        disabled={isReadOnly || !hasSelection}
        style={getButtonStyle(isReadOnly || !hasSelection)}
        title="居中对齐"
      >
        ≡
      </button>
      <button
        onClick={handleAlignRight}
        disabled={isReadOnly || !hasSelection}
        style={getButtonStyle(isReadOnly || !hasSelection)}
        title="右对齐"
      >
        ☰
      </button>

      <div style={separatorStyle} />

      <div style={colorPickerContainerStyle}>
        <button
          onClick={() => !isReadOnly && hasSelection && setShowFontColorPicker(!showFontColorPicker)}
          disabled={isReadOnly || !hasSelection}
          style={getButtonStyle(isReadOnly || !hasSelection)}
          title="字体颜色"
        >
          A
          <div style={{ ...colorIndicatorStyle, backgroundColor: '#000000' }} />
        </button>
        {showFontColorPicker && (
          <div style={{ position: 'absolute', top: '100%', left: 0, zIndex: 100 }}>
            <input
              type="color"
              onChange={handleFontColorChange}
              style={colorPickerStyle}
              defaultValue="#000000"
            />
          </div>
        )}
      </div>

      <div style={colorPickerContainerStyle}>
        <button
          onClick={() => !isReadOnly && hasSelection && setShowBgColorPicker(!showBgColorPicker)}
          disabled={isReadOnly || !hasSelection}
          style={getButtonStyle(isReadOnly || !hasSelection)}
          title="背景颜色"
        >
          ▦
          <div style={{ ...colorIndicatorStyle, backgroundColor: '#ffffff' }} />
        </button>
        {showBgColorPicker && (
          <div style={{ position: 'absolute', top: '100%', left: 0, zIndex: 100 }}>
            <input
              type="color"
              onChange={handleBgColorChange}
              style={colorPickerStyle}
              defaultValue="#ffffff"
            />
          </div>
        )}
      </div>

      <div style={separatorStyle} />

      <select
        onChange={handleNumberFormatChange}
        disabled={isReadOnly || !hasSelection}
        style={selectStyle}
        defaultValue=""
      >
        <option value="" disabled>
          数字格式
        </option>
        <option value="general">常规</option>
        <option value="#,##0">千分位</option>
        <option value="#,##0.00">千分位两位小数</option>
        <option value="0%">百分比</option>
        <option value="0.00%">百分比两位小数</option>
        <option value="¥#,##0">货币（¥）</option>
        <option value="¥#,##0.00">货币两位小数</option>
        <option value="yyyy-mm-dd">日期格式</option>
      </select>

      <div style={separatorStyle} />

      <button
        onClick={handleMergeCells}
        disabled={isReadOnly || !hasSelection}
        style={getButtonStyle(isReadOnly || !hasSelection)}
        title="合并单元格"
      >
        ⊞
      </button>
      <button
        onClick={handleUnmergeCells}
        disabled={isReadOnly || !hasSelection}
        style={getButtonStyle(isReadOnly || !hasSelection)}
        title="取消合并"
      >
        ⊟
      </button>

      <div style={separatorStyle} />

      <button
        onClick={handleInsertRow}
        disabled={isReadOnly || !hasSelection}
        style={getButtonStyle(isReadOnly || !hasSelection)}
        title="插入行"
      >
        ⬆+
      </button>
      <button
        onClick={handleDeleteRow}
        disabled={isReadOnly || !hasSelection}
        style={getButtonStyle(isReadOnly || !hasSelection)}
        title="删除行"
      >
        ⬆-
      </button>
      <button
        onClick={handleInsertColumn}
        disabled={isReadOnly || !hasSelection}
        style={getButtonStyle(isReadOnly || !hasSelection)}
        title="插入列"
      >
        ➡+
      </button>
      <button
        onClick={handleDeleteColumn}
        disabled={isReadOnly || !hasSelection}
        style={getButtonStyle(isReadOnly || !hasSelection)}
        title="删除列"
      >
        ➡-
      </button>

      <div style={separatorStyle} />

      <button
        onClick={handleFreezeFirstRow}
        disabled={isReadOnly}
        style={getButtonStyle(isReadOnly, activeSheet?.frozenRows === 1)}
        title="冻结首行"
      >
        📌行
      </button>
      <button
        onClick={handleFreezeFirstColumn}
        disabled={isReadOnly}
        style={getButtonStyle(isReadOnly, activeSheet?.frozenCols === 1)}
        title="冻结首列"
      >
        📌列
      </button>

      <div style={separatorStyle} />

      <button
        onClick={() => !isReadOnly && hasSelection && setShowChartModal(true)}
        disabled={isReadOnly || !hasSelection}
        style={getButtonStyle(isReadOnly || !hasSelection)}
        title="创建图表"
      >
        📊
      </button>

      <button
        onClick={() => setShowShareModal(true)}
        style={buttonStyle}
        title="分享"
      >
        🔗
      </button>

      {showChartModal && (
        <div style={modalOverlayStyle} onClick={() => setShowChartModal(false)}>
          <div style={modalStyle} onClick={(e) => e.stopPropagation()}>
            <h3 style={{ margin: '0 0 16px 0' }}>选择图表类型</h3>
            <div style={{ display: 'flex', gap: '12px', justifyContent: 'center' }}>
              <button
                onClick={() => handleCreateChart('bar')}
                style={{ ...buttonStyle, padding: '16px 24px', fontSize: '24px' }}
              >
                📊
                <div style={{ fontSize: '14px', marginTop: '4px' }}>柱状图</div>
              </button>
              <button
                onClick={() => handleCreateChart('line')}
                style={{ ...buttonStyle, padding: '16px 24px', fontSize: '24px' }}
              >
                📈
                <div style={{ fontSize: '14px', marginTop: '4px' }}>折线图</div>
              </button>
              <button
                onClick={() => handleCreateChart('pie')}
                style={{ ...buttonStyle, padding: '16px 24px', fontSize: '24px' }}
              >
                🥧
                <div style={{ fontSize: '14px', marginTop: '4px' }}>饼图</div>
              </button>
            </div>
            <div style={{ marginTop: '16px', textAlign: 'center' }}>
              <button
                onClick={() => setShowChartModal(false)}
                style={{ ...buttonStyle, marginTop: '8px' }}
              >
                取消
              </button>
            </div>
          </div>
        </div>
      )}

      {showShareModal && (
        <div style={modalOverlayStyle} onClick={() => setShowShareModal(false)}>
          <div style={modalStyle} onClick={(e) => e.stopPropagation()}>
            <h3 style={{ margin: '0 0 16px 0' }}>分享表格</h3>
            {!shareLink ? (
              <>
                <div style={{ marginBottom: '12px' }}>选择分享权限：</div>
                <div style={{ display: 'flex', gap: '12px', marginBottom: '16px' }}>
                  <button
                    onClick={() => handleGenerateShareLink('read')}
                    style={buttonStyle}
                    disabled={isReadOnly}
                  >
                    🔒 只读链接
                  </button>
                  <button
                    onClick={() => handleGenerateShareLink('edit')}
                    style={buttonStyle}
                    disabled={isReadOnly}
                  >
                    ✏️ 可编辑链接
                  </button>
                </div>
                {shareError && (
                  <div style={{ color: '#dc3545', marginBottom: '12px' }}>{shareError}</div>
                )}
              </>
            ) : (
              <>
                <div style={{ marginBottom: '12px' }}>分享链接已生成：</div>
                <input
                  type="text"
                  value={shareLink}
                  readOnly
                  style={{ ...inputStyle, width: '100%', marginBottom: '12px' }}
                />
                <button onClick={copyToClipboard} style={buttonStyle}>
                  📋 复制链接
                </button>
              </>
            )}
            <div style={{ marginTop: '16px', textAlign: 'right' }}>
              <button
                onClick={() => {
                  setShowShareModal(false);
                  setShareLink('');
                  setShareError('');
                }}
                style={buttonStyle}
              >
                关闭
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

export default Toolbar;
