import React, { useState, useEffect } from 'react';
import axios from 'axios';
import { useSpreadsheet } from './context/SpreadsheetContext';
import Toolbar from './components/Toolbar';
import SpreadsheetGrid from './components/SpreadsheetGrid';
import SheetTabs from './components/SheetTabs';
import ChartLayer from './components/ChartLayer';

interface SpreadsheetListItem {
  id: string;
  name: string;
  created_at: string;
  updated_at: string;
}

const SpreadsheetList: React.FC<{ onSelect: (id: string) => void; onCreate: () => void }> = ({ onSelect, onCreate }) => {
  const [list, setList] = useState<SpreadsheetListItem[]>([]);
  const [loading, setLoading] = useState(true);

  useEffect(() => {
    const fetchList = async () => {
      try {
        const response = await axios.get('/api/spreadsheets');
        setList(response.data);
      } catch (error) {
        console.error('Failed to fetch spreadsheet list:', error);
      } finally {
        setLoading(false);
      }
    };
    fetchList();
  }, []);

  const formatDate = (dateStr: string) => {
    return new Date(dateStr).toLocaleString('zh-CN');
  };

  if (loading) {
    return (
      <div style={{ display: 'flex', justifyContent: 'center', alignItems: 'center', height: '100vh', fontSize: '18px' }}>
        加载中...
      </div>
    );
  }

  return (
    <div style={{ padding: '40px', maxWidth: '900px', margin: '0 auto' }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '30px' }}>
        <h1 style={{ margin: 0, color: '#1a73e8', fontSize: '32px' }}>在线电子表格</h1>
        <button
          onClick={onCreate}
          style={{
            padding: '12px 24px',
            backgroundColor: '#1a73e8',
            color: 'white',
            border: 'none',
            borderRadius: '6px',
            fontSize: '16px',
            cursor: 'pointer',
            fontWeight: 500,
          }}
        >
          + 新建表格
        </button>
      </div>

      <div style={{ display: 'grid', gap: '16px' }}>
        {list.length === 0 ? (
          <div style={{ textAlign: 'center', padding: '60px', color: '#666', backgroundColor: '#f8f9fa', borderRadius: '8px' }}>
            <p style={{ fontSize: '18px', marginBottom: '20px' }}>暂无表格</p>
            <button
              onClick={onCreate}
              style={{
                padding: '10px 20px',
                backgroundColor: '#1a73e8',
                color: 'white',
                border: 'none',
                borderRadius: '4px',
                cursor: 'pointer',
              }}
            >
              创建第一个表格
            </button>
          </div>
        ) : (
          list.map((item) => (
            <div
              key={item.id}
              onClick={() => onSelect(item.id)}
              style={{
                padding: '20px 24px',
                backgroundColor: 'white',
                border: '1px solid #e0e0e0',
                borderRadius: '8px',
                cursor: 'pointer',
                transition: 'all 0.2s',
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center',
              }}
              onMouseEnter={(e) => {
                e.currentTarget.style.boxShadow = '0 2px 8px rgba(0,0,0,0.1)';
                e.currentTarget.style.borderColor = '#1a73e8';
              }}
              onMouseLeave={(e) => {
                e.currentTarget.style.boxShadow = 'none';
                e.currentTarget.style.borderColor = '#e0e0e0';
              }}
            >
              <div>
                <div style={{ fontSize: '18px', fontWeight: 500, color: '#202124', marginBottom: '6px' }}>
                  {item.name}
                </div>
                <div style={{ fontSize: '13px', color: '#5f6368' }}>
                  更新于: {formatDate(item.updated_at)}
                </div>
              </div>
              <div style={{ color: '#5f6368', fontSize: '24px' }}>→</div>
            </div>
          ))
        )}
      </div>
    </div>
  );
};

const SpreadsheetApp: React.FC = () => {
  const { loading, isReadOnly, sharePermission, activeSheetId, sheets } = useSpreadsheet();
  const activeSheet = sheets.find((s) => s.id === activeSheetId);

  if (loading) {
    return (
      <div style={{ display: 'flex', justifyContent: 'center', alignItems: 'center', height: '100vh', fontSize: '18px' }}>
        加载中...
      </div>
    );
  }

  return (
    <div style={{ display: 'flex', flexDirection: 'column', height: '100vh', overflow: 'hidden' }}>
      <Toolbar />
      <div style={{ flex: 1, position: 'relative', overflow: 'hidden', backgroundColor: '#f1f3f4' }}>
        <SpreadsheetGrid />
        {activeSheet && <ChartLayer />}
      </div>
      <SheetTabs />
      {isReadOnly && (
        <div
          style={{
            position: 'fixed',
            top: '10px',
            right: '10px',
            padding: '8px 16px',
            backgroundColor: '#ff9800',
            color: 'white',
            borderRadius: '4px',
            fontSize: '14px',
            zIndex: 1000,
          }}
        >
          {sharePermission === 'read' ? '只读模式' : '查看模式'}
        </div>
      )}
    </div>
  );
};

const App: React.FC = () => {
  const [view, setView] = useState<'list' | 'spreadsheet' | 'shared'>('list');
  const { loadSpreadsheet, loadSharedSpreadsheet, createNewSpreadsheet } = useSpreadsheet();

  useEffect(() => {
    const path = window.location.pathname;
    const shareMatch = path.match(/^\/share\/([^/]+)/);
    const spreadsheetMatch = path.match(/^\/spreadsheet\/([^/]+)/);

    if (shareMatch) {
      loadSharedSpreadsheet(shareMatch[1]);
      setView('shared');
    } else if (spreadsheetMatch) {
      loadSpreadsheet(spreadsheetMatch[1]);
      setView('spreadsheet');
    }
  }, [loadSpreadsheet, loadSharedSpreadsheet]);

  const handleSelect = async (id: string) => {
    await loadSpreadsheet(id);
    window.history.pushState({}, '', `/spreadsheet/${id}`);
    setView('spreadsheet');
  };

  const handleCreate = async () => {
    const id = await createNewSpreadsheet('未命名表格');
    window.history.pushState({}, '', `/spreadsheet/${id}`);
    setView('spreadsheet');
  };

  const handleBack = () => {
    window.history.pushState({}, '', '/');
    setView('list');
  };

  if (view === 'list') {
    return <SpreadsheetList onSelect={handleSelect} onCreate={handleCreate} />;
  }

  return (
    <div style={{ height: '100vh', display: 'flex', flexDirection: 'column' }}>
      {view === 'spreadsheet' && (
        <button
          onClick={handleBack}
          style={{
            position: 'fixed',
            top: '10px',
            left: '10px',
            zIndex: 1000,
            padding: '8px 16px',
            backgroundColor: 'white',
            border: '1px solid #dadce0',
            borderRadius: '4px',
            cursor: 'pointer',
            fontSize: '14px',
          }}
        >
          ← 返回列表
        </button>
      )}
      <SpreadsheetApp />
    </div>
  );
};

export default App;
