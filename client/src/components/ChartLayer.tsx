import React, { useState, useRef, useEffect, useCallback } from 'react';
import {
  Chart as ChartJS,
  CategoryScale,
  LinearScale,
  BarElement,
  LineElement,
  PointElement,
  ArcElement,
  Title,
  Tooltip,
  Legend,
} from 'chart.js';
import type { ChartData, ChartDataset } from 'chart.js';
import { Bar, Line, Pie } from 'react-chartjs-2';
import { useSpreadsheet } from '../context/SpreadsheetContext';
import { parseRange, positionToCellRef } from '../utils/cellUtils';
import type { Chart as ChartType } from '../types';

ChartJS.register(
  CategoryScale,
  LinearScale,
  BarElement,
  LineElement,
  PointElement,
  ArcElement,
  Title,
  Tooltip,
  Legend
);

interface ChartWrapperProps {
  chart: ChartType;
}

const ChartWrapper: React.FC<ChartWrapperProps> = ({ chart }) => {
  const { sheets, activeSheetId, getCellDisplayValue, dispatch, isReadOnly } = useSpreadsheet();
  const [isDragging, setIsDragging] = useState(false);
  const [isResizing, setIsResizing] = useState(false);
  const [isEditingTitle, setIsEditingTitle] = useState(false);
  const [editTitle, setEditTitle] = useState(chart.title);
  const dragStartRef = useRef({ x: 0, y: 0, posX: 0, posY: 0 });
  const resizeStartRef = useRef({ x: 0, y: 0, width: 0, height: 0 });
  const titleInputRef = useRef<HTMLInputElement>(null);

  const sheet = sheets.find((s) => s.id === (chart.sheetId || activeSheetId));

  const extractChartData = useCallback((): ChartData<'bar' | 'line' | 'pie', number[], string> => {
    if (!sheet) return { labels: [], datasets: [] };

    try {
      const range = parseRange(chart.range);
      const dataSheet = range.sheetId ? sheets.find((s) => s.id === range.sheetId) : sheet;
      if (!dataSheet) return { labels: [], datasets: [] };

      const labels: string[] = [];
      const datasets: ChartDataset<'bar' | 'line' | 'pie', number[]>[] = [];

      if (chart.type === 'pie') {
        const pieLabels: string[] = [];
        const pieValues: number[] = [];

        for (let row = range.startRow; row <= range.endRow; row++) {
          const labelRef = positionToCellRef(row, range.startCol);
          const valueRef = positionToCellRef(row, range.startCol + 1);
          const label = getCellDisplayValue(dataSheet.id, labelRef);
          const value = parseFloat(getCellDisplayValue(dataSheet.id, valueRef));

          if (label && !isNaN(value)) {
            pieLabels.push(label);
            pieValues.push(value);
          }
        }

        return {
          labels: pieLabels,
          datasets: [
            {
              data: pieValues,
              backgroundColor: [
                'rgba(54, 162, 235, 0.8)',
                'rgba(255, 99, 132, 0.8)',
                'rgba(255, 206, 86, 0.8)',
                'rgba(75, 192, 192, 0.8)',
                'rgba(153, 102, 255, 0.8)',
                'rgba(255, 159, 64, 0.8)',
                'rgba(199, 199, 199, 0.8)',
                'rgba(83, 102, 255, 0.8)',
              ],
              borderColor: [
                'rgba(54, 162, 235, 1)',
                'rgba(255, 99, 132, 1)',
                'rgba(255, 206, 86, 1)',
                'rgba(75, 192, 192, 1)',
                'rgba(153, 102, 255, 1)',
                'rgba(255, 159, 64, 1)',
                'rgba(199, 199, 199, 1)',
                'rgba(83, 102, 255, 1)',
              ],
              borderWidth: 1,
            },
          ],
        };
      } else {
        for (let col = range.startCol + 1; col <= range.endCol; col++) {
          const labelRef = positionToCellRef(range.startRow, col);
          labels.push(getCellDisplayValue(dataSheet.id, labelRef));
        }

        for (let row = range.startRow + 1; row <= range.endRow; row++) {
          const seriesNameRef = positionToCellRef(row, range.startCol);
          const seriesName = getCellDisplayValue(dataSheet.id, seriesNameRef);
          const data: number[] = [];

          for (let col = range.startCol + 1; col <= range.endCol; col++) {
            const cellRef = positionToCellRef(row, col);
            const value = parseFloat(getCellDisplayValue(dataSheet.id, cellRef));
            data.push(isNaN(value) ? 0 : value);
          }

          const colors = [
            { bg: 'rgba(54, 162, 235, 0.6)', border: 'rgba(54, 162, 235, 1)' },
            { bg: 'rgba(255, 99, 132, 0.6)', border: 'rgba(255, 99, 132, 1)' },
            { bg: 'rgba(255, 206, 86, 0.6)', border: 'rgba(255, 206, 86, 1)' },
            { bg: 'rgba(75, 192, 192, 0.6)', border: 'rgba(75, 192, 192, 1)' },
            { bg: 'rgba(153, 102, 255, 0.6)', border: 'rgba(153, 102, 255, 1)' },
            { bg: 'rgba(255, 159, 64, 0.6)', border: 'rgba(255, 159, 64, 1)' },
          ];
          const colorIndex = (row - range.startRow - 1) % colors.length;

          datasets.push({
            label: seriesName,
            data,
            backgroundColor: colors[colorIndex].bg,
            borderColor: colors[colorIndex].border,
            borderWidth: 2,
            fill: chart.type === 'line' ? false : undefined,
            tension: chart.type === 'line' ? 0.3 : undefined,
            pointRadius: chart.type === 'line' ? 4 : undefined,
            pointHoverRadius: chart.type === 'line' ? 6 : undefined,
          });
        }

        return { labels, datasets };
      }
    } catch {
      return { labels: [], datasets: [] };
    }
  }, [chart.range, chart.type, sheet, sheets, getCellDisplayValue]);

  const chartData = extractChartData();

  const options = {
    responsive: true,
    maintainAspectRatio: false,
    plugins: {
      legend: {
        display: true,
        position: 'top' as const,
      },
    },
    scales:
      chart.type === 'pie'
        ? undefined
        : {
            y: {
              beginAtZero: true,
            },
          },
  };

  const handleMouseDown = (e: React.MouseEvent) => {
    if (isReadOnly || isEditingTitle) return;
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(true);
    dragStartRef.current = {
      x: e.clientX,
      y: e.clientY,
      posX: chart.position.x,
      posY: chart.position.y,
    };
  };

  const handleResizeMouseDown = (e: React.MouseEvent) => {
    if (isReadOnly) return;
    e.preventDefault();
    e.stopPropagation();
    setIsResizing(true);
    resizeStartRef.current = {
      x: e.clientX,
      y: e.clientY,
      width: chart.size.width,
      height: chart.size.height,
    };
  };

  useEffect(() => {
    const handleMouseMove = (e: MouseEvent) => {
      if (isDragging) {
        const deltaX = e.clientX - dragStartRef.current.x;
        const deltaY = e.clientY - dragStartRef.current.y;
        const newX = Math.max(0, dragStartRef.current.posX + deltaX);
        const newY = Math.max(0, dragStartRef.current.posY + deltaY);
        dispatch({
          type: 'UPDATE_CHART',
          payload: {
            ...chart,
            position: { x: newX, y: newY },
          },
        });
      }
      if (isResizing) {
        const deltaX = e.clientX - resizeStartRef.current.x;
        const deltaY = e.clientY - resizeStartRef.current.y;
        const newWidth = Math.max(200, resizeStartRef.current.width + deltaX);
        const newHeight = Math.max(150, resizeStartRef.current.height + deltaY);
        dispatch({
          type: 'UPDATE_CHART',
          payload: {
            ...chart,
            size: { width: newWidth, height: newHeight },
          },
        });
      }
    };

    const handleMouseUp = () => {
      setIsDragging(false);
      setIsResizing(false);
    };

    if (isDragging || isResizing) {
      window.addEventListener('mousemove', handleMouseMove);
      window.addEventListener('mouseup', handleMouseUp);
    }

    return () => {
      window.removeEventListener('mousemove', handleMouseMove);
      window.removeEventListener('mouseup', handleMouseUp);
    };
  }, [isDragging, isResizing, chart, dispatch]);

  useEffect(() => {
    if (isEditingTitle && titleInputRef.current) {
      titleInputRef.current.focus();
      titleInputRef.current.select();
    }
  }, [isEditingTitle]);

  const handleTitleDoubleClick = () => {
    if (isReadOnly) return;
    setEditTitle(chart.title);
    setIsEditingTitle(true);
  };

  const handleTitleBlur = () => {
    setIsEditingTitle(false);
    if (editTitle.trim() && editTitle !== chart.title) {
      dispatch({
        type: 'UPDATE_CHART',
        payload: { ...chart, title: editTitle.trim() },
      });
    }
  };

  const handleTitleKeyDown = (e: React.KeyboardEvent) => {
    if (e.key === 'Enter') {
      handleTitleBlur();
    } else if (e.key === 'Escape') {
      setEditTitle(chart.title);
      setIsEditingTitle(false);
    }
  };

  const handleDelete = () => {
    if (isReadOnly) return;
    dispatch({
      type: 'DELETE_CHART',
      payload: { sheetId: chart.sheetId || activeSheetId, chartId: chart.id },
    });
  };

  const renderChart = () => {
    switch (chart.type) {
      case 'bar':
        return <Bar data={chartData as any} options={options} />;
      case 'line':
        return <Line data={chartData as any} options={options} />;
      case 'pie':
        return <Pie data={chartData as any} options={options} />;
      default:
        return null;
    }
  };

  return (
    <div
      style={{
        position: 'absolute',
        left: chart.position.x,
        top: chart.position.y,
        width: chart.size.width,
        height: chart.size.height,
        backgroundColor: '#ffffff',
        border: '1px solid #d1d5db',
        borderRadius: '8px',
        boxShadow: isDragging || isResizing ? '0 10px 40px rgba(0, 0, 0, 0.2)' : '0 2px 8px rgba(0, 0, 0, 0.1)',
        display: 'flex',
        flexDirection: 'column',
        overflow: 'hidden',
        zIndex: isDragging || isResizing ? 1000 : 10,
        cursor: isDragging ? 'grabbing' : 'default',
      }}
    >
      <div
        style={{
          padding: '8px 12px',
          backgroundColor: '#f3f4f6',
          borderBottom: '1px solid #e5e7eb',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          cursor: isReadOnly ? 'default' : 'grab',
          userSelect: 'none',
        }}
        onMouseDown={handleMouseDown}
      >
        {isEditingTitle ? (
          <input
            ref={titleInputRef}
            type="text"
            value={editTitle}
            onChange={(e) => setEditTitle(e.target.value)}
            onBlur={handleTitleBlur}
            onKeyDown={handleTitleKeyDown}
            onClick={(e) => e.stopPropagation()}
            onMouseDown={(e) => e.stopPropagation()}
            style={{
              flex: 1,
              fontSize: '14px',
              fontWeight: 600,
              border: '2px solid #3b82f6',
              borderRadius: '4px',
              padding: '2px 6px',
              outline: 'none',
              backgroundColor: '#ffffff',
              marginRight: '8px',
            }}
          />
        ) : (
          <div
            onDoubleClick={handleTitleDoubleClick}
            style={{
              flex: 1,
              fontSize: '14px',
              fontWeight: 600,
              color: '#374151',
              overflow: 'hidden',
              textOverflow: 'ellipsis',
              whiteSpace: 'nowrap',
            }}
          >
            {chart.title}
          </div>
        )}
        {!isReadOnly && (
          <button
            onClick={handleDelete}
            onMouseDown={(e) => e.stopPropagation()}
            style={{
              background: 'none',
              border: 'none',
              color: '#9ca3af',
              cursor: 'pointer',
              padding: '2px 6px',
              borderRadius: '4px',
              fontSize: '18px',
              lineHeight: 1,
              transition: 'all 0.2s',
            }}
            onMouseEnter={(e) => {
              e.currentTarget.style.backgroundColor = '#fee2e2';
              e.currentTarget.style.color = '#ef4444';
            }}
            onMouseLeave={(e) => {
              e.currentTarget.style.backgroundColor = 'transparent';
              e.currentTarget.style.color = '#9ca3af';
            }}
          >
            ×
          </button>
        )}
      </div>
      <div style={{ flex: 1, padding: '12px', position: 'relative' }}>
        {renderChart()}
      </div>
      {!isReadOnly && (
        <div
          style={{
            position: 'absolute',
            right: 0,
            bottom: 0,
            width: '16px',
            height: '16px',
            cursor: 'se-resize',
            background:
              'linear-gradient(135deg, transparent 50%, #9ca3af 50%, #9ca3af 60%, transparent 60%, transparent 70%, #9ca3af 70%, #9ca3af 80%, transparent 80%)',
            borderBottomRightRadius: '8px',
          }}
          onMouseDown={handleResizeMouseDown}
        />
      )}
    </div>
  );
};

export const ChartLayer: React.FC = () => {
  const { sheets, activeSheetId } = useSpreadsheet();
  const activeSheet = sheets.find((s) => s.id === activeSheetId);

  if (!activeSheet || activeSheet.charts.length === 0) {
    return null;
  }

  return (
    <div style={{ position: 'absolute', inset: 0, pointerEvents: 'none' }}>
      <div style={{ position: 'relative', width: '100%', height: '100%', pointerEvents: 'auto' }}>
        {activeSheet.charts.map((chart) => (
          <ChartWrapper key={chart.id} chart={chart} />
        ))}
      </div>
    </div>
  );
};

export default ChartLayer;
