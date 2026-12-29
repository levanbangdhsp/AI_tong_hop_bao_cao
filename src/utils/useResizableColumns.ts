import type React from 'react';
import { useCallback, useEffect, useRef, useState } from 'react';

export interface ColumnWidthPresetInput {
  key: string;
  label: string;
  isNumeric?: boolean;
}

export function useResizableColumns(tableKey: string) {
  const [widthsByTable, setWidthsByTable] = useState<Record<string, Record<string, number>>>({});
  const tableRef = useRef<HTMLTableElement | null>(null);
  const cleanupDragRef = useRef<(() => void) | null>(null);

  const colWidths = widthsByTable[tableKey] || {};
  const hasCustomWidths = Object.keys(colWidths).length > 0;

  useEffect(() => {
    return () => {
      if (cleanupDragRef.current) {
        cleanupDragRef.current();
        cleanupDragRef.current = null;
      }
    };
  }, []);

  const startResize = useCallback(
    (colKey: string, e: React.PointerEvent<HTMLElement>) => {
      e.preventDefault();
      e.stopPropagation();

      if (cleanupDragRef.current) {
        cleanupDragRef.current();
        cleanupDragRef.current = null;
      }

      const tableEl = tableRef.current;
      const measured: Record<string, number> = { ...colWidths };

      if (tableEl) {
        const ths = tableEl.querySelectorAll<HTMLTableCellElement>('thead th[data-col-key]');
        ths.forEach((th) => {
          const key = th.dataset.colKey;
          if (!key) return;
          if (!measured[key]) {
            const w = Math.round(th.getBoundingClientRect().width);
            if (w > 0) measured[key] = w;
          }
        });
      }

      const startWidth = measured[colKey] || 140;
      const startX = e.clientX;

      // Seed measured widths so neighboring columns stay stable immediately
      setWidthsByTable((prev) => ({
        ...prev,
        [tableKey]: measured,
      }));

      const prevCursor = document.body.style.cursor;
      const prevUserSelect = document.body.style.userSelect;
      document.body.style.cursor = 'col-resize';
      document.body.style.userSelect = 'none';

      const onPointerMove = (moveEvt: PointerEvent) => {
        const delta = moveEvt.clientX - startX;
        const nextWidth = Math.max(44, Math.min(820, Math.round(startWidth + delta)));
        setWidthsByTable((prev) => ({
          ...prev,
          [tableKey]: {
            ...(prev[tableKey] || measured),
            [colKey]: nextWidth,
          },
        }));
      };

      const finish = () => {
        document.body.style.cursor = prevCursor;
        document.body.style.userSelect = prevUserSelect;
        window.removeEventListener('pointermove', onPointerMove);
        window.removeEventListener('pointerup', finish);
        window.removeEventListener('pointercancel', finish);
        cleanupDragRef.current = null;
      };

      window.addEventListener('pointermove', onPointerMove);
      window.addEventListener('pointerup', finish);
      window.addEventListener('pointercancel', finish);
      cleanupDragRef.current = finish;
    },
    [colWidths, tableKey]
  );

  const applyCompactPreset = useCallback(
    (cols: ColumnWidthPresetInput[], extraFixedWidths?: Record<string, number>) => {
      const next: Record<string, number> = { ...(extraFixedWidths || {}) };
      const dense = cols.length >= 8;
      cols.forEach((c, idx) => {
        const norm = c.label
          .toLowerCase()
          .normalize('NFD')
          .replace(/[\u0300-\u036f]/g, '')
          .trim();
        if (/^(tt|stt)$/.test(norm) || (idx === 0 && norm.length <= 4)) {
          next[c.key] = 48;
        } else if (c.isNumeric) {
          next[c.key] = dense ? 78 : 96;
        } else if (/nganh|chuyen nganh|ten|chi tieu|noi dung/.test(norm)) {
          next[c.key] = dense ? 165 : 210;
        } else {
          next[c.key] = dense ? 105 : 135;
        }
      });
      setWidthsByTable((prev) => ({
        ...prev,
        [tableKey]: next,
      }));
    },
    [tableKey]
  );

  const resetWidths = useCallback(() => {
    setWidthsByTable((prev) => {
      if (!(tableKey in prev)) return prev;
      const copy = { ...prev };
      delete copy[tableKey];
      return copy;
    });
  }, [tableKey]);

  const getTotalTableWidth = useCallback(
    (orderedKeys: string[], fallbackWidth = 120): number | undefined => {
      if (!hasCustomWidths) return undefined;
      return orderedKeys.reduce((sum, key) => sum + (colWidths[key] ?? fallbackWidth), 0);
    },
    [colWidths, hasCustomWidths]
  );

  return {
    tableRef,
    colWidths,
    hasCustomWidths,
    startResize,
    applyCompactPreset,
    resetWidths,
    getTotalTableWidth,
  };
}
