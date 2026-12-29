import ExcelJS from 'exceljs';
import {
  AlignmentType,
  BorderStyle,
  Document,
  Packer,
  PageOrientation,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import type {
  CellStatus,
  ExportMode,
  MasterDatasetRecord,
  ReportRecord,
  ReportRow,
} from '../types/report';
import { getVietnameseFormalDateLine } from './storage';
import { loadTemplateFileForReport } from './templateStore';

function colLetterToIndex(letter: string): number {
  const clean = letter.trim().toUpperCase().replace(/[^A-Z]/g, '');
  let idx = 0;
  for (let i = 0; i < clean.length; i++) {
    idx = idx * 26 + (clean.charCodeAt(i) - 64);
  }
  return idx;
}

function toExcelScalarValue(raw: string, isNumeric?: boolean): string | number | null {
  const trimmed = raw.trim();
  if (!trimmed || trimmed === '—' || trimmed === '-') return null;
  if (isNumeric) {
    // Handle Vietnamese/English decimal numbers cleanly (e.g. "47", "8.32", "8,32")
    const normalized = trimmed.replace(/\s+/g, '').replace(',', '.');
    if (/^-?\d+(\.\d+)?$/.test(normalized)) {
      const n = Number(normalized);
      if (Number.isFinite(n)) return n;
    }
  }
  return trimmed;
}

function triggerDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function makeFileSlug(report: ReportRecord, mode: ExportMode, ext: string): string {
  const cleanTitle = report.title
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .replace(/[^a-zA-Z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .toLowerCase()
    .slice(0, 50);
  const modeSuffix = mode === 'review' ? 'ban-ra-soat' : 'ban-trinh-ky';
  return `${cleanTitle || 'bao-cao-sdh'}-${modeSuffix}.${ext}`;
}

const STATUS_EXCEL_STYLE: Record<CellStatus, { fillArgb: string; fontArgb: string }> = {
  matched: { fillArgb: 'FFFFFFFF', fontArgb: 'FF0F172A' },
  synthesized: { fillArgb: 'FFE6F4EA', fontArgb: 'FF137333' },
  conflict: { fillArgb: 'FFFEF7E0', fontArgb: 'FFB06000' },
  missing: { fillArgb: 'FFF1F3F4', fontArgb: 'FF5F6368' },
};

const STATUS_DOCX_SHADING: Record<CellStatus, { fill: string; color: string }> = {
  matched: { fill: 'FFFFFF', color: '0F172A' },
  synthesized: { fill: 'E6F4EA', color: '137333' },
  conflict: { fill: 'FEF7E0', color: 'B06000' },
  missing: { fill: 'F1F3F4', color: '5F6368' },
};

const STATUS_PDF_COLORS: Record<CellStatus, { fill: [number, number, number]; text: [number, number, number] }> = {
  matched: { fill: [255, 255, 255], text: [15, 23, 42] },
  synthesized: { fill: [230, 244, 234], text: [19, 115, 51] },
  conflict: { fill: [254, 247, 224], text: [176, 96, 0] },
  missing: { fill: [241, 243, 244], text: [95, 99, 104] },
};

function groupRowsBySection(rows: ReportRow[]): Array<{ section: string; items: ReportRow[] }> {
  const groups: Array<{ section: string; items: ReportRow[] }> = [];
  const map = new Map<string, ReportRow[]>();
  for (const r of rows) {
    const sec = r.section || 'Nội dung báo cáo';
    if (!map.has(sec)) {
      const arr: ReportRow[] = [];
      map.set(sec, arr);
      groups.push({ section: sec, items: arr });
    }
    map.get(sec)!.push(r);
  }
  return groups;
}

function normalizeSheetKey(name: string): string {
  return name
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

function sanitizeExcelSheetName(raw: string, usedNames: Set<string>): string {
  const cleaned = raw.replace(/[:\\/?*[\]]/g, ' ').replace(/\s+/g, ' ').trim() || 'Du_lieu';
  let candidate = cleaned.slice(0, 31);
  let counter = 2;
  while (usedNames.has(candidate.toLowerCase())) {
    const suffix = ` (${counter++})`;
    candidate = `${cleaned.slice(0, 31 - suffix.length)}${suffix}`;
  }
  usedNames.add(candidate.toLowerCase());
  return candidate;
}

function readExistingExcelCellText(cell: ExcelJS.Cell): string {
  const val = cell.value;
  if (val === null || val === undefined) return '';
  if (typeof val === 'string' || typeof val === 'number' || typeof val === 'boolean') {
    return String(val).trim();
  }
  if (val instanceof Date) return val.toISOString();
  if (typeof val === 'object') {
    if ('result' in val && val.result !== undefined && val.result !== null) {
      return String(val.result).trim();
    }
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((t) => t.text).join('').trim();
    }
    if ('text' in val && typeof val.text === 'string') {
      return val.text.trim();
    }
  }
  return '';
}

function findMatchingWorksheet(
  workbook: ExcelJS.Workbook,
  targetSheetName: string | undefined,
  allowDefaultFallback: boolean
): ExcelJS.Worksheet | undefined {
  if (targetSheetName) {
    const exact = workbook.getWorksheet(targetSheetName);
    if (exact) return exact;
    const normTarget = normalizeSheetKey(targetSheetName);
    const byNorm = workbook.worksheets.find(
      (ws) => normalizeSheetKey(ws.name) === normTarget
    );
    if (byNorm) return byNorm;
    if (normTarget && normTarget !== 'bang chinh') {
      const partial = workbook.worksheets.find((ws) => {
        const normWs = normalizeSheetKey(ws.name);
        return normWs.includes(normTarget) || normTarget.includes(normWs);
      });
      if (partial) return partial;
    }
  }
  return allowDefaultFallback ? workbook.worksheets[0] : undefined;
}

// 1. EXCEL EXPORT (exceljs) — supports direct in-place fill into original .xlsx template!
export async function exportToExcel(
  report: ReportRecord,
  mode: ExportMode,
  options?: { fillTemplateDirectly?: boolean }
): Promise<void> {
  const shouldFillOriginal = options?.fillTemplateDirectly !== false;
  const sheetPayloads =
    report.sheets && report.sheets.length > 0
      ? report.sheets
      : [{ sheetName: '', columns: report.columns, rows: report.rows }];

  if (shouldFillOriginal) {
    const storedTemplate = await loadTemplateFileForReport(report.id);
    if (storedTemplate && /\.xlsx$/i.test(storedTemplate.fileName)) {
      const hasMappedAnySheet = sheetPayloads.some(
        (sp) =>
          sp.columns.some((c) => Boolean(c.colLetter)) &&
          sp.rows.some((r) => typeof r.excelRow === 'number')
      );
      if (hasMappedAnySheet) {
        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.load(storedTemplate.buffer);

        const touchedSheets = new Map<ExcelJS.Worksheet, { maxCol: number; firstExcelRow: number }>();

        for (const sp of sheetPayloads) {
          for (const row of sp.rows) {
            if (typeof row.excelRow !== 'number') continue;
            const targetSheetName = row.sheetName || sp.sheetName;
            const allowFallback =
              !targetSheetName ||
              normalizeSheetKey(targetSheetName) === 'bang chinh' ||
              sheetPayloads.length === 1;
            const sheet = findMatchingWorksheet(workbook, targetSheetName, allowFallback);
            if (!sheet) continue;

            if (!touchedSheets.has(sheet)) {
              let maxCol = 1;
              sheet.eachRow({ includeEmpty: false }, (wsRow) => {
                wsRow.eachCell({ includeEmpty: false }, (_cell, colNum) => {
                  if (colNum > maxCol) maxCol = colNum;
                });
              });
              touchedSheets.set(sheet, { maxCol, firstExcelRow: row.excelRow });
            } else {
              const info = touchedSheets.get(sheet)!;
              if (row.excelRow < info.firstExcelRow) {
                info.firstExcelRow = row.excelRow;
              }
            }

            const excelRow = sheet.getRow(row.excelRow);
            for (const col of sp.columns) {
              if (!col.colLetter) continue;
              const colIdx = colLetterToIndex(col.colLetter);
              if (colIdx <= 0) continue;

              const cellData = row.cells[col.id];
              if (!cellData) continue;

              const targetCell = excelRow.getCell(colIdx);
              const hasFormula =
                targetCell.type === ExcelJS.ValueType.Formula ||
                Boolean(targetCell.formula) ||
                (targetCell.value !== null &&
                  typeof targetCell.value === 'object' &&
                  ('formula' in targetCell.value || 'sharedFormula' in targetCell.value));

              if (!hasFormula) {
                const scalar = toExcelScalarValue(cellData.value, col.isNumeric);
                const existingText = readExistingExcelCellText(targetCell);
                const isUntouchedMatch =
                  cellData.status === 'matched' &&
                  existingText !== '' &&
                  (scalar === null || String(scalar).trim() === existingText);

                if (!isUntouchedMatch) {
                  if (scalar !== null) {
                    targetCell.value = scalar;
                  } else if (cellData.status === 'missing') {
                    targetCell.value = null;
                  }
                }
              }

              if (mode === 'review' && cellData.status !== 'matched') {
                const st = STATUS_EXCEL_STYLE[cellData.status];
                targetCell.fill = {
                  type: 'pattern',
                  pattern: 'solid',
                  fgColor: { argb: st.fillArgb },
                };
                const existingFont = targetCell.font || { name: 'Times New Roman', size: 11 };
                targetCell.font = {
                  ...existingFont,
                  color: { argb: st.fontArgb },
                  bold: cellData.status === 'conflict' ? true : existingFont.bold,
                };
                if (cellData.note) {
                  targetCell.note = cellData.note;
                }
              }
            }

            if (mode === 'review' && row.reconciliationNote) {
              const noteColIdx = (touchedSheets.get(sheet)?.maxCol || 1) + 1;
              const noteCell = excelRow.getCell(noteColIdx);
              noteCell.value = row.reconciliationNote;
              noteCell.font = { name: 'Times New Roman', size: 10, italic: true, color: { argb: 'FF334155' } };
              noteCell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
            }
          }
        }

        if (mode === 'review') {
          for (const [sheet, info] of touchedSheets.entries()) {
            const noteColIdx = info.maxCol + 1;
            const headerRowIdx = Math.max(1, info.firstExcelRow - 1);
            const headerCell = sheet.getRow(headerRowIdx).getCell(noteColIdx);
            headerCell.value = 'Ghi chú đối chiếu (Bản Rà soát)';
            headerCell.font = { name: 'Times New Roman', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
            headerCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
            sheet.getColumn(noteColIdx).width = 42;
          }
        }

        const filledBuf = await workbook.xlsx.writeBuffer();
        const blob = new Blob([filledBuf], {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        });
        const baseName = storedTemplate.fileName.replace(/\.xlsx$/i, '');
        const suffix = mode === 'review' ? 'da-dien-ra-soat' : 'da-dien-trinh-ky';
        triggerDownload(blob, `${baseName}-${suffix}.xlsx`);
        return;
      }
    }
  }

  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Phòng Sau đại học - Trường ĐHSP TP.HCM';
  workbook.created = new Date();
  const usedSheetNames = new Set<string>();

  for (const sp of sheetPayloads) {
    const tabTitle = sanitizeExcelSheetName(sp.sheetName || 'BaoCaoSDH', usedSheetNames);
    const sheet = workbook.addWorksheet(tabTitle, {
      pageSetup: {
        paperSize: 9, // A4
        orientation: 'landscape',
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0,
      },
    });

    const exportCols = [...sp.columns];
    const includeReconciliation = mode === 'review';
    const totalColCount = Math.max(1, exportCols.length + (includeReconciliation ? 1 : 0));
    const lastColLetter = sheet.getColumn(totalColCount).letter;

    let currentRow = 1;

    if (mode === 'official') {
      const midCol = Math.max(2, Math.floor(totalColCount / 2));
      const leftEndLetter = sheet.getColumn(midCol).letter;
      const rightStartLetter = sheet.getColumn(Math.min(totalColCount, midCol + 1)).letter;

      sheet.mergeCells(`A1:${leftEndLetter}1`);
      sheet.getCell('A1').value = 'BỘ GIÁO DỤC VÀ ĐÀO TẠO';
      sheet.getCell('A1').font = { name: 'Times New Roman', size: 11, bold: false };
      sheet.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };

      sheet.mergeCells(`${rightStartLetter}1:${lastColLetter}1`);
      sheet.getCell(`${rightStartLetter}1`).value = 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM';
      sheet.getCell(`${rightStartLetter}1`).font = { name: 'Times New Roman', size: 11, bold: true };
      sheet.getCell(`${rightStartLetter}1`).alignment = { horizontal: 'center', vertical: 'middle' };

      sheet.mergeCells(`A2:${leftEndLetter}2`);
      sheet.getCell('A2').value = 'TRƯỜNG ĐẠI HỌC SƯ PHẠM TP. HỒ CHÍ MINH';
      sheet.getCell('A2').font = { name: 'Times New Roman', size: 11, bold: true };
      sheet.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };

      sheet.mergeCells(`${rightStartLetter}2:${lastColLetter}2`);
      sheet.getCell(`${rightStartLetter}2`).value = 'Độc lập - Tự do - Hạnh phúc';
      sheet.getCell(`${rightStartLetter}2`).font = { name: 'Times New Roman', size: 12, bold: true, underline: true };
      sheet.getCell(`${rightStartLetter}2`).alignment = { horizontal: 'center', vertical: 'middle' };

      sheet.mergeCells(`A3:${leftEndLetter}3`);
      sheet.getCell('A3').value = 'PHÒNG SAU ĐẠI HỌC';
      sheet.getCell('A3').font = { name: 'Times New Roman', size: 11, bold: true, underline: true };
      sheet.getCell('A3').alignment = { horizontal: 'center', vertical: 'middle' };

      sheet.mergeCells(`${rightStartLetter}3:${lastColLetter}3`);
      sheet.getCell(`${rightStartLetter}3`).value = getVietnameseFormalDateLine();
      sheet.getCell(`${rightStartLetter}3`).font = { name: 'Times New Roman', size: 11, italic: true };
      sheet.getCell(`${rightStartLetter}3`).alignment = { horizontal: 'center', vertical: 'middle' };

      currentRow = 5;
    } else {
      sheet.mergeCells(`A1:${lastColLetter}1`);
      sheet.getCell('A1').value =
        'TRƯỜNG ĐẠI HỌC SƯ PHẠM TP. HỒ CHÍ MINH — PHÒNG SAU ĐẠI HỌC (BẢN RÀ SOÁT ĐỐI CHIẾU NỘI BỘ)';
      sheet.getCell('A1').font = { name: 'Times New Roman', size: 11, bold: true, color: { argb: 'FF1E3A8A' } };
      sheet.getCell('A1').alignment = { horizontal: 'left', vertical: 'middle' };
      currentRow = 3;
    }

    // Title Row
    sheet.mergeCells(`A${currentRow}:${lastColLetter}${currentRow}`);
    const titleCell = sheet.getCell(`A${currentRow}`);
    titleCell.value =
      sheetPayloads.length > 1 && sp.sheetName
        ? `${report.title.toUpperCase()} — ${sp.sheetName.toUpperCase()}`
        : report.title.toUpperCase();
    titleCell.font = { name: 'Times New Roman', size: 14, bold: true, color: { argb: 'FF0F172A' } };
    titleCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    sheet.getRow(currentRow).height = 28;
    currentRow += 1;

    sheet.mergeCells(`A${currentRow}:${lastColLetter}${currentRow}`);
    const subCell = sheet.getCell(`A${currentRow}`);
    subCell.value = `Năm học: ${report.academicYear}  |  Đợt/Học kỳ: ${report.semesterOrBatch}  |  Loại: ${report.reportType}`;
    subCell.font = { name: 'Times New Roman', size: 11, italic: true, color: { argb: 'FF334155' } };
    subCell.alignment = { horizontal: 'center', vertical: 'middle' };
    currentRow += 2;

    // Table Header
    const headerLabels = exportCols.map((c) => c.label);
    if (includeReconciliation) headerLabels.push('Ghi chú đối chiếu');

    const headerRow = sheet.getRow(currentRow);
    headerLabels.forEach((label, idx) => {
      const cell = headerRow.getCell(idx + 1);
      cell.value = label;
      cell.font = {
        name: 'Times New Roman',
        size: 12,
        bold: true,
        color: { argb: mode === 'review' ? 'FFFFFFFF' : 'FF0F172A' },
      };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: mode === 'review' ? 'FF1E3A8A' : 'FFF1F5F9' },
      };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FF475569' } },
        bottom: { style: 'thin', color: { argb: 'FF475569' } },
        left: { style: 'thin', color: { argb: 'FF475569' } },
        right: { style: 'thin', color: { argb: 'FF475569' } },
      };
    });
    headerRow.height = 28;
    currentRow += 1;

    const grouped = groupRowsBySection(sp.rows);
    const colMaxLen = headerLabels.map((l) => l.length + 4);

    for (const group of grouped) {
      // Section Header Row
      sheet.mergeCells(`A${currentRow}:${lastColLetter}${currentRow}`);
      const secRow = sheet.getRow(currentRow);
      const secCell = secRow.getCell(1);
      secCell.value = group.section;
      secCell.font = {
        name: 'Times New Roman',
        size: 12,
        bold: true,
        color: { argb: mode === 'review' ? 'FF1E3A8A' : 'FF0F172A' },
      };
      secCell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: mode === 'review' ? 'FFEFF6FF' : 'FFF8FAFC' },
      };
      secCell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
      for (let c = 1; c <= totalColCount; c++) {
        secRow.getCell(c).border = {
          top: { style: 'thin', color: { argb: 'FF94A3B8' } },
          bottom: { style: 'thin', color: { argb: 'FF94A3B8' } },
          left: { style: 'thin', color: { argb: 'FF94A3B8' } },
          right: { style: 'thin', color: { argb: 'FF94A3B8' } },
        };
      }
      secRow.height = 24;
      currentRow += 1;

      for (const row of group.items) {
        const excelRow = sheet.getRow(currentRow);
        let maxLines = 1;

        exportCols.forEach((col, idx) => {
          const cellData = row.cells[col.id] || { value: '', status: 'matched' as CellStatus };
          const excelCell = excelRow.getCell(idx + 1);
          const textVal = cellData.value || '';
          const scalar = toExcelScalarValue(textVal, col.isNumeric);
          excelCell.value = scalar !== null ? scalar : textVal;

          const style =
            mode === 'review'
              ? STATUS_EXCEL_STYLE[cellData.status] || STATUS_EXCEL_STYLE.matched
              : { fillArgb: 'FFFFFFFF', fontArgb: 'FF0F172A' };

          excelCell.font = {
            name: 'Times New Roman',
            size: 11,
            bold: cellData.status === 'conflict' && mode === 'review',
            color: { argb: style.fontArgb },
          };
          excelCell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: style.fillArgb },
          };
          excelCell.alignment = {
            horizontal: col.align || (col.isNumeric ? 'right' : 'left'),
            vertical: 'middle',
            wrapText: true,
          };
          excelCell.border = {
            top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
            bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
            left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
            right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
          };

          colMaxLen[idx] = Math.max(colMaxLen[idx], Math.min(46, textVal.length + 3));
          maxLines = Math.max(maxLines, Math.ceil(textVal.length / 36));
        });

        if (includeReconciliation) {
          const noteIdx = exportCols.length;
          const noteCell = excelRow.getCell(noteIdx + 1);
          const noteText = row.reconciliationNote || '';
          noteCell.value = noteText;
          noteCell.font = { name: 'Times New Roman', size: 10, italic: true, color: { argb: 'FF334155' } };
          noteCell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
          noteCell.border = {
            top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
            bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
            left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
            right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
          };
          colMaxLen[noteIdx] = Math.max(colMaxLen[noteIdx], Math.min(52, noteText.length + 4));
          maxLines = Math.max(maxLines, Math.ceil(noteText.length / 40));
        }

        excelRow.height = Math.max(22, Math.min(90, maxLines * 16 + 8));
        currentRow += 1;
      }
    }

    // Signature block for official mode
    if (mode === 'official') {
      currentRow += 2;
      const midCol = Math.max(2, Math.floor(totalColCount / 2));
      const leftEndLetter = sheet.getColumn(midCol).letter;
      const rightStartLetter = sheet.getColumn(Math.min(totalColCount, midCol + 1)).letter;

      sheet.mergeCells(`A${currentRow}:${leftEndLetter}${currentRow}`);
      sheet.getCell(`A${currentRow}`).value = 'NGƯỜI LẬP BẢNG';
      sheet.getCell(`A${currentRow}`).font = { name: 'Times New Roman', size: 11, bold: true };
      sheet.getCell(`A${currentRow}`).alignment = { horizontal: 'center' };

      sheet.mergeCells(`${rightStartLetter}${currentRow}:${lastColLetter}${currentRow}`);
      sheet.getCell(`${rightStartLetter}${currentRow}`).value = 'TRƯỞNG PHÒNG SAU ĐẠI HỌC';
      sheet.getCell(`${rightStartLetter}${currentRow}`).font = { name: 'Times New Roman', size: 11, bold: true };
      sheet.getCell(`${rightStartLetter}${currentRow}`).alignment = { horizontal: 'center' };

      currentRow += 1;
      sheet.mergeCells(`A${currentRow}:${leftEndLetter}${currentRow}`);
      sheet.getCell(`A${currentRow}`).value = '(Ký, ghi rõ họ tên)';
      sheet.getCell(`A${currentRow}`).font = { name: 'Times New Roman', size: 10, italic: true };
      sheet.getCell(`A${currentRow}`).alignment = { horizontal: 'center' };

      sheet.mergeCells(`${rightStartLetter}${currentRow}:${lastColLetter}${currentRow}`);
      sheet.getCell(`${rightStartLetter}${currentRow}`).value = '(Ký, đóng dấu / xác nhận)';
      sheet.getCell(`${rightStartLetter}${currentRow}`).font = { name: 'Times New Roman', size: 10, italic: true };
      sheet.getCell(`${rightStartLetter}${currentRow}`).alignment = { horizontal: 'center' };
    }

    // Apply auto-fitted column widths
    colMaxLen.forEach((len, idx) => {
      sheet.getColumn(idx + 1).width = Math.max(14, Math.min(50, len));
    });
  }

  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  triggerDownload(blob, makeFileSlug(report, mode, 'xlsx'));
}

// 2. WORD EXPORT (docx - Times New Roman 13pt, Landscape for multi-column tables)
export async function exportToWord(report: ReportRecord, mode: ExportMode): Promise<void> {
  const includeReconciliation = mode === 'review';
  const totalCols = report.columns.length + (includeReconciliation ? 1 : 0);
  const useLandscape = totalCols >= 4;

  const fontStyle = 'Times New Roman';
  const baseSize = 26; // 13pt in half-points
  const tableSize = 24; // 12pt inside dense wide tables, or 13pt for prose

  const children: Array<Paragraph | Table> = [];

  if (mode === 'official') {
    const noBorder = {
      top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
      bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
      left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
      right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
    };

    const headerTable = new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              width: { size: 45, type: WidthType.PERCENTAGE },
              borders: noBorder,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [new TextRun({ text: 'BỘ GIÁO DỤC VÀ ĐÀO TẠO', font: fontStyle, size: 24 })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    new TextRun({ text: 'TRƯỜNG ĐẠI HỌC SƯ PHẠM TP. HỒ CHÍ MINH', font: fontStyle, size: 24, bold: true }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    new TextRun({ text: 'PHÒNG SAU ĐẠI HỌC', font: fontStyle, size: 24, bold: true, underline: {} }),
                  ],
                }),
              ],
            }),
            new TableCell({
              width: { size: 55, type: WidthType.PERCENTAGE },
              borders: noBorder,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    new TextRun({ text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', font: fontStyle, size: 24, bold: true }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    new TextRun({ text: 'Độc lập - Tự do - Hạnh phúc', font: fontStyle, size: 26, bold: true, underline: {} }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 100 },
                  children: [new TextRun({ text: getVietnameseFormalDateLine(), font: fontStyle, size: 24, italics: true })],
                }),
              ],
            }),
          ],
        }),
      ],
    });
    children.push(headerTable);
  } else {
    children.push(
      new Paragraph({
        children: [
          new TextRun({
            text: 'TRƯỜNG ĐẠI HỌC SƯ PHẠM TP. HỒ CHÍ MINH — PHÒNG SAU ĐẠI HỌC (BẢN RÀ SOÁT NỘI BỘ)',
            font: fontStyle,
            size: 24,
            bold: true,
            color: '1E3A8A',
          }),
        ],
      })
    );
  }

  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 240, after: 80 },
      children: [new TextRun({ text: report.title.toUpperCase(), font: fontStyle, size: 28, bold: true })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 200 },
      children: [
        new TextRun({
          text: `Năm học: ${report.academicYear}  |  Đợt/Học kỳ: ${report.semesterOrBatch}  |  ${report.reportType}`,
          font: fontStyle,
          size: baseSize,
          italics: true,
        }),
      ],
    })
  );

  if (report.executiveSummary) {
    children.push(
      new Paragraph({
        spacing: { after: 200 },
        children: [
          new TextRun({ text: 'Tóm tắt tổng hợp: ', font: fontStyle, size: baseSize, bold: true }),
          new TextRun({ text: report.executiveSummary, font: fontStyle, size: baseSize }),
        ],
      })
    );
  }

  const thinBorder = {
    top: { style: BorderStyle.SINGLE, size: 4, color: '475569' },
    bottom: { style: BorderStyle.SINGLE, size: 4, color: '475569' },
    left: { style: BorderStyle.SINGLE, size: 4, color: '475569' },
    right: { style: BorderStyle.SINGLE, size: 4, color: '475569' },
  };

  const sheetPayloads =
    report.sheets && report.sheets.length > 0
      ? report.sheets
      : [{ sheetName: '', columns: report.columns, rows: report.rows }];

  sheetPayloads.forEach((sp, spIdx) => {
    const spTotalCols = sp.columns.length + (includeReconciliation ? 1 : 0);
    if (sheetPayloads.length > 1 && sp.sheetName) {
      children.push(
        new Paragraph({
          spacing: { before: spIdx === 0 ? 120 : 280, after: 120 },
          children: [
            new TextRun({
              text: `PHẦN ${spIdx + 1}: ${sp.sheetName.toUpperCase()}`,
              font: fontStyle,
              size: baseSize,
              bold: true,
              color: mode === 'review' ? '1E3A8A' : '0F172A',
            }),
          ],
        })
      );
    }

    const tableRows: TableRow[] = [];

    const headerCells = sp.columns.map(
      (col) =>
        new TableCell({
          borders: thinBorder,
          shading: {
            type: ShadingType.CLEAR,
            fill: mode === 'review' ? '1E3A8A' : 'F1F5F9',
          },
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                new TextRun({
                  text: col.label,
                  font: fontStyle,
                  size: tableSize,
                  bold: true,
                  color: mode === 'review' ? 'FFFFFF' : '0F172A',
                }),
              ],
            }),
          ],
        })
    );

    if (includeReconciliation) {
      headerCells.push(
        new TableCell({
          borders: thinBorder,
          shading: { type: ShadingType.CLEAR, fill: '1E3A8A' },
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                new TextRun({
                  text: 'Ghi chú đối chiếu',
                  font: fontStyle,
                  size: tableSize,
                  bold: true,
                  color: 'FFFFFF',
                }),
              ],
            }),
          ],
        })
      );
    }

    tableRows.push(new TableRow({ tableHeader: true, children: headerCells }));

    const grouped = groupRowsBySection(sp.rows);
    for (const group of grouped) {
      tableRows.push(
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              columnSpan: spTotalCols,
              borders: thinBorder,
              shading: { type: ShadingType.CLEAR, fill: mode === 'review' ? 'EFF6FF' : 'F8FAFC' },
              children: [
                new Paragraph({
                  children: [
                    new TextRun({
                      text: group.section,
                      font: fontStyle,
                      size: tableSize,
                      bold: true,
                      color: mode === 'review' ? '1E3A8A' : '0F172A',
                    }),
                  ],
                }),
              ],
            }),
          ],
        })
      );

      for (const r of group.items) {
        const cells = sp.columns.map((col) => {
          const cell = r.cells[col.id] || { value: '', status: 'matched' as CellStatus };
          const style =
            mode === 'review'
              ? STATUS_DOCX_SHADING[cell.status] || STATUS_DOCX_SHADING.matched
              : { fill: 'FFFFFF', color: '0F172A' };

          const align =
            col.align === 'right'
              ? AlignmentType.RIGHT
              : col.align === 'center'
                ? AlignmentType.CENTER
                : AlignmentType.LEFT;

          return new TableCell({
            borders: thinBorder,
            shading: { type: ShadingType.CLEAR, fill: style.fill },
            children: [
              new Paragraph({
                alignment: align,
                children: [
                  new TextRun({
                    text: cell.value || '',
                    font: fontStyle,
                    size: tableSize,
                    bold: mode === 'review' && cell.status === 'conflict',
                    color: style.color,
                  }),
                ],
              }),
            ],
          });
        });

        if (includeReconciliation) {
          cells.push(
            new TableCell({
              borders: thinBorder,
              children: [
                new Paragraph({
                  children: [
                    new TextRun({
                      text: r.reconciliationNote || '',
                      font: fontStyle,
                      size: 22,
                      italics: true,
                      color: '334155',
                    }),
                  ],
                }),
              ],
            })
          );
        }

        tableRows.push(new TableRow({ cantSplit: true, children: cells }));
      }
    }

    children.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: tableRows,
      })
    );
  });

  if (mode === 'official') {
    const noBorder = {
      top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
      bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
      left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
      right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
    };

    children.push(new Paragraph({ spacing: { before: 260 }, children: [] }));
    children.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: 50, type: WidthType.PERCENTAGE },
                borders: noBorder,
                children: [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [new TextRun({ text: 'NGƯỜI LẬP BẢNG', font: fontStyle, size: baseSize, bold: true })],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [new TextRun({ text: '(Ký, ghi rõ họ tên)', font: fontStyle, size: 22, italics: true })],
                  }),
                ],
              }),
              new TableCell({
                width: { size: 50, type: WidthType.PERCENTAGE },
                borders: noBorder,
                children: [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [
                      new TextRun({ text: 'TRƯỞNG PHÒNG SAU ĐẠI HỌC', font: fontStyle, size: baseSize, bold: true }),
                    ],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [new TextRun({ text: '(Ký, đóng dấu)', font: fontStyle, size: 22, italics: true })],
                  }),
                ],
              }),
            ],
          }),
        ],
      })
    );
  }

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: {
              orientation: useLandscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
            },
            margin: { top: 900, bottom: 900, left: 900, right: 900 },
          },
        },
        children,
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  triggerDownload(blob, makeFileSlug(report, mode, 'docx'));
}

// 3. PDF EXPORT (jspdf + jspdf-autotable with bundled NotoSerif Vietnamese Unicode TTF)
interface FontCache {
  regular: string;
  bold: string;
  italic: string;
}

let cachedFontBase64: FontCache | null = null;

async function fetchFontBase64(url: string): Promise<string> {
  const res = await fetch(url);
  if (!res.ok) throw new Error(`Không tải được font PDF: ${url}`);
  const buf = await res.arrayBuffer();
  const bytes = new Uint8Array(buf);
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

async function ensurePdfVietnameseFonts(doc: jsPDF): Promise<void> {
  if (!cachedFontBase64) {
    const [regular, bold, italic] = await Promise.all([
      fetchFontBase64('/fonts/NotoSerif-Regular.ttf'),
      fetchFontBase64('/fonts/NotoSerif-Bold.ttf'),
      fetchFontBase64('/fonts/NotoSerif-Italic.ttf'),
    ]);
    cachedFontBase64 = { regular, bold, italic };
  }

  doc.addFileToVFS('NotoSerif-Regular.ttf', cachedFontBase64.regular);
  doc.addFont('NotoSerif-Regular.ttf', 'NotoSerif', 'normal');

  doc.addFileToVFS('NotoSerif-Bold.ttf', cachedFontBase64.bold);
  doc.addFont('NotoSerif-Bold.ttf', 'NotoSerif', 'bold');

  doc.addFileToVFS('NotoSerif-Italic.ttf', cachedFontBase64.italic);
  doc.addFont('NotoSerif-Italic.ttf', 'NotoSerif', 'italic');

  doc.setFont('NotoSerif', 'normal');
}

export async function exportToPdf(report: ReportRecord, mode: ExportMode): Promise<void> {
  const includeReconciliation = mode === 'review';
  const totalCols = report.columns.length + (includeReconciliation ? 1 : 0);
  const orientation = totalCols >= 4 ? 'landscape' : 'portrait';

  const doc = new jsPDF({
    orientation,
    unit: 'mm',
    format: 'a4',
  });

  await ensurePdfVietnameseFonts(doc);

  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const marginX = 14;
  let y = 14;

  if (mode === 'official') {
    const leftCenter = marginX + (pageWidth - 2 * marginX) * 0.23;
    const rightCenter = marginX + (pageWidth - 2 * marginX) * 0.75;

    doc.setFont('NotoSerif', 'normal');
    doc.setFontSize(10);
    doc.text('BỘ GIÁO DỤC VÀ ĐÀO TẠO', leftCenter, y, { align: 'center' });

    doc.setFont('NotoSerif', 'bold');
    doc.text('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', rightCenter, y, { align: 'center' });
    y += 5;

    doc.text('TRƯỜNG ĐẠI HỌC SƯ PHẠM TP. HỒ CHÍ MINH', leftCenter, y, { align: 'center' });
    doc.text('Độc lập - Tự do - Hạnh phúc', rightCenter, y, { align: 'center' });
    y += 5;

    doc.text('PHÒNG SAU ĐẠI HỌC', leftCenter, y, { align: 'center' });
    doc.setFont('NotoSerif', 'italic');
    doc.setFontSize(9.5);
    doc.text(getVietnameseFormalDateLine(), rightCenter, y, { align: 'center' });
    y += 9;
  } else {
    doc.setFont('NotoSerif', 'bold');
    doc.setFontSize(10);
    doc.setTextColor(30, 58, 138);
    doc.text(
      'TRƯỜNG ĐẠI HỌC SƯ PHẠM TP. HỒ CHÍ MINH — PHÒNG SAU ĐẠI HỌC (BẢN RÀ SOÁT ĐỐI CHIẾU)',
      marginX,
      y
    );
    doc.setTextColor(15, 23, 42);
    y += 7;
  }

  doc.setFont('NotoSerif', 'bold');
  doc.setFontSize(13.5);
  const splitTitle = doc.splitTextToSize(report.title.toUpperCase(), pageWidth - 2 * marginX);
  doc.text(splitTitle, pageWidth / 2, y, { align: 'center' });
  y += splitTitle.length * 6 + 1;

  doc.setFont('NotoSerif', 'italic');
  doc.setFontSize(9.5);
  doc.text(
    `Năm học: ${report.academicYear}  |  Đợt/Học kỳ: ${report.semesterOrBatch}  |  ${report.reportType}`,
    pageWidth / 2,
    y,
    { align: 'center' }
  );
  y += 6;

  if (report.executiveSummary) {
    doc.setFont('NotoSerif', 'normal');
    doc.setFontSize(9.5);
    const summaryLines = doc.splitTextToSize(`Tóm tắt: ${report.executiveSummary}`, pageWidth - 2 * marginX);
    doc.text(summaryLines, marginX, y);
    y += summaryLines.length * 4.5 + 3;
  }

  const sheetPayloads =
    report.sheets && report.sheets.length > 0
      ? report.sheets
      : [{ sheetName: '', columns: report.columns, rows: report.rows }];

  let currentStartY = y;
  sheetPayloads.forEach((sp, spIdx) => {
    const spTotalCols = sp.columns.length + (includeReconciliation ? 1 : 0);
    if (sheetPayloads.length > 1 && sp.sheetName) {
      if (spIdx > 0) {
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        currentStartY = ((doc as any).lastAutoTable?.finalY || currentStartY) + 8;
        if (currentStartY + 25 > pageHeight - 10) {
          doc.addPage();
          currentStartY = 16;
        }
      }
      doc.setFont('NotoSerif', 'bold');
      doc.setFontSize(10.5);
      doc.setTextColor(30, 58, 138);
      doc.text(`PHẦN ${spIdx + 1}: ${sp.sheetName.toUpperCase()}`, marginX, currentStartY);
      doc.setTextColor(15, 23, 42);
      currentStartY += 4;
    }

    const head = [
      [
        ...sp.columns.map((c) => c.label),
        ...(includeReconciliation ? ['Ghi chú đối chiếu'] : []),
      ],
    ];

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const body: any[] = [];
    const grouped = groupRowsBySection(sp.rows);

    for (const group of grouped) {
      body.push([
        {
          content: group.section,
          colSpan: spTotalCols,
          styles: {
            font: 'NotoSerif',
            fontStyle: 'bold',
            fillColor: mode === 'review' ? [239, 246, 255] : [248, 250, 252],
            textColor: mode === 'review' ? [30, 58, 138] : [15, 23, 42],
            halign: 'left',
          },
        },
      ]);

      for (const r of group.items) {
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        const rowCells: any[] = sp.columns.map((col) => {
          const cell = r.cells[col.id] || { value: '', status: 'matched' as CellStatus };
          const colors =
            mode === 'review'
              ? STATUS_PDF_COLORS[cell.status] || STATUS_PDF_COLORS.matched
              : { fill: [255, 255, 255] as [number, number, number], text: [15, 23, 42] as [number, number, number] };

          return {
            content: cell.value || '',
            styles: {
              font: 'NotoSerif',
              fontStyle: mode === 'review' && cell.status === 'conflict' ? 'bold' : 'normal',
              fillColor: colors.fill,
              textColor: colors.text,
              halign: col.align || (col.isNumeric ? 'right' : 'left'),
            },
          };
        });

        if (includeReconciliation) {
          rowCells.push({
            content: r.reconciliationNote || '',
            styles: {
              font: 'NotoSerif',
              fontStyle: 'italic',
              fillColor: [255, 255, 255],
              textColor: [51, 65, 85],
              halign: 'left',
            },
          });
        }

        body.push(rowCells);
      }
    }

    autoTable(doc, {
      startY: currentStartY,
      head,
      body,
      margin: { left: marginX, right: marginX, top: 14, bottom: 16 },
      rowPageBreak: 'avoid',
      showHead: 'everyPage',
      styles: {
        font: 'NotoSerif',
        fontSize: 8.8,
        cellPadding: 2.5,
        lineColor: [148, 163, 184],
        lineWidth: 0.2,
        valign: 'middle',
        overflow: 'linebreak',
      },
      headStyles: {
        font: 'NotoSerif',
        fontStyle: 'bold',
        fillColor: mode === 'review' ? [30, 58, 138] : [241, 245, 249],
        textColor: mode === 'review' ? [255, 255, 255] : [15, 23, 42],
        halign: 'center',
      },
    });
  });

  if (mode === 'official') {
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    let finalY = ((doc as any).lastAutoTable?.finalY || y) + 10;
    if (finalY + 26 > pageHeight - 10) {
      doc.addPage();
      finalY = 20;
    }
    const leftX = marginX + (pageWidth - 2 * marginX) * 0.22;
    const rightX = marginX + (pageWidth - 2 * marginX) * 0.78;

    doc.setFont('NotoSerif', 'bold');
    doc.setFontSize(10);
    doc.setTextColor(15, 23, 42);
    doc.text('NGƯỜI LẬP BẢNG', leftX, finalY, { align: 'center' });
    doc.text('TRƯỞNG PHÒNG SAU ĐẠI HỌC', rightX, finalY, { align: 'center' });

    doc.setFont('NotoSerif', 'italic');
    doc.setFontSize(9);
    doc.text('(Ký, ghi rõ họ tên)', leftX, finalY + 5, { align: 'center' });
    doc.text('(Ký, đóng dấu)', rightX, finalY + 5, { align: 'center' });
  }

  doc.save(makeFileSlug(report, mode, 'pdf'));
}

// 4. DOWNLOAD BLANK STANDARD HCMUE TEMPLATE (.xlsx)
export async function downloadStandardTemplateExcel(): Promise<void> {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('BieuMauChuan_SDH');

  sheet.mergeCells('A1:E1');
  sheet.getCell('A1').value = 'BIỂU MẪU TỔNG HỢP CÔNG TÁC SAU ĐẠI HỌC — ĐẠI HỌC SƯ PHẠM TP.HCM';
  sheet.getCell('A1').font = { name: 'Times New Roman', size: 13, bold: true };
  sheet.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };

  const headers = ['Chỉ tiêu / Nội dung', 'Đơn vị tính', 'Thạc sĩ (Nghiên cứu)', 'Thạc sĩ (Ứng dụng)', 'Tiến sĩ'];
  const headerRow = sheet.getRow(3);
  headers.forEach((h, i) => {
    const c = headerRow.getCell(i + 1);
    c.value = h;
    c.font = { name: 'Times New Roman', size: 11, bold: true };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    c.border = {
      top: { style: 'thin' },
      bottom: { style: 'thin' },
      left: { style: 'thin' },
      right: { style: 'thin' },
    };
  });

  const sampleRows: string[][] = [
    ['I. CÔNG TÁC TUYỂN SINH SAU ĐẠI HỌC', '', '', '', ''],
    ['Chỉ tiêu tuyển sinh được giao', 'Học viên/NCS', '', '', ''],
    ['Số lượng thí sinh đăng ký dự tuyển', 'Thí sinh', '', '', ''],
    ['Số lượng thí sinh trúng tuyển & nhập học', 'Học viên/NCS', '', '', ''],
    ['II. ĐÀO TẠO & ĐIỂM HỌC PHẦN', '', '', '', ''],
    ['Tổng quy mô người học hiện tại', 'Người học', '', '', ''],
    ['Điểm trung bình học phần toàn khóa', 'Điểm (thang 10)', '', '', ''],
    ['III. BẢO VỆ ĐỀ CƯƠNG, CHUYÊN ĐỀ, LUẬN VĂN, ĐỀ ÁN, LUẬN ÁN', '', '', '', ''],
    ['Số lượng bảo vệ đề cương nghiên cứu', 'Hồ sơ', '', '', ''],
    ['Số lượng bảo vệ chuyên đề tiến sĩ', 'Chuyên đề', '', '', ''],
    ['Số lượng bảo vệ Luận văn / Đề án / Luận án cấp trường', 'Người học', '', '', ''],
    ['IV. XÉT TỐT NGHIỆP & CẤP BẰNG', '', '', '', ''],
    ['Số lượng đủ điều kiện công nhận tốt nghiệp', 'Người học', '', '', ''],
    ['Tỷ lệ tốt nghiệp đúng hạn', '%', '', '', ''],
    ['V. KHẢO SÁT NGƯỜI HỌC', '', '', '', ''],
    ['Tỷ lệ phản hồi khảo sát chất lượng giảng dạy', '%', '', '', ''],
    ['Điểm hài lòng trung bình (chất lượng giảng dạy & hỗ trợ)', 'Điểm (thang 5)', '', '', ''],
    ['Tỷ lệ khảo sát học viên tốt nghiệp phản hồi', '%', '', '', ''],
    ['VI. KIỂM ĐỊNH CHẤT LƯỢNG CHƯƠNG TRÌNH', '', '', '', ''],
    ['Số chương trình đào tạo đạt chuẩn kiểm định', 'CTĐT', '', '', ''],
  ];

  sampleRows.forEach((rowVals, idx) => {
    const r = sheet.getRow(4 + idx);
    const isSection = rowVals[1] === '' && rowVals[2] === '' && /^[IVX]+\./.test(rowVals[0]);
    rowVals.forEach((v, ci) => {
      const cell = r.getCell(ci + 1);
      cell.value = v;
      cell.font = { name: 'Times New Roman', size: 11, bold: isSection };
      cell.border = {
        top: { style: 'thin' },
        bottom: { style: 'thin' },
        left: { style: 'thin' },
        right: { style: 'thin' },
      };
    });
  });

  [46, 18, 22, 22, 18].forEach((w, i) => {
    sheet.getColumn(i + 1).width = w;
  });

  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  triggerDownload(blob, 'bieu-mau-chuan-bao-cao-sdh-hcmue.xlsx');
}

// Sanitize helper defined above exportToExcel

export async function exportVaultDatasetsToExcel(
  items: MasterDatasetRecord[]
): Promise<void> {
  if (!items || items.length === 0) return;
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Phòng Sau đại học - ĐHSP TP.HCM';
  const usedNames = new Set<string>();

  for (const item of items) {
    const sheetTitle = sanitizeExcelSheetName(
      items.length === 1 ? item.domain : `${item.domain} - ${item.title}`,
      usedNames
    );
    const sheet = workbook.addWorksheet(sheetTitle);
    const colCount = Math.max(item.columns.length, 1);

    sheet.mergeCells(1, 1, 1, colCount);
    const titleCell = sheet.getCell(1, 1);
    titleCell.value = item.title;
    titleCell.font = { name: 'Times New Roman', size: 13, bold: true, color: { argb: 'FF1E3A8A' } };
    titleCell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    sheet.getRow(1).height = 24;

    sheet.mergeCells(2, 1, 2, colCount);
    const metaCell = sheet.getCell(2, 1);
    metaCell.value = `Mảng: ${item.domain} · Năm học ${item.academicYear}${
      item.sourceNote ? ` · ${item.sourceNote}` : ''
    }`;
    metaCell.font = { name: 'Times New Roman', size: 10, italic: true, color: { argb: 'FF475569' } };
    sheet.getRow(2).height = 18;

    const headerRow = sheet.getRow(4);
    headerRow.height = 26;
    item.columns.forEach((col, ci) => {
      const c = headerRow.getCell(ci + 1);
      c.value = col.label;
      c.font = { name: 'Times New Roman', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      c.border = {
        top: { style: 'thin' },
        bottom: { style: 'thin' },
        left: { style: 'thin' },
        right: { style: 'thin' },
      };
    });

    item.rows.forEach((r, ri) => {
      const row = sheet.getRow(5 + ri);
      item.columns.forEach((col, ci) => {
        const cell = row.getCell(ci + 1);
        const raw = r.cells[col.id]?.value ?? '';
        cell.value = toExcelScalarValue(raw, col.isNumeric);
        cell.font = { name: 'Times New Roman', size: 11 };
        cell.alignment = {
          horizontal: col.isNumeric ? 'right' : 'left',
          vertical: 'middle',
          wrapText: true,
        };
        cell.border = {
          top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        };
      });
    });

    item.columns.forEach((col, ci) => {
      const maxLen = Math.max(
        col.label.length,
        ...item.rows.slice(0, 40).map((r) => String(r.cells[col.id]?.value || '').length)
      );
      sheet.getColumn(ci + 1).width = Math.min(Math.max(maxLen + 4, 12), 42);
    });
  }

  const slugBase =
    items.length === 1
      ? items[0].title
          .normalize('NFD')
          .replace(/[\u0300-\u036f]/g, '')
          .replace(/đ/g, 'd')
          .replace(/Đ/g, 'D')
          .replace(/[^a-zA-Z0-9]+/g, '-')
          .replace(/^-+|-+$/g, '')
          .toLowerCase()
          .slice(0, 50)
      : `kho-du-lieu-tong-${items.length}-bo`;

  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  triggerDownload(blob, `${slugBase || 'kho-du-lieu-tong'}.xlsx`);
}

export async function exportNarrativeReportToWord(
  report: ReportRecord,
  mode: ExportMode = 'official',
  options?: { includeAppendix?: boolean }
): Promise<void> {
  const narr = report.narrativeReport;
  if (!narr) {
    await exportToWord(report, mode);
    return;
  }

  const fontStyle = 'Times New Roman';
  const baseSize = 26; // 13pt
  const tableSize = 24; // 12pt
  const noBorder = {
    top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
    bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
    left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
    right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  };
  const thinBorder = {
    top: { style: BorderStyle.SINGLE, size: 4, color: '334155' },
    bottom: { style: BorderStyle.SINGLE, size: 4, color: '334155' },
    left: { style: BorderStyle.SINGLE, size: 4, color: '334155' },
    right: { style: BorderStyle.SINGLE, size: 4, color: '334155' },
  };

  const proseChildren: Array<Paragraph | Table> = [];

  // 1. Header quốc hiệu tiêu ngữ chuẩn ĐHSP TP.HCM
  proseChildren.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              width: { size: 45, type: WidthType.PERCENTAGE },
              borders: noBorder,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    new TextRun({
                      text: 'TRƯỜNG ĐẠI HỌC SƯ PHẠM',
                      font: fontStyle,
                      size: 24,
                    }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    new TextRun({
                      text: 'THÀNH PHỐ HỒ CHÍ MINH',
                      font: fontStyle,
                      size: 24,
                    }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    new TextRun({
                      text: 'PHÒNG SAU ĐẠI HỌC',
                      font: fontStyle,
                      size: 24,
                      bold: true,
                      underline: {},
                    }),
                  ],
                }),
              ],
            }),
            new TableCell({
              width: { size: 55, type: WidthType.PERCENTAGE },
              borders: noBorder,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    new TextRun({
                      text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM',
                      font: fontStyle,
                      size: 24,
                      bold: true,
                    }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    new TextRun({
                      text: 'Độc lập - Tự do - Hạnh phúc',
                      font: fontStyle,
                      size: 26,
                      bold: true,
                      underline: {},
                    }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 120 },
                  children: [
                    new TextRun({
                      text: narr.dateLine || getVietnameseFormalDateLine(),
                      font: fontStyle,
                      size: 24,
                      italics: true,
                    }),
                  ],
                }),
              ],
            }),
          ],
        }),
      ],
    })
  );

  // 2. Title
  proseChildren.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 260, after: 40 },
      children: [new TextRun({ text: 'BÁO CÁO', font: fontStyle, size: 28, bold: true })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 200 },
      children: [
        new TextRun({
          text: narr.documentTitle || report.title,
          font: fontStyle,
          size: 28,
          bold: true,
        }),
      ],
    })
  );

  // 3. Preamble
  for (const p of narr.preambleParagraphs) {
    if (!p.trim()) continue;
    proseChildren.push(
      new Paragraph({
        alignment: AlignmentType.JUSTIFIED,
        indent: { firstLine: 560 },
        spacing: { after: 120, line: 276 },
        children: [new TextRun({ text: p.trim(), font: fontStyle, size: baseSize })],
      })
    );
  }

  // 4. Phần 1
  proseChildren.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 200, after: 40 },
      children: [new TextRun({ text: 'Phần 1', font: fontStyle, size: 28, bold: true })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 160 },
      children: [
        new TextRun({
          text: `KẾT QUẢ THỰC HIỆN NHIỆM VỤ NĂM ${narr.baseYear}`,
          font: fontStyle,
          size: 28,
          bold: true,
        }),
      ],
    }),
    new Paragraph({
      spacing: { before: 80, after: 100 },
      children: [new TextRun({ text: 'I. KẾT QUẢ ĐẠT ĐƯỢC', font: fontStyle, size: baseSize, bold: true })],
    })
  );

  if (narr.part1ComplianceHeading) {
    proseChildren.push(
      new Paragraph({
        indent: { firstLine: 420 },
        spacing: { before: 80, after: 80 },
        children: [
          new TextRun({ text: narr.part1ComplianceHeading, font: fontStyle, size: baseSize, bold: true }),
        ],
      })
    );
  }
  for (const b of narr.part1ComplianceBullets) {
    if (!b.trim()) continue;
    proseChildren.push(
      new Paragraph({
        alignment: AlignmentType.JUSTIFIED,
        indent: { firstLine: 420 },
        spacing: { after: 80, line: 276 },
        children: [
          new TextRun({
            text: /^[-+•]/.test(b.trim()) ? b.trim() : `- ${b.trim()}`,
            font: fontStyle,
            size: baseSize,
          }),
        ],
      })
    );
  }

  proseChildren.push(
    new Paragraph({
      indent: { firstLine: 420 },
      spacing: { before: 120, after: 80 },
      children: [
        new TextRun({
          text: `2. Kết quả thực hiện nhiệm vụ công tác năm ${narr.baseYear}`,
          font: fontStyle,
          size: baseSize,
          bold: true,
        }),
      ],
    })
  );

  for (const sec of narr.part1ResultsSections) {
    proseChildren.push(
      new Paragraph({
        indent: { firstLine: 420 },
        spacing: { before: 100, after: 60 },
        children: [
          new TextRun({
            text: sec.heading,
            font: fontStyle,
            size: baseSize,
            bold: true,
            color: '1E3A8A',
          }),
        ],
      })
    );
    for (const para of sec.paragraphs) {
      if (!para.trim()) continue;
      proseChildren.push(
        new Paragraph({
          alignment: AlignmentType.JUSTIFIED,
          indent: { firstLine: 420 },
          spacing: { after: 80, line: 276 },
          children: [new TextRun({ text: para.trim(), font: fontStyle, size: baseSize })],
        })
      );
    }
  }

  if (narr.part1ContributionsHeading && narr.part1ContributionsBullets.length > 0) {
    proseChildren.push(
      new Paragraph({
        indent: { firstLine: 420 },
        spacing: { before: 120, after: 80 },
        children: [
          new TextRun({ text: narr.part1ContributionsHeading, font: fontStyle, size: baseSize, bold: true }),
        ],
      })
    );
    for (const b of narr.part1ContributionsBullets) {
      if (!b.trim()) continue;
      proseChildren.push(
        new Paragraph({
          alignment: AlignmentType.JUSTIFIED,
          indent: { firstLine: 420 },
          spacing: { after: 80, line: 276 },
          children: [
            new TextRun({
              text: /^[-+*•]/.test(b.trim()) ? b.trim() : `- ${b.trim()}`,
              font: fontStyle,
              size: baseSize,
            }),
          ],
        })
      );
    }
  }

  if (narr.part1Highlights.length > 0) {
    proseChildren.push(
      new Paragraph({
        indent: { firstLine: 420 },
        spacing: { before: 140, after: 100 },
        children: [
          new TextRun({
            text: `4. Các hoạt động, số liệu nổi bật của đơn vị thực hiện trong năm ${narr.baseYear}`,
            font: fontStyle,
            size: baseSize,
            bold: true,
          }),
        ],
      })
    );

    const hlRows: TableRow[] = [
      new TableRow({
        tableHeader: true,
        children: [
          new TableCell({
            width: { size: 10, type: WidthType.PERCENTAGE },
            borders: thinBorder,
            shading: { type: ShadingType.CLEAR, fill: 'F1F5F9' },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [new TextRun({ text: 'TT', font: fontStyle, size: tableSize, bold: true })],
              }),
            ],
          }),
          new TableCell({
            width: { size: 42, type: WidthType.PERCENTAGE },
            borders: thinBorder,
            shading: { type: ShadingType.CLEAR, fill: 'F1F5F9' },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [new TextRun({ text: 'Hoạt động', font: fontStyle, size: tableSize, bold: true })],
              }),
            ],
          }),
          new TableCell({
            width: { size: 48, type: WidthType.PERCENTAGE },
            borders: thinBorder,
            shading: { type: ShadingType.CLEAR, fill: 'F1F5F9' },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [new TextRun({ text: 'Số liệu', font: fontStyle, size: tableSize, bold: true })],
              }),
            ],
          }),
        ],
      }),
      ...narr.part1Highlights.map(
        (h, idx) =>
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                borders: thinBorder,
                children: [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [new TextRun({ text: h.tt || String(idx + 1), font: fontStyle, size: tableSize })],
                  }),
                ],
              }),
              new TableCell({
                borders: thinBorder,
                children: [
                  new Paragraph({
                    children: [new TextRun({ text: h.activity, font: fontStyle, size: tableSize })],
                  }),
                ],
              }),
              new TableCell({
                borders: thinBorder,
                children: [
                  new Paragraph({
                    children: [new TextRun({ text: h.metrics, font: fontStyle, size: tableSize })],
                  }),
                ],
              }),
            ],
          })
      ),
    ];

    proseChildren.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: hlRows,
      })
    );
  }

  // II. Tồn tại, hạn chế & nguyên nhân & biện pháp khắc phục
  proseChildren.push(
    new Paragraph({
      spacing: { before: 180, after: 80 },
      children: [
        new TextRun({ text: 'II. TỒN TẠI, HẠN CHẾ VÀ NGUYÊN NHÂN', font: fontStyle, size: baseSize, bold: true }),
      ],
    })
  );

  const appendSubBullets = (title: string, items: string[]) => {
    if (!items.length) return;
    proseChildren.push(
      new Paragraph({
        indent: { firstLine: 420 },
        spacing: { before: 80, after: 60 },
        children: [new TextRun({ text: title, font: fontStyle, size: baseSize, bold: true })],
      })
    );
    for (const item of items) {
      if (!item.trim()) continue;
      proseChildren.push(
        new Paragraph({
          alignment: AlignmentType.JUSTIFIED,
          indent: { firstLine: 420 },
          spacing: { after: 80, line: 276 },
          children: [
            new TextRun({
              text: /^[-+•]/.test(item.trim()) ? item.trim() : `- ${item.trim()}`,
              font: fontStyle,
              size: baseSize,
            }),
          ],
        })
      );
    }
  };

  appendSubBullets('1. Tồn tại, hạn chế', narr.part1Limitations);
  appendSubBullets('2. Nguyên nhân của tồn tại, hạn chế', narr.part1Causes);
  appendSubBullets('3. Biện pháp khắc phục', narr.part1Remedies);

  // 5. Phần 2: Phương hướng, nhiệm vụ trọng tâm năm sau
  proseChildren.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 240, after: 40 },
      children: [new TextRun({ text: 'Phần 2', font: fontStyle, size: 28, bold: true })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 160 },
      children: [
        new TextRun({
          text: `PHƯƠNG HƯỚNG, NHIỆM VỤ TRỌNG TÂM NĂM ${narr.nextYear}`,
          font: fontStyle,
          size: 28,
          bold: true,
        }),
      ],
    }),
    new Paragraph({
      spacing: { before: 80, after: 100 },
      children: [new TextRun({ text: 'I. Phương hướng', font: fontStyle, size: baseSize, bold: true })],
    })
  );

  for (const sec of narr.part2DirectionsSections) {
    proseChildren.push(
      new Paragraph({
        indent: { firstLine: 420 },
        spacing: { before: 100, after: 60 },
        children: [
          new TextRun({
            text: sec.heading,
            font: fontStyle,
            size: baseSize,
            bold: true,
            color: '1E3A8A',
          }),
        ],
      })
    );
    for (const para of sec.paragraphs) {
      if (!para.trim()) continue;
      proseChildren.push(
        new Paragraph({
          alignment: AlignmentType.JUSTIFIED,
          indent: { firstLine: 420 },
          spacing: { after: 80, line: 276 },
          children: [new TextRun({ text: para.trim(), font: fontStyle, size: baseSize })],
        })
      );
    }
  }

  if (narr.part2KeyTasks.length > 0) {
    proseChildren.push(
      new Paragraph({
        spacing: { before: 160, after: 100 },
        children: [
          new TextRun({ text: 'II. Các nhiệm vụ trọng tâm', font: fontStyle, size: baseSize, bold: true }),
        ],
      })
    );

    const taskRows: TableRow[] = [
      new TableRow({
        tableHeader: true,
        children: [
          new TableCell({
            width: { size: 10, type: WidthType.PERCENTAGE },
            borders: thinBorder,
            shading: { type: ShadingType.CLEAR, fill: 'F1F5F9' },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [new TextRun({ text: 'TT', font: fontStyle, size: tableSize, bold: true })],
              }),
            ],
          }),
          new TableCell({
            width: { size: 68, type: WidthType.PERCENTAGE },
            borders: thinBorder,
            shading: { type: ShadingType.CLEAR, fill: 'F1F5F9' },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({ text: 'Nhiệm vụ trọng tâm và chỉ tiêu', font: fontStyle, size: tableSize, bold: true }),
                ],
              }),
            ],
          }),
          new TableCell({
            width: { size: 22, type: WidthType.PERCENTAGE },
            borders: thinBorder,
            shading: { type: ShadingType.CLEAR, fill: 'F1F5F9' },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [new TextRun({ text: 'Thời hạn hoàn thành', font: fontStyle, size: tableSize, bold: true })],
              }),
            ],
          }),
        ],
      }),
      ...narr.part2KeyTasks.map(
        (kt, idx) =>
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                borders: thinBorder,
                children: [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [new TextRun({ text: kt.tt || String(idx + 1), font: fontStyle, size: tableSize })],
                  }),
                ],
              }),
              new TableCell({
                borders: thinBorder,
                children: [
                  new Paragraph({
                    children: [new TextRun({ text: kt.taskAndTarget, font: fontStyle, size: tableSize })],
                  }),
                ],
              }),
              new TableCell({
                borders: thinBorder,
                children: [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [new TextRun({ text: kt.deadline, font: fontStyle, size: tableSize })],
                  }),
                ],
              }),
            ],
          })
      ),
    ];

    proseChildren.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: taskRows,
      })
    );
  }

  // Nơi nhận & Chữ ký Trưởng phòng Sau đại học
  proseChildren.push(new Paragraph({ spacing: { before: 260 }, children: [] }));
  proseChildren.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              width: { size: 50, type: WidthType.PERCENTAGE },
              borders: noBorder,
              children: [
                new Paragraph({
                  children: [
                    new TextRun({ text: 'Nơi nhận:', font: fontStyle, size: 24, bold: true, italics: true }),
                  ],
                }),
                new Paragraph({
                  children: [new TextRun({ text: '- Ban Giám hiệu (để b/c);', font: fontStyle, size: 22 })],
                }),
                new Paragraph({
                  children: [new TextRun({ text: '- Phòng TC-HC, Công đoàn Trường;', font: fontStyle, size: 22 })],
                }),
                new Paragraph({
                  children: [new TextRun({ text: '- Lưu: SĐH.', font: fontStyle, size: 22 })],
                }),
              ],
            }),
            new TableCell({
              width: { size: 50, type: WidthType.PERCENTAGE },
              borders: noBorder,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    new TextRun({ text: 'TRƯỞNG PHÒNG SAU ĐẠI HỌC', font: fontStyle, size: baseSize, bold: true }),
                  ],
                }),
                new Paragraph({
                  spacing: { before: 560 },
                  alignment: AlignmentType.CENTER,
                  children: [new TextRun({ text: '(Ký, ghi rõ họ tên)', font: fontStyle, size: 22, italics: true })],
                }),
              ],
            }),
          ],
        }),
      ],
    })
  );

  // Appendix section (Phụ lục số liệu chi tiết)
  const includeAppendix = options?.includeAppendix !== false;
  const sheetPayloads =
    report.sheets && report.sheets.length > 0
      ? report.sheets
      : [{ sheetName: report.title, columns: report.columns, rows: report.rows }];
  const hasAnyTableRows =
    includeAppendix &&
    sheetPayloads.some((sp) => sp.columns.length > 0 && sp.rows.length > 0);
  const maxAppendixCols = Math.max(1, ...sheetPayloads.map((sp) => sp.columns.length));
  const appendixLandscape = maxAppendixCols >= 5;

  const appendixChildren: Array<Paragraph | Table> = [];
  if (hasAnyTableRows) {
    sheetPayloads.forEach((sp, spIdx) => {
      if (sp.columns.length === 0 || sp.rows.length === 0) return;
      appendixChildren.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: spIdx === 0 ? 40 : 280, after: 80 },
          children: [
            new TextRun({
              text: `Phụ lục ${spIdx + 1}`,
              font: fontStyle,
              size: 26,
              bold: true,
              color: 'B91C1C',
            }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 140 },
          children: [
            new TextRun({
              text: (sp.sheetName || report.title).toUpperCase(),
              font: fontStyle,
              size: 26,
              bold: true,
            }),
          ],
        })
      );

      const headerRow = new TableRow({
        tableHeader: true,
        children: sp.columns.map(
          (col) =>
            new TableCell({
              borders: thinBorder,
              shading: { type: ShadingType.CLEAR, fill: 'F1F5F9' },
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    new TextRun({ text: col.label, font: fontStyle, size: tableSize, bold: true }),
                  ],
                }),
              ],
            })
        ),
      });

      const tableRows: TableRow[] = [headerRow];
      const grouped = groupRowsBySection(sp.rows);
      for (const group of grouped) {
        if (grouped.length > 1) {
          tableRows.push(
            new TableRow({
              cantSplit: true,
              children: [
                new TableCell({
                  columnSpan: sp.columns.length,
                  borders: thinBorder,
                  shading: { type: ShadingType.CLEAR, fill: 'F8FAFC' },
                  children: [
                    new Paragraph({
                      children: [
                        new TextRun({
                          text: group.section,
                          font: fontStyle,
                          size: tableSize,
                          bold: true,
                        }),
                      ],
                    }),
                  ],
                }),
              ],
            })
          );
        }
        for (const r of group.items) {
          const isTotalRow = /tổng\s*(cộng)?/i.test(
            Object.values(r.cells)
              .map((c) => c.value)
              .join(' ')
          );
          tableRows.push(
            new TableRow({
              cantSplit: true,
              children: sp.columns.map((col) => {
                const cell = r.cells[col.id] || { value: '', status: 'matched' as CellStatus };
                const align =
                  col.align === 'right'
                    ? AlignmentType.RIGHT
                    : col.align === 'center'
                      ? AlignmentType.CENTER
                      : AlignmentType.LEFT;
                return new TableCell({
                  borders: thinBorder,
                  children: [
                    new Paragraph({
                      alignment: align,
                      children: [
                        new TextRun({
                          text: cell.value || '',
                          font: fontStyle,
                          size: tableSize,
                          bold: isTotalRow,
                        }),
                      ],
                    }),
                  ],
                });
              }),
            })
          );
        }
      }

      appendixChildren.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: tableRows,
        })
      );
    });
  }

  const sections = [
    {
      properties: {
        page: {
          size: { orientation: PageOrientation.PORTRAIT },
          margin: { top: 900, bottom: 900, left: 1100, right: 900 },
        },
      },
      children: proseChildren,
    },
    ...(appendixChildren.length > 0
      ? [
          {
            properties: {
              page: {
                size: {
                  orientation: appendixLandscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
                },
                margin: { top: 900, bottom: 900, left: 900, right: 900 },
              },
            },
            children: appendixChildren,
          },
        ]
      : []),
  ];

  const doc = new Document({ sections });
  const blob = await Packer.toBlob(doc);
  triggerDownload(blob, makeFileSlug(report, 'official', 'docx').replace('-ban-trinh-ky.', '-bao-cao-tong-ket.'));
}

