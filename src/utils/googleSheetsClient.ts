import type {
  MasterDatasetRecord,
  MasterDomain,
  ReportColumn,
  ReportRow,
} from '../types/report';
import {
  detectExplicitMasterDomain,
  splitTableIntoDomainDatasets,
} from './storage';

export class GoogleSheetsApiError extends Error {
  status: number;
  constructor(status: number, message: string) {
    super(message);
    this.name = 'GoogleSheetsApiError';
    this.status = status;
  }
}

export interface GoogleSheetTabMeta {
  sheetId: number;
  title: string;
  index: number;
  rowCount: number;
  columnCount: number;
  hidden?: boolean;
  isLikelySensitive: boolean;
  suggestedDomain: MasterDomain | 'auto';
}

export interface GoogleSpreadsheetMetaResult {
  spreadsheetId: string;
  title: string;
  urlGid?: number;
  tabs: GoogleSheetTabMeta[];
}

export interface SelectedGoogleSheetTabInput {
  title: string;
  domain: MasterDomain | 'auto';
}

interface SheetsApiSheetItem {
  properties?: {
    sheetId?: number;
    title?: string;
    index?: number;
    hidden?: boolean;
    gridProperties?: {
      rowCount?: number;
      columnCount?: number;
    };
  };
}

interface SheetsApiSpreadsheetResponse {
  spreadsheetId?: string;
  properties?: {
    title?: string;
  };
  sheets?: SheetsApiSheetItem[];
}

interface SheetsApiValueRange {
  range?: string;
  values?: unknown[][];
}

interface SheetsApiBatchGetResponse {
  spreadsheetId?: string;
  valueRanges?: SheetsApiValueRange[];
}

const SENSITIVE_TAB_PATTERN =
  /(username|staffaccount|staff_account|account|password|passwd|mat_khau|matkhau|tai_khoan|taikhoan|otp|token|secret|credential|auth|email_gv|chatbot|cache|log|system|config|user_role)/i;

export function extractGoogleSpreadsheetInfo(rawInput: string): {
  spreadsheetId: string;
  gid?: number;
} {
  const input = String(rawInput || '').trim();
  if (!input) {
    throw new Error('Thầy vui lòng dán đường dẫn Google Sheets hoặc mã tệp.');
  }

  const gidMatch = input.match(/[#&?]gid=(\d+)/i);
  const gid = gidMatch?.[1] ? Number(gidMatch[1]) : undefined;

  const urlMatch = input.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]{12,})/);
  if (urlMatch?.[1]) {
    return { spreadsheetId: urlMatch[1], gid };
  }

  const bareMatch = input.match(/^([a-zA-Z0-9_-]{15,})$/);
  if (bareMatch?.[1]) {
    return { spreadsheetId: bareMatch[1], gid };
  }

  throw new Error(
    'Không nhận diện được đường dẫn Google Sheets. Thầy vui lòng copy link có dạng https://docs.google.com/spreadsheets/d/.../edit.'
  );
}

function translateSheetsApiError(status: number, fallbackMessage: string): GoogleSheetsApiError {
  if (status === 401) {
    return new GoogleSheetsApiError(
      401,
      'Phiên kết nối Google Sheets đã hết hạn. Thầy vui lòng bấm "Đăng nhập tài khoản Google" để kết nối lại.'
    );
  }
  if (status === 403) {
    return new GoogleSheetsApiError(
      403,
      'Tài khoản Google hiện tại chưa có quyền xem file Google Sheet này (hoặc chưa bật quyền chỉ-đọc Google Sheets). Thầy vui lòng bấm "Đổi tài khoản / Cấp lại quyền".'
    );
  }
  if (status === 404) {
    return new Error(
      'Không tìm thấy Google Sheets theo đường dẫn này. Thầy vui lòng kiểm tra lại đường link.'
    ) as GoogleSheetsApiError;
  }
  return new GoogleSheetsApiError(
    status,
    fallbackMessage || `Không thể đọc Google Sheets (mã lỗi ${status}).`
  );
}

export async function fetchGoogleSpreadsheetMetadata(
  spreadsheetIdOrUrl: string,
  accessToken: string
): Promise<GoogleSpreadsheetMetaResult> {
  const { spreadsheetId, gid } = extractGoogleSpreadsheetInfo(spreadsheetIdOrUrl);
  const safeId = encodeURIComponent(spreadsheetId);
  const url =
    `https://sheets.googleapis.com/v4/spreadsheets/${safeId}` +
    `?fields=spreadsheetId,properties.title,sheets.properties(sheetId,title,index,hidden,gridProperties(rowCount,columnCount))`;

  const res = await fetch(url, {
    method: 'GET',
    headers: { Authorization: `Bearer ${accessToken}` },
  });

  if (!res.ok) {
    let msg = '';
    try {
      const json = (await res.json()) as { error?: { message?: string } };
      msg = json.error?.message || '';
    } catch {
      msg = '';
    }
    throw translateSheetsApiError(res.status, msg);
  }

  const data = (await res.json()) as SheetsApiSpreadsheetResponse;
  const title = data.properties?.title?.trim() || `Google Sheet ${spreadsheetId.slice(0, 8)}`;

  const tabs: GoogleSheetTabMeta[] = (data.sheets || []).map((item, idx) => {
    const p = item.properties || {};
    const tabTitle = (p.title || `Sheet${idx + 1}`).trim();
    const normTitle = tabTitle
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd');
    const isLikelySensitive = SENSITIVE_TAB_PATTERN.test(normTitle);
    const suggestedDomain = detectExplicitMasterDomain(tabTitle) || 'auto';

    return {
      sheetId: typeof p.sheetId === 'number' ? p.sheetId : idx,
      title: tabTitle,
      index: typeof p.index === 'number' ? p.index : idx,
      rowCount: p.gridProperties?.rowCount ?? 0,
      columnCount: p.gridProperties?.columnCount ?? 0,
      hidden: Boolean(p.hidden),
      isLikelySensitive,
      suggestedDomain,
    };
  });

  return {
    spreadsheetId,
    title,
    urlGid: gid,
    tabs,
  };
}

function escapeSheetRangeName(sheetTitle: string): string {
  const escaped = sheetTitle.replace(/'/g, "''");
  return `'${escaped}'`;
}

function detectHeaderRowIndex(rows: string[][]): number {
  const scanLimit = Math.min(rows.length, 10);
  let bestIdx = 0;
  let bestScore = -1;

  for (let i = 0; i < scanLimit; i++) {
    const row = rows[i] || [];
    const nonEmpty = row.map((c) => c.trim()).filter(Boolean);
    if (nonEmpty.length === 0) continue;

    const textCells = nonEmpty.filter((v) => !/^[\d.,\-\s/%()]+$/.test(v)).length;
    const score = textCells * 3 + nonEmpty.length;
    if (score > bestScore) {
      bestScore = score;
      bestIdx = i;
    }
  }
  return bestIdx;
}

function isNumericText(val: string): boolean {
  const trimmed = val.trim();
  if (!trimmed) return false;
  return /^-?\d{1,3}([.,]\d{3})*([.,]\d+)?%?$/.test(trimmed) || /^-?\d+([.,]\d+)?%?$/.test(trimmed);
}

function sheetValuesToColumnsAndRows(
  sheetTitle: string,
  rawValues: unknown[][]
): { columns: ReportColumn[]; rows: ReportRow[] } {
  const normalizedGrid: string[][] = rawValues
    .map((r) => (Array.isArray(r) ? r.map((cell) => String(cell ?? '').trim()) : []))
    .filter((r) => r.some(Boolean));

  if (normalizedGrid.length === 0) {
    return { columns: [], rows: [] };
  }

  const headerIdx = detectHeaderRowIndex(normalizedGrid);
  const rawHeaderRow = normalizedGrid[headerIdx] || [];
  const dataGrid = normalizedGrid.slice(headerIdx + 1);

  const maxCols = Math.max(
    rawHeaderRow.length,
    ...dataGrid.slice(0, 50).map((r) => r.length)
  );
  if (maxCols === 0) {
    return { columns: [], rows: [] };
  }

  // Keep only columns that have a header or at least one non-empty value in data
  const activeColIndices: number[] = [];
  for (let c = 0; c < maxCols; c++) {
    const hasHeader = Boolean(rawHeaderRow[c]?.trim());
    const hasValue = dataGrid.some((r) => Boolean(r[c]?.trim()));
    if (hasHeader || hasValue) {
      activeColIndices.push(c);
    }
  }
  if (activeColIndices.length === 0) {
    return { columns: [], rows: [] };
  }

  const usedLabels = new Map<string, number>();
  const columns: ReportColumn[] = activeColIndices.map((colIndex, idx) => {
    const baseLabel = (rawHeaderRow[colIndex] || `Cột ${idx + 1}`).replace(/\s+/g, ' ').trim();
    const seen = usedLabels.get(baseLabel) ?? 0;
    usedLabels.set(baseLabel, seen + 1);
    const label = seen === 0 ? baseLabel : `${baseLabel} (${seen + 1})`;

    const sampleVals = dataGrid
      .slice(0, 30)
      .map((r) => (r[colIndex] || '').trim())
      .filter(Boolean);
    const numericCount = sampleVals.filter(isNumericText).length;
    const isNumeric = sampleVals.length > 0 && numericCount >= Math.ceil(sampleVals.length * 0.65);

    return {
      id: `col_${idx + 1}`,
      label,
      isNumeric,
      align: isNumeric ? 'right' : 'left',
    };
  });

  const rows: ReportRow[] = [];
  dataGrid.forEach((rawRow, rIdx) => {
    const cells: ReportRow['cells'] = {};
    let hasAnyCell = false;
    columns.forEach((col, cIdx) => {
      const origColIdx = activeColIndices[cIdx];
      const val = (rawRow[origColIdx] || '').trim();
      if (val) hasAnyCell = true;
      cells[col.id] = {
        value: val,
        status: val ? 'matched' : 'missing',
      };
    });
    if (!hasAnyCell) return;

    rows.push({
      id: `gs_${Date.now()}_${rIdx}_${Math.random().toString(36).slice(2, 6)}`,
      section: sheetTitle,
      sheetName: sheetTitle,
      excelRow: headerIdx + rIdx + 2,
      cells,
      reconciliationNote: '[Nạp trực tiếp từ Google Sheets]',
    });
  });

  return { columns, rows };
}

export async function fetchAndBuildGoogleSheetVaultDatasets(params: {
  spreadsheetId: string;
  spreadsheetTitle: string;
  selectedTabs: SelectedGoogleSheetTabInput[];
  academicYear: string;
  accessToken: string;
}): Promise<{
  datasets: MasterDatasetRecord[];
  emptyTabs: string[];
}> {
  const { spreadsheetId, spreadsheetTitle, selectedTabs, academicYear, accessToken } = params;
  if (selectedTabs.length === 0) {
    throw new Error('Thầy vui lòng chọn ít nhất 1 trang tính (tab) để nạp vào Kho.');
  }

  const safeId = encodeURIComponent(spreadsheetId);
  const BATCH_SIZE = 10;
  const collectedValueRanges: SheetsApiValueRange[] = [];

  for (let i = 0; i < selectedTabs.length; i += BATCH_SIZE) {
    const slice = selectedTabs.slice(i, i + BATCH_SIZE);
    const qs = slice
      .map((t) => `ranges=${encodeURIComponent(escapeSheetRangeName(t.title))}`)
      .join('&');
    const url =
      `https://sheets.googleapis.com/v4/spreadsheets/${safeId}/values:batchGet` +
      `?${qs}&majorDimension=ROWS&valueRenderOption=FORMATTED_VALUE`;

    const res = await fetch(url, {
      method: 'GET',
      headers: { Authorization: `Bearer ${accessToken}` },
    });

    if (!res.ok) {
      let msg = '';
      try {
        const json = (await res.json()) as { error?: { message?: string } };
        msg = json.error?.message || '';
      } catch {
        msg = '';
      }
      throw translateSheetsApiError(res.status, msg);
    }

    const batchData = (await res.json()) as SheetsApiBatchGetResponse;
    const ranges = batchData.valueRanges || [];
    for (let k = 0; k < slice.length; k++) {
      collectedValueRanges.push(ranges[k] || { values: [] });
    }
  }

  const datasets: MasterDatasetRecord[] = [];
  const emptyTabs: string[] = [];
  const fetchedTimeLabel = new Date().toLocaleString('vi-VN');

  for (let idx = 0; idx < selectedTabs.length; idx++) {
    const tab = selectedTabs[idx];
    const rangeObj = collectedValueRanges[idx];
    const rawValues = Array.isArray(rangeObj?.values) ? rangeObj.values : [];
    const { columns, rows } = sheetValuesToColumnsAndRows(tab.title, rawValues);

    if (columns.length === 0 || rows.length === 0) {
      emptyTabs.push(tab.title);
      continue;
    }

    const split = splitTableIntoDomainDatasets({
      baseTitle: spreadsheetTitle,
      academicYear,
      sheetName: tab.title,
      columns,
      rows,
      sourceNote: `Google Sheets: "${spreadsheetTitle}" · Tab "${tab.title}" · Cập nhật ${fetchedTimeLabel}`,
      forcedDomain: tab.domain,
    });
    datasets.push(...split);
  }

  return { datasets, emptyTabs };
}
