import type {
  CellStatus,
  CustomReportPreset,
  MasterDatasetRecord,
  MasterDomain,
  ReportRecord,
  ReportRow,
  SavedReportTemplate,
  ThemeId,
} from '../types/report';
import type { SerializedTemplateBinary } from './templateStore';

const STORAGE_KEY = 'hcmue_sdh_reports_v1';
const VAULT_STORAGE_KEY = 'hcmue_sdh_master_vault_v1';
const SAVED_TEMPLATES_STORAGE_KEY = 'hcmue_sdh_saved_templates_v1';
const CUSTOM_PRESETS_STORAGE_KEY = 'hcmue_sdh_custom_presets_v1';
const THEME_STORAGE_KEY = 'hcmue_sdh_theme_v1';

export const THEME_OPTIONS: Array<{
  id: ThemeId;
  name: string;
  swatch: string;
  description: string;
}> = [
  {
    id: 'hcmue-blue',
    name: 'Xanh Sư phạm',
    swatch: '#1E3A8A',
    description: 'Trang trọng, chuẩn mực hành chính',
  },
  {
    id: 'emerald-campus',
    name: 'Xanh Ngọc dịu mắt',
    swatch: '#047857',
    description: 'Tươi mát, dễ chịu khi làm việc lâu',
  },
  {
    id: 'warm-ivory',
    name: 'Ngà Vàng ấm áp',
    swatch: '#881337',
    description: 'Nền giấy ngà dịu, tương phản ấm',
  },
  {
    id: 'indigo-plum',
    name: 'Tím Chàm thanh lịch',
    swatch: '#4338CA',
    description: 'Hiện đại, rõ nét bảng biểu',
  },
];

export function loadThemeFromStorage(): ThemeId {
  try {
    const raw = localStorage.getItem(THEME_STORAGE_KEY);
    if (
      raw === 'hcmue-blue' ||
      raw === 'emerald-campus' ||
      raw === 'warm-ivory' ||
      raw === 'indigo-plum'
    ) {
      return raw;
    }
    return 'hcmue-blue';
  } catch {
    return 'hcmue-blue';
  }
}

export function loadCustomPresetsFromStorage(): CustomReportPreset[] {
  try {
    const raw = localStorage.getItem(CUSTOM_PRESETS_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as unknown;
    return Array.isArray(parsed) ? (parsed as CustomReportPreset[]) : [];
  } catch {
    return [];
  }
}

export function saveCustomPresetsToStorage(presets: CustomReportPreset[]): void {
  try {
    localStorage.setItem(CUSTOM_PRESETS_STORAGE_KEY, JSON.stringify(presets));
  } catch (err) {
    console.warn('Could not save custom report presets:', err);
  }
}

export function saveThemeToStorage(theme: ThemeId): void {
  try {
    localStorage.setItem(THEME_STORAGE_KEY, theme);
  } catch {
    // ignore
  }
}

export function loadReportsFromStorage(): ReportRecord[] {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed as ReportRecord[];
  } catch {
    return [];
  }
}

export interface StorageSaveResult {
  ok: boolean;
  quotaExceeded: boolean;
}

export interface StorageUsageInfo {
  usedBytes: number;
  limitBytes: number;
  pct: number;
  isNearLimit: boolean;
  isLargeBackend?: boolean;
  usedLabel?: string;
  limitLabel?: string;
}

function isQuotaError(err: unknown): boolean {
  if (err instanceof DOMException) {
    return err.name === 'QuotaExceededError' || err.code === 22 || err.code === 1014;
  }
  return /quota/i.test(String(err || ''));
}

export function getStorageUsageInfo(): StorageUsageInfo {
  const limitBytes = 5 * 1024 * 1024; // ~5 MB standard browser localStorage budget
  let usedBytes = 0;
  try {
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (!k) continue;
      const v = localStorage.getItem(k) || '';
      usedBytes += (k.length + v.length) * 2;
    }
  } catch {
    usedBytes = 0;
  }
  const pct = Math.min(100, Math.round((usedBytes / limitBytes) * 100));
  return {
    usedBytes,
    limitBytes,
    pct,
    isNearLimit: pct >= 70,
  };
}

export function saveReportsToStorage(reports: ReportRecord[]): StorageSaveResult {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(reports));
    return { ok: true, quotaExceeded: false };
  } catch (err) {
    console.error('Không thể lưu vào LocalStorage:', err);
    return { ok: false, quotaExceeded: isQuotaError(err) };
  }
}

export function loadMasterVaultFromStorage(): MasterDatasetRecord[] {
  try {
    const raw = localStorage.getItem(VAULT_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed as MasterDatasetRecord[];
  } catch {
    return [];
  }
}

export function saveMasterVaultToStorage(items: MasterDatasetRecord[]): StorageSaveResult {
  try {
    localStorage.setItem(VAULT_STORAGE_KEY, JSON.stringify(items));
    return { ok: true, quotaExceeded: false };
  } catch (err) {
    console.error('Không thể lưu Kho dữ liệu tổng:', err);
    return { ok: false, quotaExceeded: isQuotaError(err) };
  }
}

export function loadSavedTemplatesFromStorage(): SavedReportTemplate[] {
  try {
    const raw = localStorage.getItem(SAVED_TEMPLATES_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed as SavedReportTemplate[];
  } catch {
    return [];
  }
}

export function saveSavedTemplatesToStorage(items: SavedReportTemplate[]): void {
  try {
    localStorage.setItem(SAVED_TEMPLATES_STORAGE_KEY, JSON.stringify(items));
  } catch (err) {
    console.error('Không thể lưu Thư viện Mẫu báo cáo:', err);
  }
}

export function detectExplicitMasterDomain(text: string): MasterDomain | null {
  const lower = text.toLowerCase();
  if (/tuyển sinh|dự tuyển|trúng tuyển|chỉ tiêu|nhập học|điểm chuẩn|tỷ lệ cạnh tranh|tỉ lệ cạnh tranh|xét tuyển/.test(lower)) {
    return 'Tuyển sinh';
  }
  if (/quy mô|tổng số học viên|người học hiện tại|đang theo học|đang học|sĩ số|hiện có/.test(lower)) {
    return 'Quy mô đào tạo';
  }
  if (/bảo vệ|đề cương|chuyên đề|luận văn|đề án|luận án|hội đồng|phản biện/.test(lower)) {
    return 'Bảo vệ';
  }
  if (/nghỉ học|bảo lưu|thôi học|xóa tên|gia hạn|rút hồ sơ|tạm dừng/.test(lower)) {
    return 'Nghỉ học';
  }
  if (/tốt nghiệp|cấp bằng|công nhận tốt nghiệp|đúng hạn|trễ hạn|ra trường/.test(lower)) {
    return 'Tốt nghiệp';
  }
  if (/đào tạo|học phần|tín chỉ|tiến độ|chương trình|ngoại ngữ|chuẩn đầu ra|kết quả học/.test(lower)) {
    return 'Đào tạo';
  }
  return null;
}

export function classifyTextToMasterDomain(text: string): MasterDomain {
  return detectExplicitMasterDomain(text) || 'Đào tạo';
}

export function isVaultIdentifierColumn(label: string): boolean {
  const clean = label.trim().toLowerCase();
  return /^(tt|stt|mã(\s+ngành|\s+chuyên\s+ngành)?|ngành(\s+đào\s+tạo)?|chuyên\s+ngành|tên\s+ngành|tên\s+chuyên\s+ngành|bậc(\s+đào\s+tạo)?|hệ(\s+đào\s+tạo)?|khối\s+ngành|đơn\s+vị|khoa)$/.test(
    clean
  ) || (/(chuyên ngành|tên ngành|ngành đào tạo)/.test(clean) && !/(tuyển|bảo vệ|tốt nghiệp|nghỉ|quy mô)/.test(clean));
}

function normalizeVietnameseMatch(s: string): string {
  return s
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

export function sheetMatchesDomainsOrText(
  sheetName: string,
  domains: MasterDomain[],
  extraHintText = ''
): boolean {
  const s = sheetName.trim().toLowerCase();
  const normS = normalizeVietnameseMatch(sheetName);
  if (!s || !normS) return false;
  // Skip obvious administrative/assignment tabs unless explicitly mentioned
  const isAdminTab = /phan cong|huong dan|ghi chu|danh muc/.test(normS);

  for (const d of domains) {
    if (d === 'Tuyển sinh' && /tuyen sinh|du tuyen|trung tuyen|nhap hoc|chi tieu/.test(normS)) {
      return true;
    }
    if (d === 'Quy mô đào tạo' && /quy mo|hoc vien|dang hoc/.test(normS)) {
      return true;
    }
    if (d === 'Đào tạo' && /dao tao|bai bao|nghien cuu|tien do|hoc phan/.test(normS) && !/quy mo/.test(normS)) {
      return true;
    }
    if (d === 'Bảo vệ' && /bao ve|luan van|luan an|de an|hoi dong/.test(normS)) {
      return true;
    }
    if (d === 'Nghỉ học' && /nghi hoc|bao luu|thoi hoc|gia han|tinh trang/.test(normS)) {
      return true;
    }
    if (d === 'Tốt nghiệp' && /tot nghiep|cap bang|tinh trang/.test(normS)) {
      return true;
    }
  }

  if (extraHintText.trim()) {
    const normHint = normalizeVietnameseMatch(extraHintText);
    if (normHint.includes(normS)) {
      return true;
    }
    if (!isAdminTab) {
      const tokens = normS
        .split(/\s+/)
        .map((t) => t.trim())
        .filter((t) => t.length >= 2 && !/^(tab|sheet|trang|bang|sdh|dh)$/.test(t));
      if (tokens.length > 0 && tokens.every((t) => normHint.includes(t))) {
        return true;
      }
    }
  }

  return false;
}

export function splitTableIntoDomainDatasets(params: {
  baseTitle: string;
  academicYear: string;
  sheetName?: string;
  columns: import('../types/report').ReportColumn[];
  rows: ReportRow[];
  sourceNote: string;
  forcedDomain?: MasterDomain | 'auto';
}): MasterDatasetRecord[] {
  const {
    baseTitle,
    academicYear,
    sheetName,
    columns,
    rows,
    sourceNote,
    forcedDomain = 'auto',
  } = params;
  const now = new Date().toISOString();

  if (rows.length === 0 || columns.length === 0) return [];

  if (forcedDomain !== 'auto') {
    return [
      {
        id: `vault_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        domain: forcedDomain,
        title: sheetName ? `${baseTitle} — ${sheetName}` : baseTitle,
        academicYear,
        updatedAt: now,
        columns,
        rows,
        sourceNote,
      },
    ];
  }

  const identifierCols = columns.filter((c) => isVaultIdentifierColumn(c.label));
  const metricCols = columns.filter((c) => !isVaultIdentifierColumn(c.label));

  // 1) Try splitting by column topics (e.g. sheet has Tuyển sinh columns + Đào tạo columns + Tốt nghiệp columns)
  const colsByDomain = new Map<MasterDomain, import('../types/report').ReportColumn[]>();
  const genericCols: import('../types/report').ReportColumn[] = [];

  for (const col of metricCols) {
    const colDomain = detectExplicitMasterDomain(col.label);
    if (colDomain) {
      if (!colsByDomain.has(colDomain)) colsByDomain.set(colDomain, []);
      colsByDomain.get(colDomain)!.push(col);
    } else {
      genericCols.push(col);
    }
  }

  if (colsByDomain.size >= 2) {
    const entries = Array.from(colsByDomain.entries());
    return entries.map(([domain, domainCols], idx) => {
      const selectedCols = [...identifierCols, ...domainCols];
      const allowedIds = new Set(selectedCols.map((c) => c.id));
      const trimmedRows: ReportRow[] = rows.map((r) => {
        const nextCells: ReportRow['cells'] = {};
        for (const [cid, cell] of Object.entries(r.cells)) {
          if (allowedIds.has(cid)) {
            nextCells[cid] = cell;
          }
        }
        return {
          ...r,
          cells: nextCells,
        };
      });
      return {
        id: `vault_${Date.now()}_${idx}_${Math.random().toString(36).slice(2, 6)}`,
        domain,
        title: sheetName ? `${baseTitle} (${sheetName}) — ${domain}` : `${baseTitle} — ${domain}`,
        academicYear,
        updatedAt: now,
        columns: selectedCols,
        rows: trimmedRows,
        sourceNote,
      };
    });
  }

  // 2) If columns didn't split across >= 2 domains, check explicit domain from sheetName / single detected column / title
  const sheetOrColDomain =
    (sheetName ? detectExplicitMasterDomain(sheetName) : null) ||
    (colsByDomain.size === 1 ? Array.from(colsByDomain.keys())[0] : null);

  if (sheetOrColDomain) {
    return [
      {
        id: `vault_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        domain: sheetOrColDomain,
        title: sheetName ? `${baseTitle} — ${sheetName}` : `${baseTitle} — ${sheetOrColDomain}`,
        academicYear,
        updatedAt: now,
        columns,
        rows,
        sourceNote,
      },
    ];
  }

  // 3) Fallback: group rows by section / sheet / title
  const grouped = new Map<MasterDomain, ReportRow[]>();
  for (const row of rows) {
    const detected = classifyTextToMasterDomain(
      `${sheetName || row.sheetName || ''} ${row.section} ${baseTitle} ${genericCols.map((c) => c.label).join(' ')}`
    );
    if (!grouped.has(detected)) grouped.set(detected, []);
    grouped.get(detected)!.push(row);
  }

  const entries = Array.from(grouped.entries());
  return entries.map(([d, domainRows], idx) => ({
    id: `vault_${Date.now()}_${idx}_${Math.random().toString(36).slice(2, 6)}`,
    domain: d,
    title:
      entries.length > 1
        ? `${baseTitle}${sheetName ? ` (${sheetName})` : ''} — ${d}`
        : sheetName
          ? `${baseTitle} — ${sheetName}`
          : baseTitle,
    academicYear,
    updatedAt: now,
    columns,
    rows: domainRows,
    sourceNote,
  }));
}

export function getRowPrimaryStatus(row: ReportRow): CellStatus {
  const statuses = Object.values(row.cells).map((c) => c.status);
  if (statuses.includes('conflict')) return 'conflict';
  if (statuses.includes('synthesized')) return 'synthesized';
  if (statuses.includes('missing')) return 'missing';
  return 'matched';
}

export function rowMatchesFilter(
  row: ReportRow,
  filter: 'all' | 'synthesized' | 'conflict' | 'missing'
): boolean {
  if (filter === 'all') return true;
  const statuses = Object.values(row.cells).map((c) => c.status);
  return statuses.includes(filter);
}

export function computeReportStats(report: ReportRecord): {
  totalRows: number;
  matchedRows: number;
  synthesizedRows: number;
  conflictRows: number;
  missingRows: number;
} {
  let matchedRows = 0;
  let synthesizedRows = 0;
  let conflictRows = 0;
  let missingRows = 0;

  for (const row of report.rows) {
    const statuses = Object.values(row.cells).map((c) => c.status);
    if (statuses.includes('conflict')) {
      conflictRows += 1;
    } else if (statuses.includes('synthesized')) {
      synthesizedRows += 1;
    } else if (statuses.includes('missing')) {
      missingRows += 1;
    } else {
      matchedRows += 1;
    }
  }

  return {
    totalRows: report.rows.length,
    matchedRows,
    synthesizedRows,
    conflictRows,
    missingRows,
  };
}

export function formatVietnameseDateTime(iso: string): string {
  try {
    const date = new Date(iso);
    return new Intl.DateTimeFormat('vi-VN', {
      day: '2-digit',
      month: '2-digit',
      year: 'numeric',
      hour: '2-digit',
      minute: '2-digit',
    }).format(date);
  } catch {
    return iso;
  }
}

export function getVietnameseFormalDateLine(): string {
  const now = new Date();
  const day = String(now.getDate()).padStart(2, '0');
  const month = String(now.getMonth() + 1).padStart(2, '0');
  const year = now.getFullYear();
  return `Thành phố Hồ Chí Minh, ngày ${day} tháng ${month} năm ${year}`;
}

export function exportBackupJson(
  reports: ReportRecord[],
  masterVault: MasterDatasetRecord[] = [],
  templates: SerializedTemplateBinary[] = [],
  savedTemplates: SavedReportTemplate[] = [],
  savedTemplateBinaries: SerializedTemplateBinary[] = []
): void {
  const payload = {
    app: 'HCMUE-SDH-Report-Synthesizer',
    version: 4,
    exportedAt: new Date().toISOString(),
    reports,
    masterVault,
    templates,
    savedTemplates,
    savedTemplateBinaries,
  };
  const blob = new Blob([JSON.stringify(payload, null, 2)], {
    type: 'application/json;charset=utf-8',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const dateSlug = new Date().toISOString().slice(0, 10);
  a.href = url;
  a.download = `sao-luu-bao-cao-sdh-hcmue-${dateSlug}.json`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export function parseImportedBackupJson(jsonText: string): {
  reports: ReportRecord[];
  masterVault: MasterDatasetRecord[];
  templates: SerializedTemplateBinary[];
  savedTemplates: SavedReportTemplate[];
  savedTemplateBinaries: SerializedTemplateBinary[];
} {
  const parsed = JSON.parse(jsonText);
  const rawReports = Array.isArray(parsed) ? parsed : parsed?.reports;
  const rawVault = Array.isArray(parsed?.masterVault) ? parsed.masterVault : [];
  const rawTemplates = Array.isArray(parsed?.templates) ? parsed.templates : [];
  const rawSavedTemplates = Array.isArray(parsed?.savedTemplates)
    ? parsed.savedTemplates
    : [];
  const rawSavedTemplateBinaries = Array.isArray(parsed?.savedTemplateBinaries)
    ? parsed.savedTemplateBinaries
    : [];
  if (!Array.isArray(rawReports)) {
    throw new Error('Tệp JSON không đúng định dạng sao lưu báo cáo.');
  }
  const reports = rawReports.filter(
    (item): item is ReportRecord =>
      Boolean(
        item &&
          typeof item.id === 'string' &&
          typeof item.title === 'string' &&
          Array.isArray(item.rows)
      )
  );
  const masterVault = rawVault.filter(
    (item: unknown): item is MasterDatasetRecord =>
      Boolean(
        item &&
          typeof (item as MasterDatasetRecord).id === 'string' &&
          typeof (item as MasterDatasetRecord).domain === 'string' &&
          Array.isArray((item as MasterDatasetRecord).rows)
      )
  );
  const templates = rawTemplates.filter(
    (item: unknown): item is SerializedTemplateBinary =>
      Boolean(
        item &&
          typeof (item as SerializedTemplateBinary).reportId === 'string' &&
          typeof (item as SerializedTemplateBinary).fileName === 'string' &&
          typeof (item as SerializedTemplateBinary).base64 === 'string'
      )
  );
  const savedTemplates = rawSavedTemplates.filter(
    (item: unknown): item is SavedReportTemplate =>
      Boolean(
        item &&
          typeof (item as SavedReportTemplate).id === 'string' &&
          typeof (item as SavedReportTemplate).name === 'string' &&
          typeof (item as SavedReportTemplate).fileName === 'string'
      )
  );
  const savedTemplateBinaries = rawSavedTemplateBinaries.filter(
    (item: unknown): item is SerializedTemplateBinary =>
      Boolean(
        item &&
          typeof (item as SerializedTemplateBinary).reportId === 'string' &&
          typeof (item as SerializedTemplateBinary).fileName === 'string' &&
          typeof (item as SerializedTemplateBinary).base64 === 'string'
      )
  );
  return {
    reports,
    masterVault,
    templates,
    savedTemplates,
    savedTemplateBinaries,
  };
}
