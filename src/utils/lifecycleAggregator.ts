import type {
  CellStatus,
  MasterDatasetRecord,
  ReportCell,
  ReportColumn,
  ReportRecord,
  ReportRow,
  ReportSheetData,
  ReportSourceMeta,
} from '../types/report';

export type LifecycleGroupBy = 'academic_year' | 'cohort';
export type LifecycleDegreeFilter = 'all' | 'thac_si' | 'tien_si';

export interface LifecycleFilterOptions {
  groupBy: LifecycleGroupBy;
  selectedMajor: string; // '__ALL__' or canonical major display name
  selectedPeriod: string; // '__ALL__' or period label
  degreeFilter: LifecycleDegreeFilter;
  selectedVaultIds?: string[];
}

export interface LifecycleRowMetrics {
  key: string;
  major: string;
  majorKey: string;
  degree: 'Thạc sĩ' | 'Tiến sĩ' | 'Chung';
  period: string;
  dangKy: number | null;
  chiTieu: number | null;
  trungTuyen: number | null;
  nhapHoc: number | null;
  baoVeDungHan: number | null;
  baoVeTreHan: number | null;
  khongBaoVe: number | null;
  sourceDatasets: string[];
  // Derived rates (null when denominator missing or 0)
  tyLeTrungTuyenDangKy: number | null;
  tyLeDatChiTuyen: number | null;
  tyLeNhapHoc: number | null;
  tyLeDungHan: number | null;
  tyLeTreHan: number | null;
  tyLeKhongBaoVe: number | null;
  defenseTotal: number | null;
  flags: string[];
}

export interface LifecyclePeriodSummary {
  period: string;
  majorCount: number;
  dangKy: number | null;
  chiTieu: number | null;
  trungTuyen: number | null;
  nhapHoc: number | null;
  baoVeDungHan: number | null;
  baoVeTreHan: number | null;
  khongBaoVe: number | null;
  tyLeDatChiTuyen: number | null;
  tyLeNhapHoc: number | null;
  tyLeDungHan: number | null;
  tyLeTreHan: number | null;
  tyLeKhongBaoVe: number | null;
}

export interface LifecycleTotals {
  dangKy: number | null;
  chiTieu: number | null;
  trungTuyen: number | null;
  nhapHoc: number | null;
  baoVeDungHan: number | null;
  baoVeTreHan: number | null;
  khongBaoVe: number | null;
  tyLeDatChiTuyen: number | null;
  tyLeNhapHoc: number | null;
  tyLeDungHan: number | null;
  tyLeTreHan: number | null;
  tyLeKhongBaoVe: number | null;
  majorCount: number;
  periodCount: number;
  rowCount: number;
}

export interface LifecycleAggregationResult {
  groupBy: LifecycleGroupBy;
  availableMajors: string[];
  availablePeriods: string[];
  rows: LifecycleRowMetrics[];
  periodSummaries: LifecyclePeriodSummary[];
  anomalies: LifecycleRowMetrics[];
  totals: LifecycleTotals;
  missingStages: string[];
  matchedDatasetCount: number;
  scannedRowCount: number;
  skippedTotalRows: number;
  usedRosterDatasets: string[];
  usedSummaryDatasets: string[];
}

const HCMUE_ABBR_MAP: Array<[RegExp, string]> = [
  [/\bll\s*&\s*ppdh\b/gi, 'ly luan va phuong phap day hoc'],
  [/\bll\s*va\s*ppdh\b/gi, 'ly luan va phuong phap day hoc'],
  [/\bqlgd\b/gi, 'quan ly giao duc'],
  [/\bgdh\b/gi, 'giao duc hoc'],
  [/\btlh\b/gi, 'tam ly hoc'],
  [/\bgdmn\b/gi, 'giao duc mam non'],
  [/\bgdth\b/gi, 'giao duc tieu hoc'],
  [/\bgdtc\b/gi, 'giao duc the chat'],
  [/\bgdqp\b/gi, 'giao duc quoc phong'],
  [/\bkhmt\b/gi, 'khoa hoc may tinh'],
  [/\bcntt\b/gi, 'cong nghe thong tin'],
  [/\bvhvn\b/gi, 'van hoc viet nam'],
  [/\bnnanh\b/gi, 'ngon ngu anh'],
  [/\bncs\b/gi, 'tien si'],
  [/\bths\b/gi, 'thac si'],
];

function stripDiacritics(input: string): string {
  return String(input || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D');
}

function normText(input: string): string {
  let s = stripDiacritics(input).toLowerCase();
  for (const [rx, repl] of HCMUE_ABBR_MAP) {
    s = s.replace(rx, repl);
  }
  return s
    .replace(/[^a-z0-9&\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function canonicalMajorKey(raw: string): string {
  const withoutCode = String(raw || '')
    .replace(/\(\s*\d{5,9}[a-z]?\s*\)/gi, '')
    .replace(/\b\d{6,9}\b/g, '')
    .replace(/^(ngành|chuyên ngành|ctđt|chương trình)\s*[:\-]?\s*/i, '')
    .replace(/^\d+[\.\)\-]\s*/, '')
    .trim();
  return normText(withoutCode);
}

function cleanMajorDisplay(raw: string): string {
  return String(raw || '')
    .replace(/^(ngành|chuyên ngành|ctđt|chương trình)\s*[:\-]?\s*/i, '')
    .replace(/^\d+[\.\)\-]\s*/, '')
    .replace(/\s+/g, ' ')
    .trim();
}

function isTotalOrSummaryRowLabel(text: string): boolean {
  const n = normText(text);
  if (!n) return true;
  if (/^(tong|tong cong|cong|tong so|toan truong|toan khoa|total|sum|trung binh|ghi chu|luu y|chu thich|stt)$/.test(n)) {
    return true;
  }
  if (/^(tong|tong cong|cong)\s+(chung|so|cong|tat ca|toan|nam|dot|thac si|tien si)/.test(n)) {
    return true;
  }
  if (/^(i|ii|iii|iv|v|vi|a|b|c|d)\s*[\.\)]?\s*(thac si|tien si|tuyen sinh|dao tao|bao ve|nghi hoc|tot nghiep)?$/.test(n)) {
    return true;
  }
  return false;
}

function parseVnNumber(raw: string | undefined): number | null {
  if (raw === undefined || raw === null) return null;
  const s = String(raw).trim();
  if (!s || s === '—' || s === '-' || s === '--' || s === 'N/A' || s === 'n/a') return null;
  if (s.includes('%')) return null; // avoid picking percentage columns as raw counts
  const cleaned = s.replace(/\s+/g, '').replace(/[^0-9.,\-]/g, '');
  if (!cleaned || cleaned === '-') return null;

  // Handle VN thousand separator (e.g. 1.250 or 12.340) vs decimal (e.g. 12,5 or 12.5)
  let normalized = cleaned;
  if (/^\-?\d{1,3}(\.\d{3})+$/.test(cleaned)) {
    normalized = cleaned.replace(/\./g, '');
  } else if (/^\-?\d{1,3}(,\d{3})+$/.test(cleaned)) {
    normalized = cleaned.replace(/,/g, '');
  } else if (cleaned.includes(',') && !cleaned.includes('.')) {
    normalized = cleaned.replace(',', '.');
  } else if (cleaned.includes(',') && cleaned.includes('.')) {
    normalized = cleaned.replace(/\./g, '').replace(',', '.');
  }

  const num = Number(normalized);
  if (!Number.isFinite(num) || num < 0) return null;
  return Math.round(num * 100) / 100;
}

function parseDateValue(raw: string | undefined): Date | null {
  if (!raw) return null;
  const s = String(raw).trim();
  if (!s) return null;
  // DD/MM/YYYY or DD-MM-YYYY
  const dmy = s.match(/\b(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})\b/);
  if (dmy) {
    const d = Number(dmy[1]);
    const m = Number(dmy[2]);
    const y = Number(dmy[3]);
    if (y >= 1990 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return new Date(y, m - 1, d);
    }
  }
  // YYYY-MM-DD
  const ymd = s.match(/\b(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})\b/);
  if (ymd) {
    const y = Number(ymd[1]);
    const m = Number(ymd[2]);
    const d = Number(ymd[3]);
    if (y >= 1990 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return new Date(y, m - 1, d);
    }
  }
  return null;
}

function inferDegreeFromText(text: string): 'Thạc sĩ' | 'Tiến sĩ' | null {
  const n = normText(text);
  if (/\b(tien si|nghien cuu sinh|luan an)\b/.test(n)) return 'Tiến sĩ';
  if (/\b(thac si|hoc vien cao hoc|luan van|de an)\b/.test(n)) return 'Thạc sĩ';
  return null;
}

function extractAcademicYear(text: string): string | null {
  const m = String(text || '').match(/\b(20\d{2})\s*[\-–\/]\s*(20\d{2})\b/);
  if (m) return `${m[1]}-${m[2]}`;
  const single = String(text || '').match(/\b(20\d{2})\b/);
  if (single) return single[1];
  return null;
}

function extractCohort(text: string): string | null {
  const s = String(text || '').trim();
  const kLong = s.match(/(?:khóa|khoa)\s*(?:tuyển sinh\s*)?(\d{1,4})/i);
  if (kLong) return `Khóa ${kLong[1]}`;
  const kShort = s.match(/\bK(\d{2,4})\b/i);
  if (kShort) return `Khóa ${kShort[1]}`;
  const yearRange = s.match(/\b(20\d{2})\s*[\-–\/]\s*(20\d{2})\b/);
  if (yearRange) return `Khóa ${yearRange[1]}-${yearRange[2]}`;
  const single = s.match(/\b(20\d{2})\b/);
  if (single) return `Khóa ${single[1]}`;
  return null;
}

function addNullable(a: number | null, b: number | null): number | null {
  if (a === null && b === null) return null;
  return (a ?? 0) + (b ?? 0);
}

function pct(num: number | null, den: number | null): number | null {
  if (num === null || den === null || den <= 0) return null;
  return Math.round((num / den) * 1000) / 10; // 1 decimal
}

type MetricField =
  | 'dangKy'
  | 'chiTieu'
  | 'trungTuyen'
  | 'nhapHoc'
  | 'baoVeDungHan'
  | 'baoVeTreHan'
  | 'khongBaoVe';

function detectMetricColumn(label: string, domain: string): MetricField | null {
  const n = normText(label);
  const d = normText(domain);
  if (!n || /ty le|phan tram|%|ghi chu|ma nganh|ten nganh|stt|nam hoc|khoa/.test(n)) {
    return null;
  }

  // Defense / non-defense specific (check before general matches!)
  if (
    /dung han/.test(n) &&
    (/bao ve|tot nghiep|hoan thanh|dat|so luong|sl|ncs|hv/.test(n) || d.includes('bao ve') || d.includes('tot nghiep'))
  ) {
    return 'baoVeDungHan';
  }
  if (/dung han/.test(n)) return 'baoVeDungHan';

  if (/(tre han|qua han|cham tien do|gia han|keo dai)/.test(n)) {
    return 'baoVeTreHan';
  }

  if (/(khong bao ve|chua bao ve|bo hoc|thoi hoc|xoa ten|rut ho so|khong dat|chua dat|ngung hoc|buoc thoi hoc|bao luu)/.test(n)) {
    return 'khongBaoVe';
  }

  // Admissions stages
  if (/(dang ky|dkdt|du thi|nop ho so|so ho so|ho so du thi|sl dk|sl dang ky|thi sinh dang ky|dk tuyen sinh)/.test(n)) {
    return 'dangKy';
  }
  if (/(chi tieu|ctts|ke hoach tuyen|so luong chi tieu)/.test(n)) {
    return 'chiTieu';
  }
  if (/(trung tuyen|sl trung tuyen|so trung tuyen|dau|dat tuyen sinh|so luong tt)/.test(n)) {
    return 'trungTuyen';
  }
  if (/(nhap hoc|thuc nhap|da nhap hoc|nhap truong|sl nhap hoc|so nhap hoc)/.test(n)) {
    return 'nhapHoc';
  }

  // Generic count column inside Nghỉ học domain
  if (d.includes('nghi hoc') && /^(so luong|sl|tong|tong so|hoc vien|ncs)$/.test(n)) {
    return 'khongBaoVe';
  }

  return null;
}

function classifyRosterDefenseStatus(text: string): 'baoVeDungHan' | 'baoVeTreHan' | 'khongBaoVe' | null {
  const n = normText(text);
  if (!n) return null;
  if (/(khong bao ve|chua bao ve|bo hoc|thoi hoc|xoa ten|rut ho so|buoc thoi hoc|khong dat|chua dat|ngung hoc|bao luu)/.test(n)) {
    return 'khongBaoVe';
  }
  if (/(tre han|qua han|gia han|keo dai|cham tien do|tre tien do|muon)/.test(n)) {
    return 'baoVeTreHan';
  }
  if (/(dung han|da bao ve|hoan thanh|da tot nghiep|dat yeu cau|bao ve thanh cong)/.test(n)) {
    return 'baoVeDungHan';
  }
  return null;
}

interface DatasetColumnMap {
  majorCol: ReportColumn | null;
  degreeCol: ReportColumn | null;
  periodCol: ReportColumn | null;
  cohortCol: ReportColumn | null;
  statusCol: ReportColumn | null;
  personIdCol: ReportColumn | null;
  expectedDateCol: ReportColumn | null;
  actualDateCol: ReportColumn | null;
  metricCols: Array<{ col: ReportColumn; field: MetricField }>;
  isRosterTable: boolean;
}

function mapDatasetColumns(ds: MasterDatasetRecord): DatasetColumnMap {
  let majorCol: ReportColumn | null = null;
  let degreeCol: ReportColumn | null = null;
  let periodCol: ReportColumn | null = null;
  let cohortCol: ReportColumn | null = null;
  let statusCol: ReportColumn | null = null;
  let personIdCol: ReportColumn | null = null;
  let expectedDateCol: ReportColumn | null = null;
  let actualDateCol: ReportColumn | null = null;
  const metricCols: Array<{ col: ReportColumn; field: MetricField }> = [];

  for (const col of ds.columns) {
    const n = normText(col.label);
    if (!majorCol && /(chuyen nganh|ten nganh|nganh dao tao|ctdt|^nganh$)/.test(n)) {
      majorCol = col;
      continue;
    }
    if (!degreeCol && /(trinh do|bac dao tao|he dao tao|^bac$)/.test(n)) {
      degreeCol = col;
      continue;
    }
    if (!cohortCol && /(khoa tuyen sinh|nien khoa|^khoa$|dot tuyen sinh|khoa hoc)/.test(n)) {
      cohortCol = col;
      continue;
    }
    if (!periodCol && /(nam hoc|nam tuyen sinh|nam bao ve|^nam$)/.test(n)) {
      periodCol = col;
      continue;
    }
    if (!statusCol && /(trang thai|tinh trang|ket qua|tien do|xep loai|phan loai|ly do)/.test(n)) {
      statusCol = col;
      continue;
    }
    if (!personIdCol && /(mssv|mshv|ma hv|ma hoc vien|ma ncs|ho va ten|ho ten|ten hoc vien|ten ncs|thi sinh)/.test(n)) {
      personIdCol = col;
      continue;
    }
    if (!expectedDateCol && /(han bao ve|ngay du kien|du kien bao ve|thoi han|han cuoi|ngay het han)/.test(n)) {
      expectedDateCol = col;
      continue;
    }
    if (!actualDateCol && /(ngay bao ve|bao ve thuc te|ngay hoan thanh|ngay tot nghiep|ngay quyet dinh)/.test(n)) {
      actualDateCol = col;
      continue;
    }

    const field = detectMetricColumn(col.label, ds.domain);
    if (field) {
      metricCols.push({ col, field });
    }
  }

  // Roster detection: has person column OR (status/date cols AND no numeric summary metric cols)
  const isRosterTable =
    Boolean(personIdCol) ||
    (metricCols.length === 0 && Boolean(statusCol || (expectedDateCol && actualDateCol)));

  return {
    majorCol,
    degreeCol,
    periodCol,
    cohortCol,
    statusCol,
    personIdCol,
    expectedDateCol,
    actualDateCol,
    metricCols,
    isRosterTable,
  };
}

function getRowCellValue(row: ReportRow, col: ReportColumn | null): string {
  if (!col) return '';
  return String(row.cells?.[col.id]?.value ?? '').trim();
}

export function formatLifecycleNumber(val: number | null | undefined): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '—';
  if (Number.isInteger(val)) return val.toLocaleString('vi-VN');
  return val.toLocaleString('vi-VN', { maximumFractionDigits: 2 });
}

export function formatLifecyclePct(val: number | null | undefined): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '—';
  return `${val.toLocaleString('vi-VN', { minimumFractionDigits: 1, maximumFractionDigits: 1 })}%`;
}

export function aggregateLifecycleFromVault(
  datasets: MasterDatasetRecord[],
  options: LifecycleFilterOptions
): LifecycleAggregationResult {
  const activeDatasets =
    options.selectedVaultIds && options.selectedVaultIds.length > 0
      ? datasets.filter((d) => options.selectedVaultIds!.includes(d.id))
      : datasets;

  const bucketMap = new Map<string, LifecycleRowMetrics>();
  const displayNameByMajorKey = new Map<string, string>();
  const allMajorsSet = new Set<string>();
  const allPeriodsSet = new Set<string>();
  const usedRosterDatasets: string[] = [];
  const usedSummaryDatasets: string[] = [];

  let scannedRowCount = 0;
  let skippedTotalRows = 0;
  let matchedDatasetCount = 0;

  const ensureBucket = (
    majorRaw: string,
    degree: 'Thạc sĩ' | 'Tiến sĩ' | 'Chung',
    periodRaw: string,
    datasetTitle: string
  ): LifecycleRowMetrics => {
    const majorKey = canonicalMajorKey(majorRaw);
    if (!displayNameByMajorKey.has(majorKey)) {
      displayNameByMajorKey.set(majorKey, cleanMajorDisplay(majorRaw));
    }
    const major = displayNameByMajorKey.get(majorKey)!;
    const period = periodRaw || 'Chưa rõ năm/khóa';
    const key = `${majorKey}||${degree}||${period}`;

    let existing = bucketMap.get(key);
    if (!existing) {
      existing = {
        key,
        major,
        majorKey,
        degree,
        period,
        dangKy: null,
        chiTieu: null,
        trungTuyen: null,
        nhapHoc: null,
        baoVeDungHan: null,
        baoVeTreHan: null,
        khongBaoVe: null,
        sourceDatasets: [],
        tyLeTrungTuyenDangKy: null,
        tyLeDatChiTuyen: null,
        tyLeNhapHoc: null,
        tyLeDungHan: null,
        tyLeTreHan: null,
        tyLeKhongBaoVe: null,
        defenseTotal: null,
        flags: [],
      };
      bucketMap.set(key, existing);
    }
    if (!existing.sourceDatasets.includes(datasetTitle)) {
      existing.sourceDatasets.push(datasetTitle);
    }
    return existing;
  };

  for (const ds of activeDatasets) {
    if (!ds.rows || ds.rows.length === 0) continue;
    const cmap = mapDatasetColumns(ds);
    const dsDegreeFallback = inferDegreeFromText(`${ds.title} ${ds.sourceNote || ''}`);
    const hasRelevantSignals =
      cmap.metricCols.length > 0 ||
      cmap.isRosterTable ||
      ['Tuyển sinh', 'Bảo vệ', 'Nghỉ học', 'Tốt nghiệp', 'Quy mô đào tạo', 'Đào tạo'].includes(
        ds.domain
      );
    if (!hasRelevantSignals) continue;

    let dsContributed = false;
    const dsDefaultPeriod =
      options.groupBy === 'cohort'
        ? extractCohort(`${ds.title} ${ds.academicYear}`) || `Khóa ${ds.academicYear || 'Chung'}`
        : extractAcademicYear(`${ds.academicYear} ${ds.title}`) || ds.academicYear || 'Chung';

    for (const row of ds.rows) {
      scannedRowCount++;
      const sectionRaw = String(row.section || '').trim();
      const majorFromCol = getRowCellValue(row, cmap.majorCol);
      const rawMajor = majorFromCol || sectionRaw;

      if (!rawMajor || isTotalOrSummaryRowLabel(rawMajor)) {
        skippedTotalRows++;
        continue;
      }

      const majorKey = canonicalMajorKey(rawMajor);
      if (!majorKey || majorKey.length < 2) {
        skippedTotalRows++;
        continue;
      }

      const degreeFromRow =
        inferDegreeFromText(getRowCellValue(row, cmap.degreeCol)) ||
        inferDegreeFromText(`${sectionRaw} ${row.reconciliationNote || ''}`) ||
        dsDegreeFallback ||
        'Chung';

      // Extract period according to groupBy ('academic_year' | 'cohort')
      const periodText =
        options.groupBy === 'cohort'
          ? getRowCellValue(row, cmap.cohortCol) ||
            extractCohort(getRowCellValue(row, cmap.periodCol)) ||
            extractCohort(`${sectionRaw} ${row.reconciliationNote || ''}`) ||
            dsDefaultPeriod
          : getRowCellValue(row, cmap.periodCol) ||
            extractAcademicYear(getRowCellValue(row, cmap.cohortCol)) ||
            extractAcademicYear(`${sectionRaw} ${ds.academicYear}`) ||
            dsDefaultPeriod;

      const normalizedPeriod =
        options.groupBy === 'cohort'
          ? extractCohort(periodText) || periodText.trim() || dsDefaultPeriod
          : extractAcademicYear(periodText) || periodText.trim() || dsDefaultPeriod;

      // Record available filters BEFORE applying user filter
      if (!displayNameByMajorKey.has(majorKey)) {
        displayNameByMajorKey.set(majorKey, cleanMajorDisplay(rawMajor));
      }
      allMajorsSet.add(displayNameByMajorKey.get(majorKey)!);
      allPeriodsSet.add(normalizedPeriod);

      // Apply filters
      if (options.degreeFilter === 'thac_si' && degreeFromRow === 'Tiến sĩ') continue;
      if (options.degreeFilter === 'tien_si' && degreeFromRow === 'Thạc sĩ') continue;
      if (
        options.selectedMajor !== '__ALL__' &&
        canonicalMajorKey(options.selectedMajor) !== majorKey
      ) {
        continue;
      }
      if (options.selectedPeriod !== '__ALL__' && options.selectedPeriod !== normalizedPeriod) {
        continue;
      }

      const bucket = ensureBucket(rawMajor, degreeFromRow, normalizedPeriod, ds.title);

      if (cmap.isRosterTable) {
        dsContributed = true;
        if (!usedRosterDatasets.includes(ds.title)) usedRosterDatasets.push(ds.title);

        const statusRaw = getRowCellValue(row, cmap.statusCol);
        const noteRaw = `${statusRaw} ${row.reconciliationNote || ''} ${sectionRaw}`;
        const expectedDate = parseDateValue(getRowCellValue(row, cmap.expectedDateCol));
        const actualDate = parseDateValue(getRowCellValue(row, cmap.actualDateCol));

        const domainNorm = normText(ds.domain);
        if (domainNorm.includes('tuyen sinh')) {
          bucket.dangKy = addNullable(bucket.dangKy, 1);
          const nStat = normText(noteRaw);
          if (/(trung tuyen|dau|nhap hoc)/.test(nStat)) {
            bucket.trungTuyen = addNullable(bucket.trungTuyen, 1);
          }
          if (/(nhap hoc|thuc nhap)/.test(nStat)) {
            bucket.nhapHoc = addNullable(bucket.nhapHoc, 1);
          }
        } else if (domainNorm.includes('nghi hoc')) {
          bucket.khongBaoVe = addNullable(bucket.khongBaoVe, 1);
        } else {
          // Defense / Graduation / Training roster
          let classified = classifyRosterDefenseStatus(noteRaw);
          if (!classified && expectedDate && actualDate) {
            classified =
              actualDate.getTime() <= expectedDate.getTime() ? 'baoVeDungHan' : 'baoVeTreHan';
          }
          if (classified) {
            bucket[classified] = addNullable(bucket[classified], 1);
          } else if (domainNorm.includes('bao ve') || domainNorm.includes('tot nghiep')) {
            bucket.baoVeDungHan = addNullable(bucket.baoVeDungHan, 1);
          }
        }
      } else if (cmap.metricCols.length > 0) {
        let rowHasAnyValue = false;
        for (const mc of cmap.metricCols) {
          const val = parseVnNumber(getRowCellValue(row, mc.col));
          if (val !== null) {
            bucket[mc.field] = addNullable(bucket[mc.field], val);
            rowHasAnyValue = true;
          }
        }
        if (rowHasAnyValue) {
          dsContributed = true;
          if (!usedSummaryDatasets.includes(ds.title)) usedSummaryDatasets.push(ds.title);
        }
      }
    }

    if (dsContributed) matchedDatasetCount++;
  }

  // Compute derived rates & anomaly flags per row
  const rows = Array.from(bucketMap.values()).map((r) => {
    const defTotal =
      r.baoVeDungHan !== null || r.baoVeTreHan !== null || r.khongBaoVe !== null
        ? (r.baoVeDungHan ?? 0) + (r.baoVeTreHan ?? 0) + (r.khongBaoVe ?? 0)
        : null;
    const baseForDefense = defTotal && defTotal > 0 ? defTotal : r.nhapHoc;

    r.defenseTotal = defTotal;
    r.tyLeTrungTuyenDangKy = pct(r.trungTuyen, r.dangKy);
    r.tyLeDatChiTuyen = pct(r.trungTuyen, r.chiTieu);
    r.tyLeNhapHoc = pct(r.nhapHoc, r.trungTuyen);
    r.tyLeDungHan = pct(r.baoVeDungHan, baseForDefense);
    r.tyLeTreHan = pct(r.baoVeTreHan, baseForDefense);
    r.tyLeKhongBaoVe = pct(r.khongBaoVe, baseForDefense);

    const flags: string[] = [];
    if (r.tyLeDatChiTuyen !== null && r.tyLeDatChiTuyen < 70) {
      flags.push(`Đạt chỉ tiêu thấp (${formatLifecyclePct(r.tyLeDatChiTuyen)})`);
    }
    if (r.tyLeNhapHoc !== null && r.tyLeNhapHoc < 75) {
      flags.push(`Rơi rụng nhập học cao (${formatLifecyclePct(r.tyLeNhapHoc)})`);
    }
    if (r.tyLeTreHan !== null && r.tyLeTreHan >= 25) {
      flags.push(`BV trễ hạn cao (${formatLifecyclePct(r.tyLeTreHan)})`);
    }
    if (r.tyLeKhongBaoVe !== null && r.tyLeKhongBaoVe >= 15) {
      flags.push(`Không BV / Nghỉ học cao (${formatLifecyclePct(r.tyLeKhongBaoVe)})`);
    }
    r.flags = flags;
    return r;
  });

  // Sort cleanly: period ascending/descending, then major A-Z
  rows.sort((a, b) => {
    const pCmp = a.period.localeCompare(b.period, 'vi', { numeric: true });
    if (pCmp !== 0) return pCmp;
    const mCmp = a.major.localeCompare(b.major, 'vi');
    if (mCmp !== 0) return mCmp;
    return a.degree.localeCompare(b.degree, 'vi');
  });

  // Period summaries
  const periodMap = new Map<string, { majors: Set<string>; sum: LifecyclePeriodSummary }>();
  for (const r of rows) {
    let entry = periodMap.get(r.period);
    if (!entry) {
      entry = {
        majors: new Set(),
        sum: {
          period: r.period,
          majorCount: 0,
          dangKy: null,
          chiTieu: null,
          trungTuyen: null,
          nhapHoc: null,
          baoVeDungHan: null,
          baoVeTreHan: null,
          khongBaoVe: null,
          tyLeDatChiTuyen: null,
          tyLeNhapHoc: null,
          tyLeDungHan: null,
          tyLeTreHan: null,
          tyLeKhongBaoVe: null,
        },
      };
      periodMap.set(r.period, entry);
    }
    entry.majors.add(r.majorKey);
    entry.sum.dangKy = addNullable(entry.sum.dangKy, r.dangKy);
    entry.sum.chiTieu = addNullable(entry.sum.chiTieu, r.chiTieu);
    entry.sum.trungTuyen = addNullable(entry.sum.trungTuyen, r.trungTuyen);
    entry.sum.nhapHoc = addNullable(entry.sum.nhapHoc, r.nhapHoc);
    entry.sum.baoVeDungHan = addNullable(entry.sum.baoVeDungHan, r.baoVeDungHan);
    entry.sum.baoVeTreHan = addNullable(entry.sum.baoVeTreHan, r.baoVeTreHan);
    entry.sum.khongBaoVe = addNullable(entry.sum.khongBaoVe, r.khongBaoVe);
  }

  const periodSummaries = Array.from(periodMap.values())
    .map(({ majors, sum }) => {
      const defTot =
        sum.baoVeDungHan !== null || sum.baoVeTreHan !== null || sum.khongBaoVe !== null
          ? (sum.baoVeDungHan ?? 0) + (sum.baoVeTreHan ?? 0) + (sum.khongBaoVe ?? 0)
          : null;
      const base = defTot && defTot > 0 ? defTot : sum.nhapHoc;
      sum.majorCount = majors.size;
      sum.tyLeDatChiTuyen = pct(sum.trungTuyen, sum.chiTieu);
      sum.tyLeNhapHoc = pct(sum.nhapHoc, sum.trungTuyen);
      sum.tyLeDungHan = pct(sum.baoVeDungHan, base);
      sum.tyLeTreHan = pct(sum.baoVeTreHan, base);
      sum.tyLeKhongBaoVe = pct(sum.khongBaoVe, base);
      return sum;
    })
    .sort((a, b) => a.period.localeCompare(b.period, 'vi', { numeric: true }));

  // Totals
  let tDK: number | null = null;
  let tCT: number | null = null;
  let tTT: number | null = null;
  let tNH: number | null = null;
  let tDH: number | null = null;
  let tTH: number | null = null;
  let tKBV: number | null = null;
  const distinctMajors = new Set<string>();
  const distinctPeriods = new Set<string>();

  for (const r of rows) {
    distinctMajors.add(r.majorKey);
    distinctPeriods.add(r.period);
    tDK = addNullable(tDK, r.dangKy);
    tCT = addNullable(tCT, r.chiTieu);
    tTT = addNullable(tTT, r.trungTuyen);
    tNH = addNullable(tNH, r.nhapHoc);
    tDH = addNullable(tDH, r.baoVeDungHan);
    tTH = addNullable(tTH, r.baoVeTreHan);
    tKBV = addNullable(tKBV, r.khongBaoVe);
  }

  const totalDef =
    tDH !== null || tTH !== null || tKBV !== null ? (tDH ?? 0) + (tTH ?? 0) + (tKBV ?? 0) : null;
  const totalBase = totalDef && totalDef > 0 ? totalDef : tNH;

  const totals: LifecycleTotals = {
    dangKy: tDK,
    chiTieu: tCT,
    trungTuyen: tTT,
    nhapHoc: tNH,
    baoVeDungHan: tDH,
    baoVeTreHan: tTH,
    khongBaoVe: tKBV,
    tyLeDatChiTuyen: pct(tTT, tCT),
    tyLeNhapHoc: pct(tNH, tTT),
    tyLeDungHan: pct(tDH, totalBase),
    tyLeTreHan: pct(tTH, totalBase),
    tyLeKhongBaoVe: pct(tKBV, totalBase),
    majorCount: distinctMajors.size,
    periodCount: distinctPeriods.size,
    rowCount: rows.length,
  };

  const missingStages: string[] = [];
  if (tDK === null) missingStages.push('Đăng ký tuyển sinh');
  if (tCT === null) missingStages.push('Chỉ tiêu');
  if (tTT === null) missingStages.push('Trúng tuyển');
  if (tNH === null) missingStages.push('Nhập học');
  if (tDH === null) missingStages.push('Bảo vệ đúng hạn');
  if (tTH === null) missingStages.push('Bảo vệ trễ hạn');
  if (tKBV === null) missingStages.push('Không bảo vệ / Nghỉ học');

  const anomalies = rows
    .filter((r) => r.flags.length > 0)
    .sort((a, b) => b.flags.length - a.flags.length);

  return {
    groupBy: options.groupBy,
    availableMajors: Array.from(allMajorsSet).sort((a, b) => a.localeCompare(b, 'vi')),
    availablePeriods: Array.from(allPeriodsSet).sort((a, b) =>
      a.localeCompare(b, 'vi', { numeric: true })
    ),
    rows,
    periodSummaries,
    anomalies,
    totals,
    missingStages,
    matchedDatasetCount,
    scannedRowCount,
    skippedTotalRows,
    usedRosterDatasets,
    usedSummaryDatasets,
  };
}

function makeCell(value: string, status: CellStatus, note?: string): ReportCell {
  return { value, status, note };
}

function numCell(val: number | null, status: CellStatus = 'synthesized'): ReportCell {
  if (val === null) return makeCell('—', 'missing', 'Chưa có dữ liệu trong Kho Tổng');
  return makeCell(formatLifecycleNumber(val), status);
}

function pctCell(
  val: number | null,
  isAlert: boolean
): ReportCell {
  if (val === null) return makeCell('—', 'missing');
  return makeCell(formatLifecyclePct(val), isAlert ? 'conflict' : 'synthesized');
}

export function buildLifecycleReportRecord(params: {
  agg: LifecycleAggregationResult;
  title: string;
  selectedMajor: string;
  selectedPeriod: string;
  degreeFilter: LifecycleDegreeFilter;
  usedDatasets: MasterDatasetRecord[];
  narrativeReport?: ReportRecord['narrativeReport'];
}): ReportRecord {
  const { agg, title, selectedMajor, selectedPeriod, degreeFilter, usedDatasets, narrativeReport } =
    params;
  const periodColLabel = agg.groupBy === 'cohort' ? 'Khóa tuyển sinh' : 'Năm học';

  const mainCols: ReportColumn[] = [
    { id: 'period', label: periodColLabel, align: 'center' },
    { id: 'degree', label: 'Bậc', align: 'center' },
    { id: 'dang_ky', label: 'Đăng ký', align: 'right', isNumeric: true },
    { id: 'chi_tieu', label: 'Chỉ tiêu', align: 'right', isNumeric: true },
    { id: 'trung_tuyen', label: 'Trúng tuyển', align: 'right', isNumeric: true },
    { id: 'ty_le_ct', label: '% Đạt CT', align: 'right', isNumeric: true },
    { id: 'nhap_hoc', label: 'Nhập học', align: 'right', isNumeric: true },
    { id: 'ty_le_nh', label: '% Nhập học', align: 'right', isNumeric: true },
    { id: 'bv_dung_han', label: 'BV đúng hạn', align: 'right', isNumeric: true },
    { id: 'bv_tre_han', label: 'BV trễ hạn', align: 'right', isNumeric: true },
    { id: 'khong_bv', label: 'Không BV / Nghỉ', align: 'right', isNumeric: true },
    { id: 'ty_le_dh', label: '% Đúng hạn', align: 'right', isNumeric: true },
    { id: 'ty_le_th', label: '% Trễ hạn', align: 'right', isNumeric: true },
    { id: 'ty_le_kbv', label: '% Không BV', align: 'right', isNumeric: true },
  ];

  const mainRows: ReportRow[] = agg.rows.map((r, i) => ({
    id: `lc_${i}_${r.majorKey.slice(0, 12)}`,
    section: r.major,
    sheetName: 'Toàn trình Tuyển sinh – Bảo vệ',
    reconciliationNote:
      r.flags.length > 0
        ? `Cần chú ý: ${r.flags.join(' · ')}`
        : `Nguồn: ${r.sourceDatasets.join(', ')}`,
    cells: {
      period: makeCell(r.period, 'matched'),
      degree: makeCell(r.degree, 'matched'),
      dang_ky: numCell(r.dangKy),
      chi_tieu: numCell(r.chiTieu),
      trung_tuyen: numCell(r.trungTuyen),
      ty_le_ct: pctCell(r.tyLeDatChiTuyen, r.tyLeDatChiTuyen !== null && r.tyLeDatChiTuyen < 70),
      nhap_hoc: numCell(r.nhapHoc),
      ty_le_nh: pctCell(r.tyLeNhapHoc, r.tyLeNhapHoc !== null && r.tyLeNhapHoc < 75),
      bv_dung_han: numCell(r.baoVeDungHan),
      bv_tre_han: numCell(
        r.baoVeTreHan,
        r.tyLeTreHan !== null && r.tyLeTreHan >= 25 ? 'conflict' : 'synthesized'
      ),
      khong_bv: numCell(
        r.khongBaoVe,
        r.tyLeKhongBaoVe !== null && r.tyLeKhongBaoVe >= 15 ? 'conflict' : 'synthesized'
      ),
      ty_le_dh: pctCell(r.tyLeDungHan, false),
      ty_le_th: pctCell(r.tyLeTreHan, r.tyLeTreHan !== null && r.tyLeTreHan >= 25),
      ty_le_kbv: pctCell(r.tyLeKhongBaoVe, r.tyLeKhongBaoVe !== null && r.tyLeKhongBaoVe >= 15),
    },
  }));

  mainRows.push({
    id: 'lc_total',
    section: 'Tổng cộng toàn phạm vi',
    sheetName: 'Toàn trình Tuyển sinh – Bảo vệ',
    reconciliationNote: `Tổng hợp tự động ${agg.totals.majorCount} chuyên ngành · ${agg.totals.periodCount} ${agg.groupBy === 'cohort' ? 'khóa' : 'năm học'}`,
    cells: {
      period: makeCell('Tất cả', 'matched'),
      degree: makeCell(
        degreeFilter === 'thac_si' ? 'Thạc sĩ' : degreeFilter === 'tien_si' ? 'Tiến sĩ' : 'Chung',
        'matched'
      ),
      dang_ky: numCell(agg.totals.dangKy),
      chi_tieu: numCell(agg.totals.chiTieu),
      trung_tuyen: numCell(agg.totals.trungTuyen),
      ty_le_ct: pctCell(agg.totals.tyLeDatChiTuyen, false),
      nhap_hoc: numCell(agg.totals.nhapHoc),
      ty_le_nh: pctCell(agg.totals.tyLeNhapHoc, false),
      bv_dung_han: numCell(agg.totals.baoVeDungHan),
      bv_tre_han: numCell(agg.totals.baoVeTreHan),
      khong_bv: numCell(agg.totals.khongBaoVe),
      ty_le_dh: pctCell(agg.totals.tyLeDungHan, false),
      ty_le_th: pctCell(agg.totals.tyLeTreHan, false),
      ty_le_kbv: pctCell(agg.totals.tyLeKhongBaoVe, false),
    },
  });

  const sheets: ReportSheetData[] = [
    {
      sheetName: 'Toàn trình Tuyển sinh – Bảo vệ',
      columns: mainCols,
      rows: mainRows,
      executiveSummary: `Tổng hợp ${agg.totals.majorCount} chuyên ngành theo ${
        agg.groupBy === 'cohort' ? 'khóa tuyển sinh' : 'năm học'
      } từ ${agg.matchedDatasetCount} bộ dữ liệu Kho Tổng (${agg.scannedRowCount} dòng đã quét).`,
      engine: 'fast-algorithm',
    },
  ];

  if (agg.periodSummaries.length > 1) {
    const formatDelta = (curr: number | null, prev: number | null): string => {
      if (curr === null || prev === null) return '—';
      const d = Math.round((curr - prev) * 10) / 10;
      if (d === 0) return '0,0%';
      const sign = d > 0 ? '+' : '';
      return `${sign}${d.toLocaleString('vi-VN', { minimumFractionDigits: 1, maximumFractionDigits: 1 })}%`;
    };

    const pCols: ReportColumn[] = [
      { id: 'major_count', label: 'Số ngành', align: 'right', isNumeric: true },
      { id: 'dang_ky', label: 'Đăng ký', align: 'right', isNumeric: true },
      { id: 'chi_tieu', label: 'Chỉ tiêu', align: 'right', isNumeric: true },
      { id: 'trung_tuyen', label: 'Trúng tuyển', align: 'right', isNumeric: true },
      { id: 'ty_le_ct', label: '% Đạt CT', align: 'right', isNumeric: true },
      { id: 'delta_ct', label: 'Δ Đạt CT', align: 'right', isNumeric: true },
      { id: 'nhap_hoc', label: 'Nhập học', align: 'right', isNumeric: true },
      { id: 'ty_le_nh', label: '% Nhập học', align: 'right', isNumeric: true },
      { id: 'delta_nh', label: 'Δ Nhập học', align: 'right', isNumeric: true },
      { id: 'bv_dung_han', label: 'BV đúng hạn', align: 'right', isNumeric: true },
      { id: 'bv_tre_han', label: 'BV trễ hạn', align: 'right', isNumeric: true },
      { id: 'khong_bv', label: 'Không BV / Nghỉ', align: 'right', isNumeric: true },
      { id: 'ty_le_dh', label: '% Đúng hạn', align: 'right', isNumeric: true },
      { id: 'delta_dh', label: 'Δ Đúng hạn', align: 'right', isNumeric: true },
    ];
    sheets.push({
      sheetName: agg.groupBy === 'cohort' ? 'Tổng hợp theo Khóa' : 'Tổng hợp theo Năm học',
      columns: pCols,
      rows: agg.periodSummaries.map((p, idx) => {
        const prev = idx > 0 ? agg.periodSummaries[idx - 1] : null;
        const dCt = prev ? formatDelta(p.tyLeDatChiTuyen, prev.tyLeDatChiTuyen) : '—';
        const dNh = prev ? formatDelta(p.tyLeNhapHoc, prev.tyLeNhapHoc) : '—';
        const dDh = prev ? formatDelta(p.tyLeDungHan, prev.tyLeDungHan) : '—';
        return {
          id: `lcp_${idx}`,
          section: p.period,
          sheetName: agg.groupBy === 'cohort' ? 'Tổng hợp theo Khóa' : 'Tổng hợp theo Năm học',
          reconciliationNote: prev
            ? `So với ${prev.period} · Tổng hợp ${p.majorCount} chuyên ngành`
            : `Mốc gốc · Tổng hợp ${p.majorCount} chuyên ngành`,
          cells: {
            major_count: numCell(p.majorCount),
            dang_ky: numCell(p.dangKy),
            chi_tieu: numCell(p.chiTieu),
            trung_tuyen: numCell(p.trungTuyen),
            ty_le_ct: pctCell(p.tyLeDatChiTuyen, p.tyLeDatChiTuyen !== null && p.tyLeDatChiTuyen < 70),
            delta_ct: makeCell(
              dCt,
              prev && p.tyLeDatChiTuyen !== null && prev.tyLeDatChiTuyen !== null && p.tyLeDatChiTuyen < prev.tyLeDatChiTuyen
                ? 'conflict'
                : 'matched'
            ),
            nhap_hoc: numCell(p.nhapHoc),
            ty_le_nh: pctCell(p.tyLeNhapHoc, p.tyLeNhapHoc !== null && p.tyLeNhapHoc < 75),
            delta_nh: makeCell(
              dNh,
              prev && p.tyLeNhapHoc !== null && prev.tyLeNhapHoc !== null && p.tyLeNhapHoc < prev.tyLeNhapHoc
                ? 'conflict'
                : 'matched'
            ),
            bv_dung_han: numCell(p.baoVeDungHan),
            bv_tre_han: numCell(p.baoVeTreHan),
            khong_bv: numCell(p.khongBaoVe),
            ty_le_dh: pctCell(p.tyLeDungHan, false),
            delta_dh: makeCell(
              dDh,
              prev && p.tyLeDungHan !== null && prev.tyLeDungHan !== null && p.tyLeDungHan < prev.tyLeDungHan
                ? 'conflict'
                : 'matched'
            ),
          },
        };
      }),
      executiveSummary: `So sánh xu hướng và chênh lệch tăng/giảm qua ${agg.periodSummaries.length} ${
        agg.groupBy === 'cohort' ? 'khóa tuyển sinh' : 'năm học'
      }.`,
      engine: 'fast-algorithm',
    });
  }

  if (agg.anomalies.length > 0) {
    const aCols: ReportColumn[] = [
      { id: 'period', label: periodColLabel, align: 'center' },
      { id: 'degree', label: 'Bậc', align: 'center' },
      { id: 'issue', label: 'Điểm nghẽn cần chú ý', align: 'left' },
    ];
    sheets.push({
      sheetName: 'Điểm nghẽn & Cần chú ý',
      columns: aCols,
      rows: agg.anomalies.map((r, idx) => ({
        id: `lca_${idx}`,
        section: r.major,
        sheetName: 'Điểm nghẽn & Cần chú ý',
        reconciliationNote: `Nguồn: ${r.sourceDatasets.join(', ')}`,
        cells: {
          period: makeCell(r.period, 'matched'),
          degree: makeCell(r.degree, 'matched'),
          issue: makeCell(r.flags.join(' · '), 'conflict'),
        },
      })),
      executiveSummary: `Phát hiện ${agg.anomalies.length} dòng chuyên ngành cần lãnh đạo Phòng lưu ý.`,
      engine: 'fast-algorithm',
    });
  }

  const sources: ReportSourceMeta[] = usedDatasets.map((ds) => ({
    name: `[Kho Tổng - ${ds.domain}] ${ds.title} (${ds.academicYear})`,
    kind: 'vault',
  }));

  const now = new Date().toISOString();
  const id = `rep_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
  const periodLabel = selectedPeriod === '__ALL__' ? 'Tổng hợp nhiều mốc' : selectedPeriod;
  const scopeDesc =
    selectedMajor === '__ALL__' ? 'Tất cả chuyên ngành' : `Chuyên ngành ${selectedMajor}`;

  const summaryParts = [
    `Báo cáo Toàn trình Tuyển sinh – Bảo vệ (${scopeDesc}, ghép theo ${
      agg.groupBy === 'cohort' ? 'khóa tuyển sinh' : 'năm học'
    }).`,
    agg.totals.chiTieu !== null
      ? `Chỉ tiêu ${formatLifecycleNumber(agg.totals.chiTieu)}, trúng tuyển ${formatLifecycleNumber(agg.totals.trungTuyen)} (${formatLifecyclePct(agg.totals.tyLeDatChiTuyen)}), nhập học ${formatLifecycleNumber(agg.totals.nhapHoc)} (${formatLifecyclePct(agg.totals.tyLeNhapHoc)}).`
      : '',
    agg.totals.baoVeDungHan !== null || agg.totals.baoVeTreHan !== null || agg.totals.khongBaoVe !== null
      ? `Bảo vệ đúng hạn ${formatLifecycleNumber(agg.totals.baoVeDungHan)}, trễ hạn ${formatLifecycleNumber(agg.totals.baoVeTreHan)}, không bảo vệ/nghỉ học ${formatLifecycleNumber(agg.totals.khongBaoVe)}.`
      : '',
    agg.missingStages.length > 0
      ? `Giai đoạn chưa có dữ liệu trong Kho Tổng: ${agg.missingStages.join(', ')}.`
      : '',
  ].filter(Boolean);

  return {
    id,
    title,
    academicYear: periodLabel,
    semesterOrBatch: agg.groupBy === 'cohort' ? 'Theo khóa tuyển sinh' : 'Theo năm học',
    reportType: 'Báo cáo Tổng kết năm học',
    instructions: `Báo cáo Toàn trình Tuyển sinh – Bảo vệ (${scopeDesc}) ghép theo ${
      agg.groupBy === 'cohort' ? 'khóa tuyển sinh' : 'năm học'
    }.`,
    status: 'Cần rà soát',
    createdAt: now,
    updatedAt: now,
    hasTemplate: false,
    sources,
    executiveSummary: summaryParts.join(' '),
    columns: mainCols,
    rows: mainRows,
    sheets,
    narrativeReport,
  };
}
