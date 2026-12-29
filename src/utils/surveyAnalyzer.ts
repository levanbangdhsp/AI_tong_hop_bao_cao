import ExcelJS from 'exceljs';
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

export type SurveyQuestionKind = 'likert' | 'yes_no' | 'open_text' | 'meta' | 'ignored';

export interface SurveyQuestionStats {
  colIndex: number;
  header: string;
  kind: 'likert' | 'yes_no';
  department: string;
  responseCount: number;
  // Likert 1-5 stats
  mean: number | null;
  stdDev: number | null;
  distribution: [number, number, number, number, number]; // counts for 1..5
  satisfiedPct: number | null; // % of 4+5
  dissatisfiedPct: number | null; // % of 1+2
  // Yes/No stats
  yesCount: number;
  noCount: number;
  yesPct: number | null;
  noPct: number | null;
  isAlert: boolean;
  alertReason?: string;
}

export interface SurveyOpenComment {
  question: string;
  department: string;
  faculty: string;
  cohort: string;
  text: string;
}

export interface SurveyGroupBreakdown {
  name: string;
  kind: 'overall' | 'faculty' | 'cohort' | 'department';
  responseCount: number;
  likertMean: number | null;
  satisfiedPct: number | null;
  dissatisfiedPct: number | null;
  yesPct: number | null;
  questionStats: SurveyQuestionStats[];
  topStrengths: Array<{ header: string; scoreLabel: string }>;
  alertItems: Array<{ header: string; scoreLabel: string; reason: string }>;
  openComments: SurveyOpenComment[];
}

export interface SurveyDatasetTable {
  sourceName: string;
  headers: string[];
  rows: string[][];
}

export interface SurveyParsedColumnMeta {
  colIndex: number;
  header: string;
  kind: SurveyQuestionKind;
  department: string;
}

export interface SurveyAnalysisResult {
  sourceNames: string[];
  totalResponses: number;
  filteredResponses: number;
  facultyColIndex: number;
  cohortColIndex: number;
  availableFaculties: string[];
  availableCohorts: string[];
  columnMeta: SurveyParsedColumnMeta[];
  likertQuestions: SurveyQuestionStats[];
  yesNoQuestions: SurveyQuestionStats[];
  openTextColumns: string[];
  overall: SurveyGroupBreakdown;
  byFaculty: SurveyGroupBreakdown[];
  byCohort: SurveyGroupBreakdown[];
  byDepartment: SurveyGroupBreakdown[];
  filteredCommentCount: number;
  droppedNoiseCommentCount: number;
}

export interface SurveyUnitAiCommentary {
  unitKey: string;
  unitName: string;
  unitKind: 'overall' | 'faculty' | 'cohort' | 'department';
  summary: string;
  strengths: string[];
  concerns: string[];
  commentThemes: string[];
  recommendations: string[];
  generatedAt: string;
}

export const DEFAULT_DEPARTMENT_LIST = [
  'Phòng Sau đại học',
  'Khoa chuyên môn / Giảng viên',
  'Phòng QTCSVC & Thư viện',
  'Phòng CNTT / Hệ thống UIS',
  'Phòng Tài chính & CTSV',
  'Phòng KT&ĐBCL',
] as const;

function stripDiacritics(input: string): string {
  return String(input || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D');
}

function norm(input: string): string {
  return stripDiacritics(input)
    .toLowerCase()
    .replace(/[^a-z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

export function inferDepartmentForQuestion(header: string): string {
  const n = norm(header);
  if (/(thu vien|giao trinh|tai lieu so|phong hoc|co so vat chat|csvc|may chieu|wifi|dieu hoa|wc|bai xe|ky tuc xa|phong thi nghiem)/.test(n)) {
    return 'Phòng QTCSVC & Thư viện';
  }
  if (/(uis|phan mem|cong thong tin|he thong online|lms|e learning|email|dang ky truc tuyen|cong nghe thong tin|ky thuat|truc tuyen)/.test(n)) {
    return 'Phòng CNTT / Hệ thống UIS';
  }
  if (/(hoc phi|hoc bong|tai chinh|chinh sach|ho tro nguoi hoc|ctsv|doan|hoi|y te|khen thuong|bien lai|dong tien)/.test(n)) {
    return 'Phòng Tài chính & CTSV';
  }
  if (/(khao sat|kiem dinh|chuan dau ra|dam bao chat luong|dbcl|lay y kien|minh chung)/.test(n)) {
    return 'Phòng KT&ĐBCL';
  }
  if (/(giang vien|bai giang|phuong phap giang day|huong dan luan van|huong dan luan an|nvhd|cvhd|co van|chuyen mon|de cuong|khoa hoc|chuong trinh dao tao|hoc phan|noi dung mon|tai lieu mon|thuc tap)/.test(n)) {
    return 'Khoa chuyên môn / Giảng viên';
  }
  return 'Phòng Sau đại học';
}

function isIgnoredMetaHeader(header: string): boolean {
  const n = norm(header);
  if (!n) return true;
  return /^(stt|id|timestamp|dau thoi gian|thoi gian|ngay gui|email|dia chi email|ho va ten|ho ten|ten|mssv|mshv|ma so|ma hoc vien|ma ncs|so dien thoai|sdt|diem cong|gioi tinh|nam sinh)$/.test(
    n
  );
}

function isFacultyHeader(header: string): boolean {
  const n = norm(header);
  return /(^khoa$|khoa chuyen mon|don vi|bo mon|ten khoa|nganh|chuyen nganh|vien)/.test(n) && !/(khoa hoc|khoa tuyen|nien khoa|khoa \d)/.test(n);
}

function isCohortHeader(header: string): boolean {
  const n = norm(header);
  return /(khoa hoc|khoa tuyen sinh|nien khoa|nam nhap hoc|dot khao sat|nam hoc|^khoa$)/.test(n) && !/chuyen mon/.test(n);
}

export function parseLikertValue(raw: string): number | null {
  const s = String(raw || '').trim();
  if (!s) return null;

  // Direct numeric 1..5 (including "4 - Hài lòng" or "5/5")
  const leadNum = s.match(/^([1-5])(?:\s*[\/.\-–:]|\s|$)/);
  if (leadNum) {
    const v = Number(leadNum[1]);
    if (v >= 1 && v <= 5) return v;
  }
  const exactNum = Number(s.replace(',', '.'));
  if (Number.isFinite(exactNum) && exactNum >= 1 && exactNum <= 5 && !/\D/.test(s.replace(/[.,]/g, ''))) {
    return Math.round(exactNum);
  }

  const n = norm(s);
  if (/(rat khong hai long|hoan toan khong dong y|rat kem|rat te|muc 1|1 diem)/.test(n)) return 1;
  if (/(khong hai long|khong dong y|chua hai long|kem|yeu|muc 2|2 diem)/.test(n)) return 2;
  if (/(binh thuong|phan van|trung binh|tam chap nhan|khong co y kien|muc 3|3 diem)/.test(n)) return 3;
  if (/(rat hai long|hoan toan dong y|rat tot|xuat sac|muc 5|5 diem)/.test(n)) return 5;
  if (/(hai long|dong y|kha|tot|muc 4|4 diem)/.test(n)) return 4;
  return null;
}

export function parseYesNoValue(raw: string): boolean | null {
  const n = norm(raw);
  if (!n) return null;
  if (/^(co|yes|true|1|dong y|dat|da co|da duoc|co ho tro|co tham gia|co su dung)$/.test(n)) {
    return true;
  }
  if (/^(khong|no|false|0|khong dong y|chua dat|chua co|chua duoc|khong ho tro|khong tham gia|khong su dung|chua)$/.test(n)) {
    return false;
  }
  return null;
}

const NOISE_COMMENT_RX =
  /^(|khong|k|ko|khong co|khong y kien|khong co y kien|chua co|ok|oke|okay|tot|on|rat tot|hai long|binh thuong|khong a|da khong|none|na|n a|no|nope|yes|x|-+|\.+)$/;

function isMeaningfulComment(raw: string): boolean {
  const s = String(raw || '').trim();
  if (s.length < 4) return false;
  const n = norm(s);
  if (!n || n.length < 3) return false;
  if (NOISE_COMMENT_RX.test(n)) return false;
  return true;
}

function classifyColumn(header: string, colValues: string[]): SurveyQuestionKind {
  if (isIgnoredMetaHeader(header)) return 'ignored';
  const nonEmpty = colValues.map((v) => v.trim()).filter(Boolean);
  if (nonEmpty.length === 0) return 'ignored';

  const headerNorm = norm(header);
  if (
    /(gop y|y kien khac|de xuat|kien nghi|nhan xet|binh luan|phan hoi khac|mo ta|ly do|noi dung khac)/.test(
      headerNorm
    )
  ) {
    return 'open_text';
  }

  let likertHits = 0;
  let yesNoHits = 0;
  let uniqueValues = new Set<string>();
  let totalLen = 0;

  for (const v of nonEmpty) {
    uniqueValues.add(v.toLowerCase());
    totalLen += v.length;
    if (parseYesNoValue(v) !== null) yesNoHits++;
    if (parseLikertValue(v) !== null) likertHits++;
  }

  const ratioYesNo = yesNoHits / nonEmpty.length;
  const ratioLikert = likertHits / nonEmpty.length;
  const avgLen = totalLen / nonEmpty.length;

  // Check Yes/No BEFORE Likert (because "1"/"0" can overlap with numeric)
  if (ratioYesNo >= 0.7 && uniqueValues.size <= 5) {
    // Distinguish binary 0/1 vs true Likert 1..5
    const hasLikertHigh = nonEmpty.some((v) => /^[2-5]$/.test(v.trim()));
    if (!hasLikertHigh) {
      return 'yes_no';
    }
  }

  if (ratioLikert >= 0.65) {
    return 'likert';
  }

  if (avgLen >= 18 || (uniqueValues.size > Math.min(12, nonEmpty.length * 0.45) && avgLen >= 10)) {
    return 'open_text';
  }

  return 'meta';
}

function computeLikertAndYesNoStats(
  rows: string[][],
  columnMeta: SurveyParsedColumnMeta[]
): {
  likert: SurveyQuestionStats[];
  yesNo: SurveyQuestionStats[];
  allQuestions: SurveyQuestionStats[];
} {
  const likert: SurveyQuestionStats[] = [];
  const yesNo: SurveyQuestionStats[] = [];

  for (const cm of columnMeta) {
    if (cm.kind === 'likert') {
      const dist: [number, number, number, number, number] = [0, 0, 0, 0, 0];
      const vals: number[] = [];
      for (const row of rows) {
        const v = parseLikertValue(row[cm.colIndex] || '');
        if (v !== null) {
          dist[v - 1]++;
          vals.push(v);
        }
      }
      if (vals.length === 0) continue;
      const sum = vals.reduce((a, b) => a + b, 0);
      const mean = sum / vals.length;
      const variance = vals.reduce((a, b) => a + (b - mean) ** 2, 0) / vals.length;
      const stdDev = Math.sqrt(variance);
      const satPct = ((dist[3] + dist[4]) / vals.length) * 100;
      const disPct = ((dist[0] + dist[1]) / vals.length) * 100;
      const roundedMean = Math.round(mean * 100) / 100;
      const roundedSat = Math.round(satPct * 10) / 10;
      const roundedDis = Math.round(disPct * 10) / 10;
      const isAlert = roundedMean < 3.5 || roundedSat < 75 || roundedDis >= 15;
      const alertReason =
        roundedMean < 3.5
          ? `ĐTB thấp (${roundedMean.toFixed(2)}/5)`
          : roundedSat < 75
            ? `Hài lòng thấp (${roundedSat.toFixed(1)}%)`
            : roundedDis >= 15
              ? `Chưa hài lòng cao (${roundedDis.toFixed(1)}%)`
              : undefined;

      likert.push({
        colIndex: cm.colIndex,
        header: cm.header,
        kind: 'likert',
        department: cm.department,
        responseCount: vals.length,
        mean: roundedMean,
        stdDev: Math.round(stdDev * 100) / 100,
        distribution: dist,
        satisfiedPct: roundedSat,
        dissatisfiedPct: roundedDis,
        yesCount: 0,
        noCount: 0,
        yesPct: null,
        noPct: null,
        isAlert,
        alertReason,
      });
    } else if (cm.kind === 'yes_no') {
      let yesCount = 0;
      let noCount = 0;
      for (const row of rows) {
        const yn = parseYesNoValue(row[cm.colIndex] || '');
        if (yn === true) yesCount++;
        else if (yn === false) noCount++;
      }
      const total = yesCount + noCount;
      if (total === 0) continue;
      const yesPct = Math.round((yesCount / total) * 1000) / 10;
      const noPct = Math.round((noCount / total) * 1000) / 10;
      const isAlert = noPct >= 25;
      const alertReason = isAlert ? `Tỷ lệ "Không" cao (${noPct.toFixed(1)}%)` : undefined;

      yesNo.push({
        colIndex: cm.colIndex,
        header: cm.header,
        kind: 'yes_no',
        department: cm.department,
        responseCount: total,
        mean: null,
        stdDev: null,
        distribution: [0, 0, 0, 0, 0],
        satisfiedPct: null,
        dissatisfiedPct: null,
        yesCount,
        noCount,
        yesPct,
        noPct,
        isAlert,
        alertReason,
      });
    }
  }

  return {
    likert,
    yesNo,
    allQuestions: [...likert, ...yesNo],
  };
}

function summarizeBreakdown(
  name: string,
  kind: SurveyGroupBreakdown['kind'],
  rows: string[][],
  columnMeta: SurveyParsedColumnMeta[],
  comments: SurveyOpenComment[],
  restrictDepartment?: string
): SurveyGroupBreakdown {
  const activeCols = restrictDepartment
    ? columnMeta.filter((c) => c.department === restrictDepartment)
    : columnMeta;
  const { likert, yesNo, allQuestions } = computeLikertAndYesNoStats(rows, activeCols);

  const likertWeightedSum = likert.reduce((acc, q) => acc + (q.mean || 0) * q.responseCount, 0);
  const likertTotalResp = likert.reduce((acc, q) => acc + q.responseCount, 0);
  const satWeightedSum = likert.reduce(
    (acc, q) => acc + (q.satisfiedPct || 0) * q.responseCount,
    0
  );
  const disWeightedSum = likert.reduce(
    (acc, q) => acc + (q.dissatisfiedPct || 0) * q.responseCount,
    0
  );

  const yesSum = yesNo.reduce((a, q) => a + q.yesCount, 0);
  const ynTotal = yesNo.reduce((a, q) => a + q.yesCount + q.noCount, 0);

  const topStrengths: Array<{ header: string; scoreLabel: string }> = [
    ...likert
      .filter((q) => (q.mean ?? 0) >= 4.0)
      .sort((a, b) => (b.mean ?? 0) - (a.mean ?? 0))
      .slice(0, 3)
      .map((q) => ({
        header: q.header,
        scoreLabel: `${q.mean?.toFixed(2)}/5 (${q.satisfiedPct?.toFixed(1)}% HL)`,
      })),
    ...yesNo
      .filter((q) => (q.yesPct ?? 0) >= 85)
      .sort((a, b) => (b.yesPct ?? 0) - (a.yesPct ?? 0))
      .slice(0, 2)
      .map((q) => ({
        header: q.header,
        scoreLabel: `${q.yesPct?.toFixed(1)}% Có`,
      })),
  ];

  const alertItems = allQuestions
    .filter((q) => q.isAlert && q.alertReason)
    .map((q) => ({
      header: q.header,
      scoreLabel:
        q.kind === 'likert'
          ? `${q.mean?.toFixed(2)}/5 · ${q.satisfiedPct?.toFixed(1)}% HL`
          : `Có ${q.yesPct?.toFixed(1)}% / Không ${q.noPct?.toFixed(1)}%`,
      reason: q.alertReason!,
    }));

  return {
    name,
    kind,
    responseCount: rows.length,
    likertMean:
      likertTotalResp > 0 ? Math.round((likertWeightedSum / likertTotalResp) * 100) / 100 : null,
    satisfiedPct:
      likertTotalResp > 0 ? Math.round((satWeightedSum / likertTotalResp) * 10) / 10 : null,
    dissatisfiedPct:
      likertTotalResp > 0 ? Math.round((disWeightedSum / likertTotalResp) * 10) / 10 : null,
    yesPct: ynTotal > 0 ? Math.round((yesSum / ynTotal) * 1000) / 10 : null,
    questionStats: allQuestions,
    topStrengths,
    alertItems,
    openComments: comments,
  };
}

function parseCsvText(raw: string): string[][] {
  const text = raw.replace(/^\uFEFF/, '');
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    const next = text[i + 1];
    if (inQuotes) {
      if (ch === '"' && next === '"') {
        field += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',' || ch === ';') {
      // Auto-handle semicolon CSV exported by Excel in VN locale if first line uses ';'
      if (ch === ';' && rows.length === 0 && !text.split('\n')[0].includes(',')) {
        row.push(field.trim());
        field = '';
      } else if (ch === ',') {
        row.push(field.trim());
        field = '';
      } else {
        field += ch;
      }
    } else if (ch === '\r' && next === '\n') {
      row.push(field.trim());
      if (row.some((c) => c !== '')) rows.push(row);
      row = [];
      field = '';
      i++;
    } else if (ch === '\n' || ch === '\r') {
      row.push(field.trim());
      if (row.some((c) => c !== '')) rows.push(row);
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }
  row.push(field.trim());
  if (row.some((c) => c !== '')) rows.push(row);
  return rows;
}

export async function parseSurveyFileLocally(file: File): Promise<SurveyDatasetTable> {
  const lower = file.name.toLowerCase();
  if (lower.endsWith('.csv') || lower.endsWith('.tsv')) {
    const text = await file.text();
    const matrix = parseCsvText(text);
    if (matrix.length < 2) {
      throw new Error(`Tệp "${file.name}" chưa có đủ dòng tiêu đề và dữ liệu trả lời.`);
    }
    const headers = matrix[0].map((h, i) => h || `Cột ${i + 1}`);
    const rows = matrix.slice(1).filter((r) => r.some((c) => c.trim() !== ''));
    return { sourceName: file.name, headers, rows };
  }

  // Excel (.xlsx) parsed 100% locally in browser with zero row caps!
  const buf = await file.arrayBuffer();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  const ws = wb.worksheets[0];
  if (!ws) {
    throw new Error(`Tệp Excel "${file.name}" không có sheet dữ liệu.`);
  }

  const allRows: string[][] = [];
  ws.eachRow({ includeEmpty: false }, (row) => {
    const vals: string[] = [];
    const maxCol = Math.max(ws.columnCount, row.cellCount);
    for (let c = 1; c <= maxCol; c++) {
      const cell = row.getCell(c);
      let text = '';
      const raw = cell.value;
      if (raw === null || raw === undefined) text = '';
      else if (raw instanceof Date) text = raw.toLocaleDateString('vi-VN');
      else if (typeof raw === 'object' && 'result' in raw && raw.result !== undefined) {
        text = String(raw.result ?? '');
      } else if (typeof raw === 'object' && 'richText' in raw && Array.isArray(raw.richText)) {
        text = raw.richText.map((rt) => rt.text).join('');
      } else {
        text = String(raw);
      }
      vals.push(text.trim());
    }
    if (vals.some((v) => v !== '')) allRows.push(vals);
  });

  if (allRows.length < 2) {
    throw new Error(`Sheet đầu tiên trong "${file.name}" chưa đủ dòng tiêu đề và dữ liệu.`);
  }

  // Pick header row (first row with >= 3 non-empty cells)
  let headerIdx = 0;
  for (let i = 0; i < Math.min(8, allRows.length); i++) {
    if (allRows[i].filter(Boolean).length >= 3) {
      headerIdx = i;
      break;
    }
  }

  const headers = allRows[headerIdx].map((h, i) => h || `Cột ${i + 1}`);
  const rows = allRows.slice(headerIdx + 1).filter((r) => r.some((c) => c.trim() !== ''));
  return { sourceName: file.name, headers, rows };
}

export function vaultDatasetToSurveyTable(ds: MasterDatasetRecord): SurveyDatasetTable {
  const headers = ['Nhóm/Mục', ...ds.columns.map((c) => c.label)];
  const rows = ds.rows.map((r) => [
    String(r.section || '').trim(),
    ...ds.columns.map((c) => String(r.cells?.[c.id]?.value ?? '').trim()),
  ]);
  return {
    sourceName: `${ds.title} (${ds.academicYear})`,
    headers,
    rows,
  };
}

export function analyzeSurveyTables(
  tables: SurveyDatasetTable[],
  options: {
    selectedFaculty: string;
    selectedCohort: string;
    departmentOverrides?: Record<string, string>;
  }
): SurveyAnalysisResult {
  if (tables.length === 0) {
    throw new Error('Chưa có bảng dữ liệu khảo sát nào.');
  }

  // Align all rows to the primary table's headers (or union by header name)
  const headerIndexMap = new Map<string, number>();
  const headers: string[] = [];
  for (const t of tables) {
    for (const h of t.headers) {
      const clean = h.trim();
      const key = norm(clean);
      if (clean && !headerIndexMap.has(key)) {
        headerIndexMap.set(key, headers.length);
        headers.push(clean);
      }
    }
  }

  const unifiedRows: string[][] = [];
  for (const t of tables) {
    const colMap = t.headers.map((h) => headerIndexMap.get(norm(h.trim())) ?? -1);
    for (const r of t.rows) {
      const out = new Array(headers.length).fill('');
      for (let i = 0; i < r.length; i++) {
        const dst = colMap[i];
        if (dst >= 0) out[dst] = String(r[i] ?? '').trim();
      }
      if (out.some(Boolean)) unifiedRows.push(out);
    }
  }

  let facultyColIndex = -1;
  let cohortColIndex = -1;

  for (let i = 0; i < headers.length; i++) {
    if (facultyColIndex < 0 && isFacultyHeader(headers[i])) facultyColIndex = i;
    else if (cohortColIndex < 0 && isCohortHeader(headers[i])) cohortColIndex = i;
  }

  const columnMeta: SurveyParsedColumnMeta[] = headers.map((h, idx) => {
    const override = options.departmentOverrides?.[h];
    const department = override || inferDepartmentForQuestion(h);
    if (idx === facultyColIndex || idx === cohortColIndex) {
      return { colIndex: idx, header: h, kind: 'meta', department };
    }
    const vals = unifiedRows.map((r) => r[idx] || '');
    return {
      colIndex: idx,
      header: h,
      kind: classifyColumn(h, vals),
      department,
    };
  });

  const facultySet = new Set<string>();
  const cohortSet = new Set<string>();
  for (const row of unifiedRows) {
    if (facultyColIndex >= 0 && row[facultyColIndex]) facultySet.add(row[facultyColIndex].trim());
    if (cohortColIndex >= 0 && row[cohortColIndex]) cohortSet.add(row[cohortColIndex].trim());
  }

  const filteredRows = unifiedRows.filter((row) => {
    if (
      options.selectedFaculty !== '__ALL__' &&
      facultyColIndex >= 0 &&
      (row[facultyColIndex] || '').trim() !== options.selectedFaculty
    ) {
      return false;
    }
    if (
      options.selectedCohort !== '__ALL__' &&
      cohortColIndex >= 0 &&
      (row[cohortColIndex] || '').trim() !== options.selectedCohort
    ) {
      return false;
    }
    return true;
  });

  // Extract & filter open comments (remove noise)
  const openCols = columnMeta.filter((c) => c.kind === 'open_text');
  const openComments: SurveyOpenComment[] = [];
  let droppedNoiseCommentCount = 0;

  for (const row of filteredRows) {
    const faculty = facultyColIndex >= 0 ? row[facultyColIndex]?.trim() || 'Chưa rõ Khoa' : 'Toàn Trường';
    const cohort = cohortColIndex >= 0 ? row[cohortColIndex]?.trim() || 'Chưa rõ Khóa' : 'Chung';
    for (const oc of openCols) {
      const txt = (row[oc.colIndex] || '').trim();
      if (!txt) continue;
      if (!isMeaningfulComment(txt)) {
        droppedNoiseCommentCount++;
        continue;
      }
      openComments.push({
        question: oc.header,
        department: oc.department,
        faculty,
        cohort,
        text: txt,
      });
    }
  }

  const overall = summarizeBreakdown(
    'Toàn Trường (phạm vi đã lọc)',
    'overall',
    filteredRows,
    columnMeta,
    openComments
  );

  // Breakdown by Faculty
  const facultyBuckets = new Map<string, string[][]>();
  if (facultyColIndex >= 0) {
    for (const row of filteredRows) {
      const k = row[facultyColIndex]?.trim() || 'Chưa rõ Khoa';
      const arr = facultyBuckets.get(k) || [];
      arr.push(row);
      facultyBuckets.set(k, arr);
    }
  }
  const byFaculty = Array.from(facultyBuckets.entries())
    .map(([fac, fRows]) =>
      summarizeBreakdown(
        fac,
        'faculty',
        fRows,
        columnMeta,
        openComments.filter((c) => c.faculty === fac)
      )
    )
    .sort((a, b) => (b.likertMean ?? -1) - (a.likertMean ?? -1));

  // Breakdown by Cohort
  const cohortBuckets = new Map<string, string[][]>();
  if (cohortColIndex >= 0) {
    for (const row of filteredRows) {
      const k = row[cohortColIndex]?.trim() || 'Chưa rõ Khóa';
      const arr = cohortBuckets.get(k) || [];
      arr.push(row);
      cohortBuckets.set(k, arr);
    }
  }
  const byCohort = Array.from(cohortBuckets.entries())
    .map(([coh, cRows]) =>
      summarizeBreakdown(
        coh,
        'cohort',
        cRows,
        columnMeta,
        openComments.filter((c) => c.cohort === coh)
      )
    )
    .sort((a, b) => a.name.localeCompare(b.name, 'vi', { numeric: true }));

  // Breakdown by Department (based on question-to-department mapping)
  const deptSet = new Set<string>();
  for (const cm of columnMeta) {
    if (cm.kind === 'likert' || cm.kind === 'yes_no' || cm.kind === 'open_text') {
      deptSet.add(cm.department);
    }
  }
  const byDepartment = Array.from(deptSet)
    .map((dept) =>
      summarizeBreakdown(
        dept,
        'department',
        filteredRows,
        columnMeta,
        openComments.filter((c) => c.department === dept),
        dept
      )
    )
    .filter((d) => d.questionStats.length > 0 || d.openComments.length > 0)
    .sort((a, b) => (a.likertMean ?? 99) - (b.likertMean ?? 99));

  return {
    sourceNames: tables.map((t) => t.sourceName),
    totalResponses: unifiedRows.length,
    filteredResponses: filteredRows.length,
    facultyColIndex,
    cohortColIndex,
    availableFaculties: Array.from(facultySet).sort((a, b) => a.localeCompare(b, 'vi')),
    availableCohorts: Array.from(cohortSet).sort((a, b) =>
      a.localeCompare(b, 'vi', { numeric: true })
    ),
    columnMeta,
    likertQuestions: overall.questionStats.filter((q) => q.kind === 'likert'),
    yesNoQuestions: overall.questionStats.filter((q) => q.kind === 'yes_no'),
    openTextColumns: openCols.map((c) => c.header),
    overall,
    byFaculty,
    byCohort,
    byDepartment,
    filteredCommentCount: openComments.length,
    droppedNoiseCommentCount,
  };
}

function makeCell(value: string, status: CellStatus, note?: string): ReportCell {
  return { value, status, note };
}

export function buildSurveyReportRecord(params: {
  analysis: SurveyAnalysisResult;
  title: string;
  selectedFaculty: string;
  selectedCohort: string;
  commentaries: Record<string, SurveyUnitAiCommentary>;
}): ReportRecord {
  const { analysis, title, selectedFaculty, selectedCohort, commentaries } = params;
  const sheets: ReportSheetData[] = [];

  // Sheet 1: Likert 1-5 questions
  if (analysis.likertQuestions.length > 0) {
    const cols: ReportColumn[] = [
      { id: 'dept', label: 'Đơn vị phụ trách', align: 'left' },
      { id: 'n', label: 'Số phiếu', align: 'right', isNumeric: true },
      { id: 'mean', label: 'ĐTB (/5)', align: 'right', isNumeric: true },
      { id: 'sd', label: 'Độ lệch chuẩn', align: 'right', isNumeric: true },
      { id: 'sat', label: '% Hài lòng (4-5)', align: 'right', isNumeric: true },
      { id: 'dis', label: '% Chưa HL (1-2)', align: 'right', isNumeric: true },
      { id: 'd1', label: 'Mức 1', align: 'right', isNumeric: true },
      { id: 'd2', label: 'Mức 2', align: 'right', isNumeric: true },
      { id: 'd3', label: 'Mức 3', align: 'right', isNumeric: true },
      { id: 'd4', label: 'Mức 4', align: 'right', isNumeric: true },
      { id: 'd5', label: 'Mức 5', align: 'right', isNumeric: true },
    ];
    const rows: ReportRow[] = analysis.likertQuestions.map((q, idx) => ({
      id: `sl_${idx}`,
      section: q.header,
      sheetName: 'Thang điểm 1-5',
      reconciliationNote: q.alertReason || 'Đạt ngưỡng ổn định',
      cells: {
        dept: makeCell(q.department, 'matched'),
        n: makeCell(String(q.responseCount), 'synthesized'),
        mean: makeCell(q.mean !== null ? q.mean.toFixed(2) : '—', q.isAlert ? 'conflict' : 'synthesized'),
        sd: makeCell(q.stdDev !== null ? q.stdDev.toFixed(2) : '—', 'matched'),
        sat: makeCell(
          q.satisfiedPct !== null ? `${q.satisfiedPct.toFixed(1)}%` : '—',
          q.satisfiedPct !== null && q.satisfiedPct < 75 ? 'conflict' : 'synthesized'
        ),
        dis: makeCell(
          q.dissatisfiedPct !== null ? `${q.dissatisfiedPct.toFixed(1)}%` : '—',
          q.dissatisfiedPct !== null && q.dissatisfiedPct >= 15 ? 'conflict' : 'matched'
        ),
        d1: makeCell(String(q.distribution[0]), 'matched'),
        d2: makeCell(String(q.distribution[1]), 'matched'),
        d3: makeCell(String(q.distribution[2]), 'matched'),
        d4: makeCell(String(q.distribution[3]), 'matched'),
        d5: makeCell(String(q.distribution[4]), 'matched'),
      },
    }));
    sheets.push({
      sheetName: 'Thang điểm 1-5',
      columns: cols,
      rows,
      executiveSummary: `${analysis.likertQuestions.length} câu hỏi thang 1–5 · ĐTB chung ${analysis.overall.likertMean?.toFixed(2) ?? '—'}/5 · Hài lòng ${analysis.overall.satisfiedPct?.toFixed(1) ?? '—'}%.`,
      engine: 'fast-algorithm',
    });
  }

  // Sheet 2: Yes/No questions
  if (analysis.yesNoQuestions.length > 0) {
    const cols: ReportColumn[] = [
      { id: 'dept', label: 'Đơn vị phụ trách', align: 'left' },
      { id: 'n', label: 'Số phiếu', align: 'right', isNumeric: true },
      { id: 'yes', label: 'Số "Có"', align: 'right', isNumeric: true },
      { id: 'yes_pct', label: '% Có', align: 'right', isNumeric: true },
      { id: 'no', label: 'Số "Không"', align: 'right', isNumeric: true },
      { id: 'no_pct', label: '% Không', align: 'right', isNumeric: true },
    ];
    sheets.push({
      sheetName: 'Câu hỏi Có - Không',
      columns: cols,
      rows: analysis.yesNoQuestions.map((q, idx) => ({
        id: `syn_${idx}`,
        section: q.header,
        sheetName: 'Câu hỏi Có - Không',
        reconciliationNote: q.alertReason || 'Đạt ngưỡng ổn định',
        cells: {
          dept: makeCell(q.department, 'matched'),
          n: makeCell(String(q.responseCount), 'synthesized'),
          yes: makeCell(String(q.yesCount), 'synthesized'),
          yes_pct: makeCell(`${q.yesPct?.toFixed(1) ?? '0.0'}%`, 'synthesized'),
          no: makeCell(String(q.noCount), q.isAlert ? 'conflict' : 'matched'),
          no_pct: makeCell(`${q.noPct?.toFixed(1) ?? '0.0'}%`, q.isAlert ? 'conflict' : 'matched'),
        },
      })),
      executiveSummary: `${analysis.yesNoQuestions.length} câu hỏi Có/Không · Tỷ lệ "Có" trung bình ${analysis.overall.yesPct?.toFixed(1) ?? '—'}%.`,
      engine: 'fast-algorithm',
    });
  }

  // Sheet 3: Breakdown by Faculty
  if (analysis.byFaculty.length > 0) {
    const cols: ReportColumn[] = [
      { id: 'n', label: 'Số phiếu', align: 'right', isNumeric: true },
      { id: 'mean', label: 'ĐTB (/5)', align: 'right', isNumeric: true },
      { id: 'sat', label: '% Hài lòng', align: 'right', isNumeric: true },
      { id: 'yes_pct', label: '% Có (Có/Không)', align: 'right', isNumeric: true },
      { id: 'alerts', label: 'Tiêu chí cần lưu ý', align: 'right', isNumeric: true },
      { id: 'comments', label: 'Góp ý mở', align: 'right', isNumeric: true },
      { id: 'summary', label: 'Nhận xét tóm tắt', align: 'left' },
    ];
    sheets.push({
      sheetName: 'Tổng hợp theo Khoa',
      columns: cols,
      rows: analysis.byFaculty.map((f, idx) => {
        const comm = commentaries[`faculty:${f.name}`];
        return {
          id: `sf_${idx}`,
          section: f.name,
          sheetName: 'Tổng hợp theo Khoa',
          reconciliationNote: f.alertItems.map((a) => `${a.header}: ${a.scoreLabel}`).join(' · ') || 'Không có cảnh báo',
          cells: {
            n: makeCell(String(f.responseCount), 'synthesized'),
            mean: makeCell(
              f.likertMean !== null ? f.likertMean.toFixed(2) : '—',
              f.likertMean !== null && f.likertMean < 3.5 ? 'conflict' : 'synthesized'
            ),
            sat: makeCell(f.satisfiedPct !== null ? `${f.satisfiedPct.toFixed(1)}%` : '—', 'synthesized'),
            yes_pct: makeCell(f.yesPct !== null ? `${f.yesPct.toFixed(1)}%` : '—', 'synthesized'),
            alerts: makeCell(String(f.alertItems.length), f.alertItems.length > 0 ? 'conflict' : 'matched'),
            comments: makeCell(String(f.openComments.length), 'matched'),
            summary: makeCell(comm?.summary || 'Chưa chạy nhận xét AI riêng', 'matched'),
          },
        };
      }),
      executiveSummary: `So sánh kết quả khảo sát của ${analysis.byFaculty.length} Khoa.`,
      engine: 'fast-algorithm',
    });
  }

  // Sheet 4: Breakdown by Cohort
  if (analysis.byCohort.length > 0) {
    const cols: ReportColumn[] = [
      { id: 'n', label: 'Số phiếu', align: 'right', isNumeric: true },
      { id: 'mean', label: 'ĐTB (/5)', align: 'right', isNumeric: true },
      { id: 'sat', label: '% Hài lòng', align: 'right', isNumeric: true },
      { id: 'yes_pct', label: '% Có (Có/Không)', align: 'right', isNumeric: true },
      { id: 'alerts', label: 'Cảnh báo', align: 'right', isNumeric: true },
    ];
    sheets.push({
      sheetName: 'Tổng hợp theo Khóa',
      columns: cols,
      rows: analysis.byCohort.map((c, idx) => ({
        id: `sc_${idx}`,
        section: c.name,
        sheetName: 'Tổng hợp theo Khóa',
        reconciliationNote: c.alertItems.map((a) => a.header).join(' · ') || 'Ổn định',
        cells: {
          n: makeCell(String(c.responseCount), 'synthesized'),
          mean: makeCell(c.likertMean !== null ? c.likertMean.toFixed(2) : '—', 'synthesized'),
          sat: makeCell(c.satisfiedPct !== null ? `${c.satisfiedPct.toFixed(1)}%` : '—', 'synthesized'),
          yes_pct: makeCell(c.yesPct !== null ? `${c.yesPct.toFixed(1)}%` : '—', 'synthesized'),
          alerts: makeCell(String(c.alertItems.length), c.alertItems.length > 0 ? 'conflict' : 'matched'),
        },
      })),
      executiveSummary: `So sánh theo ${analysis.byCohort.length} khóa học.`,
      engine: 'fast-algorithm',
    });
  }

  // Sheet 5: Breakdown by Department
  if (analysis.byDepartment.length > 0) {
    const cols: ReportColumn[] = [
      { id: 'qcount', label: 'Số tiêu chí', align: 'right', isNumeric: true },
      { id: 'mean', label: 'ĐTB (/5)', align: 'right', isNumeric: true },
      { id: 'sat', label: '% Hài lòng', align: 'right', isNumeric: true },
      { id: 'yes_pct', label: '% Có', align: 'right', isNumeric: true },
      { id: 'alerts', label: 'Tiêu chí cảnh báo', align: 'right', isNumeric: true },
      { id: 'comments', label: 'Góp ý mở', align: 'right', isNumeric: true },
      { id: 'summary', label: 'Nhận xét gửi đơn vị', align: 'left' },
    ];
    sheets.push({
      sheetName: 'Tổng hợp theo Phòng ban',
      columns: cols,
      rows: analysis.byDepartment.map((d, idx) => {
        const comm = commentaries[`department:${d.name}`];
        return {
          id: `sd_${idx}`,
          section: d.name,
          sheetName: 'Tổng hợp theo Phòng ban',
          reconciliationNote: d.alertItems.map((a) => `${a.header}: ${a.scoreLabel}`).join(' · ') || 'Không có cảnh báo',
          cells: {
            qcount: makeCell(String(d.questionStats.length), 'matched'),
            mean: makeCell(
              d.likertMean !== null ? d.likertMean.toFixed(2) : '—',
              d.likertMean !== null && d.likertMean < 3.5 ? 'conflict' : 'synthesized'
            ),
            sat: makeCell(d.satisfiedPct !== null ? `${d.satisfiedPct.toFixed(1)}%` : '—', 'synthesized'),
            yes_pct: makeCell(d.yesPct !== null ? `${d.yesPct.toFixed(1)}%` : '—', 'synthesized'),
            alerts: makeCell(String(d.alertItems.length), d.alertItems.length > 0 ? 'conflict' : 'matched'),
            comments: makeCell(String(d.openComments.length), 'matched'),
            summary: makeCell(comm?.summary || 'Chưa chạy nhận xét AI riêng', 'matched'),
          },
        };
      }),
      executiveSummary: `Gom nhóm tiêu chí & góp ý tự luận cho ${analysis.byDepartment.length} Phòng ban / Đơn vị.`,
      engine: 'fast-algorithm',
    });
  }

  const now = new Date().toISOString();
  const sources: ReportSourceMeta[] = analysis.sourceNames.map((n) => ({
    name: n,
    kind: 'spreadsheet',
  }));
  const firstSheet = sheets[0];

  return {
    id: `rep_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
    title,
    academicYear: selectedCohort === '__ALL__' ? 'Tổng hợp các khóa' : selectedCohort,
    semesterOrBatch: selectedFaculty === '__ALL__' ? 'Tất cả Khoa' : selectedFaculty,
    reportType: 'Báo cáo Khảo sát người học',
    instructions: `Báo cáo Khảo sát người học (thang 1–5 + Có/Không + góp ý tự luận). Phạm vi: ${selectedFaculty === '__ALL__' ? 'Tất cả Khoa' : selectedFaculty} · ${selectedCohort === '__ALL__' ? 'Tất cả Khóa' : selectedCohort}.`,
    status: 'Cần rà soát',
    createdAt: now,
    updatedAt: now,
    hasTemplate: false,
    sources,
    executiveSummary: `Tổng hợp ${analysis.filteredResponses} phiếu khảo sát (${analysis.likertQuestions.length} câu thang 1–5, ${analysis.yesNoQuestions.length} câu Có/Không, ${analysis.filteredCommentCount} góp ý tự luận có nội dung). ĐTB chung: ${analysis.overall.likertMean?.toFixed(2) ?? '—'}/5 · Hài lòng: ${analysis.overall.satisfiedPct?.toFixed(1) ?? '—'}% · Tỷ lệ "Có": ${analysis.overall.yesPct?.toFixed(1) ?? '—'}%.`,
    columns: firstSheet?.columns || [],
    rows: firstSheet?.rows || [],
    sheets,
  };
}
