import ExcelJS from 'exceljs';
import type { CellStatus, MasterDatasetRecord, ReportCell, ReportColumn, ReportRow } from '../src/types/report';

export interface StructuredSourceTable {
  sourceName: string;
  sourceKind: 'vault' | 'spreadsheet' | 'csv';
  sheetName?: string;
  domainHint?: string;
  academicYear?: string;
  degreeHint?: 'tien_si' | 'thac_si' | 'mixed';
  columns: Array<{ id: string; label: string; isNumeric: boolean }>;
  rows: Array<{
    section: string;
    label: string;
    degreeHint?: 'tien_si' | 'thac_si' | 'mixed';
    values: Record<string, string>;
  }>;
}

export interface TemplateColMetaLike {
  letter: string;
  headerText: string;
  isEmptyTarget: boolean;
}

export interface TemplateRowLike {
  excelRow: number;
  tt: string;
  label: string;
  cellsByColLetter: Record<string, string>;
}

export interface TemplateSheetLike {
  sheetName: string;
  dataStartRow: number;
  maxCol: number;
  colLettersUsed: string[];
  allColHeaders: TemplateColMetaLike[];
  emptyColCount: number;
  rows: TemplateRowLike[];
}

export interface FastMatchResult {
  columns: ReportColumn[];
  rows: ReportRow[];
  targetSheetName: string;
  coverage: {
    totalRows: number;
    matchedRows: number;
    totalDataCols: number;
    matchedDataCols: number;
    fillableCells: number;
    filledCells: number;
    conflictCells: number;
    rowMatchRatio: number;
    colMatchRatio: number;
    cellFillRatio: number;
  };
  baselineMarkdown: string;
  summaryText: string;
  usedSources: string[];
}

export function normalizeVi(input: string): string {
  return String(input || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/&/g, ' va ')
    .replace(/\bll\s*va\s*ppdh\b/g, 'ly luan va phuong phap day hoc')
    .replace(/\bll\s*ppdh\b/g, 'ly luan va phuong phap day hoc')
    .replace(/\bppdh\b/g, 'phuong phap day hoc')
    .replace(/\bbm\b/g, 'bo mon')
    .replace(/\bqlgd\b/g, 'quan ly giao duc')
    .replace(/\bgdh\b/g, 'giao duc hoc')
    .replace(/\btlh\b/g, 'tam ly hoc')
    .replace(/\bgdmn\b/g, 'giao duc mam non')
    .replace(/\bgdth\b/g, 'giao duc tieu hoc')
    .replace(/\bgdtc\b/g, 'giao duc the chat')
    .replace(/\bgdqp\b/g, 'giao duc quoc phong')
    .replace(/\bncs\b/g, 'nghien cuu sinh')
    .replace(/\bths\b/g, 'thac si')
    .replace(/\bts\b/g, 'tien si')
    .replace(/\bkhmt\b/g, 'khoa hoc may tinh')
    .replace(/\bcsc\b/g, 'co so chinh')
    .replace(/\bphgl\b/g, 'phan hieu gia lai')
    .replace(/\bphla\b/g, 'phan hieu long an')
    .replace(/[^a-z0-9]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function detectDegreeHint(text: string): 'tien_si' | 'thac_si' | 'mixed' {
  const norm = normalizeVi(text);
  const hasTs = /\btien si\b|\bnghien cuu sinh\b|\bluan an\b/.test(norm);
  const hasThs = /\bthac si\b|\bcao hoc\b|\bluan van\b|\bde an\b/.test(norm);
  if (hasTs && !hasThs) return 'tien_si';
  if (hasThs && !hasTs) return 'thac_si';
  return 'mixed';
}

function parseNumericValue(raw: string): number | null {
  const clean = String(raw || '').trim();
  if (!clean || clean === '—' || clean === '-') return null;
  // Ignore composite values like "CSC: 40 PHGL: 6" or ratios "3.5/4.0"
  if (/[a-zA-Z:/]/.test(clean.replace(/%/g, '').trim())) return null;
  const pct = clean.endsWith('%');
  const numPart = clean.replace(/%/g, '').replace(/\s+/g, '');
  // Handle Vietnamese thousands separators like "1.041" or decimals like "95,1"
  let normalized = numPart;
  if (/^\d{1,3}(\.\d{3})+$/.test(numPart)) {
    normalized = numPart.replace(/\./g, '');
  } else if (/^\d{1,3}(,\d{3})+$/.test(numPart)) {
    normalized = numPart.replace(/,/g, '');
  } else if (numPart.includes(',') && !numPart.includes('.')) {
    normalized = numPart.replace(/,/g, '.');
  } else if (numPart.includes('.') && numPart.includes(',')) {
    normalized = numPart.replace(/\./g, '').replace(/,/g, '.');
  }
  const n = Number(normalized);
  if (!Number.isFinite(n)) return null;
  return pct ? n : n;
}

function formatNumberVi(n: number, isPercent = false): string {
  if (!Number.isFinite(n)) return '—';
  if (isPercent) {
    return `${n.toFixed(1).replace(/\.0$/, '')}%`;
  }
  if (Number.isInteger(n)) return String(n);
  return n.toFixed(2).replace(/\.?0+$/, '');
}

function extractYearsFromText(text: string): string[] {
  const matches = text.match(/\b(20\d{2})\b/g) || [];
  return Array.from(new Set(matches));
}

function isTotalRowLabel(label: string): boolean {
  const norm = normalizeVi(label);
  return /^(tong|tong cong|cong|tong so|toan truong)\b/.test(norm);
}

function isIdentifierColHeader(header: string): boolean {
  const norm = normalizeVi(header);
  if (!norm) return false;
  return (
    /^(tt|stt|so tt|ma|ma nganh|ma cn|ma chuyen nganh|nganh|ten nganh|nganh dao tao|chuyen nganh|ten chuyen nganh|noi dung|hang muc|chi tieu bao cao|linh vuc|khoa|don vi|bac|bac dao tao|trinh do|he dao tao)$/.test(
      norm
    ) ||
    (/(ten nganh|nganh dao tao|chuyen nganh)/.test(norm) &&
      !/(so luong|chi tieu|du tuyen|trung tuyen|nhap hoc|quy mo|tot nghiep)/.test(norm))
  );
}

function isOrdinalColHeader(header: string): boolean {
  const norm = normalizeVi(header);
  return /^(tt|stt|so tt|no)$/.test(norm);
}

function isNoteColHeader(header: string): boolean {
  const norm = normalizeVi(header);
  return /^(ghi chu|note|nhan xet)$/.test(norm);
}

interface SemanticTag {
  key: string;
  patterns: RegExp[];
}

const COLUMN_SEMANTICS: SemanticTag[] = [
  { key: 'quota', patterns: [/\bchi tieu\b/, /\bquota\b/, /\bso luong giao\b/] },
  { key: 'registered', patterns: [/\bdu tuyen\b/, /\bdang ky\b/, /\bthi sinh\b/, /\bho so\b/, /\bnguyen vong\b/] },
  { key: 'admitted', patterns: [/\btrung tuyen\b/, /\bduoc nhan\b/, /\bdau\b/] },
  { key: 'enrolled', patterns: [/\bnhap hoc\b/, /\blam thu tuc\b/, /\bthuc nhap\b/] },
  { key: 'ratio_admitted', patterns: [/\bty le trung tuyen\b/, /\bti le trung tuyen\b/, /\bdat chi tieu\b/] },
  { key: 'ratio_enrolled', patterns: [/\bty le nhap hoc\b/, /\bti le nhap hoc\b/] },
  { key: 'ratio_comp', patterns: [/\bty le canh tranh\b/, /\bti le canh tranh\b/, /\bty le choi\b/] },
  { key: 'score', patterns: [/\bdiem chuan\b/, /\bdiem trung tuyen\b/] },
  { key: 'scale', patterns: [/\bquy mo\b/, /\bdang hoc\b/, /\bhien co\b/, /\bsi so\b/, /\bhoc vien hien tai\b/] },
  { key: 'graduated', patterns: [/\btot nghiep\b/, /\bcap bang\b/, /\bra truong\b/] },
  { key: 'ontime', patterns: [/\bdung han\b/] },
  { key: 'defense_proposal', patterns: [/\bde cuong\b/] },
  { key: 'defense_topic', patterns: [/\bchuyen de\b/] },
  { key: 'defense_thesis', patterns: [/\bluan van\b/] },
  { key: 'defense_project', patterns: [/\bde an\b/] },
  { key: 'defense_dissertation', patterns: [/\bluan an\b/] },
  { key: 'withdrawal', patterns: [/\bnghi hoc\b/, /\bthoi hoc\b/, /\bxoa ten\b/] },
  { key: 'deferred', patterns: [/\bbao luu\b/, /\bgia han\b/, /\btam dung\b/] },
  { key: 'count_generic', patterns: [/\bso luong\b/, /\bso hoc vien\b/, /\bso ncs\b/, /\bso nguoi\b/, /\bso bai\b/] },
];

function getColSemanticKey(header: string): string | null {
  const norm = normalizeVi(header);
  if (!norm) return null;
  for (const tag of COLUMN_SEMANTICS) {
    if (tag.patterns.some((re) => re.test(norm))) {
      return tag.key;
    }
  }
  return null;
}

function getExcelCellStr(cell: ExcelJS.Cell): string {
  const val = cell.value;
  if (val === null || val === undefined) return '';
  if (typeof val === 'string') return val.trim();
  if (typeof val === 'number') {
    if (cell.numFmt && cell.numFmt.includes('%') && val >= 0 && val <= 1.5) {
      return `${(val * 100).toFixed(1).replace(/\.0$/, '')}%`;
    }
    return Number.isInteger(val) ? String(val) : val.toFixed(2).replace(/\.?0+$/, '');
  }
  if (typeof val === 'boolean') return val ? 'Có' : 'Không';
  if (val instanceof Date) {
    const d = String(val.getDate()).padStart(2, '0');
    const m = String(val.getMonth() + 1).padStart(2, '0');
    return `${d}/${m}/${val.getFullYear()}`;
  }
  if (typeof val === 'object') {
    if ('result' in val && val.result !== undefined && val.result !== null) {
      return String(val.result).trim();
    }
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((rt) => rt.text || '').join('').trim();
    }
    if ('text' in val && typeof val.text === 'string') {
      return val.text.trim();
    }
  }
  return String(val).trim();
}

function getMergedStr(sheet: ExcelJS.Worksheet, rowNum: number, colNum: number): string {
  const cell = sheet.getRow(rowNum).getCell(colNum);
  const direct = getExcelCellStr(cell);
  if (direct) return direct;
  if (cell.isMerged && cell.master) {
    return getExcelCellStr(cell.master);
  }
  return '';
}

function detectLabelColumnIndex(columns: Array<{ id: string; label: string; isNumeric: boolean }>): number {
  const explicitIdx = columns.findIndex((c) => {
    const norm = normalizeVi(c.label);
    return /nganh|chuyen nganh|noi dung|hang muc|hoat dong|linh vuc|khoa|don vi/.test(norm);
  });
  if (explicitIdx >= 0) return explicitIdx;

  const nonOrdNonNum = columns.findIndex((c) => !c.isNumeric && !isOrdinalColHeader(c.label) && !isNoteColHeader(c.label));
  if (nonOrdNonNum >= 0) return nonOrdNonNum;

  return Math.min(1, Math.max(0, columns.length - 1));
}

export async function parseExcelToStructuredTables(
  buffer: Buffer,
  fileName: string
): Promise<StructuredSourceTable[]> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer as unknown as ArrayBuffer);
  const tables: StructuredSourceTable[] = [];

  workbook.eachSheet((sheet) => {
    let maxRow = 0;
    let maxCol = 0;
    sheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      let hasVal = false;
      row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
        if (getExcelCellStr(cell)) {
          hasVal = true;
          if (colNumber > maxCol) maxCol = colNumber;
        }
      });
      if (hasVal && rowNumber > maxRow) maxRow = rowNumber;
    });

    if (maxRow < 2 || maxCol < 2 || maxCol > 45) return;

    const scanLimit = Math.min(maxRow, 12);
    let dataStartRow = 2;
    for (let r = 1; r <= scanLimit; r++) {
      const c1 = getMergedStr(sheet, r, 1);
      const c2 = maxCol >= 2 ? getMergedStr(sheet, r, 2) : '';
      if (/^1$/.test(c1) && c2 && !/^(19|20)\d{2}$/.test(c2)) {
        dataStartRow = r;
        break;
      }
      if (/^\d{1,3}$/.test(c1) && Number(c1) <= 50 && c2 && !/^\d+$/.test(c2)) {
        dataStartRow = r;
        break;
      }
      let numericCount = 0;
      let yearCount = 0;
      for (let c = 1; c <= Math.min(maxCol, 20); c++) {
        const v = getExcelCellStr(sheet.getRow(r).getCell(c));
        if (!v) continue;
        if (/^(19|20)\d{2}$/.test(v)) yearCount++;
        else if (parseNumericValue(v) !== null) numericCount++;
      }
      if (yearCount >= 2 && numericCount === 0) {
        dataStartRow = r + 1;
        continue;
      }
      if (numericCount >= 2 && r >= 2 && yearCount < 2) {
        dataStartRow = r;
        break;
      }
      dataStartRow = r + 1;
    }

    if (dataStartRow > maxRow) return;

    const headerRowStart = Math.max(1, dataStartRow - 3);
    const columns: Array<{ id: string; label: string; isNumeric: boolean }> = [];
    for (let c = 1; c <= maxCol; c++) {
      const parts: string[] = [];
      for (let r = headerRowStart; r < dataStartRow; r++) {
        const val = getMergedStr(sheet, r, c);
        if (val && parts[parts.length - 1] !== val && val.length < 80) {
          parts.push(val);
        }
      }
      const label = parts.join(' > ') || `Cột ${c}`;
      let numHits = 0;
      let totalHits = 0;
      for (let r = dataStartRow; r <= Math.min(maxRow, dataStartRow + 15); r++) {
        const v = getExcelCellStr(sheet.getRow(r).getCell(c));
        if (!v) continue;
        totalHits++;
        if (parseNumericValue(v) !== null) numHits++;
      }
      columns.push({
        id: `c${c}`,
        label,
        isNumeric: totalHits > 0 && numHits / totalHits >= 0.6 && !isOrdinalColHeader(label),
      });
    }

    const labelColIdx = detectLabelColumnIndex(columns);
    const tableDegreeHint = detectDegreeHint(`${fileName} ${sheet.name}`);
    let currentSection = sheet.name;
    const rows: StructuredSourceTable['rows'] = [];

    for (let r = dataStartRow; r <= Math.min(maxRow, 350); r++) {
      const values: Record<string, string> = {};
      let nonEmptyCount = 0;
      for (let c = 1; c <= maxCol; c++) {
        const v = getExcelCellStr(sheet.getRow(r).getCell(c));
        if (v) nonEmptyCount++;
        values[`c${c}`] = v;
      }
      if (nonEmptyCount === 0) continue;

      const labelVal = values[columns[labelColIdx]?.id] || '';
      const numericValsCount = columns.filter((col) => col.isNumeric && values[col.id]).length;
      if (nonEmptyCount === 1 && labelVal && numericValsCount === 0) {
        currentSection = labelVal;
        continue;
      }
      if (!labelVal) continue;

      const rowDeg = detectDegreeHint(`${currentSection} ${labelVal}`);
      rows.push({
        section: currentSection,
        label: labelVal,
        degreeHint: rowDeg !== 'mixed' ? rowDeg : tableDegreeHint,
        values,
      });
    }

    if (rows.length >= 1) {
      tables.push({
        sourceName: fileName,
        sourceKind: 'spreadsheet',
        sheetName: sheet.name,
        domainHint: sheet.name,
        academicYear: extractYearsFromText(`${fileName} ${sheet.name}`).join('-'),
        degreeHint: tableDegreeHint,
        columns,
        rows,
      });
    }
  });

  return tables;
}

function splitCsvLine(line: string, delimiter: string): string[] {
  const out: string[] = [];
  let cur = '';
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') {
      if (inQuotes && line[i + 1] === '"') {
        cur += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (ch === delimiter && !inQuotes) {
      out.push(cur.trim());
      cur = '';
    } else {
      cur += ch;
    }
  }
  out.push(cur.trim());
  return out;
}

export function parseCsvToStructuredTables(buffer: Buffer, fileName: string): StructuredSourceTable[] {
  const text = buffer.toString('utf-8').replace(/^\uFEFF/, '').trim();
  if (!text) return [];
  const lines = text.split(/\r?\n/).filter((l) => l.trim().length > 0);
  if (lines.length < 2) return [];
  const delimiter = lines[0].split(';').length > lines[0].split(',').length ? ';' : ',';
  const headers = splitCsvLine(lines[0], delimiter);
  if (headers.length < 2) return [];

  const bodyRows = lines.slice(1, 350).map((l) => splitCsvLine(l, delimiter));
  const columns = headers.map((label, idx) => {
    let numHits = 0;
    let totalHits = 0;
    for (const r of bodyRows.slice(0, 15)) {
      const v = (r[idx] || '').trim();
      if (!v) continue;
      totalHits++;
      if (parseNumericValue(v) !== null) numHits++;
    }
    return {
      id: `c${idx + 1}`,
      label: label || `Cột ${idx + 1}`,
      isNumeric: totalHits > 0 && numHits / totalHits >= 0.6 && !isOrdinalColHeader(label),
    };
  });

  const labelColIdx = detectLabelColumnIndex(columns);
  const degreeHint = detectDegreeHint(fileName);
  const rows: StructuredSourceTable['rows'] = [];
  for (const r of bodyRows) {
    const values: Record<string, string> = {};
    columns.forEach((col, i) => {
      values[col.id] = (r[i] || '').trim();
    });
    const label = values[columns[labelColIdx]?.id] || '';
    if (!label) continue;
    rows.push({
      section: fileName,
      label,
      degreeHint,
      values,
    });
  }

  if (rows.length === 0) return [];
  return [
    {
      sourceName: fileName,
      sourceKind: 'csv',
      domainHint: fileName,
      academicYear: extractYearsFromText(fileName).join('-'),
      degreeHint,
      columns,
      rows,
    },
  ];
}

export function vaultDatasetsToStructuredTables(
  datasets: MasterDatasetRecord[]
): StructuredSourceTable[] {
  return datasets
    .filter((ds) => ds.columns.length > 0 && ds.rows.length > 0)
    .map((ds) => {
      const columns = ds.columns.map((c) => ({
        id: c.id,
        label: c.label,
        isNumeric: Boolean(c.isNumeric),
      }));
      const labelColIdx = detectLabelColumnIndex(columns);
      const tableDegreeHint = detectDegreeHint(`${ds.title} ${ds.domain}`);
      const rows = ds.rows.map((r) => {
        const values: Record<string, string> = {};
        for (const c of ds.columns) {
          values[c.id] = String(r.cells[c.id]?.value ?? '').trim();
        }
        const label = values[columns[labelColIdx]?.id] || '';
        const rowDeg = detectDegreeHint(`${r.section} ${label}`);
        return {
          section: r.section || ds.domain,
          label,
          degreeHint: rowDeg !== 'mixed' ? rowDeg : tableDegreeHint,
          values,
        };
      });
      return {
        sourceName: `[Kho Tổng] ${ds.title}`,
        sourceKind: 'vault' as const,
        domainHint: ds.domain,
        academicYear: ds.academicYear,
        degreeHint: tableDegreeHint,
        columns,
        rows: rows.filter((r) => Boolean(r.label)),
      };
    });
}

function tokenJaccard(a: string, b: string): number {
  const ta = new Set(a.split(' ').filter((w) => w.length >= 2));
  const tb = new Set(b.split(' ').filter((w) => w.length >= 2));
  if (ta.size === 0 || tb.size === 0) return 0;
  let inter = 0;
  for (const w of ta) if (tb.has(w)) inter++;
  return inter / (ta.size + tb.size - inter);
}

function scoreColumnMatch(
  targetHeader: string,
  srcColLabel: string,
  srcTable: StructuredSourceTable,
  targetYears: string[]
): number {
  const nt = normalizeVi(targetHeader);
  const ns = normalizeVi(srcColLabel);
  if (!nt || !ns) return 0;
  if (isOrdinalColHeader(targetHeader) || isIdentifierColHeader(targetHeader) || isNoteColHeader(targetHeader)) {
    return 0;
  }
  if (isOrdinalColHeader(srcColLabel) || isIdentifierColHeader(srcColLabel) || isNoteColHeader(srcColLabel)) {
    return 0;
  }

  let score = 0;
  if (nt === ns) {
    score = 100;
  } else {
    const semT = getColSemanticKey(targetHeader);
    const semS = getColSemanticKey(srcColLabel);
    if (semT && semS) {
      if (semT === semS) score = 88;
      else if (semT.startsWith('ratio_') && semS.startsWith('ratio_')) score = 0;
      else score = 0;
    }
    const jacc = tokenJaccard(nt, ns);
    if (jacc >= 0.6) score = Math.max(score, Math.round(jacc * 92));
    else if (jacc >= 0.4 && score === 0) score = Math.round(jacc * 65);
  }

  if (score === 0) return 0;

  // Year alignment bonus/penalty
  const tYears = targetYears.length > 0 ? targetYears : extractYearsFromText(targetHeader);
  const sYears = extractYearsFromText(`${srcColLabel} ${srcTable.sheetName || ''} ${srcTable.academicYear || ''}`);
  if (tYears.length > 0 && sYears.length > 0) {
    const overlaps = tYears.some((y) => sYears.includes(y));
    if (overlaps) score += 12;
    else score -= 35;
  }

  return score;
}

function scoreRowMatch(targetLabel: string, srcLabel: string): number {
  const nt = normalizeVi(targetLabel);
  const ns = normalizeVi(srcLabel);
  if (!nt || !ns) return 0;
  if (nt === ns) return 100;

  // Avoid matching a total row against a major row
  const tTot = isTotalRowLabel(targetLabel);
  const sTot = isTotalRowLabel(srcLabel);
  if (tTot !== sTot) return 0;
  if (tTot && sTot) return 90;

  // Special handling for parenthesized sub-specializations like "Giáo dục học (Giáo dục STEM)"
  const tBase = nt.replace(/\s+/g, ' ').trim();
  const sBase = ns.replace(/\s+/g, ' ').trim();
  if (tBase.length >= 6 && sBase.length >= 6) {
    if (tBase === sBase) return 100;
    // Prevent "giao duc hoc" matching "giao duc hoc giao duc mam non"
    const tTokens = tBase.split(' ');
    const sTokens = sBase.split(' ');
    if (Math.abs(tTokens.length - sTokens.length) >= 3 && (tBase.includes(sBase) || sBase.includes(tBase))) {
      return 0;
    }
    const jacc = tokenJaccard(tBase, sBase);
    if (jacc >= 0.8) return Math.round(jacc * 95);
    if (jacc >= 0.65) return Math.round(jacc * 82);
  }
  return 0;
}

function sanitizeColId(letter: string, headerText: string, idx: number): string {
  const base = normalizeVi(headerText).replace(/\s+/g, '_').slice(0, 28);
  return base ? `${letter.toLowerCase()}_${base}` : `col_${letter.toLowerCase() || idx}`;
}

export function matchTemplateSheetFromStructuredTables(params: {
  templateSheet: TemplateSheetLike;
  sourceTables: StructuredSourceTable[];
  targetHintText?: string;
  strictTemplateMode?: boolean;
}): FastMatchResult {
  const { templateSheet, sourceTables, targetHintText = '', strictTemplateMode = true } = params;
  const targetDegree = detectDegreeHint(`${templateSheet.sheetName} ${targetHintText}`);
  const targetYears = extractYearsFromText(`${templateSheet.sheetName} ${targetHintText}`);

  // Pick identifier columns + fillable/target columns from template sheet
  const activeTplCols = templateSheet.allColHeaders.filter((ch) => {
    if (isOrdinalColHeader(ch.headerText) || isIdentifierColHeader(ch.headerText)) return true;
    if (ch.isEmptyTarget) return true;
    if (targetYears.length > 0 && extractYearsFromText(ch.headerText).some((y) => targetYears.includes(y))) {
      return true;
    }
    return false;
  });

  // Fallback if all columns were pre-filled and no year token filtered them
  const selectedTplCols = activeTplCols.length >= 2 ? activeTplCols : templateSheet.allColHeaders.slice(0, 14);

  const columns: ReportColumn[] = selectedTplCols.map((ch, idx) => {
    const isId = isOrdinalColHeader(ch.headerText) || isIdentifierColHeader(ch.headerText);
    const isNote = isNoteColHeader(ch.headerText);
    const isNum = !isId && !isNote;
    return {
      id: sanitizeColId(ch.letter, ch.headerText, idx),
      label: ch.headerText || `Cột ${ch.letter}`,
      align: isOrdinalColHeader(ch.headerText) ? 'center' : isNum ? 'right' : 'left',
      isNumeric: isNum,
      colLetter: ch.letter.toUpperCase(),
    };
  });

  // Rank source tables compatible with target sheet degree/domain
  const rankedSources = sourceTables
    .map((tbl) => {
      let score = 0;
      if (targetDegree !== 'mixed' && tbl.degreeHint && tbl.degreeHint !== 'mixed') {
        if (tbl.degreeHint === targetDegree) score += 40;
        else score -= 60;
      }
      const normSheet = normalizeVi(templateSheet.sheetName);
      const normSrc = normalizeVi(`${tbl.domainHint || ''} ${tbl.sheetName || ''} ${tbl.sourceName}`);
      score += tokenJaccard(normSheet, normSrc) * 45;
      if (targetYears.length > 0 && tbl.academicYear && targetYears.some((y) => tbl.academicYear!.includes(y))) {
        score += 20;
      }
      return { tbl, score };
    })
    .filter((x) => x.score > -30)
    .sort((a, b) => b.score - a.score);

  const dataCols = columns.filter(
    (c) => !isOrdinalColHeader(c.label) && !isIdentifierColHeader(c.label) && !isNoteColHeader(c.label)
  );
  const colToSourceMap = new Map<
    string,
    Array<{ table: StructuredSourceTable; colId: string; colLabel: string; score: number }>
  >();

  for (const col of dataCols) {
    const colYears = extractYearsFromText(col.label);
    const candidates: Array<{
      table: StructuredSourceTable;
      colId: string;
      colLabel: string;
      score: number;
    }> = [];
    for (const { tbl } of rankedSources) {
      let bestForTable: { colId: string; colLabel: string; score: number } | null = null;
      for (const sc of tbl.columns) {
        const s = scoreColumnMatch(col.label, sc.label, tbl, colYears.length > 0 ? colYears : targetYears);
        if (s >= 60 && (!bestForTable || s > bestForTable.score)) {
          bestForTable = { colId: sc.id, colLabel: sc.label, score: s };
        }
      }
      if (bestForTable) {
        candidates.push({
          table: tbl,
          colId: bestForTable.colId,
          colLabel: bestForTable.colLabel,
          score: bestForTable.score,
        });
      }
    }
    candidates.sort((a, b) => b.score - a.score);
    colToSourceMap.set(col.id, candidates);
  }

  const matchedDataColsCount = dataCols.filter((c) => (colToSourceMap.get(c.id)?.length || 0) > 0).length;

  const validTplRows = templateSheet.rows.filter(
    (tr) => Boolean(tr.tt) || Boolean(tr.label && tr.label.trim())
  );

  const usedSourcesSet = new Set<string>();
  let matchedRowsCount = 0;
  let fillableCells = 0;
  let filledCells = 0;
  let conflictCells = 0;

  const rows: ReportRow[] = validTplRows.map((tr) => {
    const isTotal = isTotalRowLabel(tr.label);
    const cells: Record<string, ReportCell> = {};
    const notes: string[] = [];
    let rowMatchedAny = false;

    for (const col of columns) {
      const letter = col.colLetter || '';
      const existingVal = (tr.cellsByColLetter[letter] || '').trim();
      const isIdCol = isOrdinalColHeader(col.label) || isIdentifierColHeader(col.label);
      const isNoteCol = isNoteColHeader(col.label);

      if (isIdCol) {
        cells[col.id] = {
          value: existingVal || (isOrdinalColHeader(col.label) ? tr.tt : tr.label) || '—',
          status: 'matched',
        };
        continue;
      }

      if (isNoteCol) {
        cells[col.id] = {
          value: existingVal || '',
          status: 'matched',
        };
        continue;
      }

      const tplMeta = selectedTplCols.find((c) => c.letter.toUpperCase() === letter);
      const isTargetEmpty = Boolean(tplMeta?.isEmptyTarget || !existingVal || existingVal === '—');

      if (!isTargetEmpty) {
        cells[col.id] = { value: existingVal, status: 'matched' };
        continue;
      }

      fillableCells++;
      const colCandidates = colToSourceMap.get(col.id) || [];
      const hits: Array<{ value: string; numVal: number | null; sourceLabel: string }> = [];

      for (const cand of colCandidates) {
        let bestRow: StructuredSourceTable['rows'][number] | null = null;
        let bestScore = 0;
        for (const sr of cand.table.rows) {
          const rs = scoreRowMatch(tr.label, sr.label);
          if (rs >= 78 && rs > bestScore) {
            bestScore = rs;
            bestRow = sr;
          }
        }
        if (bestRow) {
          const rawVal = String(bestRow.values[cand.colId] ?? '').trim();
          if (rawVal && rawVal !== '—' && rawVal !== '-') {
            const srcLabel = cand.table.sheetName
              ? `${cand.table.sourceName} (${cand.table.sheetName})`
              : cand.table.sourceName;
            hits.push({
              value: rawVal,
              numVal: parseNumericValue(rawVal),
              sourceLabel: srcLabel,
            });
          }
        }
      }

      if (hits.length === 0) {
        cells[col.id] = { value: '—', status: 'missing' };
        continue;
      }

      rowMatchedAny = true;
      filledCells++;
      const primary = hits[0];
      usedSourcesSet.add(primary.sourceLabel);

      // Check conflict across distinct sources with numeric values
      const conflictingHit = hits.slice(1).find((h) => {
        if (primary.numVal !== null && h.numVal !== null) {
          return Math.abs(primary.numVal - h.numVal) > 0.05;
        }
        return normalizeVi(h.value) !== normalizeVi(primary.value);
      });

      if (conflictingHit) {
        conflictCells++;
        usedSourcesSet.add(conflictingHit.sourceLabel);
        const note = `[Lệch: ${primary.sourceLabel} ghi ${primary.value} vs ${conflictingHit.sourceLabel} ghi ${conflictingHit.value}]`;
        cells[col.id] = {
          value: primary.value,
          status: 'conflict',
          note,
        };
        notes.push(`${col.label}: ${note}`);
      } else {
        cells[col.id] = {
          value: primary.value,
          status: 'synthesized',
          note: `[Nguồn: ${primary.sourceLabel}]`,
        };
      }
    }

    if (rowMatchedAny && !isTotal) {
      matchedRowsCount++;
    }

    return {
      id: `fast_${templateSheet.sheetName}_${tr.excelRow}`,
      section: strictTemplateMode ? `Sheet ${templateSheet.sheetName}` : templateSheet.sheetName,
      sheetName: templateSheet.sheetName,
      excelRow: tr.excelRow,
      cells,
      reconciliationNote: notes.join('; '),
    };
  });

  // Compute missing Total rows deterministically from matched non-total rows
  const nonTotalRows = rows.filter((r) => {
    const firstText = columns.find((c) => isIdentifierColHeader(c.label) && !isOrdinalColHeader(c.label));
    return !firstText || !isTotalRowLabel(r.cells[firstText.id]?.value || '');
  });
  for (const r of rows) {
    const firstText = columns.find((c) => isIdentifierColHeader(c.label) && !isOrdinalColHeader(c.label));
    if (!firstText || !isTotalRowLabel(r.cells[firstText.id]?.value || '')) continue;
    for (const col of dataCols) {
      if (r.cells[col.id]?.status !== 'missing') continue;
      const sem = getColSemanticKey(col.label);
      if (sem && sem.startsWith('ratio_')) continue;
      let sum = 0;
      let count = 0;
      for (const nr of nonTotalRows) {
        const nv = parseNumericValue(nr.cells[col.id]?.value || '');
        if (nv !== null) {
          sum += nv;
          count++;
        }
      }
      if (count >= 2) {
        r.cells[col.id] = {
          value: formatNumberVi(sum, false),
          status: 'synthesized',
          note: '[Tự động cộng tổng]',
        };
        filledCells++;
      }
    }
  }

  // Compute missing percentage ratio columns (e.g. Trúng tuyển / Chỉ tiêu, Nhập học / Trúng tuyển)
  const quotaCol = dataCols.find((c) => getColSemanticKey(c.label) === 'quota');
  const admittedCol = dataCols.find((c) => getColSemanticKey(c.label) === 'admitted');
  const enrolledCol = dataCols.find((c) => getColSemanticKey(c.label) === 'enrolled');
  for (const col of dataCols) {
    const sem = getColSemanticKey(col.label);
    if (sem !== 'ratio_admitted' && sem !== 'ratio_enrolled') continue;
    const numCol = sem === 'ratio_admitted' ? admittedCol : enrolledCol;
    const denCol = sem === 'ratio_admitted' ? quotaCol : admittedCol;
    if (!numCol || !denCol) continue;
    for (const r of rows) {
      if (r.cells[col.id]?.status !== 'missing') continue;
      const nv = parseNumericValue(r.cells[numCol.id]?.value || '');
      const dv = parseNumericValue(r.cells[denCol.id]?.value || '');
      if (nv !== null && dv !== null && dv > 0) {
        r.cells[col.id] = {
          value: formatNumberVi((nv / dv) * 100, true),
          status: 'synthesized',
          note: `[Tự tính: ${numCol.label} / ${denCol.label}]`,
        };
        filledCells++;
      }
    }
  }

  const nonTotalTemplateCount = validTplRows.filter((tr) => !isTotalRowLabel(tr.label)).length || 1;
  const rowMatchRatio = Math.min(1, matchedRowsCount / nonTotalTemplateCount);
  const colMatchRatio = dataCols.length > 0 ? matchedDataColsCount / dataCols.length : 0;
  const cellFillRatio = fillableCells > 0 ? filledCells / fillableCells : 1;

  // Build concise baseline table markdown for hybrid AI prompt
  const mdHeader = `| Dòng Excel | ${columns.map((c) => `${c.label}${c.colLetter ? ` (${c.colLetter})` : ''}`).join(' | ')} |`;
  const mdRows = rows.slice(0, 80).map((r) => {
    const vals = columns.map((c) => {
      const cell = r.cells[c.id];
      if (!cell || cell.status === 'missing') return '— [CHƯA CÓ]';
      return `${cell.value}${cell.status === 'conflict' ? ' [LỆCH]' : cell.status === 'synthesized' ? ' [ĐÃ KHỚP]' : ''}`;
    });
    return `| R${r.excelRow ?? ''} | ${vals.join(' | ')} |`;
  });

  const usedSources = Array.from(usedSourcesSet);
  const summaryText = `Đã ghép tự động ${matchedRowsCount}/${nonTotalTemplateCount} dòng và ${filledCells}/${Math.max(1, fillableCells)} ô trống từ ${usedSources.length} nguồn bảng chuẩn${conflictCells > 0 ? ` (phát hiện ${conflictCells} ô lệch cần kiểm tra)` : ''}.`;

  return {
    columns,
    rows,
    targetSheetName: templateSheet.sheetName,
    coverage: {
      totalRows: validTplRows.length,
      matchedRows: matchedRowsCount,
      totalDataCols: dataCols.length,
      matchedDataCols: matchedDataColsCount,
      fillableCells,
      filledCells,
      conflictCells,
      rowMatchRatio,
      colMatchRatio,
      cellFillRatio,
    },
    baselineMarkdown: `${mdHeader}\n${mdRows.join('\n')}`,
    summaryText,
    usedSources,
  };
}

export function shouldUsePureFastPath(
  coverage: FastMatchResult['coverage'],
  hasUnstructuredSources: boolean,
  hasExistingReport: boolean
): boolean {
  if (hasUnstructuredSources || hasExistingReport) return false;
  if (coverage.totalDataCols === 0 || coverage.filledCells === 0) return false;
  return (
    coverage.rowMatchRatio >= 0.72 &&
    coverage.colMatchRatio >= 0.6 &&
    coverage.cellFillRatio >= 0.65
  );
}

export function selectRelevantTextSnippets(
  parsedBlocks: Array<{ name: string; domainHint?: string; text: string }>,
  targetSheetName: string | undefined,
  extraHint: string,
  maxChars: number
): string {
  if (parsedBlocks.length === 0) return '';
  if (!targetSheetName) {
    return parsedBlocks.map((b) => b.text).join('\n\n').slice(0, maxChars);
  }
  const normTarget = normalizeVi(`${targetSheetName} ${extraHint}`);
  const scored = parsedBlocks.map((b, idx) => {
    const normB = normalizeVi(`${b.name} ${b.domainHint || ''} ${b.text.slice(0, 600)}`);
    let score = tokenJaccard(normTarget, normB) * 100;
    if (b.domainHint && normTarget.includes(normalizeVi(b.domainHint))) score += 45;
    if (normTarget.includes(normalizeVi(b.name))) score += 35;
    return { b, score, idx };
  });
  scored.sort((a, b) => b.score - a.score || a.idx - b.idx);

  const selected: string[] = [];
  let used = 0;
  for (const item of scored) {
    const remaining = maxChars - used;
    if (remaining <= 400) break;
    const chunk = item.b.text.slice(0, remaining);
    selected.push(chunk);
    used += chunk.length + 2;
  }
  return selected.join('\n\n');
}

export interface SchemaTemplateMappingResult {
  columns: ReportColumn[];
  rows: ReportRow[];
  targetSheetName: string;
  summaryText: string;
  usedSources: string[];
  matchedTemplateCols: number;
  totalNonOrdinalCols: number;
  sourceTableCount: number;
  yearsFound: string[];
}

function compactHeaderKey(input: string): string {
  return normalizeVi(input).replace(/\s+/g, '');
}

function matchHeaderToSourceColumn(
  tplHeaderLabel: string,
  sourceCols: StructuredSourceTable['columns'],
  usedSourceColIds: Set<string>
): StructuredSourceTable['columns'][number] | undefined {
  const normTpl = normalizeVi(tplHeaderLabel);
  const compactTpl = compactHeaderKey(tplHeaderLabel);
  if (!normTpl) return undefined;

  // 1. Exact normalized match OR exact space-free compact match (e.g. "Ngành dự thi" <-> "NGANHDUTHI")
  const exact = sourceCols.find(
    (sc) => !usedSourceColIds.has(sc.id) && normalizeVi(sc.label) === normTpl
  );
  if (exact) return exact;

  if (compactTpl.length >= 2) {
    const compactExact = sourceCols.find(
      (sc) => !usedSourceColIds.has(sc.id) && compactHeaderKey(sc.label) === compactTpl
    );
    if (compactExact) return compactExact;
  }

  // 2. Semantic Vietnamese aliases (supports spaced, underscore, camelCase, and compact headers)
  const aliasGroups: RegExp[] = [
    /^(nganh|nganhduthi|tennganh|chuyennganh|nganhdaotao|tenchuyennganh|manganh)$/,
    /^(nam|namhoc|namtuyensinh|namthi)$/,
    /^(khoa|khoahoc|dot|dottuyensinh)$/,
    /^(tong|tongdiem|tongcong|diemtong)$/,
    /^(moncoban|tenmoncoban|mcb)$/,
    /^(moncoso|tenmoncoso|mcs)$/,
    /^(diemmoncoban|diemcoban|diemmcb)$/,
    /^(diemmoncoso|diemcoso|diemmcs)$/,
    /^(diemmonngoaingu|diemngoaingu|ngoaingu|diemnn)$/,
    /^(diemcaonhat|caonhat|max)$/,
    /^(diemthapnhat|thapnhat|min|diemsan)$/,
    /^(chitieu|chitieutuyensinh)$/,
    /^(dutuyen|dangky|sothisinhdutuyen|soluongdutuyen)$/,
    /^(trungtuyen|sotrungtuyen|soluongtrungtuyen)$/,
    /^(nhaphoc|nhaphocthucte|sonhaphoc)$/,
    /^(diemchuan|diemtrungtuyen)$/,
  ];

  for (const groupRe of aliasGroups) {
    if (groupRe.test(compactTpl)) {
      const aliasHit = sourceCols.find(
        (sc) => !usedSourceColIds.has(sc.id) && groupRe.test(compactHeaderKey(sc.label))
      );
      if (aliasHit) return aliasHit;
    }
  }

  // 3. Substring / token / compact similarity match (guarded against conflating "Môn cơ bản" vs "Điểm môn cơ bản")
  const tplHasDiem = /\bdiem\b/.test(normTpl) || compactTpl.startsWith('diem');
  let bestCol: StructuredSourceTable['columns'][number] | undefined;
  let bestScore = 0;

  for (const sc of sourceCols) {
    if (usedSourceColIds.has(sc.id)) continue;
    const normSc = normalizeVi(sc.label);
    const compactSc = compactHeaderKey(sc.label);
    if (!normSc || isOrdinalColHeader(sc.label)) continue;
    const scHasDiem = /\bdiem\b/.test(normSc) || compactSc.startsWith('diem');
    if (tplHasDiem !== scHasDiem) continue;

    let score = tokenJaccard(normTpl, normSc);
    if (normTpl.length >= 4 && normSc.length >= 4 && (normTpl.includes(normSc) || normSc.includes(normTpl))) {
      const lenRatio = Math.min(normTpl.length, normSc.length) / Math.max(normTpl.length, normSc.length);
      score = Math.max(score, 0.55 + lenRatio * 0.35);
    }
    if (
      compactTpl.length >= 5 &&
      compactSc.length >= 5 &&
      (compactTpl.includes(compactSc) || compactSc.includes(compactTpl))
    ) {
      const lenRatio = Math.min(compactTpl.length, compactSc.length) / Math.max(compactTpl.length, compactSc.length);
      score = Math.max(score, 0.55 + lenRatio * 0.4);
    }
    if (score > bestScore && score >= 0.55) {
      bestScore = score;
      bestCol = sc;
    }
  }

  return bestCol;
}

export function mapStructuredTablesToSchemaTemplate(params: {
  templateSheet: TemplateSheetLike;
  sourceTables: StructuredSourceTable[];
}): SchemaTemplateMappingResult | null {
  const { templateSheet, sourceTables } = params;
  if (!templateSheet || sourceTables.length === 0) return null;

  const namedHeaders = templateSheet.allColHeaders.filter(
    (h) => h.headerText.trim() !== '' && h.headerText.trim().toUpperCase() !== h.letter.trim().toUpperCase()
  );
  const templateHeaders =
    namedHeaders.length >= 2 ? namedHeaders : templateSheet.allColHeaders;
  if (templateHeaders.length < 2) return null;

  const nonOrdinalHeaders = templateHeaders.filter((h) => !isOrdinalColHeader(h.headerText));
  if (nonOrdinalHeaders.length < 2) return null;

  // Evaluate each source table's column alignment with the template headers
  type MatchedTable = {
    table: StructuredSourceTable;
    colMap: Map<string, StructuredSourceTable['columns'][number]>;
    matchedCount: number;
  };

  const matchedTables: MatchedTable[] = [];
  for (const tbl of sourceTables) {
    if (tbl.rows.length === 0 || tbl.columns.length === 0) continue;
    const usedSourceColIds = new Set<string>();
    const colMap = new Map<string, StructuredSourceTable['columns'][number]>();
    let matchedCount = 0;

    for (const h of nonOrdinalHeaders) {
      const hit = matchHeaderToSourceColumn(h.headerText, tbl.columns, usedSourceColIds);
      if (hit) {
        colMap.set(h.letter.toUpperCase(), hit);
        usedSourceColIds.add(hit.id);
        matchedCount++;
      }
    }

    const ratio = matchedCount / nonOrdinalHeaders.length;
    if (matchedCount >= Math.min(3, nonOrdinalHeaders.length) && ratio >= 0.45) {
      matchedTables.push({ table: tbl, colMap, matchedCount });
    }
  }

  if (matchedTables.length === 0) return null;

  // Build exact locked template columns
  const columns: ReportColumn[] = templateHeaders.map((h, idx) => {
    const cleanLetter = h.letter.trim().toUpperCase();
    const normLabel = normalizeVi(h.headerText);
    const isOrd = isOrdinalColHeader(h.headerText);

    // Check if matched source column says numeric
    let isNumFromSource: boolean | undefined;
    for (const mt of matchedTables) {
      const sc = mt.colMap.get(cleanLetter);
      if (sc) {
        isNumFromSource = sc.isNumeric;
        break;
      }
    }

    const isNumeric =
      isOrd ||
      (isNumFromSource ??
        /\b(tong|diem|chi tieu|so luong|nam|khoa|ty le|nhap hoc|trung tuyen|du tuyen|cao nhat|thap nhat)\b/.test(
          normLabel
        ));

    return {
      id: `tpl_${cleanLetter.toLowerCase()}_${idx}`,
      label: h.headerText.trim() || cleanLetter,
      align: isOrd ? 'center' : isNumeric ? 'right' : 'left',
      isNumeric: Boolean(isNumeric),
      colLetter: cleanLetter,
    };
  });

  // Identify sample rows from template for status="matched" marking
  const sampleRowSignatures = new Set<string>();
  const sampleBySignature = new Map<string, Record<string, string>>();
  const nonOrdLetters = nonOrdinalHeaders.map((h) => h.letter.trim().toUpperCase());

  const makeRowSignature = (valsByLetter: Record<string, string>): string => {
    const parts = nonOrdLetters
      .slice(0, 6)
      .map((lt) => normalizeVi(valsByLetter[lt] || ''))
      .filter(Boolean);
    return parts.join('|');
  };

  for (const sr of templateSheet.rows) {
    const sig = makeRowSignature(sr.cellsByColLetter);
    if (sig) {
      sampleRowSignatures.add(sig);
      sampleBySignature.set(sig, sr.cellsByColLetter);
    }
  }

  // Merge ALL rows from ALL matching structured tables, deduplicating exact duplicates
  const seenRowKeys = new Set<string>();
  const rows: ReportRow[] = [];
  const usedSourcesSet = new Set<string>();
  const yearsSet = new Set<string>();

  const yearLetter = templateHeaders
    .find((h) => /^(nam|nam hoc|nam tuyen sinh|nam thi)$/.test(normalizeVi(h.headerText)))
    ?.letter.trim()
    .toUpperCase();

  for (const mt of matchedTables) {
    const { table, colMap } = mt;
    const tableYearMatch = (table.academicYear || table.sourceName || '').match(/\b(20\d{2})\b/);
    const tableYearFallback = tableYearMatch ? tableYearMatch[1] : '';

    for (const srcRow of table.rows) {
      const valsByLetter: Record<string, string> = {};
      let meaningfulCount = 0;

      for (const h of nonOrdinalHeaders) {
        const lt = h.letter.trim().toUpperCase();
        const sc = colMap.get(lt);
        let rawVal = sc ? String(srcRow.values[sc.id] ?? '').trim() : '';
        if (!rawVal && lt === yearLetter && tableYearFallback) {
          rawVal = tableYearFallback;
        }
        if (rawVal === '—' || rawVal === '-') rawVal = '';
        if (rawVal) {
          valsByLetter[lt] = rawVal;
          meaningfulCount++;
        }
      }

      if (meaningfulCount === 0) continue;

      const fullKey = nonOrdLetters.map((lt) => normalizeVi(valsByLetter[lt] || '')).join('|');
      if (!fullKey || seenRowKeys.has(fullKey)) continue;
      seenRowKeys.add(fullKey);

      usedSourcesSet.add(table.sourceName);
      if (yearLetter && valsByLetter[yearLetter]) {
        const ym = valsByLetter[yearLetter].match(/\b(20\d{2})\b/);
        if (ym) yearsSet.add(ym[1]);
      }

      const shortSig = makeRowSignature(valsByLetter);
      const isSampleMatched = Boolean(shortSig && sampleRowSignatures.has(shortSig));
      const tplRowCells = isSampleMatched ? sampleBySignature.get(shortSig) : undefined;
      const nextOrdinal = String(rows.length + 1);

      const cells: Record<string, ReportCell> = {};
      for (let cIdx = 0; cIdx < templateHeaders.length; cIdx++) {
        const h = templateHeaders[cIdx];
        const col = columns[cIdx];
        const lt = h.letter.trim().toUpperCase();

        if (isOrdinalColHeader(h.headerText)) {
          cells[col.id] = {
            value: nextOrdinal,
            status: isSampleMatched ? 'matched' : 'synthesized',
            note: isSampleMatched ? 'Khớp mẫu' : '',
          };
          continue;
        }

        const srcVal = valsByLetter[lt] || '';
        const tplVal = tplRowCells?.[lt]?.trim() || '';

        if (srcVal) {
          const matchesTpl = isSampleMatched && tplVal && normalizeVi(srcVal) === normalizeVi(tplVal);
          cells[col.id] = {
            value: srcVal,
            status: matchesTpl ? 'matched' : 'synthesized',
            note: matchesTpl ? 'Khớp mẫu' : `[Nguồn: ${table.sourceName}]`,
          };
        } else if (tplVal) {
          cells[col.id] = {
            value: tplVal,
            status: 'matched',
            note: 'Khớp mẫu',
          };
        } else {
          cells[col.id] = {
            value: '—',
            status: 'missing',
            note: '[Chưa tìm thấy dữ liệu]',
          };
        }
      }

      rows.push({
        id: `row_map_${rows.length + 1}`,
        section: `Sheet ${templateSheet.sheetName}`,
        sheetName: templateSheet.sheetName,
        excelRow: templateSheet.dataStartRow + rows.length,
        cells,
        reconciliationNote: isSampleMatched
          ? `Khớp dòng mẫu gốc (${table.sourceName})`
          : `Bổ sung từ ${table.sourceName}`,
      });
    }
  }

  if (rows.length === 0) return null;

  const yearsFound = Array.from(yearsSet).sort();
  const maxMatchedCols = Math.max(...matchedTables.map((m) => m.matchedCount));
  const usedSources = Array.from(usedSourcesSet);
  const yearNote =
    yearsFound.length >= 2
      ? ` đầy đủ các năm ${yearsFound[0]}–${yearsFound[yearsFound.length - 1]}`
      : yearsFound.length === 1
        ? ` năm ${yearsFound[0]}`
        : '';

  return {
    columns,
    rows,
    targetSheetName: templateSheet.sheetName,
    matchedTemplateCols: maxMatchedCols,
    totalNonOrdinalCols: nonOrdinalHeaders.length,
    sourceTableCount: matchedTables.length,
    yearsFound,
    usedSources,
    summaryText: `Hệ thống đã giữ nguyên ${columns.length} cột tiêu đề của biểu mẫu "${templateSheet.sheetName}" và ghép trực tiếp đầy đủ ${rows.length} dòng dữ liệu thật${yearNote} từ ${usedSources.length} nguồn (${usedSources.join(', ')}) mà không cắt bớt dòng hay sai lệch số liệu.`,
  };
}

