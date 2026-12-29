import type { User } from 'firebase/auth';
import {
  collection,
  deleteDoc,
  doc,
  getDoc,
  getDocs,
  limit,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  where,
} from 'firebase/firestore';
import { OperationType, db, handleFirestoreError } from '../firebase';
import type {
  NarrativeReportDocument,
  ReportColumn,
  ReportRecord,
  ReportRow,
  ReportSheetData,
  ReportSourceMeta,
  ReportType,
  SubmissionStatus,
  SubmittedReportRecord,
} from '../types/report';
import { sanitizeFirestoreId } from './cloudSync';

const LAST_UNIT_NAME_KEY = 'hcmue_sdh_last_unit_name_v1';
const SCHOOL_ADMIN_EMAIL = 'banglv@hcmue.edu.vn';

function clampString(val: unknown, maxLen: number): string {
  return String(val ?? '').slice(0, maxLen);
}

function stripUndefinedDeep<T>(value: T): T {
  if (Array.isArray(value)) {
    return value.map((item) => stripUndefinedDeep(item)) as unknown as T;
  }
  if (value && typeof value === 'object') {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
      if (v !== undefined) {
        out[k] = stripUndefinedDeep(v);
      }
    }
    return out as T;
  }
  return value;
}

export function loadLastUnitName(): string {
  try {
    return localStorage.getItem(LAST_UNIT_NAME_KEY) || '';
  } catch {
    return '';
  }
}

export function saveLastUnitName(unitName: string): void {
  try {
    localStorage.setItem(LAST_UNIT_NAME_KEY, unitName.trim().slice(0, 200));
  } catch {
    // ignore storage errors
  }
}

export function buildSubmissionId(uid: string, sourceReportId: string): string {
  const safeUid = sanitizeFirestoreId(uid).slice(0, 40);
  const safeReportId = sanitizeFirestoreId(sourceReportId).slice(0, 80);
  return sanitizeFirestoreId(`sub_${safeUid}_${safeReportId}`);
}

export async function checkIsSchoolAdmin(user: User | null): Promise<boolean> {
  if (!user || !user.emailVerified) return false;
  if ((user.email || '').trim().toLowerCase() === SCHOOL_ADMIN_EMAIL) {
    return true;
  }
  try {
    const snap = await getDoc(doc(db, 'admins', sanitizeFirestoreId(user.uid)));
    return snap.exists();
  } catch {
    return false;
  }
}

function docToSubmittedReport(data: Record<string, unknown>): SubmittedReportRecord {
  const rawStatus = data.submissionStatus;
  const submissionStatus: SubmissionStatus =
    rawStatus === 'Đã tiếp nhận' || rawStatus === 'Cần bổ sung'
      ? rawStatus
      : 'Đã nộp lên Trường';

  return {
    id: String(data.id || ''),
    sourceReportId: String(data.sourceReportId || ''),
    submittedByUid: String(data.submittedByUid || ''),
    submittedByEmail: String(data.submittedByEmail || ''),
    submittedByName: String(data.submittedByName || ''),
    unitName: String(data.unitName || 'Đơn vị'),
    submitterNote: typeof data.submitterNote === 'string' ? data.submitterNote : undefined,
    submissionStatus,
    schoolNote: typeof data.schoolNote === 'string' ? data.schoolNote : undefined,
    reviewedByEmail: typeof data.reviewedByEmail === 'string' ? data.reviewedByEmail : undefined,
    reviewedAt: typeof data.reviewedAt === 'string' ? data.reviewedAt : undefined,
    title: String(data.title || 'Báo cáo đơn vị'),
    academicYear: String(data.academicYear || ''),
    semesterOrBatch: String(data.semesterOrBatch || ''),
    reportType: (String(data.reportType || 'Tùy chỉnh') as ReportType),
    executiveSummary: String(data.executiveSummary || ''),
    sources: Array.isArray(data.sources) ? (data.sources as ReportSourceMeta[]) : [],
    columns: Array.isArray(data.columns) ? (data.columns as ReportColumn[]) : [],
    rows: Array.isArray(data.rows) ? (data.rows as ReportRow[]) : [],
    sheets: Array.isArray(data.sheets) ? (data.sheets as ReportSheetData[]) : undefined,
    narrativeReport:
      data.narrativeReport && typeof data.narrativeReport === 'object'
        ? (data.narrativeReport as NarrativeReportDocument)
        : undefined,
    hasTemplate: Boolean(data.hasTemplate),
    templateName: typeof data.templateName === 'string' ? data.templateName : undefined,
    isTruncated: Boolean(data.isTruncated),
    clientSubmittedAt: String(data.clientSubmittedAt || new Date().toISOString()),
  };
}

export function submittedReportToReportRecord(sub: SubmittedReportRecord): ReportRecord {
  return {
    id: sub.id,
    title: sub.title,
    academicYear: sub.academicYear,
    semesterOrBatch: sub.semesterOrBatch,
    reportType: sub.reportType,
    instructions: sub.submitterNote || '',
    status: sub.submissionStatus === 'Đã tiếp nhận' ? 'Đã duyệt' : 'Cần rà soát',
    createdAt: sub.clientSubmittedAt,
    updatedAt: sub.reviewedAt || sub.clientSubmittedAt,
    hasTemplate: sub.hasTemplate,
    templateName: sub.templateName,
    sources: sub.sources,
    executiveSummary: sub.executiveSummary,
    columns: sub.columns,
    rows: sub.rows,
    sheets: sub.sheets,
    narrativeReport: sub.narrativeReport,
  };
}

export async function getSubmissionForLocalReport(
  user: User,
  localReportId: string
): Promise<SubmittedReportRecord | null> {
  const submissionId = buildSubmissionId(user.uid, localReportId);
  const path = `submittedReports/${submissionId}`;
  try {
    const snap = await getDoc(doc(db, 'submittedReports', submissionId));
    if (!snap.exists()) return null;
    return docToSubmittedReport(snap.data());
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }
}

export async function submitReportToSchool(params: {
  user: User;
  report: ReportRecord;
  unitName: string;
  submitterNote: string;
}): Promise<{ record: SubmittedReportRecord; wasResubmission: boolean; isTruncated: boolean }> {
  const { user, report, unitName, submitterNote } = params;
  const trimmedUnit = clampString(unitName.trim(), 200);
  if (!trimmedUnit) {
    throw new Error('Vui lòng nhập tên đơn vị báo cáo (Khoa/Phòng/Ban).');
  }
  saveLastUnitName(trimmedUnit);

  const safeReportId = sanitizeFirestoreId(report.id);
  const submissionId = buildSubmissionId(user.uid, safeReportId);
  const path = `submittedReports/${submissionId}`;
  const ref = doc(db, 'submittedReports', submissionId);

  const hasRowOverflow = (report.rows?.length || 0) > 500;
  const hasSheetOverflow = (report.sheets?.length || 0) > 25;
  const sheetRowOverflow = (report.sheets || []).some((s) => (s.rows?.length || 0) > 500);
  const isTruncated = hasRowOverflow || hasSheetOverflow || sheetRowOverflow;

  const clientSubmittedAt = new Date().toISOString();
  const safeEmail = clampString(user.email || '', 256);
  const safeName = clampString(user.displayName || safeEmail || trimmedUnit, 200);
  const safeNote = clampString(submitterNote.trim(), 2000);

  const basePayload: Record<string, unknown> = {
    submittedByEmail: safeEmail,
    submittedByName: safeName,
    unitName: trimmedUnit,
    submissionStatus: 'Đã nộp lên Trường' as SubmissionStatus,
    title: clampString(report.title.trim() || 'Báo cáo đơn vị', 300),
    academicYear: clampString(report.academicYear || '', 32),
    semesterOrBatch: clampString(report.semesterOrBatch || '', 100),
    reportType: clampString(report.reportType || 'Tùy chỉnh', 120),
    executiveSummary: clampString(report.executiveSummary || '', 10000),
    sources: stripUndefinedDeep((report.sources || []).slice(0, 100)),
    columns: stripUndefinedDeep((report.columns || []).slice(0, 120)),
    rows: stripUndefinedDeep((report.rows || []).slice(0, 500)),
    hasTemplate: Boolean(report.hasTemplate),
    isTruncated,
    clientSubmittedAt,
    updatedAt: serverTimestamp(),
  };

  if (safeNote) {
    basePayload.submitterNote = safeNote;
  }
  if (report.templateName && report.templateName.trim()) {
    basePayload.templateName = clampString(report.templateName.trim(), 300);
  }
  if (Array.isArray(report.sheets) && report.sheets.length > 0) {
    basePayload.sheets = stripUndefinedDeep(
      report.sheets.slice(0, 25).map((s) => ({
        ...s,
        columns: (s.columns || []).slice(0, 120),
        rows: (s.rows || []).slice(0, 500),
      }))
    );
  }
  if (report.narrativeReport) {
    basePayload.narrativeReport = stripUndefinedDeep(report.narrativeReport);
  }

  let existingData: Record<string, unknown> | null = null;
  try {
    const snap = await getDoc(ref);
    if (snap.exists()) {
      existingData = snap.data();
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }

  if (existingData && existingData.submissionStatus === 'Đã tiếp nhận') {
    throw new Error(
      'Báo cáo này đã được Trường tiếp nhận nên không thể ghi đè trực tiếp. Thầy/Cô vui lòng nhân bản thành bản mới nếu cần nộp bản điều chỉnh.'
    );
  }

  try {
    if (!existingData) {
      await setDoc(ref, {
        ...basePayload,
        id: submissionId,
        sourceReportId: safeReportId,
        submittedByUid: user.uid,
        createdAt: serverTimestamp(),
      });
    } else {
      await updateDoc(ref, basePayload);
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }

  const record = docToSubmittedReport({
    ...(existingData || {}),
    ...basePayload,
    id: submissionId,
    sourceReportId: safeReportId,
    submittedByUid: user.uid,
  });

  return { record, wasResubmission: Boolean(existingData), isTruncated };
}

export async function listSubmittedReports(
  user: User,
  isAdmin: boolean
): Promise<SubmittedReportRecord[]> {
  const path = 'submittedReports';
  try {
    const q = isAdmin
      ? query(collection(db, 'submittedReports'), limit(200))
      : query(
          collection(db, 'submittedReports'),
          where('submittedByUid', '==', user.uid),
          limit(100)
        );
    const snap = await getDocs(q);
    return snap.docs
      .map((d) => docToSubmittedReport(d.data()))
      .sort(
        (a, b) =>
          new Date(b.clientSubmittedAt).getTime() - new Date(a.clientSubmittedAt).getTime()
      );
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, path);
  }
}

export async function reviewSubmittedReport(params: {
  adminUser: User;
  submissionId: string;
  status: SubmissionStatus;
  schoolNote: string;
}): Promise<{ reviewedAt: string; reviewedByEmail: string; schoolNote: string }> {
  const { adminUser, submissionId, status, schoolNote } = params;
  const safeId = sanitizeFirestoreId(submissionId);
  const path = `submittedReports/${safeId}`;
  const reviewedAt = new Date().toISOString();
  const reviewedByEmail = clampString(adminUser.email || SCHOOL_ADMIN_EMAIL, 256);
  const safeNote = clampString(schoolNote.trim(), 2000);

  const payload: Record<string, unknown> = {
    submissionStatus: status,
    reviewedByEmail,
    reviewedAt,
    updatedAt: serverTimestamp(),
  };
  if (safeNote) {
    payload.schoolNote = safeNote;
  }

  try {
    await updateDoc(doc(db, 'submittedReports', safeId), payload);
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }

  return { reviewedAt, reviewedByEmail, schoolNote: safeNote };
}

export async function withdrawSubmittedReport(submissionId: string): Promise<void> {
  const safeId = sanitizeFirestoreId(submissionId);
  const path = `submittedReports/${safeId}`;
  try {
    await deleteDoc(doc(db, 'submittedReports', safeId));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}
