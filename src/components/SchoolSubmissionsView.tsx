import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  Building2,
  CheckCircle2,
  Clock,
  FileSpreadsheet,
  FileText,
  Loader2,
  LogIn,
  RefreshCw,
  Search,
  Trash2,
} from 'lucide-react';
import type { SubmissionStatus, SubmittedReportRecord } from '../types/report';
import { formatVietnameseDateTime } from '../utils/storage';
import {
  exportNarrativeReportToWord,
  exportToExcel,
  exportToWord,
} from '../utils/exporters';
import { submittedReportToReportRecord } from '../utils/schoolSubmissions';
import { HorizontalScrollFrame } from './HorizontalScrollFrame';

interface SchoolSubmissionsViewProps {
  submissions: SubmittedReportRecord[];
  isLoading: boolean;
  error?: string | null;
  isSignedIn: boolean;
  userEmail?: string | null;
  isSchoolAdmin: boolean;
  onSignIn: () => void;
  onRefresh: () => void;
  onReviewSubmission: (params: {
    submissionId: string;
    status: SubmissionStatus;
    schoolNote: string;
  }) => Promise<void>;
  onWithdrawSubmission: (submissionId: string) => Promise<void>;
}

const STATUS_FILTERS: Array<'Tất cả' | SubmissionStatus> = [
  'Tất cả',
  'Đã nộp lên Trường',
  'Đã tiếp nhận',
  'Cần bổ sung',
];

function getStatusBadgeClass(status: SubmissionStatus): string {
  if (status === 'Đã tiếp nhận') {
    return 'border-emerald-200 bg-emerald-50 text-emerald-800';
  }
  if (status === 'Cần bổ sung') {
    return 'border-amber-200 bg-amber-50 text-amber-900';
  }
  return 'border-blue-200 bg-blue-50 text-[#1E3A8A]';
}

export const SchoolSubmissionsView: React.FC<SchoolSubmissionsViewProps> = ({
  submissions,
  isLoading,
  error,
  isSignedIn,
  userEmail,
  isSchoolAdmin,
  onSignIn,
  onRefresh,
  onReviewSubmission,
  onWithdrawSubmission,
}) => {
  const [statusFilter, setStatusFilter] = useState<'Tất cả' | SubmissionStatus>('Tất cả');
  const [unitFilter, setUnitFilter] = useState<string>('Tất cả');
  const [searchQuery, setSearchQuery] = useState('');
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [activeSheetIdx, setActiveSheetIdx] = useState(0);
  const [reviewNote, setReviewNote] = useState('');
  const [isActionRunning, setIsActionRunning] = useState(false);
  const [actionNotice, setActionNotice] = useState<string | null>(null);
  const [actionError, setActionError] = useState<string | null>(null);
  const [confirmWithdrawId, setConfirmWithdrawId] = useState<string | null>(null);

  const unitOptions = useMemo(() => {
    const uniq = Array.from(new Set(submissions.map((s) => s.unitName).filter(Boolean))).sort(
      (a, b) => a.localeCompare(b, 'vi')
    );
    return ['Tất cả', ...uniq];
  }, [submissions]);

  const counts = useMemo(() => {
    let pending = 0;
    let accepted = 0;
    let needsFix = 0;
    for (const s of submissions) {
      if (s.submissionStatus === 'Đã tiếp nhận') accepted++;
      else if (s.submissionStatus === 'Cần bổ sung') needsFix++;
      else pending++;
    }
    return { total: submissions.length, pending, accepted, needsFix };
  }, [submissions]);

  const filteredSubmissions = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return submissions.filter((s) => {
      if (statusFilter !== 'Tất cả' && s.submissionStatus !== statusFilter) return false;
      if (unitFilter !== 'Tất cả' && s.unitName !== unitFilter) return false;
      if (!q) return true;
      return (
        s.title.toLowerCase().includes(q) ||
        s.unitName.toLowerCase().includes(q) ||
        s.reportType.toLowerCase().includes(q) ||
        s.academicYear.toLowerCase().includes(q) ||
        s.submittedByEmail.toLowerCase().includes(q)
      );
    });
  }, [submissions, statusFilter, unitFilter, searchQuery]);

  const selected = useMemo(() => {
    if (!selectedId) return filteredSubmissions[0] || null;
    return (
      filteredSubmissions.find((s) => s.id === selectedId) ||
      submissions.find((s) => s.id === selectedId) ||
      filteredSubmissions[0] ||
      null
    );
  }, [filteredSubmissions, submissions, selectedId]);

  useEffect(() => {
    setReviewNote(selected?.schoolNote || '');
    setActiveSheetIdx(0);
  }, [selected?.id, selected?.schoolNote]);

  const handleSelectItem = (sub: SubmittedReportRecord) => {
    setSelectedId(sub.id);
    setActiveSheetIdx(0);
    setReviewNote(sub.schoolNote || '');
    setActionNotice(null);
    setActionError(null);
  };

  const handleReviewAction = async (status: SubmissionStatus) => {
    if (!selected) return;
    setIsActionRunning(true);
    setActionNotice(null);
    setActionError(null);
    try {
      await onReviewSubmission({
        submissionId: selected.id,
        status,
        schoolNote: reviewNote.trim(),
      });
      setActionNotice(
        status === 'Đã tiếp nhận'
          ? `Đã đánh dấu tiếp nhận báo cáo của "${selected.unitName}".`
          : `Đã gửi yêu cầu bổ sung tới "${selected.unitName}".`
      );
    } catch (err) {
      setActionError(err instanceof Error ? err.message : 'Không thể cập nhật trạng thái.');
    } finally {
      setIsActionRunning(false);
    }
  };

  const handleWithdraw = async (id: string) => {
    setIsActionRunning(true);
    setActionNotice(null);
    setActionError(null);
    try {
      await onWithdrawSubmission(id);
      setConfirmWithdrawId(null);
      if (selectedId === id) setSelectedId(null);
      setActionNotice('Đã thu hồi bản nộp lên Trường.');
    } catch (err) {
      setActionError(err instanceof Error ? err.message : 'Không thể thu hồi báo cáo.');
    } finally {
      setIsActionRunning(false);
    }
  };

  if (!isSignedIn) {
    return (
      <div className="mx-auto max-w-2xl rounded-2xl border border-slate-200 bg-white p-8 text-center space-y-4">
        <div className="mx-auto flex h-12 w-12 items-center justify-center rounded-xl bg-[#EEF4FF] text-[#1E3A8A]">
          <Building2 className="h-6 w-6" />
        </div>
        <div className="space-y-1">
          <h1 className="font-display text-lg font-bold text-slate-900">
            Báo cáo các đơn vị nộp lên Trường
          </h1>
          <p className="text-xs leading-relaxed text-slate-600">
            Vui lòng đăng nhập Google để xem danh sách báo cáo đơn vị đã nộp lên Trường hoặc tiếp
            nhận báo cáo với tài khoản quản trị của Trường.
          </p>
        </div>
        <button
          type="button"
          onClick={onSignIn}
          className="inline-flex items-center gap-2 rounded-lg bg-[#1E3A8A] px-4 py-2 text-xs font-semibold text-white hover:bg-[#172E6E]"
        >
          <LogIn className="h-4 w-4" />
          <span>Đăng nhập Google</span>
        </button>
      </div>
    );
  }

  const activeSheets =
    selected?.sheets && selected.sheets.length > 0
      ? selected.sheets
      : selected
        ? [{ sheetName: 'Bảng chính', columns: selected.columns, rows: selected.rows }]
        : [];
  const activeSheet = activeSheets[Math.min(activeSheetIdx, Math.max(0, activeSheets.length - 1))];

  return (
    <div className="w-full space-y-5 pb-12">
      {/* Header Banner */}
      <section className="rounded-2xl border border-rose-200 bg-white overflow-hidden">
        <div className="flex flex-wrap items-center justify-between gap-4 border-b border-rose-100 bg-rose-50/70 px-6 py-4">
          <div className="flex items-start gap-3 min-w-0">
            <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-rose-800 text-white">
              <Building2 className="h-5 w-5" />
            </div>
            <div className="min-w-0">
              <h1 className="font-display text-base sm:text-lg font-bold text-rose-950">
                {isSchoolAdmin
                  ? 'Báo cáo các đơn vị nộp lên Trường'
                  : 'Báo cáo đơn vị đã nộp lên Trường'}
              </h1>
              <p className="text-xs text-slate-600">
                {isSchoolAdmin
                  ? `Tài khoản quản trị Trường (${userEmail}) — xem, xuất tệp và phản hồi tất cả báo cáo do các Khoa/Phòng/Ban chủ động nộp lên Trường.`
                  : `Tài khoản (${userEmail}) — chỉ hiển thị các báo cáo do đơn vị của Thầy/Cô đã nộp lên Trường. Các bản nháp khác vẫn hoàn toàn riêng tư.`}
              </p>
            </div>
          </div>
          <button
            type="button"
            disabled={isLoading}
            onClick={onRefresh}
            className="inline-flex items-center gap-1.5 rounded-lg border border-rose-200 bg-white px-3 py-1.5 text-xs font-semibold text-rose-900 hover:bg-rose-50 disabled:opacity-60 whitespace-nowrap shrink-0"
          >
            {isLoading ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" />
            ) : (
              <RefreshCw className="h-3.5 w-3.5" />
            )}
            <span>Làm mới danh sách</span>
          </button>
        </div>

        {/* Summary Counters */}
        <div className="grid grid-cols-2 sm:grid-cols-4 divide-y sm:divide-y-0 sm:divide-x divide-slate-100">
          <div className="px-5 py-3">
            <p className="text-[10px] font-semibold uppercase tracking-wide text-slate-500">
              Tổng bản nộp
            </p>
            <p className="font-mono-num text-lg font-bold text-slate-900">{counts.total}</p>
          </div>
          <div className="px-5 py-3">
            <p className="text-[10px] font-semibold uppercase tracking-wide text-[#1E3A8A]">
              Chờ Trường tiếp nhận
            </p>
            <p className="font-mono-num text-lg font-bold text-[#1E3A8A]">{counts.pending}</p>
          </div>
          <div className="px-5 py-3">
            <p className="text-[10px] font-semibold uppercase tracking-wide text-emerald-700">
              Đã tiếp nhận
            </p>
            <p className="font-mono-num text-lg font-bold text-emerald-700">{counts.accepted}</p>
          </div>
          <div className="px-5 py-3">
            <p className="text-[10px] font-semibold uppercase tracking-wide text-amber-800">
              Cần bổ sung
            </p>
            <p className="font-mono-num text-lg font-bold text-amber-700">{counts.needsFix}</p>
          </div>
        </div>
      </section>

      {error && (
        <div className="rounded-lg border border-rose-200 bg-rose-50 px-4 py-2.5 text-xs text-rose-800">
          {error}
        </div>
      )}

      {/* Filters */}
      <div className="flex flex-wrap items-center gap-2.5">
        <div className="relative flex-1 min-w-[200px]">
          <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
          <input
            type="text"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="Tìm theo tiêu đề, tên đơn vị, năm học..."
            className="w-full rounded-lg border border-slate-200 bg-white py-2 pl-8 pr-3 text-xs text-slate-800 focus:border-rose-700 focus:outline-none"
          />
        </div>
        <select
          value={statusFilter}
          onChange={(e) => setStatusFilter(e.target.value as 'Tất cả' | SubmissionStatus)}
          className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-slate-800 focus:border-rose-700 focus:outline-none"
        >
          {STATUS_FILTERS.map((st) => (
            <option key={st} value={st}>
              Trạng thái: {st}
            </option>
          ))}
        </select>
        {isSchoolAdmin && unitOptions.length > 2 && (
          <select
            value={unitFilter}
            onChange={(e) => setUnitFilter(e.target.value)}
            className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-slate-800 focus:border-rose-700 focus:outline-none"
          >
            {unitOptions.map((u) => (
              <option key={u} value={u}>
                Đơn vị: {u}
              </option>
            ))}
          </select>
        )}
      </div>

      {/* Main Split View */}
      {isLoading && submissions.length === 0 ? (
        <div className="flex items-center justify-center gap-2 rounded-2xl border border-slate-200 bg-white py-16 text-xs text-slate-600">
          <Loader2 className="h-4 w-4 animate-spin text-rose-700" />
          <span>Đang tải danh sách báo cáo đã nộp lên Trường...</span>
        </div>
      ) : filteredSubmissions.length === 0 ? (
        <div className="rounded-2xl border border-dashed border-slate-300 bg-white px-6 py-14 text-center space-y-2">
          <p className="text-sm font-semibold text-slate-800">
            {submissions.length === 0
              ? isSchoolAdmin
                ? 'Chưa có đơn vị nào nộp báo cáo lên Trường'
                : 'Đơn vị của Thầy/Cô chưa nộp báo cáo nào lên Trường'
              : 'Không có báo cáo phù hợp bộ lọc'}
          </p>
          <p className="text-xs text-slate-500 max-w-md mx-auto">
            {isSchoolAdmin
              ? 'Khi các Khoa hoặc Phòng/Ban mở báo cáo và bấm "Nộp lên Trường", báo cáo sẽ xuất hiện tại đây.'
              : 'Thầy/Cô mở một báo cáo trong Lịch sử bên trái rồi bấm nút "Nộp lên Trường" để gửi bản báo cáo chính thức.'}
          </p>
        </div>
      ) : (
        <div className="grid grid-cols-1 gap-4 lg:grid-cols-12">
          {/* Left list */}
          <div className="lg:col-span-4 rounded-2xl border border-slate-200 bg-white overflow-hidden h-fit max-h-[72vh] overflow-y-auto divide-y divide-slate-100">
            {filteredSubmissions.map((sub) => {
              const active = selected?.id === sub.id;
              return (
                <button
                  key={sub.id}
                  type="button"
                  onClick={() => handleSelectItem(sub)}
                  className={`w-full px-4 py-3 text-left transition-colors ${
                    active ? 'bg-rose-50/80 border-l-4 border-l-rose-800' : 'hover:bg-slate-50'
                  }`}
                >
                  <div className="flex items-start justify-between gap-2">
                    <p className="text-xs font-bold text-slate-900 line-clamp-2">{sub.title}</p>
                    <span
                      className={`shrink-0 rounded-md border px-1.5 py-0.5 text-[10px] font-semibold whitespace-nowrap ${getStatusBadgeClass(
                        sub.submissionStatus
                      )}`}
                    >
                      {sub.submissionStatus === 'Đã nộp lên Trường'
                        ? 'Chờ tiếp nhận'
                        : sub.submissionStatus}
                    </span>
                  </div>
                  <p className="mt-1 text-[11px] font-semibold text-rose-900 truncate">
                    {sub.unitName}
                  </p>
                  <p className="mt-0.5 flex items-center gap-1 text-[10px] text-slate-500 truncate">
                    <Clock className="h-3 w-3 shrink-0" />
                    <span>
                      {sub.academicYear} · {formatVietnameseDateTime(sub.clientSubmittedAt)}
                    </span>
                  </p>
                </button>
              );
            })}
          </div>

          {/* Right detail panel */}
          {selected && (
            <div className="lg:col-span-8 rounded-2xl border border-slate-200 bg-white overflow-hidden">
              <div className="border-b border-slate-200 bg-slate-50 px-5 py-4 space-y-3">
                <div className="flex flex-wrap items-start justify-between gap-3">
                  <div className="min-w-0 space-y-1">
                    <div className="flex flex-wrap items-center gap-2">
                      <span
                        className={`rounded-md border px-2 py-0.5 text-[11px] font-semibold ${getStatusBadgeClass(
                          selected.submissionStatus
                        )}`}
                      >
                        {selected.submissionStatus}
                      </span>
                      <span className="text-[11px] font-semibold text-rose-900">
                        {selected.unitName}
                      </span>
                    </div>
                    <h2 className="font-display text-base font-bold text-slate-900">
                      {selected.title}
                    </h2>
                    <p className="text-[11px] text-slate-500">
                      {selected.reportType} · Năm học {selected.academicYear} ·{' '}
                      {selected.semesterOrBatch} · Người nộp: {selected.submittedByName} (
                      {selected.submittedByEmail})
                    </p>
                  </div>

                  <div className="flex flex-wrap items-center gap-2 shrink-0">
                    <button
                      type="button"
                      onClick={() =>
                        void exportToExcel(submittedReportToReportRecord(selected), 'official', {
                          fillTemplateDirectly: false,
                        })
                      }
                      className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-1.5 text-xs font-semibold text-emerald-800 hover:bg-emerald-100 whitespace-nowrap"
                    >
                      <FileSpreadsheet className="h-3.5 w-3.5" />
                      <span>Xuất Excel</span>
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        void exportToWord(submittedReportToReportRecord(selected), 'official')
                      }
                      className="inline-flex items-center gap-1.5 rounded-lg border border-blue-200 bg-blue-50 px-3 py-1.5 text-xs font-semibold text-[#1E3A8A] hover:bg-blue-100 whitespace-nowrap"
                    >
                      <FileText className="h-3.5 w-3.5" />
                      <span>Xuất Word</span>
                    </button>
                    {selected.narrativeReport && (
                      <button
                        type="button"
                        onClick={() =>
                          void exportNarrativeReportToWord(submittedReportToReportRecord(selected))
                        }
                        className="inline-flex items-center gap-1.5 rounded-lg border border-indigo-200 bg-indigo-50 px-3 py-1.5 text-xs font-semibold text-indigo-900 hover:bg-indigo-100 whitespace-nowrap"
                      >
                        <FileText className="h-3.5 w-3.5" />
                        <span>Word Tổng kết</span>
                      </button>
                    )}
                  </div>
                </div>

                {selected.isTruncated && (
                  <div className="flex items-start gap-2 rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-[11px] text-amber-950">
                    <AlertTriangle className="h-3.5 w-3.5 shrink-0 mt-0.5 text-amber-700" />
                    <span>
                      Bản nộp trực tuyến này chỉ lưu tối đa 500 dòng/sheet và 25 sheet. Nếu cần đối
                      chiếu toàn bộ dữ liệu gốc, vui lòng đề nghị đơn vị gửi kèm tệp Excel đầy đủ.
                    </span>
                  </div>
                )}

                {selected.submitterNote && (
                  <div className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-slate-700">
                    <span className="font-semibold text-slate-900">Ghi chú của đơn vị: </span>
                    {selected.submitterNote}
                  </div>
                )}

                {selected.schoolNote && !isSchoolAdmin && (
                  <div className="rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-xs text-amber-950">
                    <span className="font-semibold">Phản hồi từ Trường: </span>
                    {selected.schoolNote}
                    {selected.reviewedAt && (
                      <span className="ml-2 text-[10px] opacity-80">
                        ({formatVietnameseDateTime(selected.reviewedAt)})
                      </span>
                    )}
                  </div>
                )}
              </div>

              <div className="p-5 space-y-5">
                {actionNotice && (
                  <p className="rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs font-medium text-emerald-800">
                    {actionNotice}
                  </p>
                )}
                {actionError && (
                  <p className="rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-xs text-rose-800">
                    {actionError}
                  </p>
                )}

                {/* Executive Summary */}
                {selected.executiveSummary && (
                  <div className="space-y-1">
                    <h3 className="text-xs font-bold uppercase tracking-wide text-slate-500">
                      Nhận xét tổng hợp
                    </h3>
                    <p className="text-xs leading-relaxed text-slate-800 whitespace-pre-wrap">
                      {selected.executiveSummary}
                    </p>
                  </div>
                )}

                {/* Table Preview */}
                {activeSheet && activeSheet.columns.length > 0 && (
                  <div className="space-y-2">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <h3 className="text-xs font-bold uppercase tracking-wide text-slate-500">
                        Số liệu báo cáo ({activeSheet.rows.length} dòng)
                      </h3>
                      {activeSheets.length > 1 && (
                        <div className="flex flex-wrap gap-1.5">
                          {activeSheets.map((sh, idx) => (
                            <button
                              key={`${sh.sheetName}_${idx}`}
                              type="button"
                              onClick={() => setActiveSheetIdx(idx)}
                              className={`rounded-md border px-2.5 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap ${
                                idx === activeSheetIdx
                                  ? 'border-[#1E3A8A] bg-[#1E3A8A] text-white'
                                  : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                              }`}
                            >
                              {sh.sheetName}
                            </button>
                          ))}
                        </div>
                      )}
                    </div>

                    <HorizontalScrollFrame className="overflow-hidden rounded-lg border border-slate-200">
                      <table className="min-w-full divide-y divide-slate-200 text-xs">
                        <thead className="bg-slate-50">
                          <tr>
                            {activeSheet.columns.map((col) => (
                              <th
                                key={col.id}
                                className="px-3 py-2 text-left text-[11px] font-semibold text-slate-700 whitespace-nowrap"
                              >
                                {col.label}
                              </th>
                            ))}
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100 bg-white">
                          {activeSheet.rows.slice(0, 60).map((row) => (
                            <tr key={row.id} className="hover:bg-slate-50/70">
                              {activeSheet.columns.map((col) => (
                                <td
                                  key={col.id}
                                  className={`px-3 py-1.5 text-slate-800 ${
                                    col.isNumeric ? 'text-right font-mono-num' : 'text-left'
                                  }`}
                                >
                                  {row.cells?.[col.id]?.value ?? ''}
                                </td>
                              ))}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </HorizontalScrollFrame>
                    {activeSheet.rows.length > 60 && (
                      <p className="text-[11px] text-slate-500">
                        Đang hiển thị xem nhanh 60/{activeSheet.rows.length} dòng. Bấm{' '}
                        <strong>Xuất Excel</strong> để xem toàn bộ bảng.
                      </p>
                    )}
                  </div>
                )}

                {/* Admin Review Controls */}
                {isSchoolAdmin ? (
                  <div className="space-y-3 rounded-xl border border-rose-200 bg-rose-50/40 p-4">
                    <h3 className="text-xs font-bold text-rose-950">
                      Xử lý &amp; phản hồi của Trường
                    </h3>
                    <textarea
                      value={reviewNote}
                      onChange={(e) => setReviewNote(e.target.value)}
                      rows={2}
                      maxLength={2000}
                      placeholder="Nhập ghi chú tiếp nhận hoặc nội dung cần đơn vị bổ sung..."
                      className="w-full rounded-lg border border-rose-200 bg-white px-3 py-2 text-xs text-slate-900 focus:border-rose-700 focus:outline-none"
                    />
                    <div className="flex flex-wrap items-center gap-2">
                      <button
                        type="button"
                        disabled={isActionRunning}
                        onClick={() => void handleReviewAction('Đã tiếp nhận')}
                        className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-700 px-3.5 py-2 text-xs font-semibold text-white hover:bg-emerald-800 disabled:opacity-60 whitespace-nowrap"
                      >
                        <CheckCircle2 className="h-3.5 w-3.5" />
                        <span>Tiếp nhận báo cáo</span>
                      </button>
                      <button
                        type="button"
                        disabled={isActionRunning}
                        onClick={() => void handleReviewAction('Cần bổ sung')}
                        className="inline-flex items-center gap-1.5 rounded-lg border border-amber-300 bg-amber-50 px-3.5 py-2 text-xs font-semibold text-amber-900 hover:bg-amber-100 disabled:opacity-60 whitespace-nowrap"
                      >
                        <AlertTriangle className="h-3.5 w-3.5" />
                        <span>Yêu cầu bổ sung</span>
                      </button>
                    </div>
                  </div>
                ) : (
                  selected.submissionStatus !== 'Đã tiếp nhận' && (
                    <div className="flex items-center justify-end border-t border-slate-100 pt-3">
                      {confirmWithdrawId === selected.id ? (
                        <div className="flex items-center gap-2">
                          <span className="text-xs text-rose-800">
                            Xác nhận thu hồi bản nộp này?
                          </span>
                          <button
                            type="button"
                            disabled={isActionRunning}
                            onClick={() => void handleWithdraw(selected.id)}
                            className="rounded-lg bg-rose-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-rose-800 disabled:opacity-60"
                          >
                            Thu hồi
                          </button>
                          <button
                            type="button"
                            onClick={() => setConfirmWithdrawId(null)}
                            className="rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-semibold text-slate-700"
                          >
                            Hủy
                          </button>
                        </div>
                      ) : (
                        <button
                          type="button"
                          onClick={() => setConfirmWithdrawId(selected.id)}
                          className="inline-flex items-center gap-1.5 rounded-lg border border-rose-200 bg-white px-3 py-1.5 text-xs font-semibold text-rose-700 hover:bg-rose-50"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                          <span>Thu hồi bản nộp</span>
                        </button>
                      )}
                    </div>
                  )
                )}
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
};
