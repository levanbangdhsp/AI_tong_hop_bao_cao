import React, { useEffect, useState } from 'react';
import {
  AlertTriangle,
  Building2,
  CheckCircle2,
  Loader2,
  LogIn,
  Send,
  X,
} from 'lucide-react';
import type { ReportRecord, SubmittedReportRecord } from '../types/report';
import { formatVietnameseDateTime } from '../utils/storage';
import { loadLastUnitName } from '../utils/schoolSubmissions';

interface SubmitToSchoolModalProps {
  isOpen: boolean;
  onClose: () => void;
  report: ReportRecord;
  isSignedIn: boolean;
  userEmail?: string | null;
  existingSubmission: SubmittedReportRecord | null;
  isLoadingExisting?: boolean;
  onSignIn: () => void;
  onSubmit: (params: { unitName: string; submitterNote: string }) => Promise<void>;
}

export const SubmitToSchoolModal: React.FC<SubmitToSchoolModalProps> = ({
  isOpen,
  onClose,
  report,
  isSignedIn,
  userEmail,
  existingSubmission,
  isLoadingExisting = false,
  onSignIn,
  onSubmit,
}) => {
  const [unitName, setUnitName] = useState('');
  const [submitterNote, setSubmitterNote] = useState('');
  const [isSubmitting, setIsSubmitting] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (!isOpen) return;
    setError(null);
    setUnitName(existingSubmission?.unitName || loadLastUnitName() || '');
    setSubmitterNote(existingSubmission?.submitterNote || '');
  }, [isOpen, existingSubmission]);

  if (!isOpen) return null;

  const isAccepted = existingSubmission?.submissionStatus === 'Đã tiếp nhận';
  const hasOverflow =
    (report.rows?.length || 0) > 500 ||
    (report.sheets?.length || 0) > 25 ||
    (report.sheets || []).some((s) => (s.rows?.length || 0) > 500);

  const handleConfirm = async (e: React.FormEvent) => {
    e.preventDefault();
    setError(null);
    const trimmed = unitName.trim();
    if (!trimmed) {
      setError('Vui lòng nhập tên đơn vị báo cáo (ví dụ: Khoa Toán - Tin học, Phòng Đào tạo...).');
      return;
    }
    setIsSubmitting(true);
    try {
      await onSubmit({ unitName: trimmed, submitterNote: submitterNote.trim() });
      onClose();
    } catch (err) {
      setError(
        err instanceof Error
          ? err.message
          : 'Không thể nộp báo cáo lên Trường. Vui lòng thử lại.'
      );
    } finally {
      setIsSubmitting(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
      <div className="w-full max-w-lg rounded-2xl border border-slate-200 bg-white shadow-xl overflow-hidden">
        <div className="flex items-center justify-between border-b border-slate-200 bg-[#EEF4FF] px-5 py-4">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#1E3A8A] text-white">
              <Building2 className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2 className="truncate font-display text-sm font-bold text-[#1E3A8A]">
                Nộp báo cáo lên Trường
              </h2>
              <p className="truncate text-[11px] text-slate-600">{report.title}</p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-md p-1 text-slate-500 hover:bg-white/70"
            aria-label="Đóng"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="p-5 space-y-4">
          {!isSignedIn ? (
            <div className="space-y-3 text-center py-3">
              <p className="text-xs leading-relaxed text-slate-700">
                Để gửi báo cáo chính thức từ đơn vị lên Trường và theo dõi trạng thái tiếp nhận,
                Thầy/Cô vui lòng đăng nhập bằng tài khoản Google của đơn vị.
              </p>
              <button
                type="button"
                onClick={onSignIn}
                className="inline-flex items-center gap-2 rounded-lg bg-[#1E3A8A] px-4 py-2 text-xs font-semibold text-white hover:bg-[#172E6E]"
              >
                <LogIn className="h-4 w-4" />
                <span>Đăng nhập Google để nộp báo cáo</span>
              </button>
            </div>
          ) : isLoadingExisting ? (
            <div className="flex items-center justify-center gap-2 py-8 text-xs text-slate-600">
              <Loader2 className="h-4 w-4 animate-spin text-[#1E3A8A]" />
              <span>Đang kiểm tra trạng thái đã nộp...</span>
            </div>
          ) : (
            <form onSubmit={handleConfirm} className="space-y-4">
              {existingSubmission && (
                <div
                  className={`rounded-xl border px-3.5 py-2.5 text-xs space-y-1 ${
                    isAccepted
                      ? 'border-emerald-200 bg-emerald-50 text-emerald-900'
                      : existingSubmission.submissionStatus === 'Cần bổ sung'
                        ? 'border-amber-200 bg-amber-50 text-amber-950'
                        : 'border-blue-200 bg-blue-50 text-blue-900'
                  }`}
                >
                  <div className="flex items-center gap-1.5 font-semibold">
                    {isAccepted ? (
                      <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
                    ) : (
                      <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
                    )}
                    <span>
                      Trạng thái hiện tại: {existingSubmission.submissionStatus}
                    </span>
                  </div>
                  <p className="text-[11px] opacity-90">
                    Nộp lần gần nhất: {formatVietnameseDateTime(existingSubmission.clientSubmittedAt)}
                  </p>
                  {existingSubmission.schoolNote && (
                    <p className="pt-1 text-[11px] font-medium">
                      Phản hồi từ Trường: {existingSubmission.schoolNote}
                    </p>
                  )}
                </div>
              )}

              {hasOverflow && (
                <div className="flex items-start gap-2 rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-[11px] text-amber-950">
                  <AlertTriangle className="h-3.5 w-3.5 shrink-0 mt-0.5 text-amber-700" />
                  <span>
                    Báo cáo có bảng vượt 500 dòng hoặc 25 sheet nên bản nộp trực tuyến sẽ lưu phần
                    đầu (tối đa 500 dòng/sheet, 25 sheet). Đơn vị nên kèm tệp Excel đầy đủ qua kênh
                    văn bản nếu cần lưu toàn bộ số liệu chi tiết.
                  </span>
                </div>
              )}

              <div className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 text-[11px] text-slate-600">
                <p>
                  <span className="font-semibold text-slate-800">Tài khoản nộp:</span>{' '}
                  {userEmail || '—'}
                </p>
                <p>
                  <span className="font-semibold text-slate-800">Phạm vi hiển thị:</span> Chỉ đơn
                  vị nộp và Trường nhìn thấy bản nộp này; các bản nháp khác của đơn vị vẫn riêng
                  tư tuyệt đối.
                </p>
              </div>

              <div className="space-y-1.5">
                <label className="block text-xs font-semibold text-slate-800">
                  Tên đơn vị báo cáo <span className="text-rose-600">*</span>
                </label>
                <input
                  type="text"
                  value={unitName}
                  disabled={isAccepted}
                  onChange={(e) => setUnitName(e.target.value)}
                  placeholder="Ví dụ: Khoa Toán - Tin học, Phòng Kế hoạch - Tài chính..."
                  maxLength={200}
                  className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs text-slate-900 focus:border-[#1E3A8A] focus:outline-none focus:ring-2 focus:ring-[#1E3A8A]/15 disabled:bg-slate-100"
                />
              </div>

              <div className="space-y-1.5">
                <label className="block text-xs font-semibold text-slate-800">
                  Ghi chú gửi Trường (tùy chọn)
                </label>
                <textarea
                  value={submitterNote}
                  disabled={isAccepted}
                  onChange={(e) => setSubmitterNote(e.target.value)}
                  rows={3}
                  maxLength={2000}
                  placeholder="Ví dụ: Số liệu đã được Trưởng đơn vị rà soát ngày ..., có đính kèm đề xuất trọng tâm năm học tới."
                  className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs text-slate-900 focus:border-[#1E3A8A] focus:outline-none focus:ring-2 focus:ring-[#1E3A8A]/15 disabled:bg-slate-100"
                />
              </div>

              {error && (
                <p className="rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-xs text-rose-800">
                  {error}
                </p>
              )}

              <div className="flex items-center justify-end gap-2 pt-2 border-t border-slate-100">
                <button
                  type="button"
                  onClick={onClose}
                  className="rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
                >
                  Đóng
                </button>
                {!isAccepted && (
                  <button
                    type="submit"
                    disabled={isSubmitting}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-[#1E3A8A] px-4 py-2 text-xs font-semibold text-white hover:bg-[#172E6E] disabled:opacity-60 whitespace-nowrap"
                  >
                    {isSubmitting ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    ) : (
                      <Send className="h-3.5 w-3.5" />
                    )}
                    <span>
                      {existingSubmission ? 'Nộp lại bản cập nhật lên Trường' : 'Xác nhận nộp lên Trường'}
                    </span>
                  </button>
                )}
              </div>
            </form>
          )}
        </div>
      </div>
    </div>
  );
};
