import React, { useEffect, useState } from 'react';
import {
  CheckCircle2,
  Clock,
  Loader2,
  Lock,
  LogIn,
  LogOut,
  Mail,
  RefreshCw,
  ShieldCheck,
} from 'lucide-react';
import type { AccessUserRecord } from '../types/report';
import { formatVietnameseDateTime } from '../utils/storage';

export type AccessGateMode = 'loading' | 'signed-out' | 'pending' | 'locked' | 'error';

interface AccessGateScreenProps {
  mode: AccessGateMode;
  userEmail?: string | null;
  userName?: string | null;
  record?: AccessUserRecord | null;
  errorMessage?: string | null;
  isSigningIn?: boolean;
  onSignIn: () => void;
  onSignOut: () => void;
  onRefreshStatus: () => void;
  onSavePendingInfo?: (unitName: string, requestNote: string) => Promise<void>;
}

const ADMIN_CONTACT_EMAIL = 'banglv@hcmue.edu.vn';

export const AccessGateScreen: React.FC<AccessGateScreenProps> = ({
  mode,
  userEmail,
  userName,
  record,
  errorMessage,
  isSigningIn = false,
  onSignIn,
  onSignOut,
  onRefreshStatus,
  onSavePendingInfo,
}) => {
  const [unitName, setUnitName] = useState(record?.unitName || '');
  const [requestNote, setRequestNote] = useState(record?.requestNote || '');
  const [isSavingInfo, setIsSavingInfo] = useState(false);
  const [savedFeedback, setSavedFeedback] = useState<string | null>(null);
  const [saveError, setSaveError] = useState<string | null>(null);

  useEffect(() => {
    setUnitName(record?.unitName || '');
    setRequestNote(record?.requestNote || '');
  }, [record?.uid, record?.unitName, record?.requestNote]);

  const handleSubmitPending = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!onSavePendingInfo) return;
    setSaveError(null);
    setSavedFeedback(null);
    if (!unitName.trim()) {
      setSaveError('Vui lòng nhập tên Khoa / Phòng / Ban công tác để Thầy dễ nhận diện khi duyệt.');
      return;
    }
    setIsSavingInfo(true);
    try {
      await onSavePendingInfo(unitName.trim(), requestNote.trim());
      setSavedFeedback('Đã gửi thông tin đơn vị. Thầy sẽ xem và bấm duyệt cấp quyền.');
    } catch (err) {
      setSaveError(err instanceof Error ? err.message : 'Chưa thể lưu thông tin, vui lòng thử lại.');
    } finally {
      setIsSavingInfo(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col justify-between">
      {/* Subtle top institutional strip */}
      <header className="border-b border-slate-200 bg-white">
        <div className="mx-auto flex max-w-4xl items-center justify-between px-6 py-4">
          <div className="flex items-center gap-3 min-w-0">
            <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-lg bg-[#1E3A8A] text-white">
              <svg
                viewBox="0 0 24 24"
                className="h-5 w-5"
                fill="none"
                stroke="currentColor"
                strokeWidth="1.8"
              >
                <path d="M12 3L2 8l10 5 10-5-10-5z" />
                <path d="M6 10.5v5.5c0 1.66 2.69 3 6 3s6-1.34 6-3v-5.5" />
                <path d="M22 10v5" />
              </svg>
            </div>
            <div className="min-w-0">
              <p className="font-display text-sm font-bold text-[#1E3A8A] truncate">
                Phòng Sau đại học — Trường ĐHSP TP. Hồ Chí Minh
              </p>
              <p className="text-xs text-slate-500 truncate">
                Hệ thống Tổng hợp Báo cáo & Kho Dữ liệu Sau đại học
              </p>
            </div>
          </div>
          <div className="hidden sm:flex items-center gap-1.5 text-xs font-medium text-slate-500 whitespace-nowrap shrink-0">
            <ShieldCheck className="h-4 w-4 text-emerald-700" />
            <span>Truy cập kiểm soát duyệt trước</span>
          </div>
        </div>
      </header>

      {/* Main centered card */}
      <main className="mx-auto flex w-full max-w-lg flex-1 items-center justify-center px-6 py-10">
        <div className="w-full rounded-xl border border-slate-200 bg-white p-7 shadow-xs">
          {mode === 'loading' && (
            <div className="flex flex-col items-center py-8 text-center">
              <Loader2 className="h-8 w-8 animate-spin text-[#1E3A8A]" />
              <h1 className="mt-4 font-display text-lg font-bold text-slate-900">
                Đang kiểm tra quyền truy cập
              </h1>
              <p className="mt-1.5 text-sm text-slate-500">
                Vui lòng chờ trong giây lát hệ thống xác minh tài khoản của Thầy/Cô.
              </p>
            </div>
          )}

          {mode === 'signed-out' && (
            <div>
              <div className="inline-flex h-11 w-11 items-center justify-center rounded-lg bg-[#EEF4FF] text-[#1E3A8A]">
                <ShieldCheck className="h-6 w-6" />
              </div>
              <h1 className="mt-4 font-display text-xl font-bold text-slate-900">
                Đăng nhập nội bộ để tiếp tục
              </h1>
              <p className="mt-2 text-sm leading-relaxed text-slate-600">
                Hệ thống chỉ cho phép các tài khoản Google đã được Quản trị viên Phòng Sau đại học{' '}
                <strong className="font-semibold text-slate-800">phê duyệt</strong> truy cập.
                Không cần tạo mật khẩu riêng — Google tự bảo vệ tài khoản của Thầy/Cô.
              </p>

              {errorMessage && (
                <div className="mt-4 rounded-lg border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs leading-relaxed text-red-700">
                  {errorMessage}
                </div>
              )}

              <button
                type="button"
                disabled={isSigningIn}
                onClick={onSignIn}
                className="mt-6 flex w-full items-center justify-center gap-2 rounded-lg bg-[#1E3A8A] px-4 py-3 text-sm font-semibold text-white transition-colors hover:bg-[#172E6E] disabled:opacity-60 whitespace-nowrap"
              >
                {isSigningIn ? (
                  <Loader2 className="h-4 w-4 animate-spin shrink-0" />
                ) : (
                  <LogIn className="h-4 w-4 shrink-0" />
                )}
                <span>{isSigningIn ? 'Đang kết nối Google...' : 'Đăng nhập bằng tài khoản Google'}</span>
              </button>

              <div className="mt-6 border-t border-slate-100 pt-4 space-y-2 text-xs text-slate-500">
                <p>
                  <span className="font-semibold text-slate-700">Lần đầu đăng nhập:</span> Tài khoản
                  sẽ tự động ở trạng thái <span className="font-medium text-amber-700">Chờ duyệt</span>{' '}
                  để Phòng Sau đại học xác nhận đơn vị trước khi mở quyền.
                </p>
                <p className="flex items-center gap-1.5">
                  <Mail className="h-3.5 w-3.5 text-slate-400 shrink-0" />
                  <span>
                    Liên hệ cấp quyền:{' '}
                    <a
                      href={`mailto:${ADMIN_CONTACT_EMAIL}`}
                      className="font-medium text-[#1E3A8A] hover:underline"
                    >
                      {ADMIN_CONTACT_EMAIL}
                    </a>
                  </span>
                </p>
              </div>
            </div>
          )}

          {mode === 'pending' && (
            <div>
              <div className="inline-flex h-11 w-11 items-center justify-center rounded-lg bg-amber-50 text-amber-700">
                <Clock className="h-6 w-6" />
              </div>
              <h1 className="mt-4 font-display text-xl font-bold text-slate-900">
                Tài khoản đang chờ phê duyệt
              </h1>
              <p className="mt-2 text-sm leading-relaxed text-slate-600">
                Email <strong className="font-semibold text-slate-900">{userEmail}</strong> đã được
                ghi nhận trong danh sách chờ duyệt. Thầy/Cô vui lòng khai báo đúng tên đơn vị để
                Quản trị viên bấm <span className="font-semibold text-emerald-700">Duyệt</span>.
              </p>

              <div className="mt-4 rounded-lg border border-slate-200 bg-slate-50 px-3.5 py-2.5 text-xs text-slate-600 space-y-0.5">
                <p className="font-semibold text-slate-800">{userName || userEmail}</p>
                <p className="truncate">{userEmail}</p>
                {record?.lastLoginAt && (
                  <p className="text-[11px] text-slate-500 font-mono-num">
                    Ghi nhận lúc {formatVietnameseDateTime(record.lastLoginAt)}
                  </p>
                )}
              </div>

              <form onSubmit={handleSubmitPending} className="mt-5 space-y-3.5">
                <div>
                  <label className="mb-1 block text-xs font-semibold text-slate-700">
                    Đơn vị công tác (Khoa / Phòng / Ban) <span className="text-red-600">*</span>
                  </label>
                  <input
                    type="text"
                    value={unitName}
                    onChange={(e) => setUnitName(e.target.value)}
                    placeholder="Ví dụ: Khoa Toán - Tin, Phòng Đào tạo..."
                    className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A8A] focus:outline-none"
                  />
                </div>
                <div>
                  <label className="mb-1 block text-xs font-semibold text-slate-700">
                    Ghi chú gửi Quản trị viên (không bắt buộc)
                  </label>
                  <textarea
                    rows={2}
                    value={requestNote}
                    onChange={(e) => setRequestNote(e.target.value)}
                    placeholder="Ví dụ: Phụ trách tổng hợp báo cáo SĐH của khoa..."
                    className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A8A] focus:outline-none resize-none"
                  />
                </div>

                {saveError && (
                  <p className="rounded-md bg-red-50 px-3 py-2 text-xs text-red-700">
                    {saveError}
                  </p>
                )}
                {savedFeedback && (
                  <p className="flex items-start gap-1.5 rounded-md bg-emerald-50 px-3 py-2 text-xs text-emerald-800">
                    <CheckCircle2 className="mt-0.5 h-3.5 w-3.5 shrink-0" />
                    <span>{savedFeedback}</span>
                  </p>
                )}

                <button
                  type="submit"
                  disabled={isSavingInfo}
                  className="flex w-full items-center justify-center gap-2 rounded-lg bg-[#1E3A8A] px-4 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-[#172E6E] disabled:opacity-60 whitespace-nowrap"
                >
                  {isSavingInfo && <Loader2 className="h-4 w-4 animate-spin shrink-0" />}
                  <span>Gửi / Cập nhật thông tin đơn vị</span>
                </button>
              </form>

              <div className="mt-5 flex items-center justify-between gap-2 border-t border-slate-100 pt-4">
                <button
                  type="button"
                  onClick={onRefreshStatus}
                  className="flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
                >
                  <RefreshCw className="h-3.5 w-3.5 shrink-0" />
                  <span>Kiểm tra lại trạng thái</span>
                </button>
                <button
                  type="button"
                  onClick={onSignOut}
                  className="flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-600 hover:bg-slate-50 whitespace-nowrap shrink-0"
                >
                  <LogOut className="h-3.5 w-3.5 shrink-0" />
                  <span>Đăng xuất</span>
                </button>
              </div>
            </div>
          )}

          {mode === 'locked' && (
            <div>
              <div className="inline-flex h-11 w-11 items-center justify-center rounded-lg bg-rose-50 text-rose-700">
                <Lock className="h-6 w-6" />
              </div>
              <h1 className="mt-4 font-display text-xl font-bold text-slate-900">
                Tài khoản đã bị tạm khóa
              </h1>
              <p className="mt-2 text-sm leading-relaxed text-slate-600">
                Tài khoản <strong className="font-semibold text-slate-900">{userEmail}</strong> hiện
                không được phép truy cập hệ thống.
              </p>

              <div className="mt-4 rounded-lg border border-rose-200 bg-rose-50 px-3.5 py-3 text-xs leading-relaxed text-rose-900">
                <p className="font-semibold">Lý do khóa:</p>
                <p className="mt-0.5">
                  {record?.lockReason ||
                    'Tạm khóa theo yêu cầu quản trị của Phòng Sau đại học.'}
                </p>
              </div>

              <p className="mt-4 flex items-center gap-1.5 text-xs text-slate-500">
                <Mail className="h-3.5 w-3.5 text-slate-400 shrink-0" />
                <span>
                  Nếu cần mở lại, vui lòng liên hệ:{' '}
                  <a
                    href={`mailto:${ADMIN_CONTACT_EMAIL}`}
                    className="font-medium text-[#1E3A8A] hover:underline"
                  >
                    {ADMIN_CONTACT_EMAIL}
                  </a>
                </span>
              </p>

              <div className="mt-6 flex items-center justify-between gap-2 border-t border-slate-100 pt-4">
                <button
                  type="button"
                  onClick={onRefreshStatus}
                  className="flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
                >
                  <RefreshCw className="h-3.5 w-3.5 shrink-0" />
                  <span>Kiểm tra lại</span>
                </button>
                <button
                  type="button"
                  onClick={onSignOut}
                  className="flex items-center gap-1.5 rounded-lg bg-slate-900 px-3.5 py-2 text-xs font-semibold text-white hover:bg-slate-800 whitespace-nowrap shrink-0"
                >
                  <LogOut className="h-3.5 w-3.5 shrink-0" />
                  <span>Đăng xuất</span>
                </button>
              </div>
            </div>
          )}

          {mode === 'error' && (
            <div>
              <h1 className="font-display text-lg font-bold text-slate-900">
                Không thể kiểm tra quyền truy cập
              </h1>
              <p className="mt-2 text-sm leading-relaxed text-red-700 bg-red-50 border border-red-200 rounded-lg px-3.5 py-2.5">
                {errorMessage && /quota limit|quota exceeded|resource-exhausted|free daily read units/i.test(errorMessage)
                  ? 'Cơ sở dữ liệu đám mây tạm hết hạn mức đọc miễn phí hôm nay (tự đặt lại khoảng 14h–15h giờ Việt Nam). Dữ liệu đã lưu trên máy vẫn an toàn. Vui lòng thử lại sau khi hạn mức được mở lại hoặc liên hệ Quản trị viên Phòng Sau đại học.'
                  : errorMessage && /client is offline|could not reach cloud firestore|unavailable|deadline-exceeded|failed to fetch/i.test(errorMessage)
                    ? 'Kết nối mạng tới máy chủ đám mây tạm thời chậm hoặc bị gián đoạn. Dữ liệu đã lưu trên máy vẫn an toàn — vui lòng kiểm tra lại Internet rồi bấm Thử lại.'
                    : errorMessage || 'Kết nối tới máy chủ phân quyền tạm gián đoạn. Vui lòng thử lại.'}
              </p>
              <div className="mt-5 flex items-center justify-between gap-2">
                <button
                  type="button"
                  onClick={onRefreshStatus}
                  className="flex items-center gap-1.5 rounded-lg bg-[#1E3A8A] px-3.5 py-2 text-xs font-semibold text-white hover:bg-[#172E6E] whitespace-nowrap shrink-0"
                >
                  <RefreshCw className="h-3.5 w-3.5 shrink-0" />
                  <span>Thử lại</span>
                </button>
                <button
                  type="button"
                  onClick={onSignOut}
                  className="flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-600 hover:bg-slate-50 whitespace-nowrap shrink-0"
                >
                  <LogOut className="h-3.5 w-3.5 shrink-0" />
                  <span>Đăng xuất</span>
                </button>
              </div>
            </div>
          )}
        </div>
      </main>

      <footer className="border-t border-slate-200 bg-white py-3 text-center text-[11px] text-slate-500">
        Phòng Sau đại học · Trường Đại học Sư phạm Thành phố Hồ Chí Minh
      </footer>
    </div>
  );
};
