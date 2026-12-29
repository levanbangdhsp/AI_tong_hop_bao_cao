import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  BookOpen,
  Bug,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Clock,
  Copy,
  HelpCircle,
  Inbox,
  LifeBuoy,
  Loader2,
  LogIn,
  Mail,
  RefreshCw,
  Search,
  Send,
  Trash2,
  X,
} from 'lucide-react';
import type {
  SupportTicketCategory,
  SupportTicketPriority,
  SupportTicketRecord,
  SupportTicketStatus,
} from '../types/report';
import { loadLastUnitName } from '../utils/schoolSubmissions';
import { formatVietnameseDateTime } from '../utils/storage';

const SUPPORT_EMAIL = 'banglv@hcmue.edu.vn';

interface SupportCenterModalProps {
  isOpen: boolean;
  onClose: () => void;
  pageContext: string;
  isSignedIn: boolean;
  userEmail?: string | null;
  isSchoolAdmin: boolean;
  tickets: SupportTicketRecord[];
  isLoadingTickets: boolean;
  ticketsError?: string | null;
  onSignIn: () => void;
  onRefreshTickets: () => void;
  onCreateTicket: (params: {
    unitName: string;
    category: SupportTicketCategory;
    priority: SupportTicketPriority;
    subject: string;
    description: string;
    pageContext: string;
  }) => Promise<void>;
  onReplyTicket: (params: {
    ticketId: string;
    status: SupportTicketStatus;
    adminReply: string;
  }) => Promise<void>;
  onDeleteTicket: (ticketId: string) => Promise<void>;
}

const CATEGORIES: SupportTicketCategory[] = [
  'Báo lỗi kỹ thuật',
  'Hỗ trợ sử dụng',
  'Đề xuất cải tiến',
];

const QUICK_FAQS = [
  {
    q: 'Làm sao để dữ liệu tự đồng bộ giữa máy ở trường và máy ở nhà?',
    a: 'Bấm nút “Đăng nhập đồng bộ” ở góc trên bên phải hoặc thanh bên trái bằng cùng một tài khoản Google. Toàn bộ báo cáo, Kho Dữ liệu Tổng, thư viện mẫu và thẻ báo cáo đặc thù sẽ tự động đồng bộ hai chiều — kể cả các bảng lớn nhiều trăm/nghìn dòng và file mẫu cỡ lớn.',
  },
  {
    q: 'Khi mở link web chia sẻ, các khoa và phòng ban khác có thấy dữ liệu của tôi không?',
    a: 'Hoàn toàn KHÔNG. Dữ liệu làm việc và Kho Tổng được khóa riêng tuyệt đối theo từng tài khoản Google và từng máy tính. Đơn vị khác chỉ nhìn thấy báo cáo của chính mình; riêng mục “Báo cáo nộp lên Trường” chỉ có quản trị viên Nhà trường mới xem được toàn bộ báo cáo các đơn vị đã nộp.',
  },
  {
    q: 'Chức năng “Nạp từ Google Sheets” có an toàn cho file riêng tư không?',
    a: 'Có. Hệ thống chỉ xin quyền chỉ-đọc do chính Google xác thực, chỉ tải đúng các tab số liệu Thầy/Cô tick chọn (tự động cảnh báo tránh các tab tài khoản/mật khẩu), và tự động ngắt kết nối ngay sau khi lưu xong vào Kho Dữ liệu Tổng.',
  },
  {
    q: 'Làm thế nào để nộp báo cáo chính thức từ Khoa/Phòng ban lên Trường?',
    a: 'Sau khi tổng hợp và rà soát xong báo cáo, mở báo cáo đó và bấm nút “Nộp lên Trường”. Nhập tên đơn vị và ghi chú (nếu có), sau đó có thể theo dõi trạng thái “Đã nộp lên Trường / Cần bổ sung / Đã tiếp nhận” tại mục “Đã nộp lên Trường” ở thanh bên trái.',
  },
  {
    q: 'Gặp lỗi mạng hoặc báo phiên làm việc hết hạn thì nên xử lý thế nào?',
    a: 'Thầy/Cô hãy tải lại trang (F5) và kiểm tra kết nối mạng, sau đó thử thao tác lại. Dữ liệu báo cáo đang có luôn được lưu an toàn trên bộ nhớ lớn của máy tính. Nếu vẫn gặp lỗi, hãy gửi phiếu “Báo lỗi kỹ thuật” ngay trong hộp thoại này kèm mô tả màn hình đang mở.',
  },
];

function getStatusColor(status: SupportTicketStatus): string {
  if (status === 'Đã giải quyết') {
    return 'border-emerald-200 bg-emerald-50 text-emerald-800';
  }
  if (status === 'Đang xử lý') {
    return 'border-amber-200 bg-amber-50 text-amber-900';
  }
  return 'border-blue-200 bg-blue-50 text-[#1E3A8A]';
}

export const SupportCenterModal: React.FC<SupportCenterModalProps> = ({
  isOpen,
  onClose,
  pageContext,
  isSignedIn,
  userEmail,
  isSchoolAdmin,
  tickets,
  isLoadingTickets,
  ticketsError,
  onSignIn,
  onRefreshTickets,
  onCreateTicket,
  onReplyTicket,
  onDeleteTicket,
}) => {
  const [activeTab, setActiveTab] = useState<'new' | 'tickets' | 'faq'>('new');
  const [copiedEmail, setCopiedEmail] = useState(false);

  // Create form state
  const [unitName, setUnitName] = useState('');
  const [category, setCategory] = useState<SupportTicketCategory>('Báo lỗi kỹ thuật');
  const [priority, setPriority] = useState<SupportTicketPriority>('Bình thường');
  const [subject, setSubject] = useState('');
  const [description, setDescription] = useState('');
  const [isSubmitting, setIsSubmitting] = useState(false);
  const [submitError, setSubmitError] = useState<string | null>(null);
  const [submitSuccess, setSubmitSuccess] = useState<string | null>(null);

  // Tickets tab state
  const [statusFilter, setStatusFilter] = useState<'Tất cả' | SupportTicketStatus>('Tất cả');
  const [ticketSearch, setTicketSearch] = useState('');
  const [selectedTicketId, setSelectedTicketId] = useState<string | null>(null);
  const [replyDraft, setReplyDraft] = useState('');
  const [isUpdatingTicket, setIsUpdatingTicket] = useState(false);
  const [ticketActionMsg, setTicketActionMsg] = useState<string | null>(null);
  const [ticketActionErr, setTicketActionErr] = useState<string | null>(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);

  // FAQ state
  const [openFaqIdx, setOpenFaqIdx] = useState<number | null>(0);

  useEffect(() => {
    if (!isOpen) return;
    setUnitName((prev) => prev || loadLastUnitName());
    setSubmitError(null);
    setSubmitSuccess(null);
    setTicketActionMsg(null);
    setTicketActionErr(null);
    setConfirmDeleteId(null);
    if (isSchoolAdmin) {
      setActiveTab('tickets');
    } else {
      setActiveTab('new');
    }
  }, [isOpen, isSchoolAdmin]);

  const unreadOrOpenCount = useMemo(() => {
    if (isSchoolAdmin) {
      return tickets.filter((t) => t.status === 'Mới gửi').length;
    }
    return tickets.filter((t) => t.status === 'Đã giải quyết' && Boolean(t.adminReply)).length;
  }, [tickets, isSchoolAdmin]);

  const filteredTickets = useMemo(() => {
    const q = ticketSearch.trim().toLowerCase();
    return tickets.filter((t) => {
      if (statusFilter !== 'Tất cả' && t.status !== statusFilter) return false;
      if (!q) return true;
      return (
        t.subject.toLowerCase().includes(q) ||
        t.description.toLowerCase().includes(q) ||
        t.unitName.toLowerCase().includes(q) ||
        t.createdByEmail.toLowerCase().includes(q) ||
        t.category.toLowerCase().includes(q)
      );
    });
  }, [tickets, statusFilter, ticketSearch]);

  const selectedTicket = useMemo(() => {
    if (!selectedTicketId) return filteredTickets[0] || null;
    return (
      filteredTickets.find((t) => t.id === selectedTicketId) ||
      tickets.find((t) => t.id === selectedTicketId) ||
      filteredTickets[0] ||
      null
    );
  }, [filteredTickets, tickets, selectedTicketId]);

  useEffect(() => {
    if (selectedTicket) {
      setReplyDraft(selectedTicket.adminReply || '');
    } else {
      setReplyDraft('');
    }
  }, [selectedTicket?.id, selectedTicket?.adminReply]);

  if (!isOpen) return null;

  const handleCopyEmail = async () => {
    try {
      await navigator.clipboard.writeText(SUPPORT_EMAIL);
      setCopiedEmail(true);
      setTimeout(() => setCopiedEmail(false), 2000);
    } catch {
      // Fallback ignored
    }
  };

  const handleSubmitForm = async (e: React.FormEvent) => {
    e.preventDefault();
    setSubmitError(null);
    setSubmitSuccess(null);

    if (!isSignedIn) {
      setSubmitError('Vui lòng đăng nhập tài khoản Google để gửi yêu cầu hỗ trợ / báo lỗi.');
      return;
    }

    setIsSubmitting(true);
    try {
      await onCreateTicket({
        unitName,
        category,
        priority,
        subject,
        description,
        pageContext,
      });
      setSubject('');
      setDescription('');
      setPriority('Bình thường');
      setSubmitSuccess(
        'Đã gửi yêu cầu thành công tới quản trị viên Nhà trường. Thầy/Cô có thể theo dõi phản hồi tại mục "Yêu cầu đã gửi".'
      );
      setActiveTab('tickets');
    } catch (err) {
      setSubmitError(
        err instanceof Error ? err.message : 'Không thể gửi yêu cầu hỗ trợ. Vui lòng thử lại.'
      );
    } finally {
      setIsSubmitting(false);
    }
  };

  const handleAdminStatusUpdate = async (status: SupportTicketStatus) => {
    if (!selectedTicket) return;
    setIsUpdatingTicket(true);
    setTicketActionMsg(null);
    setTicketActionErr(null);
    try {
      await onReplyTicket({
        ticketId: selectedTicket.id,
        status,
        adminReply: replyDraft,
      });
      setTicketActionMsg(`Đã cập nhật trạng thái "${status}" và lưu phản hồi.`);
      setTimeout(() => setTicketActionMsg(null), 4000);
    } catch (err) {
      setTicketActionErr(
        err instanceof Error ? err.message : 'Không thể cập nhật yêu cầu hỗ trợ.'
      );
    } finally {
      setIsUpdatingTicket(false);
    }
  };

  const handleDelete = async (ticketId: string) => {
    setIsUpdatingTicket(true);
    setTicketActionErr(null);
    try {
      await onDeleteTicket(ticketId);
      setConfirmDeleteId(null);
      if (selectedTicketId === ticketId) setSelectedTicketId(null);
    } catch (err) {
      setTicketActionErr(
        err instanceof Error ? err.message : 'Không thể xóa yêu cầu này.'
      );
    } finally {
      setIsUpdatingTicket(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-3 sm:p-4"
      role="dialog"
      aria-modal="true"
      aria-label="Hỗ trợ và Báo lỗi hệ thống"
    >
      <div className="flex max-h-[90vh] w-full max-w-4xl flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-xl">
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-slate-200 bg-[#EEF4FF] px-5 py-4">
          <div className="flex items-center gap-3 min-w-0">
            <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-[#1E3A8A] text-white">
              <LifeBuoy className="h-5 w-5" />
            </div>
            <div className="min-w-0">
              <h2 className="truncate font-display text-sm sm:text-base font-bold text-[#1E3A8A]">
                Trung tâm Hỗ trợ &amp; Báo lỗi
              </h2>
              <p className="truncate text-[11px] text-slate-600">
                Phòng Sau đại học · Trường Đại học Sư phạm TP. Hồ Chí Minh
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-md p-1.5 text-slate-500 hover:bg-blue-100 hover:text-slate-900"
            aria-label="Đóng"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Contact Strip + Tab Switcher */}
        <div className="border-b border-slate-200 bg-slate-50/80 px-5 pt-3">
          <div className="mb-3 flex flex-wrap items-center justify-between gap-2 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs">
            <div className="flex items-center gap-2 text-slate-700 min-w-0">
              <Mail className="h-3.5 w-3.5 shrink-0 text-[#1E3A8A]" />
              <span className="truncate">
                Liên hệ trực tiếp quản trị viên:{' '}
                <a
                  href={`mailto:${SUPPORT_EMAIL}`}
                  className="font-semibold text-[#1E3A8A] hover:underline"
                >
                  {SUPPORT_EMAIL}
                </a>
              </span>
            </div>
            <button
              type="button"
              onClick={() => void handleCopyEmail()}
              className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-slate-50 px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-100 whitespace-nowrap shrink-0"
            >
              {copiedEmail ? (
                <>
                  <Check className="h-3 w-3 text-emerald-600" />
                  <span>Đã sao chép</span>
                </>
              ) : (
                <>
                  <Copy className="h-3 w-3" />
                  <span>Sao chép email</span>
                </>
              )}
            </button>
          </div>

          <div className="flex flex-wrap items-center gap-1">
            <button
              type="button"
              onClick={() => setActiveTab('new')}
              className={`inline-flex items-center gap-1.5 border-b-2 px-3.5 py-2 text-xs font-semibold transition-colors whitespace-nowrap ${
                activeTab === 'new'
                  ? 'border-[#1E3A8A] text-[#1E3A8A]'
                  : 'border-transparent text-slate-600 hover:text-slate-900'
              }`}
            >
              <Bug className="h-3.5 w-3.5" />
              <span>Gửi yêu cầu / Báo lỗi</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setActiveTab('tickets');
                if (isSignedIn) onRefreshTickets();
              }}
              className={`inline-flex items-center gap-1.5 border-b-2 px-3.5 py-2 text-xs font-semibold transition-colors whitespace-nowrap ${
                activeTab === 'tickets'
                  ? 'border-[#1E3A8A] text-[#1E3A8A]'
                  : 'border-transparent text-slate-600 hover:text-slate-900'
              }`}
            >
              <Inbox className="h-3.5 w-3.5" />
              <span>{isSchoolAdmin ? 'Hộp thư tiếp nhận' : 'Yêu cầu đã gửi'}</span>
              {tickets.length > 0 && (
                <span className="font-mono-num rounded bg-slate-200/80 px-1.5 py-0.5 text-[10px] font-bold text-slate-800">
                  {isSchoolAdmin && unreadOrOpenCount > 0 ? `${unreadOrOpenCount} mới` : tickets.length}
                </span>
              )}
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('faq')}
              className={`inline-flex items-center gap-1.5 border-b-2 px-3.5 py-2 text-xs font-semibold transition-colors whitespace-nowrap ${
                activeTab === 'faq'
                  ? 'border-[#1E3A8A] text-[#1E3A8A]'
                  : 'border-transparent text-slate-600 hover:text-slate-900'
              }`}
            >
              <BookOpen className="h-3.5 w-3.5" />
              <span>Hướng dẫn nhanh</span>
            </button>
          </div>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-5">
          {activeTab === 'new' && (
            <form onSubmit={(e) => void handleSubmitForm(e)} className="space-y-4">
              {!isSignedIn && (
                <div className="flex flex-col gap-2.5 rounded-xl border border-amber-200 bg-amber-50/80 px-4 py-3 sm:flex-row sm:items-center sm:justify-between">
                  <div className="flex items-start gap-2 text-xs text-amber-950">
                    <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-700" />
                    <span>
                      Vui lòng đăng nhập tài khoản Google để gửi phiếu trực tuyến và nhận phản hồi từ quản trị viên (hoặc gửi email trực tiếp tới{' '}
                      <span className="font-semibold">{SUPPORT_EMAIL}</span>).
                    </span>
                  </div>
                  <button
                    type="button"
                    onClick={onSignIn}
                    className="inline-flex items-center justify-center gap-1.5 rounded-lg bg-[#1E3A8A] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#1E40AF] whitespace-nowrap shrink-0"
                  >
                    <LogIn className="h-3.5 w-3.5" />
                    <span>Đăng nhập Google</span>
                  </button>
                </div>
              )}

              {submitError && (
                <div className="flex items-start gap-2 rounded-lg border border-rose-200 bg-rose-50 px-3 py-2.5 text-xs text-rose-800">
                  <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-rose-700" />
                  <span>{submitError}</span>
                </div>
              )}

              {submitSuccess && (
                <div className="flex items-start gap-2 rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2.5 text-xs text-emerald-900">
                  <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-700" />
                  <span>{submitSuccess}</span>
                </div>
              )}

              <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                <div>
                  <label className="mb-1 block text-xs font-semibold text-slate-800">
                    Đơn vị công tác (Khoa / Phòng / Ban) *
                  </label>
                  <input
                    type="text"
                    required
                    maxLength={200}
                    value={unitName}
                    onChange={(e) => setUnitName(e.target.value)}
                    placeholder="Ví dụ: Khoa Toán - Tin học, Phòng Đào tạo..."
                    className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A8A] focus:outline-none"
                  />
                </div>

                <div className="grid grid-cols-2 gap-2.5">
                  <div>
                    <label className="mb-1 block text-xs font-semibold text-slate-800">
                      Phân loại
                    </label>
                    <select
                      value={category}
                      onChange={(e) => setCategory(e.target.value as SupportTicketCategory)}
                      className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-xs text-slate-900 focus:border-[#1E3A8A] focus:outline-none"
                    >
                      {CATEGORIES.map((c) => (
                        <option key={c} value={c}>
                          {c}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div>
                    <label className="mb-1 block text-xs font-semibold text-slate-800">
                      Mức độ ưu tiên
                    </label>
                    <select
                      value={priority}
                      onChange={(e) => setPriority(e.target.value as SupportTicketPriority)}
                      className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-xs text-slate-900 focus:border-[#1E3A8A] focus:outline-none"
                    >
                      <option value="Bình thường">Bình thường</option>
                      <option value="Gấp">Gấp</option>
                    </select>
                  </div>
                </div>
              </div>

              <div>
                <label className="mb-1 block text-xs font-semibold text-slate-800">
                  Tiêu đề ngắn gọn *
                </label>
                <input
                  type="text"
                  required
                  maxLength={200}
                  value={subject}
                  onChange={(e) => setSubject(e.target.value)}
                  placeholder="Ví dụ: Không xuất được file Excel bảng tổng hợp tuyển sinh..."
                  className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A8A] focus:outline-none"
                />
              </div>

              <div>
                <label className="mb-1 block text-xs font-semibold text-slate-800">
                  Mô tả chi tiết lỗi hoặc nội dung cần hỗ trợ *
                </label>
                <textarea
                  required
                  rows={5}
                  maxLength={3000}
                  value={description}
                  onChange={(e) => setDescription(e.target.value)}
                  placeholder="Mô tả thao tác vừa thực hiện, thông báo lỗi hiển thị (nếu có) và mong muốn của đơn vị..."
                  className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A8A] focus:outline-none"
                />
                <div className="mt-1 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-500">
                  <span>Tự động đính kèm màn hình đang mở: {pageContext}</span>
                  <span className="font-mono-num">{description.length}/3000</span>
                </div>
              </div>

              <div className="flex flex-wrap items-center justify-end gap-2 border-t border-slate-100 pt-3">
                <button
                  type="button"
                  onClick={onClose}
                  className="rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
                >
                  Đóng
                </button>
                <button
                  type="submit"
                  disabled={!isSignedIn || isSubmitting}
                  className="inline-flex items-center gap-1.5 rounded-lg bg-[#1E3A8A] px-4 py-2 text-xs font-semibold text-white hover:bg-[#1E40AF] disabled:opacity-50 whitespace-nowrap"
                >
                  {isSubmitting ? (
                    <Loader2 className="h-3.5 w-3.5 animate-spin" />
                  ) : (
                    <Send className="h-3.5 w-3.5" />
                  )}
                  <span>{isSubmitting ? 'Đang gửi...' : 'Gửi tới quản trị viên'}</span>
                </button>
              </div>
            </form>
          )}

          {activeTab === 'tickets' && (
            <div className="space-y-3">
              {!isSignedIn ? (
                <div className="rounded-xl border border-dashed border-slate-300 bg-slate-50/70 px-5 py-10 text-center space-y-3">
                  <HelpCircle className="mx-auto h-7 w-7 text-slate-400" />
                  <p className="text-xs font-medium text-slate-700">
                    Đăng nhập Google để xem các yêu cầu đã gửi và phản hồi từ quản trị viên.
                  </p>
                  <button
                    type="button"
                    onClick={onSignIn}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-[#1E3A8A] px-4 py-2 text-xs font-semibold text-white hover:bg-[#1E40AF]"
                  >
                    <LogIn className="h-3.5 w-3.5" />
                    <span>Đăng nhập Google</span>
                  </button>
                </div>
              ) : (
                <>
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex flex-1 min-w-[200px] items-center gap-2">
                      <div className="relative flex-1">
                        <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                        <input
                          type="text"
                          value={ticketSearch}
                          onChange={(e) => setTicketSearch(e.target.value)}
                          placeholder="Tìm theo tiêu đề, đơn vị, email..."
                          className="w-full rounded-lg border border-slate-200 bg-white py-1.5 pl-8 pr-3 text-xs text-slate-800 focus:border-[#1E3A8A] focus:outline-none"
                        />
                      </div>
                      <select
                        value={statusFilter}
                        onChange={(e) =>
                          setStatusFilter(e.target.value as 'Tất cả' | SupportTicketStatus)
                        }
                        className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs text-slate-700 focus:border-[#1E3A8A] focus:outline-none"
                      >
                        <option value="Tất cả">Mọi trạng thái</option>
                        <option value="Mới gửi">Mới gửi</option>
                        <option value="Đang xử lý">Đang xử lý</option>
                        <option value="Đã giải quyết">Đã giải quyết</option>
                      </select>
                    </div>
                    <button
                      type="button"
                      disabled={isLoadingTickets}
                      onClick={onRefreshTickets}
                      className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
                    >
                      <RefreshCw
                        className={`h-3.5 w-3.5 ${isLoadingTickets ? 'animate-spin' : ''}`}
                      />
                      <span>Làm mới</span>
                    </button>
                  </div>

                  {submitSuccess && (
                    <div className="rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs text-emerald-900">
                      {submitSuccess}
                    </div>
                  )}

                  {ticketsError && (
                    <div className="rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-xs text-rose-800">
                      {ticketsError}
                    </div>
                  )}

                  {filteredTickets.length === 0 ? (
                    <div className="rounded-xl border border-dashed border-slate-200 px-5 py-10 text-center">
                      <Inbox className="mx-auto mb-2 h-6 w-6 text-slate-400" />
                      <p className="text-xs font-medium text-slate-700">
                        {isLoadingTickets
                          ? 'Đang tải danh sách yêu cầu...'
                          : 'Chưa có yêu cầu hỗ trợ hoặc báo lỗi nào.'}
                      </p>
                      <p className="mt-1 text-[11px] text-slate-500">
                        {isSchoolAdmin
                          ? 'Khi các khoa/phòng ban gửi phản ánh, danh sách sẽ hiển thị riêng tại đây.'
                          : 'Mọi yêu cầu Thầy/Cô gửi sẽ được bảo mật riêng và theo dõi trạng thái xử lý tại đây.'}
                      </p>
                    </div>
                  ) : (
                    <div className="grid grid-cols-1 gap-3 md:grid-cols-5">
                      {/* List column */}
                      <div className="md:col-span-2 max-h-[420px] overflow-y-auto space-y-1.5 pr-0.5">
                        {filteredTickets.map((t) => {
                          const isSelected = selectedTicket?.id === t.id;
                          return (
                            <button
                              key={t.id}
                              type="button"
                              onClick={() => {
                                setSelectedTicketId(t.id);
                                setConfirmDeleteId(null);
                                setTicketActionMsg(null);
                                setTicketActionErr(null);
                              }}
                              className={`w-full rounded-lg border p-3 text-left transition-colors ${
                                isSelected
                                  ? 'border-[#1E3A8A]/50 bg-[#EEF4FF]'
                                  : 'border-slate-200 bg-white hover:bg-slate-50'
                              }`}
                            >
                              <div className="flex items-start justify-between gap-2">
                                <span className="line-clamp-2 text-xs font-semibold text-slate-900">
                                  {t.subject}
                                </span>
                                {t.priority === 'Gấp' && (
                                  <span className="shrink-0 rounded bg-rose-100 px-1.5 py-0.5 text-[10px] font-bold text-rose-800">
                                    Gấp
                                  </span>
                                )}
                              </div>
                              <div className="mt-1.5 flex flex-wrap items-center gap-x-1.5 gap-y-0.5 text-[10px] text-slate-500">
                                <span className="font-medium text-slate-700 truncate max-w-[130px]">
                                  {t.unitName}
                                </span>
                                <span>·</span>
                                <span className="font-mono-num">
                                  {formatVietnameseDateTime(t.clientCreatedAt)}
                                </span>
                              </div>
                              <div className="mt-1.5 flex items-center justify-between gap-2">
                                <span className="text-[10px] text-slate-500">{t.category}</span>
                                <span
                                  className={`rounded border px-1.5 py-0.5 text-[10px] font-semibold ${getStatusColor(
                                    t.status
                                  )}`}
                                >
                                  {t.status}
                                </span>
                              </div>
                            </button>
                          );
                        })}
                      </div>

                      {/* Detail & Reply column */}
                      <div className="md:col-span-3 rounded-xl border border-slate-200 bg-slate-50/50 p-4 space-y-3">
                        {selectedTicket ? (
                          <>
                            <div className="flex items-start justify-between gap-2">
                              <div className="min-w-0">
                                <h3 className="text-sm font-bold text-slate-900">
                                  {selectedTicket.subject}
                                </h3>
                                <p className="mt-0.5 text-[11px] text-slate-600">
                                  {selectedTicket.unitName} · {selectedTicket.createdByEmail} ·{' '}
                                  <span className="font-mono-num">
                                    {formatVietnameseDateTime(selectedTicket.clientCreatedAt)}
                                  </span>
                                </p>
                              </div>
                              <span
                                className={`shrink-0 rounded border px-2 py-0.5 text-[10px] font-semibold ${getStatusColor(
                                  selectedTicket.status
                                )}`}
                              >
                                {selectedTicket.status}
                              </span>
                            </div>

                            <div className="flex flex-wrap items-center gap-x-2 gap-y-1 text-[11px] text-slate-500 border-b border-slate-200 pb-2">
                              <span>Phân loại: {selectedTicket.category}</span>
                              <span>·</span>
                              <span>Mức độ: {selectedTicket.priority}</span>
                              {selectedTicket.pageContext && (
                                <>
                                  <span>·</span>
                                  <span>Màn hình: {selectedTicket.pageContext}</span>
                                </>
                              )}
                            </div>

                            <div className="rounded-lg border border-slate-200 bg-white p-3 text-xs leading-relaxed text-slate-800 whitespace-pre-wrap">
                              {selectedTicket.description}
                            </div>

                            {ticketActionMsg && (
                              <div className="rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs text-emerald-900">
                                {ticketActionMsg}
                              </div>
                            )}
                            {ticketActionErr && (
                              <div className="rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-xs text-rose-800">
                                {ticketActionErr}
                              </div>
                            )}

                            {isSchoolAdmin ? (
                              <div className="space-y-2 border-t border-slate-200 pt-3">
                                <label className="block text-xs font-semibold text-slate-800">
                                  Phản hồi của quản trị viên
                                </label>
                                <textarea
                                  rows={3}
                                  maxLength={2000}
                                  value={replyDraft}
                                  onChange={(e) => setReplyDraft(e.target.value)}
                                  placeholder="Nhập hướng dẫn khắc phục hoặc xác nhận đã sửa lỗi cho đơn vị..."
                                  className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs text-slate-900 focus:border-[#1E3A8A] focus:outline-none"
                                />
                                <div className="flex flex-wrap items-center justify-between gap-2">
                                  <div className="flex flex-wrap items-center gap-1.5">
                                    <button
                                      type="button"
                                      disabled={isUpdatingTicket}
                                      onClick={() => void handleAdminStatusUpdate('Đang xử lý')}
                                      className="inline-flex items-center gap-1 rounded-lg border border-amber-300 bg-amber-50 px-3 py-1.5 text-xs font-semibold text-amber-900 hover:bg-amber-100 disabled:opacity-50 whitespace-nowrap"
                                    >
                                      <Clock className="h-3.5 w-3.5" />
                                      <span>Đang xử lý</span>
                                    </button>
                                    <button
                                      type="button"
                                      disabled={isUpdatingTicket}
                                      onClick={() => void handleAdminStatusUpdate('Đã giải quyết')}
                                      className="inline-flex items-center gap-1 rounded-lg bg-emerald-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-emerald-800 disabled:opacity-50 whitespace-nowrap"
                                    >
                                      <CheckCircle2 className="h-3.5 w-3.5" />
                                      <span>Đã giải quyết &amp; Gửi phản hồi</span>
                                    </button>
                                  </div>
                                  {confirmDeleteId === selectedTicket.id ? (
                                    <div className="flex items-center gap-1.5 text-[11px]">
                                      <button
                                        type="button"
                                        disabled={isUpdatingTicket}
                                        onClick={() => void handleDelete(selectedTicket.id)}
                                        className="rounded bg-rose-600 px-2 py-1 font-semibold text-white hover:bg-rose-700"
                                      >
                                        Xóa
                                      </button>
                                      <button
                                        type="button"
                                        onClick={() => setConfirmDeleteId(null)}
                                        className="rounded border border-slate-200 bg-white px-2 py-1 text-slate-600"
                                      >
                                        Hủy
                                      </button>
                                    </div>
                                  ) : (
                                    <button
                                      type="button"
                                      onClick={() => setConfirmDeleteId(selectedTicket.id)}
                                      className="rounded p-1.5 text-slate-400 hover:bg-rose-50 hover:text-rose-700"
                                      title="Xóa phiếu này"
                                    >
                                      <Trash2 className="h-3.5 w-3.5" />
                                    </button>
                                  )}
                                </div>
                              </div>
                            ) : (
                              <div className="space-y-2 border-t border-slate-200 pt-3">
                                {selectedTicket.adminReply ? (
                                  <div className="rounded-lg border border-emerald-200 bg-emerald-50/70 p-3 space-y-1">
                                    <p className="text-[11px] font-bold text-emerald-900">
                                      Phản hồi từ quản trị viên ({selectedTicket.repliedByEmail || SUPPORT_EMAIL})
                                    </p>
                                    <p className="text-xs leading-relaxed text-emerald-950 whitespace-pre-wrap">
                                      {selectedTicket.adminReply}
                                    </p>
                                    {selectedTicket.repliedAt && (
                                      <p className="text-[10px] text-emerald-700 font-mono-num">
                                        {formatVietnameseDateTime(selectedTicket.repliedAt)}
                                      </p>
                                    )}
                                  </div>
                                ) : (
                                  <p className="text-[11px] text-slate-500">
                                    Yêu cầu đang chờ quản trị viên tiếp nhận và phản hồi.
                                  </p>
                                )}

                                {selectedTicket.status === 'Mới gửi' &&
                                  selectedTicket.createdByEmail.toLowerCase() ===
                                    (userEmail || '').toLowerCase() && (
                                    <div className="flex justify-end">
                                      {confirmDeleteId === selectedTicket.id ? (
                                        <div className="flex items-center gap-1.5 text-[11px]">
                                          <span className="text-rose-700">Rút lại phiếu này?</span>
                                          <button
                                            type="button"
                                            disabled={isUpdatingTicket}
                                            onClick={() => void handleDelete(selectedTicket.id)}
                                            className="rounded bg-rose-600 px-2 py-1 font-semibold text-white"
                                          >
                                            Xác nhận
                                          </button>
                                          <button
                                            type="button"
                                            onClick={() => setConfirmDeleteId(null)}
                                            className="rounded border border-slate-200 bg-white px-2 py-1 text-slate-600"
                                          >
                                            Hủy
                                          </button>
                                        </div>
                                      ) : (
                                        <button
                                          type="button"
                                          onClick={() => setConfirmDeleteId(selectedTicket.id)}
                                          className="inline-flex items-center gap-1 rounded border border-slate-200 bg-white px-2.5 py-1 text-[11px] text-slate-600 hover:border-rose-200 hover:bg-rose-50 hover:text-rose-700"
                                        >
                                          <Trash2 className="h-3 w-3" />
                                          <span>Rút lại yêu cầu</span>
                                        </button>
                                      )}
                                    </div>
                                  )}
                              </div>
                            )}
                          </>
                        ) : null}
                      </div>
                    </div>
                  )}
                </>
              )}
            </div>
          )}

          {activeTab === 'faq' && (
            <div className="space-y-2">
              {QUICK_FAQS.map((item, idx) => {
                const isOpenItem = openFaqIdx === idx;
                return (
                  <div
                    key={item.q}
                    className="overflow-hidden rounded-xl border border-slate-200 bg-white"
                  >
                    <button
                      type="button"
                      onClick={() => setOpenFaqIdx(isOpenItem ? null : idx)}
                      className="flex w-full items-center justify-between gap-3 px-4 py-3 text-left text-xs font-semibold text-slate-900 hover:bg-slate-50"
                    >
                      <span>{item.q}</span>
                      {isOpenItem ? (
                        <ChevronUp className="h-4 w-4 shrink-0 text-slate-500" />
                      ) : (
                        <ChevronDown className="h-4 w-4 shrink-0 text-slate-500" />
                      )}
                    </button>
                    {isOpenItem && (
                      <div className="border-t border-slate-100 bg-slate-50/60 px-4 py-3 text-xs leading-relaxed text-slate-700">
                        {item.a}
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
