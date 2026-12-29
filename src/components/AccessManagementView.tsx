import React, { useMemo, useState } from 'react';
import {
  Check,
  CheckCircle2,
  Clock,
  History,
  Lock,
  MailCheck,
  Pencil,
  RefreshCw,
  Search,
  ShieldCheck,
  Trash2,
  Unlock,
  UserPlus,
  Users,
  X,
} from 'lucide-react';
import type {
  AccessLogAction,
  AccessLogRecord,
  AccessUserRecord,
  AccessUserStatus,
  PreapprovedEmailRecord,
  PreapprovedEmailStatus,
} from '../types/report';
import type {
  BatchPreapproveItemInput,
  BatchPreapproveResult,
} from '../utils/accessControl';
import { formatVietnameseDateTime } from '../utils/storage';
import { HorizontalScrollFrame } from './HorizontalScrollFrame';

interface AccessManagementViewProps {
  currentAdminUid: string;
  users: AccessUserRecord[];
  logs: AccessLogRecord[];
  preapprovedEmails: PreapprovedEmailRecord[];
  isLoading: boolean;
  errorMessage?: string | null;
  hasMoreLogs?: boolean;
  isLoadingMoreLogs?: boolean;
  onLoadMoreLogs?: () => Promise<void>;
  onRefresh: () => Promise<void>;
  onApprove: (target: AccessUserRecord, unitName: string) => Promise<void>;
  onLock: (target: AccessUserRecord, reason: string) => Promise<void>;
  onUnlock: (target: AccessUserRecord) => Promise<void>;
  onUpdateUnit: (target: AccessUserRecord, unitName: string) => Promise<void>;
  onDelete: (target: AccessUserRecord) => Promise<void>;
  onAddPreapprovedEmails: (items: BatchPreapproveItemInput[]) => Promise<BatchPreapproveResult>;
  onDeletePreapprovedEmail: (record: PreapprovedEmailRecord) => Promise<void>;
}

const STATUS_FILTERS: Array<'Tất cả' | AccessUserStatus> = [
  'Tất cả',
  'Chờ duyệt',
  'Đang hoạt động',
  'Đã khóa',
];

const ACTION_COLOR: Record<AccessLogAction, string> = {
  'Đăng nhập': 'text-emerald-700',
  'Đăng xuất': 'text-slate-600',
  'Yêu cầu cấp quyền': 'text-amber-700',
  'Phê duyệt': 'text-[#1E3A8A]',
  'Khóa tài khoản': 'text-rose-700',
  'Mở khóa': 'text-teal-700',
  'Cập nhật đơn vị': 'text-indigo-700',
  'Duyệt sẵn email': 'text-[#1E3A8A]',
};

const EMAIL_LINE_REGEX = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

function parseBulkPreapproveLines(
  rawText: string,
  defaultUnitName: string
): { items: BatchPreapproveItemInput[]; warnings: string[] } {
  const lines = rawText
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean);

  const items: BatchPreapproveItemInput[] = [];
  const warnings: string[] = [];
  const seen = new Set<string>();
  const fallbackUnit = defaultUnitName.trim();

  lines.forEach((line, idx) => {
    const lineNo = idx + 1;
    // Support separators: tab, pipe |, semicolon ;, or comma ,
    const parts = line.split(/[\t|;,]+/).map((p) => p.trim()).filter(Boolean);
    const emailCandidate = (parts[0] || '').toLowerCase();
    if (!EMAIL_LINE_REGEX.test(emailCandidate)) {
      warnings.push(`Dòng ${lineNo}: "${line}" không đúng định dạng email.`);
      return;
    }
    if (seen.has(emailCandidate)) {
      return;
    }
    seen.add(emailCandidate);

    const unitCandidate = (parts.slice(1).join(' ') || fallbackUnit).trim();
    if (!unitCandidate) {
      warnings.push(
        `Dòng ${lineNo} (${emailCandidate}): thiếu tên đơn vị (nhập sau dấu phẩy hoặc điền Đơn vị mặc định).`
      );
      return;
    }

    items.push({
      email: emailCandidate,
      unitName: unitCandidate,
    });
  });

  return { items, warnings };
}

export const AccessManagementView: React.FC<AccessManagementViewProps> = ({
  currentAdminUid,
  users,
  logs,
  preapprovedEmails,
  isLoading,
  errorMessage,
  hasMoreLogs = false,
  isLoadingMoreLogs = false,
  onLoadMoreLogs,
  onRefresh,
  onApprove,
  onLock,
  onUnlock,
  onUpdateUnit,
  onDelete,
  onAddPreapprovedEmails,
  onDeletePreapprovedEmail,
}) => {
  const [activeTab, setActiveTab] = useState<'users' | 'preapproved' | 'logs'>('users');
  const [statusFilter, setStatusFilter] = useState<'Tất cả' | AccessUserStatus>('Tất cả');
  const [preapprovedFilter, setPreapprovedFilter] = useState<'Tất cả' | PreapprovedEmailStatus>('Tất cả');
  const [searchQuery, setSearchQuery] = useState('');
  const [logActionFilter, setLogActionFilter] = useState<'Tất cả' | AccessLogAction>('Tất cả');

  const [busyUid, setBusyUid] = useState<string | null>(null);
  const [feedback, setFeedback] = useState<string | null>(null);
  const [actionError, setActionError] = useState<string | null>(null);

  // Pre-approve modal state
  const [isPreapproveModalOpen, setIsPreapproveModalOpen] = useState(false);
  const [preapproveMode, setPreapproveMode] = useState<'single' | 'bulk'>('single');
  const [singleEmail, setSingleEmail] = useState('');
  const [singleUnit, setSingleUnit] = useState('');
  const [singleNote, setSingleNote] = useState('');
  const [bulkDefaultUnit, setBulkDefaultUnit] = useState('');
  const [bulkRawText, setBulkRawText] = useState('');
  const [isSavingPreapprove, setIsSavingPreapprove] = useState(false);
  const [preapproveModalError, setPreapproveModalError] = useState<string | null>(null);
  const [confirmDeletePreId, setConfirmDeletePreId] = useState<string | null>(null);

  // Inline unit editor for pending approval or active unit edit
  const [editingUnitUid, setEditingUnitUid] = useState<string | null>(null);
  const [unitDraft, setUnitDraft] = useState('');

  // Inline lock reason prompt
  const [lockingUid, setLockingUid] = useState<string | null>(null);
  const [lockReasonDraft, setLockReasonDraft] = useState('');

  // Inline delete confirm
  const [confirmDeleteUid, setConfirmDeleteUid] = useState<string | null>(null);

  const counts = useMemo(() => {
    let pending = 0;
    let active = 0;
    let locked = 0;
    for (const u of users) {
      if (u.status === 'Chờ duyệt') pending++;
      else if (u.status === 'Đang hoạt động') active++;
      else if (u.status === 'Đã khóa') locked++;
    }
    const waitingPreapproved = preapprovedEmails.filter((p) => p.status === 'Duyệt sẵn').length;
    return { total: users.length, pending, active, locked, waitingPreapproved };
  }, [users, preapprovedEmails]);

  const parsedBulkPreview = useMemo(
    () => parseBulkPreapproveLines(bulkRawText, bulkDefaultUnit),
    [bulkRawText, bulkDefaultUnit]
  );

  const filteredPreapproved = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return preapprovedEmails.filter((item) => {
      if (preapprovedFilter !== 'Tất cả' && item.status !== preapprovedFilter) return false;
      if (!q) return true;
      return (
        item.email.toLowerCase().includes(q) ||
        item.unitName.toLowerCase().includes(q) ||
        (item.note || '').toLowerCase().includes(q)
      );
    });
  }, [preapprovedEmails, preapprovedFilter, searchQuery]);

  const filteredUsers = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return users.filter((u) => {
      if (statusFilter !== 'Tất cả' && u.status !== statusFilter) return false;
      if (!q) return true;
      return (
        u.email.toLowerCase().includes(q) ||
        u.displayName.toLowerCase().includes(q) ||
        u.unitName.toLowerCase().includes(q)
      );
    });
  }, [users, statusFilter, searchQuery]);

  const filteredLogs = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return logs.filter((l) => {
      if (logActionFilter !== 'Tất cả' && l.action !== logActionFilter) return false;
      if (!q) return true;
      return (
        l.userEmail.toLowerCase().includes(q) ||
        l.userName.toLowerCase().includes(q) ||
        l.unitName.toLowerCase().includes(q) ||
        (l.note || '').toLowerCase().includes(q)
      );
    });
  }, [logs, logActionFilter, searchQuery]);

  const runAction = async (uid: string, okMsg: string, fn: () => Promise<void>) => {
    setBusyUid(uid);
    setActionError(null);
    setFeedback(null);
    try {
      await fn();
      setFeedback(okMsg);
    } catch (err) {
      setActionError(err instanceof Error ? err.message : 'Thao tác chưa hoàn tất, vui lòng thử lại.');
    } finally {
      setBusyUid(null);
    }
  };

  const openPreapproveModal = () => {
    setPreapproveModalError(null);
    setSingleEmail('');
    setSingleUnit('');
    setSingleNote('');
    setBulkDefaultUnit('');
    setBulkRawText('');
    setIsPreapproveModalOpen(true);
  };

  const handleSubmitPreapprove = async (e: React.FormEvent) => {
    e.preventDefault();
    setPreapproveModalError(null);

    let itemsToSubmit: BatchPreapproveItemInput[] = [];
    if (preapproveMode === 'single') {
      const emailClean = singleEmail.trim().toLowerCase();
      const unitClean = singleUnit.trim();
      if (!EMAIL_LINE_REGEX.test(emailClean)) {
        setPreapproveModalError('Vui lòng nhập đúng định dạng email Google (ví dụ: khoatoan@hcmue.edu.vn).');
        return;
      }
      if (!unitClean) {
        setPreapproveModalError('Vui lòng nhập tên Khoa / Phòng / Ban cố định cho email này.');
        return;
      }
      itemsToSubmit = [
        {
          email: emailClean,
          unitName: unitClean,
          note: singleNote.trim() || undefined,
        },
      ];
    } else {
      if (parsedBulkPreview.warnings.length > 0 && parsedBulkPreview.items.length === 0) {
        setPreapproveModalError(parsedBulkPreview.warnings[0]);
        return;
      }
      if (parsedBulkPreview.items.length === 0) {
        setPreapproveModalError('Vui lòng dán ít nhất 1 dòng email hợp lệ.');
        return;
      }
      itemsToSubmit = parsedBulkPreview.items;
    }

    setIsSavingPreapprove(true);
    setActionError(null);
    setFeedback(null);
    try {
      const res = await onAddPreapprovedEmails(itemsToSubmit);
      const summaryParts: string[] = [];
      if (res.addedPreapproved.length > 0) {
        summaryParts.push(`Đã duyệt sẵn ${res.addedPreapproved.length} email (đăng nhập là vào thẳng)`);
      }
      if (res.activatedUsers.length > 0) {
        summaryParts.push(`Đã duyệt/cập nhật ngay ${res.activatedUsers.length} tài khoản đã có`);
      }

      if (summaryParts.length === 0 && res.skippedMessages.length > 0) {
        setPreapproveModalError(res.skippedMessages.join(' • '));
        return;
      }

      const fullFeedback = [
        summaryParts.join('; '),
        res.skippedMessages.length > 0 ? `Bỏ qua: ${res.skippedMessages.join(' • ')}` : '',
      ]
        .filter(Boolean)
        .join('. ');

      setFeedback(fullFeedback || 'Đã cập nhật danh sách duyệt sẵn.');
      setIsPreapproveModalOpen(false);
      if (res.addedPreapproved.length > 0) {
        setActiveTab('preapproved');
      }
    } catch (err) {
      setPreapproveModalError(
        err instanceof Error ? err.message : 'Không thể lưu danh sách duyệt sẵn.'
      );
    } finally {
      setIsSavingPreapprove(false);
    }
  };

  return (
    <div className="w-full space-y-6">
      {/* Header */}
      <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between border-b border-slate-200 pb-4">
        <div>
          <h1 className="flex items-center gap-2.5 font-display text-xl font-bold text-slate-900">
            <ShieldCheck className="h-6 w-6 text-[#1E3A8A] shrink-0" />
            <span>Quản lý Tài khoản &amp; Nhật ký vào/ra</span>
          </h1>
          <p className="mt-1 text-sm text-slate-500">
            Chế độ kiểm soát chặt: chỉ email đã được Thầy duyệt hoặc nằm trong danh sách Duyệt sẵn mới vào được hệ thống.
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={openPreapproveModal}
            className="flex items-center justify-center gap-1.5 rounded-lg bg-[#1E3A8A] px-3.5 py-2 text-xs font-semibold text-white hover:bg-[#172E6E] whitespace-nowrap shrink-0"
          >
            <UserPlus className="h-3.5 w-3.5 shrink-0" />
            <span>Duyệt sẵn email</span>
          </button>
          <button
            type="button"
            disabled={isLoading}
            onClick={() => {
              setFeedback(null);
              setActionError(null);
              void onRefresh();
            }}
            className="flex items-center justify-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50 disabled:opacity-60 whitespace-nowrap shrink-0"
          >
            <RefreshCw className={`h-3.5 w-3.5 shrink-0 ${isLoading ? 'animate-spin' : ''}`} />
            <span>Làm mới danh sách</span>
          </button>
        </div>
      </div>

      {/* KPI Strip */}
      <div className="grid grid-cols-2 gap-3 sm:grid-cols-3 lg:grid-cols-5">
        <div className="rounded-lg border border-slate-200 bg-white px-4 py-3">
          <p className="text-xs font-medium text-slate-500">Tổng tài khoản</p>
          <p className="mt-1 font-mono-num text-2xl font-bold text-slate-900">{counts.total}</p>
        </div>
        <div className="rounded-lg border border-amber-200 bg-amber-50/70 px-4 py-3">
          <p className="text-xs font-medium text-amber-800">Chờ duyệt</p>
          <p className="mt-1 font-mono-num text-2xl font-bold text-amber-900">{counts.pending}</p>
        </div>
        <div className="rounded-lg border border-indigo-200 bg-indigo-50/60 px-4 py-3">
          <p className="text-xs font-medium text-[#1E3A8A]">Duyệt sẵn (chờ vào)</p>
          <p className="mt-1 font-mono-num text-2xl font-bold text-[#1E3A8A]">{counts.waitingPreapproved}</p>
        </div>
        <div className="rounded-lg border border-emerald-200 bg-emerald-50/70 px-4 py-3">
          <p className="text-xs font-medium text-emerald-800">Đang hoạt động</p>
          <p className="mt-1 font-mono-num text-2xl font-bold text-emerald-900">{counts.active}</p>
        </div>
        <div className="rounded-lg border border-rose-200 bg-rose-50/70 px-4 py-3">
          <p className="text-xs font-medium text-rose-800">Đã khóa</p>
          <p className="mt-1 font-mono-num text-2xl font-bold text-rose-900">{counts.locked}</p>
        </div>
      </div>

      {/* Tabs & Search Toolbar */}
      <div className="flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between">
        <div className="flex flex-wrap items-center gap-1 rounded-lg border border-slate-200 bg-slate-100 p-1 w-fit">
          <button
            type="button"
            onClick={() => setActiveTab('users')}
            className={`flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
              activeTab === 'users'
                ? 'bg-white text-slate-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <Users className="h-3.5 w-3.5 shrink-0" />
            <span>Danh sách Tài khoản ({counts.total})</span>
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('preapproved')}
            className={`flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
              activeTab === 'preapproved'
                ? 'bg-white text-slate-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <MailCheck className="h-3.5 w-3.5 shrink-0" />
            <span>Duyệt sẵn ({preapprovedEmails.length})</span>
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('logs')}
            className={`flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
              activeTab === 'logs'
                ? 'bg-white text-slate-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <History className="h-3.5 w-3.5 shrink-0" />
            <span>Nhật ký vào / ra ({logs.length})</span>
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="relative">
            <Search className="pointer-events-none absolute left-2.5 top-2 h-3.5 w-3.5 text-slate-400" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Tìm email, họ tên, đơn vị..."
              className="w-56 rounded-lg border border-slate-200 bg-white py-1.5 pl-8 pr-3 text-xs text-slate-800 placeholder:text-slate-400 focus:border-[#1E3A8A] focus:outline-none"
            />
          </div>
          {activeTab === 'users' ? (
            <select
              value={statusFilter}
              onChange={(e) => setStatusFilter(e.target.value as 'Tất cả' | AccessUserStatus)}
              aria-label="Lọc trạng thái tài khoản"
              className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 focus:border-[#1E3A8A] focus:outline-none"
            >
              {STATUS_FILTERS.map((st) => (
                <option key={st} value={st}>
                  {st === 'Tất cả' ? 'Mọi trạng thái' : st}
                </option>
              ))}
            </select>
          ) : activeTab === 'preapproved' ? (
            <select
              value={preapprovedFilter}
              onChange={(e) => setPreapprovedFilter(e.target.value as 'Tất cả' | PreapprovedEmailStatus)}
              aria-label="Lọc trạng thái duyệt sẵn"
              className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 focus:border-[#1E3A8A] focus:outline-none"
            >
              <option value="Tất cả">Mọi trạng thái</option>
              <option value="Duyệt sẵn">Chờ đăng nhập lần đầu</option>
              <option value="Đã kích hoạt">Đã kích hoạt</option>
            </select>
          ) : (
            <select
              value={logActionFilter}
              onChange={(e) => setLogActionFilter(e.target.value as 'Tất cả' | AccessLogAction)}
              aria-label="Lọc loại nhật ký"
              className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 focus:border-[#1E3A8A] focus:outline-none"
            >
              <option value="Tất cả">Mọi hoạt động</option>
              <option value="Đăng nhập">Đăng nhập</option>
              <option value="Đăng xuất">Đăng xuất</option>
              <option value="Yêu cầu cấp quyền">Yêu cầu cấp quyền</option>
              <option value="Phê duyệt">Phê duyệt</option>
              <option value="Duyệt sẵn email">Duyệt sẵn email</option>
              <option value="Khóa tài khoản">Khóa tài khoản</option>
              <option value="Mở khóa">Mở khóa</option>
              <option value="Cập nhật đơn vị">Cập nhật đơn vị</option>
            </select>
          )}
        </div>
      </div>

      {/* Inline feedback / error banners */}
      {(errorMessage || actionError) && (
        <div className="rounded-lg border border-red-200 bg-red-50 px-4 py-2.5 text-xs text-red-700">
          {actionError || errorMessage}
        </div>
      )}
      {feedback && (
        <div className="flex items-center gap-2 rounded-lg border border-emerald-200 bg-emerald-50 px-4 py-2.5 text-xs font-medium text-emerald-800">
          <CheckCircle2 className="h-4 w-4 shrink-0" />
          <span>{feedback}</span>
        </div>
      )}

      {/* Accounts Table */}
      {activeTab === 'users' && (
        <HorizontalScrollFrame className="overflow-hidden rounded-xl border border-slate-200 bg-white">
          <table className="w-full min-w-[820px] border-collapse text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                <th className="px-4 py-3">Tài khoản Google</th>
                <th className="px-4 py-3">Đơn vị cố định</th>
                <th className="px-4 py-3">Trạng thái</th>
                <th className="px-4 py-3">Giờ vào / Giờ ra gần nhất</th>
                <th className="px-4 py-3 text-right">Thao tác</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {filteredUsers.length === 0 ? (
                <tr>
                  <td colSpan={5} className="px-4 py-10 text-center text-sm text-slate-500">
                    Chưa có tài khoản nào phù hợp bộ lọc.
                  </td>
                </tr>
              ) : (
                filteredUsers.map((u) => {
                  const isSelf = u.uid === currentAdminUid || u.role === 'admin';
                  const isBusy = busyUid === u.uid;
                  const isEditingUnit = editingUnitUid === u.uid;
                  const isLocking = lockingUid === u.uid;
                  const isConfirmDelete = confirmDeleteUid === u.uid;

                  return (
                    <tr key={u.uid} className="align-top hover:bg-slate-50/70">
                      <td className="px-4 py-3.5">
                        <p className="font-semibold text-slate-900">
                          {u.displayName || u.email.split('@')[0]}
                          {isSelf && (
                            <span className="ml-2 text-[10px] font-semibold text-[#1E3A8A]">
                              · Quản trị viên
                            </span>
                          )}
                        </p>
                        <p className="mt-0.5 text-slate-500">{u.email}</p>
                        {u.requestNote && (
                          <p className="mt-1 text-[11px] italic text-amber-800">
                            Ghi chú: “{u.requestNote}”
                          </p>
                        )}
                        {u.status === 'Đã khóa' && u.lockReason && (
                          <p className="mt-1 text-[11px] text-rose-700">
                            Lý do khóa: {u.lockReason}
                          </p>
                        )}
                      </td>

                      <td className="px-4 py-3.5">
                        {isEditingUnit ? (
                          <div className="flex items-center gap-1.5">
                            <input
                              type="text"
                              value={unitDraft}
                              onChange={(e) => setUnitDraft(e.target.value)}
                              placeholder="Nhập tên Khoa/Phòng/Ban"
                              autoFocus
                              className="w-44 rounded border border-[#1E3A8A] bg-white px-2 py-1 text-xs text-slate-900 focus:outline-none"
                            />
                            <button
                              type="button"
                              disabled={isBusy}
                              onClick={() => {
                                const trimmed = unitDraft.trim();
                                if (!trimmed) return;
                                setEditingUnitUid(null);
                                if (u.status === 'Chờ duyệt') {
                                  void runAction(
                                    u.uid,
                                    `Đã duyệt tài khoản ${u.email} (${trimmed}).`,
                                    () => onApprove(u, trimmed)
                                  );
                                } else {
                                  void runAction(
                                    u.uid,
                                    `Đã cập nhật đơn vị cho ${u.email}.`,
                                    () => onUpdateUnit(u, trimmed)
                                  );
                                }
                              }}
                              className="rounded bg-[#1E3A8A] p-1 text-white hover:bg-[#172E6E]"
                              title="Lưu"
                            >
                              <Check className="h-3.5 w-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() => setEditingUnitUid(null)}
                              className="rounded p-1 text-slate-500 hover:bg-slate-200"
                              title="Hủy"
                            >
                              <X className="h-3.5 w-3.5" />
                            </button>
                          </div>
                        ) : (
                          <div className="flex items-center gap-1.5">
                            <span className="font-medium text-slate-800">
                              {u.unitName || 'Chưa khai báo'}
                            </span>
                            <button
                              type="button"
                              onClick={() => {
                                setEditingUnitUid(u.uid);
                                setUnitDraft(u.unitName || '');
                                setLockingUid(null);
                                setConfirmDeleteUid(null);
                              }}
                              className="rounded p-1 text-slate-400 hover:bg-slate-200/70 hover:text-slate-700"
                              title="Sửa tên đơn vị"
                            >
                              <Pencil className="h-3 w-3" />
                            </button>
                          </div>
                        )}
                      </td>

                      <td className="px-4 py-3.5 whitespace-nowrap">
                        <span
                          className={`inline-flex items-center gap-1 font-semibold ${
                            u.status === 'Đang hoạt động'
                              ? 'text-emerald-700'
                              : u.status === 'Chờ duyệt'
                                ? 'text-amber-700'
                                : 'text-rose-700'
                          }`}
                        >
                          {u.status === 'Đang hoạt động' && <CheckCircle2 className="h-3.5 w-3.5" />}
                          {u.status === 'Chờ duyệt' && <Clock className="h-3.5 w-3.5" />}
                          {u.status === 'Đã khóa' && <Lock className="h-3.5 w-3.5" />}
                          <span>{u.status}</span>
                        </span>
                        {u.approvedByEmail && u.status === 'Đang hoạt động' && (
                          <p className="mt-0.5 text-[10px] text-slate-400">
                            Duyệt: {u.approvedByEmail}
                          </p>
                        )}
                      </td>

                      <td className="px-4 py-3.5 font-mono-num text-[11px] text-slate-600 space-y-0.5 whitespace-nowrap">
                        <p>
                          <span className="text-slate-400">Vào:</span>{' '}
                          {formatVietnameseDateTime(u.lastLoginAt)}
                        </p>
                        <p>
                          <span className="text-slate-400">Ra:</span>{' '}
                          {u.lastLogoutAt ? formatVietnameseDateTime(u.lastLogoutAt) : 'Chưa ghi nhận'}
                        </p>
                        <p className="text-[10px] text-slate-400">
                          {u.loginCount} lượt · {u.lastDevice || 'Trình duyệt web'}
                        </p>
                      </td>

                      <td className="px-4 py-3.5 text-right">
                        {isSelf ? (
                          <span className="text-[11px] text-slate-400">Không khóa chính mình</span>
                        ) : isLocking ? (
                          <div className="flex flex-col items-end gap-1.5">
                            <input
                              type="text"
                              value={lockReasonDraft}
                              onChange={(e) => setLockReasonDraft(e.target.value)}
                              placeholder="Lý do tạm khóa (tùy chọn)..."
                              autoFocus
                              className="w-52 rounded border border-rose-300 bg-white px-2 py-1 text-xs text-slate-900 focus:outline-none"
                            />
                            <div className="flex items-center gap-1.5">
                              <button
                                type="button"
                                disabled={isBusy}
                                onClick={() => {
                                  const reason = lockReasonDraft.trim();
                                  setLockingUid(null);
                                  void runAction(
                                    u.uid,
                                    `Đã khóa tài khoản ${u.email}.`,
                                    () => onLock(u, reason)
                                  );
                                }}
                                className="rounded bg-rose-700 px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-rose-800 whitespace-nowrap"
                              >
                                Xác nhận khóa
                              </button>
                              <button
                                type="button"
                                onClick={() => setLockingUid(null)}
                                className="rounded px-2 py-1 text-[11px] text-slate-600 hover:bg-slate-200 whitespace-nowrap"
                              >
                                Hủy
                              </button>
                            </div>
                          </div>
                        ) : isConfirmDelete ? (
                          <div className="inline-flex items-center gap-1.5">
                            <span className="text-[11px] font-medium text-rose-700">Xóa khỏi DS?</span>
                            <button
                              type="button"
                              disabled={isBusy}
                              onClick={() => {
                                setConfirmDeleteUid(null);
                                void runAction(
                                  u.uid,
                                  `Đã xóa tài khoản ${u.email} khỏi danh sách.`,
                                  () => onDelete(u)
                                );
                              }}
                              className="rounded bg-rose-700 px-2 py-1 text-[11px] font-semibold text-white hover:bg-rose-800"
                            >
                              Xóa
                            </button>
                            <button
                              type="button"
                              onClick={() => setConfirmDeleteUid(null)}
                              className="rounded px-2 py-1 text-[11px] text-slate-600 hover:bg-slate-200"
                            >
                              Hủy
                            </button>
                          </div>
                        ) : (
                          <div className="inline-flex flex-wrap items-center justify-end gap-1.5">
                            {u.status === 'Chờ duyệt' && (
                              <button
                                type="button"
                                disabled={isBusy}
                                onClick={() => {
                                  if (!u.unitName.trim()) {
                                    setEditingUnitUid(u.uid);
                                    setUnitDraft('');
                                    return;
                                  }
                                  void runAction(
                                    u.uid,
                                    `Đã duyệt tài khoản ${u.email}.`,
                                    () => onApprove(u, u.unitName)
                                  );
                                }}
                                className="flex items-center gap-1 rounded-md bg-emerald-700 px-2.5 py-1.5 text-[11px] font-semibold text-white hover:bg-emerald-800 disabled:opacity-50 whitespace-nowrap"
                              >
                                <Check className="h-3.5 w-3.5 shrink-0" />
                                <span>Duyệt</span>
                              </button>
                            )}

                            {u.status === 'Đã khóa' ? (
                              <button
                                type="button"
                                disabled={isBusy}
                                onClick={() =>
                                  void runAction(
                                    u.uid,
                                    `Đã mở khóa tài khoản ${u.email}.`,
                                    () => onUnlock(u)
                                  )
                                }
                                className="flex items-center gap-1 rounded-md border border-teal-200 bg-teal-50 px-2.5 py-1.5 text-[11px] font-semibold text-teal-800 hover:bg-teal-100 disabled:opacity-50 whitespace-nowrap"
                              >
                                <Unlock className="h-3.5 w-3.5 shrink-0" />
                                <span>Mở khóa</span>
                              </button>
                            ) : (
                              <button
                                type="button"
                                disabled={isBusy}
                                onClick={() => {
                                  setLockingUid(u.uid);
                                  setLockReasonDraft('');
                                  setEditingUnitUid(null);
                                  setConfirmDeleteUid(null);
                                }}
                                className="flex items-center gap-1 rounded-md border border-rose-200 bg-rose-50 px-2.5 py-1.5 text-[11px] font-semibold text-rose-800 hover:bg-rose-100 disabled:opacity-50 whitespace-nowrap"
                              >
                                <Lock className="h-3.5 w-3.5 shrink-0" />
                                <span>Khóa</span>
                              </button>
                            )}

                            <button
                              type="button"
                              disabled={isBusy}
                              onClick={() => {
                                setConfirmDeleteUid(u.uid);
                                setLockingUid(null);
                                setEditingUnitUid(null);
                              }}
                              className="rounded-md p-1.5 text-slate-400 hover:bg-rose-50 hover:text-rose-700"
                              title="Xóa khỏi danh sách (nếu đăng nhập lại sẽ về Chờ duyệt)"
                            >
                              <Trash2 className="h-3.5 w-3.5" />
                            </button>
                          </div>
                        )}
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </HorizontalScrollFrame>
      )}

      {/* Pre-approved Emails Table */}
      {activeTab === 'preapproved' && (
        <HorizontalScrollFrame className="overflow-hidden rounded-xl border border-slate-200 bg-white">
          <table className="w-full min-w-[760px] border-collapse text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                <th className="px-4 py-3">Email được duyệt sẵn</th>
                <th className="px-4 py-3">Đơn vị cố định</th>
                <th className="px-4 py-3">Trạng thái</th>
                <th className="px-4 py-3">Người thêm &amp; Thời gian</th>
                <th className="px-4 py-3 text-right">Thao tác</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {filteredPreapproved.length === 0 ? (
                <tr>
                  <td colSpan={5} className="px-4 py-10 text-center text-sm text-slate-500">
                    Chưa có email nào trong danh sách duyệt sẵn. Bấm{' '}
                    <button
                      type="button"
                      onClick={openPreapproveModal}
                      className="font-semibold text-[#1E3A8A] underline hover:text-[#172E6E]"
                    >
                      Duyệt sẵn email
                    </button>{' '}
                    để thêm danh sách Khoa / Phòng / Ban trước khi gửi link.
                  </td>
                </tr>
              ) : (
                filteredPreapproved.map((item) => {
                  const isBusy = busyUid === item.id;
                  const isConfirmDelete = confirmDeletePreId === item.id;
                  return (
                    <tr key={item.id} className="align-top hover:bg-slate-50/70">
                      <td className="px-4 py-3.5">
                        <p className="font-semibold text-slate-900">{item.email}</p>
                        {item.note && (
                          <p className="mt-0.5 text-[11px] text-slate-500">Ghi chú: {item.note}</p>
                        )}
                      </td>
                      <td className="px-4 py-3.5 font-medium text-slate-800">{item.unitName}</td>
                      <td className="px-4 py-3.5 whitespace-nowrap">
                        {item.status === 'Đã kích hoạt' ? (
                          <span className="inline-flex items-center gap-1 font-semibold text-emerald-700">
                            <CheckCircle2 className="h-3.5 w-3.5" />
                            <span>Đã kích hoạt</span>
                          </span>
                        ) : (
                          <span className="inline-flex items-center gap-1 font-semibold text-[#1E3A8A]">
                            <MailCheck className="h-3.5 w-3.5" />
                            <span>Chờ đăng nhập lần đầu</span>
                          </span>
                        )}
                      </td>
                      <td className="px-4 py-3.5 text-[11px] text-slate-600 whitespace-nowrap">
                        <p>{item.addedByEmail}</p>
                        <p className="font-mono-num text-[10px] text-slate-400">
                          {formatVietnameseDateTime(item.clientCreatedAt)}
                        </p>
                      </td>
                      <td className="px-4 py-3.5 text-right whitespace-nowrap">
                        {isConfirmDelete ? (
                          <div className="inline-flex items-center gap-1.5">
                            <span className="text-[11px] font-medium text-rose-700">Thu hồi?</span>
                            <button
                              type="button"
                              disabled={isBusy}
                              onClick={() => {
                                setConfirmDeletePreId(null);
                                void runAction(
                                  item.id,
                                  `Đã xóa ${item.email} khỏi danh sách duyệt sẵn.`,
                                  () => onDeletePreapprovedEmail(item)
                                );
                              }}
                              className="rounded bg-rose-700 px-2 py-1 text-[11px] font-semibold text-white hover:bg-rose-800"
                            >
                              Xóa
                            </button>
                            <button
                              type="button"
                              onClick={() => setConfirmDeletePreId(null)}
                              className="rounded px-2 py-1 text-[11px] text-slate-600 hover:bg-slate-200"
                            >
                              Hủy
                            </button>
                          </div>
                        ) : (
                          <button
                            type="button"
                            disabled={isBusy}
                            onClick={() => setConfirmDeletePreId(item.id)}
                            className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-600 hover:border-rose-200 hover:bg-rose-50 hover:text-rose-700"
                            title="Xóa khỏi danh sách duyệt sẵn"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                            <span>Xóa</span>
                          </button>
                        )}
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </HorizontalScrollFrame>
      )}

      {/* Audit Log Table */}
      {activeTab === 'logs' && (
        <div className="space-y-3">
          <HorizontalScrollFrame className="overflow-hidden rounded-xl border border-slate-200 bg-white">
            <table className="w-full min-w-[760px] border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                  <th className="px-4 py-3">Thời gian</th>
                  <th className="px-4 py-3">Người dùng</th>
                  <th className="px-4 py-3">Đơn vị</th>
                  <th className="px-4 py-3">Hoạt động</th>
                  <th className="px-4 py-3">Thiết bị &amp; Ghi chú</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filteredLogs.length === 0 ? (
                  <tr>
                    <td colSpan={5} className="px-4 py-10 text-center text-sm text-slate-500">
                      Chưa có nhật ký truy cập nào phù hợp bộ lọc.
                    </td>
                  </tr>
                ) : (
                  filteredLogs.map((log) => (
                    <tr key={log.id} className="hover:bg-slate-50/70">
                      <td className="px-4 py-3 font-mono-num text-[11px] text-slate-600 whitespace-nowrap">
                        {formatVietnameseDateTime(log.clientTimestamp)}
                      </td>
                      <td className="px-4 py-3">
                        <p className="font-semibold text-slate-800">{log.userName || log.userEmail}</p>
                        <p className="text-[11px] text-slate-500">{log.userEmail}</p>
                      </td>
                      <td className="px-4 py-3 text-slate-700">
                        {log.unitName || 'Chưa phân đơn vị'}
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap">
                        <span className={`font-semibold ${ACTION_COLOR[log.action] || 'text-slate-700'}`}>
                          {log.action}
                        </span>
                      </td>
                      <td className="px-4 py-3 text-[11px] text-slate-600">
                        <p className="text-slate-500">{log.deviceInfo}</p>
                        {log.note && <p className="mt-0.5 text-slate-700">{log.note}</p>}
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </HorizontalScrollFrame>
          {hasMoreLogs && onLoadMoreLogs && (
            <div className="flex justify-center">
              <button
                type="button"
                disabled={isLoadingMoreLogs}
                onClick={() => void onLoadMoreLogs()}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50 disabled:opacity-60"
              >
                <RefreshCw className={`h-3.5 w-3.5 ${isLoadingMoreLogs ? 'animate-spin' : ''}`} />
                <span>{isLoadingMoreLogs ? 'Đang tải thêm...' : 'Tải thêm 50 dòng nhật ký cũ hơn'}</span>
              </button>
            </div>
          )}
        </div>
      )}

      {/* Pre-approve Email Modal */}
      {isPreapproveModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4 backdrop-blur-[1px]">
          <div className="w-full max-w-xl rounded-2xl border border-slate-200 bg-white shadow-xl">
            <div className="flex items-start justify-between gap-3 border-b border-slate-200 px-5 py-4">
              <div>
                <h2 className="flex items-center gap-2 font-display text-base font-bold text-slate-900">
                  <UserPlus className="h-5 w-5 text-[#1E3A8A]" />
                  <span>Duyệt sẵn email Google (vào thẳng hệ thống)</span>
                </h2>
                <p className="mt-1 text-xs text-slate-500">
                  Thầy chỉ cần thêm email và tên đơn vị cố định. Khi Khoa/Phòng/Ban bấm đăng nhập Google bằng đúng email này, hệ thống mở thẳng mà không cần chờ duyệt hay tạo mật khẩu riêng.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setIsPreapproveModalOpen(false)}
                className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
                aria-label="Đóng"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <form onSubmit={handleSubmitPreapprove} className="space-y-4 px-5 py-4">
              <div className="flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-100 p-1 w-fit">
                <button
                  type="button"
                  onClick={() => {
                    setPreapproveMode('single');
                    setPreapproveModalError(null);
                  }}
                  className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                    preapproveMode === 'single'
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Thêm 1 email
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setPreapproveMode('bulk');
                    setPreapproveModalError(null);
                  }}
                  className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                    preapproveMode === 'bulk'
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Dán danh sách nhiều email
                </button>
              </div>

              {preapproveMode === 'single' ? (
                <div className="space-y-3">
                  <div>
                    <label className="mb-1 block text-xs font-semibold text-slate-700">
                      Email Google cần duyệt sẵn <span className="text-rose-600">*</span>
                    </label>
                    <input
                      type="email"
                      value={singleEmail}
                      onChange={(e) => setSingleEmail(e.target.value)}
                      placeholder="Ví dụ: khoatoan@hcmue.edu.vn"
                      autoFocus
                      className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A8A] focus:outline-none"
                    />
                  </div>
                  <div>
                    <label className="mb-1 block text-xs font-semibold text-slate-700">
                      Tên Khoa / Phòng / Ban cố định <span className="text-rose-600">*</span>
                    </label>
                    <input
                      type="text"
                      value={singleUnit}
                      onChange={(e) => setSingleUnit(e.target.value)}
                      placeholder="Ví dụ: Khoa Toán - Tin học"
                      className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A8A] focus:outline-none"
                    />
                  </div>
                  <div>
                    <label className="mb-1 block text-xs font-semibold text-slate-700">
                      Ghi chú quản trị (tùy chọn)
                    </label>
                    <input
                      type="text"
                      value={singleNote}
                      onChange={(e) => setSingleNote(e.target.value)}
                      placeholder="Ví dụ: Thư ký phụ trách số liệu SĐH"
                      className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A8A] focus:outline-none"
                    />
                  </div>
                </div>
              ) : (
                <div className="space-y-3">
                  <div>
                    <label className="mb-1 block text-xs font-semibold text-slate-700">
                      Đơn vị mặc định (nếu dòng chỉ ghi email)
                    </label>
                    <input
                      type="text"
                      value={bulkDefaultUnit}
                      onChange={(e) => setBulkDefaultUnit(e.target.value)}
                      placeholder="Ví dụ: Phòng Đào tạo (bỏ trống nếu mỗi dòng đều ghi kèm tên đơn vị)"
                      className="w-full rounded-lg border border-slate-300 px-3 py-2 text-xs text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A8A] focus:outline-none"
                    />
                  </div>
                  <div>
                    <label className="mb-1 block text-xs font-semibold text-slate-700">
                      Danh sách email (mỗi dòng 1 email, cách tên đơn vị bằng dấu phẩy hoặc dấu |)
                    </label>
                    <textarea
                      rows={5}
                      value={bulkRawText}
                      onChange={(e) => setBulkRawText(e.target.value)}
                      placeholder={
                        'khoatoan@hcmue.edu.vn, Khoa Toán - Tin học\nkhoavan@hcmue.edu.vn, Khoa Ngữ văn\nphongktdbcl@hcmue.edu.vn | Phòng KT&ĐBCL'
                      }
                      className="w-full rounded-lg border border-slate-300 px-3 py-2 font-mono-num text-xs text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A8A] focus:outline-none"
                    />
                    <div className="mt-1.5 flex flex-wrap items-center justify-between gap-2 text-[11px]">
                      <span className="font-medium text-emerald-700">
                        Hợp lệ sẵn sàng thêm: {parsedBulkPreview.items.length} email
                      </span>
                      {parsedBulkPreview.warnings.length > 0 && (
                        <span className="text-amber-700">
                          {parsedBulkPreview.warnings[0]}
                          {parsedBulkPreview.warnings.length > 1
                            ? ` (+${parsedBulkPreview.warnings.length - 1} dòng khác)`
                            : ''}
                        </span>
                      )}
                    </div>
                  </div>
                </div>
              )}

              {preapproveModalError && (
                <div className="rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
                  {preapproveModalError}
                </div>
              )}

              <div className="flex items-center justify-end gap-2 border-t border-slate-100 pt-3">
                <button
                  type="button"
                  onClick={() => setIsPreapproveModalOpen(false)}
                  disabled={isSavingPreapprove}
                  className="rounded-lg border border-slate-200 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
                >
                  Hủy
                </button>
                <button
                  type="submit"
                  disabled={isSavingPreapprove}
                  className="flex items-center gap-1.5 rounded-lg bg-[#1E3A8A] px-4 py-2 text-xs font-semibold text-white hover:bg-[#172E6E] disabled:opacity-60"
                >
                  <UserPlus className="h-3.5 w-3.5 shrink-0" />
                  <span>
                    {isSavingPreapprove
                      ? 'Đang lưu...'
                      : preapproveMode === 'single'
                        ? 'Lưu duyệt sẵn email'
                        : `Duyệt sẵn (${parsedBulkPreview.items.length}) email`}
                  </span>
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
