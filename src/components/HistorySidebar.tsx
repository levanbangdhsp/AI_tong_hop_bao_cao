import React, { useMemo, useRef, useState } from 'react';
import {
  BarChart3,
  Building2,
  Check,
  ClipboardList,
  Cloud,
  CloudOff,
  Copy,
  Database,
  Download,
  FilePlus2,
  FolderOpen,
  Home,
  Loader2,
  LogIn,
  LogOut,
  Pencil,
  Plus,
  RefreshCw,
  Search,
  ShieldCheck,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import type { CustomReportPreset, ReportRecord, ReportType } from '../types/report';
import { formatVietnameseDateTime, type StorageUsageInfo } from '../utils/storage';
import { CUSTOM_ACCENT_STYLES } from './CustomReportPresetModal';

interface HistorySidebarProps {
  reports: ReportRecord[];
  activeReportId: string | null;
  activeView: 'home' | 'create' | 'view' | 'vault' | 'lifecycle' | 'survey' | 'submissions' | 'accounts';
  vaultCount: number;
  customPresets?: CustomReportPreset[];
  onGoHome?: () => void;
  onSelectReport: (id: string) => void;
  onNewReport: () => void;
  onOpenVault: () => void;
  onOpenLifecycle?: () => void;
  onOpenSurvey?: () => void;
  onOpenSubmissions?: () => void;
  onOpenAccounts?: () => void;
  isSchoolAdmin?: boolean;
  submissionsPendingCount?: number;
  pendingAccountsCount?: number;
  onAddCustomPreset?: () => void;
  onRunCustomPreset?: (preset: CustomReportPreset) => void;
  onRenameReport: (id: string, newTitle: string) => void;
  onDuplicateReport: (id: string) => void;
  onDeleteReport: (id: string) => void;
  onExportBackup: () => void;
  onImportBackup: (file: File) => void;
  cloudUserEmail?: string | null;
  cloudUserName?: string | null;
  isCloudSyncing?: boolean;
  lastCloudSyncAt?: string | null;
  cloudSyncError?: string | null;
  onSignInCloud?: () => void;
  onSignOutCloud?: () => void;
  onSyncNow?: () => void;
  storageUsage?: StorageUsageInfo;
  isOpenMobile: boolean;
  onCloseMobile: () => void;
}

const REPORT_TYPES: Array<'Tất cả' | ReportType> = [
  'Tất cả',
  'Báo cáo Tổng kết năm học',
  'Báo cáo Tuyển sinh SĐH',
  'Báo cáo Tiến độ Luận văn/Đề án tốt nghiệp',
  'Báo cáo Khảo sát người học',
  'Báo cáo Kiểm định chất lượng',
  'Tùy chỉnh',
];

export const HistorySidebar: React.FC<HistorySidebarProps> = ({
  reports,
  activeReportId,
  activeView,
  vaultCount,
  customPresets = [],
  onGoHome,
  onSelectReport,
  onNewReport,
  onOpenVault,
  onOpenLifecycle,
  onOpenSurvey,
  onOpenSubmissions,
  onOpenAccounts,
  isSchoolAdmin = false,
  submissionsPendingCount = 0,
  pendingAccountsCount = 0,
  onAddCustomPreset,
  onRunCustomPreset,
  onRenameReport,
  onDuplicateReport,
  onDeleteReport,
  onExportBackup,
  onImportBackup,
  cloudUserEmail,
  cloudUserName,
  isCloudSyncing = false,
  lastCloudSyncAt,
  cloudSyncError,
  onSignInCloud,
  onSignOutCloud,
  onSyncNow,
  storageUsage,
  isOpenMobile,
  onCloseMobile,
}) => {
  const [searchQuery, setSearchQuery] = useState('');
  const [selectedYear, setSelectedYear] = useState<string>('Tất cả');
  const [selectedType, setSelectedType] = useState<string>('Tất cả');
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editingTitle, setEditingTitle] = useState('');
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const importInputRef = useRef<HTMLInputElement | null>(null);

  const availableYears = useMemo(() => {
    const years = Array.from(new Set(reports.map((r) => r.academicYear))).sort((a, b) =>
      b.localeCompare(a)
    );
    return ['Tất cả', ...years];
  }, [reports]);

  const filteredReports = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return reports
      .filter((r) => {
        if (selectedYear !== 'Tất cả' && r.academicYear !== selectedYear) return false;
        if (selectedType !== 'Tất cả' && r.reportType !== selectedType) return false;
        if (q) {
          const matchTitle = r.title.toLowerCase().includes(q);
          const matchYear = r.academicYear.toLowerCase().includes(q);
          const matchBatch = r.semesterOrBatch.toLowerCase().includes(q);
          return matchTitle || matchYear || matchBatch;
        }
        return true;
      })
      .sort((a, b) => new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime());
  }, [reports, searchQuery, selectedYear, selectedType]);

  const groupedByYear = useMemo(() => {
    const groups = new Map<string, ReportRecord[]>();
    for (const r of filteredReports) {
      const yr = r.academicYear || 'Chưa phân năm học';
      if (!groups.has(yr)) groups.set(yr, []);
      groups.get(yr)!.push(r);
    }
    return Array.from(groups.entries()).sort((a, b) => b[0].localeCompare(a[0]));
  }, [filteredReports]);

  const startRename = (r: ReportRecord, e: React.MouseEvent) => {
    e.stopPropagation();
    setEditingId(r.id);
    setEditingTitle(r.title);
    setConfirmDeleteId(null);
  };

  const commitRename = (id: string) => {
    const trimmed = editingTitle.trim();
    if (trimmed) {
      onRenameReport(id, trimmed);
    }
    setEditingId(null);
  };

  const sidebarContent = (
    <aside className="flex h-full w-full flex-col border-r border-slate-200 bg-[#F3F6FA]">
      {/* University Header — clickable to return to Home */}
      <div className="flex shrink-0 items-center justify-between border-b border-slate-200 bg-white px-4 py-3">
        <button
          type="button"
          onClick={() => {
            onGoHome?.();
            onCloseMobile();
          }}
          className="flex items-center gap-3 min-w-0 text-left group"
          title="Quay về Trang chủ chọn nghiệp vụ"
        >
          <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-[#1E3A8A] text-white transition-transform group-hover:scale-105">
            <svg viewBox="0 0 24 24" className="h-5 w-5" fill="none" stroke="currentColor" strokeWidth="1.8">
              <path d="M12 3L2 8l10 5 10-5-10-5z" />
              <path d="M6 10.5v5.5c0 1.66 2.69 3 6 3s6-1.34 6-3v-5.5" />
              <path d="M22 10v5" />
            </svg>
          </div>
          <div className="min-w-0">
            <p className="truncate font-display text-sm font-bold text-[#1E3A8A]">
              Phòng Sau đại học
            </p>
            <p className="truncate text-[11px] text-slate-500">
              ĐH Sư phạm TP. Hồ Chí Minh
            </p>
          </div>
        </button>
        <button
          type="button"
          onClick={onCloseMobile}
          className="rounded-md p-1.5 text-slate-500 hover:bg-slate-100 lg:hidden"
          aria-label="Đóng thanh bên"
        >
          <X className="h-4 w-4" />
        </button>
      </div>

      {/* Single smooth scroll body so saved reports are never squished into a tiny slit */}
      <div className="flex min-h-0 flex-1 flex-col overflow-y-auto">
        {/* Primary Action + Color-Coded Module Nav */}
        <div className="shrink-0 p-2.5 border-b border-slate-200 bg-[#EEF2F8] space-y-1">
        {onGoHome && (
          <button
            type="button"
            onClick={() => {
              onGoHome();
              onCloseMobile();
            }}
            className={`flex w-full items-center gap-2 rounded-lg border px-2.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
              activeView === 'home'
                ? 'border-slate-400 bg-slate-900 text-white'
                : 'border-slate-200 bg-white text-slate-800 hover:bg-slate-100'
            }`}
          >
            <Home className="h-3.5 w-3.5 shrink-0" />
            <span className="truncate">Trang chủ lựa chọn</span>
          </button>
        )}

        <button
          type="button"
          onClick={() => {
            onNewReport();
            onCloseMobile();
          }}
          className={`flex w-full items-center gap-2 rounded-lg border px-2.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
            activeView === 'create'
              ? 'border-[#1E3A8A] bg-[#1E3A8A] text-white'
              : 'border-[#BFDBFE] bg-[#EEF4FF] text-[#1E3A8A] hover:bg-[#DCE9FF]'
          }`}
        >
          <FilePlus2 className="h-3.5 w-3.5 shrink-0" />
          <span className="truncate">Tạo báo cáo mới</span>
        </button>

        <button
          type="button"
          onClick={() => {
            onOpenVault();
            onCloseMobile();
          }}
          className={`flex w-full items-center justify-between gap-2 rounded-lg border px-2.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
            activeView === 'vault'
              ? 'border-[#0F766E] bg-[#0F766E] text-white'
              : 'border-[#99F6E4] bg-[#F0FDFA] text-[#0F766E] hover:bg-[#CCFBF1]'
          }`}
        >
          <span className="flex items-center gap-2 min-w-0">
            <Database className="h-3.5 w-3.5 shrink-0" />
            <span className="truncate">Kho Dữ liệu Tổng (6 mảng)</span>
          </span>
          <span className="font-mono-num text-[11px] opacity-85">{vaultCount}</span>
        </button>

        {onOpenLifecycle && (
          <button
            type="button"
            onClick={() => {
              onOpenLifecycle();
              onCloseMobile();
            }}
            className={`flex w-full items-center gap-2 rounded-lg border px-2.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
              activeView === 'lifecycle'
                ? 'border-[#B45309] bg-[#B45309] text-white'
                : 'border-[#FDE68A] bg-[#FFFBEB] text-[#B45309] hover:bg-[#FEF3C7]'
            }`}
          >
            <BarChart3 className="h-3.5 w-3.5 shrink-0" />
            <span className="truncate">Toàn trình Tuyển sinh – Bảo vệ</span>
          </button>
        )}

        {onOpenSurvey && (
          <button
            type="button"
            onClick={() => {
              onOpenSurvey();
              onCloseMobile();
            }}
            className={`flex w-full items-center gap-2 rounded-lg border px-2.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
              activeView === 'survey'
                ? 'border-[#5B21B6] bg-[#5B21B6] text-white'
                : 'border-[#DDD6FE] bg-[#F5F3FF] text-[#5B21B6] hover:bg-[#EDE9FE]'
            }`}
          >
            <ClipboardList className="h-3.5 w-3.5 shrink-0" />
            <span className="truncate">Khảo sát người học (1–5 &amp; Có/Không)</span>
          </button>
        )}

        {onOpenSubmissions && (
          <button
            type="button"
            onClick={() => {
              onOpenSubmissions();
              onCloseMobile();
            }}
            className={`flex w-full items-center justify-between gap-2 rounded-lg border px-2.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
              activeView === 'submissions'
                ? 'border-rose-800 bg-rose-800 text-white'
                : 'border-rose-200 bg-rose-50 text-rose-900 hover:bg-rose-100'
            }`}
          >
            <span className="flex items-center gap-2 min-w-0">
              <Building2 className="h-3.5 w-3.5 shrink-0" />
              <span className="truncate">
                {isSchoolAdmin ? 'Báo cáo nộp lên Trường' : 'Đã nộp lên Trường'}
              </span>
            </span>
            {submissionsPendingCount > 0 && (
              <span
                className={`font-mono-num text-[10px] font-bold px-1.5 py-0.5 rounded-md shrink-0 ${
                  activeView === 'submissions'
                    ? 'bg-white/20 text-white'
                    : 'bg-rose-800 text-white'
                }`}
              >
                {submissionsPendingCount}
              </span>
            )}
          </button>
        )}

        {isSchoolAdmin && onOpenAccounts && (
          <button
            type="button"
            onClick={() => {
              onOpenAccounts();
              onCloseMobile();
            }}
            className={`flex w-full items-center justify-between gap-2 rounded-lg border px-2.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
              activeView === 'accounts'
                ? 'border-slate-900 bg-slate-900 text-white'
                : 'border-slate-300 bg-white text-slate-800 hover:bg-slate-100'
            }`}
          >
            <span className="flex items-center gap-2 min-w-0">
              <ShieldCheck className="h-3.5 w-3.5 shrink-0" />
              <span className="truncate">Quản lý Tài khoản</span>
            </span>
            {pendingAccountsCount > 0 && (
              <span
                className={`font-mono-num text-[10px] font-bold px-1.5 py-0.5 rounded-md shrink-0 ${
                  activeView === 'accounts'
                    ? 'bg-amber-400 text-slate-950'
                    : 'bg-amber-600 text-white'
                }`}
              >
                {pendingAccountsCount}
              </span>
            )}
          </button>
        )}

        {onAddCustomPreset && (
          <div className="pt-1.5 mt-1 border-t border-slate-200/80 space-y-1">
            {customPresets.map((preset) => {
              const st = CUSTOM_ACCENT_STYLES[preset.accent] || CUSTOM_ACCENT_STYLES.blue;
              return (
                <button
                  key={preset.id}
                  type="button"
                  onClick={() => {
                    onRunCustomPreset?.(preset);
                    onCloseMobile();
                  }}
                  className={`flex w-full items-center gap-2 rounded-lg border px-2.5 py-1.5 text-[11px] font-semibold transition-colors whitespace-nowrap ${st.bg} ${st.border} ${st.text} ${st.hoverBg}`}
                  title={`${preset.title} — ${preset.unitName}`}
                >
                  <span
                    className="h-2 w-2 rounded-full shrink-0"
                    style={{ backgroundColor: st.swatch }}
                  />
                  <span className="truncate">{preset.title}</span>
                </button>
              );
            })}
            <button
              type="button"
              onClick={() => {
                onAddCustomPreset();
                onCloseMobile();
              }}
              className="flex w-full items-center justify-center gap-1.5 rounded-lg border border-dashed border-slate-300 bg-white/80 px-3 py-1.5 text-[11px] font-semibold text-slate-700 transition-colors hover:border-[#1E3A8A]/50 hover:bg-[#EEF4FF] hover:text-[#1E3A8A] whitespace-nowrap"
            >
              <Plus className="h-3.5 w-3.5 shrink-0" />
              <span>Thêm báo cáo đặc thù</span>
            </button>
          </div>
        )}
      </div>

      {/* Search & Filters */}
      <div className="shrink-0 space-y-1.5 border-b border-slate-200 px-2.5 py-2.5 bg-[#E9EEF5]">
        <div className="relative">
          <Search className="pointer-events-none absolute left-2.5 top-2.5 h-4 w-4 text-slate-400" />
          <input
            type="text"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="Tìm nhanh tên báo cáo..."
            className="w-full rounded-md border border-slate-200 bg-white py-1.5 pl-8 pr-3 text-xs text-slate-800 placeholder:text-slate-400 focus:border-[var(--theme-primary)] focus:outline-none"
          />
        </div>
        <div className="grid grid-cols-2 gap-2">
          <select
            value={selectedYear}
            onChange={(e) => setSelectedYear(e.target.value)}
            aria-label="Lọc theo năm học"
            className="w-full rounded-md border border-slate-200 bg-white px-2 py-1.5 text-xs text-slate-700 focus:border-[var(--theme-primary)] focus:outline-none"
          >
            {availableYears.map((yr) => (
              <option key={yr} value={yr}>
                {yr === 'Tất cả' ? 'Mọi năm học' : `NH ${yr}`}
              </option>
            ))}
          </select>
          <select
            value={selectedType}
            onChange={(e) => setSelectedType(e.target.value)}
            aria-label="Lọc theo loại báo cáo"
            className="w-full rounded-md border border-slate-200 bg-white px-2 py-1.5 text-xs text-slate-700 focus:border-[var(--theme-primary)] focus:outline-none"
          >
            {REPORT_TYPES.map((tp) => (
              <option key={tp} value={tp}>
                {tp === 'Tất cả' ? 'Mọi loại BC' : tp}
              </option>
            ))}
          </select>
        </div>
      </div>

      {/* History List Grouped by Academic Year — capped to ~3 visible reports with scrollbar */}
      <div className="shrink-0 px-2.5 py-2.5 space-y-1.5">
        <div className="flex items-center justify-between px-1">
          <span className="text-[11px] font-semibold text-slate-700">
            Báo cáo đã lưu ({filteredReports.length})
          </span>
          {filteredReports.length > 3 && (
            <span className="text-[10px] text-slate-400">Cuộn để xem thêm</span>
          )}
        </div>
        {groupedByYear.length === 0 ? (
          <div className="rounded-lg border border-dashed border-slate-200 px-3 py-5 text-center">
            <FolderOpen className="mx-auto mb-1.5 h-5 w-5 text-slate-400" />
            <p className="text-xs font-medium text-slate-700">Chưa có báo cáo nào phù hợp</p>
            <p className="mt-1 text-[11px] text-slate-500">
              Các báo cáo đã tổng hợp sẽ tự động lưu tại đây theo từng năm học.
            </p>
          </div>
        ) : (
          <div className="max-h-[256px] overflow-y-auto rounded-lg border border-slate-200/80 bg-[#EBF0F6]/60 p-1.5 space-y-2">
            {groupedByYear.map(([year, items]) => (
              <div key={year}>
                <div className="mb-1 flex items-center justify-between px-1">
                  <h3 className="text-[11px] font-semibold text-slate-500">
                    Năm học {year}
                  </h3>
                  <span className="font-mono-num text-[10px] text-slate-400">
                    {items.length}
                  </span>
                </div>
                <div className="space-y-1">
                  {items.map((r) => {
                    const isActive = r.id === activeReportId;
                    const isEditing = editingId === r.id;
                    const isConfirmingDelete = confirmDeleteId === r.id;

                    return (
                      <div
                        key={r.id}
                        onClick={() => {
                          if (!isEditing) {
                            onSelectReport(r.id);
                            onCloseMobile();
                          }
                        }}
                        className={`group rounded-lg border px-2.5 py-2 transition-colors cursor-pointer ${
                          isActive
                            ? 'border-[var(--theme-primary)]/45 bg-[var(--theme-primary-soft)] shadow-xs'
                            : 'border-slate-200/80 bg-white hover:border-slate-300 hover:bg-slate-50'
                        }`}
                      >
                        {isEditing ? (
                          <div
                            className="flex items-center gap-1"
                            onClick={(e) => e.stopPropagation()}
                          >
                            <input
                              type="text"
                              value={editingTitle}
                              onChange={(e) => setEditingTitle(e.target.value)}
                              onKeyDown={(e) => {
                                if (e.key === 'Enter') commitRename(r.id);
                                if (e.key === 'Escape') setEditingId(null);
                              }}
                              autoFocus
                              className="w-full rounded border border-[var(--theme-primary)] bg-white px-2 py-1 text-xs font-medium text-slate-900 focus:outline-none"
                            />
                            <button
                              type="button"
                              onClick={() => commitRename(r.id)}
                              className="rounded p-1 text-emerald-700 hover:bg-emerald-50"
                              title="Lưu tên"
                            >
                              <Check className="h-3.5 w-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() => setEditingId(null)}
                              className="rounded p-1 text-slate-500 hover:bg-slate-100"
                              title="Hủy"
                            >
                              <X className="h-3.5 w-3.5" />
                            </button>
                          </div>
                        ) : (
                          <>
                            <p
                              className={`text-xs font-semibold leading-snug line-clamp-2 ${
                                isActive ? 'text-[var(--theme-primary-text)]' : 'text-slate-900'
                              }`}
                              title={r.title}
                            >
                              {r.title}
                            </p>

                            {/* Compact metadata + inline quick actions (zero empty bottom row) */}
                            <div
                              className="mt-1 flex items-center justify-between gap-1.5"
                              onClick={(e) => {
                                if (isConfirmingDelete) e.stopPropagation();
                              }}
                            >
                              {isConfirmingDelete ? (
                                <div
                                  className="flex w-full items-center justify-end gap-1.5 text-[11px]"
                                  onClick={(e) => e.stopPropagation()}
                                >
                                  <span className="text-red-700 font-medium">Xóa?</span>
                                  <button
                                    type="button"
                                    onClick={() => {
                                      onDeleteReport(r.id);
                                      setConfirmDeleteId(null);
                                    }}
                                    className="rounded px-1.5 py-0.5 font-medium text-white bg-red-600 hover:bg-red-700"
                                  >
                                    Xác nhận
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => setConfirmDeleteId(null)}
                                    className="rounded px-1.5 py-0.5 text-slate-600 hover:bg-slate-200"
                                  >
                                    Hủy
                                  </button>
                                </div>
                              ) : (
                                <>
                                  <div className="flex min-w-0 items-center gap-x-1 text-[10px] text-slate-500 truncate">
                                    <span className="font-mono-num shrink-0">
                                      {formatVietnameseDateTime(r.createdAt)}
                                    </span>
                                    <span aria-hidden="true">·</span>
                                    <span
                                      className={`truncate ${
                                        r.status === 'Đã duyệt'
                                          ? 'font-medium text-emerald-700'
                                          : 'font-medium text-amber-700'
                                      }`}
                                    >
                                      {r.status}
                                    </span>
                                  </div>
                                  <div
                                    className={`flex shrink-0 items-center gap-0.5 ${
                                      isActive
                                        ? 'opacity-100'
                                        : 'opacity-0 group-hover:opacity-100 focus-within:opacity-100'
                                    } transition-opacity`}
                                    onClick={(e) => e.stopPropagation()}
                                  >
                                    <button
                                      type="button"
                                      onClick={(e) => startRename(r, e)}
                                      title="Đổi tên báo cáo"
                                      className="rounded p-1 text-slate-500 hover:bg-slate-200/70 hover:text-slate-900"
                                    >
                                      <Pencil className="h-3 w-3" />
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => onDuplicateReport(r.id)}
                                      title="Nhân bản làm mẫu cho năm sau"
                                      className="rounded p-1 text-slate-500 hover:bg-slate-200/70 hover:text-slate-900"
                                    >
                                      <Copy className="h-3 w-3" />
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => setConfirmDeleteId(r.id)}
                                      title="Xóa báo cáo"
                                      className="rounded p-1 text-slate-500 hover:bg-red-50 hover:text-red-700"
                                    >
                                      <Trash2 className="h-3 w-3" />
                                    </button>
                                  </div>
                                </>
                              )}
                            </div>
                          </>
                        )}
                      </div>
                    );
                  })}
                </div>
              </div>
            ))}
          </div>
        )}
      </div>

      {/* Cloud Account Sync + Backup / Restore JSON Footer */}
      <div className="mt-auto shrink-0 border-t border-slate-200 bg-[#EAEFF6] p-2.5 space-y-2">
        <div className="rounded-lg border border-emerald-200/80 bg-white p-2.5 space-y-2">
          <div className="flex items-center justify-between gap-2">
            <span className="flex items-center gap-1.5 text-[11px] font-semibold text-slate-700">
              {cloudUserEmail ? (
                <Cloud className="h-3.5 w-3.5 text-emerald-600 shrink-0" />
              ) : (
                <CloudOff className="h-3.5 w-3.5 text-slate-400 shrink-0" />
              )}
              <span>Đồng bộ giữa các máy</span>
            </span>
            {cloudUserEmail && (
              <span className="text-[10px] font-medium text-emerald-700">
                {isCloudSyncing ? 'Đang đồng bộ...' : 'Đã bật'}
              </span>
            )}
          </div>

          {cloudSyncError && (
            <p className="rounded bg-red-50 px-2 py-1 text-[10px] leading-snug text-red-700">
              {cloudSyncError}
            </p>
          )}

          {cloudUserEmail ? (
            <div className="space-y-1.5">
              <div className="truncate text-[11px] font-medium text-slate-800" title={cloudUserEmail}>
                {cloudUserName || cloudUserEmail}
              </div>
              {cloudUserName && (
                <div className="truncate text-[10px] text-slate-500" title={cloudUserEmail}>
                  {cloudUserEmail}
                </div>
              )}
              {lastCloudSyncAt && (
                <div className="text-[10px] text-slate-400">
                  Đồng bộ lúc {formatVietnameseDateTime(lastCloudSyncAt)}
                </div>
              )}
              <div className="grid grid-cols-2 gap-1.5 pt-0.5">
                <button
                  type="button"
                  disabled={isCloudSyncing}
                  onClick={() => onSyncNow?.()}
                  className="flex items-center justify-center gap-1 rounded-md border border-[var(--theme-primary)]/30 bg-[var(--theme-primary-soft)] px-2 py-1 text-[11px] font-semibold text-[var(--theme-primary-text)] hover:opacity-90 disabled:opacity-50 whitespace-nowrap"
                >
                  {isCloudSyncing ? (
                    <Loader2 className="h-3 w-3 animate-spin shrink-0" />
                  ) : (
                    <RefreshCw className="h-3 w-3 shrink-0" />
                  )}
                  <span>Đồng bộ ngay</span>
                </button>
                <button
                  type="button"
                  onClick={() => onSignOutCloud?.()}
                  className="flex items-center justify-center gap-1 rounded-md border border-slate-200 bg-white px-2 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-100 whitespace-nowrap"
                >
                  <LogOut className="h-3 w-3 shrink-0" />
                  <span>Đăng xuất</span>
                </button>
              </div>
            </div>
          ) : (
            <div className="space-y-1.5">
              <p className="text-[10px] leading-snug text-slate-500">
                Đăng nhập Google để tự động lưu và mở báo cáo ở cả máy trường và máy nhà.
              </p>
              <button
                type="button"
                disabled={isCloudSyncing}
                onClick={() => onSignInCloud?.()}
                className="flex w-full items-center justify-center gap-1.5 rounded-md bg-[var(--theme-primary)] px-2.5 py-1.5 text-xs font-semibold text-white transition-colors hover:bg-[var(--theme-primary-hover)] disabled:opacity-60 whitespace-nowrap"
              >
                {isCloudSyncing ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin shrink-0" />
                ) : (
                  <LogIn className="h-3.5 w-3.5 shrink-0" />
                )}
                <span>Đăng nhập Google để đồng bộ</span>
              </button>
            </div>
          )}
        </div>

        {storageUsage && (
          <div className="mb-2.5 space-y-1">
            <div className="flex items-center justify-between gap-2 text-[10px]">
              <span
                className={
                  storageUsage.isNearLimit
                    ? 'font-semibold text-amber-800'
                    : 'font-medium text-slate-500'
                }
                title={
                  storageUsage.isLargeBackend
                    ? 'Đang dùng Kho lưu trữ dung lượng lớn trên máy (hàng trăm MB)'
                    : 'Đang dùng bộ nhớ tạm trình duyệt (~5 MB)'
                }
              >
                {storageUsage.isLargeBackend ? 'Kho lưu máy (lớn)' : 'Dung lượng lưu trên máy'}
                {storageUsage.isNearLimit ? ' · Nên xuất JSON' : ''}
              </span>
              <span
                className={`font-mono-num font-semibold shrink-0 ${
                  storageUsage.isNearLimit ? 'text-amber-700' : 'text-slate-600'
                }`}
              >
                {storageUsage.usedLabel && storageUsage.limitLabel
                  ? `${storageUsage.usedLabel} / ${storageUsage.limitLabel} (${storageUsage.pct}%)`
                  : `${storageUsage.pct}%`}
              </span>
            </div>
            <div className="h-1.5 w-full overflow-hidden rounded-full bg-slate-200/80">
              <div
                className={`h-full rounded-full transition-all ${
                  storageUsage.pct >= 90
                    ? 'bg-rose-500'
                    : storageUsage.isNearLimit
                      ? 'bg-amber-500'
                      : 'bg-teal-600'
                }`}
                style={{ width: `${Math.min(100, Math.max(2, storageUsage.pct))}%` }}
              />
            </div>
          </div>
        )}

        <div>
          <p className="mb-1.5 text-[11px] font-medium text-slate-500">
            Sao lưu & chuyển dữ liệu máy tính (JSON)
          </p>
          <div className="grid grid-cols-2 gap-2">
            <button
              type="button"
              onClick={onExportBackup}
              className="flex items-center justify-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-100 whitespace-nowrap"
            >
              <Download className="h-3.5 w-3.5 shrink-0" />
              <span>Xuất JSON</span>
            </button>
            <button
              type="button"
              onClick={() => importInputRef.current?.click()}
              className="flex items-center justify-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-100 whitespace-nowrap"
            >
              <Upload className="h-3.5 w-3.5 shrink-0" />
              <span>Nhập JSON</span>
            </button>
            <input
              ref={importInputRef}
              type="file"
              accept=".json,application/json"
              className="hidden"
              onChange={(e) => {
                const file = e.target.files?.[0];
                if (file) {
                  onImportBackup(file);
                  e.target.value = '';
                }
              }}
            />
          </div>
        </div>
      </div>
      </div>
    </aside>
  );

  return (
    <>
      {/* Desktop persistent sidebar */}
      <div className="hidden lg:block lg:w-[296px] lg:shrink-0 h-screen sticky top-0">
        {sidebarContent}
      </div>

      {/* Mobile slide-over drawer */}
      {isOpenMobile && (
        <div className="fixed inset-0 z-50 flex lg:hidden">
          <div
            className="fixed inset-0 bg-slate-900/40"
            onClick={onCloseMobile}
            aria-hidden="true"
          />
          <div className="relative z-10 w-[300px] max-w-[85vw] h-full shadow-xl">
            {sidebarContent}
          </div>
        </div>
      )}
    </>
  );
};
