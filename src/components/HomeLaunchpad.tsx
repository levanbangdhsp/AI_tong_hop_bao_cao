import React from 'react';
import {
  ArrowRight,
  BarChart3,
  Building2,
  ClipboardList,
  Clock,
  Database,
  FilePlus2,
  FileSpreadsheet,
  FileText,
  Pencil,
  Plus,
} from 'lucide-react';
import type { CustomReportPreset, ReportRecord } from '../types/report';
import { formatVietnameseDateTime } from '../utils/storage';
import { CUSTOM_ACCENT_STYLES } from './CustomReportPresetModal';

interface HomeLaunchpadProps {
  reports: ReportRecord[];
  vaultCount: number;
  templateCount: number;
  customPresets: CustomReportPreset[];
  userEmail?: string | null;
  onStartCreate: () => void;
  onOpenVault: () => void;
  onOpenLifecycle: () => void;
  onOpenSurvey: () => void;
  onOpenSubmissions?: () => void;
  isSchoolAdmin?: boolean;
  submissionsCount?: number;
  pendingSubmissionsCount?: number;
  onAddCustomPreset: () => void;
  onEditCustomPreset: (preset: CustomReportPreset) => void;
  onRunCustomPreset: (preset: CustomReportPreset) => void;
  onSelectReport: (id: string) => void;
}

export const HomeLaunchpad: React.FC<HomeLaunchpadProps> = ({
  reports,
  vaultCount,
  templateCount,
  customPresets,
  userEmail,
  onStartCreate,
  onOpenVault,
  onOpenLifecycle,
  onOpenSurvey,
  onOpenSubmissions,
  isSchoolAdmin = false,
  submissionsCount = 0,
  pendingSubmissionsCount = 0,
  onAddCustomPreset,
  onEditCustomPreset,
  onRunCustomPreset,
  onSelectReport,
}) => {
  const recentReports = [...reports]
    .sort((a, b) => new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime())
    .slice(0, 3);

  const cards = [
    {
      id: 'create',
      title: 'Tạo báo cáo tổng hợp mới',
      description:
        'Ghép nhiều file Excel/Word/PDF theo biểu mẫu sẵn có hoặc tự tạo bảng tổng hợp và đối chiếu số liệu chéo.',
      meta: `${templateCount} mẫu biểu sẵn có`,
      cta: 'Bắt đầu tạo mới',
      icon: FilePlus2,
      bg: 'bg-[#EEF4FF] hover:bg-[#E4EEFF]',
      border: 'border-[#BFDBFE]',
      iconBg: 'bg-[#1E3A8A] text-white',
      titleColor: 'text-[#1E3A8A]',
      btnClass: 'bg-[#1E3A8A] text-white hover:bg-[#172E6E]',
      onClick: onStartCreate,
    },
    {
      id: 'vault',
      title: 'Kho Dữ liệu Tổng (6 mảng)',
      description:
        'Lưu trữ tập trung số liệu Tuyển sinh, Quy mô, Đào tạo, Bảo vệ, Nghỉ học và Tốt nghiệp qua từng năm học.',
      meta: `${vaultCount} bộ dữ liệu đang lưu`,
      cta: 'Mở Kho Tổng',
      icon: Database,
      bg: 'bg-[#F0FDFA] hover:bg-[#E3FAF4]',
      border: 'border-[#99F6E4]',
      iconBg: 'bg-[#0F766E] text-white',
      titleColor: 'text-[#0F766E]',
      btnClass: 'bg-[#0F766E] text-white hover:bg-[#115E59]',
      onClick: onOpenVault,
    },
    {
      id: 'lifecycle',
      title: 'Toàn trình Tuyển sinh – Bảo vệ',
      description:
        'Theo dõi xuyên suốt từ Đăng ký, Chỉ tiêu, Trúng tuyển, Nhập học đến Bảo vệ đúng hạn, trễ hạn và so sánh đa năm/khóa.',
      meta: 'So sánh năm học & khóa',
      cta: 'Xem toàn trình',
      icon: BarChart3,
      bg: 'bg-[#FFFBEB] hover:bg-[#FEF3C7]',
      border: 'border-[#FDE68A]',
      iconBg: 'bg-[#B45309] text-white',
      titleColor: 'text-[#B45309]',
      btnClass: 'bg-[#B45309] text-white hover:bg-[#92400E]',
      onClick: onOpenLifecycle,
    },
    {
      id: 'survey',
      title: 'Khảo sát người học (1–5 & Có/Không)',
      description:
        'Nạp file CSV/Excel hoặc kết nối trực tiếp Google Forms để tổng hợp theo Khoa, Khóa học, Phòng ban và xuất Word riêng.',
      meta: 'CSV/Excel & Google Forms',
      cta: 'Mở khảo sát',
      icon: ClipboardList,
      bg: 'bg-[#F5F3FF] hover:bg-[#EDE9FE]',
      border: 'border-[#DDD6FE]',
      iconBg: 'bg-[#5B21B6] text-white',
      titleColor: 'text-[#5B21B6]',
      btnClass: 'bg-[#5B21B6] text-white hover:bg-[#4C1D95]',
      onClick: onOpenSurvey,
    },
  ];

  return (
    <div className="w-full space-y-6 pb-12">
      {/* Executive Welcome Banner */}
      <section className="rounded-2xl border border-[#C7D7F5] bg-[#FFFFFF] overflow-hidden">
        <div className="border-b border-[#DCE7FA] bg-[#EEF4FF] px-6 py-5 sm:px-7">
          <div className="flex flex-col gap-4 sm:flex-row sm:items-center sm:justify-between">
            <div className="space-y-1.5">
              <p className="text-[11px] font-bold uppercase tracking-wider text-[#1E3A8A]">
                Trường ĐH Sư phạm TP. Hồ Chí Minh · Phòng Sau đại học
              </p>
              <h1 className="font-display text-xl sm:text-2xl font-bold tracking-tight text-slate-900">
                Trung tâm Tổng hợp &amp; Phân tích Báo cáo
              </h1>
              <p className="text-xs sm:text-sm text-slate-600 max-w-2xl">
                {userEmail
                  ? `Xin chào (${userEmail}). Thầy chọn một mảng nghiệp vụ bên dưới để bắt đầu làm việc, hoặc mở lại báo cáo cũ ở cột Lịch sử bên trái.`
                  : 'Thầy chọn một mảng nghiệp vụ bên dưới để bắt đầu làm việc từ đầu. Toàn bộ báo cáo đã lưu vẫn luôn sẵn sàng ở cột Lịch sử bên trái.'}
              </p>
            </div>
          </div>
        </div>

        {/* Summary Counters Strip */}
        <div className="grid grid-cols-1 divide-y divide-slate-100 sm:grid-cols-3 sm:divide-y-0 sm:divide-x">
          <div className="px-6 py-3.5 flex items-center justify-between sm:block">
            <p className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
              Báo cáo đã lưu
            </p>
            <p className="font-mono-num text-xl font-bold text-[#1E3A8A] mt-0.5">
              {reports.length}
            </p>
          </div>
          <div className="px-6 py-3.5 flex items-center justify-between sm:block">
            <p className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
              Bộ dữ liệu Kho Tổng
            </p>
            <p className="font-mono-num text-xl font-bold text-[#0F766E] mt-0.5">
              {vaultCount}
            </p>
          </div>
          <div className="px-6 py-3.5 flex items-center justify-between sm:block">
            <p className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
              Mẫu biểu đã lưu
            </p>
            <p className="font-mono-num text-xl font-bold text-[#5B21B6] mt-0.5">
              {templateCount}
            </p>
          </div>
        </div>
      </section>

      {/* 2x2 Color-Coded Module Cards */}
      <section className="space-y-2.5">
        <h2 className="font-display text-xs font-bold uppercase tracking-wider text-slate-600 px-1">
          Chọn mảng nghiệp vụ để bắt đầu
        </h2>
        <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
          {cards.map((card) => {
            const Icon = card.icon;
            return (
              <div
                key={card.id}
                role="button"
                tabIndex={0}
                onClick={card.onClick}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' || e.key === ' ') {
                    e.preventDefault();
                    card.onClick();
                  }
                }}
                className={`group flex h-full cursor-pointer flex-col justify-between rounded-2xl border p-5 transition-colors focus:outline-none focus:ring-2 focus:ring-slate-400 ${card.bg} ${card.border}`}
              >
                <div className="space-y-3">
                  <div className="flex items-start justify-between gap-3">
                    <div
                      className={`flex h-10 w-10 shrink-0 items-center justify-center rounded-xl ${card.iconBg}`}
                    >
                      <Icon className="h-5 w-5" />
                    </div>
                    <span className={`font-mono-num text-[11px] font-semibold ${card.titleColor}`}>
                      {card.meta}
                    </span>
                  </div>
                  <div className="space-y-1">
                    <h3 className={`font-display text-base font-bold ${card.titleColor}`}>
                      {card.title}
                    </h3>
                    <p className="text-xs leading-relaxed text-slate-700">
                      {card.description}
                    </p>
                  </div>
                </div>
                <div className="mt-5 pt-1">
                  <span
                    className={`inline-flex items-center gap-1.5 rounded-lg px-3.5 py-2 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${card.btnClass}`}
                  >
                    <span>{card.cta}</span>
                    <ArrowRight className="h-3.5 w-3.5 transition-transform group-hover:translate-x-0.5" />
                  </span>
                </div>
              </div>
            );
          })}
        </div>
      </section>

      {/* University Submissions Strip */}
      {onOpenSubmissions && (
        <section>
          <button
            type="button"
            onClick={onOpenSubmissions}
            className="flex w-full flex-col gap-3 rounded-2xl border border-rose-200 bg-rose-50/70 px-5 py-4 text-left transition-colors hover:bg-rose-50 sm:flex-row sm:items-center sm:justify-between"
          >
            <div className="flex items-start gap-3 min-w-0">
              <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-rose-800 text-white">
                <Building2 className="h-5 w-5" />
              </div>
              <div className="min-w-0 space-y-0.5">
                <h3 className="font-display text-sm font-bold text-rose-950">
                  {isSchoolAdmin
                    ? 'Hộp thư Báo cáo các đơn vị nộp lên Trường'
                    : 'Báo cáo đơn vị nộp lên Trường'}
                </h3>
                <p className="text-xs text-slate-700">
                  {isSchoolAdmin
                    ? `Xem, xuất Excel/Word và phản hồi báo cáo do các Khoa/Phòng/Ban chủ động nộp lên Trường (${submissionsCount} bản nộp${pendingSubmissionsCount > 0 ? `, ${pendingSubmissionsCount} chờ tiếp nhận` : ''}).`
                    : 'Bản nháp luôn riêng tư cho từng đơn vị; khi hoàn thiện mới bấm "Nộp lên Trường" để gửi và theo dõi phản hồi tại đây.'}
                </p>
              </div>
            </div>
            <span className="inline-flex items-center gap-1.5 rounded-lg bg-rose-800 px-3.5 py-2 text-xs font-semibold text-white whitespace-nowrap shrink-0">
              <span>{isSchoolAdmin ? 'Mở hộp thư Trường' : 'Xem báo cáo đã nộp'}</span>
              <ArrowRight className="h-3.5 w-3.5" />
            </span>
          </button>
        </section>
      )}

      {/* Custom Department / Faculty Reports Section */}
      <section className="space-y-2.5">
        <div className="flex flex-wrap items-center justify-between gap-2 px-1">
          <div>
            <h2 className="font-display text-xs font-bold uppercase tracking-wider text-slate-700">
              Báo cáo đặc thù của đơn vị / Khoa ({customPresets.length})
            </h2>
            <p className="text-[11px] text-slate-500">
              Phòng ban hoặc Khoa tự tạo thẻ báo cáo riêng một lần — kỳ sau chỉ cần bấm vào thẻ là nạp số liệu chạy ngay.
            </p>
          </div>
          <button
            type="button"
            onClick={onAddCustomPreset}
            className="inline-flex items-center gap-1.5 rounded-lg border border-[#1E3A8A]/30 bg-white px-3 py-1.5 text-xs font-semibold text-[#1E3A8A] transition-colors hover:bg-[#EEF4FF] whitespace-nowrap shrink-0"
          >
            <Plus className="h-3.5 w-3.5" />
            <span>Thêm báo cáo đặc thù</span>
          </button>
        </div>

        {customPresets.length === 0 ? (
          <div className="flex flex-col gap-3 rounded-2xl border border-dashed border-slate-300 bg-white px-5 py-5 sm:flex-row sm:items-center sm:justify-between">
            <div className="space-y-0.5">
              <p className="text-xs font-semibold text-slate-800">
                Chưa có báo cáo đặc thù nào được tạo
              </p>
              <p className="text-[11px] text-slate-500">
                Ví dụ: Báo cáo Nghiên cứu khoa học, Tài chính – Học phí, Kiểm định chất lượng, Công tác Giảng viên...
              </p>
            </div>
            <button
              type="button"
              onClick={onAddCustomPreset}
              className="inline-flex items-center justify-center gap-1.5 rounded-lg bg-[#1E3A8A] px-3.5 py-2 text-xs font-semibold text-white hover:bg-[#172E6E] whitespace-nowrap shrink-0"
            >
              <Plus className="h-3.5 w-3.5" />
              <span>Tạo thẻ đầu tiên</span>
            </button>
          </div>
        ) : (
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
            {customPresets.map((preset) => {
              const st = CUSTOM_ACCENT_STYLES[preset.accent] || CUSTOM_ACCENT_STYLES.blue;
              return (
                <div
                  key={preset.id}
                  className={`flex flex-col justify-between rounded-xl border p-4 transition-colors ${st.bg} ${st.border}`}
                >
                  <div className="space-y-1.5">
                    <div className="flex items-start justify-between gap-2">
                      <span className={`text-[10px] font-bold uppercase tracking-wide ${st.text} opacity-90`}>
                        {preset.unitName}
                      </span>
                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          onEditCustomPreset(preset);
                        }}
                        className="rounded-md p-1 text-slate-500 hover:bg-white/80 hover:text-slate-900"
                        title="Chỉnh sửa hoặc xóa thẻ báo cáo đặc thù"
                        aria-label={`Chỉnh sửa ${preset.title}`}
                      >
                        <Pencil className="h-3.5 w-3.5" />
                      </button>
                    </div>
                    <h3 className={`font-display text-sm font-bold leading-snug ${st.text}`}>
                      {preset.title}
                    </h3>
                    {preset.defaultInstructions && (
                      <p className="line-clamp-2 text-[11px] leading-relaxed text-slate-700">
                        {preset.defaultInstructions}
                      </p>
                    )}
                    {preset.linkedTemplateName && (
                      <p className="flex items-center gap-1 text-[10px] font-medium text-slate-600 pt-0.5">
                        <FileSpreadsheet className="h-3 w-3 shrink-0" />
                        <span className="truncate">Mẫu: {preset.linkedTemplateName}</span>
                      </p>
                    )}
                  </div>
                  <div className="mt-3 pt-1">
                    <button
                      type="button"
                      onClick={() => onRunCustomPreset(preset)}
                      className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-[11px] font-semibold transition-colors whitespace-nowrap ${st.iconBg} hover:opacity-90`}
                    >
                      <span>Mở làm báo cáo</span>
                      <ArrowRight className="h-3 w-3" />
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </section>

      {/* Compact Recent Reports Strip (Optional Quick Re-open) */}
      <section className="rounded-2xl border border-slate-200 bg-white overflow-hidden">
        <div className="flex items-center justify-between border-b border-slate-100 bg-slate-50 px-5 py-3">
          <div className="flex items-center gap-2 text-xs font-bold text-slate-800">
            <Clock className="h-3.5 w-3.5 text-slate-500" />
            <span>Mở lại gần đây</span>
          </div>
          {reports.length > 0 && (
            <span className="text-[11px] font-mono-num text-slate-500">
              Hiển thị {recentReports.length}/{reports.length} báo cáo mới nhất
            </span>
          )}
        </div>

        {recentReports.length === 0 ? (
          <div className="px-5 py-6 text-center text-xs text-slate-500">
            Chưa có báo cáo nào được lưu. Thầy chọn một trong 4 mảng ở trên để tạo báo cáo đầu tiên.
          </div>
        ) : (
          <div className="divide-y divide-slate-100">
            {recentReports.map((rep) => (
              <button
                key={rep.id}
                type="button"
                onClick={() => onSelectReport(rep.id)}
                className="flex w-full items-center justify-between gap-4 px-5 py-3 text-left transition-colors hover:bg-slate-50"
              >
                <div className="flex items-center gap-3 min-w-0">
                  <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#EEF4FF] text-[#1E3A8A]">
                    <FileText className="h-4 w-4" />
                  </div>
                  <div className="min-w-0">
                    <p className="truncate text-xs font-semibold text-slate-900">{rep.title}</p>
                    <p className="truncate text-[11px] text-slate-500">
                      {rep.reportType} · {rep.academicYear} · {formatVietnameseDateTime(rep.updatedAt)}
                    </p>
                  </div>
                </div>
                <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#1E3A8A] whitespace-nowrap shrink-0">
                  Mở xem <ArrowRight className="h-3 w-3" />
                </span>
              </button>
            ))}
          </div>
        )}
      </section>
    </div>
  );
};
