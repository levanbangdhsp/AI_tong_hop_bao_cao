import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  ChevronDown,
  ChevronUp,
  Database,
  FileSpreadsheet,
  Loader2,
  Search,
  Sparkles,
} from 'lucide-react';
import type { MasterDatasetRecord, NarrativeReportDocument, ReportRecord } from '../types/report';
import {
  aggregateLifecycleFromVault,
  buildLifecycleReportRecord,
  formatLifecycleNumber,
  formatLifecyclePct,
  type LifecycleDegreeFilter,
  type LifecycleGroupBy,
} from '../utils/lifecycleAggregator';
import { parseJsonApiResponse, warmUpSession } from '../utils/apiSession';
import { VaultDatasetPicker } from './VaultDatasetPicker';
import { HorizontalScrollFrame } from './HorizontalScrollFrame';

interface LifecycleReportViewProps {
  vaultItems: MasterDatasetRecord[];
  onOpenVault: () => void;
  onReportCreated: (report: ReportRecord, openNarrative: boolean) => void;
}

function buildCompactMarkdownForAi(
  agg: ReturnType<typeof aggregateLifecycleFromVault>
) {
  const groupLabel = agg.groupBy === 'cohort' ? 'Khóa tuyển sinh' : 'Năm học';
  const totalsMarkdown = [
    `- Số chuyên ngành: ${agg.totals.majorCount} | Số ${groupLabel.toLowerCase()}: ${agg.totals.periodCount}`,
    `- Đăng ký tuyển sinh: ${formatLifecycleNumber(agg.totals.dangKy)}`,
    `- Chỉ tiêu: ${formatLifecycleNumber(agg.totals.chiTieu)}`,
    `- Trúng tuyển: ${formatLifecycleNumber(agg.totals.trungTuyen)} (Đạt chỉ tiêu: ${formatLifecyclePct(agg.totals.tyLeDatChiTuyen)})`,
    `- Nhập học: ${formatLifecycleNumber(agg.totals.nhapHoc)} (Tỷ lệ nhập học/trúng tuyển: ${formatLifecyclePct(agg.totals.tyLeNhapHoc)})`,
    `- Bảo vệ đúng hạn: ${formatLifecycleNumber(agg.totals.baoVeDungHan)} (${formatLifecyclePct(agg.totals.tyLeDungHan)})`,
    `- Bảo vệ trễ hạn: ${formatLifecycleNumber(agg.totals.baoVeTreHan)} (${formatLifecyclePct(agg.totals.tyLeTreHan)})`,
    `- Không bảo vệ / Nghỉ học: ${formatLifecycleNumber(agg.totals.khongBaoVe)} (${formatLifecyclePct(agg.totals.tyLeKhongBaoVe)})`,
  ].join('\n');

  const periodSummaryMarkdown =
    agg.periodSummaries.length > 1
      ? [
          `| ${groupLabel} | Số ngành | ĐK | CT | TT | %CT | NH | %NH | Đúng hạn | Trễ hạn | Không BV | %Đúng hạn |`,
          '|---|---|---|---|---|---|---|---|---|---|---|---|',
          ...agg.periodSummaries.map(
            (p) =>
              `| ${p.period} | ${p.majorCount} | ${formatLifecycleNumber(p.dangKy)} | ${formatLifecycleNumber(p.chiTieu)} | ${formatLifecycleNumber(p.trungTuyen)} | ${formatLifecyclePct(p.tyLeDatChiTuyen)} | ${formatLifecycleNumber(p.nhapHoc)} | ${formatLifecyclePct(p.tyLeNhapHoc)} | ${formatLifecycleNumber(p.baoVeDungHan)} | ${formatLifecycleNumber(p.baoVeTreHan)} | ${formatLifecycleNumber(p.khongBaoVe)} | ${formatLifecyclePct(p.tyLeDungHan)} |`
          ),
        ].join('\n')
      : '';

  const majorsTableMarkdown = [
    `| Chuyên ngành | Bậc | ${groupLabel} | ĐK | CT | TT | %CT | NH | %NH | Đúng hạn | Trễ hạn | Không BV | %ĐH | %TH | %KBV |`,
    '|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|',
    ...agg.rows.map(
      (r) =>
        `| ${r.major} | ${r.degree} | ${r.period} | ${formatLifecycleNumber(r.dangKy)} | ${formatLifecycleNumber(r.chiTieu)} | ${formatLifecycleNumber(r.trungTuyen)} | ${formatLifecyclePct(r.tyLeDatChiTuyen)} | ${formatLifecycleNumber(r.nhapHoc)} | ${formatLifecyclePct(r.tyLeNhapHoc)} | ${formatLifecycleNumber(r.baoVeDungHan)} | ${formatLifecycleNumber(r.baoVeTreHan)} | ${formatLifecycleNumber(r.khongBaoVe)} | ${formatLifecyclePct(r.tyLeDungHan)} | ${formatLifecyclePct(r.tyLeTreHan)} | ${formatLifecyclePct(r.tyLeKhongBaoVe)} |`
    ),
  ].join('\n');

  const anomaliesMarkdown = agg.anomalies
    .slice(0, 60)
    .map((a) => `- ${a.major} (${a.degree}, ${a.period}): ${a.flags.join('; ')}`)
    .join('\n');

  return {
    totalsMarkdown,
    periodSummaryMarkdown,
    majorsTableMarkdown,
    anomaliesMarkdown,
  };
}

export const LifecycleReportView: React.FC<LifecycleReportViewProps> = ({
  vaultItems,
  onOpenVault,
  onReportCreated,
}) => {
  const [groupBy, setGroupBy] = useState<LifecycleGroupBy>('academic_year');
  const [selectedMajor, setSelectedMajor] = useState<string>('__ALL__');
  const [selectedPeriod, setSelectedPeriod] = useState<string>('__ALL__');
  const [degreeFilter, setDegreeFilter] = useState<LifecycleDegreeFilter>('all');
  const [selectedVaultIds, setSelectedVaultIds] = useState<string[]>(() =>
    vaultItems.map((v) => v.id)
  );
  const [showVaultPicker, setShowVaultPicker] = useState(false);
  const [tableSearch, setTableSearch] = useState('');
  const [compareChartMode, setCompareChartMode] = useState<'admissions' | 'defense' | 'rates'>(
    'admissions'
  );
  const [extraGuidance, setExtraGuidance] = useState('');
  const [isGeneratingAi, setIsGeneratingAi] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const effectiveVaultIds = useMemo(() => {
    const valid = selectedVaultIds.filter((id) => vaultItems.some((v) => v.id === id));
    return valid.length > 0 ? valid : vaultItems.map((v) => v.id);
  }, [selectedVaultIds, vaultItems]);

  const agg = useMemo(
    () =>
      aggregateLifecycleFromVault(vaultItems, {
        groupBy,
        selectedMajor,
        selectedPeriod,
        degreeFilter,
        selectedVaultIds: effectiveVaultIds,
      }),
    [vaultItems, groupBy, selectedMajor, selectedPeriod, degreeFilter, effectiveVaultIds]
  );

  const visibleRows = useMemo(() => {
    const q = tableSearch.trim().toLowerCase();
    if (!q) return agg.rows;
    return agg.rows.filter(
      (r) =>
        r.major.toLowerCase().includes(q) ||
        r.period.toLowerCase().includes(q) ||
        r.degree.toLowerCase().includes(q)
    );
  }, [agg.rows, tableSearch]);

  const usedDatasets = useMemo(
    () => vaultItems.filter((v) => effectiveVaultIds.includes(v.id)),
    [vaultItems, effectiveVaultIds]
  );

  const handleGroupByChange = (next: LifecycleGroupBy) => {
    setGroupBy(next);
    setSelectedPeriod('__ALL__');
  };

  const buildReportTitle = () => {
    const scope =
      selectedMajor === '__ALL__' ? 'Tất cả chuyên ngành' : `Ngành ${selectedMajor}`;
    const period =
      selectedPeriod === '__ALL__'
        ? groupBy === 'cohort'
          ? 'Các khóa'
          : 'Các năm học'
        : selectedPeriod;
    return `Báo cáo Toàn trình Tuyển sinh – Bảo vệ (${scope} · ${period})`;
  };

  const handleExportTableOnly = () => {
    if (agg.rows.length === 0) return;
    setErrorMsg(null);
    const rec = buildLifecycleReportRecord({
      agg,
      title: buildReportTitle(),
      selectedMajor,
      selectedPeriod,
      degreeFilter,
      usedDatasets,
    });
    onReportCreated(rec, false);
  };

  const handleGenerateWithAi = async () => {
    if (agg.rows.length === 0) return;
    setIsGeneratingAi(true);
    setErrorMsg(null);

    try {
      await warmUpSession(true);
      const md = buildCompactMarkdownForAi(agg);
      const title = buildReportTitle();
      const degreeLabel =
        degreeFilter === 'thac_si'
          ? 'Thạc sĩ'
          : degreeFilter === 'tien_si'
            ? 'Tiến sĩ'
            : 'Tất cả bậc (Thạc sĩ & Tiến sĩ)';
      const scopeLabel =
        selectedMajor === '__ALL__'
          ? `Tất cả chuyên ngành (${agg.totals.majorCount} ngành)`
          : selectedMajor;
      const periodLabel =
        selectedPeriod === '__ALL__'
          ? `Tất cả (${agg.totals.periodCount} ${groupBy === 'cohort' ? 'khóa' : 'năm học'})`
          : selectedPeriod;

      const startRes = await fetch('/api/lifecycle-narrative?async=1', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        credentials: 'same-origin',
        body: JSON.stringify({
          reportTitle: title,
          groupBy,
          scopeLabel,
          periodLabel,
          degreeLabel,
          totalsMarkdown: md.totalsMarkdown,
          periodSummaryMarkdown: md.periodSummaryMarkdown,
          majorsTableMarkdown: md.majorsTableMarkdown,
          anomaliesMarkdown: md.anomaliesMarkdown,
          missingStages: agg.missingStages,
          extraGuidance: extraGuidance.trim() || undefined,
        }),
      });

      const startData = await parseJsonApiResponse<{
        jobId?: string;
        narrativeReport?: NarrativeReportDocument;
        error?: string;
      }>(startRes);

      let narrativeDoc = startData.narrativeReport;
      if (!narrativeDoc) {
        if (!startData.jobId) {
          throw new Error('Không khởi tạo được phiên phân tích AI.');
        }
        for (let i = 0; i < 120; i++) {
          await new Promise((r) => setTimeout(r, 2000));
          const pollRes = await fetch(
            `/api/narrative-status/${encodeURIComponent(startData.jobId)}`,
            {
              method: 'GET',
              credentials: 'same-origin',
              cache: 'no-store',
            }
          );
          const pollData = await parseJsonApiResponse<{
            status?: 'pending' | 'done' | 'error';
            result?: { narrativeReport?: NarrativeReportDocument };
            error?: string;
          }>(pollRes);
          if (pollData.status === 'done' && pollData.result?.narrativeReport) {
            narrativeDoc = pollData.result.narrativeReport;
            break;
          }
          if (pollData.status === 'error') {
            throw new Error(pollData.error || 'Lỗi khi tạo nhận xét toàn trình.');
          }
        }
      }

      if (!narrativeDoc) {
        throw new Error('Quá thời gian chờ AI phân tích. Thầy có thể lưu bảng số liệu trước rồi thử lại.');
      }

      const rec = buildLifecycleReportRecord({
        agg,
        title,
        selectedMajor,
        selectedPeriod,
        degreeFilter,
        usedDatasets,
        narrativeReport: narrativeDoc,
      });
      onReportCreated(rec, true);
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'Chưa thể tạo nhận xét toàn trình lúc này.'
      );
    } finally {
      setIsGeneratingAi(false);
    }
  };

  if (vaultItems.length === 0) {
    return (
      <div className="mx-auto max-w-3xl rounded-xl border border-slate-200 bg-white px-6 py-12 text-center space-y-4">
        <Database className="mx-auto h-9 w-9 text-slate-400" />
        <div className="space-y-1.5">
          <h2 className="font-display text-lg font-bold text-slate-900">
            Kho Dữ liệu Tổng hiện chưa có bảng số liệu nào
          </h2>
          <p className="text-sm text-slate-600">
            Thầy hãy nạp các bảng Tuyển sinh, Nhập học, Bảo vệ hoặc Nghỉ học vào Kho Tổng trước, sau đó quay lại đây để ghép báo cáo toàn trình tự động theo từng năm học hoặc từng khóa.
          </p>
        </div>
        <button
          type="button"
          onClick={onOpenVault}
          className="inline-flex items-center gap-2 rounded-lg bg-[var(--theme-primary)] px-4 py-2.5 text-sm font-semibold text-white hover:bg-[var(--theme-primary-hover)]"
        >
          <span>Mở Kho Dữ liệu Tổng</span>
          <ArrowRight className="h-4 w-4" />
        </button>
      </div>
    );
  }

  const maxFunnel = Math.max(
    agg.totals.dangKy || 0,
    agg.totals.chiTieu || 0,
    agg.totals.trungTuyen || 0,
    agg.totals.nhapHoc || 0,
    (agg.totals.baoVeDungHan || 0) +
      (agg.totals.baoVeTreHan || 0) +
      (agg.totals.khongBaoVe || 0),
    1
  );

  const funnelStages = [
    { label: 'Đăng ký', value: agg.totals.dangKy, color: 'bg-slate-400' },
    { label: 'Chỉ tiêu', value: agg.totals.chiTieu, color: 'bg-indigo-400' },
    { label: 'Trúng tuyển', value: agg.totals.trungTuyen, color: 'bg-[var(--theme-primary)]' },
    { label: 'Nhập học', value: agg.totals.nhapHoc, color: 'bg-sky-600' },
    { label: 'BV đúng hạn', value: agg.totals.baoVeDungHan, color: 'bg-emerald-600' },
    { label: 'BV trễ hạn', value: agg.totals.baoVeTreHan, color: 'bg-amber-600' },
    { label: 'Không BV / Nghỉ', value: agg.totals.khongBaoVe, color: 'bg-rose-600' },
  ];

  return (
    <div className="space-y-5 pb-12">
      {/* Intro & Controls */}
      <section className="rounded-xl border border-[#FDE68A] bg-white overflow-hidden">
        <div className="flex flex-col gap-3 lg:flex-row lg:items-start lg:justify-between border-b border-[#FEF3C7] bg-[#FFFBEB] px-5 py-4">
          <div className="space-y-1">
            <h1 className="font-display text-lg font-bold text-[#B45309]">
              Báo cáo Toàn trình Tuyển sinh – Bảo vệ
            </h1>
            <p className="text-xs text-slate-700 max-w-3xl">
              Thuật toán tự động ghép toàn bộ dữ liệu Kho Tổng theo chuyên ngành từ{' '}
              <span className="font-semibold text-[#92400E]">
                Đăng ký → Chỉ tiêu → Trúng tuyển → Nhập học → Bảo vệ (đúng hạn, trễ hạn, không bảo vệ)
              </span>{' '}
              trước, rồi chỉ gửi bảng tóm tắt gọn cho AI viết nhận xét và điểm nhấn cho các năm/khóa tiếp theo — không sót dòng và chạy rất nhanh.
            </p>
          </div>
          <button
            type="button"
            onClick={onOpenVault}
            className="inline-flex items-center gap-1.5 rounded-lg border border-[#99F6E4] bg-[#F0FDFA] px-3 py-1.5 text-xs font-semibold text-[#0F766E] hover:bg-[#CCFBF1] whitespace-nowrap shrink-0 self-start"
          >
            <Database className="h-3.5 w-3.5" />
            <span>Quản lý / nạp thêm vào Kho Tổng</span>
          </button>
        </div>

        {/* Filters */}
        <div className="p-5 space-y-4">
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
          <div className="space-y-1.5">
            <span className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
              Cách ghép nhóm
            </span>
            <div className="flex rounded-lg border border-slate-200 bg-slate-50 p-0.5">
              <button
                type="button"
                onClick={() => handleGroupByChange('academic_year')}
                className={`flex-1 rounded-md px-2.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                  groupBy === 'academic_year'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Theo năm học
              </button>
              <button
                type="button"
                onClick={() => handleGroupByChange('cohort')}
                className={`flex-1 rounded-md px-2.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                  groupBy === 'cohort'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Theo khóa tuyển sinh
              </button>
            </div>
          </div>

          <label className="space-y-1.5">
            <span className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
              Phạm vi chuyên ngành
            </span>
            <select
              value={selectedMajor}
              onChange={(e) => setSelectedMajor(e.target.value)}
              className="w-full rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
            >
              <option value="__ALL__">
                Tất cả chuyên ngành ({agg.availableMajors.length})
              </option>
              {agg.availableMajors.map((m) => (
                <option key={m} value={m}>
                  {m}
                </option>
              ))}
            </select>
          </label>

          <label className="space-y-1.5">
            <span className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
              {groupBy === 'cohort' ? 'Lọc khóa tuyển sinh' : 'Lọc năm học'}
            </span>
            <select
              value={selectedPeriod}
              onChange={(e) => setSelectedPeriod(e.target.value)}
              className="w-full rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
            >
              <option value="__ALL__">
                Tất cả mốc ({agg.availablePeriods.length})
              </option>
              {agg.availablePeriods.map((p) => (
                <option key={p} value={p}>
                  {p}
                </option>
              ))}
            </select>
          </label>

          <label className="space-y-1.5">
            <span className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
              Bậc đào tạo
            </span>
            <select
              value={degreeFilter}
              onChange={(e) => setDegreeFilter(e.target.value as LifecycleDegreeFilter)}
              className="w-full rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
            >
              <option value="all">Tất cả bậc (ThS &amp; TS)</option>
              <option value="thac_si">Chỉ Thạc sĩ</option>
              <option value="tien_si">Chỉ Tiến sĩ</option>
            </select>
          </label>
        </div>

        {/* Collapsible Vault dataset selection */}
        <div className="border-t border-slate-100 pt-3">
          <button
            type="button"
            onClick={() => setShowVaultPicker((v) => !v)}
            className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-700 hover:text-slate-900"
          >
            {showVaultPicker ? (
              <ChevronUp className="h-3.5 w-3.5" />
            ) : (
              <ChevronDown className="h-3.5 w-3.5" />
            )}
            <span>
              Đang dùng{' '}
              <span className="font-mono-num font-semibold text-slate-900">
                {effectiveVaultIds.length}/{vaultItems.length}
              </span>{' '}
              bộ dữ liệu Kho Tổng · Đã quét{' '}
              <span className="font-mono-num font-semibold text-slate-900">
                {agg.scannedRowCount.toLocaleString('vi-VN')}
              </span>{' '}
              dòng
              {agg.skippedTotalRows > 0 && ` (tự loại ${agg.skippedTotalRows} dòng tổng/tiêu đề)`}
            </span>
          </button>
          {showVaultPicker && (
            <div className="mt-3">
              <VaultDatasetPicker
                vaultItems={vaultItems}
                selectedIds={effectiveVaultIds}
                onChangeSelectedIds={setSelectedVaultIds}
              />
            </div>
          )}
        </div>
        </div>
      </section>

      {/* Missing stages notice */}
      {agg.missingStages.length > 0 && (
        <div className="flex items-start gap-2.5 rounded-xl border border-amber-200 bg-amber-50/75 px-4 py-3 text-xs text-slate-800">
          <AlertTriangle className="mt-0.5 h-4 w-4 text-amber-700 shrink-0" />
          <p className="leading-relaxed">
            Một số giai đoạn hiện chưa tìm thấy cột/dữ liệu tương ứng trong Kho Tổng:{' '}
            <span className="font-semibold text-amber-900">
              {agg.missingStages.join(' · ')}
            </span>
            . Báo cáo vẫn chạy bình thường và sẽ ghi rõ dấu <span className="font-mono-num">—</span> (không tự bịa số liệu).
          </p>
        </div>
      )}

      {/* KPI Strip */}
      <section className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
        <div className="rounded-xl border border-slate-200 bg-white px-4 py-3.5 space-y-1">
          <p className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
            Đăng ký / Chỉ tiêu
          </p>
          <p className="font-mono-num text-xl font-bold text-slate-900">
            {formatLifecycleNumber(agg.totals.dangKy)}{' '}
            <span className="text-sm font-medium text-slate-400">
              / {formatLifecycleNumber(agg.totals.chiTieu)}
            </span>
          </p>
          <p className="text-[11px] text-slate-500 font-mono-num">
            {agg.totals.majorCount} chuyên ngành · {agg.totals.periodCount}{' '}
            {groupBy === 'cohort' ? 'khóa' : 'năm học'}
          </p>
        </div>

        <div className="rounded-xl border border-slate-200 bg-white px-4 py-3.5 space-y-1">
          <p className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
            Trúng tuyển / Nhập học
          </p>
          <p className="font-mono-num text-xl font-bold text-slate-900">
            {formatLifecycleNumber(agg.totals.trungTuyen)}{' '}
            <span className="text-sm font-medium text-slate-400">
              / {formatLifecycleNumber(agg.totals.nhapHoc)}
            </span>
          </p>
          <p className="text-[11px] text-slate-600 font-mono-num">
            Đạt CT: {formatLifecyclePct(agg.totals.tyLeDatChiTuyen)} · Nhập học:{' '}
            {formatLifecyclePct(agg.totals.tyLeNhapHoc)}
          </p>
        </div>

        <div className="rounded-xl border border-emerald-200 bg-emerald-50/40 px-4 py-3.5 space-y-1">
          <p className="text-[11px] font-semibold uppercase tracking-wide text-emerald-800">
            Bảo vệ đúng hạn
          </p>
          <p className="font-mono-num text-xl font-bold text-emerald-900">
            {formatLifecycleNumber(agg.totals.baoVeDungHan)}
          </p>
          <p className="text-[11px] text-emerald-800 font-mono-num">
            Tỷ lệ: {formatLifecyclePct(agg.totals.tyLeDungHan)}
          </p>
        </div>

        <div className="rounded-xl border border-amber-200 bg-amber-50/40 px-4 py-3.5 space-y-1">
          <p className="text-[11px] font-semibold uppercase tracking-wide text-amber-800">
            Trễ hạn / Không BV
          </p>
          <p className="font-mono-num text-xl font-bold text-amber-900">
            {formatLifecycleNumber(agg.totals.baoVeTreHan)}{' '}
            <span className="text-sm font-medium text-slate-400">
              / {formatLifecycleNumber(agg.totals.khongBaoVe)}
            </span>
          </p>
          <p className="text-[11px] text-amber-900 font-mono-num">
            Trễ: {formatLifecyclePct(agg.totals.tyLeTreHan)} · Không BV:{' '}
            {formatLifecyclePct(agg.totals.tyLeKhongBaoVe)}
          </p>
        </div>
      </section>

      {/* Funnel Visualization */}
      <section className="rounded-xl border border-slate-200 bg-white px-5 py-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <h2 className="text-xs font-semibold text-slate-900">
            Sơ đồ chuyển đổi toàn trình ({selectedMajor === '__ALL__' ? 'Tất cả chuyên ngành' : selectedMajor})
          </h2>
          {agg.anomalies.length > 0 && (
            <span className="text-[11px] font-medium text-amber-800 font-mono-num">
              {agg.anomalies.length} dòng chuyên ngành có cảnh báo điểm nghẽn
            </span>
          )}
        </div>
        <div className="grid grid-cols-1 gap-2 sm:grid-cols-2 lg:grid-cols-7">
          {funnelStages.map((st) => {
            const pctWidth = st.value !== null && st.value > 0 ? Math.max(8, Math.round((st.value / maxFunnel) * 100)) : 0;
            return (
              <div key={st.label} className="space-y-1 rounded-lg border border-slate-100 bg-slate-50/50 p-2.5">
                <span className="block text-[11px] text-slate-500 truncate">{st.label}</span>
                <span className="block font-mono-num text-sm font-bold text-slate-900">
                  {formatLifecycleNumber(st.value)}
                </span>
                <div className="h-1.5 w-full overflow-hidden rounded-full bg-slate-200/70">
                  <div className={`h-full rounded-full ${st.color}`} style={{ width: `${pctWidth}%` }} />
                </div>
              </div>
            );
          })}
        </div>
      </section>

      {/* Multi-Year / Multi-Cohort Visual Comparison */}
      {agg.periodSummaries.length > 1 && (() => {
        const periods = agg.periodSummaries;
        const periodLabel = groupBy === 'cohort' ? 'khóa tuyển sinh' : 'năm học';

        const series =
          compareChartMode === 'admissions'
            ? [
                { key: 'dangKy' as const, label: 'Đăng ký', color: 'bg-slate-400', dot: 'bg-slate-400' },
                { key: 'chiTieu' as const, label: 'Chỉ tiêu', color: 'bg-indigo-400', dot: 'bg-indigo-400' },
                { key: 'trungTuyen' as const, label: 'Trúng tuyển', color: 'bg-[var(--theme-primary)]', dot: 'bg-[var(--theme-primary)]' },
                { key: 'nhapHoc' as const, label: 'Nhập học', color: 'bg-sky-600', dot: 'bg-sky-600' },
              ]
            : compareChartMode === 'defense'
              ? [
                  { key: 'baoVeDungHan' as const, label: 'BV đúng hạn', color: 'bg-emerald-600', dot: 'bg-emerald-600' },
                  { key: 'baoVeTreHan' as const, label: 'BV trễ hạn', color: 'bg-amber-600', dot: 'bg-amber-600' },
                  { key: 'khongBaoVe' as const, label: 'Không BV / Nghỉ', color: 'bg-rose-600', dot: 'bg-rose-600' },
                ]
              : [
                  { key: 'tyLeDatChiTuyen' as const, label: '% Đạt chỉ tiêu', color: 'bg-[var(--theme-primary)]', dot: 'bg-[var(--theme-primary)]' },
                  { key: 'tyLeNhapHoc' as const, label: '% Nhập học', color: 'bg-sky-600', dot: 'bg-sky-600' },
                  { key: 'tyLeDungHan' as const, label: '% BV đúng hạn', color: 'bg-emerald-600', dot: 'bg-emerald-600' },
                ];

        const maxVal =
          compareChartMode === 'rates'
            ? Math.max(
                100,
                ...periods.flatMap((p) => series.map((s) => Number(p[s.key] ?? 0)))
              )
            : Math.max(
                1,
                ...periods.flatMap((p) => series.map((s) => Number(p[s.key] ?? 0)))
              );

        const renderDelta = (curr: number | null, prev: number | null, invert = false) => {
          if (curr === null || prev === null) return null;
          const diff = Math.round((curr - prev) * 10) / 10;
          if (diff === 0) {
            return <span className="ml-1 text-[10px] text-slate-400 font-mono-num">(=)</span>;
          }
          const isGood = invert ? diff < 0 : diff > 0;
          const sign = diff > 0 ? '+' : '';
          return (
            <span
              className={`ml-1 text-[10px] font-mono-num font-semibold ${
                isGood ? 'text-emerald-700' : 'text-amber-800'
              }`}
            >
              {sign}
              {diff.toLocaleString('vi-VN', { minimumFractionDigits: 1, maximumFractionDigits: 1 })}
              đ%
            </span>
          );
        };

        return (
          <section className="overflow-hidden rounded-xl border border-slate-200 bg-white">
            <div className="flex flex-col gap-2.5 border-b border-slate-100 px-5 py-3.5 sm:flex-row sm:items-center sm:justify-between">
              <div className="space-y-0.5">
                <h2 className="text-xs font-semibold text-slate-900">
                  So sánh trực quan giữa {periods.length} {periodLabel}
                </h2>
                <p className="text-[11px] text-slate-500">
                  Chênh lệch (đ% = điểm phần trăm) được tính tự động so với {periodLabel} liền trước.
                </p>
              </div>
              <div className="flex rounded-lg border border-slate-200 bg-slate-50 p-0.5 shrink-0 self-start">
                {(
                  [
                    { id: 'admissions', label: 'Tuyển sinh' },
                    { id: 'defense', label: 'Bảo vệ' },
                    { id: 'rates', label: 'Tỷ lệ %' },
                  ] as const
                ).map((tab) => (
                  <button
                    key={tab.id}
                    type="button"
                    onClick={() => setCompareChartMode(tab.id)}
                    className={`rounded-md px-3 py-1 text-xs font-semibold transition-colors whitespace-nowrap ${
                      compareChartMode === tab.id
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    {tab.label}
                  </button>
                ))}
              </div>
            </div>

            {/* Grouped Bar Chart */}
            <div className="px-5 py-4 space-y-3 border-b border-slate-100">
              <div className="flex flex-wrap items-center gap-4 text-[11px] text-slate-600">
                {series.map((s) => (
                  <span key={s.key} className="inline-flex items-center gap-1.5">
                    <span className={`h-2.5 w-2.5 rounded-xs ${s.dot}`} />
                    <span>{s.label}</span>
                  </span>
                ))}
              </div>

              <HorizontalScrollFrame scrollClassName="pb-1" label="Trượt xem biểu đồ">
                <div className="flex items-end gap-6 min-w-max h-44 pt-5 border-b border-slate-200 px-2">
                  {periods.map((p) => (
                    <div key={p.period} className="flex flex-col items-center gap-1.5">
                      <div className="flex items-end gap-1.5 h-32">
                        {series.map((s) => {
                          const rawVal = p[s.key];
                          const numVal = rawVal !== null && Number.isFinite(rawVal) ? rawVal : 0;
                          const heightPct =
                            rawVal !== null && numVal > 0
                              ? Math.max(4, Math.round((numVal / maxVal) * 100))
                              : 0;
                          const displayText =
                            compareChartMode === 'rates'
                              ? formatLifecyclePct(rawVal)
                              : formatLifecycleNumber(rawVal);
                          return (
                            <div
                              key={s.key}
                              className="flex flex-col items-center justify-end h-full w-8 sm:w-9"
                              title={`${p.period} · ${s.label}: ${displayText}`}
                            >
                              {rawVal !== null && (
                                <span className="mb-1 text-[9px] font-mono-num text-slate-500 whitespace-nowrap">
                                  {compareChartMode === 'rates'
                                    ? `${Math.round(numVal)}%`
                                    : formatLifecycleNumber(rawVal)}
                                </span>
                              )}
                              <div
                                className={`w-full rounded-t-xs transition-all duration-300 ${
                                  rawVal !== null && numVal > 0 ? s.color : 'bg-slate-100 h-1'
                                }`}
                                style={{ height: rawVal !== null && numVal > 0 ? `${heightPct}%` : '2px' }}
                              />
                            </div>
                          );
                        })}
                      </div>
                      <span className="text-[11px] font-semibold font-mono-num text-slate-800 whitespace-nowrap">
                        {p.period}
                      </span>
                    </div>
                  ))}
                </div>
              </HorizontalScrollFrame>
            </div>

            {/* Compact Delta Comparison Table */}
            <HorizontalScrollFrame>
              <table className="w-full border-collapse text-xs">
                <thead className="bg-slate-50 text-[11px] font-semibold text-slate-600">
                  <tr className="border-b border-slate-200">
                    <th className="px-4 py-2 text-left whitespace-nowrap">
                      {groupBy === 'cohort' ? 'Khóa tuyển sinh' : 'Năm học'}
                    </th>
                    <th className="px-2 py-2 text-right whitespace-nowrap">Số ngành</th>
                    <th className="px-2 py-2 text-right whitespace-nowrap">Đăng ký</th>
                    <th className="px-2 py-2 text-right whitespace-nowrap">Chỉ tiêu</th>
                    <th className="px-2 py-2 text-right whitespace-nowrap">Trúng tuyển</th>
                    <th className="px-2 py-2 text-right whitespace-nowrap">% Đạt CT</th>
                    <th className="px-2 py-2 text-right whitespace-nowrap">Nhập học</th>
                    <th className="px-2 py-2 text-right whitespace-nowrap">% Nhập học</th>
                    <th className="px-2 py-2 text-right whitespace-nowrap">BV đúng hạn</th>
                    <th className="px-2 py-2 text-right whitespace-nowrap">BV trễ hạn</th>
                    <th className="px-2 py-2 text-right whitespace-nowrap">Không BV</th>
                    <th className="px-3 py-2 text-right whitespace-nowrap">% Đúng hạn</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {periods.map((p, idx) => {
                    const prev = idx > 0 ? periods[idx - 1] : null;
                    return (
                      <tr key={p.period} className="hover:bg-slate-50/70">
                        <td className="px-4 py-2 font-semibold font-mono-num text-slate-900 whitespace-nowrap">
                          {p.period}
                        </td>
                        <td className="px-2 py-2 text-right font-mono-num text-slate-600">
                          {p.majorCount}
                        </td>
                        <td className="px-2 py-2 text-right font-mono-num">
                          {formatLifecycleNumber(p.dangKy)}
                        </td>
                        <td className="px-2 py-2 text-right font-mono-num">
                          {formatLifecycleNumber(p.chiTieu)}
                        </td>
                        <td className="px-2 py-2 text-right font-mono-num">
                          {formatLifecycleNumber(p.trungTuyen)}
                        </td>
                        <td className="px-2 py-2 text-right font-mono-num whitespace-nowrap">
                          {formatLifecyclePct(p.tyLeDatChiTuyen)}
                          {prev && renderDelta(p.tyLeDatChiTuyen, prev.tyLeDatChiTuyen)}
                        </td>
                        <td className="px-2 py-2 text-right font-mono-num">
                          {formatLifecycleNumber(p.nhapHoc)}
                        </td>
                        <td className="px-2 py-2 text-right font-mono-num whitespace-nowrap">
                          {formatLifecyclePct(p.tyLeNhapHoc)}
                          {prev && renderDelta(p.tyLeNhapHoc, prev.tyLeNhapHoc)}
                        </td>
                        <td className="px-2 py-2 text-right font-mono-num text-emerald-800">
                          {formatLifecycleNumber(p.baoVeDungHan)}
                        </td>
                        <td className="px-2 py-2 text-right font-mono-num text-amber-800 whitespace-nowrap">
                          {formatLifecycleNumber(p.baoVeTreHan)}
                          {prev && renderDelta(p.tyLeTreHan, prev.tyLeTreHan, true)}
                        </td>
                        <td className="px-2 py-2 text-right font-mono-num text-rose-800 whitespace-nowrap">
                          {formatLifecycleNumber(p.khongBaoVe)}
                          {prev && renderDelta(p.tyLeKhongBaoVe, prev.tyLeKhongBaoVe, true)}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num font-semibold text-emerald-900 whitespace-nowrap">
                          {formatLifecyclePct(p.tyLeDungHan)}
                          {prev && renderDelta(p.tyLeDungHan, prev.tyLeDungHan)}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </HorizontalScrollFrame>
          </section>
        );
      })()}

      {/* Preview Table */}
      <section className="overflow-hidden rounded-xl border border-slate-200 bg-white">
        <div className="flex flex-col gap-2 border-b border-slate-100 px-4 py-3 sm:flex-row sm:items-center sm:justify-between">
          <h2 className="text-xs font-semibold text-slate-900">
            Bảng số liệu ghép tự động ({visibleRows.length} dòng)
          </h2>
          <div className="relative w-full sm:w-64">
            <Search className="pointer-events-none absolute left-2.5 top-2 h-3.5 w-3.5 text-slate-400" />
            <input
              type="text"
              value={tableSearch}
              onChange={(e) => setTableSearch(e.target.value)}
              placeholder="Tìm chuyên ngành, năm, khóa..."
              className="w-full rounded-lg border border-slate-200 bg-slate-50 py-1.5 pl-8 pr-3 text-xs text-slate-900 focus:border-[var(--theme-primary)] focus:bg-white focus:outline-none"
            />
          </div>
        </div>

        {visibleRows.length === 0 ? (
          <div className="px-6 py-10 text-center text-xs text-slate-500">
            Không tìm thấy dòng chuyên ngành phù hợp với bộ lọc hiện tại.
          </div>
        ) : (
          <HorizontalScrollFrame scrollClassName="max-h-[420px]">
            <table className="w-full border-collapse text-xs">
              <thead className="sticky top-0 z-10 bg-slate-50 text-[11px] font-semibold text-slate-600">
                <tr className="border-b border-slate-200">
                  <th className="px-3 py-2.5 text-left whitespace-nowrap">Chuyên ngành</th>
                  <th className="px-2 py-2.5 text-center whitespace-nowrap">Bậc</th>
                  <th className="px-2 py-2.5 text-center whitespace-nowrap">
                    {groupBy === 'cohort' ? 'Khóa' : 'Năm học'}
                  </th>
                  <th className="px-2 py-2.5 text-right whitespace-nowrap">ĐK</th>
                  <th className="px-2 py-2.5 text-right whitespace-nowrap">CT</th>
                  <th className="px-2 py-2.5 text-right whitespace-nowrap">TT</th>
                  <th className="px-2 py-2.5 text-right whitespace-nowrap">% Đạt CT</th>
                  <th className="px-2 py-2.5 text-right whitespace-nowrap">NH</th>
                  <th className="px-2 py-2.5 text-right whitespace-nowrap">% NH</th>
                  <th className="px-2 py-2.5 text-right whitespace-nowrap">Đúng hạn</th>
                  <th className="px-2 py-2.5 text-right whitespace-nowrap">Trễ hạn</th>
                  <th className="px-2 py-2.5 text-right whitespace-nowrap">Không BV</th>
                  <th className="px-3 py-2.5 text-left whitespace-nowrap">Ghi chú</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {visibleRows.map((r) => (
                  <tr key={r.key} className="hover:bg-slate-50/70">
                    <td className="px-3 py-2 font-medium text-slate-900 min-w-[180px]">{r.major}</td>
                    <td className="px-2 py-2 text-center text-slate-600 whitespace-nowrap">{r.degree}</td>
                    <td className="px-2 py-2 text-center font-mono-num text-slate-700 whitespace-nowrap">
                      {r.period}
                    </td>
                    <td className="px-2 py-2 text-right font-mono-num">{formatLifecycleNumber(r.dangKy)}</td>
                    <td className="px-2 py-2 text-right font-mono-num">{formatLifecycleNumber(r.chiTieu)}</td>
                    <td className="px-2 py-2 text-right font-mono-num">{formatLifecycleNumber(r.trungTuyen)}</td>
                    <td
                      className={`px-2 py-2 text-right font-mono-num ${
                        r.tyLeDatChiTuyen !== null && r.tyLeDatChiTuyen < 70
                          ? 'bg-amber-50 font-semibold text-amber-800'
                          : 'text-slate-700'
                      }`}
                    >
                      {formatLifecyclePct(r.tyLeDatChiTuyen)}
                    </td>
                    <td className="px-2 py-2 text-right font-mono-num">{formatLifecycleNumber(r.nhapHoc)}</td>
                    <td
                      className={`px-2 py-2 text-right font-mono-num ${
                        r.tyLeNhapHoc !== null && r.tyLeNhapHoc < 75
                          ? 'bg-amber-50 font-semibold text-amber-800'
                          : 'text-slate-700'
                      }`}
                    >
                      {formatLifecyclePct(r.tyLeNhapHoc)}
                    </td>
                    <td className="px-2 py-2 text-right font-mono-num text-emerald-800">
                      {formatLifecycleNumber(r.baoVeDungHan)}
                    </td>
                    <td
                      className={`px-2 py-2 text-right font-mono-num ${
                        r.tyLeTreHan !== null && r.tyLeTreHan >= 25
                          ? 'bg-amber-50 font-semibold text-amber-800'
                          : 'text-slate-700'
                      }`}
                    >
                      {formatLifecycleNumber(r.baoVeTreHan)}
                    </td>
                    <td
                      className={`px-2 py-2 text-right font-mono-num ${
                        r.tyLeKhongBaoVe !== null && r.tyLeKhongBaoVe >= 15
                          ? 'bg-rose-50 font-semibold text-rose-800'
                          : 'text-slate-700'
                      }`}
                    >
                      {formatLifecycleNumber(r.khongBaoVe)}
                    </td>
                    <td className="px-3 py-2 text-[11px] text-amber-900 min-w-[160px]">
                      {r.flags.length > 0 ? r.flags.join(' · ') : '—'}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </HorizontalScrollFrame>
        )}
      </section>

      {/* Action Footer */}
      <section className="rounded-xl border border-slate-300 bg-slate-50/90 p-5 space-y-3">
        <div className="space-y-1.5">
          <label className="block text-xs font-semibold text-slate-800">
            Ghi chú định hướng thêm cho AI khi viết nhận xét &amp; điểm nhấn năm sau (không bắt buộc)
          </label>
          <input
            type="text"
            value={extraGuidance}
            onChange={(e) => setExtraGuidance(e.target.value)}
            placeholder="Ví dụ: Tập trung phân tích nguyên nhân trễ hạn ở nhóm ngành sư phạm và đề xuất chỉ tiêu khóa tới..."
            className="w-full rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
          />
        </div>

        {errorMsg && (
          <div className="rounded-lg border border-rose-200 bg-rose-50 px-3.5 py-2 text-xs text-rose-800">
            {errorMsg}
          </div>
        )}

        <div className="flex flex-col gap-2.5 sm:flex-row sm:items-center sm:justify-between">
          <p className="text-[11px] text-slate-500">
            AI chỉ đọc bảng tổng hợp đã tính sẵn (không phải hàng nghìn dòng thô), nên tốc độ nhanh và rất ổn định kể cả khi có nhiều chuyên ngành.
          </p>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              disabled={agg.rows.length === 0 || isGeneratingAi}
              onClick={handleExportTableOnly}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-4 py-2.5 text-xs font-semibold text-slate-800 hover:bg-slate-50 disabled:opacity-60 whitespace-nowrap shrink-0"
            >
              <FileSpreadsheet className="h-4 w-4 text-emerald-700" />
              <span>Lưu &amp; mở bảng ngay</span>
            </button>
            <button
              type="button"
              disabled={agg.rows.length === 0 || isGeneratingAi}
              onClick={() => void handleGenerateWithAi()}
              className="inline-flex items-center gap-2 rounded-lg bg-[var(--theme-primary)] px-5 py-2.5 text-xs font-semibold text-white hover:bg-[var(--theme-primary-hover)] disabled:opacity-60 whitespace-nowrap shrink-0"
            >
              {isGeneratingAi ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  <span>Đang viết nhận xét toàn trình...</span>
                </>
              ) : (
                <>
                  <Sparkles className="h-4 w-4" />
                  <span>Tạo Báo cáo Toàn trình &amp; Nhận xét AI</span>
                </>
              )}
            </button>
          </div>
        </div>
      </section>
    </div>
  );
};
