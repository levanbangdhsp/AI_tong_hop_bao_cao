import React, { useMemo, useRef, useState } from 'react';
import {
  CheckSquare,
  ChevronDown,
  ChevronUp,
  Database,
  Download,
  Eye,
  FilePlus2,
  FileSpreadsheet,
  FileText,
  FolderUp,
  Highlighter,
  Layers,
  Loader2,
  Play,
  Search,
  Sparkles,
  Square,
  Trash2,
  UploadCloud,
  X,
} from 'lucide-react';
import { HorizontalScrollFrame } from './HorizontalScrollFrame';

function renderHighlightedText(text: string, keyword: string): React.ReactNode {
  const q = keyword.trim();
  if (!q) return text;
  const escaped = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const parts = text.split(new RegExp(`(${escaped})`, 'gi'));
  return (
    <>
      {parts.map((part, i) =>
        part.toLowerCase() === q.toLowerCase() ? (
          <mark key={i} className="bg-amber-200 text-amber-950 px-1 py-0.5 rounded font-bold">
            {part}
          </mark>
        ) : (
          part
        )
      )}
    </>
  );
}
import {
  MASTER_DOMAINS,
  type MasterDatasetRecord,
  type MasterDomain,
  type ReportColumn,
  type ReportRow,
  type ReportType,
  type SavedReportTemplate,
  type SynthesizeRequestMeta,
} from '../types/report';
import {
  formatVietnameseDateTime,
  sheetMatchesDomainsOrText,
  splitTableIntoDomainDatasets,
} from '../utils/storage';
import { exportVaultDatasetsToExcel } from '../utils/exporters';
import { loadLibraryTemplateAsFile } from '../utils/templateStore';
import {
  isSessionOrNetworkMessage,
  parseJsonApiResponse,
  throwFriendlyFetchError,
  warmUpSession,
} from '../utils/apiSession';
import { GoogleSheetsImportModal } from './GoogleSheetsImportModal';
import { SessionRecoveryButtons } from './SessionRecoveryButtons';
import { VaultDatasetPicker } from './VaultDatasetPicker';
import { useResizableColumns } from '../utils/useResizableColumns';

interface VaultDatasetExpandedTableProps {
  item: MasterDatasetRecord;
}

const VaultDatasetExpandedTable: React.FC<VaultDatasetExpandedTableProps> = ({ item }) => {
  const [compactLines, setCompactLines] = useState(false);
  const {
    tableRef,
    colWidths,
    hasCustomWidths,
    startResize,
    applyCompactPreset,
    resetWidths,
    getTotalTableWidth,
  } = useResizableColumns(`vault_ds_${item.id}`);

  const orderedKeys = item.columns.map((c) => c.id);
  const totalWidth = getTotalTableWidth(orderedKeys, 120);

  return (
    <div className="border-t border-slate-100 bg-slate-50/40">
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 bg-white px-4 py-2 text-[11px] text-slate-600">
        <span>
          Kéo vạch ở mép phải tiêu đề cột để thu nhỏ hoặc mở rộng từng cột ({item.columns.length} cột)
        </span>
        <div className="flex flex-wrap items-center gap-1.5">
          <button
            type="button"
            onClick={() => setCompactLines((v) => !v)}
            className={`rounded border px-2 py-0.5 font-medium transition-colors ${
              compactLines
                ? 'border-[var(--theme-primary)] bg-[var(--theme-primary-soft)] text-[var(--theme-primary-text)]'
                : 'border-slate-200 bg-slate-50 text-slate-700 hover:bg-slate-100'
            }`}
            title="Thu gọn nội dung mỗi ô trên 1 dòng để nhìn được nhiều dòng hơn"
          >
            {compactLines ? 'Đang gọn 1 dòng' : 'Gọn 1 dòng'}
          </button>
          <button
            type="button"
            onClick={() =>
              applyCompactPreset(
                item.columns.map((c) => ({
                  key: c.id,
                  label: c.label,
                  isNumeric: c.isNumeric,
                }))
              )
            }
            className="rounded border border-slate-200 bg-slate-50 px-2 py-0.5 font-medium text-slate-700 hover:bg-slate-100"
            title="Thu nhỏ tất cả các cột để xem được nhiều cột cùng lúc"
          >
            Thu gọn cột
          </button>
          {hasCustomWidths && (
            <button
              type="button"
              onClick={resetWidths}
              className="rounded border border-slate-200 bg-white px-2 py-0.5 font-medium text-slate-600 hover:bg-slate-100"
            >
              Mặc định
            </button>
          )}
        </div>
      </div>

      <HorizontalScrollFrame scrollClassName="max-h-96 bg-white">
        <table
          ref={tableRef}
          style={totalWidth ? { tableLayout: 'fixed', width: `${totalWidth}px` } : undefined}
          className={`${totalWidth ? '' : 'w-full'} border-collapse text-left text-xs`}
        >
          {hasCustomWidths && (
            <colgroup>
              {item.columns.map((c) => (
                <col
                  key={c.id}
                  style={colWidths[c.id] ? { width: `${colWidths[c.id]}px` } : undefined}
                />
              ))}
            </colgroup>
          )}
          <thead className="bg-slate-50 text-slate-700 sticky top-0 z-10">
            <tr>
              {item.columns.map((c) => (
                <th
                  key={c.id}
                  data-col-key={c.id}
                  className={`relative select-none border-b border-r border-slate-200 px-3 py-2 font-semibold ${
                    c.isNumeric ? 'text-right' : 'text-left'
                  }`}
                >
                  <div className={compactLines || hasCustomWidths ? 'truncate pr-1.5' : 'pr-1.5'}>
                    {c.label}
                  </div>
                  <div
                    role="separator"
                    aria-orientation="vertical"
                    title="Kéo trái/phải để đổi độ rộng cột"
                    onPointerDown={(e) => startResize(c.id, e)}
                    className="group/resizer absolute right-0 top-0 bottom-0 z-20 flex w-2.5 cursor-col-resize items-center justify-center touch-none hover:bg-[var(--theme-primary)]/15"
                  >
                    <span className="h-4 w-[2px] rounded-full bg-slate-300 transition-all group-hover/resizer:h-6 group-hover/resizer:bg-[var(--theme-primary)]" />
                  </div>
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {item.rows.map((r) => (
              <tr key={r.id} className="border-b border-slate-100 last:border-b-0 hover:bg-slate-50/70">
                {item.columns.map((c) => {
                  const val = r.cells[c.id]?.value || '—';
                  return (
                    <td
                      key={c.id}
                      title={val}
                      className={`border-r border-slate-100 px-3 py-1.5 align-top ${
                        c.isNumeric ? 'font-mono-num text-right' : ''
                      } ${
                        compactLines
                          ? 'truncate'
                          : hasCustomWidths
                            ? 'break-words'
                            : ''
                      }`}
                    >
                      {val}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </HorizontalScrollFrame>
    </div>
  );
};

const DOMAIN_TEXT_COLOR: Record<MasterDomain, string> = {
  'Tuyển sinh': 'text-blue-700',
  'Quy mô đào tạo': 'text-indigo-700',
  'Đào tạo': 'text-teal-700',
  'Bảo vệ': 'text-amber-700',
  'Nghỉ học': 'text-rose-700',
  'Tốt nghiệp': 'text-emerald-700',
};

const REPORT_TYPE_OPTIONS: ReportType[] = [
  'Báo cáo Tổng kết năm học',
  'Báo cáo Tuyển sinh SĐH',
  'Báo cáo Tiến độ Luận văn/Đề án tốt nghiệp',
  'Báo cáo Khảo sát người học',
  'Báo cáo Kiểm định chất lượng',
  'Tùy chỉnh',
];

function formatBytes(bytes: number): string {
  if (!bytes || bytes < 1024) return `${bytes || 0} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

interface MasterVaultViewProps {
  vaultItems: MasterDatasetRecord[];
  savedTemplates?: SavedReportTemplate[];
  onDeleteVaultItem: (id: string) => void;
  onAddVaultItems?: (items: MasterDatasetRecord[], noticeText?: string) => void;
  onAddSavedTemplates?: (
    entries: Array<{ meta: SavedReportTemplate; file: File }>
  ) => Promise<void>;
  onDeleteSavedTemplate?: (id: string) => void;
  onUseSavedTemplateInCreate?: (templateId: string) => void;
  onSynthesizeMasterReport: (params: {
    meta: SynthesizeRequestMeta;
    templateFile: File | null;
    sourceFiles: File[];
  }) => Promise<void>;
  isSynthesizing: boolean;
  progressMessage?: string | null;
  errorMessage: string | null;
  onGoCreateNew: () => void;
  onOpenLifecycle?: () => void;
}

export const MasterVaultView: React.FC<MasterVaultViewProps> = ({
  vaultItems,
  savedTemplates = [],
  onDeleteVaultItem,
  onAddVaultItems,
  onAddSavedTemplates,
  onDeleteSavedTemplate,
  onUseSavedTemplateInCreate,
  onSynthesizeMasterReport,
  isSynthesizing,
  progressMessage,
  errorMessage,
  onGoCreateNew,
  onOpenLifecycle,
}) => {
  const [vaultSection, setVaultSection] = useState<'datasets' | 'templates'>('datasets');
  const [activeDomain, setActiveDomain] = useState<'Tất cả' | MasterDomain>('Tất cả');
  const [vaultSearch, setVaultSearch] = useState('');
  const [activeTemplateCategory, setActiveTemplateCategory] = useState<'Tất cả' | ReportType>(
    'Tất cả'
  );
  const [selectedIds, setSelectedIds] = useState<string[]>(() =>
    vaultItems.map((v) => v.id)
  );
  const [expandedId, setExpandedId] = useState<string | null>(null);
  const [extraFiles, setExtraFiles] = useState<File[]>([]);
  const [academicYear, setAcademicYear] = useState('2026-2027');
  const [reportType, setReportType] = useState<ReportType>('Báo cáo Tổng kết năm học');
  const [reportTitle, setReportTitle] = useState('');
  const [instructions, setInstructions] = useState('');
  const [generateNarrativeReport, setGenerateNarrativeReport] = useState(false);
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [previewingTemplate, setPreviewingTemplate] = useState<SavedReportTemplate | null>(null);
  const [templatePreviewContent, setTemplatePreviewContent] = useState<{
    kind: 'docx' | 'xlsx' | 'text';
    fileName?: string;
    html?: string;
    rawText?: string;
    sheets?: Array<{ name: string; headers: string[]; rows: string[][] }>;
    text?: string;
  } | null>(null);
  const [isLoadingTemplateContent, setIsLoadingTemplateContent] = useState(false);
  const [templateContentError, setTemplateContentError] = useState<string | null>(null);
  const [templateSearchHighlight, setTemplateSearchHighlight] = useState('');
  const [activeExcelPreviewSheet, setActiveExcelPreviewSheet] = useState(0);
  const {
    tableRef: tplPreviewTableRef,
    colWidths: tplPreviewColWidths,
    hasCustomWidths: hasTplPreviewCustomWidths,
    startResize: startTplPreviewResize,
    applyCompactPreset: applyTplPreviewCompact,
    resetWidths: resetTplPreviewWidths,
    getTotalTableWidth: getTplPreviewTotalWidth,
  } = useResizableColumns(
    `tpl_preview_${previewingTemplate?.id || 'none'}_${activeExcelPreviewSheet}`
  );

  // Optional multi-tab Excel / saved report template attachment for Master Synthesis
  const [vaultTemplateFile, setVaultTemplateFile] = useState<File | null>(null);
  const [selectedSavedTemplateId, setSelectedSavedTemplateId] = useState<string>('');
  const [vaultTemplateSheets, setVaultTemplateSheets] = useState<
    Array<{ sheetName: string; rowCount: number; emptyColCount: number }>
  >([]);
  const [selectedVaultTemplateSheets, setSelectedVaultTemplateSheets] = useState<string[]>([]);
  const [isInspectingTemplate, setIsInspectingTemplate] = useState(false);
  const [vaultInspectError, setVaultInspectError] = useState<string | null>(null);
  const [strictTemplateMode, setStrictTemplateMode] = useState(true);
  const templateInputRef = useRef<HTMLInputElement | null>(null);

  // Direct quick-import into Vault by topic/column & Google Sheets
  const [showQuickImport, setShowQuickImport] = useState(false);
  const [showGoogleSheetsModal, setShowGoogleSheetsModal] = useState(false);
  const [sheetsImportNotice, setSheetsImportNotice] = useState<string | null>(null);
  const [quickImportYear, setQuickImportYear] = useState('2025-2026');
  const [quickImportDomain, setQuickImportDomain] = useState<MasterDomain | 'auto'>('auto');
  const [isImportingVaultFile, setIsImportingVaultFile] = useState(false);
  const [quickImportError, setQuickImportError] = useState<string | null>(null);
  const quickImportInputRef = useRef<HTMLInputElement | null>(null);

  // Quick-upload Report Templates into Library
  const [showTemplateUpload, setShowTemplateUpload] = useState(false);
  const [uploadTemplateCategory, setUploadTemplateCategory] = useState<ReportType>(
    'Báo cáo Tổng kết năm học'
  );
  const [uploadTemplateNotes, setUploadTemplateNotes] = useState('');
  const [isSavingTemplateFiles, setIsSavingTemplateFiles] = useState(false);
  const [templateUploadError, setTemplateUploadError] = useState<string | null>(null);
  const templateLibraryInputRef = useRef<HTMLInputElement | null>(null);

  const countsByDomain = useMemo(() => {
    const map: Record<string, number> = { 'Tất cả': vaultItems.length };
    for (const d of MASTER_DOMAINS) map[d] = 0;
    for (const item of vaultItems) {
      map[item.domain] = (map[item.domain] || 0) + 1;
    }
    return map;
  }, [vaultItems]);

  const visibleItems = useMemo(() => {
    const q = vaultSearch.trim().toLowerCase();
    return vaultItems
      .filter((item) => {
        if (activeDomain !== 'Tất cả' && item.domain !== activeDomain) return false;
        if (q) {
          return (
            item.title.toLowerCase().includes(q) ||
            item.domain.toLowerCase().includes(q) ||
            item.academicYear.toLowerCase().includes(q)
          );
        }
        return true;
      })
      .sort((a, b) => new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime());
  }, [vaultItems, activeDomain, vaultSearch]);

  const visibleSavedTemplates = useMemo(() => {
    return savedTemplates
      .filter(
        (tpl) =>
          activeTemplateCategory === 'Tất cả' || tpl.category === activeTemplateCategory
      )
      .sort((a, b) => new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime());
  }, [savedTemplates, activeTemplateCategory]);

  const computeMatchedTemplateSheets = (
    sheets: Array<{ sheetName: string; rowCount: number; emptyColCount: number }>,
    ids: string[],
    files: File[]
  ): string[] => {
    const chosenVault = vaultItems.filter((v) => ids.includes(v.id));
    const domains = Array.from(new Set(chosenVault.map((v) => v.domain)));
    const hints = [
      ...chosenVault.map((v) => v.title),
      ...files.map((f) => f.name),
    ].join(' ');
    const matched = sheets
      .filter((s) => s.rowCount > 0 && sheetMatchesDomainsOrText(s.sheetName, domains, hints))
      .map((s) => s.sheetName);
    return matched;
  };

  const syncMatchedTemplateSheets = (nextIds: string[], nextFiles: File[]) => {
    if (vaultTemplateSheets.length <= 1) return;
    const matched = computeMatchedTemplateSheets(vaultTemplateSheets, nextIds, nextFiles);
    if (matched.length > 0) {
      setSelectedVaultTemplateSheets(matched);
    }
  };

  const applyVaultTemplateSheetOptions = (
    sheets: Array<{ sheetName: string; rowCount: number; emptyColCount: number }>
  ) => {
    setVaultTemplateSheets(sheets);
    if (sheets.length === 1) {
      setSelectedVaultTemplateSheets([sheets[0].sheetName]);
    } else {
      const matched = computeMatchedTemplateSheets(sheets, selectedIds, extraFiles);
      setSelectedVaultTemplateSheets(
        matched.length > 0
          ? matched
          : sheets.filter((s) => s.rowCount > 0).map((s) => s.sheetName)
      );
    }
  };

  const handleSelectVaultTemplateFile = async (
    file: File | null,
    fallbackSheetNames?: string[]
  ) => {
    setVaultInspectError(null);
    setVaultTemplateFile(file);
    setVaultTemplateSheets([]);
    setSelectedVaultTemplateSheets([]);
    if (!file || !/\.xlsx?$/i.test(file.name)) return;

    if (/\.xls$/i.test(file.name)) {
      setVaultInspectError(
        'File Excel định dạng cũ (.xls) không đọc được danh sách sheet tự động. Thầy vui lòng mở bằng Excel rồi Save As thành .xlsx để chọn các sheet.'
      );
      return;
    }

    const useFallback = () => {
      if (fallbackSheetNames && fallbackSheetNames.length > 0) {
        applyVaultTemplateSheetOptions(
          fallbackSheetNames.map((sheetName) => ({
            sheetName,
            rowCount: 1,
            emptyColCount: 1,
          }))
        );
        return true;
      }
      return false;
    };

    setIsInspectingTemplate(true);
    try {
      await warmUpSession(true);
      const fd = new FormData();
      fd.append('templateFile', file);
      const res = await fetch('/api/inspect-template', {
        method: 'POST',
        body: fd,
        credentials: 'same-origin',
        redirect: 'manual',
      });
      if (res.type === 'opaqueredirect' || res.status === 0) {
        if (!useFallback()) {
          setVaultInspectError('Phiên kết nối vừa làm mới khi đọc danh sách tab. Thầy bấm "Thử đọc lại" để hiện các sheet.');
        }
        return;
      }
      const contentType = (res.headers.get('content-type') || '').toLowerCase();
      if (!contentType.includes('application/json')) {
        if (!useFallback()) {
          setVaultInspectError('Chưa đọc được danh sách tab từ máy chủ. Thầy bấm "Thử đọc lại" giúp con nhé.');
        }
        return;
      }
      const data = (await res.json()) as {
        isExcel?: boolean;
        error?: string;
        sheets?: Array<{ sheetName: string; rowCount: number; emptyColCount: number }>;
      };
      if (!res.ok) {
        if (!useFallback()) {
          setVaultInspectError(data.error || 'Không đọc được danh sách sheet của file Excel này.');
        }
        return;
      }
      if (data.isExcel && Array.isArray(data.sheets) && data.sheets.length > 0) {
        applyVaultTemplateSheetOptions(data.sheets);
      } else if (!useFallback()) {
        setVaultInspectError('Không tìm thấy sheet nào có bảng dữ liệu trong file Excel này.');
      }
    } catch {
      if (!useFallback()) {
        setVaultInspectError('Kết nối gián đoạn khi đọc danh sách tab. Thầy bấm "Thử đọc lại" giúp con.');
      }
    } finally {
      setIsInspectingTemplate(false);
    }
  };

  const toggleSelect = (id: string) => {
    const nextIds = selectedIds.includes(id)
      ? selectedIds.filter((x) => x !== id)
      : [...selectedIds, id];
    setSelectedIds(nextIds);
    syncMatchedTemplateSheets(nextIds, extraFiles);
  };

  const selectAllVisible = () => {
    const ids = visibleItems.map((i) => i.id);
    const nextIds = Array.from(new Set([...selectedIds, ...ids]));
    setSelectedIds(nextIds);
    syncMatchedTemplateSheets(nextIds, extraFiles);
  };

  const clearSelection = () => setSelectedIds([]);

  const handleApplySavedTemplateToSynthesis = async (tplId: string) => {
    setSelectedSavedTemplateId(tplId);
    if (!tplId) {
      await handleSelectVaultTemplateFile(null);
      return;
    }
    const meta = savedTemplates.find((t) => t.id === tplId);
    const file = await loadLibraryTemplateAsFile(tplId);
    if (!file) {
      setTemplateUploadError(
        'Không tìm thấy tệp nhị phân của mẫu báo cáo này trên máy hiện tại (có thể tệp gốc quá lớn khi đồng bộ từ máy khác). Cô/Thầy vui lòng nạp lại file mẫu này.'
      );
      return;
    }
    setTemplateUploadError(null);
    if (meta) {
      setReportType(meta.category);
    }
    setVaultSection('datasets');
    await handleSelectVaultTemplateFile(file, meta?.sheetNames);
  };

  const handleDownloadSavedTemplate = async (tpl: SavedReportTemplate) => {
    const file = await loadLibraryTemplateAsFile(tpl.id);
    if (!file) {
      setTemplateUploadError(
        `Không tìm thấy dữ liệu tệp "${tpl.fileName}" trên máy hiện tại để tải về.`
      );
      return;
    }
    const url = URL.createObjectURL(file);
    const a = document.createElement('a');
    a.href = url;
    a.download = tpl.fileName;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const handleOpenTemplatePreview = async (tpl: SavedReportTemplate) => {
    if (previewingTemplate?.id === tpl.id) {
      setPreviewingTemplate(null);
      setTemplatePreviewContent(null);
      return;
    }
    setPreviewingTemplate(tpl);
    setTemplatePreviewContent(null);
    setTemplateContentError(null);
    setIsLoadingTemplateContent(true);
    setTemplateSearchHighlight('');
    setActiveExcelPreviewSheet(0);

    try {
      await warmUpSession(false);
      const file = await loadLibraryTemplateAsFile(tpl.id);
      if (!file) {
        throw new Error(
          'Không tìm thấy file nhị phân của mẫu báo cáo này trên máy hiện tại (có thể tệp quá lớn khi đồng bộ từ máy khác). Cô/Thầy vui lòng nạp lại file.'
        );
      }
      const fd = new FormData();
      fd.append('templateFile', file);
      const res = await fetch('/api/read-template-content', {
        method: 'POST',
        body: fd,
        credentials: 'same-origin',
      });
      if (!res.ok) {
        const errJson = (await res.json().catch(() => ({}))) as { error?: string };
        throw new Error(errJson.error || `HTTP ${res.status}: Không thể đọc nội dung file mẫu.`);
      }
      const data = (await res.json()) as {
        kind: 'docx' | 'xlsx' | 'text';
        fileName?: string;
        html?: string;
        rawText?: string;
        sheets?: Array<{ name: string; headers: string[]; rows: string[][] }>;
        text?: string;
      };
      setTemplatePreviewContent(data);
    } catch (err) {
      setTemplateContentError(
        err instanceof Error ? err.message : 'Không thể đọc nội dung file mẫu.'
      );
    } finally {
      setIsLoadingTemplateContent(false);
    }
  };

  const highlightedDocxHtml = useMemo(() => {
    if (!templatePreviewContent?.html) return '';
    const raw = templatePreviewContent.html;
    const q = templateSearchHighlight.trim();
    if (!q) return raw;
    const escaped = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(`(?![^<]*>)(${escaped})`, 'gi');
    return raw.replace(
      regex,
      '<mark class="bg-amber-200 text-amber-950 font-bold px-1 py-0.5 rounded shadow-xs">$1</mark>'
    );
  }, [templatePreviewContent?.html, templateSearchHighlight]);

  const matchCount = useMemo(() => {
    const q = templateSearchHighlight.trim();
    if (!q) return 0;
    const escaped = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(escaped, 'gi');
    if (templatePreviewContent?.rawText) {
      const m = templatePreviewContent.rawText.match(regex);
      return m ? m.length : 0;
    }
    if (templatePreviewContent?.text) {
      const m = templatePreviewContent.text.match(regex);
      return m ? m.length : 0;
    }
    if (templatePreviewContent?.sheets) {
      let count = 0;
      for (const s of templatePreviewContent.sheets) {
        for (const h of s.headers) {
          const m = h.match(regex);
          if (m) count += m.length;
        }
        for (const r of s.rows) {
          for (const cell of r) {
            const m = cell.match(regex);
            if (m) count += m.length;
          }
        }
      }
      return count;
    }
    return 0;
  }, [templatePreviewContent, templateSearchHighlight]);

  const handleUploadLibraryTemplates = async (files: FileList | null) => {
    if (!files || files.length === 0 || !onAddSavedTemplates) return;
    setTemplateUploadError(null);
    setIsSavingTemplateFiles(true);
    try {
      const fileList = Array.from(files);
      const entries: Array<{ meta: SavedReportTemplate; file: File }> = [];
      for (const file of fileList) {
        let sheetNames: string[] | undefined;
        if (/\.xlsx?$/i.test(file.name)) {
          try {
            await warmUpSession(false);
            const fd = new FormData();
            fd.append('templateFile', file);
            const res = await fetch('/api/inspect-template', {
              method: 'POST',
              body: fd,
              credentials: 'same-origin',
              redirect: 'manual',
            });
            if (res.ok && (res.headers.get('content-type') || '').toLowerCase().includes('application/json')) {
              const data = (await res.json()) as {
                isExcel?: boolean;
                sheets?: Array<{ sheetName: string; rowCount: number }>;
              };
              if (data.isExcel && Array.isArray(data.sheets) && data.sheets.length > 0) {
                sheetNames = data.sheets.map((s) => s.sheetName);
              }
            }
          } catch {
            // Sheet inspection is optional
          }
        }

        const baseName = file.name.replace(/\.[^.]+$/, '');
        const meta: SavedReportTemplate = {
          id: `tpl_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
          name: baseName,
          category: uploadTemplateCategory,
          fileName: file.name,
          mimeType:
            file.type ||
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          size: file.size,
          sheetNames,
          notes: uploadTemplateNotes.trim() || undefined,
          updatedAt: new Date().toISOString(),
        };
        entries.push({ meta, file });
      }

      await onAddSavedTemplates(entries);
      setUploadTemplateNotes('');
      setShowTemplateUpload(false);
      setVaultSection('templates');
    } catch (err) {
      setTemplateUploadError(
        err instanceof Error ? err.message : 'Không thể lưu mẫu báo cáo vào Kho Tổng.'
      );
    } finally {
      setIsSavingTemplateFiles(false);
    }
  };

  const handleRunMasterSynthesis = async (e: React.FormEvent) => {
    e.preventDefault();
    if (selectedIds.length === 0 && extraFiles.length === 0) return;

    const finalTitle =
      reportTitle.trim() ||
      (vaultTemplateFile
        ? `${reportType} (${vaultTemplateFile.name.replace(/\.[^.]+$/, '')}) — ${academicYear}`
        : `${reportType} từ Kho Tổng — Năm học ${academicYear}`);

    const defaultGuide =
      reportType === 'Báo cáo Tổng kết năm học' && !vaultTemplateFile
        ? 'Tổng hợp báo cáo tổng thể Phòng Sau đại học phân tách rõ theo các mảng: Tuyển sinh, Quy mô đào tạo, Đào tạo, Bảo vệ (đề cương/chuyên đề/luận văn/đề án/luận án), Nghỉ học (bảo lưu/thôi học/gia hạn), và Tốt nghiệp. Kết hợp số liệu đã lưu từ Kho Dữ liệu Tổng và các báo cáo mới nạp thêm.'
        : `Tổng hợp & điền số liệu chuẩn cho ${reportType} từ dữ liệu đã chọn trong Kho Dữ liệu Tổng và các nguồn mới nạp thêm (nếu có).`;

    const multiTargetNames =
      vaultTemplateSheets.length > 1 && selectedVaultTemplateSheets.length > 0
        ? selectedVaultTemplateSheets
        : undefined;

    await onSynthesizeMasterReport({
      meta: {
        academicYear,
        semesterOrBatch: 'Cả năm học',
        reportType,
        reportTitle: finalTitle,
        instructions: instructions.trim() ? `${defaultGuide}\n${instructions.trim()}` : defaultGuide,
        urls: [],
        selectedVaultIds: selectedIds,
        targetSheetName:
          vaultTemplateSheets.length === 1
            ? vaultTemplateSheets[0].sheetName
            : multiTargetNames && multiTargetNames.length === 1
              ? multiTargetNames[0]
              : undefined,
        targetSheetNames:
          multiTargetNames && multiTargetNames.length >= 2 ? multiTargetNames : undefined,
        strictTemplateMode: vaultTemplateFile ? strictTemplateMode : undefined,
        generateNarrativeReport,
      },
      templateFile: vaultTemplateFile,
      sourceFiles: extraFiles,
    });
  };

  const parseSingleVaultFile = async (file: File): Promise<{
    fileName: string;
    sheets: Array<{ sheetName: string; columns: ReportColumn[]; rows: ReportRow[] }>;
  }> => {
    await warmUpSession(true);
    const fd = new FormData();
    fd.append('vaultFile', file);

    const postParse = () =>
      fetch('/api/parse-vault-file?async=1', {
        method: 'POST',
        body: fd,
        credentials: 'same-origin',
        redirect: 'manual',
      });

    let res: Response;
    try {
      res = await postParse();
      if (res.type === 'opaqueredirect' || res.status === 0) {
        const ok = await warmUpSession(true);
        if (ok) res = await postParse();
      }
    } catch (err) {
      throwFriendlyFetchError(err);
    }

    const startData = await parseJsonApiResponse<{
      fileName?: string;
      sheets?: Array<{ sheetName: string; columns: ReportColumn[]; rows: ReportRow[] }>;
      jobId?: string;
      status?: string;
    }>(res);

    if (Array.isArray(startData.sheets)) {
      return {
        fileName: startData.fileName || file.name,
        sheets: startData.sheets,
      };
    }

    if (!startData.jobId) {
      throw new Error('Không thể khởi tạo phiên đọc tài liệu. Vui lòng thử lại.');
    }

    const maxPolls = 120;
    for (let i = 0; i < maxPolls; i++) {
      await new Promise((resolve) => setTimeout(resolve, 2000));
      let pollRes: Response;
      try {
        pollRes = await fetch(
          `/api/parse-vault-status/${encodeURIComponent(startData.jobId)}`,
          {
            method: 'GET',
            credentials: 'same-origin',
            redirect: 'follow',
            cache: 'no-store',
          }
        );
      } catch (err) {
        throwFriendlyFetchError(err);
      }

      const pollData = await parseJsonApiResponse<{
        status?: 'pending' | 'done' | 'error';
        result?: {
          fileName: string;
          sheets: Array<{ sheetName: string; columns: ReportColumn[]; rows: ReportRow[] }>;
        };
        error?: string;
      }>(pollRes);

      if (pollData.status === 'done' && pollData.result) {
        return pollData.result;
      }
      if (pollData.status === 'error') {
        throw new Error(pollData.error || 'Lỗi đọc tài liệu vào Kho Tổng.');
      }
    }

    throw new Error('Quá thời gian đọc tài liệu/ảnh OCR. Vui lòng thử lại với tệp nhỏ hơn.');
  };

  const handleQuickImportFiles = async (files: FileList | null) => {
    if (!files || files.length === 0 || !onAddVaultItems) return;
    const fileList = Array.from(files);
    setQuickImportError(null);
    setIsImportingVaultFile(true);
    try {
      const created: MasterDatasetRecord[] = [];
      for (const file of fileList) {
        const data = await parseSingleVaultFile(file);
        if (!data.sheets || data.sheets.length === 0) continue;

        const baseName = data.fileName.replace(/\.[^.]+$/, '');
        for (const s of data.sheets) {
          const split = splitTableIntoDomainDatasets({
            baseTitle: baseName,
            academicYear: quickImportYear,
            sheetName: data.sheets.length > 1 ? s.sheetName : undefined,
            columns: s.columns,
            rows: s.rows,
            sourceNote: `Nạp từ tệp ${data.fileName}`,
            forcedDomain: quickImportDomain,
          });
          created.push(...split);
        }
      }

      if (created.length === 0) {
        throw new Error('Không trích xuất được bảng số liệu nào từ tệp đã chọn.');
      }

      onAddVaultItems(created);
      setSelectedIds((prev) => Array.from(new Set([...created.map((c) => c.id), ...prev])));
      setShowQuickImport(false);
    } catch (err) {
      setQuickImportError(
        err instanceof Error ? err.message : 'Không thể đọc tệp vào Kho Dữ liệu Tổng.'
      );
    } finally {
      setIsImportingVaultFile(false);
    }
  };

  return (
    <div className="w-full space-y-6 pb-14">
      {/* Header */}
      <div className="flex flex-col gap-3 rounded-xl border border-[#99F6E4] bg-[#F0FDFA] px-5 py-4 sm:flex-row sm:items-center sm:justify-between">
        <div>
          <h1 className="font-display text-xl sm:text-2xl font-bold tracking-tight text-[#0F766E]">
            Kho Dữ liệu Tổng Sau đại học
          </h1>
          <p className="mt-1 text-xs sm:text-sm text-slate-700">
            Lưu trữ bảng số liệu theo 6 chủ đề và Thư viện Mẫu báo cáo có sẵn để tự động thay số liệu khi lập báo cáo mới.
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2 self-start shrink-0">
          {onAddVaultItems && (
            <>
              <button
                type="button"
                onClick={() => {
                  setShowQuickImport((prev) => !prev);
                  setShowTemplateUpload(false);
                }}
                className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F766E] px-3.5 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#115E59] whitespace-nowrap"
              >
                <FolderUp className="h-3.5 w-3.5" />
                <span>Nạp nhanh tài liệu theo chủ đề</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  setShowGoogleSheetsModal(true);
                  setShowQuickImport(false);
                  setShowTemplateUpload(false);
                }}
                className="inline-flex items-center gap-1.5 rounded-lg border border-[#0F766E]/40 bg-white px-3.5 py-2 text-xs font-semibold text-[#0F766E] transition-colors hover:bg-teal-100/60 whitespace-nowrap"
              >
                <FileSpreadsheet className="h-3.5 w-3.5" />
                <span>Nạp từ Google Sheets</span>
              </button>
            </>
          )}
          {onAddSavedTemplates && (
            <button
              type="button"
              onClick={() => {
                setShowTemplateUpload((prev) => !prev);
                setShowQuickImport(false);
              }}
              className="inline-flex items-center gap-1.5 rounded-lg border border-[var(--theme-primary)]/40 bg-[var(--theme-primary-soft)] px-3.5 py-2 text-xs font-semibold text-[var(--theme-primary-text)] transition-colors hover:opacity-90 whitespace-nowrap"
            >
              <FilePlus2 className="h-3.5 w-3.5" />
              <span>Nạp nhanh Mẫu báo cáo</span>
            </button>
          )}
          <button
            type="button"
            onClick={onGoCreateNew}
            className="rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50 whitespace-nowrap"
          >
            + Tạo báo cáo mới
          </button>
        </div>
      </div>

      {sheetsImportNotice && (
        <div
          role="status"
          className="flex items-start justify-between gap-3 rounded-xl border border-emerald-200 bg-emerald-50/80 px-4 py-3 text-xs text-emerald-950"
        >
          <span>{sheetsImportNotice}</span>
          <button
            type="button"
            onClick={() => setSheetsImportNotice(null)}
            className="rounded p-0.5 text-emerald-700 hover:bg-emerald-100"
            title="Đóng thông báo"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {/* Top Section Switcher: Datasets vs Saved Report Templates */}
      <div className="flex flex-wrap items-center gap-2 border-b border-slate-200 pb-3">
        <button
          type="button"
          onClick={() => setVaultSection('datasets')}
          className={`inline-flex items-center gap-2 rounded-lg px-4 py-2 text-xs font-semibold transition-colors whitespace-nowrap ${
            vaultSection === 'datasets'
              ? 'bg-[var(--theme-primary)] text-white'
              : 'border border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
          }`}
        >
          <Database className="h-3.5 w-3.5" />
          <span>Kho Dữ liệu theo chủ đề ({vaultItems.length})</span>
        </button>
        <button
          type="button"
          onClick={() => setVaultSection('templates')}
          className={`inline-flex items-center gap-2 rounded-lg px-4 py-2 text-xs font-semibold transition-colors whitespace-nowrap ${
            vaultSection === 'templates'
              ? 'bg-[var(--theme-primary)] text-white'
              : 'border border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
          }`}
        >
          <Layers className="h-3.5 w-3.5" />
          <span>Mẫu báo cáo có sẵn ({savedTemplates.length})</span>
        </button>
        {onOpenLifecycle && (
          <button
            type="button"
            onClick={onOpenLifecycle}
            className="sm:ml-auto inline-flex items-center gap-1.5 rounded-lg border border-indigo-200 bg-indigo-50/70 px-3.5 py-2 text-xs font-semibold text-indigo-900 hover:bg-indigo-100 whitespace-nowrap shrink-0"
          >
            <Sparkles className="h-3.5 w-3.5 text-indigo-700" />
            <span>Báo cáo Toàn trình Tuyển sinh – Bảo vệ</span>
          </button>
        )}
      </div>

      {showTemplateUpload && onAddSavedTemplates && (
        <div className="overflow-hidden rounded-xl border border-teal-200 bg-white">
          <div className="flex items-start justify-between gap-2 border-b border-teal-100 bg-teal-50/80 px-5 py-3.5">
            <div>
              <h2 className="font-display text-sm font-bold text-teal-950">
                Nạp nhanh Mẫu báo cáo có sẵn vào Thư viện (Excel, Word, PDF)
              </h2>
              <p className="mt-0.5 text-xs text-slate-600">
                Lưu sẵn các file biểu mẫu chuẩn (Tổng kết năm học, Tuyển sinh, Luận văn, Kiểm định...). Lần sau chỉ cần chọn mẫu và dữ liệu từ Kho Tổng để thay số liệu nhanh chóng.
              </p>
            </div>
            <button
              type="button"
              onClick={() => setShowTemplateUpload(false)}
              className="rounded p-1 text-slate-500 hover:bg-teal-100 hover:text-slate-800"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
          <div className="p-5 space-y-3">

          {templateUploadError && (
            <div className="rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
              {templateUploadError}
            </div>
          )}

          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
            <div>
              <label className="mb-1 block text-xs font-medium text-slate-700">
                Nhóm / Loại mẫu báo cáo
              </label>
              <select
                value={uploadTemplateCategory}
                onChange={(e) => setUploadTemplateCategory(e.target.value as ReportType)}
                className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
              >
                {REPORT_TYPE_OPTIONS.map((t) => (
                  <option key={t} value={t}>
                    {t}
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label className="mb-1 block text-xs font-medium text-slate-700">
                Ghi chú nhận diện mẫu (tùy chọn)
              </label>
              <input
                type="text"
                value={uploadTemplateNotes}
                onChange={(e) => setUploadTemplateNotes(e.target.value)}
                placeholder="Ví dụ: Mẫu gửi Bộ GD&ĐT hàng năm, mẫu kiểm định AUN..."
                className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-slate-900 placeholder:text-slate-400 focus:border-[var(--theme-primary)] focus:outline-none"
              />
            </div>
          </div>

          <div
            onClick={() => !isSavingTemplateFiles && templateLibraryInputRef.current?.click()}
            className="flex flex-col items-center justify-center gap-1 rounded-lg border-2 border-dashed border-[var(--theme-primary)]/40 bg-[var(--theme-primary-soft)]/30 px-4 py-4 text-center cursor-pointer hover:bg-[var(--theme-primary-soft)]/60"
          >
            {isSavingTemplateFiles ? (
              <div className="flex items-center gap-2 text-xs font-semibold text-[var(--theme-primary-text)]">
                <Loader2 className="h-4 w-4 animate-spin" />
                <span>Đang kiểm tra cấu trúc tab và lưu mẫu báo cáo...</span>
              </div>
            ) : (
              <>
                <div className="flex items-center gap-2 text-xs font-semibold text-[var(--theme-primary-text)]">
                  <FileSpreadsheet className="h-4 w-4" />
                  <span>
                    Bấm để chọn một hoặc nhiều file mẫu (.xlsx, .xls, .docx, .pdf)
                  </span>
                </div>
                <p className="text-[11px] text-slate-500">
                  Các file Excel nhiều tab sẽ tự động đọc sẵn danh sách tab để tiện chọn lại sau này
                </p>
              </>
            )}
            <input
              ref={templateLibraryInputRef}
              type="file"
              multiple
              accept=".xlsx,.xls,.docx,.doc,.pdf,.csv"
              className="hidden"
              onChange={(e) => {
                void handleUploadLibraryTemplates(e.target.files);
                e.target.value = '';
              }}
            />
          </div>
          </div>
        </div>
      )}

      {showQuickImport && onAddVaultItems && (
        <div className="overflow-hidden rounded-xl border border-amber-200 bg-white">
          <div className="flex items-start justify-between gap-2 border-b border-amber-100 bg-amber-50/80 px-5 py-3.5">
            <div>
              <h2 className="font-display text-sm font-bold text-amber-950">
                Nạp nhanh file Excel, CSV, Word, PDF hoặc Ảnh và tự tách theo chủ đề
              </h2>
              <p className="mt-0.5 text-xs text-slate-600">
                Hỗ trợ đọc trực tiếp Excel/CSV/Word và OCR tiếng Việt từ PDF/ảnh chụp, sau đó tự phân tích cột/bảng theo 6 mảng (vẫn giữ cột Ngành/Chuyên ngành cho từng mảng) để lưu sẵn vào Kho.
              </p>
            </div>
            <button
              type="button"
              onClick={() => setShowQuickImport(false)}
              className="rounded p-1 text-slate-500 hover:bg-amber-100 hover:text-slate-800"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
          <div className="p-5 space-y-3">

          {quickImportError && (
            <div className="space-y-2 rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
              <div>{quickImportError}</div>
              {isSessionOrNetworkMessage(quickImportError) && (
                <SessionRecoveryButtons onRecovered={() => setQuickImportError(null)} />
              )}
            </div>
          )}

          <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
            <div>
              <label className="mb-1 block text-xs font-medium text-slate-700">Năm học</label>
              <select
                value={quickImportYear}
                onChange={(e) => setQuickImportYear(e.target.value)}
                className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
              >
                {['2027-2028', '2026-2027', '2025-2026', '2024-2025', '2023-2024'].map((y) => (
                  <option key={y} value={y}>
                    Năm học {y}
                  </option>
                ))}
              </select>
            </div>
            <div className="sm:col-span-2">
              <label className="mb-1 block text-xs font-medium text-slate-700">
                Cách phân loại vào 6 chủ đề
              </label>
              <select
                value={quickImportDomain}
                onChange={(e) => setQuickImportDomain(e.target.value as MasterDomain | 'auto')}
                className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
              >
                <option value="auto">
                  Tự động phân tích theo tên cột & sheet (Tuyển sinh, Đào tạo, Tốt nghiệp...)
                </option>
                {MASTER_DOMAINS.map((d) => (
                  <option key={d} value={d}>
                    Lưu toàn bộ file vào chủ đề: {d}
                  </option>
                ))}
              </select>
            </div>
          </div>

          <div
            onClick={() => !isImportingVaultFile && quickImportInputRef.current?.click()}
            className="flex flex-col items-center justify-center gap-1 rounded-lg border-2 border-dashed border-[var(--theme-primary)]/40 bg-[var(--theme-primary-soft)]/30 px-4 py-4 text-center cursor-pointer hover:bg-[var(--theme-primary-soft)]/60"
          >
            {isImportingVaultFile ? (
              <div className="flex items-center gap-2 text-xs font-semibold text-[var(--theme-primary-text)]">
                <Loader2 className="h-4 w-4 animate-spin" />
                <span>Đang đọc / OCR tài liệu và phân tích theo từng chủ đề...</span>
              </div>
            ) : (
              <>
                <div className="flex items-center gap-2 text-xs font-semibold text-[var(--theme-primary-text)]">
                  <FileSpreadsheet className="h-4 w-4" />
                  <span>
                    Bấm để chọn tệp Excel (.xlsx, .xls), CSV, Word (.docx, .doc), PDF (.pdf) hoặc Ảnh (.jpg, .png)
                  </span>
                </div>
                <p className="text-[11px] text-slate-500">
                  Có thể chọn nhiều tệp cùng lúc để lưu nhanh vào Kho Dữ liệu Tổng
                </p>
              </>
            )}
            <input
              ref={quickImportInputRef}
              type="file"
              multiple
              accept=".xlsx,.xls,.csv,.docx,.doc,.pdf,.jpg,.jpeg,.png,.webp"
              className="hidden"
              onChange={(e) => {
                void handleQuickImportFiles(e.target.files);
                e.target.value = '';
              }}
            />
          </div>
          </div>
        </div>
      )}

      {templateUploadError && !showTemplateUpload && (
        <div className="rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-xs text-red-800">
          {templateUploadError}
        </div>
      )}

      {errorMessage && (
        <div className="space-y-2 rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800">
          <div>{errorMessage}</div>
          {isSessionOrNetworkMessage(errorMessage) && <SessionRecoveryButtons />}
        </div>
      )}

      {vaultSection === 'templates' ? (
        <div className="space-y-4">
          {/* Category Filter Tabs */}
          <div className="flex flex-wrap items-center gap-1.5 rounded-xl border border-teal-200 bg-teal-50/50 p-2">
            {(['Tất cả', ...REPORT_TYPE_OPTIONS] as const).map((cat) => {
              const count =
                cat === 'Tất cả'
                  ? savedTemplates.length
                  : savedTemplates.filter((t) => t.category === cat).length;
              const isActive = activeTemplateCategory === cat;
              return (
                <button
                  key={cat}
                  type="button"
                  onClick={() => setActiveTemplateCategory(cat)}
                  className={`rounded-lg px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                    isActive
                      ? 'bg-teal-700 text-white'
                      : 'text-slate-700 hover:bg-white hover:text-slate-900'
                  }`}
                >
                  {cat} ({count})
                </button>
              );
            })}
          </div>

          {/* Inline Template Preview Card with Full Content Viewer */}
          {previewingTemplate && (
            <div className="rounded-xl border border-teal-300 bg-teal-50/70 p-5 space-y-4 shadow-sm">
              <div className="flex items-start justify-between gap-3 border-b border-teal-200 pb-3">
                <div className="flex items-center gap-2.5">
                  <div className="flex h-9 w-9 items-center justify-center rounded-lg bg-teal-600 text-white shrink-0">
                    <FileSpreadsheet className="h-5 w-5" />
                  </div>
                  <div>
                    <h3 className="font-display text-sm font-bold text-teal-950">
                      Xem lại Mẫu gốc: {previewingTemplate.name}
                    </h3>
                    <p className="text-xs text-teal-800">
                      Nhóm báo cáo: <span className="font-semibold">{previewingTemplate.category}</span> · Tệp: <span className="font-mono-num">{previewingTemplate.fileName}</span> ({formatBytes(previewingTemplate.size)})
                    </p>
                  </div>
                </div>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={() => void handleDownloadSavedTemplate(previewingTemplate)}
                    className="inline-flex items-center gap-1 rounded-lg border border-teal-300 bg-white px-3 py-1.5 text-xs font-semibold text-teal-800 hover:bg-teal-50"
                  >
                    <Download className="h-3.5 w-3.5" />
                    <span>Tải mẫu</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setPreviewingTemplate(null);
                      setTemplatePreviewContent(null);
                    }}
                    className="rounded p-1 text-slate-500 hover:bg-teal-200 hover:text-slate-900"
                    title="Đóng xem thử"
                  >
                    <X className="h-4 w-4" />
                  </button>
                </div>
              </div>

              {/* Search & Highlight inside template content */}
              <div className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between bg-white p-3 rounded-lg border border-teal-200">
                <div className="relative flex-1 max-w-md">
                  <Search className="absolute left-2.5 top-2.5 h-3.5 w-3.5 text-slate-400" />
                  <input
                    type="text"
                    value={templateSearchHighlight}
                    onChange={(e) => setTemplateSearchHighlight(e.target.value)}
                    placeholder="Tìm nhanh từ khóa trong nội dung mẫu (VD: Tuyển sinh, Thạc sĩ)..."
                    className="w-full rounded-md border border-slate-200 bg-slate-50/50 pl-8 pr-3 py-1.5 text-xs text-slate-900 placeholder:text-slate-400 focus:border-teal-600 focus:bg-white focus:outline-none"
                  />
                </div>
                {templateSearchHighlight.trim() && (
                  <div className="text-xs font-semibold text-teal-900">
                    Tìm thấy <span className="underline decoration-teal-600 decoration-2">{matchCount}</span> kết quả cho &ldquo;{templateSearchHighlight}&rdquo;
                  </div>
                )}
              </div>

              {/* Content Viewing Area */}
              {isLoadingTemplateContent ? (
                <div className="flex flex-col items-center justify-center py-12 gap-2 text-teal-800 bg-white rounded-lg border border-teal-200">
                  <Loader2 className="h-6 w-6 animate-spin text-teal-700" />
                  <span className="text-xs font-medium">Đang đọc toàn bộ nội dung tệp mẫu báo cáo...</span>
                </div>
              ) : templateContentError ? (
                <div className="rounded-lg border border-red-200 bg-red-50 p-4 text-xs text-red-800 space-y-2">
                  <p className="font-semibold">Không thể tải nội dung mẫu:</p>
                  <p>{templateContentError}</p>
                </div>
              ) : templatePreviewContent ? (
                <div className="space-y-4">
                  {/* DOCX HTML Content */}
                  {templatePreviewContent.kind === 'docx' && (
                    <div className="rounded-lg border border-teal-200 bg-white p-6 shadow-xs max-h-[520px] overflow-y-auto prose prose-sm max-w-none text-slate-900">
                      <div
                        dangerouslySetInnerHTML={{
                          __html: highlightedDocxHtml || templatePreviewContent.html || '',
                        }}
                      />
                    </div>
                  )}

                  {/* XLSX Sheets Content */}
                  {templatePreviewContent.kind === 'xlsx' && templatePreviewContent.sheets && (
                    <div className="space-y-3">
                      {templatePreviewContent.sheets.length > 1 && (
                        <div className="flex flex-wrap items-center gap-1.5 border-b border-teal-200 pb-2">
                          {templatePreviewContent.sheets.map((sheet, sIdx) => (
                            <button
                              key={sIdx}
                              type="button"
                              onClick={() => setActiveExcelPreviewSheet(sIdx)}
                              className={`rounded-md px-3 py-1 text-xs font-semibold transition-colors ${
                                activeExcelPreviewSheet === sIdx
                                  ? 'bg-teal-700 text-white'
                                  : 'bg-white border border-teal-200 text-teal-900 hover:bg-teal-50'
                              }`}
                            >
                              Tab: {sheet.name} ({sheet.rows.length} dòng)
                            </button>
                          ))}
                        </div>
                      )}

                      {(() => {
                        const activeSheet =
                          templatePreviewContent.sheets[activeExcelPreviewSheet] ||
                          templatePreviewContent.sheets[0];
                        if (!activeSheet) return null;
                        const tplOrderedKeys = [
                          '__stt__',
                          ...activeSheet.headers.map((_, hIdx) => `col_${hIdx}`),
                        ];
                        const tplTotalWidth = getTplPreviewTotalWidth(tplOrderedKeys, 120);
                        return (
                          <div className="rounded-lg border border-teal-200 bg-white overflow-hidden shadow-xs">
                            <div className="bg-teal-100/70 px-4 py-2 border-b border-teal-200 flex flex-wrap items-center justify-between gap-2 text-xs font-bold text-teal-950">
                              <span>
                                Sheet: {activeSheet.name} ({activeSheet.rows.length} dòng · {activeSheet.headers.length} cột)
                              </span>
                              <div className="flex flex-wrap items-center gap-2 font-normal text-[11px]">
                                <span className="text-teal-800 hidden sm:inline">
                                  Kéo mép phải cột để thu nhỏ/mở rộng
                                </span>
                                <button
                                  type="button"
                                  onClick={() =>
                                    applyTplPreviewCompact(
                                      [
                                        { key: '__stt__', label: 'STT', isNumeric: true },
                                        ...activeSheet.headers.map((h, hIdx) => ({
                                          key: `col_${hIdx}`,
                                          label: h,
                                          isNumeric: hIdx > 1,
                                        })),
                                      ]
                                    )
                                  }
                                  className="rounded border border-teal-300 bg-white px-2 py-0.5 font-medium text-teal-900 hover:bg-teal-50"
                                >
                                  Thu gọn cột
                                </button>
                                {hasTplPreviewCustomWidths && (
                                  <button
                                    type="button"
                                    onClick={resetTplPreviewWidths}
                                    className="rounded border border-teal-300 bg-white px-2 py-0.5 font-medium text-teal-800 hover:bg-teal-50"
                                  >
                                    Mặc định
                                  </button>
                                )}
                              </div>
                            </div>
                            <div className="max-h-[440px] overflow-auto">
                              <table
                                ref={tplPreviewTableRef}
                                style={
                                  tplTotalWidth
                                    ? { tableLayout: 'fixed', width: `${tplTotalWidth}px` }
                                    : undefined
                                }
                                className={`${tplTotalWidth ? '' : 'w-full'} text-left text-xs border-collapse`}
                              >
                                {hasTplPreviewCustomWidths && (
                                  <colgroup>
                                    <col
                                      style={
                                        tplPreviewColWidths.__stt__
                                          ? { width: `${tplPreviewColWidths.__stt__}px` }
                                          : { width: '48px' }
                                      }
                                    />
                                    {activeSheet.headers.map((_, hIdx) => {
                                      const k = `col_${hIdx}`;
                                      return (
                                        <col
                                          key={k}
                                          style={
                                            tplPreviewColWidths[k]
                                              ? { width: `${tplPreviewColWidths[k]}px` }
                                              : undefined
                                          }
                                        />
                                      );
                                    })}
                                  </colgroup>
                                )}
                                <thead className="bg-slate-100 sticky top-0 z-10 text-slate-800 border-b border-slate-200">
                                  <tr>
                                    <th
                                      data-col-key="__stt__"
                                      className="relative select-none p-2 border-r border-slate-200 font-semibold w-12 text-center"
                                    >
                                      <span>STT</span>
                                      <div
                                        role="separator"
                                        aria-orientation="vertical"
                                        onPointerDown={(e) => startTplPreviewResize('__stt__', e)}
                                        className="group/resizer absolute right-0 top-0 bottom-0 z-20 flex w-2 cursor-col-resize items-center justify-center touch-none hover:bg-teal-500/15"
                                      >
                                        <span className="h-4 w-[2px] rounded-full bg-slate-300 group-hover/resizer:bg-teal-600" />
                                      </div>
                                    </th>
                                    {activeSheet.headers.map((h, hIdx) => {
                                      const k = `col_${hIdx}`;
                                      return (
                                        <th
                                          key={hIdx}
                                          data-col-key={k}
                                          className="relative select-none p-2 border-r border-slate-200 font-semibold"
                                        >
                                          <div className={hasTplPreviewCustomWidths ? 'truncate pr-1.5' : 'pr-1.5'}>
                                            {renderHighlightedText(h, templateSearchHighlight)}
                                          </div>
                                          <div
                                            role="separator"
                                            aria-orientation="vertical"
                                            title="Kéo trái/phải để đổi độ rộng cột"
                                            onPointerDown={(e) => startTplPreviewResize(k, e)}
                                            className="group/resizer absolute right-0 top-0 bottom-0 z-20 flex w-2.5 cursor-col-resize items-center justify-center touch-none hover:bg-teal-500/15"
                                          >
                                            <span className="h-4 w-[2px] rounded-full bg-slate-300 transition-all group-hover/resizer:h-6 group-hover/resizer:bg-teal-600" />
                                          </div>
                                        </th>
                                      );
                                    })}
                                  </tr>
                                </thead>
                                <tbody className="divide-y divide-slate-100">
                                  {activeSheet.rows.length === 0 ? (
                                    <tr>
                                      <td
                                        colSpan={activeSheet.headers.length + 1}
                                        className="p-6 text-center text-slate-500 italic"
                                      >
                                        Sheet này không có dòng dữ liệu.
                                      </td>
                                    </tr>
                                  ) : (
                                    activeSheet.rows.map((row, rIdx) => (
                                      <tr key={rIdx} className="hover:bg-slate-50/80">
                                        <td className="p-2 border-r border-slate-100 text-center text-slate-500 font-mono-num">
                                          {rIdx + 1}
                                        </td>
                                        {activeSheet.headers.map((_, cIdx) => {
                                          const cellVal = row[cIdx] || '';
                                          return (
                                            <td
                                              key={cIdx}
                                              title={cellVal}
                                              className={`p-2 border-r border-slate-100 text-slate-800 ${
                                                hasTplPreviewCustomWidths ? 'break-words' : ''
                                              }`}
                                            >
                                              {renderHighlightedText(cellVal, templateSearchHighlight)}
                                            </td>
                                          );
                                        })}
                                      </tr>
                                    ))
                                  )}
                                </tbody>
                              </table>
                            </div>
                          </div>
                        );
                      })()}
                    </div>
                  )}

                  {/* Text / CSV content */}
                  {templatePreviewContent.kind === 'text' && (
                    <div className="rounded-lg border border-teal-200 bg-white p-4 shadow-xs max-h-[420px] overflow-y-auto">
                      <pre className="text-xs font-mono whitespace-pre-wrap text-slate-800 leading-relaxed">
                        {renderHighlightedText(
                          templatePreviewContent.text || templatePreviewContent.rawText || '',
                          templateSearchHighlight
                        )}
                      </pre>
                    </div>
                  )}
                </div>
              ) : null}

              {/* Tips & Recommendations */}
              <div className="grid grid-cols-1 gap-4 md:grid-cols-2 pt-2">
                <div className="rounded-lg border border-teal-200 bg-white p-4 space-y-2">
                  <h4 className="text-xs font-bold text-slate-900 uppercase tracking-wide">
                    📋 Cấu trúc Tab / Phần trong Mẫu gốc
                  </h4>
                  {previewingTemplate.sheetNames && previewingTemplate.sheetNames.length > 0 ? (
                    <div className="flex flex-wrap gap-1.5 max-h-32 overflow-y-auto">
                      {previewingTemplate.sheetNames.map((sName, idx) => (
                        <span
                          key={idx}
                          className="rounded-md border border-teal-200 bg-teal-50 px-2.5 py-1 text-xs font-semibold text-teal-900"
                        >
                          Tab {idx + 1}: {sName}
                        </span>
                      ))}
                    </div>
                  ) : (
                    <p className="text-xs italic text-slate-500">Mẫu định dạng đơn (không phân tách nhiều tab).</p>
                  )}
                  {previewingTemplate.notes && (
                    <div className="pt-1 border-t border-slate-100 text-xs text-slate-600">
                      <span className="font-semibold text-slate-800">Ghi chú: </span>
                      {previewingTemplate.notes}
                    </div>
                  )}
                </div>

                <div className="rounded-lg border border-amber-200 bg-amber-50/80 p-4 space-y-2 text-xs text-amber-950">
                  <h4 className="font-bold uppercase tracking-wide text-amber-900 flex items-center gap-1.5">
                    <span>💡 Gợi ý điều chỉnh & bổ sung cho năm nay</span>
                  </h4>
                  <p className="leading-relaxed">
                    Vì mẫu này dùng số liệu năm cũ, khi chuyển sang lập báo cáo mới Thầy nên lưu ý kiểm tra và bổ sung ngay vào ô <strong>02. Yêu cầu & Chỉ đạo chi tiết</strong>:
                  </p>
                  <ul className="list-disc pl-4 space-y-1 text-amber-900">
                    <li>Cập nhật đúng mốc năm học (VD: <em>Năm học 2026-2027</em>).</li>
                    <li>Thêm chỉ đạo trọng tâm (VD: <em>&ldquo;Nhấn mạnh tỷ lệ bảo vệ đúng hạn và tỷ lệ trúng tuyển thạc sĩ định hướng ứng dụng&rdquo;</em>).</li>
                  </ul>
                </div>
              </div>

              {/* Bottom Actions */}
              <div className="flex flex-wrap items-center justify-between gap-3 border-t border-teal-200 pt-3">
                <span className="text-xs text-teal-900 font-medium">
                  ✨ Mẫu đã sẵn sàng để hệ thống tự động điền số liệu từ Kho Tổng vào đúng cấu trúc.
                </span>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={() => void handleDownloadSavedTemplate(previewingTemplate)}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
                  >
                    <Download className="h-3.5 w-3.5 text-teal-700" />
                    <span>Tải file mẫu về xem</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      const tpl = previewingTemplate;
                      setPreviewingTemplate(null);
                      setTemplatePreviewContent(null);
                      void handleApplySavedTemplateToSynthesis(tpl.id);
                    }}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-teal-700 px-4 py-2 text-xs font-semibold text-white hover:bg-teal-800 shadow-sm"
                  >
                    <Play className="h-3.5 w-3.5" />
                    <span>Dùng mẫu này điền từ Kho Tổng ngay</span>
                  </button>
                </div>
              </div>
            </div>
          )}

          {visibleSavedTemplates.length === 0 ? (
            <div className="rounded-xl border border-dashed border-teal-200 bg-teal-50/20 p-10 text-center">
              <FileSpreadsheet className="mx-auto h-8 w-8 text-teal-600" />
              <h3 className="mt-3 font-display text-sm font-semibold text-slate-900">
                Chưa có Mẫu báo cáo nào được lưu trong thư viện
              </h3>
              <p className="mx-auto mt-1 max-w-lg text-xs text-slate-500">
                Cô/Thầy hãy bấm nút <strong>&ldquo;Nạp nhanh Mẫu báo cáo&rdquo;</strong> ở trên để cất sẵn các mẫu file Excel, Word hoặc PDF thường dùng. Mai mốt cần lập báo cáo chỉ việc chọn mẫu có sẵn và dữ liệu từ Kho Tổng để thay lại số liệu rất nhanh.
              </p>
              {onAddSavedTemplates && (
                <button
                  type="button"
                  onClick={() => setShowTemplateUpload(true)}
                  className="mt-4 inline-flex items-center gap-1.5 rounded-lg bg-teal-700 px-4 py-2 text-xs font-semibold text-white hover:bg-teal-800"
                >
                  <FilePlus2 className="h-3.5 w-3.5" />
                  <span>Nạp mẫu báo cáo đầu tiên</span>
                </button>
              )}
            </div>
          ) : (
            <div className="grid grid-cols-1 gap-3">
              {visibleSavedTemplates.map((tpl) => (
                <div
                  key={tpl.id}
                  className="flex flex-col gap-3 rounded-xl border border-teal-200/80 bg-white p-4 sm:flex-row sm:items-center sm:justify-between"
                >
                  <div className="flex items-start gap-3 min-w-0">
                    <div className="mt-0.5 flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-teal-50 text-teal-700">
                      <FileSpreadsheet className="h-5 w-5" />
                    </div>
                    <div className="min-w-0">
                      <p className="text-sm font-semibold text-slate-900">{tpl.name}</p>
                      <div className="mt-1 flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs text-slate-500">
                        <span className="font-semibold text-teal-700">
                          {tpl.category}
                        </span>
                        <span aria-hidden="true">·</span>
                        <span className="truncate max-w-[220px]">{tpl.fileName}</span>
                        <span aria-hidden="true">·</span>
                        <span className="font-mono-num">{formatBytes(tpl.size)}</span>
                        <span aria-hidden="true">·</span>
                        <span className="font-mono-num">
                          Lưu lúc {formatVietnameseDateTime(tpl.updatedAt)}
                        </span>
                      </div>
                      {tpl.sheetNames && tpl.sheetNames.length > 0 && (
                        <p className="mt-1 text-[11px] text-slate-600">
                          Gồm {tpl.sheetNames.length} tab:{' '}
                          <span className="font-medium text-slate-800">
                            {tpl.sheetNames.slice(0, 6).join(', ')}
                            {tpl.sheetNames.length > 6 ? `, +${tpl.sheetNames.length - 6} tab` : ''}
                          </span>
                        </p>
                      )}
                      {tpl.notes && (
                        <p className="mt-0.5 text-[11px] italic text-slate-500">{tpl.notes}</p>
                      )}
                    </div>
                  </div>

                  <div className="flex flex-wrap items-center gap-2 shrink-0 self-end sm:self-center">
                    <button
                      type="button"
                      onClick={() => setPreviewingTemplate(tpl)}
                      className="inline-flex items-center gap-1 rounded-lg border border-teal-300 bg-teal-50 px-2.5 py-1.5 text-xs font-semibold text-teal-800 hover:bg-teal-100 whitespace-nowrap"
                      title="Xem lại chi tiết tên file, số tab và thông tin mẫu gốc năm cũ"
                    >
                      <Eye className="h-3.5 w-3.5 text-teal-700" />
                      <span>Xem thử Mẫu</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleApplySavedTemplateToSynthesis(tpl.id)}
                      className="inline-flex items-center gap-1.5 rounded-lg bg-[var(--theme-primary)] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[var(--theme-primary-hover)] whitespace-nowrap"
                      title="Nạp mẫu này vào khung tổng hợp Kho Tổng để thay/điền số liệu ngay"
                    >
                      <Play className="h-3.5 w-3.5" />
                      <span>Điền từ Kho Tổng ngay</span>
                    </button>
                    {onUseSavedTemplateInCreate && (
                      <button
                        type="button"
                        onClick={() => onUseSavedTemplateInCreate(tpl.id)}
                        className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 whitespace-nowrap"
                        title="Dùng mẫu này ở màn hình Tạo báo cáo mới (có thể kèm thêm nguồn khác)"
                      >
                        <Sparkles className="h-3.5 w-3.5 text-[var(--theme-primary)]" />
                        <span>Tạo báo cáo</span>
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => void handleDownloadSavedTemplate(tpl)}
                      className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 whitespace-nowrap"
                      title="Tải file mẫu gốc về máy"
                    >
                      <Download className="h-3.5 w-3.5 text-[var(--theme-primary)]" />
                      <span>Tải mẫu</span>
                    </button>
                    {onDeleteSavedTemplate && (
                      <button
                        type="button"
                        onClick={() => onDeleteSavedTemplate(tpl.id)}
                        className="rounded-lg border border-slate-200 p-1.5 text-slate-500 hover:border-red-200 hover:bg-red-50 hover:text-red-700"
                        title="Xóa mẫu khỏi Thư viện"
                      >
                        <Trash2 className="h-4 w-4" />
                      </button>
                    )}
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>
      ) : (
        <>
          {/* Domain Filter Tabs */}
          <div className="flex flex-wrap items-center gap-1.5 rounded-xl border border-emerald-200 bg-emerald-50/40 p-2">
            {(['Tất cả', ...MASTER_DOMAINS] as const).map((domain) => {
              const isActive = activeDomain === domain;
              return (
                <button
                  key={domain}
                  type="button"
                  onClick={() => setActiveDomain(domain)}
                  className={`rounded-lg px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                    isActive
                      ? 'bg-emerald-700 text-white'
                      : 'text-slate-700 hover:bg-white hover:text-slate-900'
                  }`}
                >
                  {domain} ({countsByDomain[domain] || 0})
                </button>
              );
            })}
          </div>

      {/* Master Synthesis Panel */}
      <form
        onSubmit={handleRunMasterSynthesis}
        className="overflow-hidden rounded-xl border border-blue-200 bg-white"
      >
        <div className="flex flex-col gap-2 border-b border-blue-100 bg-blue-50/80 px-5 py-3.5 sm:flex-row sm:items-center sm:justify-between">
          <div>
            <h2 className="font-display text-base font-bold text-blue-950">
              Tổng hợp Báo cáo Tổng từ Kho Dữ liệu + Báo cáo mới
            </h2>
            <p className="text-xs text-slate-600">
              Chọn từng bộ, nhiều bộ hoặc chọn hết dữ liệu từ Kho Tổng, kèm thêm tệp báo cáo mới (nếu có) rồi nhấn tổng hợp.
            </p>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={selectAllVisible}
              className="rounded-md border border-blue-200 bg-white px-2.5 py-1.5 text-xs font-semibold text-blue-800 hover:bg-blue-50 whitespace-nowrap"
            >
              Chọn hết đang lọc
            </button>
            <button
              type="button"
              onClick={clearSelection}
              className="rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:bg-slate-50 whitespace-nowrap"
            >
              Bỏ chọn
            </button>
          </div>
        </div>

        <div className="p-5 space-y-4">
        {vaultItems.length > 0 && (
          <div className="space-y-1.5">
            <label className="block text-xs font-semibold text-emerald-900">
              Chọn bộ dữ liệu từ Kho Tổng ({selectedIds.length}/{vaultItems.length} đã chọn)
            </label>
            <VaultDatasetPicker
              compact
              vaultItems={vaultItems}
              selectedIds={selectedIds}
              onChangeSelectedIds={(nextIds) => {
                setSelectedIds(nextIds);
                syncMatchedTemplateSheets(nextIds, extraFiles);
              }}
            />
          </div>
        )}

        <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
          <div>
            <label className="mb-1 block text-xs font-medium text-slate-700">Năm học</label>
            <select
              value={academicYear}
              onChange={(e) => setAcademicYear(e.target.value)}
              className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
            >
              {['2027-2028', '2026-2027', '2025-2026', '2024-2025'].map((y) => (
                <option key={y} value={y}>
                  Năm học {y}
                </option>
              ))}
            </select>
          </div>
          <div>
            <label className="mb-1 block text-xs font-medium text-slate-700">Loại báo cáo</label>
            <select
              value={reportType}
              onChange={(e) => setReportType(e.target.value as ReportType)}
              className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
            >
              {REPORT_TYPE_OPTIONS.map((t) => (
                <option key={t} value={t}>
                  {t}
                </option>
              ))}
            </select>
          </div>
          <div>
            <label className="mb-1 block text-xs font-medium text-slate-700">
              Tên báo cáo đầu ra (tùy chọn)
            </label>
            <input
              type="text"
              value={reportTitle}
              onChange={(e) => setReportTitle(e.target.value)}
              placeholder={`${reportType} — ${academicYear}`}
              className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-slate-900 placeholder:text-slate-400 focus:border-[var(--theme-primary)] focus:outline-none"
            />
          </div>
        </div>

        <div className="grid grid-cols-1 gap-3 lg:grid-cols-2">
          <div>
            <label className="mb-1 block text-xs font-medium text-slate-700">
              Đưa thêm báo cáo mới (tùy chọn — kết hợp với dữ liệu Kho Tổng)
            </label>
            <div
              onClick={() => fileInputRef.current?.click()}
              className="flex items-center justify-between gap-2 rounded-lg border border-dashed border-slate-300 bg-slate-50 px-3 py-2.5 cursor-pointer hover:bg-slate-100"
            >
              <div className="flex items-center gap-2 text-xs text-slate-600">
                <UploadCloud className="h-4 w-4 text-[var(--theme-primary)]" />
                <span>Chọn thêm file Excel, Word, PDF, Ảnh... mới phát sinh</span>
              </div>
              <span className="font-mono-num text-xs font-semibold text-[var(--theme-primary)]">
                {extraFiles.length} tệp
              </span>
              <input
                ref={fileInputRef}
                type="file"
                multiple
                accept=".xlsx,.xls,.csv,.docx,.doc,.pdf,.jpg,.jpeg,.png,.webp"
                className="hidden"
                onChange={(e) => {
                  if (e.target.files) {
                    setExtraFiles((prev) => [...prev, ...Array.from(e.target.files!)]);
                  }
                  e.target.value = '';
                }}
              />
            </div>
            {extraFiles.length > 0 && (
              <div className="mt-2 flex flex-wrap gap-1.5">
                {extraFiles.map((f, idx) => (
                  <span
                    key={`${f.name}-${idx}`}
                    className="inline-flex items-center gap-1 rounded border border-slate-200 bg-slate-50 px-2 py-0.5 text-[11px] text-slate-700"
                  >
                    <FileText className="h-3 w-3 text-[var(--theme-primary)]" />
                    <span className="max-w-[180px] truncate">{f.name}</span>
                    <button
                      type="button"
                      onClick={() => setExtraFiles((prev) => prev.filter((_, i) => i !== idx))}
                      className="text-slate-400 hover:text-red-600"
                    >
                      <X className="h-3 w-3" />
                    </button>
                  </span>
                ))}
              </div>
            )}
          </div>

          <div className="space-y-2">
            <label className="block text-xs font-medium text-slate-700">
              Yêu cầu tạo bảng &amp; chỉ đạo phân tích từ Kho Tổng (tùy chọn)
            </label>
            <textarea
              rows={3}
              value={instructions}
              onChange={(e) => setInstructions(e.target.value)}
              placeholder="Ví dụ: Tạo bảng Tuyển sinh Sau đại học theo từng ngành với các cột: TT, Ngành, Chỉ tiêu, Đăng ký, Trúng tuyển, Nhập học. Tách riêng Tiến sĩ và Thạc sĩ..."
              className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs leading-relaxed text-slate-900 placeholder:text-slate-400 focus:border-[var(--theme-primary)] focus:outline-none"
            />
            <div className="flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                onClick={() => {
                  setReportType('Báo cáo Tuyển sinh SĐH');
                  setReportTitle(`Bảng tổng hợp Tuyển sinh SĐH theo ngành (${academicYear})`);
                  setInstructions(
                    'Tổng hợp thành bảng thống kê tuyển sinh theo từng ngành gồm các cột: TT | Ngành | Chỉ tiêu | Đăng ký (Dự thi) | Trúng tuyển | Nhập học | Tỷ lệ đạt chỉ tiêu (%). Tách rõ Tiến sĩ và Thạc sĩ, kèm dòng Tổng cộng.'
                  );
                }}
                className="rounded border border-indigo-200 bg-indigo-50/70 px-2 py-1 text-[11px] font-medium text-indigo-900 hover:bg-indigo-100"
              >
                + Bảng Tuyển sinh theo ngành
              </button>
              <button
                type="button"
                onClick={() => {
                  setReportType('Báo cáo Tuyển sinh SĐH');
                  setReportTitle(`Tổng kết Tuyển sinh SĐH & Đề xuất năm sau (${academicYear})`);
                  setInstructions(
                    'Tổng hợp bảng Tuyển sinh theo từng ngành (Chỉ tiêu, Đăng ký, Trúng tuyển, Nhập học), sau đó tư duy ngược từ số liệu từng ngành để chỉ ra tồn tại, nguyên nhân và đề xuất chỉ tiêu, giải pháp cho năm sau.'
                  );
                  setGenerateNarrativeReport(true);
                }}
                className="rounded border border-indigo-200 bg-indigo-50/70 px-2 py-1 text-[11px] font-medium text-indigo-900 hover:bg-indigo-100"
              >
                + Tổng kết Tuyển sinh &amp; Đề xuất năm sau
              </button>
              <button
                type="button"
                onClick={() => {
                  setReportType('Báo cáo Tổng kết năm học');
                  setReportTitle(`Báo cáo Tổng kết & Phương hướng năm sau (${academicYear})`);
                  setInstructions(
                    'Tổng hợp số liệu theo từng mảng công tác và tư duy ngược từ dữ liệu để soạn thảo đầy đủ Báo cáo Tổng kết & Phương hướng nhiệm vụ trọng tâm năm sau chuẩn ĐHSP TP.HCM.'
                  );
                  setGenerateNarrativeReport(true);
                }}
                className="rounded border border-indigo-200 bg-indigo-50/70 px-2 py-1 text-[11px] font-medium text-indigo-900 hover:bg-indigo-100"
              >
                + Báo cáo Tổng kết chuẩn ĐHSP
              </button>
            </div>
          </div>
        </div>

        {/* Optional Multi-Tab Excel / Saved Report Template Attachment */}
        <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-3.5 space-y-3">
          <div className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
            <div>
              <p className="text-xs font-semibold text-slate-800">
                Điền trực tiếp vào Mẫu báo cáo có sẵn (tùy chọn)
              </p>
              <p className="text-[11px] text-slate-500">
                Chọn nhanh từ Thư viện Mẫu báo cáo đã lưu hoặc tải file mẫu (.xlsx, .docx, .pdf) để hệ thống tự thay lại số liệu vào đúng từng tab/cột.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              {savedTemplates.length > 0 && (
                <select
                  value={selectedSavedTemplateId}
                  onChange={(e) => void handleApplySavedTemplateToSynthesis(e.target.value)}
                  className="max-w-[240px] rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-800 focus:border-[var(--theme-primary)] focus:outline-none"
                >
                  <option value="">— Chọn mẫu đã lưu ({savedTemplates.length}) —</option>
                  {savedTemplates.map((tpl) => (
                    <option key={tpl.id} value={tpl.id}>
                      {tpl.name} ({tpl.category})
                    </option>
                  ))}
                </select>
              )}
              <button
                type="button"
                onClick={() => templateInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 self-start rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-100 whitespace-nowrap"
              >
                <FileSpreadsheet className="h-3.5 w-3.5 text-[var(--theme-primary)]" />
                <span>{vaultTemplateFile ? 'Đổi file mẫu' : 'Tải file mẫu mới'}</span>
              </button>
            </div>
            <input
              ref={templateInputRef}
              type="file"
              accept=".xlsx,.xls,.docx,.pdf,.csv"
              className="hidden"
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) {
                  setSelectedSavedTemplateId('');
                  void handleSelectVaultTemplateFile(f);
                }
                e.target.value = '';
              }}
            />
          </div>

          {vaultTemplateFile && (
            <div className="rounded-lg border border-slate-200 bg-white p-3 space-y-2.5">
              <div className="flex items-center justify-between gap-2">
                <div className="flex items-center gap-2 min-w-0">
                  {/\.(xlsx|xls|csv)$/i.test(vaultTemplateFile.name) ? (
                    <FileSpreadsheet className="h-4 w-4 shrink-0 text-emerald-700" />
                  ) : (
                    <FileText className="h-4 w-4 shrink-0 text-blue-700" />
                  )}
                  <span
                    className="truncate text-xs font-semibold text-slate-900"
                    title={vaultTemplateFile.name}
                  >
                    {vaultTemplateFile.name}
                  </span>
                  <span className="shrink-0 rounded bg-slate-100 px-1.5 py-0.5 text-[10px] font-medium text-slate-600">
                    .{vaultTemplateFile.name.split('.').pop()?.toLowerCase() || 'file'}
                  </span>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    setSelectedSavedTemplateId('');
                    void handleSelectVaultTemplateFile(null);
                  }}
                  className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-red-600"
                  title="Gỡ file mẫu"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              </div>

              {!/\.(xlsx|xls)$/i.test(vaultTemplateFile.name) && (
                <div className="rounded-md border border-blue-200 bg-blue-50/70 px-2.5 py-2 text-[11px] text-blue-900">
                  Tệp này không phải bảng tính Excel <span className="font-mono-num">.xlsx</span> nên không chia nhiều tab/sheet. Hệ thống sẽ điền trực tiếp theo nội dung tệp mẫu.
                </div>
              )}

              {isInspectingTemplate && (
                <div className="flex items-center gap-1.5 text-[11px] text-slate-500">
                  <Loader2 className="h-3 w-3 animate-spin" />
                  <span>Đang đọc danh sách tab trong file biểu mẫu...</span>
                </div>
              )}

              {vaultInspectError && !isInspectingTemplate && vaultTemplateSheets.length === 0 && (
                <div className="rounded-md border border-amber-200 bg-amber-50 px-2.5 py-2 text-[11px] text-amber-900 space-y-1.5">
                  <p>{vaultInspectError}</p>
                  {!/\.xls$/i.test(vaultTemplateFile.name) && (
                    <button
                      type="button"
                      onClick={() => void handleSelectVaultTemplateFile(vaultTemplateFile)}
                      className="rounded border border-amber-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-amber-900 hover:bg-amber-100"
                    >
                      Thử đọc lại danh sách tab
                    </button>
                  )}
                </div>
              )}

              {vaultTemplateSheets.length > 1 && (
                <div className="rounded-md border border-slate-200 bg-slate-50 p-2.5 space-y-2">
                  <div className="flex flex-wrap items-center justify-between gap-2 text-[11px]">
                    <span className="font-semibold text-slate-700">
                      Chọn các sheet/tab muốn cập nhật đồng loạt ({selectedVaultTemplateSheets.length}/
                      {vaultTemplateSheets.filter((s) => s.rowCount > 0).length} tab):
                    </span>
                    <div className="flex items-center gap-2.5">
                      <button
                        type="button"
                        onClick={() => {
                          const matched = computeMatchedTemplateSheets(
                            vaultTemplateSheets,
                            selectedIds,
                            extraFiles
                          );
                          if (matched.length > 0) setSelectedVaultTemplateSheets(matched);
                        }}
                        className="font-medium text-[var(--theme-primary-text)] hover:underline"
                      >
                        Khớp Kho Tổng
                      </button>
                      <button
                        type="button"
                        onClick={() =>
                          setSelectedVaultTemplateSheets(
                            vaultTemplateSheets.filter((s) => s.rowCount > 0).map((s) => s.sheetName)
                          )
                        }
                        className="font-medium text-slate-600 hover:underline"
                      >
                        Chọn hết
                      </button>
                      <button
                        type="button"
                        onClick={() => setSelectedVaultTemplateSheets([])}
                        className="font-medium text-slate-500 hover:underline"
                      >
                        Bỏ chọn
                      </button>
                    </div>
                  </div>
                  <div className="max-h-32 overflow-y-auto grid grid-cols-1 gap-1.5 sm:grid-cols-3">
                    {vaultTemplateSheets
                      .filter((s) => s.rowCount > 0)
                      .map((s) => {
                        const checked = selectedVaultTemplateSheets.includes(s.sheetName);
                        return (
                          <label
                            key={s.sheetName}
                            className={`flex items-center gap-1.5 rounded px-2 py-1 text-[11px] cursor-pointer ${
                              checked
                                ? 'bg-[var(--theme-primary-soft)] text-[var(--theme-primary-text)] font-medium'
                                : 'bg-white text-slate-700'
                            }`}
                          >
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={() =>
                                setSelectedVaultTemplateSheets((prev) =>
                                  prev.includes(s.sheetName)
                                    ? prev.filter((n) => n !== s.sheetName)
                                    : [...prev, s.sheetName]
                                )
                              }
                              className="rounded border-slate-300 text-[var(--theme-primary)]"
                            />
                            <span className="truncate">{s.sheetName}</span>
                            <span className="ml-auto text-[10px] opacity-75 shrink-0">
                              {s.rowCount}d
                            </span>
                          </label>
                        );
                      })}
                  </div>
                </div>
              )}

              <label className="flex items-start gap-2 text-[11px] leading-snug text-slate-700 cursor-pointer">
                <input
                  type="checkbox"
                  checked={strictTemplateMode}
                  onChange={(e) => setStrictTemplateMode(e.target.checked)}
                  className="mt-0.5 rounded border-slate-300 text-[var(--theme-primary)]"
                />
                <span>
                  Bám sát 100% mẫu cũ (chỉ điền đúng các cột và dòng của từng tab trong file mẫu, không tự chế thêm cột/dòng mới)
                </span>
              </label>
            </div>
          )}
        </div>

        <label className="flex items-start gap-2.5 rounded-lg border border-indigo-200 bg-indigo-50/45 px-3.5 py-2.5 cursor-pointer select-none hover:bg-indigo-50">
          <input
            type="checkbox"
            checked={generateNarrativeReport}
            onChange={(e) => setGenerateNarrativeReport(e.target.checked)}
            className="mt-0.5 h-4 w-4 rounded border-slate-300 text-indigo-700 focus:ring-indigo-600"
          />
          <div>
            <span className="text-xs font-semibold text-indigo-950">
              Viết kèm Báo cáo Tổng kết &amp; Đề xuất, kiến nghị năm sau (tư duy ngược từ số liệu Kho Tổng, xuất Word chuẩn ĐHSP TP.HCM)
            </span>
          </div>
        </label>

        <div className="flex flex-col gap-3 border-t border-slate-100 pt-3 sm:flex-row sm:items-center sm:justify-between">
          <div className="text-xs text-slate-600">
            Đang chọn{' '}
            <span className="font-mono-num font-semibold text-slate-900">
              {selectedIds.length}
            </span>{' '}
            bộ dữ liệu từ Kho Tổng ·{' '}
            <span className="font-mono-num font-semibold text-slate-900">
              {extraFiles.length}
            </span>{' '}
            tệp báo cáo mới
            {vaultTemplateSheets.length > 1 && selectedVaultTemplateSheets.length > 0 && (
              <>
                {' '}
                ·{' '}
                <span className="font-mono-num font-semibold text-[var(--theme-primary-text)]">
                  {selectedVaultTemplateSheets.length} tab mẫu
                </span>
              </>
            )}
          </div>
          <div className="flex flex-wrap items-center gap-2">
            {selectedIds.length > 0 && (
              <button
                type="button"
                onClick={() =>
                  void exportVaultDatasetsToExcel(
                    vaultItems.filter((item) => selectedIds.includes(item.id))
                  )
                }
                className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 py-2.5 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap"
                title="Tải toàn bộ các bộ dữ liệu đang tích chọn về một file Excel nhiều tab"
              >
                <Download className="h-3.5 w-3.5 text-[var(--theme-primary)]" />
                <span>Tải Excel ({selectedIds.length} bộ)</span>
              </button>
            )}
            <button
              type="submit"
              disabled={isSynthesizing || (selectedIds.length === 0 && extraFiles.length === 0)}
              className="inline-flex items-center justify-center gap-2 rounded-lg bg-[var(--theme-primary)] px-5 py-2.5 text-xs font-semibold text-white transition-colors hover:bg-[var(--theme-primary-hover)] disabled:opacity-50 whitespace-nowrap"
            >
              {isSynthesizing ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  <span>{progressMessage || 'Đang tổng hợp dữ liệu tổng...'}</span>
                </>
              ) : (
                <>
                  <Sparkles className="h-4 w-4" />
                  <span>
                    {vaultTemplateFile && selectedVaultTemplateSheets.length > 1
                      ? `Cập nhật ${selectedVaultTemplateSheets.length} tab vào file mẫu`
                      : vaultTemplateFile
                        ? `Điền số liệu vào mẫu (${reportType})`
                        : generateNarrativeReport
                          ? 'Tổng hợp số liệu & Viết Báo cáo Tổng kết'
                          : `Tổng hợp ${reportType}`}
                  </span>
                </>
              )}
            </button>
          </div>
        </div>
        </div>
      </form>

      {/* Saved Datasets Directory (Searchable & Scrollable for 100+ items) */}
      <div className="overflow-hidden rounded-xl border border-emerald-200 bg-white">
        <div className="flex flex-col gap-3 border-b border-emerald-100 bg-emerald-50/80 px-5 py-3.5 sm:flex-row sm:items-center sm:justify-between">
          <div>
            <h3 className="font-display text-sm font-bold text-emerald-950">
              Danh mục dữ liệu đã lưu trong Kho Tổng ({visibleItems.length}/{vaultItems.length})
            </h3>
            <p className="text-xs text-slate-600">
              Tìm kiếm, xem trước số liệu, tải từng bộ Excel hoặc xóa các bảng cũ không còn dùng.
            </p>
          </div>
          <div className="relative w-full sm:w-72">
            <Search className="pointer-events-none absolute left-2.5 top-2 h-3.5 w-3.5 text-slate-400" />
            <input
              type="text"
              value={vaultSearch}
              onChange={(e) => setVaultSearch(e.target.value)}
              placeholder="Tìm tên bảng, mảng, năm học..."
              className="w-full rounded-lg border border-emerald-200 bg-white py-1.5 pl-8 pr-7 text-xs text-slate-900 placeholder:text-slate-400 focus:border-emerald-600 focus:outline-none"
            />
            {vaultSearch && (
              <button
                type="button"
                onClick={() => setVaultSearch('')}
                className="absolute right-2 top-1.5 text-slate-400 hover:text-slate-700"
                aria-label="Xóa từ khóa tìm kiếm"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            )}
          </div>
        </div>

      {visibleItems.length === 0 ? (
        <div className="p-10 text-center">
          <Database className="mx-auto h-8 w-8 text-slate-400" />
          <h3 className="mt-3 font-display text-sm font-semibold text-slate-900">
            {vaultItems.length === 0
              ? 'Chưa có dữ liệu lưu trong Kho Dữ liệu Tổng'
              : 'Không tìm thấy bộ dữ liệu phù hợp'}
          </h3>
          <p className="mx-auto mt-1 max-w-md text-xs text-slate-500">
            {vaultItems.length === 0 ? (
              <>
                Sau khi tổng hợp một báo cáo (như Tuyển sinh, Bảo vệ, Đào tạo, Nghỉ học, Tốt nghiệp, Quy mô...), hãy bấm nút{' '}
                <strong>&ldquo;Lưu vào Kho Dữ liệu Tổng&rdquo;</strong> trên bảng kết quả để cất giữ dùng cho các lần tổng hợp sau.
              </>
            ) : (
              'Cô/Thầy thử xóa từ khóa tìm kiếm hoặc chọn tab "Tất cả" để xem toàn bộ dữ liệu đã lưu.'
            )}
          </p>
        </div>
      ) : (
        <div className="max-h-[520px] overflow-y-auto divide-y divide-slate-100">
          {visibleItems.map((item) => {
            const isChecked = selectedIds.includes(item.id);
            const isExpanded = expandedId === item.id;

            return (
              <div
                key={item.id}
                className={`transition-colors ${
                  isChecked ? 'bg-emerald-50/35' : 'bg-white hover:bg-slate-50/70'
                }`}
              >
                <div className="flex flex-col gap-3 px-5 py-3.5 sm:flex-row sm:items-center sm:justify-between">
                  <div className="flex items-start gap-3 min-w-0">
                    <button
                      type="button"
                      onClick={() => toggleSelect(item.id)}
                      className="mt-0.5 text-emerald-700 shrink-0"
                      aria-label={`Chọn ${item.title}`}
                    >
                      {isChecked ? (
                        <CheckSquare className="h-5 w-5" />
                      ) : (
                        <Square className="h-5 w-5 text-slate-400" />
                      )}
                    </button>
                    <div className="min-w-0">
                      <p className="text-sm font-semibold text-slate-900">{item.title}</p>
                      <div className="mt-1 flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs text-slate-500">
                        <span className={`font-semibold ${DOMAIN_TEXT_COLOR[item.domain]}`}>
                          Mảng: {item.domain}
                        </span>
                        <span aria-hidden="true">·</span>
                        <span>Năm học {item.academicYear}</span>
                        <span aria-hidden="true">·</span>
                        <span className="font-mono-num">{item.rows.length} dòng</span>
                        <span aria-hidden="true">·</span>
                        <span className="font-mono-num">
                          Lưu lúc {formatVietnameseDateTime(item.updatedAt)}
                        </span>
                      </div>
                    </div>
                  </div>

                  <div className="flex items-center gap-2 shrink-0 self-end sm:self-center">
                    <button
                      type="button"
                      onClick={() => void exportVaultDatasetsToExcel([item])}
                      className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 whitespace-nowrap"
                      title="Tải bộ dữ liệu này về máy dạng Excel (.xlsx)"
                    >
                      <Download className="h-3.5 w-3.5 text-[var(--theme-primary)]" />
                      <span>Tải Excel</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => setExpandedId(isExpanded ? null : item.id)}
                      className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 whitespace-nowrap"
                    >
                      {isExpanded ? (
                        <>
                          <ChevronUp className="h-3.5 w-3.5" />
                          <span>Thu gọn</span>
                        </>
                      ) : (
                        <>
                          <ChevronDown className="h-3.5 w-3.5" />
                          <span>Xem số liệu</span>
                        </>
                      )}
                    </button>
                    <button
                      type="button"
                      onClick={() => onDeleteVaultItem(item.id)}
                      className="rounded-lg border border-slate-200 p-1.5 text-slate-500 hover:border-red-200 hover:bg-red-50 hover:text-red-700"
                      title="Xóa khỏi Kho Dữ liệu Tổng"
                    >
                      <Trash2 className="h-4 w-4" />
                    </button>
                  </div>
                </div>

                {isExpanded && <VaultDatasetExpandedTable item={item} />}
              </div>
            );
          })}
        </div>
      )}
      </div>
        </>
      )}

      <GoogleSheetsImportModal
        isOpen={showGoogleSheetsModal}
        onClose={() => setShowGoogleSheetsModal(false)}
        defaultAcademicYear={quickImportYear}
        onImportedDatasets={(datasets, summary) => {
          onAddVaultItems?.(datasets, summary);
          setSelectedIds((prev) => Array.from(new Set([...datasets.map((d) => d.id), ...prev])));
          setVaultSection('datasets');
          setSheetsImportNotice(summary);
          setShowQuickImport(false);
        }}
      />
    </div>
  );
};
