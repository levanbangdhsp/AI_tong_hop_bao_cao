import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowLeft,
  BookOpen,
  BookmarkCheck,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Database,
  Download,
  Edit3,
  FileSpreadsheet,
  FileText,
  Globe,
  Image as ImageIcon,
  Layers,
  Link2,
  Loader2,
  Pause,
  Play,
  Plus,
  Printer,
  RefreshCw,
  Save,
  Search,
  Send,
  Sparkles,
  Square,
  Trash2,
  UploadCloud,
  X,
} from 'lucide-react';
import { HorizontalScrollFrame } from './HorizontalScrollFrame';
import {
  MASTER_DOMAINS,
  type CellStatus,
  type ExportMode,
  type MasterDatasetRecord,
  type MasterDomain,
  type NarrativeReportDocument,
  type ReportApprovalStatus,
  type ReportCell,
  type ReportRecord,
  type ReportRow,
  type SheetBatchProgressItem,
  type SynthesisControlState,
  type SynthesisNarrativeStepStatus,
} from '../types/report';
import {
  formatVietnameseDateTime,
  rowMatchesFilter,
  sheetMatchesDomainsOrText,
} from '../utils/storage';
import {
  exportNarrativeReportToWord,
  exportToExcel,
  exportToPdf,
  exportToWord,
} from '../utils/exporters';
import { loadTemplateFileForReport } from '../utils/templateStore';
import { isSessionOrNetworkMessage, warmUpSession } from '../utils/apiSession';
import { SessionRecoveryButtons } from './SessionRecoveryButtons';
import { VaultDatasetPicker } from './VaultDatasetPicker';
import { useResizableColumns } from '../utils/useResizableColumns';

interface CompletionNoticeEvent {
  reportId: string;
  hasNarrative: boolean;
  completedAt: number;
}

interface ReconciliationViewProps {
  report: ReportRecord;
  warnings?: string[];
  completionEvent?: CompletionNoticeEvent | null;
  onDismissCompletionNotice?: () => void;
  vaultItems?: MasterDatasetRecord[];
  onUpdateReport: (updated: ReportRecord) => void;
  onExplicitSaveToHistory: (updated: ReportRecord) => void;
  onCreateNew: () => void;
  onBackToBuilder?: () => void;
  onAppendSources: (params: {
    files: File[];
    urls: string[];
    instructions: string;
    selectedVaultIds?: string[];
    targetSheetName?: string;
    targetSheetNames?: string[];
    activeSheetIndex?: number;
  }) => Promise<{
    rowCount?: number;
    sheetCount?: number;
    yearsLabel?: string;
    majorsCount?: number;
    warnings?: string[];
    engine?: string;
  } | void>;
  isAppendingSources: boolean;
  appendingProgress?: string | null;
  onGenerateNarrativeReport?: (extraGuidance?: string) => Promise<void>;
  isGeneratingNarrative?: boolean;
  onSaveToMasterVault: (params: {
    domain: MasterDomain | 'auto';
    title: string;
  }) => void;
  onResumePendingSheets?: (extraFiles?: File[]) => Promise<void>;
  isResumingPending?: boolean;
  resumingProgress?: string | null;
  resumeBatchProgress?: SheetBatchProgressItem[];
  resumeControlState?: SynthesisControlState;
  resumeNarrativeStatus?: SynthesisNarrativeStepStatus;
  onPauseSynthesis?: () => void;
  onResumePausedSynthesis?: () => void;
  onStopSynthesis?: () => void;
  onOpenSubmitToSchool?: () => void;
}

type TableFilter = 'all' | 'synthesized' | 'conflict' | 'missing';

interface EditingCellTarget {
  rowId: string;
  columnId: string;
  columnLabel: string;
  rowSection: string;
  cell: ReportCell;
  reconciliationNote: string;
}

const CELL_STYLES: Record<
  CellStatus,
  {
    bgClass: string;
    textClass: string;
    label: string;
    badgeClass: string;
  }
> = {
  matched: {
    bgClass: 'bg-white',
    textClass: 'text-[#0F172A]',
    label: 'Khớp biểu mẫu',
    badgeClass: 'text-slate-500',
  },
  synthesized: {
    bgClass: 'bg-[#E6F4EA]',
    textClass: 'text-[#137333]',
    label: 'Mới tổng hợp',
    badgeClass: 'text-[#137333]',
  },
  conflict: {
    bgClass: 'bg-[#FEF7E0]',
    textClass: 'text-[#B06000]',
    label: 'Cần xem lại',
    badgeClass: 'text-[#C5221F]',
  },
  missing: {
    bgClass: 'bg-[#F1F3F4]',
    textClass: 'text-[#5F6368]',
    label: 'Chưa có dữ liệu',
    badgeClass: 'text-[#5F6368]',
  },
};

export const ReconciliationView: React.FC<ReconciliationViewProps> = ({
  report,
  warnings,
  completionEvent,
  onDismissCompletionNotice,
  vaultItems = [],
  onUpdateReport,
  onExplicitSaveToHistory,
  onCreateNew,
  onBackToBuilder,
  onAppendSources,
  isAppendingSources,
  appendingProgress,
  onGenerateNarrativeReport,
  isGeneratingNarrative = false,
  onSaveToMasterVault,
  onResumePendingSheets,
  isResumingPending = false,
  resumingProgress,
  resumeBatchProgress = [],
  resumeControlState = 'idle',
  resumeNarrativeStatus = 'none',
  onPauseSynthesis,
  onResumePausedSynthesis,
  onStopSynthesis,
  onOpenSubmitToSchool,
}) => {
  const resumeFilesInputRef = useRef<HTMLInputElement | null>(null);
  const [resumeExtraFiles, setResumeExtraFiles] = useState<File[]>([]);
  const [viewMode, setViewMode] = useState<'table' | 'narrative'>(() =>
    completionEvent &&
    completionEvent.reportId === report.id &&
    completionEvent.hasNarrative &&
    Boolean(report.narrativeReport)
      ? 'narrative'
      : 'table'
  );
  const [includeAppendixInWord, setIncludeAppendixInWord] = useState(true);
  const [showCompletionBanner, setShowCompletionBanner] = useState(() =>
    Boolean(completionEvent && completionEvent.reportId === report.id)
  );
  const topContainerRef = useRef<HTMLDivElement | null>(null);
  const [filter, setFilter] = useState<TableFilter>('all');
  const [tableSearch, setTableSearch] = useState('');
  const [exportMode, setExportMode] = useState<ExportMode>('review');
  const [exportingType, setExportingType] = useState<'excel' | 'word' | 'pdf' | 'narrative-word' | null>(null);
  const [exportError, setExportError] = useState<string | null>(null);
  const [showNarrativeModal, setShowNarrativeModal] = useState(false);
  const [narrativeGuidanceDraft, setNarrativeGuidanceDraft] = useState('');
  const [narrativeError, setNarrativeError] = useState<string | null>(null);
  const [isEditingNarrative, setIsEditingNarrative] = useState(false);
  const [draftNarrative, setDraftNarrative] = useState<NarrativeReportDocument | null>(null);
  const [saveToast, setSaveToast] = useState(false);
  const [showInstructionsReview, setShowInstructionsReview] = useState(true);
  const [isEditingDirective, setIsEditingDirective] = useState(false);
  const [draftDirective, setDraftDirective] = useState(report.instructions || '');

  const [editingCell, setEditingCell] = useState<EditingCellTarget | null>(null);
  const [isEditingTitle, setIsEditingTitle] = useState(false);
  const [draftTitle, setDraftTitle] = useState(report.title);
  const [hasStoredTemplateFile, setHasStoredTemplateFile] = useState(false);
  const [hasStoredExcelTemplate, setHasStoredExcelTemplate] = useState(false);
  const [fillTemplateDirectly, setFillTemplateDirectly] = useState(true);
  const [activeSheetIndex, setActiveSheetIndex] = useState(0);
  const [storedTemplateSheets, setStoredTemplateSheets] = useState<
    Array<{ sheetName: string; rowCount: number; emptyColCount: number }>
  >([]);

  // Incremental update panel state
  const [showAppendPanel, setShowAppendPanel] = useState(false);
  const [appendFiles, setAppendFiles] = useState<File[]>([]);
  const [appendUrlInput, setAppendUrlInput] = useState('');
  const [appendUrls, setAppendUrls] = useState<string[]>([]);
  const [appendInstructions, setAppendInstructions] = useState('');
  const [appendVaultIds, setAppendVaultIds] = useState<string[]>([]);
  const [appendTargetSheet, setAppendTargetSheet] = useState<string>('__CURRENT__');
  const [appendMultiSheets, setAppendMultiSheets] = useState<string[]>([]);
  const [appendError, setAppendError] = useState<string | null>(null);
  const [appendElapsedSec, setAppendElapsedSec] = useState(0);
  const [appendStoppedPct, setAppendStoppedPct] = useState<number | null>(null);
  const [appendStoppedSec, setAppendStoppedSec] = useState<number>(0);
  const [appendStoppedStage, setAppendStoppedStage] = useState<string>('');
  const [appendDoneSummary, setAppendDoneSummary] = useState<{
    rowCount?: number;
    sheetCount?: number;
    yearsLabel?: string;
    majorsCount?: number;
    warnings: string[];
    elapsedSec: number;
  } | null>(null);
  const appendInputRef = useRef<HTMLInputElement | null>(null);
  const appendPanelRef = useRef<HTMLFormElement | null>(null);
  const appendBottomErrorRef = useRef<HTMLDivElement | null>(null);
  const appendLastProgressRef = useRef<{ pct: number; sec: number; stage: string }>({
    pct: 0,
    sec: 0,
    stage: '',
  });

  const appendingProgressRef = useRef(appendingProgress);
  appendingProgressRef.current = appendingProgress;

  useEffect(() => {
    if (!isAppendingSources) {
      return;
    }
    setAppendElapsedSec(0);
    setAppendStoppedPct(null);
    setAppendStoppedSec(0);
    setAppendStoppedStage('');
    appendLastProgressRef.current = {
      pct: 18,
      sec: 0,
      stage: appendingProgressRef.current || 'Đang gửi & đọc cấu trúc dữ liệu...',
    };
    const timer = window.setInterval(() => {
      setAppendElapsedSec((prev) => {
        const nextSec = prev + 1;
        const curText = appendingProgressRef.current || '';
        const tabMatch = curText.match(/(\d+)\s*\/\s*(\d+)/);
        let pct = 18;
        let stage = curText || 'Đang chuẩn bị dữ liệu nguồn...';
        if (tabMatch) {
          const curr = Number(tabMatch[1]);
          const total = Math.max(1, Number(tabMatch[2]));
          const base = ((curr - 1) / total) * 100;
          const stepSpan = 100 / total;
          pct = Math.min(96, Math.max(8, Math.round(base + stepSpan * Math.min(0.88, nextSec / 25))));
        } else if (nextSec < 3) {
          pct = 18;
          stage = curText || 'Đang gửi & đọc cấu trúc dữ liệu...';
        } else if (nextSec < 10) {
          pct = 42;
          stage = curText || 'Đang đối chiếu cột & danh sách ngành...';
        } else if (nextSec < 25) {
          pct = 68;
          stage = curText || 'Đang tổng hợp số liệu từng dòng...';
        } else if (nextSec < 50) {
          pct = 84;
          stage = curText || 'Đang hoàn tất & kiểm tra đủ dòng...';
        } else {
          pct = Math.min(94, 84 + Math.floor((nextSec - 50) / 8));
          stage = curText || 'Vẫn đang xử lý bảng dữ liệu lớn, vui lòng chờ thêm chút...';
        }
        appendLastProgressRef.current = { pct, sec: nextSec, stage };
        return nextSec;
      });
    }, 1000);
    return () => window.clearInterval(timer);
  }, [isAppendingSources]);

  useEffect(() => {
    if (appendError || appendDoneSummary) {
      window.requestAnimationFrame(() => {
        appendBottomErrorRef.current?.scrollIntoView({ behavior: 'smooth', block: 'center' });
      });
    }
  }, [appendError, appendDoneSummary]);

  const getMatchedReportVaultIds = (): string[] => {
    const vaultSourceNames = report.sources
      .filter((s) => s.kind === 'vault')
      .map((s) => s.name);
    if (vaultSourceNames.length === 0 || vaultItems.length === 0) return [];
    return vaultItems
      .filter((v) => {
        const exactTag = `[Kho Tổng - ${v.domain}] ${v.title} (${v.academicYear})`;
        return vaultSourceNames.some((sn) => sn === exactTag || sn.includes(v.title));
      })
      .map((v) => v.id);
  };

  const openAppendPanelWithContext = (overrideDirective?: string) => {
    setExportMode('review');
    setAppendInstructions(
      overrideDirective !== undefined ? overrideDirective : report.instructions || ''
    );
    if (appendVaultIds.length === 0) {
      const matchedIds = getMatchedReportVaultIds();
      if (matchedIds.length > 0) {
        setAppendVaultIds(matchedIds);
      }
    }
    setAppendError(null);
    setShowAppendPanel(true);
    setTimeout(() => {
      appendPanelRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }, 60);
  };

  // Master Vault save modal state
  const [showVaultModal, setShowVaultModal] = useState(false);
  const [vaultTitle, setVaultTitle] = useState(report.title);
  const [vaultDomain, setVaultDomain] = useState<MasterDomain | 'auto'>('auto');

  const hasSheetTabs = Boolean(report.sheets && report.sheets.length > 0);
  const safeSheetIdx = hasSheetTabs ? Math.min(activeSheetIndex, report.sheets!.length - 1) : 0;
  const activeSheet = hasSheetTabs ? report.sheets![safeSheetIdx] : null;
  const activeColumns = activeSheet ? activeSheet.columns : report.columns;
  const activeRows = activeSheet ? activeSheet.rows : report.rows;

  const [compactLines, setCompactLines] = useState(false);
  const {
    tableRef: reportTableRef,
    colWidths: reportColWidths,
    hasCustomWidths: hasReportCustomWidths,
    startResize: startReportColResize,
    applyCompactPreset: applyReportCompactPreset,
    resetWidths: resetReportColWidths,
    getTotalTableWidth: getReportTotalWidth,
  } = useResizableColumns(`report_${report.id}_${safeSheetIdx}`);

  useEffect(() => {
    let active = true;
    const sheetPayloads =
      report.sheets && report.sheets.length > 0
        ? report.sheets
        : [{ columns: report.columns, rows: report.rows }];
    const hasCoords = sheetPayloads.some(
      (sp) =>
        sp.columns.some((c) => Boolean(c.colLetter)) &&
        sp.rows.some((r) => typeof r.excelRow === 'number')
    );
    loadTemplateFileForReport(report.id).then(async (res) => {
      if (!active) return;
      setHasStoredTemplateFile(Boolean(res));
      const isXlsx = Boolean(res && /\.xlsx$/i.test(res.fileName));
      setHasStoredExcelTemplate(isXlsx && hasCoords);
      if (isXlsx && res) {
        try {
          await warmUpSession(false);
          const fd = new FormData();
          fd.append(
            'templateFile',
            new File([res.buffer], res.fileName, {
              type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            })
          );
          const inspectRes = await fetch('/api/inspect-template', {
            method: 'POST',
            body: fd,
            credentials: 'same-origin',
            redirect: 'manual',
          });
          if (
            inspectRes.type !== 'opaqueredirect' &&
            inspectRes.ok &&
            (inspectRes.headers.get('content-type') || '').includes('application/json')
          ) {
            const data = (await inspectRes.json()) as {
              isExcel?: boolean;
              sheets?: Array<{ sheetName: string; rowCount: number; emptyColCount: number }>;
            };
            if (active && data.isExcel && Array.isArray(data.sheets)) {
              setStoredTemplateSheets(data.sheets);
            }
          }
        } catch {
          // ignore optional sheet inspection error
        }
      } else {
        setStoredTemplateSheets([]);
      }
    });
    return () => {
      active = false;
    };
  }, [report.id, activeColumns, activeRows]);

  const hasNarrativeDoc = Boolean(report.narrativeReport);
  useEffect(() => {
    if (completionEvent && completionEvent.reportId === report.id) {
      setViewMode(completionEvent.hasNarrative && hasNarrativeDoc ? 'narrative' : 'table');
      setShowCompletionBanner(true);
      requestAnimationFrame(() => {
        if (topContainerRef.current) {
          topContainerRef.current.scrollIntoView({ behavior: 'smooth', block: 'start' });
        } else {
          window.scrollTo({ top: 0, behavior: 'smooth' });
        }
      });
    } else {
      setShowCompletionBanner(false);
    }
  }, [
    completionEvent?.completedAt,
    completionEvent?.reportId,
    completionEvent?.hasNarrative,
    report.id,
    hasNarrativeDoc,
  ]);

  const stats = useMemo(() => {
    const totalRows = activeRows.length;
    let matchedRows = 0;
    let synthesizedRows = 0;
    let conflictRows = 0;
    let missingRows = 0;

    for (const row of activeRows) {
      const statuses = Object.values(row.cells).map((c) => c.status);
      if (statuses.includes('conflict')) conflictRows++;
      else if (statuses.includes('synthesized')) synthesizedRows++;
      else if (statuses.includes('missing')) missingRows++;
      else matchedRows++;
    }
    return { totalRows, matchedRows, synthesizedRows, conflictRows, missingRows };
  }, [activeRows]);

  const filteredRows = useMemo(() => {
    const q = tableSearch.trim().toLowerCase();
    return activeRows.filter((row) => {
      if (!rowMatchesFilter(row, filter)) return false;
      if (q) {
        const inSection = row.section.toLowerCase().includes(q);
        const inNote = row.reconciliationNote.toLowerCase().includes(q);
        const inCells = Object.values(row.cells).some((c) =>
          c.value.toLowerCase().includes(q)
        );
        return inSection || inNote || inCells;
      }
      return true;
    });
  }, [activeRows, filter, tableSearch]);

  const groupedSections = useMemo(() => {
    const groups: Array<{ section: string; items: ReportRow[] }> = [];
    const map = new Map<string, ReportRow[]>();
    for (const r of filteredRows) {
      const sec = r.section || 'Nội dung tổng hợp';
      if (!map.has(sec)) {
        const list: ReportRow[] = [];
        map.set(sec, list);
        groups.push({ section: sec, items: list });
      }
      map.get(sec)!.push(r);
    }
    return groups;
  }, [filteredRows]);

  const commitActiveSheetRows = (nextRows: ReportRow[]) => {
    const now = new Date().toISOString();
    if (report.sheets && report.sheets.length > 0) {
      const nextSheets = report.sheets.map((s, idx) =>
        idx === safeSheetIdx ? { ...s, rows: nextRows } : s
      );
      onUpdateReport({
        ...report,
        sheets: nextSheets,
        rows: safeSheetIdx === 0 ? nextRows : report.rows,
        updatedAt: now,
      });
      return;
    }
    onUpdateReport({
      ...report,
      rows: nextRows,
      updatedAt: now,
    });
  };

  const handleToggleApproval = () => {
    const nextStatus: ReportApprovalStatus =
      report.status === 'Đã duyệt' ? 'Cần rà soát' : 'Đã duyệt';
    onUpdateReport({
      ...report,
      status: nextStatus,
      updatedAt: new Date().toISOString(),
    });
  };

  const handleSaveTitle = () => {
    const trimmed = draftTitle.trim();
    if (trimmed) {
      onUpdateReport({
        ...report,
        title: trimmed,
        updatedAt: new Date().toISOString(),
      });
    }
    setIsEditingTitle(false);
  };

  const handleSaveCellEdit = () => {
    if (!editingCell) return;
    const nextRows = activeRows.map((r) => {
      if (r.id !== editingCell.rowId) return r;
      return {
        ...r,
        reconciliationNote: editingCell.reconciliationNote,
        cells: {
          ...r.cells,
          [editingCell.columnId]: {
            value: editingCell.cell.value,
            status: editingCell.cell.status,
            note: editingCell.cell.note,
          },
        },
      };
    });

    commitActiveSheetRows(nextRows);
    setEditingCell(null);
  };

  const handleDeleteRow = (rowId: string) => {
    commitActiveSheetRows(activeRows.filter((r) => r.id !== rowId));
  };

  const handleAddRow = () => {
    const lastSection =
      activeRows[activeRows.length - 1]?.section || 'Bổ sung chỉ tiêu';
    const newCells: Record<string, ReportCell> = {};
    activeColumns.forEach((col, idx) => {
      newCells[col.id] = {
        value: idx === 0 ? 'Chỉ tiêu mới bổ sung' : '—',
        status: 'synthesized',
        note: '[Chuyên viên nhập bổ sung]',
      };
    });

    const newRow: ReportRow = {
      id: `row_${Date.now()}`,
      section: lastSection,
      sheetName: activeSheet?.sheetName,
      cells: newCells,
      reconciliationNote: '[Chuyên viên bổ sung thủ công]',
    };

    commitActiveSheetRows([...activeRows, newRow]);
  };

  const handleSaveToHistoryClick = () => {
    const updated = { ...report, updatedAt: new Date().toISOString() };
    onExplicitSaveToHistory(updated);
    setSaveToast(true);
    setTimeout(() => setSaveToast(false), 2400);
  };

  const handleAddAppendUrl = () => {
    const candidates = appendUrlInput
      .split(/[\n,\s]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    if (candidates.length === 0) return;

    const validAdded: string[] = [];
    for (const c of candidates) {
      try {
        const parsed = new URL(c);
        if (parsed.protocol === 'http:' || parsed.protocol === 'https:') {
          if (!appendUrls.includes(c) && !validAdded.includes(c)) {
            validAdded.push(c);
          }
        }
      } catch {
        setAppendError(`Liên kết không hợp lệ (cần có https:// hoặc http://): ${c}`);
        return;
      }
    }

    if (validAdded.length > 0) {
      setAppendUrls((prev) => [...prev, ...validAdded]);
      setAppendUrlInput('');
      setAppendError(null);
    }
  };

  const computeMatchedAppendSheets = (
    vaultIds: string[],
    files: File[],
    instructionsText = appendInstructions
  ): string[] => {
    const chosenVault = vaultItems.filter((v) => vaultIds.includes(v.id));
    const domains = Array.from(new Set(chosenVault.map((v) => v.domain)));
    const hints = [
      instructionsText,
      ...chosenVault.map((v) => v.title),
      ...files.map((f) => f.name),
    ]
      .filter(Boolean)
      .join(' ');
    return storedTemplateSheets
      .filter((s) => s.rowCount > 0 && sheetMatchesDomainsOrText(s.sheetName, domains, hints))
      .map((s) => s.sheetName);
  };

  const getMissingAppendSheets = (): string[] => {
    const existingSet = new Set(
      (report.sheets || []).map((s) => s.sheetName.trim().toLowerCase())
    );
    return storedTemplateSheets
      .filter((s) => s.rowCount > 0 && !existingSet.has(s.sheetName.trim().toLowerCase()))
      .map((s) => s.sheetName);
  };

  const handleSubmitAppendSources = async (e: React.FormEvent) => {
    e.preventDefault();
    setAppendError(null);

    let finalUrls = [...appendUrls];
    if (appendUrlInput.trim()) {
      const pending = appendUrlInput
        .split(/[\n,\s]+/)
        .map((s) => s.trim())
        .filter(Boolean);
      for (const c of pending) {
        try {
          const parsed = new URL(c);
          if ((parsed.protocol === 'http:' || parsed.protocol === 'https:') && !finalUrls.includes(c)) {
            finalUrls.push(c);
          }
        } catch {
          setAppendError(`Liên kết không hợp lệ: ${c}`);
          return;
        }
      }
    }

    if (appendFiles.length === 0 && finalUrls.length === 0 && appendVaultIds.length === 0) {
      setAppendError(
        'Vui lòng chọn ít nhất một tệp dữ liệu, liên kết Web hoặc dữ liệu từ Kho Tổng để cập nhật.'
      );
      return;
    }

    if (appendTargetSheet === '__MULTI_SHEETS__' && appendMultiSheets.length === 0) {
      setAppendError('Vui lòng tích chọn ít nhất 1 sheet/tab muốn cập nhật.');
      return;
    }

    let resolvedSingleSheet: string | undefined =
      appendTargetSheet !== '__CURRENT__' && appendTargetSheet !== '__MULTI_SHEETS__'
        ? appendTargetSheet
        : undefined;
    let resolvedMultiSheets: string[] | undefined =
      appendTargetSheet === '__MULTI_SHEETS__' ? appendMultiSheets : undefined;

    if (appendTargetSheet === '__CURRENT__' && storedTemplateSheets.length > 1) {
      const matched = computeMatchedAppendSheets(
        appendVaultIds,
        appendFiles,
        appendInstructions
      );
      if (matched.length >= 2) {
        resolvedMultiSheets = matched;
      }
    }

    setAppendDoneSummary(null);
    try {
      const outcome = await onAppendSources({
        files: appendFiles,
        urls: finalUrls,
        instructions: appendInstructions.trim(),
        selectedVaultIds: appendVaultIds.length > 0 ? appendVaultIds : undefined,
        targetSheetName: resolvedSingleSheet,
        targetSheetNames: resolvedMultiSheets,
        activeSheetIndex: safeSheetIdx,
      });
      const outcomeWarnings = outcome?.warnings || [];
      if (outcomeWarnings.length === 0) {
        setAppendFiles([]);
        setAppendUrls([]);
        setAppendUrlInput('');
        setAppendInstructions('');
        setAppendVaultIds([]);
        setAppendTargetSheet('__CURRENT__');
        setAppendMultiSheets([]);
      }
      setAppendStoppedPct(null);
      setAppendStoppedSec(0);
      setAppendStoppedStage('');
      setAppendDoneSummary({
        rowCount: outcome?.rowCount,
        sheetCount: outcome?.sheetCount,
        yearsLabel: outcome?.yearsLabel,
        majorsCount: outcome?.majorsCount,
        warnings: outcomeWarnings,
        elapsedSec: appendLastProgressRef.current.sec,
      });
    } catch (err) {
      const snap = appendLastProgressRef.current;
      setAppendStoppedPct(snap.pct > 0 ? snap.pct : null);
      setAppendStoppedSec(snap.sec);
      setAppendStoppedStage(snap.stage);
      setAppendDoneSummary(null);
      setAppendError(
        err instanceof Error ? err.message : 'Không thể cập nhật dữ liệu. Vui lòng thử lại.'
      );
    }
  };

  const handleOpenVaultModal = () => {
    setVaultTitle(report.title);
    setVaultDomain('auto');
    setShowVaultModal(true);
  };

  const handleConfirmSaveToVault = (e: React.FormEvent) => {
    e.preventDefault();
    onSaveToMasterVault({
      domain: vaultDomain,
      title: vaultTitle.trim() || report.title,
    });
    setShowVaultModal(false);
  };

  const runExport = async (kind: 'excel' | 'word' | 'pdf' | 'narrative-word') => {
    setExportError(null);
    setExportingType(kind);
    try {
      if (kind === 'excel') {
        await exportToExcel(report, exportMode, {
          fillTemplateDirectly: hasStoredExcelTemplate && fillTemplateDirectly,
        });
      }
      if (kind === 'word') await exportToWord(report, exportMode);
      if (kind === 'pdf') await exportToPdf(report, exportMode);
      if (kind === 'narrative-word') {
        await exportNarrativeReportToWord(report, 'official', {
          includeAppendix: includeAppendixInWord,
        });
      }
    } catch (err) {
      console.error('Export error:', err);
      setExportError(
        err instanceof Error ? err.message : 'Không thể xuất tệp. Vui lòng thử lại.'
      );
    } finally {
      setExportingType(null);
    }
  };

  const handleConfirmGenerateNarrative = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!onGenerateNarrativeReport) return;
    setNarrativeError(null);
    try {
      await onGenerateNarrativeReport(narrativeGuidanceDraft);
      setShowNarrativeModal(false);
      setIsEditingNarrative(false);
      setViewMode('narrative');
    } catch (err) {
      setNarrativeError(
        err instanceof Error
          ? err.message
          : 'Không thể soạn thảo Báo cáo Tổng kết lúc này. Thầy vui lòng thử lại.'
      );
    }
  };

  const handleStartEditNarrative = () => {
    if (!report.narrativeReport) return;
    setDraftNarrative(JSON.parse(JSON.stringify(report.narrativeReport)) as NarrativeReportDocument);
    setIsEditingNarrative(true);
  };

  const handleSaveNarrativeEdits = () => {
    if (!draftNarrative) return;
    onUpdateReport({
      ...report,
      narrativeReport: {
        ...draftNarrative,
        generatedAt: new Date().toISOString(),
      },
      updatedAt: new Date().toISOString(),
    });
    setIsEditingNarrative(false);
    setDraftNarrative(null);
  };

  const showReconciliationCol = exportMode === 'review';

  const totalReportRows = useMemo(() => {
    if (report.sheets && report.sheets.length > 0) {
      return report.sheets.reduce((sum, s) => sum + s.rows.length, 0);
    }
    return report.rows.length;
  }, [report.sheets, report.rows]);

  const totalReportTables = report.sheets && report.sheets.length > 0 ? report.sheets.length : 1;

  return (
    <div ref={topContainerRef} className="min-w-0 space-y-5 pb-14">
      {/* Checkpoint Resume Banner when a multi-sheet batch paused mid-way */}
      {report.pipelineState && report.pipelineState.pendingSheetNames.length > 0 && (
        <div
          role="status"
          aria-live="polite"
          className="rounded-xl border border-amber-200 bg-amber-50/75 px-5 py-4 space-y-3"
        >
          <div className="flex flex-col gap-3 lg:flex-row lg:items-start lg:justify-between">
            <div className="flex items-start gap-3 min-w-0">
              <AlertTriangle className="mt-0.5 h-5 w-5 text-amber-700 shrink-0" />
              <div className="min-w-0 space-y-1">
                <p className="font-display text-sm font-bold text-slate-900">
                  Đã lưu an toàn{' '}
                  <span className="font-mono-num">
                    {report.sheets?.length || 1}/{report.pipelineState.totalPlannedSheets}
                  </span>{' '}
                  bảng — còn{' '}
                  <span className="font-mono-num">
                    {report.pipelineState.pendingSheetNames.length}
                  </span>{' '}
                  bảng chưa hoàn tất
                </p>
                <p className="text-xs text-slate-700 leading-relaxed">
                  Các bảng chờ chạy tiếp:{' '}
                  <span className="font-medium text-slate-900">
                    {report.pipelineState.pendingSheetNames.join(' · ')}
                  </span>
                  {report.pipelineState.failedSheets?.[0]?.error && (
                    <>
                      <span className="mx-1.5 text-slate-400" aria-hidden="true">·</span>
                      <span className="text-amber-900">
                        Lý do tạm dừng: {report.pipelineState.failedSheets[0].error}
                      </span>
                    </>
                  )}
                </p>
                {resumeExtraFiles.length > 0 && (
                  <p className="text-[11px] text-emerald-800 font-medium">
                    Đã đính kèm thêm {resumeExtraFiles.length} tệp nguồn: {resumeExtraFiles.map((f) => f.name).join(', ')}
                  </p>
                )}
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2 min-w-0 lg:shrink-0">
              <input
                ref={resumeFilesInputRef}
                type="file"
                multiple
                accept=".xlsx,.xls,.csv,.docx,.doc,.pdf,.jpg,.jpeg,.png,.webp"
                className="hidden"
                onChange={(e) => {
                  if (e.target.files) {
                    setResumeExtraFiles(Array.from(e.target.files));
                  }
                  e.target.value = '';
                }}
              />
              {onResumePendingSheets && (
                <>
                  <button
                    type="button"
                    disabled={isResumingPending}
                    onClick={() => resumeFilesInputRef.current?.click()}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-amber-300 bg-white px-3 py-2 text-xs font-medium text-slate-800 hover:bg-amber-50 disabled:opacity-60 whitespace-nowrap shrink-0"
                    title="Chọn lại tệp nguồn ngoài nếu bộ nhớ tạm trên máy chủ đã hết hạn hoặc muốn bổ sung tệp"
                  >
                    <UploadCloud className="h-3.5 w-3.5 text-amber-700" />
                    <span>{resumeExtraFiles.length > 0 ? `Đổi tệp (${resumeExtraFiles.length})` : 'Đính kèm lại tệp nguồn'}</span>
                  </button>
                  <button
                    type="button"
                    disabled={isResumingPending}
                    onClick={() => {
                      const filesToPass = [...resumeExtraFiles];
                      void onResumePendingSheets(filesToPass).then(() => {
                        setResumeExtraFiles([]);
                      });
                    }}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-amber-700 px-3.5 py-2 text-xs font-semibold text-white transition-colors hover:bg-amber-800 disabled:opacity-60 whitespace-nowrap shrink-0"
                  >
                    {isResumingPending ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    ) : (
                      <RefreshCw className="h-3.5 w-3.5" />
                    )}
                    <span>
                      {isResumingPending
                        ? resumingProgress || 'Đang chạy tiếp...'
                        : `Chạy tiếp ${report.pipelineState.pendingSheetNames.length} bảng còn thiếu`}
                    </span>
                  </button>
                </>
              )}
              <button
                type="button"
                disabled={isResumingPending}
                onClick={() =>
                  onUpdateReport({
                    ...report,
                    pipelineState: undefined,
                    updatedAt: new Date().toISOString(),
                  })
                }
                aria-label="Bỏ qua phần còn lại"
                title="Đóng thông báo này"
                className="rounded-lg p-1.5 text-slate-500 hover:bg-amber-100 hover:text-slate-800 shrink-0"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
          </div>

          {isResumingPending && resumeBatchProgress.length > 0 && (() => {
            const totalPlanned = report.pipelineState.totalPlannedSheets || (report.sheets?.length || 0) + resumeBatchProgress.length;
            const remainingNow = report.pipelineState.pendingSheetNames.length;
            const completedOverall = Math.max(0, totalPlanned - remainingNow);
            const hasNarr = resumeNarrativeStatus !== 'none';
            const narrDone = resumeNarrativeStatus === 'done' ? 1 : 0;
            const totalSteps = totalPlanned + (hasNarr ? 1 : 0);
            const doneSteps = completedOverall + narrDone;
            const pct = totalSteps > 0 ? Math.min(100, Math.round((doneSteps / totalSteps) * 100)) : 0;
            const isPaused = resumeControlState === 'paused';
            const isPausing = resumeControlState === 'pausing';
            const isMultiPending = resumeBatchProgress.length > 1;

            return (
              <div className="space-y-2.5 rounded-lg border border-amber-200 bg-white p-3">
                <div className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
                  <div className="min-w-0">
                    <p className="text-xs font-semibold text-slate-900">
                      {resumingProgress || 'Đang chạy tiếp các bảng còn thiếu...'}
                    </p>
                    <p className="text-[11px] text-slate-500 font-mono-num">
                      Tiến độ chung: {completedOverall}/{totalPlanned} bảng
                      {hasNarr && (
                        <> · Báo cáo Tổng kết: {resumeNarrativeStatus === 'done' ? 'Xong' : resumeNarrativeStatus === 'running' ? 'Đang soạn' : 'Chờ lượt'}</>
                      )}
                      {' '}· {pct}%
                    </p>
                  </div>
                  <div className="flex flex-wrap items-center gap-2 shrink-0">
                    {isMultiPending && isPaused && onResumePausedSynthesis && (
                      <button
                        type="button"
                        onClick={onResumePausedSynthesis}
                        className="inline-flex items-center gap-1.5 rounded-lg bg-[var(--theme-primary)] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[var(--theme-primary-hover)] whitespace-nowrap shrink-0"
                      >
                        <Play className="h-3.5 w-3.5" />
                        <span>Chạy tiếp</span>
                      </button>
                    )}
                    {isMultiPending && !isPaused && onPauseSynthesis && (
                      <button
                        type="button"
                        disabled={isPausing}
                        onClick={onPauseSynthesis}
                        className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-50 disabled:opacity-60 whitespace-nowrap shrink-0"
                      >
                        <Pause className="h-3.5 w-3.5 text-amber-700" />
                        <span>{isPausing ? 'Đang chờ lưu...' : 'Tạm dừng'}</span>
                      </button>
                    )}
                    {onStopSynthesis && (
                      <button
                        type="button"
                        onClick={onStopSynthesis}
                        className="inline-flex items-center gap-1.5 rounded-lg border border-rose-200 bg-white px-3 py-1.5 text-xs font-medium text-rose-700 hover:bg-rose-50 whitespace-nowrap shrink-0"
                      >
                        <Square className="h-3 w-3" />
                        <span>Ngưng &amp; thêm nguồn</span>
                      </button>
                    )}
                  </div>
                </div>

                <div className="h-2 w-full overflow-hidden rounded-full bg-amber-100">
                  <div
                    className={`h-full rounded-full transition-all duration-300 ${
                      isPaused || isPausing ? 'bg-amber-600' : 'bg-[var(--theme-primary)]'
                    }`}
                    style={{ width: `${Math.max(pct, isPaused ? 0 : 4)}%` }}
                  />
                </div>

                <div className="divide-y divide-amber-200/70 rounded-lg border border-amber-200/80">
                  {resumeBatchProgress.map((item, idx) => (
                    <div
                      key={`${item.sheetName}-${idx}`}
                      className="flex items-center justify-between gap-2 px-3 py-1.5 text-xs"
                    >
                      <div className="flex items-center gap-2 min-w-0">
                        {item.status === 'done' ? (
                          <CheckCircle2 className="h-3.5 w-3.5 text-emerald-700 shrink-0" />
                        ) : item.status === 'running' ? (
                          <Loader2 className="h-3.5 w-3.5 animate-spin text-[var(--theme-primary)] shrink-0" />
                        ) : item.status === 'error' ? (
                          <AlertTriangle className="h-3.5 w-3.5 text-amber-700 shrink-0" />
                        ) : (
                          <span className="h-2 w-2 rounded-full bg-slate-300 shrink-0 ml-0.5 mr-1" />
                        )}
                        <span className="truncate font-medium text-slate-900">{item.sheetName}</span>
                      </div>
                      <span className="text-slate-600 shrink-0 font-mono-num">
                        {item.status === 'done'
                          ? item.engine === 'fast-algorithm'
                            ? 'Xong (Tự động)'
                            : item.engine === 'hybrid-ai'
                              ? 'Xong (Kết hợp AI)'
                              : 'Xong (AI)'
                          : item.status === 'running'
                            ? isPausing
                              ? 'Chờ lưu xong...'
                              : 'Đang xử lý...'
                            : item.status === 'error'
                              ? 'Tạm dừng'
                              : 'Chờ lượt'}
                      </span>
                    </div>
                  ))}
                  {hasNarr && (
                    <div className="flex items-center justify-between gap-2 px-3 py-1.5 text-xs bg-slate-50/60">
                      <div className="flex items-center gap-2 min-w-0">
                        {resumeNarrativeStatus === 'done' ? (
                          <CheckCircle2 className="h-3.5 w-3.5 text-emerald-700 shrink-0" />
                        ) : resumeNarrativeStatus === 'running' ? (
                          <Loader2 className="h-3.5 w-3.5 animate-spin text-[var(--theme-primary)] shrink-0" />
                        ) : (
                          <span className="h-2 w-2 rounded-full bg-slate-300 shrink-0 ml-0.5 mr-1" />
                        )}
                        <span className="truncate font-medium text-slate-800">
                          Báo cáo Tổng kết &amp; Đề xuất năm sau
                        </span>
                      </div>
                      <span className="text-slate-600 shrink-0 font-mono-num">
                        {resumeNarrativeStatus === 'done'
                          ? 'Xong'
                          : resumeNarrativeStatus === 'running'
                            ? 'Đang soạn...'
                            : 'Chờ lượt'}
                      </span>
                    </div>
                  )}
                </div>
              </div>
            );
          })()}
        </div>
      )}

      {/* Unmistakable Completion Notification Banner */}
      {showCompletionBanner && (
        <div
          role="status"
          aria-live="polite"
          className="rounded-xl border border-emerald-200 bg-emerald-50/75 px-5 py-4"
        >
          <div className="flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between">
            <div className="flex items-start gap-3 min-w-0">
              <CheckCircle2 className="mt-0.5 h-5 w-5 text-emerald-700 shrink-0" />
              <div className="min-w-0 space-y-0.5">
                <p className="font-display text-sm font-bold text-slate-900">
                  {report.narrativeReport
                    ? 'Đã hoàn thành tổng hợp số liệu & soạn Báo cáo Tổng kết!'
                    : 'Đã hoàn tất tổng hợp bảng số liệu!'}
                </p>
                <p className="text-xs text-slate-700">
                  Đã tổng hợp{' '}
                  <span className="font-mono-num font-semibold text-slate-900">
                    {totalReportRows}
                  </span>{' '}
                  dòng chỉ tiêu (
                  <span className="font-mono-num font-semibold text-slate-900">
                    {totalReportTables}
                  </span>{' '}
                  bảng)
                  <span className="mx-1.5 text-slate-400" aria-hidden="true">·</span>
                  {report.narrativeReport
                    ? `Đang mở sẵn bài Báo cáo Tổng kết ${report.narrativeReport.baseYear} & Đề xuất ${report.narrativeReport.nextYear} bên dưới`
                    : 'Thầy có thể rà soát lại từng ô hoặc tải tệp kết quả ngay bên phải'}
                </p>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2 min-w-0">
              {report.narrativeReport ? (
                <>
                  <button
                    type="button"
                    disabled={exportingType !== null}
                    onClick={() => runExport('narrative-word')}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-indigo-700 px-3.5 py-2 text-xs font-semibold text-white transition-colors hover:bg-indigo-800 disabled:opacity-60 whitespace-nowrap shrink-0"
                  >
                    {exportingType === 'narrative-word' ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    ) : (
                      <FileText className="h-3.5 w-3.5" />
                    )}
                    <span>Tải bài Báo cáo Word (.docx)</span>
                  </button>
                  <button
                    type="button"
                    disabled={exportingType !== null}
                    onClick={() => runExport('excel')}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-300 bg-white px-3.5 py-2 text-xs font-semibold text-emerald-900 transition-colors hover:bg-emerald-50 disabled:opacity-60 whitespace-nowrap shrink-0"
                  >
                    {exportingType === 'excel' ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    ) : (
                      <FileSpreadsheet className="h-3.5 w-3.5 text-emerald-700" />
                    )}
                    <span>Tải Bảng Excel (.xlsx)</span>
                  </button>
                </>
              ) : (
                <>
                  <button
                    type="button"
                    disabled={exportingType !== null}
                    onClick={() => runExport('excel')}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-700 px-3.5 py-2 text-xs font-semibold text-white transition-colors hover:bg-emerald-800 disabled:opacity-60 whitespace-nowrap shrink-0"
                  >
                    {exportingType === 'excel' ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    ) : (
                      <FileSpreadsheet className="h-3.5 w-3.5" />
                    )}
                    <span>Tải Bảng Excel (.xlsx)</span>
                  </button>
                  <button
                    type="button"
                    disabled={exportingType !== null}
                    onClick={() => runExport('word')}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-300 bg-white px-3.5 py-2 text-xs font-semibold text-slate-800 transition-colors hover:bg-emerald-50 disabled:opacity-60 whitespace-nowrap shrink-0"
                  >
                    {exportingType === 'word' ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    ) : (
                      <FileText className="h-3.5 w-3.5 text-[var(--theme-primary)]" />
                    )}
                    <span>Tải Bảng Word (.docx)</span>
                  </button>
                </>
              )}

              <button
                type="button"
                onClick={() => {
                  setShowCompletionBanner(false);
                  onDismissCompletionNotice?.();
                }}
                aria-label="Đóng thông báo hoàn tất"
                title="Đóng thông báo"
                className="rounded-lg p-1.5 text-slate-500 transition-colors hover:bg-emerald-100 hover:text-slate-800 shrink-0"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Header Card */}
      <div className="overflow-hidden rounded-xl border border-blue-200 bg-white">
        <div className="bg-blue-50/60 p-5">
        <div className="flex flex-col gap-3.5">
          <div className="min-w-0 w-full">
            {isEditingTitle ? (
              <div className="flex items-center gap-2">
                <input
                  type="text"
                  value={draftTitle}
                  onChange={(e) => setDraftTitle(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') handleSaveTitle();
                    if (e.key === 'Escape') setIsEditingTitle(false);
                  }}
                  autoFocus
                  className="w-full max-w-2xl rounded-lg border border-[var(--theme-primary)] px-3 py-1.5 font-display text-lg font-bold text-slate-900 focus:outline-none"
                />
                <button
                  type="button"
                  onClick={handleSaveTitle}
                  className="rounded-lg bg-[var(--theme-primary)] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[var(--theme-primary-hover)]"
                >
                  Lưu
                </button>
                <button
                  type="button"
                  onClick={() => setIsEditingTitle(false)}
                  className="rounded-lg border border-slate-200 px-3 py-1.5 text-xs font-medium text-slate-600"
                >
                  Hủy
                </button>
              </div>
            ) : (
              <div className="flex items-start gap-2">
                <h1 className="font-display text-xl font-bold text-slate-900 leading-snug">
                  {report.title}
                </h1>
                <button
                  type="button"
                  onClick={() => {
                    setDraftTitle(report.title);
                    setIsEditingTitle(true);
                  }}
                  title="Chỉnh sửa tên báo cáo"
                  className="mt-1 rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 shrink-0"
                >
                  <Edit3 className="h-4 w-4" />
                </button>
              </div>
            )}

            {/* Clean unboxed metadata line */}
            <div className="mt-1.5 flex flex-wrap items-center gap-x-2 gap-y-1 text-xs text-slate-500">
              <span>Năm học {report.academicYear}</span>
              <span aria-hidden="true">·</span>
              <span>{report.semesterOrBatch}</span>
              <span aria-hidden="true">·</span>
              <span>{report.reportType}</span>
              <span aria-hidden="true">·</span>
              <span>
                Cập nhật:{' '}
                <span className="font-mono-num">
                  {formatVietnameseDateTime(report.updatedAt)}
                </span>
              </span>
              <span aria-hidden="true">·</span>
              <span className="font-mono-num">{report.sources.length} nguồn dữ liệu</span>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 border-t border-blue-100/80 pt-3">
            <button
              type="button"
              onClick={handleToggleApproval}
              className={`inline-flex items-center gap-1.5 rounded-lg border px-3 py-2 text-xs font-semibold transition-colors whitespace-nowrap ${
                report.status === 'Đã duyệt'
                  ? 'border-emerald-200 bg-emerald-50 text-emerald-800 hover:bg-emerald-100'
                  : 'border-amber-200 bg-amber-50 text-amber-800 hover:bg-amber-100'
              }`}
            >
              {report.status === 'Đã duyệt' ? (
                <CheckCircle2 className="h-3.5 w-3.5" />
              ) : (
                <AlertTriangle className="h-3.5 w-3.5" />
              )}
              <span>Trạng thái: {report.status}</span>
            </button>

            <button
              type="button"
              onClick={() => setShowAppendPanel((prev) => !prev)}
              title="Cập nhật thêm số liệu mới, thêm phần mới hoặc điền tiếp sheet khác của biểu mẫu"
              className={`inline-flex items-center gap-1.5 rounded-lg border px-3 py-2 text-xs font-semibold transition-colors whitespace-nowrap ${
                showAppendPanel
                  ? 'border-[var(--theme-primary)] bg-[var(--theme-primary-soft)] text-[var(--theme-primary-text)]'
                  : 'border-[var(--theme-primary)]/40 bg-[var(--theme-primary-soft)]/50 text-[var(--theme-primary-text)] hover:bg-[var(--theme-primary-soft)]'
              }`}
            >
              <RefreshCw className="h-3.5 w-3.5" />
              <span>Cập nhật báo cáo</span>
            </button>

            {onGenerateNarrativeReport && (
              <button
                type="button"
                disabled={isGeneratingNarrative}
                onClick={() => {
                  setNarrativeError(null);
                  setShowNarrativeModal(true);
                }}
                title="Tư duy ngược từ bảng số liệu để soạn thảo Báo cáo Tổng kết & Đề xuất, kiến nghị năm sau chuẩn ĐHSP TP.HCM"
                className="inline-flex items-center gap-1.5 rounded-lg border border-indigo-200 bg-indigo-50 px-3 py-2 text-xs font-semibold text-indigo-900 transition-colors hover:bg-indigo-100 disabled:opacity-60 whitespace-nowrap shrink-0"
              >
                {isGeneratingNarrative ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin" />
                ) : (
                  <BookOpen className="h-3.5 w-3.5 text-indigo-700" />
                )}
                <span>
                  {report.narrativeReport
                    ? 'Viết lại Báo cáo Tổng kết'
                    : 'Lập Báo cáo Tổng kết & Đề xuất'}
                </span>
              </button>
            )}

            <button
              type="button"
              onClick={handleOpenVaultModal}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-semibold text-[var(--theme-primary-text)] transition-colors hover:bg-[var(--theme-primary-soft)] whitespace-nowrap"
            >
              <Database className="h-3.5 w-3.5" />
              <span>Lưu vào Kho Dữ liệu Tổng</span>
            </button>

            <button
              type="button"
              onClick={handleSaveToHistoryClick}
              className="inline-flex items-center gap-1.5 rounded-lg bg-[var(--theme-primary)] px-3.5 py-2 text-xs font-semibold text-white transition-colors hover:bg-[var(--theme-primary-hover)] whitespace-nowrap"
            >
              <BookmarkCheck className="h-3.5 w-3.5" />
              <span>{saveToast ? 'Đã lưu vào Lịch sử' : 'Lưu vào Lịch sử'}</span>
            </button>

            {onOpenSubmitToSchool && (
              <button
                type="button"
                onClick={onOpenSubmitToSchool}
                className="inline-flex items-center gap-1.5 rounded-lg border border-rose-300 bg-rose-50 px-3.5 py-2 text-xs font-semibold text-rose-900 transition-colors hover:bg-rose-100 whitespace-nowrap"
                title="Gửi bản báo cáo chính thức của đơn vị lên Trường"
              >
                <Send className="h-3.5 w-3.5 text-rose-700" />
                <span>Nộp lên Trường</span>
              </button>
            )}

            {onBackToBuilder && (
              <button
                type="button"
                onClick={onBackToBuilder}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap"
                title="Quay lại form tạo để điều chỉnh yêu cầu hoặc tệp nguồn và chạy lại"
              >
                <ArrowLeft className="h-3.5 w-3.5 text-slate-500" />
                <span>Quay lại Form tạo</span>
              </button>
            )}

            <button
              type="button"
              onClick={onCreateNew}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap"
            >
              <Plus className="h-3.5 w-3.5" />
              <span>Báo cáo mới</span>
            </button>
          </div>
        </div>
        </div>

        {/* Executive Summary */}
        {report.executiveSummary && (
          <div className="border-t border-blue-100 bg-white px-5 py-3.5 text-sm leading-relaxed text-slate-700">
            <span className="font-semibold text-slate-900">Nhận xét tổng hợp: </span>
            {report.executiveSummary}
          </div>
        )}

        {/* Yêu cầu & Chỉ đạo chi tiết đã áp dụng (Cho xem lại để điều chỉnh thêm) */}
        <div className="border-t border-blue-100 bg-slate-50/70 px-5 py-3.5 text-xs text-slate-700">
          <div className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
            <button
              type="button"
              onClick={() => setShowInstructionsReview((prev) => !prev)}
              className="inline-flex items-center gap-1.5 font-bold text-slate-900 hover:text-[var(--theme-primary)] text-left"
            >
              <Sparkles className="h-4 w-4 text-[var(--theme-primary)] shrink-0" />
              <span>02. Yêu cầu & Chỉ đạo chi tiết của Báo cáo (Xem lại & Điều chỉnh)</span>
              {showInstructionsReview ? (
                <ChevronUp className="h-3.5 w-3.5 text-slate-500" />
              ) : (
                <ChevronDown className="h-3.5 w-3.5 text-slate-500" />
              )}
            </button>
            <div className="flex items-center gap-2 self-start sm:self-auto shrink-0">
              <button
                type="button"
                onClick={() => {
                  setShowInstructionsReview(true);
                  setDraftDirective(report.instructions || '');
                  setIsEditingDirective(true);
                }}
                className="inline-flex items-center gap-1 font-semibold text-[var(--theme-primary-text)] hover:underline"
                title="Bấm để sửa/bổ sung trực tiếp chỉ đạo ngay tại khung bên dưới"
              >
                <Edit3 className="h-3.5 w-3.5" />
                <span>Bổ sung / Điều chỉnh chỉ đạo</span>
              </button>
              {onBackToBuilder && (
                <button
                  type="button"
                  onClick={onBackToBuilder}
                  className="inline-flex items-center gap-1 font-semibold text-slate-600 hover:text-slate-900 hover:underline"
                  title="Quay lại form nhập liệu để điều chỉnh yêu cầu hoặc tệp nguồn và chạy lại"
                >
                  <ArrowLeft className="h-3.5 w-3.5 text-slate-500" />
                  <span>Quay lại Form tạo để sửa từ đầu</span>
                </button>
              )}
            </div>
          </div>

          {showInstructionsReview && (
            <div className="mt-2.5 space-y-2">
              {isEditingDirective ? (
                <div className="rounded-lg border border-[var(--theme-primary)] bg-white p-3 space-y-2.5">
                  <textarea
                    rows={3}
                    autoFocus
                    value={draftDirective}
                    onChange={(e) => setDraftDirective(e.target.value)}
                    placeholder="Nhập yêu cầu / chỉ đạo mới hoặc bổ sung (ví dụ: Bổ sung thêm tab Tuyển sinh năm 2026 từ Kho Tổng, giữ nguyên các sheet khác)..."
                    className="w-full rounded-md border border-slate-200 bg-slate-50/50 px-3 py-2 text-xs leading-relaxed text-slate-900 focus:border-[var(--theme-primary)] focus:bg-white focus:outline-none"
                  />
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <span className="text-[11px] text-slate-500">
                      {hasStoredTemplateFile && report.templateName
                        ? `Hệ thống tự giữ nguyên file mẫu gốc "${report.templateName}" và nhận diện lại nguồn Kho Tổng đã chọn.`
                        : 'Chỉ đạo mới sẽ được gửi kèm khi chạy cập nhật bên dưới.'}
                    </span>
                    <div className="flex flex-wrap items-center gap-2">
                      <button
                        type="button"
                        onClick={() => setIsEditingDirective(false)}
                        className="rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-50"
                      >
                        Hủy
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          const trimmed = draftDirective.trim();
                          onUpdateReport({
                            ...report,
                            instructions: trimmed,
                            updatedAt: new Date().toISOString(),
                          });
                          setIsEditingDirective(false);
                        }}
                        className="rounded-md border border-slate-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-slate-800 hover:bg-slate-50"
                      >
                        Chỉ lưu chỉ đạo
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          const trimmed = draftDirective.trim();
                          onUpdateReport({
                            ...report,
                            instructions: trimmed,
                            updatedAt: new Date().toISOString(),
                          });
                          setIsEditingDirective(false);
                          openAppendPanelWithContext(trimmed);
                        }}
                        className="inline-flex items-center gap-1 rounded-md bg-[var(--theme-primary)] px-3 py-1 text-[11px] font-semibold text-white hover:bg-[var(--theme-primary-hover)]"
                      >
                        <RefreshCw className="h-3 w-3" />
                        <span>Lưu &amp; Chạy cập nhật số liệu</span>
                      </button>
                    </div>
                  </div>
                </div>
              ) : (
                <div
                  onClick={() => {
                    setDraftDirective(report.instructions || '');
                    setIsEditingDirective(true);
                  }}
                  title="Bấm trực tiếp vào khung này để sửa hoặc bổ sung chỉ đạo"
                  className="cursor-text rounded-lg border border-slate-200 bg-white p-3 text-slate-800 leading-relaxed whitespace-pre-wrap font-sans transition-colors hover:border-[var(--theme-primary)]/50"
                >
                  {report.instructions ? (
                    report.instructions
                  ) : (
                    <span className="italic text-slate-500">
                      Báo cáo được tổng hợp theo hướng dẫn mặc định của hệ thống cho nhóm {report.reportType}. (Bấm vào đây để nhập chỉ đạo bổ sung)
                    </span>
                  )}
                </div>
              )}
              <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-[11px] text-slate-500">
                {report.templateName && (
                  <span>
                    Biểu mẫu gốc:{' '}
                    <strong className="text-slate-700">{report.templateName}</strong>
                    {hasStoredTemplateFile ? (
                      <span className="ml-1 text-emerald-700 font-medium">
                        (Đã lưu sẵn — AI tự nhận diện khi cập nhật)
                      </span>
                    ) : null}
                  </span>
                )}
                <span>
                  Nguồn dữ liệu:{' '}
                  <strong className="text-slate-700">{report.sources.length} nguồn</strong>
                </span>
                <span className="text-emerald-700 font-medium">
                  💡 Thầy có thể bấm trực tiếp vào khung chỉ đạo ở trên để sửa, bấm vào từng ô bảng để sửa tay, hoặc bấm &ldquo;Cập nhật số liệu&rdquo; để AI bổ sung thêm sheet/nguồn.
                </span>
              </div>
            </div>
          )}
        </div>

        {/* Source Warnings if any */}
        {warnings && warnings.length > 0 && (
          <div className="mx-5 mb-4 rounded-lg border border-amber-200 bg-amber-50 px-3.5 py-2.5 text-xs text-amber-900">
            <p className="font-semibold">Lưu ý khi đọc một số nguồn dữ liệu:</p>
            <ul className="mt-1 list-disc pl-4 space-y-0.5">
              {warnings.map((w, i) => (
                <li key={i}>{w}</li>
              ))}
            </ul>
          </div>
        )}
      </div>

      {/* 4-column Summary Metric Strip */}
      <div className="grid grid-cols-2 gap-3 sm:grid-cols-4">
        <div className="rounded-xl border border-blue-200/80 bg-blue-50/40 px-4 py-3">
          <p className="text-xs font-medium text-blue-800">Tổng số chỉ tiêu</p>
          <p className="mt-1 font-mono-num text-xl font-bold text-slate-900">
            {stats.totalRows}
          </p>
        </div>
        <div className="rounded-xl border border-indigo-200/80 bg-indigo-50/40 px-4 py-3">
          <p className="text-xs font-medium text-indigo-800">Khớp biểu mẫu gốc</p>
          <p className="mt-1 font-mono-num text-xl font-bold text-slate-900">
            {stats.matchedRows}
          </p>
        </div>
        <div className="rounded-xl border border-[#137333]/25 bg-[#E6F4EA]/60 px-4 py-3">
          <p className="text-xs text-[#137333] font-medium">Mới tổng hợp từ nguồn</p>
          <p className="mt-1 font-mono-num text-xl font-bold text-[#137333]">
            {stats.synthesizedRows}
          </p>
        </div>
        <div className="rounded-xl border border-[#B06000]/25 bg-[#FEF7E0]/70 px-4 py-3">
          <p className="text-xs text-[#B06000] font-medium">Sai lệch / Thiếu dữ liệu</p>
          <p className="mt-1 font-mono-num text-xl font-bold text-[#B06000]">
            {stats.conflictRows} <span className="text-xs font-normal text-slate-500">/ {stats.missingRows} thiếu</span>
          </p>
        </div>
      </div>

      {/* Segmented Workspace Switcher: Data Table vs Reverse-Reasoned Narrative Report */}
      {report.narrativeReport && (
        <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-indigo-200 bg-indigo-50/40 px-4 py-2.5">
          <div className="inline-flex rounded-lg border border-indigo-200 bg-white p-0.5">
            <button
              type="button"
              onClick={() => setViewMode('table')}
              className={`inline-flex items-center gap-1.5 rounded-md px-3.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
                viewMode === 'table'
                  ? 'bg-[var(--theme-primary)] text-white'
                  : 'text-slate-700 hover:bg-slate-50'
              }`}
            >
              <FileSpreadsheet className="h-3.5 w-3.5" />
              <span>Bảng số liệu &amp; Phụ lục ({report.sheets ? report.sheets.length : 1})</span>
            </button>
            <button
              type="button"
              onClick={() => setViewMode('narrative')}
              className={`inline-flex items-center gap-1.5 rounded-md px-3.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
                viewMode === 'narrative'
                  ? 'bg-indigo-700 text-white'
                  : 'text-indigo-950 hover:bg-indigo-50'
              }`}
            >
              <BookOpen className="h-3.5 w-3.5" />
              <span>
                Báo cáo Tổng kết {report.narrativeReport.baseYear} &amp; Đề xuất {report.narrativeReport.nextYear}
              </span>
            </button>
          </div>

          <button
            type="button"
            disabled={exportingType !== null}
            onClick={() => runExport('narrative-word')}
            className="inline-flex items-center gap-1.5 rounded-lg bg-indigo-700 px-3.5 py-1.5 text-xs font-semibold text-white transition-colors hover:bg-indigo-800 disabled:opacity-60 whitespace-nowrap shrink-0"
          >
            {exportingType === 'narrative-word' ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" />
            ) : (
              <FileText className="h-3.5 w-3.5" />
            )}
            <span>Tải bài Báo cáo Tổng kết (.docx)</span>
          </button>
        </div>
      )}

      {exportError && (
        <div className="rounded-lg border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-700">
          {exportError}
        </div>
      )}

      {/* Table Export Controls & Smart Filters Toolbar (scoped strictly to Table view) */}
      {viewMode === 'table' && (
      <div className="rounded-xl border border-slate-300 bg-slate-50/60 p-4 space-y-4">
        {/* Top Row: Export Mode + Table-only Download Buttons */}
        <div className="flex flex-col gap-3 border-b border-slate-100 pb-4 xl:flex-row xl:items-center xl:justify-between">
          <div className="flex flex-col gap-2 sm:flex-row sm:items-center">
            <span className="text-xs font-semibold text-slate-700 whitespace-nowrap">
              Chế độ hiển thị & xuất bảng:
            </span>
            <div className="inline-flex rounded-lg border border-slate-200 bg-slate-100 p-0.5">
              <button
                type="button"
                onClick={() => setExportMode('review')}
                className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                  exportMode === 'review'
                    ? 'bg-white text-[var(--theme-primary-text)] shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Bản Rà soát (Giữ màu & Ghi chú)
              </button>
              <button
                type="button"
                onClick={() => setExportMode('official')}
                className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                  exportMode === 'official'
                    ? 'bg-white text-[var(--theme-primary-text)] shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Bản Trình ký chính thức (ĐHSP TP.HCM)
              </button>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {exportMode === 'official' && (
              <button
                type="button"
                onClick={() => setExportMode('review')}
                className="inline-flex items-center gap-1.5 rounded-lg border-2 border-amber-400 bg-amber-50 px-3.5 py-2 text-xs font-bold text-amber-900 transition-colors hover:bg-amber-100 shadow-xs whitespace-nowrap"
                title="Quay lại Bản Rà soát để chỉnh sửa số liệu hoặc cập nhật tiếp"
              >
                <ArrowLeft className="h-4 w-4 text-amber-700" />
                <span>Trở về trước để cập nhật</span>
              </button>
            )}

            {hasStoredExcelTemplate && (
              <label className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-2 text-xs text-slate-700 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={fillTemplateDirectly}
                  onChange={(e) => setFillTemplateDirectly(e.target.checked)}
                  className="h-3.5 w-3.5 rounded border-slate-300 text-[var(--theme-primary)] focus:ring-[var(--theme-primary)]"
                />
                <span>Điền trực tiếp vào file mẫu gốc</span>
              </label>
            )}

            <button
              type="button"
              disabled={exportingType !== null}
              onClick={() => runExport('excel')}
              className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-200 bg-emerald-50 px-3.5 py-2 text-xs font-semibold text-emerald-800 transition-colors hover:bg-emerald-100 disabled:opacity-60 whitespace-nowrap shrink-0"
            >
              {exportingType === 'excel' ? (
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
              ) : (
                <FileSpreadsheet className="h-3.5 w-3.5" />
              )}
              <span>Xuất Bảng Excel (.xlsx)</span>
            </button>

            <button
              type="button"
              disabled={exportingType !== null}
              onClick={() => runExport('word')}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-[var(--theme-primary-soft)] px-3.5 py-2 text-xs font-semibold text-[var(--theme-primary-text)] transition-colors hover:opacity-90 disabled:opacity-60 whitespace-nowrap shrink-0"
            >
              {exportingType === 'word' ? (
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
              ) : (
                <FileText className="h-3.5 w-3.5" />
              )}
              <span>Xuất Bảng Word (.docx)</span>
            </button>

            <button
              type="button"
              disabled={exportingType !== null}
              onClick={() => runExport('pdf')}
              className="inline-flex items-center gap-1.5 rounded-lg border border-rose-200 bg-rose-50 px-3.5 py-2 text-xs font-semibold text-rose-800 transition-colors hover:bg-rose-100 disabled:opacity-60 whitespace-nowrap shrink-0"
            >
              {exportingType === 'pdf' ? (
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
              ) : (
                <Download className="h-3.5 w-3.5" />
              )}
              <span>Xuất Bảng PDF (.pdf)</span>
            </button>
          </div>
        </div>

        {/* Second Row: Smart Table Filters + Search */}
        <div className="flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between">
          <div className="flex flex-wrap items-center gap-1 rounded-lg bg-slate-100 p-1">
            <button
              type="button"
              onClick={() => setFilter('all')}
              className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                filter === 'all'
                  ? 'bg-white text-slate-900 shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Xem tất cả ({stats.totalRows})
            </button>
            <button
              type="button"
              onClick={() => setFilter('synthesized')}
              className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                filter === 'synthesized'
                  ? 'bg-[#E6F4EA] text-[#137333] shadow-sm font-semibold'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Mục Mới tổng hợp ({stats.synthesizedRows})
            </button>
            <button
              type="button"
              onClick={() => setFilter('conflict')}
              className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                filter === 'conflict'
                  ? 'bg-[#FEF7E0] text-[#B06000] shadow-sm font-semibold'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Sai lệch cần kiểm tra ({stats.conflictRows})
            </button>
            <button
              type="button"
              onClick={() => setFilter('missing')}
              className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                filter === 'missing'
                  ? 'bg-slate-200 text-slate-800 shadow-sm font-semibold'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Thiếu dữ liệu ({stats.missingRows})
            </button>
          </div>

          <div className="flex items-center gap-2">
            <div className="relative flex-1 sm:w-64">
              <Search className="pointer-events-none absolute left-2.5 top-2 h-3.5 w-3.5 text-slate-400" />
              <input
                type="text"
                value={tableSearch}
                onChange={(e) => setTableSearch(e.target.value)}
                placeholder="Lọc nhanh chỉ tiêu, ghi chú..."
                className="w-full rounded-lg border border-slate-200 bg-white py-1.5 pl-8 pr-3 text-xs text-slate-800 placeholder:text-slate-400 focus:border-[var(--theme-primary)] focus:outline-none"
              />
            </div>
            <button
              type="button"
              onClick={handleAddRow}
              className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
            >
              <Plus className="h-3.5 w-3.5" />
              <span>Thêm dòng</span>
            </button>
          </div>
        </div>

        {/* Color Legend (Review mode) */}
        {exportMode === 'review' ? (
          <div className="flex flex-wrap items-center gap-x-5 gap-y-2 border-t border-slate-100 pt-3 text-xs text-slate-600">
            <span className="font-medium text-slate-700">Quy ước màu đối chiếu (Bấm trực tiếp vào ô để sửa):</span>
            <span className="inline-flex items-center gap-1.5">
              <span className="h-3.5 w-3.5 rounded border border-slate-300 bg-white" />
              Khớp mẫu gốc
            </span>
            <span className="inline-flex items-center gap-1.5">
              <span className="h-3.5 w-3.5 rounded border border-[#137333]/30 bg-[#E6F4EA]" />
              Mới tổng hợp từ nguồn
            </span>
            <span className="inline-flex items-center gap-1.5">
              <span className="h-3.5 w-3.5 rounded border border-[#B06000]/40 bg-[#FEF7E0]" />
              Sai lệch — Cần xem lại
            </span>
            <span className="inline-flex items-center gap-1.5">
              <span className="h-3.5 w-3.5 rounded border border-slate-300 bg-[#F1F3F4]" />
              Chưa tìm thấy dữ liệu
            </span>
          </div>
        ) : (
          <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 border-t border-slate-100 pt-3 text-xs text-slate-700 bg-blue-50/70 p-3.5 rounded-lg border border-blue-200">
            <div className="flex items-start sm:items-center gap-2">
              <Printer className="h-4 w-4 text-[var(--theme-primary)] shrink-0 mt-0.5 sm:mt-0" />
              <span>
                Đang xem trước theo định dạng <strong>Bản Trình ký chính thức</strong> (đã ẩn màu cảnh báo và cột ghi chú nháp; khi xuất Word/PDF/Excel sẽ tự động kèm Quốc hiệu, Tiêu ngữ và khung chữ ký ĐHSP TP.HCM).
              </span>
            </div>
            <div className="flex items-center gap-2 shrink-0 self-end sm:self-auto">
              <button
                type="button"
                onClick={() => setExportMode('review')}
                className="inline-flex items-center gap-1.5 rounded-lg bg-white border border-amber-300 px-3 py-1.5 text-xs font-bold text-amber-900 hover:bg-amber-50 shadow-xs whitespace-nowrap"
              >
                <ArrowLeft className="h-3.5 w-3.5 text-amber-700" />
                <span>Trở về trước để cập nhật</span>
              </button>
              <button
                type="button"
                onClick={() => openAppendPanelWithContext()}
                className="inline-flex items-center gap-1.5 rounded-lg bg-[var(--theme-primary)] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[var(--theme-primary-hover)] whitespace-nowrap"
              >
                <RefreshCw className="h-3.5 w-3.5" />
                <span>Cập nhật số liệu</span>
              </button>
            </div>
          </div>
        )}
      </div>
      )}

      {/* Collapsible Incremental Update Panel */}
      {showAppendPanel && (
        <form
          ref={appendPanelRef}
          onSubmit={handleSubmitAppendSources}
          className="overflow-hidden rounded-xl border border-indigo-200 bg-white"
        >
          <div className="flex items-start justify-between gap-3 border-b border-indigo-100 bg-indigo-50/80 px-5 py-3.5">
            <div>
              <h3 className="font-display text-sm font-bold text-indigo-950">
                Cập nhật thêm dữ liệu / Bổ sung phần khác vào báo cáo
              </h3>
              <p className="mt-0.5 text-xs text-slate-600">
                Giữ nguyên phần đã làm, đồng thời điền thêm số liệu còn thiếu, thêm mục mới hoặc cập nhật sang sheet khác của cùng file biểu mẫu Excel.
              </p>
            </div>
            <button
              type="button"
              onClick={() => setShowAppendPanel(false)}
              className="rounded p-1 text-slate-500 hover:bg-indigo-100 hover:text-slate-800"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
          <div className="p-5 space-y-4">
          <div className="rounded-lg border border-teal-200 bg-teal-50/70 px-3.5 py-2.5 text-xs text-teal-950 space-y-1">
            <div className="flex flex-wrap items-center gap-x-4 gap-y-1">
              <span>
                <strong className="font-semibold">File mẫu gốc:</strong>{' '}
                {hasStoredTemplateFile && report.templateName
                  ? `${report.templateName} (AI tự nhận diện & giữ nguyên cấu trúc)`
                  : report.templateName || 'Tổng hợp theo cấu trúc hiện tại'}
              </span>
              <span>
                <strong className="font-semibold">Kho Tổng tự nạp lại:</strong>{' '}
                {appendVaultIds.length > 0
                  ? `${appendVaultIds.length} bộ dữ liệu đang được chọn`
                  : 'Chọn thêm bên dưới hoặc tải file mới'}
              </span>
            </div>
          </div>

          {storedTemplateSheets.length > 1 && (
            <div className="rounded-lg border border-slate-200 bg-slate-50 p-3 space-y-2.5">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <label className="flex items-center gap-1.5 text-xs font-semibold text-slate-800">
                  <Layers className="h-3.5 w-3.5 text-[var(--theme-primary)]" />
                  <span>Chọn sheet muốn cập nhật ({report.templateName || 'Excel'}):</span>
                </label>
                <div className="inline-flex rounded-md border border-slate-200 bg-white p-0.5 text-[11px]">
                  <button
                    type="button"
                    onClick={() => {
                      if (appendTargetSheet === '__MULTI_SHEETS__') {
                        setAppendTargetSheet('__CURRENT__');
                      }
                    }}
                    className={`rounded px-2.5 py-1 font-medium transition-colors ${
                      appendTargetSheet !== '__MULTI_SHEETS__'
                        ? 'bg-slate-800 text-white'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    1 sheet / tab
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setAppendTargetSheet('__MULTI_SHEETS__');
                      if (appendMultiSheets.length === 0) {
                        const matched = computeMatchedAppendSheets(appendVaultIds, appendFiles);
                        const missing = getMissingAppendSheets();
                        setAppendMultiSheets(
                          matched.length > 0
                            ? matched
                            : missing.length > 0
                              ? missing
                              : storedTemplateSheets.filter((s) => s.rowCount > 0).map((s) => s.sheetName)
                        );
                      }
                    }}
                    className={`rounded px-2.5 py-1 font-medium transition-colors ${
                      appendTargetSheet === '__MULTI_SHEETS__'
                        ? 'bg-[var(--theme-primary)] text-white'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Ghi nhiều sheet ({appendMultiSheets.length})
                  </button>
                </div>
              </div>

              {appendTargetSheet !== '__MULTI_SHEETS__' && (
                <select
                  value={appendTargetSheet}
                  onChange={(e) => {
                    const val = e.target.value;
                    setAppendTargetSheet(val);
                    if (val === '__MULTI_SHEETS__') {
                      const matched = computeMatchedAppendSheets(appendVaultIds, appendFiles);
                      const missing = getMissingAppendSheets();
                      setAppendMultiSheets(
                        matched.length > 0
                          ? matched
                          : missing.length > 0
                            ? missing
                            : storedTemplateSheets.filter((s) => s.rowCount > 0).map((s) => s.sheetName)
                      );
                    }
                  }}
                  className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
                >
                  <option value="__CURRENT__">
                    Cập nhật / bổ sung trực tiếp vào bảng đang xem ({activeSheet?.sheetName || 'Bảng chính'})
                  </option>
                  {storedTemplateSheets.map((s) => (
                    <option key={s.sheetName} value={s.sheetName}>
                      Cập nhật thêm sheet: {s.sheetName} ({s.rowCount} dòng)
                    </option>
                  ))}
                  <option value="__MULTI_SHEETS__">
                    Cập nhật ĐỒNG LOẠT nhiều sheet/tab cùng lúc...
                  </option>
                </select>
              )}

              {appendTargetSheet === '__MULTI_SHEETS__' && (
                <div className="rounded-md border border-slate-200 bg-white p-2.5 space-y-2">
                  <div className="flex flex-wrap items-center justify-between gap-2 text-[11px]">
                    <span className="font-semibold text-slate-700">
                      Đã chọn {appendMultiSheets.length}/
                      {storedTemplateSheets.filter((s) => s.rowCount > 0).length} sheet/tab có bảng:
                    </span>
                    <div className="flex flex-wrap items-center gap-2.5">
                      <button
                        type="button"
                        onClick={() => {
                          const matched = computeMatchedAppendSheets(appendVaultIds, appendFiles);
                          if (matched.length > 0) setAppendMultiSheets(matched);
                        }}
                        className="font-medium text-[var(--theme-primary-text)] hover:underline"
                      >
                        Khớp Kho Tổng
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          const missing = getMissingAppendSheets();
                          if (missing.length > 0) setAppendMultiSheets(missing);
                        }}
                        className="font-medium text-slate-700 hover:underline"
                      >
                        Tab chưa có trong bảng
                      </button>
                      <button
                        type="button"
                        onClick={() =>
                          setAppendMultiSheets(
                            storedTemplateSheets.filter((s) => s.rowCount > 0).map((s) => s.sheetName)
                          )
                        }
                        className="font-medium text-slate-600 hover:underline"
                      >
                        Chọn hết
                      </button>
                      {appendMultiSheets.length > 0 && (
                        <button
                          type="button"
                          onClick={() => setAppendMultiSheets([])}
                          className="font-medium text-slate-500 hover:underline"
                        >
                          Bỏ chọn
                        </button>
                      )}
                    </div>
                  </div>
                  <div className="max-h-32 overflow-y-auto grid grid-cols-1 gap-1.5 sm:grid-cols-3">
                    {storedTemplateSheets
                      .filter((s) => s.rowCount > 0)
                      .map((s) => {
                        const checked = appendMultiSheets.includes(s.sheetName);
                        return (
                          <label
                            key={s.sheetName}
                            className={`flex items-center gap-1.5 rounded px-2 py-1 text-[11px] cursor-pointer ${
                              checked
                                ? 'bg-[var(--theme-primary-soft)] text-[var(--theme-primary-text)] font-medium'
                                : 'bg-slate-50 text-slate-700'
                            }`}
                          >
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={() =>
                                setAppendMultiSheets((prev) =>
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
            </div>
          )}

          <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
            <div>
              <label className="mb-1.5 block text-xs font-medium text-slate-700">
                Chọn tệp dữ liệu bổ sung (.xlsx, .csv, .docx, .pdf, ảnh scan)
              </label>
              <div
                onClick={() => appendInputRef.current?.click()}
                className="flex items-center justify-between gap-2 rounded-lg border-2 border-dashed border-slate-300 bg-slate-50 px-3.5 py-3 cursor-pointer hover:bg-slate-100"
              >
                <div className="flex items-center gap-2 text-xs text-slate-700">
                  <UploadCloud className="h-4 w-4 text-[var(--theme-primary)] shrink-0" />
                  <span>Bấm để chọn thêm tệp nguồn...</span>
                </div>
                <span className="font-mono-num text-xs font-semibold text-[var(--theme-primary-text)]">
                  {appendFiles.length} tệp
                </span>
                <input
                  ref={appendInputRef}
                  type="file"
                  multiple
                  accept=".xlsx,.xls,.csv,.docx,.doc,.pdf,.jpg,.jpeg,.png,.webp"
                  className="hidden"
                  onChange={(e) => {
                    if (e.target.files) {
                      const incoming = Array.from(e.target.files);
                      setAppendFiles((prev) => {
                        const existing = new Set(prev.map((f) => `${f.name}-${f.size}`));
                        return [
                          ...prev,
                          ...incoming.filter((f) => !existing.has(`${f.name}-${f.size}`)),
                        ];
                      });
                      setAppendError(null);
                    }
                    e.target.value = '';
                  }}
                />
              </div>

              {appendFiles.length > 0 && (
                <div className="mt-2 flex flex-wrap gap-1.5">
                  {appendFiles.map((file, idx) => {
                    const isImg = /\.(jpg|jpeg|png|webp)$/i.test(file.name);
                    return (
                      <span
                        key={`${file.name}-${idx}`}
                        className="inline-flex items-center gap-1.5 rounded border border-slate-200 bg-slate-50 px-2.5 py-1 text-xs text-slate-700"
                      >
                        {isImg ? (
                          <ImageIcon className="h-3.5 w-3.5 text-emerald-700" />
                        ) : (
                          <FileText className="h-3.5 w-3.5 text-[var(--theme-primary)]" />
                        )}
                        <span className="max-w-[180px] truncate">{file.name}</span>
                        <button
                          type="button"
                          onClick={() =>
                            setAppendFiles((prev) => prev.filter((_, i) => i !== idx))
                          }
                          className="text-slate-400 hover:text-red-600"
                        >
                          <X className="h-3.5 w-3.5" />
                        </button>
                      </span>
                    );
                  })}
                </div>
              )}
            </div>

            <div className="space-y-3">
              <div>
                <label className="mb-1.5 flex items-center gap-1.5 text-xs font-medium text-slate-700">
                  <Globe className="h-3.5 w-3.5 text-slate-500" />
                  <span>Hoặc thêm liên kết Web mới</span>
                </label>
                <div className="flex gap-2">
                  <input
                    type="url"
                    value={appendUrlInput}
                    onChange={(e) => setAppendUrlInput(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') {
                        e.preventDefault();
                        handleAddAppendUrl();
                      }
                    }}
                    placeholder="https://sdh.hcmue.edu.vn/..."
                    className="flex-1 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs text-slate-900 placeholder:text-slate-400 focus:border-[var(--theme-primary)] focus:outline-none"
                  />
                  <button
                    type="button"
                    onClick={handleAddAppendUrl}
                    className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-100 whitespace-nowrap"
                  >
                    + Thêm link
                  </button>
                </div>
                {appendUrls.length > 0 && (
                  <div className="mt-2 flex flex-wrap gap-1.5">
                    {appendUrls.map((u) => (
                      <span
                        key={u}
                        className="inline-flex items-center gap-1 rounded border border-slate-200 bg-slate-50 px-2 py-0.5 text-[11px] text-slate-700"
                      >
                        <Link2 className="h-3 w-3 text-[var(--theme-primary)]" />
                        <span className="max-w-[200px] truncate">{u}</span>
                        <button
                          type="button"
                          onClick={() =>
                            setAppendUrls((prev) => prev.filter((item) => item !== u))
                          }
                          className="text-slate-400 hover:text-red-600"
                        >
                          <X className="h-3 w-3" />
                        </button>
                      </span>
                    ))}
                  </div>
                )}
              </div>

              <div>
                <label className="mb-1 block text-xs font-medium text-slate-700">
                  Chỉ đạo áp dụng khi cập nhật (có thể sửa/bổ sung thêm)
                </label>
                <textarea
                  rows={2}
                  value={appendInstructions}
                  onChange={(e) => setAppendInstructions(e.target.value)}
                  placeholder="Ví dụ: Bổ sung số liệu Tuyển sinh 2026 vào tab Tuyển sinh, giữ nguyên tab Quy mô đào tạo..."
                  className="w-full rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs leading-relaxed text-slate-900 placeholder:text-slate-400 focus:border-[var(--theme-primary)] focus:outline-none"
                />
              </div>
            </div>
          </div>

          {vaultItems.length > 0 && (
            <div className="border-t border-slate-100 pt-3.5 space-y-2">
              <div className="flex items-center gap-1.5 text-xs font-semibold text-emerald-900">
                <Database className="h-3.5 w-3.5 text-emerald-700" />
                <span>
                  Hoặc lấy thêm dữ liệu đã lưu từ Kho Dữ liệu Tổng ({appendVaultIds.length} đã chọn)
                </span>
              </div>
              <VaultDatasetPicker
                compact
                vaultItems={vaultItems}
                selectedIds={appendVaultIds}
                onChangeSelectedIds={(nextVaultIds) => {
                  setAppendVaultIds(nextVaultIds);
                  if (storedTemplateSheets.length > 1 && appendTargetSheet === '__MULTI_SHEETS__') {
                    const matched = computeMatchedAppendSheets(nextVaultIds, appendFiles);
                    if (matched.length > 0) setAppendMultiSheets(matched);
                  }
                }}
              />
            </div>
          )}

          {isAppendingSources && (() => {
            const tabMatch = (appendingProgress || '').match(/(\d+)\s*\/\s*(\d+)/);
            let progressPct = 15;
            let stageText = appendingProgress || 'Đang chuẩn bị dữ liệu nguồn...';
            if (tabMatch) {
              const curr = Number(tabMatch[1]);
              const total = Math.max(1, Number(tabMatch[2]));
              const base = ((curr - 1) / total) * 100;
              const stepSpan = 100 / total;
              const subPct = Math.min(0.88, appendElapsedSec / 25);
              progressPct = Math.min(96, Math.max(8, Math.round(base + stepSpan * subPct)));
            } else if (appendElapsedSec < 3) {
              progressPct = 18;
              stageText = appendingProgress || 'Đang gửi & đọc cấu trúc dữ liệu...';
            } else if (appendElapsedSec < 10) {
              progressPct = 42;
              stageText = appendingProgress || 'Đang đối chiếu cột & danh sách ngành...';
            } else if (appendElapsedSec < 25) {
              progressPct = 68;
              stageText = appendingProgress || 'Đang tổng hợp số liệu từng dòng...';
            } else if (appendElapsedSec < 50) {
              progressPct = 84;
              stageText = appendingProgress || 'Đang hoàn tất & kiểm tra đủ dòng...';
            } else {
              progressPct = Math.min(94, 84 + Math.floor((appendElapsedSec - 50) / 8));
              stageText = appendingProgress || 'Vẫn đang xử lý bảng dữ liệu lớn, vui lòng chờ thêm chút...';
            }
            return (
              <div
                aria-live="polite"
                className="rounded-lg border border-blue-200 bg-blue-50/60 px-4 py-3 space-y-2"
              >
                <div className="flex items-center justify-between gap-2 text-xs">
                  <span className="flex items-center gap-2 font-medium text-blue-950 min-w-0">
                    <Loader2 className="h-3.5 w-3.5 animate-spin text-[var(--theme-primary)] shrink-0" />
                    <span className="truncate">{stageText}</span>
                  </span>
                  <span className="font-mono-num text-[11px] font-semibold text-blue-900 shrink-0">
                    {progressPct}% · {appendElapsedSec}s
                  </span>
                </div>
                <div className="h-2 w-full overflow-hidden rounded-full bg-blue-100">
                  <div
                    className="h-full rounded-full bg-[var(--theme-primary)] transition-all duration-500"
                    style={{ width: `${progressPct}%` }}
                  />
                </div>
              </div>
            );
          })()}

          {!isAppendingSources && appendError && (
            <div
              ref={appendBottomErrorRef}
              role="alert"
              className="rounded-lg border border-red-200 bg-red-50 px-4 py-3.5 space-y-2.5 text-red-900"
            >
              <div className="flex items-start justify-between gap-3">
                <div className="flex items-start gap-2 min-w-0">
                  <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-red-600" />
                  <div className="min-w-0 space-y-0.5">
                    <p className="text-xs font-semibold text-red-900">
                      {appendStoppedPct !== null
                        ? `Quá trình cập nhật tạm dừng ở mức ${appendStoppedPct}%`
                        : 'Cần kiểm tra trước khi cập nhật'}
                    </p>
                    {appendStoppedPct !== null && appendStoppedStage && (
                      <p className="text-[11px] text-red-700 truncate">
                        Bước gần nhất: {appendStoppedStage}
                      </p>
                    )}
                  </div>
                </div>
                <div className="flex items-center gap-2 shrink-0">
                  {appendStoppedPct !== null && (
                    <span className="font-mono-num text-[11px] font-semibold text-red-800">
                      {appendStoppedPct}% · {appendStoppedSec}s
                    </span>
                  )}
                  <button
                    type="button"
                    onClick={() => {
                      setAppendError(null);
                      setAppendStoppedPct(null);
                    }}
                    className="rounded p-0.5 text-red-500 hover:bg-red-100 hover:text-red-800"
                    title="Ẩn thông báo"
                    aria-label="Ẩn thông báo"
                  >
                    <X className="h-3.5 w-3.5" />
                  </button>
                </div>
              </div>

              {appendStoppedPct !== null && (
                <div className="h-2 w-full overflow-hidden rounded-full bg-red-100">
                  <div
                    className="h-full rounded-full bg-red-500 transition-all duration-300"
                    style={{ width: `${appendStoppedPct}%` }}
                  />
                </div>
              )}

              <div className="text-xs leading-relaxed text-red-800">{appendError}</div>

              <div className="flex flex-wrap items-center gap-2 pt-0.5">
                <button
                  type="submit"
                  className="inline-flex items-center gap-1.5 rounded-md border border-red-300 bg-white px-3 py-1.5 text-xs font-semibold text-red-800 transition-colors hover:bg-red-100 whitespace-nowrap"
                >
                  <RefreshCw className="h-3.5 w-3.5" />
                  <span>
                    {appendStoppedPct !== null ? 'Thử cập nhật lại / Làm tiếp' : 'Thử chạy lại'}
                  </span>
                </button>
                {isSessionOrNetworkMessage(appendError) && (
                  <SessionRecoveryButtons
                    onRecovered={() => {
                      setAppendError(null);
                      setAppendStoppedPct(null);
                    }}
                  />
                )}
              </div>
            </div>
          )}

          {!isAppendingSources && !appendError && appendDoneSummary && (() => {
            const hasWarnings = appendDoneSummary.warnings.length > 0;
            const details: string[] = [];
            if (typeof appendDoneSummary.rowCount === 'number') {
              details.push(`${appendDoneSummary.rowCount} dòng`);
            }
            if (typeof appendDoneSummary.majorsCount === 'number' && appendDoneSummary.majorsCount > 0) {
              details.push(`${appendDoneSummary.majorsCount} ngành`);
            }
            if (appendDoneSummary.yearsLabel) {
              details.push(`năm ${appendDoneSummary.yearsLabel}`);
            }
            if (typeof appendDoneSummary.sheetCount === 'number' && appendDoneSummary.sheetCount > 1) {
              details.push(`${appendDoneSummary.sheetCount} tab`);
            }
            return (
              <div
                ref={appendBottomErrorRef}
                role="status"
                aria-live="polite"
                className={`rounded-lg border px-4 py-3.5 space-y-2.5 ${
                  hasWarnings
                    ? 'border-amber-200 bg-amber-50 text-amber-950'
                    : 'border-emerald-200 bg-emerald-50 text-emerald-950'
                }`}
              >
                <div className="flex items-start justify-between gap-3">
                  <div className="flex items-start gap-2 min-w-0">
                    {hasWarnings ? (
                      <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-600" />
                    ) : (
                      <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600" />
                    )}
                    <div className="min-w-0 space-y-0.5">
                      <p className="text-xs font-semibold">
                        {hasWarnings
                          ? `Cập nhật hoàn tất có lưu ý${details.length > 0 ? ` (${details.join(' · ')})` : ''}`
                          : `Cập nhật hoàn tất 100%${details.length > 0 ? ` — ${details.join(' · ')}` : ''}`}
                      </p>
                      <p className={`text-[11px] ${hasWarnings ? 'text-amber-800' : 'text-emerald-800'}`}>
                        {hasWarnings
                          ? 'Thầy xem các lưu ý bên dưới hoặc bấm thử cập nhật lại.'
                          : 'Bảng số liệu bên dưới đã được làm mới đầy đủ.'}
                      </p>
                    </div>
                  </div>
                  <span
                    className={`font-mono-num text-[11px] font-semibold shrink-0 ${
                      hasWarnings ? 'text-amber-800' : 'text-emerald-800'
                    }`}
                  >
                    100%{appendDoneSummary.elapsedSec > 0 ? ` · ${appendDoneSummary.elapsedSec}s` : ''}
                  </span>
                </div>

                <div
                  className={`h-2 w-full overflow-hidden rounded-full ${
                    hasWarnings ? 'bg-amber-100' : 'bg-emerald-100'
                  }`}
                >
                  <div
                    className={`h-full w-full rounded-full ${
                      hasWarnings ? 'bg-amber-500' : 'bg-emerald-500'
                    }`}
                  />
                </div>

                {hasWarnings && (
                  <ul className="list-disc pl-5 space-y-1 text-xs leading-relaxed text-amber-900">
                    {appendDoneSummary.warnings.map((w, idx) => (
                      <li key={idx}>{w}</li>
                    ))}
                  </ul>
                )}

                <div className="flex flex-wrap items-center gap-2 pt-0.5">
                  {hasWarnings && (
                    <button
                      type="submit"
                      className="inline-flex items-center gap-1.5 rounded-md border border-amber-300 bg-white px-3 py-1.5 text-xs font-semibold text-amber-900 transition-colors hover:bg-amber-100 whitespace-nowrap"
                    >
                      <RefreshCw className="h-3.5 w-3.5" />
                      <span>Thử cập nhật lại</span>
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={() => {
                      setAppendDoneSummary(null);
                      setShowAppendPanel(false);
                    }}
                    className={`inline-flex items-center gap-1.5 rounded-md border bg-white px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                      hasWarnings
                        ? 'border-amber-200 text-amber-900 hover:bg-amber-100'
                        : 'border-emerald-300 text-emerald-900 hover:bg-emerald-100'
                    }`}
                  >
                    <span>Đóng &amp; xem bảng</span>
                  </button>
                </div>
              </div>
            );
          })()}

          <div className="flex items-center justify-end gap-2 border-t border-slate-100 pt-3">
            <button
              type="button"
              onClick={() => setShowAppendPanel(false)}
              className="rounded-lg border border-slate-200 px-3.5 py-2 text-xs font-medium text-slate-600 hover:bg-slate-50"
            >
              Đóng
            </button>
            <button
              type="submit"
              disabled={isAppendingSources}
              className="inline-flex items-center gap-2 rounded-lg bg-[var(--theme-primary)] px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-[var(--theme-primary-hover)] disabled:opacity-60"
            >
              {isAppendingSources ? (
                <>
                  <Loader2 className="h-3.5 w-3.5 animate-spin" />
                  <span>{appendingProgress || 'Đang đối chiếu & cập nhật...'}</span>
                </>
              ) : (
                <>
                  <Sparkles className="h-3.5 w-3.5" />
                  <span>
                    {appendTargetSheet === '__MULTI_SHEETS__' && appendMultiSheets.length > 1
                      ? `Cập nhật đồng loạt ${appendMultiSheets.length} sheet/tab`
                      : 'Tiến hành Cập nhật Báo cáo'}
                  </span>
                </>
              )}
            </button>
          </div>
          </div>
        </form>
      )}

      {/* Narrative Report Workspace (Reverse-reasoned from actual figures) */}
      {viewMode === 'narrative' && report.narrativeReport && (() => {
        const narr = isEditingNarrative && draftNarrative ? draftNarrative : report.narrativeReport;
        return (
          <div className="space-y-4">
            {/* Action Bar */}
            <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-indigo-200 bg-white px-5 py-3.5">
              <div>
                <h2 className="font-display text-sm font-bold text-slate-900">
                  Văn bản Báo cáo Tổng kết {narr.baseYear} &amp; Phương hướng năm {narr.nextYear}
                </h2>
                <p className="mt-0.5 text-xs text-slate-500">
                  {includeAppendixInWord
                    ? `Tổng hợp từ số liệu thực tế của báo cáo · Khi xuất Word sẽ tự động đính kèm các bảng đang xem làm Phụ lục 1..${totalReportTables}.`
                    : 'Tổng hợp từ số liệu thực tế của báo cáo · Đang chọn xuất Word chỉ gồm phần văn bản (không kèm Phụ lục bảng).'}
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2 min-w-0">
                <label
                  className="inline-flex items-center gap-2 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-medium text-slate-700 cursor-pointer select-none whitespace-nowrap"
                  title="Đính kèm toàn bộ bảng số liệu đang có làm Phụ lục ở cuối file Word khi tải về"
                >
                  <input
                    type="checkbox"
                    checked={includeAppendixInWord}
                    onChange={(e) => setIncludeAppendixInWord(e.target.checked)}
                    className="h-3.5 w-3.5 rounded border-slate-300 text-indigo-700 focus:ring-indigo-600"
                  />
                  <span>Kèm Phụ lục bảng số liệu cuối file Word</span>
                </label>

                {isEditingNarrative ? (
                  <>
                    <button
                      type="button"
                      onClick={() => {
                        setIsEditingNarrative(false);
                        setDraftNarrative(null);
                      }}
                      className="rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-600 hover:bg-slate-50 whitespace-nowrap"
                    >
                      Hủy chỉnh sửa
                    </button>
                    <button
                      type="button"
                      onClick={handleSaveNarrativeEdits}
                      className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-700 px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-emerald-800 whitespace-nowrap"
                    >
                      <Save className="h-3.5 w-3.5" />
                      <span>Lưu nội dung đã sửa</span>
                    </button>
                  </>
                ) : (
                  <>
                    <button
                      type="button"
                      onClick={handleStartEditNarrative}
                      className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50 whitespace-nowrap"
                    >
                      <Edit3 className="h-3.5 w-3.5" />
                      <span>Chỉnh sửa câu chữ</span>
                    </button>
                    {onGenerateNarrativeReport && (
                      <button
                        type="button"
                        disabled={isGeneratingNarrative}
                        onClick={() => {
                          setNarrativeError(null);
                          setShowNarrativeModal(true);
                        }}
                        className="inline-flex items-center gap-1.5 rounded-lg border border-indigo-200 bg-indigo-50 px-3 py-1.5 text-xs font-semibold text-indigo-900 hover:bg-indigo-100 whitespace-nowrap"
                      >
                        <Sparkles className="h-3.5 w-3.5" />
                        <span>AI viết lại / Bổ sung chỉ đạo</span>
                      </button>
                    )}
                    <button
                      type="button"
                      disabled={exportingType !== null}
                      onClick={() => runExport('narrative-word')}
                      className="inline-flex items-center gap-1.5 rounded-lg bg-indigo-700 px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-indigo-800 disabled:opacity-60 whitespace-nowrap shrink-0"
                    >
                      {exportingType === 'narrative-word' ? (
                        <Loader2 className="h-3.5 w-3.5 animate-spin" />
                      ) : (
                        <FileText className="h-3.5 w-3.5" />
                      )}
                      <span>Tải file Word Báo cáo (.docx)</span>
                    </button>
                  </>
                )}
              </div>
            </div>

            {/* Strategic Recommendations Summary Callout */}
            {(narr.recommendationsSummary || isEditingNarrative) && (
              <div className="rounded-xl border border-indigo-200 bg-indigo-50/50 p-4 space-y-1.5">
                <div className="flex items-center gap-1.5 text-xs font-bold text-indigo-950">
                  <Sparkles className="h-3.5 w-3.5 text-indigo-700 shrink-0" />
                  <span>Điểm nhấn &amp; Đề xuất kiến nghị trọng tâm cho năm {narr.nextYear} (Tư duy ngược từ số liệu):</span>
                </div>
                {isEditingNarrative && draftNarrative ? (
                  <textarea
                    rows={3}
                    value={draftNarrative.recommendationsSummary || ''}
                    onChange={(e) =>
                      setDraftNarrative({
                        ...draftNarrative,
                        recommendationsSummary: e.target.value,
                      })
                    }
                    className="w-full rounded-lg border border-indigo-200 bg-white px-3 py-2 text-xs leading-relaxed text-slate-900 focus:border-indigo-500 focus:outline-none"
                  />
                ) : (
                  <p className="text-xs leading-relaxed text-indigo-950">
                    {narr.recommendationsSummary}
                  </p>
                )}
              </div>
            )}

            {/* Formal HCMUE Paper Preview / Editor */}
            <div className="mx-auto max-w-4xl rounded-xl border border-slate-200 bg-white p-6 sm:p-10 space-y-6 text-slate-900">
              {/* Institutional Header */}
              <div className="grid grid-cols-1 gap-4 text-center sm:grid-cols-2">
                <div className="space-y-0.5 text-xs">
                  <p className="uppercase text-slate-800">TRƯỜNG ĐẠI HỌC SƯ PHẠM</p>
                  <p className="uppercase text-slate-800">THÀNH PHỐ HỒ CHÍ MINH</p>
                  <p className="font-bold uppercase underline underline-offset-4 text-slate-900">
                    PHÒNG SAU ĐẠI HỌC
                  </p>
                </div>
                <div className="space-y-0.5 text-xs">
                  <p className="font-bold uppercase text-slate-900">
                    CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM
                  </p>
                  <p className="font-bold underline underline-offset-4 text-slate-900">
                    Độc lập - Tự do - Hạnh phúc
                  </p>
                  {isEditingNarrative && draftNarrative ? (
                    <input
                      type="text"
                      value={draftNarrative.dateLine}
                      onChange={(e) =>
                        setDraftNarrative({ ...draftNarrative, dateLine: e.target.value })
                      }
                      className="mt-1 w-full rounded border border-slate-200 px-2 py-1 text-center text-xs italic text-slate-700"
                    />
                  ) : (
                    <p className="pt-1 text-xs italic text-slate-700">{narr.dateLine}</p>
                  )}
                </div>
              </div>

              {/* Document Title */}
              <div className="text-center space-y-1.5 pt-2">
                <p className="font-display text-base font-bold uppercase tracking-wide text-slate-900">
                  BÁO CÁO
                </p>
                {isEditingNarrative && draftNarrative ? (
                  <input
                    type="text"
                    value={draftNarrative.documentTitle}
                    onChange={(e) =>
                      setDraftNarrative({ ...draftNarrative, documentTitle: e.target.value })
                    }
                    className="w-full rounded border border-slate-300 px-3 py-1.5 text-center text-sm font-bold text-slate-900"
                  />
                ) : (
                  <h3 className="font-display text-base font-bold text-slate-900">
                    {narr.documentTitle}
                  </h3>
                )}
              </div>

              {/* Preamble */}
              <div className="space-y-2 text-[13px] leading-relaxed text-slate-800">
                {isEditingNarrative && draftNarrative ? (
                  <div>
                    <label className="mb-1 block text-[11px] font-semibold text-slate-500">
                      Lời mở đầu (mỗi đoạn 1 dòng):
                    </label>
                    <textarea
                      rows={3}
                      value={draftNarrative.preambleParagraphs.join('\n')}
                      onChange={(e) =>
                        setDraftNarrative({
                          ...draftNarrative,
                          preambleParagraphs: e.target.value.split('\n'),
                        })
                      }
                      className="w-full rounded-lg border border-slate-200 px-3 py-2 text-[13px] leading-relaxed"
                    />
                  </div>
                ) : (
                  narr.preambleParagraphs.map((p, idx) => (
                    <p key={idx} className="text-justify indent-7">
                      {p}
                    </p>
                  ))
                )}
              </div>

              {/* PART 1 */}
              <div className="space-y-4 border-t border-slate-100 pt-4">
                <div className="text-center">
                  <p className="font-display text-sm font-bold text-slate-900">Phần 1</p>
                  <p className="font-display text-sm font-bold uppercase text-slate-900">
                    KẾT QUẢ THỰC HIỆN NHIỆM VỤ NĂM {narr.baseYear}
                  </p>
                </div>

                <h4 className="text-sm font-bold uppercase text-slate-900">I. KẾT QUẢ ĐẠT ĐƯỢC</h4>

                {/* 1. Compliance */}
                <div className="space-y-1.5 text-[13px] leading-relaxed">
                  <p className="font-bold text-slate-900">{narr.part1ComplianceHeading}</p>
                  {isEditingNarrative && draftNarrative ? (
                    <textarea
                      rows={4}
                      value={draftNarrative.part1ComplianceBullets.join('\n')}
                      onChange={(e) =>
                        setDraftNarrative({
                          ...draftNarrative,
                          part1ComplianceBullets: e.target.value.split('\n'),
                        })
                      }
                      className="w-full rounded-lg border border-slate-200 px-3 py-2 text-[13px]"
                    />
                  ) : (
                    <ul className="space-y-1 pl-4 text-slate-800">
                      {narr.part1ComplianceBullets.map((b, i) => (
                        <li key={i} className="text-justify">
                          {b.startsWith('-') ? b : `- ${b}`}
                        </li>
                      ))}
                    </ul>
                  )}
                </div>

                {/* 2. Domain results */}
                <div className="space-y-3 text-[13px] leading-relaxed">
                  {narr.part1ResultsSections.map((sec, sIdx) => (
                    <div key={sIdx} className="space-y-1.5">
                      {isEditingNarrative && draftNarrative ? (
                        <div className="space-y-1.5 rounded-lg border border-slate-200 bg-slate-50/50 p-3">
                          <input
                            type="text"
                            value={draftNarrative.part1ResultsSections[sIdx]?.heading || ''}
                            onChange={(e) => {
                              const next = [...draftNarrative.part1ResultsSections];
                              next[sIdx] = { ...next[sIdx], heading: e.target.value };
                              setDraftNarrative({ ...draftNarrative, part1ResultsSections: next });
                            }}
                            className="w-full rounded border border-slate-200 bg-white px-2.5 py-1 text-xs font-bold text-slate-900"
                          />
                          <textarea
                            rows={4}
                            value={(draftNarrative.part1ResultsSections[sIdx]?.paragraphs || []).join('\n')}
                            onChange={(e) => {
                              const next = [...draftNarrative.part1ResultsSections];
                              next[sIdx] = { ...next[sIdx], paragraphs: e.target.value.split('\n') };
                              setDraftNarrative({ ...draftNarrative, part1ResultsSections: next });
                            }}
                            className="w-full rounded border border-slate-200 bg-white px-2.5 py-1.5 text-[13px] leading-relaxed"
                          />
                        </div>
                      ) : (
                        <>
                          <p className="font-bold text-slate-900">{sec.heading}</p>
                          {sec.paragraphs.map((p, pIdx) => (
                            <p key={pIdx} className="text-justify pl-4 text-slate-800">
                              {p}
                            </p>
                          ))}
                        </>
                      )}
                    </div>
                  ))}
                </div>

                {/* 3. Contributions */}
                <div className="space-y-1.5 text-[13px] leading-relaxed">
                  <p className="font-bold text-slate-900">{narr.part1ContributionsHeading}</p>
                  {isEditingNarrative && draftNarrative ? (
                    <textarea
                      rows={3}
                      value={draftNarrative.part1ContributionsBullets.join('\n')}
                      onChange={(e) =>
                        setDraftNarrative({
                          ...draftNarrative,
                          part1ContributionsBullets: e.target.value.split('\n'),
                        })
                      }
                      className="w-full rounded-lg border border-slate-200 px-3 py-2 text-[13px]"
                    />
                  ) : (
                    <ul className="space-y-1 pl-4 text-slate-800">
                      {narr.part1ContributionsBullets.map((b, i) => (
                        <li key={i} className="text-justify">
                          {b.startsWith('-') ? b : `- ${b}`}
                        </li>
                      ))}
                    </ul>
                  )}
                </div>

                {/* 4. Highlights Table */}
                {narr.part1Highlights.length > 0 && (
                  <div className="space-y-2">
                    <p className="text-[13px] font-bold text-slate-900">
                      4. Các hoạt động, số liệu nổi bật của đơn vị thực hiện trong năm {narr.baseYear}
                    </p>
                    <HorizontalScrollFrame className="overflow-hidden rounded-lg border border-slate-300">
                      <table className="w-full border-collapse text-xs">
                        <thead>
                          <tr className="bg-slate-100 text-slate-900">
                            <th className="w-14 border-b border-r border-slate-300 px-3 py-2 text-center font-bold">
                              TT
                            </th>
                            <th className="w-2/5 border-b border-r border-slate-300 px-3 py-2 text-left font-bold">
                              Hoạt động
                            </th>
                            <th className="border-b border-slate-300 px-3 py-2 text-left font-bold">
                              Số liệu
                            </th>
                          </tr>
                        </thead>
                        <tbody>
                          {narr.part1Highlights.map((h, idx) => (
                            <tr key={idx} className="border-b border-slate-200 last:border-b-0">
                              <td className="border-r border-slate-200 px-3 py-2 text-center font-mono-num">
                                {h.tt || idx + 1}
                              </td>
                              <td className="border-r border-slate-200 px-3 py-2 font-medium text-slate-900">
                                {isEditingNarrative && draftNarrative ? (
                                  <input
                                    type="text"
                                    value={draftNarrative.part1Highlights[idx]?.activity || ''}
                                    onChange={(e) => {
                                      const next = [...draftNarrative.part1Highlights];
                                      next[idx] = { ...next[idx], activity: e.target.value };
                                      setDraftNarrative({ ...draftNarrative, part1Highlights: next });
                                    }}
                                    className="w-full rounded border border-slate-200 px-2 py-1 text-xs"
                                  />
                                ) : (
                                  h.activity
                                )}
                              </td>
                              <td className="px-3 py-2 text-slate-800 whitespace-pre-wrap">
                                {isEditingNarrative && draftNarrative ? (
                                  <textarea
                                    rows={2}
                                    value={draftNarrative.part1Highlights[idx]?.metrics || ''}
                                    onChange={(e) => {
                                      const next = [...draftNarrative.part1Highlights];
                                      next[idx] = { ...next[idx], metrics: e.target.value };
                                      setDraftNarrative({ ...draftNarrative, part1Highlights: next });
                                    }}
                                    className="w-full rounded border border-slate-200 px-2 py-1 text-xs"
                                  />
                                ) : (
                                  h.metrics
                                )}
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </HorizontalScrollFrame>
                  </div>
                )}

                {/* II. TỒN TẠI, HẠN CHẾ, NGUYÊN NHÂN & BIỆN PHÁP */}
                <div className="space-y-3 pt-2 text-[13px] leading-relaxed">
                  <h4 className="text-sm font-bold uppercase text-slate-900">
                    II. TỒN TẠI, HẠN CHẾ VÀ NGUYÊN NHÂN
                  </h4>
                  <div>
                    <p className="font-bold text-slate-900">1. Tồn tại, hạn chế</p>
                    {isEditingNarrative && draftNarrative ? (
                      <textarea
                        rows={3}
                        value={draftNarrative.part1Limitations.join('\n')}
                        onChange={(e) =>
                          setDraftNarrative({
                            ...draftNarrative,
                            part1Limitations: e.target.value.split('\n'),
                          })
                        }
                        className="mt-1 w-full rounded-lg border border-slate-200 px-3 py-2 text-[13px]"
                      />
                    ) : (
                      <ul className="space-y-1 pl-4 text-slate-800">
                        {narr.part1Limitations.map((item, i) => (
                          <li key={i} className="text-justify">
                            {item.startsWith('-') ? item : `- ${item}`}
                          </li>
                        ))}
                      </ul>
                    )}
                  </div>
                  <div>
                    <p className="font-bold text-slate-900">2. Nguyên nhân của tồn tại, hạn chế</p>
                    {isEditingNarrative && draftNarrative ? (
                      <textarea
                        rows={3}
                        value={draftNarrative.part1Causes.join('\n')}
                        onChange={(e) =>
                          setDraftNarrative({
                            ...draftNarrative,
                            part1Causes: e.target.value.split('\n'),
                          })
                        }
                        className="mt-1 w-full rounded-lg border border-slate-200 px-3 py-2 text-[13px]"
                      />
                    ) : (
                      <ul className="space-y-1 pl-4 text-slate-800">
                        {narr.part1Causes.map((item, i) => (
                          <li key={i} className="text-justify">
                            {item.startsWith('-') ? item : `- ${item}`}
                          </li>
                        ))}
                      </ul>
                    )}
                  </div>
                  <div>
                    <p className="font-bold text-slate-900">3. Biện pháp khắc phục</p>
                    {isEditingNarrative && draftNarrative ? (
                      <textarea
                        rows={3}
                        value={draftNarrative.part1Remedies.join('\n')}
                        onChange={(e) =>
                          setDraftNarrative({
                            ...draftNarrative,
                            part1Remedies: e.target.value.split('\n'),
                          })
                        }
                        className="mt-1 w-full rounded-lg border border-slate-200 px-3 py-2 text-[13px]"
                      />
                    ) : (
                      <ul className="space-y-1 pl-4 text-slate-800">
                        {narr.part1Remedies.map((item, i) => (
                          <li key={i} className="text-justify">
                            {item.startsWith('-') ? item : `- ${item}`}
                          </li>
                        ))}
                      </ul>
                    )}
                  </div>
                </div>
              </div>

              {/* PART 2 */}
              <div className="space-y-4 border-t border-slate-200 pt-5">
                <div className="text-center">
                  <p className="font-display text-sm font-bold text-slate-900">Phần 2</p>
                  <p className="font-display text-sm font-bold uppercase text-slate-900">
                    PHƯƠNG HƯỚNG, NHIỆM VỤ TRỌNG TÂM NĂM {narr.nextYear}
                  </p>
                </div>

                <h4 className="text-sm font-bold text-slate-900">
                  I. Phương hướng và đề xuất, kiến nghị
                </h4>
                <div className="space-y-3 text-[13px] leading-relaxed">
                  {narr.part2DirectionsSections.map((sec, sIdx) => (
                    <div key={sIdx} className="space-y-1.5">
                      {isEditingNarrative && draftNarrative ? (
                        <div className="space-y-1.5 rounded-lg border border-slate-200 bg-slate-50/50 p-3">
                          <input
                            type="text"
                            value={draftNarrative.part2DirectionsSections[sIdx]?.heading || ''}
                            onChange={(e) => {
                              const next = [...draftNarrative.part2DirectionsSections];
                              next[sIdx] = { ...next[sIdx], heading: e.target.value };
                              setDraftNarrative({ ...draftNarrative, part2DirectionsSections: next });
                            }}
                            className="w-full rounded border border-slate-200 bg-white px-2.5 py-1 text-xs font-bold text-slate-900"
                          />
                          <textarea
                            rows={4}
                            value={(draftNarrative.part2DirectionsSections[sIdx]?.paragraphs || []).join('\n')}
                            onChange={(e) => {
                              const next = [...draftNarrative.part2DirectionsSections];
                              next[sIdx] = { ...next[sIdx], paragraphs: e.target.value.split('\n') };
                              setDraftNarrative({ ...draftNarrative, part2DirectionsSections: next });
                            }}
                            className="w-full rounded border border-slate-200 bg-white px-2.5 py-1.5 text-[13px] leading-relaxed"
                          />
                        </div>
                      ) : (
                        <>
                          <p className="font-bold text-slate-900">{sec.heading}</p>
                          {sec.paragraphs.map((p, pIdx) => (
                            <p key={pIdx} className="text-justify pl-4 text-slate-800">
                              {p}
                            </p>
                          ))}
                        </>
                      )}
                    </div>
                  ))}
                </div>

                {/* II. Key Tasks */}
                {narr.part2KeyTasks.length > 0 && (
                  <div className="space-y-2 pt-2">
                    <h4 className="text-sm font-bold text-slate-900">
                      II. Các nhiệm vụ trọng tâm năm {narr.nextYear}
                    </h4>
                    <HorizontalScrollFrame className="overflow-hidden rounded-lg border border-slate-300">
                      <table className="w-full border-collapse text-xs">
                        <thead>
                          <tr className="bg-slate-100 text-slate-900">
                            <th className="w-14 border-b border-r border-slate-300 px-3 py-2 text-center font-bold">
                              TT
                            </th>
                            <th className="border-b border-r border-slate-300 px-3 py-2 text-left font-bold">
                              Nhiệm vụ trọng tâm và chỉ tiêu
                            </th>
                            <th className="w-36 border-b border-slate-300 px-3 py-2 text-center font-bold">
                              Thời hạn hoàn thành
                            </th>
                          </tr>
                        </thead>
                        <tbody>
                          {narr.part2KeyTasks.map((t, idx) => (
                            <tr key={idx} className="border-b border-slate-200 last:border-b-0">
                              <td className="border-r border-slate-200 px-3 py-2 text-center font-mono-num">
                                {t.tt || idx + 1}
                              </td>
                              <td className="border-r border-slate-200 px-3 py-2 text-slate-900 whitespace-pre-wrap">
                                {isEditingNarrative && draftNarrative ? (
                                  <textarea
                                    rows={2}
                                    value={draftNarrative.part2KeyTasks[idx]?.taskAndTarget || ''}
                                    onChange={(e) => {
                                      const next = [...draftNarrative.part2KeyTasks];
                                      next[idx] = { ...next[idx], taskAndTarget: e.target.value };
                                      setDraftNarrative({ ...draftNarrative, part2KeyTasks: next });
                                    }}
                                    className="w-full rounded border border-slate-200 px-2 py-1 text-xs"
                                  />
                                ) : (
                                  t.taskAndTarget
                                )}
                              </td>
                              <td className="px-3 py-2 text-center font-medium text-slate-800">
                                {isEditingNarrative && draftNarrative ? (
                                  <input
                                    type="text"
                                    value={draftNarrative.part2KeyTasks[idx]?.deadline || ''}
                                    onChange={(e) => {
                                      const next = [...draftNarrative.part2KeyTasks];
                                      next[idx] = { ...next[idx], deadline: e.target.value };
                                      setDraftNarrative({ ...draftNarrative, part2KeyTasks: next });
                                    }}
                                    className="w-full rounded border border-slate-200 px-2 py-1 text-center text-xs"
                                  />
                                ) : (
                                  t.deadline
                                )}
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </HorizontalScrollFrame>
                  </div>
                )}
              </div>

              {/* Signature & Appendix link */}
              <div className="flex flex-wrap items-center justify-between gap-4 border-t border-slate-200 pt-4 text-xs text-slate-600">
                <span>
                  {includeAppendixInWord ? (
                    <>
                      Khi bấm <strong>Tải file Word Báo cáo (.docx)</strong>, hệ thống tự động gắn đầy đủ khối <em>Nơi nhận</em>, chữ ký <em>Trưởng phòng Sau đại học</em> và toàn bộ bảng số liệu đang có làm <strong>Phụ lục 1..{totalReportTables}</strong>.
                    </>
                  ) : (
                    <>
                      Khi bấm <strong>Tải file Word Báo cáo (.docx)</strong>, hệ thống sẽ xuất văn bản kèm khối <em>Nơi nhận</em> và chữ ký <em>Trưởng phòng Sau đại học</em> (không đính kèm Phụ lục bảng).
                    </>
                  )}
                </span>
                <button
                  type="button"
                  onClick={() => setViewMode('table')}
                  className="font-semibold text-[var(--theme-primary-text)] hover:underline whitespace-nowrap"
                >
                  Xem lại bảng Phụ lục số liệu →
                </button>
              </div>
            </div>
          </div>
        );
      })()}

      {/* Data Table Mode */}
      {viewMode === 'table' && (
      <>
      {/* Official Document Preview Header when in Official Mode */}
      {exportMode === 'official' && (
        <div className="rounded-xl border border-slate-200 bg-white px-8 py-6">
          <div className="grid grid-cols-1 gap-4 text-center sm:grid-cols-2">
            <div>
              <p className="text-xs uppercase text-slate-700">BỘ GIÁO DỤC VÀ ĐÀO TẠO</p>
              <p className="text-xs font-bold uppercase text-slate-900">
                TRƯỜNG ĐẠI HỌC SƯ PHẠM TP. HỒ CHÍ MINH
              </p>
              <p className="text-xs font-bold uppercase underline underline-offset-4 text-slate-900">
                PHÒNG SAU ĐẠI HỌC
              </p>
            </div>
            <div>
              <p className="text-xs font-bold uppercase text-slate-900">
                CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM
              </p>
              <p className="text-xs font-bold underline underline-offset-4 text-slate-900">
                Độc lập - Tự do - Hạnh phúc
              </p>
              <p className="mt-1 text-xs italic text-slate-600">
                Thành phố Hồ Chí Minh, ngày {new Date().getDate()} tháng {new Date().getMonth() + 1} năm {new Date().getFullYear()}
              </p>
            </div>
          </div>
          <div className="mt-5 text-center">
            <h2 className="font-display text-base font-bold uppercase text-slate-900">
              {report.title}
            </h2>
            <p className="mt-1 text-xs italic text-slate-600">
              Năm học {report.academicYear} · {report.semesterOrBatch}
            </p>
          </div>
        </div>
      )}

      {/* Sheet Tabs + Untouched Template Sheets Bar */}
      {((hasSheetTabs && report.sheets!.length > 1) || storedTemplateSheets.length > 1) && (
        <div className="rounded-xl border border-slate-200 bg-white p-3 space-y-2">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="px-1 text-xs font-semibold text-slate-700">
                Các sheet/tab của báo cáo:
              </span>
            {hasSheetTabs ? (
              report.sheets!.map((s, idx) => {
                const isSelected = idx === safeSheetIdx;
                return (
                  <button
                    key={`${s.sheetName}-${idx}`}
                    type="button"
                    onClick={() => setActiveSheetIndex(idx)}
                    className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-semibold transition-colors ${
                      isSelected
                        ? 'bg-[var(--theme-primary)] text-white'
                        : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                    }`}
                  >
                    <span>{s.sheetName}</span>
                    <span
                      className={`font-mono-num text-[11px] ${
                        isSelected ? 'text-white/80' : 'text-slate-500'
                      }`}
                    >
                      ({s.rows.length})
                    </span>
                  </button>
                );
              })
            ) : (
              <span className="inline-flex items-center gap-1.5 rounded-lg bg-[var(--theme-primary)] px-3 py-1.5 text-xs font-semibold text-white">
                <span>Bảng hiện tại</span>
                <span className="font-mono-num text-[11px] text-white/80">
                  ({activeRows.length})
                </span>
              </span>
            )}
            {(() => {
              const completedNames = new Set(
                (report.sheets || []).map((s) => s.sheetName.trim().toLowerCase())
              );
              const untouchedSheets = storedTemplateSheets.filter(
                (ts) => ts.rowCount > 0 && !completedNames.has(ts.sheetName.trim().toLowerCase())
              );
              if (untouchedSheets.length === 0) return null;

              const openAppendForSheet = (sheetTarget: string, multiList?: string[]) => {
                setAppendTargetSheet(sheetTarget);
                if (multiList) setAppendMultiSheets(multiList);
                openAppendPanelWithContext();
              };

              return (
                <>
                  <span className="mx-1 text-slate-300" aria-hidden="true">|</span>
                  <span className="text-[11px] font-medium text-slate-500">
                    Sheet khác trong mẫu (chưa điền):
                  </span>
                  {untouchedSheets.map((ts) => (
                    <button
                      key={ts.sheetName}
                      type="button"
                      onClick={() => openAppendForSheet(ts.sheetName)}
                      className="inline-flex items-center gap-1 rounded-lg border border-dashed border-[var(--theme-primary)]/50 bg-[var(--theme-primary-soft)]/50 px-2.5 py-1 text-xs font-medium text-[var(--theme-primary-text)] transition-colors hover:bg-[var(--theme-primary-soft)]"
                      title={`Bấm để nạp dữ liệu điền tiếp sheet "${ts.sheetName}" mà không làm mất các sheet đã làm`}
                    >
                      <Plus className="h-3 w-3" />
                      <span>{ts.sheetName}</span>
                      <span className="font-mono-num text-[10px] opacity-75">({ts.rowCount}d)</span>
                    </button>
                  ))}
                  {untouchedSheets.length > 1 && (
                    <button
                      type="button"
                      onClick={() =>
                        openAppendForSheet(
                          '__MULTI_SHEETS__',
                          untouchedSheets.map((u) => u.sheetName)
                        )
                      }
                      className="inline-flex items-center gap-1 rounded-lg border border-indigo-200 bg-indigo-50 px-2.5 py-1 text-xs font-semibold text-indigo-800 hover:bg-indigo-100"
                    >
                      <Layers className="h-3 w-3" />
                      <span>Bổ sung nhiều sheet ({untouchedSheets.length})</span>
                    </button>
                  )}
                </>
              );
            })()}
            </div>
            {activeSheet?.engine && (
              <span className="px-1 text-[11px] text-slate-500 whitespace-nowrap shrink-0">
                {activeSheet.engine === 'fast-algorithm'
                  ? 'Cách xử lý: Tự động khớp bảng chuẩn'
                  : activeSheet.engine === 'hybrid-ai'
                    ? 'Cách xử lý: Kết hợp tự động & AI'
                    : 'Cách xử lý: AI đối chiếu & tổng hợp'}
              </span>
            )}
          </div>
          {storedTemplateSheets.length > 1 && (
            <p className="px-1 text-[11px] text-slate-500">
              Khi cập nhật hoặc điền riêng 1 sheet, các sheet khác đã làm trong báo cáo và các sheet còn lại trong file Excel mẫu gốc vẫn được giữ nguyên 100%.
            </p>
          )}
        </div>
      )}

      {/* Interactive Spreadsheet / Data Table */}
      <div className="overflow-hidden rounded-xl border border-slate-200 bg-white">
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 bg-slate-50/70 px-4 py-2 text-[11px] text-slate-600">
          <span>
            Kéo vạch bên phải tiêu đề cột để thu nhỏ / mở rộng từng cột ({activeColumns.length} cột dữ liệu)
          </span>
          <div className="flex flex-wrap items-center gap-1.5">
            <button
              type="button"
              onClick={() => setCompactLines((v) => !v)}
              className={`rounded border px-2.5 py-1 font-medium transition-colors ${
                compactLines
                  ? 'border-[var(--theme-primary)] bg-[var(--theme-primary-soft)] text-[var(--theme-primary-text)]'
                  : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-100'
              }`}
              title="Cắt gọn nội dung mỗi ô trên 1 dòng để nhìn được nhiều dòng hơn"
            >
              {compactLines ? 'Đang gọn 1 dòng' : 'Gọn 1 dòng'}
            </button>
            <button
              type="button"
              onClick={() =>
                applyReportCompactPreset(
                  [
                    ...activeColumns.map((c) => ({
                      key: c.id,
                      label: c.label,
                      isNumeric: c.isNumeric,
                    })),
                    ...(showReconciliationCol
                      ? [{ key: '__reconciliation_note__', label: 'Ghi chú', isNumeric: false }]
                      : []),
                  ],
                  { __delete__: 44 }
                )
              }
              className="rounded border border-slate-200 bg-white px-2.5 py-1 font-medium text-slate-700 hover:bg-slate-100"
              title="Thu nhỏ tất cả các cột để xem nhiều cột cùng lúc"
            >
              Thu gọn cột
            </button>
            {hasReportCustomWidths && (
              <button
                type="button"
                onClick={resetReportColWidths}
                className="rounded border border-slate-200 bg-white px-2.5 py-1 font-medium text-slate-600 hover:bg-slate-100"
              >
                Mặc định
              </button>
            )}
          </div>
        </div>
        {(() => {
          const orderedKeys = [
            ...activeColumns.map((c) => c.id),
            ...(showReconciliationCol ? ['__reconciliation_note__'] : []),
            '__delete__',
          ];
          const totalWidth = getReportTotalWidth(orderedKeys, 120);
          return (
            <HorizontalScrollFrame>
              <table
                ref={reportTableRef}
                style={totalWidth ? { tableLayout: 'fixed', width: `${totalWidth}px` } : undefined}
                className={`${totalWidth ? '' : 'w-full'} border-collapse text-left text-sm`}
              >
                {hasReportCustomWidths && (
                  <colgroup>
                    {activeColumns.map((col) => (
                      <col
                        key={col.id}
                        style={
                          reportColWidths[col.id]
                            ? { width: `${reportColWidths[col.id]}px` }
                            : undefined
                        }
                      />
                    ))}
                    {showReconciliationCol && (
                      <col
                        style={
                          reportColWidths.__reconciliation_note__
                            ? { width: `${reportColWidths.__reconciliation_note__}px` }
                            : { width: '180px' }
                        }
                      />
                    )}
                    <col
                      style={
                        reportColWidths.__delete__
                          ? { width: `${reportColWidths.__delete__}px` }
                          : { width: '44px' }
                      }
                    />
                  </colgroup>
                )}
                <thead>
                  <tr
                    className={
                      exportMode === 'review'
                        ? 'bg-[var(--theme-table-head-bg)] text-[var(--theme-table-head-text)]'
                        : 'bg-slate-100 text-slate-900'
                    }
                  >
                    {activeColumns.map((col) => (
                      <th
                        key={col.id}
                        data-col-key={col.id}
                        className={`relative select-none border-b border-r border-slate-300/40 px-3.5 py-3 text-xs font-semibold ${
                          col.align === 'right'
                            ? 'text-right'
                            : col.align === 'center'
                              ? 'text-center'
                              : 'text-left'
                        }`}
                      >
                        <div className={compactLines || hasReportCustomWidths ? 'truncate pr-1.5' : 'pr-1.5'}>
                          {col.label}
                        </div>
                        {exportMode === 'review' && col.colLetter && (
                          <div className="mt-0.5 font-mono-num text-[10px] font-normal opacity-80 truncate">
                            Cột {col.colLetter}
                          </div>
                        )}
                        <div
                          role="separator"
                          aria-orientation="vertical"
                          title="Kéo trái/phải để thu nhỏ hoặc mở rộng cột"
                          onPointerDown={(e) => startReportColResize(col.id, e)}
                          className="group/resizer absolute right-0 top-0 bottom-0 z-20 flex w-2.5 cursor-col-resize items-center justify-center touch-none hover:bg-white/15"
                        >
                          <span
                            className={`h-5 w-[2px] rounded-full transition-all group-hover/resizer:h-7 ${
                              exportMode === 'review'
                                ? 'bg-white/40 group-hover/resizer:bg-white'
                                : 'bg-slate-300 group-hover/resizer:bg-[var(--theme-primary)]'
                            }`}
                          />
                        </div>
                      </th>
                    ))}
                    {showReconciliationCol && (
                      <th
                        data-col-key="__reconciliation_note__"
                        className={`relative select-none border-b border-r border-slate-300/40 px-3.5 py-3 text-xs font-semibold ${
                          hasReportCustomWidths ? '' : 'min-w-[220px]'
                        }`}
                      >
                        <div className="truncate pr-1.5">Ghi chú đối chiếu</div>
                        <div
                          role="separator"
                          aria-orientation="vertical"
                          title="Kéo trái/phải để đổi độ rộng cột ghi chú"
                          onPointerDown={(e) => startReportColResize('__reconciliation_note__', e)}
                          className="group/resizer absolute right-0 top-0 bottom-0 z-20 flex w-2.5 cursor-col-resize items-center justify-center touch-none hover:bg-white/15"
                        >
                          <span
                            className={`h-5 w-[2px] rounded-full transition-all group-hover/resizer:h-7 ${
                              exportMode === 'review'
                                ? 'bg-white/40 group-hover/resizer:bg-white'
                                : 'bg-slate-300 group-hover/resizer:bg-[var(--theme-primary)]'
                            }`}
                          />
                        </div>
                      </th>
                    )}
                    <th
                      data-col-key="__delete__"
                      className="border-b px-2 py-3 text-center text-xs font-semibold w-11"
                    >
                      Xóa
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {groupedSections.length === 0 ? (
                    <tr>
                      <td
                        colSpan={activeColumns.length + (showReconciliationCol ? 2 : 1)}
                        className="px-6 py-10 text-center text-sm text-slate-500"
                      >
                        Không có dòng nào khớp với bộ lọc hiện tại.
                      </td>
                    </tr>
                  ) : (
                    groupedSections.map((group) => (
                      <React.Fragment key={group.section}>
                        {/* Section Subheader Row */}
                        <tr
                          className={
                            exportMode === 'review'
                              ? 'bg-[var(--theme-section-bg)] text-[var(--theme-section-text)]'
                              : 'bg-slate-50 text-slate-900'
                          }
                        >
                          <td
                            colSpan={activeColumns.length + (showReconciliationCol ? 2 : 1)}
                            className="border-y border-slate-200 px-3.5 py-2.5 text-xs font-bold"
                          >
                            {group.section}
                          </td>
                        </tr>

                        {group.items.map((row) => (
                          <tr key={row.id} className="group border-b border-slate-200 last:border-b-0">
                            {activeColumns.map((col) => {
                              const cell = row.cells[col.id] || {
                                value: '',
                                status: 'matched' as CellStatus,
                                note: '',
                              };
                              const style = CELL_STYLES[cell.status] || CELL_STYLES.matched;
                              const bg = exportMode === 'review' ? style.bgClass : 'bg-white';
                              const txt = exportMode === 'review' ? style.textClass : 'text-slate-900';

                              return (
                                <td
                                  key={col.id}
                                  onClick={() =>
                                    setEditingCell({
                                      rowId: row.id,
                                      columnId: col.id,
                                      columnLabel: col.label,
                                      rowSection: row.section,
                                      cell: { ...cell },
                                      reconciliationNote: row.reconciliationNote,
                                    })
                                  }
                                  title={
                                    cell.note
                                      ? `${cell.value || '—'} · ${style.label}: ${cell.note} (Bấm để sửa)`
                                      : `${cell.value || '—'} (Bấm để chỉnh sửa ô)`
                                  }
                                  className={`cursor-pointer border-r border-slate-200 px-3.5 py-2.5 align-top transition-colors hover:ring-2 hover:ring-inset hover:ring-[var(--theme-primary)]/50 ${bg} ${txt} ${
                                    col.align === 'right'
                                      ? 'text-right'
                                      : col.align === 'center'
                                        ? 'text-center'
                                        : 'text-left'
                                  }`}
                                >
                                  <div
                                    className={`text-[13px] leading-snug ${
                                      col.isNumeric ? 'font-mono-num' : ''
                                    } ${
                                      compactLines
                                        ? 'truncate'
                                        : hasReportCustomWidths
                                          ? 'break-words'
                                          : ''
                                    } ${
                                      exportMode === 'review' && cell.status === 'conflict'
                                        ? 'font-semibold'
                                        : 'font-normal'
                                    }`}
                                  >
                                    {cell.value || '—'}
                                  </div>
                                  {/* Explicit non-color state label for accessibility in Review mode */}
                                  {exportMode === 'review' && cell.status !== 'matched' && (
                                    <div className={`mt-0.5 text-[10px] font-medium truncate ${style.badgeClass}`}>
                                      {style.label}
                                    </div>
                                  )}
                                </td>
                              );
                            })}

                            {showReconciliationCol && (
                              <td
                                onClick={() => {
                                  const firstCol = activeColumns[0];
                                  if (!firstCol) return;
                                  setEditingCell({
                                    rowId: row.id,
                                    columnId: firstCol.id,
                                    columnLabel: firstCol.label,
                                    rowSection: row.section,
                                    cell: { ...(row.cells[firstCol.id] || { value: '', status: 'matched' }) },
                                    reconciliationNote: row.reconciliationNote,
                                  });
                                }}
                                title={row.reconciliationNote || '—'}
                                className={`cursor-pointer border-r border-slate-200 bg-white px-3.5 py-2.5 align-top text-xs leading-relaxed text-slate-600 hover:bg-slate-50 ${
                                  compactLines ? 'truncate' : 'break-words'
                                }`}
                              >
                                {row.reconciliationNote || '—'}
                              </td>
                            )}

                            <td className="px-2 py-2.5 text-center align-middle bg-white">
                              <button
                                type="button"
                                onClick={() => handleDeleteRow(row.id)}
                                title="Xóa dòng chỉ tiêu"
                                className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600"
                              >
                                <Trash2 className="h-3.5 w-3.5" />
                              </button>
                            </td>
                          </tr>
                        ))}
                      </React.Fragment>
                    ))
                  )}
                </tbody>
              </table>
            </HorizontalScrollFrame>
          );
        })()}
      </div>

      {/* Official Signatures Block & Bottom Return Actions in Official Mode */}
      {exportMode === 'official' && (
        <div className="rounded-xl border border-slate-200 bg-white p-6 space-y-6">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-8 text-center text-xs">
            <div>
              <p className="font-bold uppercase text-slate-800">NGƯỜI LẬP BÁO CÁO</p>
              <p className="italic text-slate-500 mt-1">(Ký và ghi rõ họ tên)</p>
              <div className="h-20" />
            </div>
            <div>
              <p className="font-bold uppercase text-slate-800">TRƯỞNG PHÒNG SAU ĐẠI HỌC</p>
              <p className="italic text-slate-500 mt-1">(Ký và ghi rõ họ tên)</p>
              <div className="h-20" />
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-100 pt-4">
            <button
              type="button"
              onClick={() => setExportMode('review')}
              className="inline-flex items-center gap-1.5 rounded-lg border-2 border-amber-400 bg-amber-50 px-4 py-2 text-xs font-bold text-amber-900 hover:bg-amber-100 shadow-xs"
            >
              <ArrowLeft className="h-4 w-4 text-amber-700" />
              <span>Trở về trước để cập nhật</span>
            </button>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => {
                  setExportMode('review');
                  setShowAppendPanel(true);
                }}
                className="inline-flex items-center gap-1.5 rounded-lg bg-[var(--theme-primary-soft)] border border-[var(--theme-primary)]/40 px-3.5 py-2 text-xs font-semibold text-[var(--theme-primary-text)] hover:opacity-90"
              >
                <RefreshCw className="h-3.5 w-3.5" />
                <span>Cập nhật số liệu</span>
              </button>
              <button
                type="button"
                onClick={() => runExport('excel')}
                className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-200 bg-emerald-50 px-3.5 py-2 text-xs font-semibold text-emerald-800 hover:bg-emerald-100"
              >
                <FileSpreadsheet className="h-3.5 w-3.5" />
                <span>Xuất Excel</span>
              </button>
              <button
                type="button"
                onClick={() => runExport('word')}
                className="inline-flex items-center gap-1.5 rounded-lg bg-[var(--theme-primary)] px-3.5 py-2 text-xs font-semibold text-white hover:bg-[var(--theme-primary-hover)]"
              >
                <FileText className="h-3.5 w-3.5" />
                <span>Xuất Word</span>
              </button>
              <button
                type="button"
                onClick={() => runExport('pdf')}
                className="inline-flex items-center gap-1.5 rounded-lg border border-rose-200 bg-rose-50 px-3.5 py-2 text-xs font-semibold text-rose-800 hover:bg-rose-100"
              >
                <Download className="h-3.5 w-3.5" />
                <span>Xuất PDF</span>
              </button>
            </div>
          </div>
        </div>
      )}
      </>
      )}

      {/* Generate Narrative Report Modal */}
      {showNarrativeModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4">
          <form
            onSubmit={handleConfirmGenerateNarrative}
            className="w-full max-w-lg rounded-xl border border-slate-200 bg-white p-6 shadow-xl space-y-4"
          >
            <div className="flex items-start justify-between gap-3 border-b border-slate-100 pb-3">
              <div>
                <h3 className="font-display text-base font-bold text-slate-900">
                  Lập Báo cáo Tổng kết &amp; Đề xuất năm sau (Tư duy ngược)
                </h3>
                <p className="mt-0.5 text-xs text-slate-500">
                  AI sẽ đối chiếu toàn bộ bảng số liệu hiện có của báo cáo (và Kho Tổng liên quan) để soạn văn bản Tổng kết theo chuẩn Trường ĐHSP TP.HCM.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowNarrativeModal(false)}
                className="rounded p-1 text-slate-400 hover:bg-slate-100"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            {narrativeError && (
              <div className="rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
                {narrativeError}
              </div>
            )}

            <div>
              <label className="mb-1.5 block text-xs font-semibold text-slate-700">
                Chỉ đạo / Trọng tâm đề xuất bổ sung (không bắt buộc)
              </label>
              <textarea
                rows={4}
                value={narrativeGuidanceDraft}
                onChange={(e) => setNarrativeGuidanceDraft(e.target.value)}
                placeholder="Ví dụ: Tập trung phân tích kết quả tuyển sinh từng ngành theo chỉ tiêu; đề xuất điều chỉnh chỉ tiêu và giải pháp truyền thông tuyển sinh năm 2027 cho các ngành tuyển chưa đủ chỉ tiêu..."
                className="w-full rounded-lg border border-slate-200 px-3 py-2 text-xs leading-relaxed text-slate-900 placeholder:text-slate-400 focus:border-indigo-600 focus:outline-none"
              />
            </div>

            <div className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2.5 text-[11px] text-slate-600 leading-relaxed">
              Cam kết giữ nguyên 100% số liệu thực tế từ bảng (không tự bịa số liệu). Sau khi tạo xong, Thầy có thể sửa câu chữ trực tiếp và xuất ra file Word chuẩn ĐHSP TP.HCM kèm Phụ lục bảng.
            </div>

            <div className="flex items-center justify-end gap-2 border-t border-slate-100 pt-4">
              <button
                type="button"
                disabled={isGeneratingNarrative}
                onClick={() => setShowNarrativeModal(false)}
                className="rounded-lg border border-slate-200 px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50"
              >
                Hủy
              </button>
              <button
                type="submit"
                disabled={isGeneratingNarrative}
                className="inline-flex items-center gap-1.5 rounded-lg bg-indigo-700 px-4 py-2 text-xs font-semibold text-white hover:bg-indigo-800 disabled:opacity-60"
              >
                {isGeneratingNarrative ? (
                  <>
                    <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    <span>Đang phân tích &amp; soạn báo cáo...</span>
                  </>
                ) : (
                  <>
                    <Sparkles className="h-3.5 w-3.5" />
                    <span>Bắt đầu viết Báo cáo Tổng kết</span>
                  </>
                )}
              </button>
            </div>
          </form>
        </div>
      )}

      {/* Inline Cell Editor Modal */}
      {editingCell && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4">
          <div className="w-full max-w-lg rounded-xl border border-slate-200 bg-white p-6 shadow-xl">
            <div className="flex items-start justify-between gap-3 border-b border-slate-100 pb-3">
              <div>
                <h3 className="font-display text-base font-bold text-slate-900">
                  Chỉnh sửa dữ liệu & đối chiếu ô
                </h3>
                <p className="mt-0.5 text-xs text-slate-500">
                  {editingCell.rowSection} · Cột: {editingCell.columnLabel}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setEditingCell(null)}
                className="rounded p-1 text-slate-400 hover:bg-slate-100"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="mt-4 space-y-4">
              <div>
                <label className="mb-1.5 block text-xs font-semibold text-slate-700">
                  Giá trị hiển thị
                </label>
                <input
                  type="text"
                  value={editingCell.cell.value}
                  onChange={(e) =>
                    setEditingCell({
                      ...editingCell,
                      cell: { ...editingCell.cell, value: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
                />
              </div>

              <div>
                <label className="mb-1.5 block text-xs font-semibold text-slate-700">
                  Trạng thái đối chiếu (Màu sắc ô)
                </label>
                <div className="grid grid-cols-2 gap-2">
                  {(
                    [
                      { id: 'matched', label: 'Khớp mẫu (Nền trắng)', cls: 'bg-white border-slate-300 text-slate-900' },
                      { id: 'synthesized', label: 'Mới tổng hợp (Xanh)', cls: 'bg-[#E6F4EA] border-[#137333]/40 text-[#137333]' },
                      { id: 'conflict', label: 'Sai lệch (Vàng/Đỏ)', cls: 'bg-[#FEF7E0] border-[#B06000]/40 text-[#B06000]' },
                      { id: 'missing', label: 'Thiếu dữ liệu (Xám)', cls: 'bg-[#F1F3F4] border-slate-300 text-[#5F6368]' },
                    ] as const
                  ).map((opt) => (
                    <button
                      key={opt.id}
                      type="button"
                      onClick={() =>
                        setEditingCell({
                          ...editingCell,
                          cell: { ...editingCell.cell, status: opt.id },
                        })
                      }
                      className={`rounded-lg border px-3 py-2 text-left text-xs font-medium transition-all ${
                        opt.cls
                      } ${
                        editingCell.cell.status === opt.id
                          ? 'ring-2 ring-[var(--theme-primary)]'
                          : 'opacity-80 hover:opacity-100'
                      }`}
                    >
                      {opt.label}
                    </button>
                  ))}
                </div>
              </div>

              <div>
                <label className="mb-1.5 block text-xs font-semibold text-slate-700">
                  Ghi chú chi tiết của ô
                </label>
                <input
                  type="text"
                  value={editingCell.cell.note || ''}
                  onChange={(e) =>
                    setEditingCell({
                      ...editingCell,
                      cell: { ...editingCell.cell, note: e.target.value },
                    })
                  }
                  placeholder="[Đã đối chiếu sổ gốc...]"
                  className="w-full rounded-lg border border-slate-200 px-3 py-2 text-xs text-slate-800 focus:border-[var(--theme-primary)] focus:outline-none"
                />
              </div>

              <div>
                <label className="mb-1.5 block text-xs font-semibold text-slate-700">
                  Ghi chú đối chiếu toàn dòng (cột Ghi chú đối chiếu)
                </label>
                <textarea
                  rows={2}
                  value={editingCell.reconciliationNote}
                  onChange={(e) =>
                    setEditingCell({
                      ...editingCell,
                      reconciliationNote: e.target.value,
                    })
                  }
                  className="w-full rounded-lg border border-slate-200 px-3 py-2 text-xs text-slate-800 focus:border-[var(--theme-primary)] focus:outline-none"
                />
              </div>
            </div>

            <div className="mt-6 flex items-center justify-end gap-2 border-t border-slate-100 pt-4">
              <button
                type="button"
                onClick={() => setEditingCell(null)}
                className="rounded-lg border border-slate-200 px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50"
              >
                Hủy
              </button>
              <button
                type="button"
                onClick={handleSaveCellEdit}
                className="rounded-lg bg-[var(--theme-primary)] px-4 py-2 text-xs font-semibold text-white hover:bg-[var(--theme-primary-hover)]"
              >
                Lưu thay đổi ô
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Save to Master Data Vault Modal */}
      {showVaultModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4">
          <form
            onSubmit={handleConfirmSaveToVault}
            className="w-full max-w-md rounded-xl border border-slate-200 bg-white p-6 shadow-xl space-y-4"
          >
            <div className="flex items-start justify-between gap-3 border-b border-slate-100 pb-3">
              <div>
                <h3 className="font-display text-base font-bold text-slate-900">
                  Lưu vào Kho Dữ liệu Tổng SĐH
                </h3>
                <p className="mt-0.5 text-xs text-slate-500">
                  Cất giữ số liệu đã lọc để lần sau kết hợp tổng hợp nhanh mà không cần đọc lại file cũ.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowVaultModal(false)}
                className="rounded p-1 text-slate-400 hover:bg-slate-100"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div>
              <label className="mb-1.5 block text-xs font-semibold text-slate-700">
                Tên bộ dữ liệu lưu trữ
              </label>
              <input
                type="text"
                value={vaultTitle}
                onChange={(e) => setVaultTitle(e.target.value)}
                required
                className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
              />
            </div>

            <div>
              <label className="mb-1.5 block text-xs font-semibold text-slate-700">
                Phân loại theo 6 mảng công tác SĐH
              </label>
              <select
                value={vaultDomain}
                onChange={(e) => setVaultDomain(e.target.value as MasterDomain | 'auto')}
                className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
              >
                <option value="auto">
                  Tự động tách & phân loại vào đúng các mảng (Khuyên dùng)
                </option>
                {MASTER_DOMAINS.map((d) => (
                  <option key={d} value={d}>
                    Lưu toàn bộ vào mảng: {d}
                  </option>
                ))}
              </select>
            </div>

            <div className="flex items-center justify-end gap-2 border-t border-slate-100 pt-4">
              <button
                type="button"
                onClick={() => setShowVaultModal(false)}
                className="rounded-lg border border-slate-200 px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50"
              >
                Hủy
              </button>
              <button
                type="submit"
                className="inline-flex items-center gap-1.5 rounded-lg bg-[var(--theme-primary)] px-4 py-2 text-xs font-semibold text-white hover:bg-[var(--theme-primary-hover)]"
              >
                <Database className="h-3.5 w-3.5" />
                <span>Lưu vào Kho Tổng</span>
              </button>
            </div>
          </form>
        </div>
      )}
    </div>
  );
};
