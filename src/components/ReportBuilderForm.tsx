import React, { useEffect, useRef, useState } from 'react';
import {
  AlertCircle,
  BookOpen,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Clock,
  Download,
  FileSpreadsheet,
  FileText,
  Globe,
  Image as ImageIcon,
  Link2,
  Loader2,
  Pause,
  Play,
  Plus,
  Sparkles,
  Square,
  Trash2,
  UploadCloud,
  X,
} from 'lucide-react';
import type {
  MasterDatasetRecord,
  ReportType,
  SavedReportTemplate,
  SheetBatchProgressItem,
  SynthesisControlState,
  SynthesisNarrativeStepStatus,
  SynthesizeRequestMeta,
} from '../types/report';
import { downloadStandardTemplateExcel } from '../utils/exporters';
import { isSessionOrNetworkMessage, warmUpSession } from '../utils/apiSession';
import { sheetMatchesDomainsOrText } from '../utils/storage';
import {
  loadLibraryTemplateAsFile,
  loadTemplateFileForReport,
} from '../utils/templateStore';
import { GoogleSheetsImportModal } from './GoogleSheetsImportModal';
import { SessionRecoveryButtons } from './SessionRecoveryButtons';
import { VaultDatasetPicker } from './VaultDatasetPicker';

interface ReportBuilderFormProps {
  onSubmitSynthesis: (params: {
    meta: SynthesizeRequestMeta;
    templateFile: File | null;
    sourceFiles: File[];
  }) => Promise<void>;
  isSynthesizing: boolean;
  progressMessage?: string | null;
  batchProgress?: SheetBatchProgressItem[];
  controlState?: SynthesisControlState;
  narrativeStepStatus?: SynthesisNarrativeStepStatus;
  onPauseSynthesis?: () => void;
  onResumePausedSynthesis?: () => void;
  onStopSynthesis?: () => void;
  stoppedNotice?: {
    reportId?: string;
    savedCount: number;
    totalPlanned: number;
    message: string;
  } | null;
  onDismissStoppedNotice?: () => void;
  onOpenStoppedReport?: (reportId: string) => void;
  errorMessage: string | null;
  vaultItems?: MasterDatasetRecord[];
  onAddVaultItems?: (items: MasterDatasetRecord[], noticeText?: string) => void;
  savedTemplates?: SavedReportTemplate[];
  preselectedLibraryTemplateId?: string | null;
  onConsumedPreselectedTemplate?: () => void;
  initialValues?: {
    sourceReportId?: string;
    academicYear?: string;
    semesterOrBatch?: string;
    reportType?: ReportType;
    reportTitle?: string;
    instructions?: string;
    selectedVaultIds?: string[];
    templateName?: string;
    targetSheetNames?: string[];
    generateNarrativeReport?: boolean;
  } | null;
  onClearInitialValues?: () => void;
}

const ACADEMIC_YEARS = ['2027-2028', '2026-2027', '2025-2026', '2024-2025', '2023-2024'];

const BATCH_OPTIONS = [
  'Cả năm học',
  'Học kỳ I',
  'Học kỳ II',
  'Đợt 1',
  'Đợt 2',
  'Đợt bổ sung',
];

const REPORT_TYPE_OPTIONS: ReportType[] = [
  'Báo cáo Tổng kết năm học',
  'Báo cáo Tuyển sinh SĐH',
  'Báo cáo Tiến độ Luận văn/Đề án tốt nghiệp',
  'Báo cáo Khảo sát người học',
  'Báo cáo Kiểm định chất lượng',
  'Tùy chỉnh',
];

const DIRECTIVE_PRESETS = [
  'Báo cáo trình Ban Giám hiệu, văn phong trang trọng, súc tích.',
  'Tổng hợp theo mẫu báo cáo định kỳ gửi Bộ Giáo dục và Đào tạo.',
  'Làm tròn các tỷ lệ phần trăm đến 2 chữ số thập phân; làm tròn điểm trung bình 2 chữ số.',
  'Tách bạch rõ số liệu Thạc sĩ định hướng Nghiên cứu, Thạc sĩ định hướng Ứng dụng và Tiến sĩ.',
  'Nhấn mạnh tỷ lệ phản hồi và điểm hài lòng trung bình của khảo sát người học.',
];

interface QuickScenarioPreset {
  id: string;
  label: string;
  description: string;
  reportType: ReportType;
  reportTitle: string;
  instructions: string;
  generateNarrativeReport: boolean;
}

const QUICK_SCENARIO_PRESETS: QuickScenarioPreset[] = [
  {
    id: 'admissions-by-major',
    label: 'Tổng hợp Tuyển sinh SĐH theo ngành',
    description: 'Tạo bảng Chỉ tiêu, Đăng ký, Trúng tuyển, Nhập học từ Kho dữ liệu',
    reportType: 'Báo cáo Tuyển sinh SĐH',
    reportTitle: 'Bảng tổng hợp Kết quả Tuyển sinh Sau đại học theo ngành',
    instructions:
      'Tổng hợp dữ liệu từ Kho Dữ liệu Tổng hoặc tệp nguồn thành bảng thống kê tuyển sinh theo từng ngành gồm các cột: TT | Ngành | Chỉ tiêu | Đăng ký (Dự thi) | Trúng tuyển | Nhập học | Tỷ lệ trúng tuyển/chỉ tiêu (%) | Tỷ lệ nhập học/trúng tuyển (%). Tách rõ trình độ Tiến sĩ và Thạc sĩ, kèm dòng Tổng cộng ở cuối mỗi bậc.',
    generateNarrativeReport: false,
  },
  {
    id: 'annual-hcmue-reverse',
    label: 'Báo cáo Tổng kết & Phương hướng năm sau',
    description: 'Tổng hợp số liệu + tư duy ngược viết văn bản chuẩn ĐHSP TP.HCM',
    reportType: 'Báo cáo Tổng kết năm học',
    reportTitle: 'Báo cáo Tổng kết thực hiện công tác và Phương hướng nhiệm vụ trọng tâm năm sau',
    instructions:
      'Tổng hợp toàn diện số liệu tuyển sinh, quy mô đào tạo, tiến độ học tập/bảo vệ và tốt nghiệp từ các nguồn đã chọn. Đồng thời tư duy ngược từ các số liệu thực tế để soạn thảo đầy đủ Báo cáo Tổng kết (Phần 1: Kết quả, Số liệu nổi bật, Tồn tại/Nguyên nhân/Biện pháp; Phần 2: Phương hướng, Đề xuất kiến nghị và Bảng Nhiệm vụ trọng tâm năm sau) theo chuẩn Trường ĐHSP TP.HCM.',
    generateNarrativeReport: true,
  },
  {
    id: 'admissions-reverse-proposal',
    label: 'Tổng kết Tuyển sinh & Đề xuất năm sau',
    description: 'Bảng ngành + phân tích vượt/hụt chỉ tiêu & kiến nghị tuyển sinh',
    reportType: 'Báo cáo Tuyển sinh SĐH',
    reportTitle: 'Tổng kết Tuyển sinh Sau đại học & Đề xuất phương hướng năm sau',
    instructions:
      'Tổng hợp bảng số liệu tuyển sinh Sau đại học theo từng ngành với các cột: TT | Ngành | Chỉ tiêu | Đăng ký (Dự thi) | Trúng tuyển | Nhập học | Ghi chú cơ sở/phân hiệu. Sau đó tư duy ngược từ số liệu từng ngành (ngành đạt/vượt chỉ tiêu, ngành tuyển thiếu, tỷ lệ nhập học) để phân tích nguyên nhân và đề xuất, kiến nghị chỉ tiêu cùng giải pháp tuyển sinh cho năm sau.',
    generateNarrativeReport: true,
  },
];

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function getFileCategoryLabel(fileName: string): string {
  const lower = fileName.toLowerCase();
  if (lower.endsWith('.xlsx') || lower.endsWith('.xls') || lower.endsWith('.csv')) return 'Bảng tính';
  if (lower.endsWith('.docx') || lower.endsWith('.doc')) return 'Văn bản Word';
  if (lower.endsWith('.pdf')) return 'Tài liệu PDF';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg') || lower.endsWith('.png') || lower.endsWith('.webp')) {
    return 'Ảnh scan (OCR)';
  }
  return 'Tệp dữ liệu';
}

export const ReportBuilderForm: React.FC<ReportBuilderFormProps> = ({
  onSubmitSynthesis,
  isSynthesizing,
  progressMessage,
  batchProgress = [],
  controlState = 'idle',
  narrativeStepStatus = 'none',
  onPauseSynthesis,
  onResumePausedSynthesis,
  onStopSynthesis,
  stoppedNotice = null,
  onDismissStoppedNotice,
  onOpenStoppedReport,
  errorMessage,
  vaultItems = [],
  onAddVaultItems,
  savedTemplates = [],
  preselectedLibraryTemplateId = null,
  onConsumedPreselectedTemplate,
  initialValues = null,
  onClearInitialValues,
}) => {
  const [showDataGuide, setShowDataGuide] = useState(false);
  const [showGoogleSheetsModal, setShowGoogleSheetsModal] = useState(false);
  const [sheetsImportFeedback, setSheetsImportFeedback] = useState<string | null>(null);
  const [academicYear, setAcademicYear] = useState('2026-2027');
  const [semesterOrBatch, setSemesterOrBatch] = useState('Cả năm học');
  const [reportType, setReportType] = useState<ReportType>('Báo cáo Tổng kết năm học');
  const [reportTitle, setReportTitle] = useState('');
  const [instructions, setInstructions] = useState('');
  const [generateNarrativeReport, setGenerateNarrativeReport] = useState(false);

  const [templateFile, setTemplateFile] = useState<File | null>(null);
  const [selectedLibraryTemplateId, setSelectedLibraryTemplateId] = useState<string>('');
  const [isDraggingTemplate, setIsDraggingTemplate] = useState(false);
  const [sheetOptions, setSheetOptions] = useState<
    Array<{ sheetName: string; rowCount: number; emptyColCount: number }>
  >([]);
  const [targetSheetName, setTargetSheetName] = useState<string>('__AUTO__');
  const [selectedMultiSheets, setSelectedMultiSheets] = useState<string[]>([]);
  const [isInspectingTemplate, setIsInspectingTemplate] = useState(false);
  const [inspectTemplateError, setInspectTemplateError] = useState<string | null>(null);
  const [strictTemplateMode, setStrictTemplateMode] = useState(true);

  const [sourceFiles, setSourceFiles] = useState<File[]>([]);
  const [isDraggingSources, setIsDraggingSources] = useState(false);

  const [urlInput, setUrlInput] = useState('');
  const [urls, setUrls] = useState<string[]>([]);
  const [selectedVaultIds, setSelectedVaultIds] = useState<string[]>([]);
  const [restoredTemplateMissing, setRestoredTemplateMissing] = useState<string | null>(null);
  const [validationError, setValidationError] = useState<string | null>(null);

  const templateInputRef = useRef<HTMLInputElement | null>(null);
  const sourcesInputRef = useRef<HTMLInputElement | null>(null);
  const bottomErrorRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (errorMessage) {
      bottomErrorRef.current?.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }
  }, [errorMessage]);
  const userManualSheetChoiceRef = useRef<boolean>(false);

  const computeMatchedSheetNames = (
    sheets: Array<{ sheetName: string; rowCount: number }>,
    vaultIds: string[],
    files: File[],
    instructionsText = instructions,
    titleText = reportTitle
  ): string[] => {
    const nonEmptySheets = sheets.filter((s) => s.rowCount > 0);
    const normDirective = `${instructionsText} ${titleText}`
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd');

    if (/(tat ca|toan bo)\s*(cac\s*)?(sheet|tab)/.test(normDirective) && nonEmptySheets.length > 0) {
      return nonEmptySheets.map((s) => s.sheetName);
    }

    const selectedVault = vaultItems.filter((v) => vaultIds.includes(v.id));
    const domains = Array.from(new Set(selectedVault.map((v) => v.domain)));
    const hint = [
      instructionsText,
      titleText,
      ...selectedVault.map((v) => v.title),
      ...files.map((f) => f.name),
    ]
      .filter(Boolean)
      .join(' ');
    const matched = nonEmptySheets
      .filter((s) => sheetMatchesDomainsOrText(s.sheetName, domains, hint))
      .map((s) => s.sheetName);
    return matched;
  };

  const applyLoadedSheetOptions = (
    sheets: Array<{ sheetName: string; rowCount: number; emptyColCount: number }>,
    preferredTargetSheets?: string[]
  ) => {
    setSheetOptions(sheets);
    const availableNames = new Set(sheets.map((s) => s.sheetName));
    const validPreferred = (preferredTargetSheets || []).filter((n) => availableNames.has(n));

    if (sheets.length === 1) {
      setTargetSheetName(sheets[0].sheetName);
    } else if (validPreferred.length >= 2) {
      setTargetSheetName('__MULTI__');
      setSelectedMultiSheets(validPreferred);
    } else if (validPreferred.length === 1) {
      setTargetSheetName(validPreferred[0]);
      setSelectedMultiSheets(validPreferred);
    } else {
      const matched = computeMatchedSheetNames(
        sheets,
        selectedVaultIds,
        sourceFiles,
        instructions,
        reportTitle
      );
      if (matched.length >= 2) {
        setTargetSheetName('__MULTI__');
        setSelectedMultiSheets(matched);
      } else {
        setSelectedMultiSheets(
          matched.length > 0
            ? matched
            : sheets.filter((s) => s.rowCount > 0).map((s) => s.sheetName)
        );
      }
    }
  };

  const handleSelectTemplateFile = async (
    file: File | null,
    preferredTargetSheets?: string[],
    fallbackSheetNames?: string[]
  ) => {
    userManualSheetChoiceRef.current = false;
    setRestoredTemplateMissing(null);
    setInspectTemplateError(null);
    setTemplateFile(file);
    setSheetOptions([]);
    setTargetSheetName('__AUTO__');
    setSelectedMultiSheets([]);
    if (!file) return;

    if (!/\.(xlsx|xls)$/i.test(file.name)) return;

    if (/\.xls$/i.test(file.name)) {
      setInspectTemplateError(
        'File Excel định dạng cũ (.xls) không đọc được danh sách sheet tự động. Thầy vui lòng mở bằng Excel rồi Save As thành .xlsx để chọn từng sheet hoặc ghi nhiều sheet.'
      );
      return;
    }

    const useFallbackSheetsIfAny = () => {
      if (fallbackSheetNames && fallbackSheetNames.length > 0) {
        applyLoadedSheetOptions(
          fallbackSheetNames.map((sheetName) => ({
            sheetName,
            rowCount: 1,
            emptyColCount: 1,
          })),
          preferredTargetSheets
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
        if (!useFallbackSheetsIfAny()) {
          setInspectTemplateError('Phiên kết nối vừa làm mới khi đọc danh sách sheet. Thầy bấm "Thử đọc lại" để hiện các tab.');
        }
        return;
      }
      const contentType = (res.headers.get('content-type') || '').toLowerCase();
      if (!contentType.includes('application/json')) {
        if (!useFallbackSheetsIfAny()) {
          setInspectTemplateError('Chưa đọc được danh sách sheet từ máy chủ. Thầy bấm "Thử đọc lại" giúp con nhé.');
        }
        return;
      }
      const data = (await res.json()) as {
        isExcel?: boolean;
        error?: string;
        sheets?: Array<{ sheetName: string; rowCount: number; emptyColCount: number }>;
      };
      if (!res.ok) {
        if (!useFallbackSheetsIfAny()) {
          setInspectTemplateError(data.error || 'Không đọc được danh sách sheet của file Excel này.');
        }
        return;
      }
      if (data.isExcel && Array.isArray(data.sheets) && data.sheets.length > 0) {
        applyLoadedSheetOptions(data.sheets, preferredTargetSheets);
      } else if (!useFallbackSheetsIfAny()) {
        setInspectTemplateError('Không tìm thấy sheet nào có bảng dữ liệu trong file Excel này.');
      }
    } catch {
      if (!useFallbackSheetsIfAny()) {
        setInspectTemplateError('Kết nối gián đoạn khi đọc danh sách sheet. Thầy bấm "Thử đọc lại" giúp con.');
      }
    } finally {
      setIsInspectingTemplate(false);
    }
  };

  const handleChooseLibraryTemplate = async (tplId: string) => {
    setSelectedLibraryTemplateId(tplId);
    if (!tplId) {
      await handleSelectTemplateFile(null);
      return;
    }
    const meta = savedTemplates.find((t) => t.id === tplId);
    const file = await loadLibraryTemplateAsFile(tplId);
    if (!file) {
      setValidationError(
        'Không tìm thấy tệp biểu mẫu đã lưu trên máy hiện tại (có thể tệp gốc quá lớn khi đồng bộ từ máy khác). Cô/Thầy vui lòng tải lên lại file mẫu này.'
      );
      return;
    }
    setValidationError(null);
    if (meta) {
      setReportType(meta.category);
    }
    await handleSelectTemplateFile(file, undefined, meta?.sheetNames);
  };

  useEffect(() => {
    if (!preselectedLibraryTemplateId) return;
    void handleChooseLibraryTemplate(preselectedLibraryTemplateId);
    onConsumedPreselectedTemplate?.();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [preselectedLibraryTemplateId]);

  useEffect(() => {
    if (!initialValues) return;
    let active = true;
    if (initialValues.academicYear) setAcademicYear(initialValues.academicYear);
    if (initialValues.semesterOrBatch) setSemesterOrBatch(initialValues.semesterOrBatch);
    if (initialValues.reportType) setReportType(initialValues.reportType);
    if (initialValues.reportTitle) setReportTitle(initialValues.reportTitle);
    if (initialValues.instructions !== undefined) setInstructions(initialValues.instructions);
    if (typeof initialValues.generateNarrativeReport === 'boolean') {
      setGenerateNarrativeReport(initialValues.generateNarrativeReport);
    }
    if (initialValues.selectedVaultIds && initialValues.selectedVaultIds.length > 0) {
      setSelectedVaultIds(initialValues.selectedVaultIds);
    }

    const restoreTemplate = async () => {
      if (!initialValues.sourceReportId && !initialValues.templateName) return;
      let restoredFile: File | null = null;
      if (initialValues.sourceReportId) {
        const stored = await loadTemplateFileForReport(initialValues.sourceReportId);
        if (stored) {
          restoredFile = new File([stored.buffer], stored.fileName, {
            type:
              stored.mimeType ||
              'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          });
        }
      }
      if (!restoredFile && initialValues.templateName) {
        const matchingSaved = savedTemplates.find(
          (t) =>
            t.fileName.toLowerCase() === initialValues.templateName!.toLowerCase() ||
            t.name.toLowerCase() === initialValues.templateName!.replace(/\.[^.]+$/, '').toLowerCase()
        );
        if (matchingSaved) {
          restoredFile = await loadLibraryTemplateAsFile(matchingSaved.id);
        }
      }

      if (!active) return;
      if (restoredFile) {
        await handleSelectTemplateFile(restoredFile, initialValues.targetSheetNames);
      } else if (initialValues.templateName) {
        setRestoredTemplateMissing(initialValues.templateName);
      }
    };

    void restoreTemplate();
    return () => {
      active = false;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [initialValues]);

  // Auto-detect multi-sheet targets whenever instructions / vault / files change (unless manually overridden)
  useEffect(() => {
    if (sheetOptions.length <= 1 || userManualSheetChoiceRef.current) return;
    const matched = computeMatchedSheetNames(
      sheetOptions,
      selectedVaultIds,
      sourceFiles,
      instructions,
      reportTitle
    );
    if (matched.length >= 2) {
      setTargetSheetName('__MULTI__');
      setSelectedMultiSheets(matched);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [instructions, reportTitle, sheetOptions]);

  const effectiveTitle =
    reportTitle.trim() || `${reportType} — ${semesterOrBatch} (${academicYear})`;

  const handleVaultIdsChange = (nextIds: string[]) => {
    setSelectedVaultIds(nextIds);
    if (sheetOptions.length > 1 && !userManualSheetChoiceRef.current) {
      const matched = computeMatchedSheetNames(
        sheetOptions,
        nextIds,
        sourceFiles,
        instructions,
        reportTitle
      );
      if (matched.length >= 2) {
        setTargetSheetName('__MULTI__');
        setSelectedMultiSheets(matched);
      } else if (targetSheetName === '__MULTI__' && matched.length > 0) {
        setSelectedMultiSheets(matched);
      }
    }
    setValidationError(null);
  };

  const handleAddUrls = () => {
    const candidates = urlInput
      .split(/[\n,\s]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    if (candidates.length === 0) return;

    const validAdded: string[] = [];
    for (const c of candidates) {
      try {
        const parsed = new URL(c);
        if (parsed.protocol === 'http:' || parsed.protocol === 'https:') {
          if (!urls.includes(c) && !validAdded.includes(c)) {
            validAdded.push(c);
          }
        }
      } catch {
        setValidationError(`Liên kết không đúng định dạng URL (cần có https:// hoặc http://): ${c}`);
        return;
      }
    }

    if (validAdded.length > 0) {
      setUrls((prev) => [...prev, ...validAdded]);
      setUrlInput('');
      setValidationError(null);
    }
  };

  const handleAppendSourceFiles = (files: FileList | null) => {
    if (!files) return;
    const incoming = Array.from(files);
    const existingNames = new Set(sourceFiles.map((f) => `${f.name}-${f.size}`));
    const unique = incoming.filter((f) => !existingNames.has(`${f.name}-${f.size}`));
    const nextFiles = [...sourceFiles, ...unique];
    setSourceFiles(nextFiles);
    if (sheetOptions.length > 1 && !userManualSheetChoiceRef.current) {
      const matched = computeMatchedSheetNames(
        sheetOptions,
        selectedVaultIds,
        nextFiles,
        instructions,
        reportTitle
      );
      if (matched.length >= 2) {
        setTargetSheetName('__MULTI__');
        setSelectedMultiSheets(matched);
      }
    }
    setValidationError(null);
  };

  const handleAppendPreset = (text: string) => {
    setInstructions((prev) => (prev.trim() ? `${prev.trim()}\n- ${text}` : `- ${text}`));
  };

  const handleApplyScenarioPreset = (scenario: QuickScenarioPreset) => {
    setReportType(scenario.reportType);
    setReportTitle(scenario.reportTitle);
    setInstructions(scenario.instructions);
    setGenerateNarrativeReport(scenario.generateNarrativeReport);
    setValidationError(null);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setValidationError(null);

    if (
      sourceFiles.length === 0 &&
      urls.length === 0 &&
      !urlInput.trim() &&
      selectedVaultIds.length === 0
    ) {
      setValidationError(
        'Vui lòng tải lên ít nhất một tệp dữ liệu nguồn, thêm liên kết Web, hoặc chọn dữ liệu từ Kho Dữ liệu Tổng.'
      );
      return;
    }

    // Include any pending valid URL typed in urlInput even if user forgot to click Add
    let finalUrls = [...urls];
    if (urlInput.trim()) {
      const pending = urlInput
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
          setValidationError(`Liên kết không hợp lệ: ${c}`);
          return;
        }
      }
    }

    if (templateFile && targetSheetName === '__MULTI__' && selectedMultiSheets.length === 0) {
      setValidationError('Vui lòng tích chọn ít nhất 1 sheet/tab cần điền trong file biểu mẫu.');
      return;
    }

    let resolvedSingleSheet: string | undefined =
      templateFile && targetSheetName !== '__AUTO__' && targetSheetName !== '__MULTI__'
        ? targetSheetName
        : undefined;
    let resolvedMultiSheets: string[] | undefined =
      templateFile && targetSheetName === '__MULTI__' && selectedMultiSheets.length > 0
        ? selectedMultiSheets
        : undefined;

    if (templateFile && targetSheetName === '__AUTO__' && sheetOptions.length > 1) {
      const matched = computeMatchedSheetNames(
        sheetOptions,
        selectedVaultIds,
        sourceFiles,
        instructions,
        effectiveTitle
      );
      if (matched.length >= 2) {
        resolvedMultiSheets = matched;
      } else if (matched.length === 1) {
        resolvedSingleSheet = matched[0];
      }
    }

    await onSubmitSynthesis({
      meta: {
        academicYear,
        semesterOrBatch,
        reportType,
        reportTitle: effectiveTitle,
        instructions: instructions.trim(),
        urls: finalUrls,
        selectedVaultIds: selectedVaultIds.length > 0 ? selectedVaultIds : undefined,
        targetSheetName: resolvedSingleSheet,
        targetSheetNames: resolvedMultiSheets,
        strictTemplateMode: templateFile ? strictTemplateMode : undefined,
        generateNarrativeReport,
      },
      templateFile,
      sourceFiles,
    });
  };

  return (
    <>
    <form onSubmit={handleSubmit} className="w-full space-y-6 pb-12">
      {/* Page Introduction */}
      <div className="flex flex-col gap-3 rounded-xl border border-[#BFDBFE] bg-[#EEF4FF] px-5 py-4 sm:flex-row sm:items-center sm:justify-between">
        <div>
          <h1 className="font-display text-xl sm:text-2xl font-bold tracking-tight text-[#1E3A8A]">
            Tạo Báo cáo Tổng hợp &amp; Đối chiếu Mới
          </h1>
          <p className="mt-1 text-xs sm:text-sm text-slate-700">
            Nạp biểu mẫu gốc (tùy chọn) và đa nguồn dữ liệu để hệ thống tự động trích xuất, OCR tiếng Việt và đối chiếu chéo.
          </p>
        </div>
        <button
          type="button"
          onClick={() => downloadStandardTemplateExcel()}
          className="inline-flex items-center gap-2 self-start rounded-lg border border-[#BFDBFE] bg-white px-3.5 py-2 text-xs font-semibold text-[#1E3A8A] transition-colors hover:bg-[#DCE9FF] whitespace-nowrap shrink-0"
        >
          <Download className="h-3.5 w-3.5" />
          <span>Tải biểu mẫu chuẩn (.xlsx)</span>
        </button>
      </div>

      {/* Collapsible 5-Rule Data Standardization Guide for Departments & Faculties */}
      <section className="rounded-xl border border-[#99F6E4] bg-[#F0FDFA]/80 overflow-hidden">
        <button
          type="button"
          onClick={() => setShowDataGuide((v) => !v)}
          className="flex w-full items-center justify-between gap-3 px-4 py-2.5 text-left text-xs font-semibold text-[#0F766E] hover:bg-[#E0FAF3]"
        >
          <span className="flex items-center gap-2 min-w-0">
            <BookOpen className="h-4 w-4 shrink-0" />
            <span className="truncate">
              Cẩm nang chuẩn hóa dữ liệu (5 quy tắc vàng giúp báo cáo chính xác nhất)
            </span>
          </span>
          {showDataGuide ? (
            <ChevronUp className="h-4 w-4 shrink-0" />
          ) : (
            <ChevronDown className="h-4 w-4 shrink-0" />
          )}
        </button>
        {showDataGuide && (
          <div className="border-t border-[#99F6E4] bg-white px-5 py-4 space-y-3 text-xs text-slate-700">
            <ol className="list-decimal pl-5 space-y-1.5 leading-relaxed">
              <li>
                <strong className="text-slate-900">Dùng bảng “phẳng”, tránh gộp ô (Merge Cells):</strong> Dòng đầu tiên là 1 hàng tiêu đề rõ nghĩa duy nhất; không chèn dòng “Cộng nhóm / Ghi chú” xen giữa các dòng chi tiết.
              </li>
              <li>
                <strong className="text-slate-900">Thống nhất tên gọi (khóa đối chiếu):</strong> Đồng nhất tên Khoa, tên/mã chuyên ngành, Khóa học và Năm học giữa các file (ví dụ cùng ghi <code className="rounded bg-slate-100 px-1 font-mono-num">2025-2026</code>).
              </li>
              <li>
                <strong className="text-slate-900">Ô số chỉ chứa số:</strong> Không trộn chữ (như “12 HV” hoặc “đang chờ”) vào cột số liệu; ô thiếu dữ liệu để trống hoặc ghi <code className="rounded bg-slate-100 px-1">-</code>.
              </li>
              <li>
                <strong className="text-slate-900">Kèm biểu mẫu &amp; 2–3 dòng mục tiêu rõ ràng:</strong> Đính kèm file mẫu <code className="rounded bg-slate-100 px-1">.xlsx</code> / <code className="rounded bg-slate-100 px-1">.docx</code> của đơn vị, nêu rõ ai đọc báo cáo và cần nhấn mạnh chỉ số nào.
              </li>
              <li>
                <strong className="text-slate-900">Rà soát cảnh báo trước khi xuất bản:</strong> Xem lại các ô đánh dấu vàng/đỏ (lệch số hoặc thiếu nguồn); nếu thiếu file của bộ môn, bấm <strong>Tạm dừng</strong> để bổ sung rồi chạy tiếp.
              </li>
            </ol>
            <div className="pt-1">
              <button
                type="button"
                onClick={() => downloadStandardTemplateExcel()}
                className="inline-flex items-center gap-1.5 rounded-lg border border-[#99F6E4] bg-[#F0FDFA] px-3 py-1.5 text-[11px] font-semibold text-[#0F766E] hover:bg-[#CCFBF1]"
              >
                <Download className="h-3.5 w-3.5" />
                <span>Tải file Excel mẫu chuẩn chung (.xlsx)</span>
              </button>
            </div>
          </div>
        )}
      </section>

      {/* Editing Previous Report Requirements Banner */}
      {initialValues && (
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 rounded-xl border border-amber-300 bg-amber-50/80 p-4 text-xs text-amber-950 shadow-xs">
          <div className="flex items-start sm:items-center gap-2.5">
            <Sparkles className="h-4 w-4 text-amber-700 shrink-0 mt-0.5 sm:mt-0" />
            <div>
              <p className="font-bold text-amber-950">
                Đang xem lại & điều chỉnh yêu cầu cho báo cáo: &ldquo;{initialValues.reportTitle || reportTitle}&rdquo;
              </p>
              <p className="text-amber-800 mt-0.5">
                Các chỉ đạo, nguồn Kho Tổng{templateFile ? ` và tệp biểu mẫu gốc (${templateFile.name})` : ''} đã được khôi phục nguyên vẹn. Thầy có thể chỉnh sửa Bước 02, kiểm tra các tab ở Bước 03 rồi bấm Tổng hợp lại.
              </p>
              {restoredTemplateMissing && !templateFile && (
                <p className="mt-1 font-semibold text-red-700">
                  ⚠️ Không tìm thấy file biểu mẫu gốc &ldquo;{restoredTemplateMissing}&rdquo; trên trình duyệt này. Vui lòng chọn lại file ở Bước 03 để cập nhật trực tiếp vào mẫu cũ!
                </p>
              )}
            </div>
          </div>
          {onClearInitialValues && (
            <button
              type="button"
              onClick={onClearInitialValues}
              className="rounded-lg border border-amber-300 bg-white px-3 py-1.5 text-xs font-semibold text-amber-900 hover:bg-amber-100 whitespace-nowrap self-end sm:self-auto"
            >
              Làm mới từ đầu
            </button>
          )}
        </div>
      )}

      {/* Error Alert */}
      {(validationError || errorMessage) && (() => {
        const displayErr = validationError || errorMessage || '';
        const isSessionOrNetworkErr = isSessionOrNetworkMessage(displayErr);
        return (
          <div className="flex items-start gap-3 rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800">
            <AlertCircle className="mt-0.5 h-4 w-4 shrink-0 text-red-600" />
            <div className="flex-1 space-y-2">
              <div>{displayErr}</div>
              {isSessionOrNetworkErr && (
                <SessionRecoveryButtons onRecovered={() => setValidationError(null)} />
              )}
            </div>
          </div>
        );
      })()}

      {/* Step 1: Thông tin định danh */}
      <section className="overflow-hidden rounded-xl border border-blue-200 bg-white">
        <div className="flex items-center justify-between gap-2 border-b border-blue-100 bg-blue-50/80 px-6 py-3.5">
          <div className="flex items-center gap-2.5">
            <span className="inline-flex h-6 w-6 items-center justify-center rounded-md bg-blue-700 font-mono-num text-xs font-bold text-white">
              01
            </span>
            <h2 className="font-display text-base font-semibold text-blue-950">
              Thông tin định danh báo cáo
            </h2>
          </div>
          <span className="text-xs font-medium text-blue-800">Thông tin chung</span>
        </div>
        <div className="p-6">
        <div className="grid grid-cols-1 gap-4 sm:grid-cols-3">
          <div>
            <label className="mb-1.5 block text-xs font-medium text-slate-700">
              Năm học
            </label>
            <select
              value={academicYear}
              onChange={(e) => setAcademicYear(e.target.value)}
              className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
            >
              {ACADEMIC_YEARS.map((y) => (
                <option key={y} value={y}>
                  Năm học {y}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="mb-1.5 block text-xs font-medium text-slate-700">
              Đợt / Học kỳ
            </label>
            <select
              value={semesterOrBatch}
              onChange={(e) => setSemesterOrBatch(e.target.value)}
              className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
            >
              {BATCH_OPTIONS.map((b) => (
                <option key={b} value={b}>
                  {b}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="mb-1.5 block text-xs font-medium text-slate-700">
              Loại báo cáo
            </label>
            <select
              value={reportType}
              onChange={(e) => setReportType(e.target.value as ReportType)}
              className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
            >
              {REPORT_TYPE_OPTIONS.map((t) => (
                <option key={t} value={t}>
                  {t}
                </option>
              ))}
            </select>
          </div>
        </div>

        <div className="mt-4">
          <label className="mb-1.5 block text-xs font-medium text-slate-700">
            Tên báo cáo lưu trữ (tự động đề xuất nếu để trống)
          </label>
          <input
            type="text"
            value={reportTitle}
            onChange={(e) => setReportTitle(e.target.value)}
            placeholder={`${reportType} — ${semesterOrBatch} (${academicYear})`}
            className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[var(--theme-primary)] focus:outline-none"
          />
        </div>
        </div>
      </section>

      {/* Step 2: Yêu cầu & Chỉ đạo chi tiết */}
      <section className="overflow-hidden rounded-xl border border-indigo-200 bg-white">
        <div className="flex items-center justify-between gap-2 border-b border-indigo-100 bg-indigo-50/80 px-6 py-3.5">
          <div className="flex items-center gap-2.5">
            <span className="inline-flex h-6 w-6 items-center justify-center rounded-md bg-indigo-700 font-mono-num text-xs font-bold text-white">
              02
            </span>
            <h2 className="font-display text-base font-semibold text-indigo-950">
              Yêu cầu & Chỉ đạo chi tiết của Báo cáo
            </h2>
          </div>
          <span className="text-xs font-medium text-indigo-700">Không bắt buộc</span>
        </div>
        <div className="p-6">
        <p className="text-xs text-slate-600">
          Nhập yêu cầu tạo bảng tùy biến (ví dụ: tổng hợp theo từng ngành với các cột Chỉ tiêu, Đăng ký, Trúng tuyển, Nhập học từ Kho dữ liệu mà không cần biểu mẫu sẵn), quy tắc làm tròn hoặc yêu cầu viết báo cáo tổng kết.
        </p>

        {/* Quick Scenario Presets */}
        <div className="mt-3 rounded-lg border border-indigo-100 bg-indigo-50/40 p-3 space-y-2">
          <div className="flex items-center gap-1.5 text-[11px] font-semibold text-indigo-950">
            <Sparkles className="h-3.5 w-3.5 text-indigo-700 shrink-0" />
            <span>Chọn nhanh kịch bản tổng hợp &amp; tư duy ngược từ số liệu:</span>
          </div>
          <div className="grid grid-cols-1 gap-2 sm:grid-cols-3">
            {QUICK_SCENARIO_PRESETS.map((sc) => (
              <button
                key={sc.id}
                type="button"
                onClick={() => handleApplyScenarioPreset(sc)}
                className="rounded-lg border border-indigo-200 bg-white px-3 py-2 text-left transition-colors hover:border-indigo-400 hover:bg-indigo-50/50"
              >
                <div className="text-xs font-semibold text-indigo-950 leading-snug">
                  {sc.label}
                </div>
                <div className="mt-0.5 text-[11px] text-slate-500 leading-snug">
                  {sc.description}
                </div>
              </button>
            ))}
          </div>
        </div>

        <textarea
          rows={4}
          value={instructions}
          onChange={(e) => setInstructions(e.target.value)}
          placeholder="Ví dụ: Tạo cho thầy bảng tuyển sinh sau đại học 2026 của từng ngành với các cột Chỉ tiêu, Đăng ký, Trúng tuyển và Nhập học; sau đó phân tích tồn tại và đề xuất chỉ tiêu năm 2027..."
          className="mt-3 w-full rounded-lg border border-slate-200 bg-white px-3.5 py-2.5 text-sm leading-relaxed text-slate-900 placeholder:text-slate-400 focus:border-[var(--theme-primary)] focus:outline-none"
        />

        <div className="mt-3 flex flex-wrap gap-2">
          {DIRECTIVE_PRESETS.map((preset) => (
            <button
              key={preset}
              type="button"
              onClick={() => handleAppendPreset(preset)}
              className="inline-flex items-center gap-1 rounded-md border border-indigo-200/80 bg-indigo-50/50 px-2.5 py-1 text-xs text-indigo-900 transition-colors hover:bg-indigo-100/70"
            >
              <Plus className="h-3 w-3 shrink-0" />
              <span className="truncate max-w-[320px]">{preset}</span>
            </button>
          ))}
        </div>

        <label className="mt-4 flex items-start gap-2.5 rounded-lg border border-indigo-200 bg-indigo-50/50 px-3.5 py-3 cursor-pointer select-none hover:bg-indigo-50">
          <input
            type="checkbox"
            checked={generateNarrativeReport}
            onChange={(e) => setGenerateNarrativeReport(e.target.checked)}
            className="mt-0.5 h-4 w-4 rounded border-slate-300 text-indigo-700 focus:ring-indigo-600"
          />
          <div>
            <div className="text-xs font-semibold text-indigo-950">
              Tự động viết kèm Báo cáo Tổng kết &amp; Đề xuất, kiến nghị năm sau (tư duy ngược từ số liệu, xuất Word chuẩn ĐHSP TP.HCM)
            </div>
            <p className="mt-0.5 text-[11px] leading-relaxed text-slate-600">
              Sau khi tổng hợp xong bảng số liệu, AI tự động suy luận ngược từ số liệu thực tế để soạn thảo đầy đủ Phần 1 (Kết quả, Số liệu nổi bật, Tồn tại/Nguyên nhân/Biện pháp) và Phần 2 (Phương hướng, Đề xuất kiến nghị, Bảng Nhiệm vụ trọng tâm năm sau).
            </p>
          </div>
        </label>
        </div>
      </section>

      {/* Step 3 & 4: Template Upload & Multi-source Upload */}
      <div className="grid grid-cols-1 gap-6 lg:grid-cols-12 items-stretch">
        {/* Optional Template Upload */}
        <section className="flex flex-col overflow-hidden rounded-xl border border-teal-200 bg-white lg:col-span-5">
          <div className="flex items-center justify-between gap-2 border-b border-teal-100 bg-teal-50/80 px-6 py-3.5">
            <div className="flex items-center gap-2.5">
              <span className="inline-flex h-6 w-6 items-center justify-center rounded-md bg-teal-700 font-mono-num text-xs font-bold text-white">
                03
              </span>
              <h2 className="font-display text-base font-semibold text-teal-950">
                Biểu mẫu có sẵn
              </h2>
            </div>
            <span className="text-xs font-medium text-teal-700">Tùy chọn</span>
          </div>
          <div className="flex flex-1 flex-col p-6">
          <p className="text-xs leading-relaxed text-slate-600">
            Nếu có biểu mẫu (<span className="font-medium">.xlsx, .docx, .pdf</span>), tải lên hoặc chọn từ Mẫu đã lưu để điền trực tiếp theo đúng biểu mẫu. Nếu để trống, hệ thống tự tạo đúng cấu trúc chuẩn của loại báo cáo và yêu cầu Cô/Thầy đã nhập.
          </p>

          {savedTemplates.length > 0 && (
            <div className="mt-3">
              <label className="mb-1 block text-[11px] font-medium text-slate-700">
                Chọn nhanh từ Thư viện Mẫu báo cáo đã lưu ({savedTemplates.length} mẫu)
              </label>
              <select
                value={selectedLibraryTemplateId}
                onChange={(e) => void handleChooseLibraryTemplate(e.target.value)}
                className="w-full rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-2 text-xs text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
              >
                <option value="">— Không dùng mẫu đã lưu / Tự tải file bên dưới —</option>
                {savedTemplates.map((tpl) => (
                  <option key={tpl.id} value={tpl.id}>
                    {tpl.name} ({tpl.category})
                  </option>
                ))}
              </select>
            </div>
          )}

          <div
            onDragOver={(e) => {
              e.preventDefault();
              setIsDraggingTemplate(true);
            }}
            onDragLeave={() => setIsDraggingTemplate(false)}
            onDrop={(e) => {
              e.preventDefault();
              setIsDraggingTemplate(false);
              const file = e.dataTransfer.files?.[0];
              if (file) {
                setSelectedLibraryTemplateId('');
                void handleSelectTemplateFile(file);
              }
            }}
            onClick={() => templateInputRef.current?.click()}
            className={`mt-4 flex flex-1 flex-col items-center justify-center rounded-lg border-2 border-dashed p-5 text-center transition-colors cursor-pointer ${
              isDraggingTemplate
                ? 'border-[var(--theme-primary)] bg-[var(--theme-primary-soft)]'
                : 'border-slate-200 bg-slate-50/60 hover:border-slate-300 hover:bg-slate-50'
            }`}
          >
            <input
              ref={templateInputRef}
              type="file"
              accept=".xlsx,.xls,.docx,.pdf,.csv"
              className="hidden"
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) {
                  setSelectedLibraryTemplateId('');
                  void handleSelectTemplateFile(f);
                }
                e.target.value = '';
              }}
            />

            {templateFile ? (
              <div
                className="w-full space-y-3 rounded-lg border border-slate-200 bg-white p-3 text-left"
                onClick={(e) => e.stopPropagation()}
              >
                <div className="flex items-start justify-between gap-2">
                  <div className="flex items-center gap-2.5 min-w-0">
                    {/\.(xlsx|xls|csv)$/i.test(templateFile.name) ? (
                      <FileSpreadsheet className="h-5 w-5 shrink-0 text-emerald-700" />
                    ) : (
                      <FileText className="h-5 w-5 shrink-0 text-blue-700" />
                    )}
                    <div className="min-w-0">
                      <p
                        className="truncate text-xs font-semibold text-slate-900"
                        title={templateFile.name}
                      >
                        {templateFile.name}
                      </p>
                      <div className="mt-0.5 flex flex-wrap items-center gap-1.5 text-[11px] text-slate-500">
                        <span className="font-mono-num">{formatBytes(templateFile.size)}</span>
                        <span>·</span>
                        <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[10px] font-medium text-slate-700">
                          {getFileCategoryLabel(templateFile.name)} (
                          {templateFile.name.split('.').pop()?.toLowerCase() || 'tệp'})
                        </span>
                      </div>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      setSelectedLibraryTemplateId('');
                      void handleSelectTemplateFile(null);
                    }}
                    className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-red-600"
                    title="Gỡ biểu mẫu"
                  >
                    <X className="h-4 w-4" />
                  </button>
                </div>

                {!/\.(xlsx|xls)$/i.test(templateFile.name) && (
                  <div className="rounded-md border border-blue-200 bg-blue-50/70 px-2.5 py-2 text-[11px] leading-relaxed text-blue-900">
                    Tệp này là <strong>{getFileCategoryLabel(templateFile.name)}</strong> (không chia nhiều sheet/tab như Excel <span className="font-mono-num">.xlsx</span>). Hệ thống sẽ đọc toàn bộ nội dung và các bảng trong tệp để điền tự động. Nút <strong>&ldquo;Ghi nhiều sheet&rdquo;</strong> chỉ hiển thị khi chọn biểu mẫu Excel <span className="font-mono-num">.xlsx</span> có từ 2 sheet trở lên.
                  </div>
                )}

                {isInspectingTemplate && (
                  <div className="flex items-center gap-1.5 text-[11px] text-slate-500">
                    <Loader2 className="h-3 w-3 animate-spin" />
                    <span>Đang đọc danh sách sheet của biểu mẫu...</span>
                  </div>
                )}

                {inspectTemplateError && !isInspectingTemplate && sheetOptions.length === 0 && (
                  <div className="rounded-md border border-amber-200 bg-amber-50 px-2.5 py-2 text-[11px] text-amber-900 space-y-1.5">
                    <p>{inspectTemplateError}</p>
                    {!/\.xls$/i.test(templateFile.name) && (
                      <button
                        type="button"
                        onClick={() => void handleSelectTemplateFile(templateFile)}
                        className="rounded border border-amber-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-amber-900 hover:bg-amber-100"
                      >
                        Thử đọc lại danh sách sheet
                      </button>
                    )}
                  </div>
                )}

                {sheetOptions.length === 1 && (
                  <div className="rounded-md border border-slate-200 bg-slate-50 px-2.5 py-2 text-[11px] text-slate-700">
                    File Excel này chỉ có <strong>1 sheet</strong>:{' '}
                    <span className="font-semibold text-slate-900">{sheetOptions[0].sheetName}</span>{' '}
                    ({sheetOptions[0].rowCount} dòng) nên hệ thống sẽ điền trực tiếp vào sheet này.
                  </div>
                )}

                {sheetOptions.length > 0 && (
                  <div className="border-t border-slate-100 pt-2.5 space-y-2.5">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <label className="text-[11px] font-semibold text-slate-700">
                        Sheet/Tab biểu mẫu cần điền ({sheetOptions.length} tab)
                      </label>
                      {sheetOptions.length > 1 && (
                        <div className="inline-flex rounded-md border border-slate-200 bg-slate-100 p-0.5 text-[11px]">
                          <button
                            type="button"
                            onClick={() => {
                              userManualSheetChoiceRef.current = true;
                              if (targetSheetName === '__MULTI__') {
                                setTargetSheetName(
                                  selectedMultiSheets[0] ||
                                    sheetOptions.find((s) => s.rowCount > 0)?.sheetName ||
                                    '__AUTO__'
                                );
                              }
                            }}
                            className={`rounded px-2 py-1 font-medium transition-colors ${
                              targetSheetName !== '__MULTI__'
                                ? 'bg-white text-slate-900 shadow-xs'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            Điền 1 sheet
                          </button>
                          <button
                            type="button"
                            onClick={() => {
                              userManualSheetChoiceRef.current = true;
                              setTargetSheetName('__MULTI__');
                              if (selectedMultiSheets.length === 0) {
                                const matched = computeMatchedSheetNames(
                                  sheetOptions,
                                  selectedVaultIds,
                                  sourceFiles,
                                  instructions,
                                  reportTitle
                                );
                                setSelectedMultiSheets(
                                  matched.length > 0
                                    ? matched
                                    : sheetOptions.filter((s) => s.rowCount > 0).map((s) => s.sheetName)
                                );
                              }
                            }}
                            className={`rounded px-2 py-1 font-medium transition-colors ${
                              targetSheetName === '__MULTI__'
                                ? 'bg-[var(--theme-primary)] text-white shadow-xs'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            Ghi nhiều sheet ({selectedMultiSheets.length})
                          </button>
                        </div>
                      )}
                    </div>

                    {targetSheetName !== '__MULTI__' && (
                      <div className="space-y-1">
                        <select
                          value={targetSheetName}
                          onChange={(e) => {
                            const val = e.target.value;
                            userManualSheetChoiceRef.current = true;
                            setTargetSheetName(val);
                            if (val === '__MULTI__' && selectedMultiSheets.length === 0) {
                              const matched = computeMatchedSheetNames(
                                sheetOptions,
                                selectedVaultIds,
                                sourceFiles,
                                instructions,
                                reportTitle
                              );
                              setSelectedMultiSheets(
                                matched.length > 0
                                  ? matched
                                  : sheetOptions.filter((s) => s.rowCount > 0).map((s) => s.sheetName)
                              );
                            }
                          }}
                          className="w-full rounded-md border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
                        >
                          {sheetOptions.length > 1 && (
                            <option value="__AUTO__">Chỉ tự động điền 1 sheet phù hợp nhất</option>
                          )}
                          {sheetOptions.map((s) => (
                            <option key={s.sheetName} value={s.sheetName}>
                              Chỉ điền sheet: {s.sheetName} ({s.rowCount} dòng)
                            </option>
                          ))}
                          {sheetOptions.length > 1 && (
                            <option value="__MULTI__">
                              Cập nhật ĐỒNG LOẠT nhiều sheet/tab...
                            </option>
                          )}
                        </select>
                        {sheetOptions.length > 1 && (
                          <p className="text-[10px] text-slate-500">
                            Muốn ghi cùng lúc vào nhiều sheet? Bấm nút{' '}
                            <button
                              type="button"
                              onClick={() => {
                                userManualSheetChoiceRef.current = true;
                                setTargetSheetName('__MULTI__');
                                if (selectedMultiSheets.length === 0) {
                                  const matched = computeMatchedSheetNames(
                                    sheetOptions,
                                    selectedVaultIds,
                                    sourceFiles,
                                    instructions,
                                    reportTitle
                                  );
                                  setSelectedMultiSheets(
                                    matched.length > 0
                                      ? matched
                                      : sheetOptions.filter((s) => s.rowCount > 0).map((s) => s.sheetName)
                                  );
                                }
                              }}
                              className="font-semibold text-[var(--theme-primary-text)] hover:underline"
                            >
                              Ghi nhiều sheet
                            </button>{' '}
                            ở trên để tích chọn các sheet cần điền.
                          </p>
                        )}
                      </div>
                    )}

                    {sheetOptions.length > 1 && targetSheetName === '__MULTI__' && (
                      <div className="rounded-md border border-slate-200 bg-slate-50 p-2.5 space-y-2">
                        <div className="flex flex-wrap items-center justify-between gap-2 text-[10px]">
                          <span className="font-semibold text-slate-700">
                            Đã chọn {selectedMultiSheets.length}/{sheetOptions.filter((s) => s.rowCount > 0).length} sheet có bảng:
                          </span>
                          <div className="flex flex-wrap items-center gap-2">
                            <button
                              type="button"
                              onClick={() => {
                                const matched = computeMatchedSheetNames(
                                  sheetOptions,
                                  selectedVaultIds,
                                  sourceFiles,
                                  instructions,
                                  reportTitle
                                );
                                if (matched.length > 0) setSelectedMultiSheets(matched);
                              }}
                              className="font-medium text-[var(--theme-primary-text)] hover:underline"
                            >
                              Khớp Kho Tổng
                            </button>
                            <button
                              type="button"
                              onClick={() =>
                                setSelectedMultiSheets(
                                  sheetOptions.filter((s) => s.rowCount > 0).map((s) => s.sheetName)
                                )
                              }
                              className="font-medium text-slate-700 hover:underline"
                            >
                              Chọn hết
                            </button>
                            {selectedMultiSheets.length > 0 && (
                              <button
                                type="button"
                                onClick={() => setSelectedMultiSheets([])}
                                className="font-medium text-slate-500 hover:underline"
                              >
                                Bỏ chọn
                              </button>
                            )}
                          </div>
                        </div>
                        <div className="max-h-36 overflow-y-auto grid grid-cols-1 gap-1 sm:grid-cols-2">
                          {sheetOptions
                            .filter((s) => s.rowCount > 0)
                            .map((s) => {
                              const checked = selectedMultiSheets.includes(s.sheetName);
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
                                      setSelectedMultiSheets((prev) =>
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
                        <p className="text-[10px] text-slate-500">
                          Hệ thống sẽ lần lượt đối chiếu &amp; điền từng sheet đã chọn rồi gộp chung vào 1 file Excel hoàn chỉnh.
                        </p>
                      </div>
                    )}
                  </div>
                )}

                <label className="flex items-start gap-2 border-t border-slate-100 pt-2.5 text-[11px] leading-snug text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={strictTemplateMode}
                    onChange={(e) => setStrictTemplateMode(e.target.checked)}
                    className="mt-0.5 rounded border-slate-300 text-[var(--theme-primary)] focus:ring-[var(--theme-primary)]"
                  />
                  <span>
                    Bám sát 100% mẫu cũ (chỉ điền đúng các cột và dòng của biểu mẫu, không tự chế thêm cột/dòng mới)
                  </span>
                </label>
              </div>
            ) : (
              <>
                <UploadCloud className="h-7 w-7 text-slate-400" />
                <p className="mt-2 text-xs font-medium text-slate-700">
                  Kéo thả hoặc bấm chọn file biểu mẫu gốc
                </p>
                <p className="mt-1 text-[11px] text-slate-500">
                  Hỗ trợ .xlsx, .docx, .pdf
                </p>
              </>
            )}
          </div>
          </div>
        </section>

        {/* Multi-source Upload (Optional when Vault is selected) */}
        <section className="flex flex-col overflow-hidden rounded-xl border border-amber-200 bg-white lg:col-span-7">
          <div className="flex items-center justify-between gap-2 border-b border-amber-100 bg-amber-50/80 px-6 py-3.5">
            <div className="flex items-center gap-2.5">
              <span className="inline-flex h-6 w-6 items-center justify-center rounded-md bg-amber-700 font-mono-num text-xs font-bold text-white">
                04
              </span>
              <h2 className="font-display text-base font-semibold text-amber-950">
                Đa nguồn dữ liệu đối chiếu
              </h2>
            </div>
            {selectedVaultIds.length > 0 ? (
              <span className="text-xs font-semibold text-emerald-700">
                Tùy chọn (đã chọn từ Kho Tổng)
              </span>
            ) : (
              <span className="text-xs font-semibold text-amber-800">
                {vaultItems.length > 0
                  ? 'Bắt buộc (hoặc chọn Kho ở mục 05)'
                  : 'Bắt buộc'}
              </span>
            )}
          </div>
          <div className="flex flex-1 flex-col p-6">
          <p className="text-xs leading-relaxed text-slate-600">
            Nạp cùng lúc nhiều tệp (<span className="font-medium">.xlsx, .csv, .docx, .pdf</span>), ảnh chụp biên bản/phiếu khảo sát (<span className="font-medium">.jpg, .png</span> — OCR tiếng Việt) và liên kết Web.{' '}
            <span className="font-medium text-slate-700">
              Nếu đã tích chọn dữ liệu ở mục 05 (Kho Dữ liệu Tổng), mục 04 này có thể bỏ trống.
            </span>
          </p>

          {/* Dropzone for source files */}
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setIsDraggingSources(true);
            }}
            onDragLeave={() => setIsDraggingSources(false)}
            onDrop={(e) => {
              e.preventDefault();
              setIsDraggingSources(false);
              handleAppendSourceFiles(e.dataTransfer.files);
            }}
            onClick={() => sourcesInputRef.current?.click()}
            className={`mt-4 flex flex-col items-center justify-center rounded-lg border-2 border-dashed px-4 py-5 text-center transition-colors cursor-pointer ${
              isDraggingSources
                ? 'border-[var(--theme-primary)] bg-[var(--theme-primary-soft)]'
                : 'border-slate-200 bg-slate-50/60 hover:border-slate-300 hover:bg-slate-50'
            }`}
          >
            <input
              ref={sourcesInputRef}
              type="file"
              multiple
              accept=".xlsx,.xls,.csv,.docx,.doc,.pdf,.jpg,.jpeg,.png,.webp"
              className="hidden"
              onChange={(e) => {
                handleAppendSourceFiles(e.target.files);
                e.target.value = '';
              }}
            />
            <UploadCloud className="h-7 w-7 text-[var(--theme-primary)]" />
            <p className="mt-2 text-xs font-semibold text-slate-800">
              Kéo thả hoặc chọn nhiều tệp dữ liệu nguồn
            </p>
            <p className="mt-1 text-[11px] text-slate-500">
              Excel (.xlsx, .csv) · Word (.docx) · PDF (.pdf) · Ảnh scan (.jpg, .png)
            </p>
          </div>

          {/* Selected source files list */}
          {sourceFiles.length > 0 && (
            <div className="mt-3 max-h-44 overflow-y-auto space-y-1.5 pr-1">
              {sourceFiles.map((file, idx) => {
                const isImg = /\.(jpg|jpeg|png|webp)$/i.test(file.name);
                return (
                  <div
                    key={`${file.name}-${file.size}-${idx}`}
                    className="flex items-center justify-between gap-2 rounded-md border border-slate-200 bg-slate-50 px-3 py-1.5"
                  >
                    <div className="flex items-center gap-2 min-w-0">
                      {isImg ? (
                        <ImageIcon className="h-4 w-4 shrink-0 text-emerald-700" />
                      ) : (
                        <FileText className="h-4 w-4 shrink-0 text-[var(--theme-primary)]" />
                      )}
                      <span className="truncate text-xs font-medium text-slate-800">
                        {file.name}
                      </span>
                      <span className="shrink-0 text-[11px] text-slate-500">
                        · {getFileCategoryLabel(file.name)} ·{' '}
                        <span className="font-mono-num">{formatBytes(file.size)}</span>
                      </span>
                    </div>
                    <button
                      type="button"
                      onClick={() =>
                        setSourceFiles((prev) => prev.filter((_, i) => i !== idx))
                      }
                      className="rounded p-1 text-slate-400 hover:bg-slate-200 hover:text-red-600"
                      aria-label={`Xóa tệp ${file.name}`}
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                );
              })}
            </div>
          )}

          {/* Web URL input */}
          <div className="mt-4 pt-4 border-t border-slate-100">
            <label className="mb-1.5 flex items-center gap-1.5 text-xs font-medium text-slate-700">
              <Globe className="h-3.5 w-3.5 text-slate-500" />
              <span>Liên kết Web (Thông báo tuyển sinh, kết quả khảo sát công bố...)</span>
            </label>
            <div className="flex gap-2">
              <input
                type="url"
                value={urlInput}
                onChange={(e) => setUrlInput(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    e.preventDefault();
                    handleAddUrls();
                  }
                }}
                placeholder="https://sdh.hcmue.edu.vn/..."
                className="flex-1 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-slate-900 placeholder:text-slate-400 focus:border-[var(--theme-primary)] focus:outline-none"
              />
              <button
                type="button"
                onClick={handleAddUrls}
                className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-100 whitespace-nowrap shrink-0"
              >
                <Plus className="h-3.5 w-3.5" />
                <span>Thêm link</span>
              </button>
            </div>

            {urls.length > 0 && (
              <div className="mt-2.5 space-y-1.5">
                {urls.map((u) => (
                  <div
                    key={u}
                    className="flex items-center justify-between gap-2 rounded-md border border-slate-200 bg-slate-50 px-3 py-1.5"
                  >
                    <div className="flex items-center gap-2 min-w-0">
                      <Link2 className="h-3.5 w-3.5 shrink-0 text-[var(--theme-primary)]" />
                      <span className="truncate text-xs text-slate-700">{u}</span>
                    </div>
                    <button
                      type="button"
                      onClick={() => setUrls((prev) => prev.filter((item) => item !== u))}
                      className="rounded p-1 text-slate-400 hover:bg-slate-200 hover:text-red-600"
                    >
                      <X className="h-3.5 w-3.5" />
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>

          {onAddVaultItems && (
            <div className="mt-4 pt-4 border-t border-slate-100">
              <div className="flex flex-col gap-3 rounded-lg border border-teal-200 bg-teal-50/60 px-4 py-3 sm:flex-row sm:items-center sm:justify-between">
                <div className="min-w-0">
                  <div className="flex items-center gap-1.5 text-xs font-semibold text-teal-950">
                    <FileSpreadsheet className="h-3.5 w-3.5 text-teal-700 shrink-0" />
                    <span>Nạp trực tiếp từ Google Sheets (chọn đúng trang tính &amp; lưu sẵn vào Kho Tổng)</span>
                  </div>
                  <p className="mt-0.5 text-[11px] leading-relaxed text-slate-600">
                    Dán link Google Sheet riêng tư, xác thực Google tài khoản quản lý và tick chọn từng tab số liệu. Dữ liệu sẽ được lưu sẵn vào Kho để chọn ở Bước 05 và dùng lại nhiều lần không cần tải lại.
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => setShowGoogleSheetsModal(true)}
                  className="inline-flex items-center justify-center gap-1.5 rounded-lg bg-[#0F766E] px-3.5 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#115E59] whitespace-nowrap shrink-0"
                >
                  <FileSpreadsheet className="h-3.5 w-3.5" />
                  <span>Nạp từ Google Sheets</span>
                </button>
              </div>
              {sheetsImportFeedback && (
                <div className="mt-2 flex items-center justify-between gap-2 rounded-lg border border-emerald-200 bg-emerald-50/80 px-3 py-2 text-xs text-emerald-950">
                  <span>{sheetsImportFeedback}</span>
                  <button
                    type="button"
                    onClick={() => setSheetsImportFeedback(null)}
                    className="rounded p-0.5 text-emerald-700 hover:bg-emerald-100"
                  >
                    <X className="h-3.5 w-3.5" />
                  </button>
                </div>
              )}
            </div>
          )}
          </div>
        </section>
      </div>

      {/* Step 5: Optional Master Data Vault Datasets (Compact Searchable Dropdown Picker) */}
      {vaultItems.length > 0 && (
        <section className="overflow-hidden rounded-xl border border-emerald-200 bg-white">
          <div className="flex flex-col gap-1 border-b border-emerald-100 bg-emerald-50/80 px-6 py-3.5 sm:flex-row sm:items-center sm:justify-between">
            <div className="flex items-center gap-2.5">
              <span className="inline-flex h-6 w-6 items-center justify-center rounded-md bg-emerald-700 font-mono-num text-xs font-bold text-white">
                05
              </span>
              <h2 className="font-display text-base font-semibold text-emerald-950">
                Kết hợp dữ liệu đã lưu từ Kho Dữ liệu Tổng
              </h2>
            </div>
            <span className="text-xs text-emerald-800">
              Tùy chọn · Đã chọn{' '}
              <span className="font-mono-num font-bold text-emerald-900">
                {selectedVaultIds.length}
              </span>
              /{vaultItems.length}
            </span>
          </div>
          <div className="p-6 space-y-3">
            <p className="text-xs text-slate-600">
              Bấm vào ô danh sách bên dưới để tìm và chọn từng bộ dữ liệu, chọn theo mảng công tác hoặc chọn hết toàn Kho (hỗ trợ gọn nhẹ ngay cả khi có hàng trăm tệp).
            </p>
            <VaultDatasetPicker
              vaultItems={vaultItems}
              selectedIds={selectedVaultIds}
              onChangeSelectedIds={handleVaultIdsChange}
            />
          </div>
        </section>
      )}

      {/* Stopped-to-add-sources notice (keeps all form files & settings intact) */}
      {!isSynthesizing && stoppedNotice && (
        <section
          role="status"
          className="flex flex-col gap-3 rounded-xl border border-amber-200 bg-amber-50/75 px-5 py-3.5 sm:flex-row sm:items-center sm:justify-between"
        >
          <div className="flex items-start gap-2.5 min-w-0">
            <AlertCircle className="mt-0.5 h-4 w-4 text-amber-700 shrink-0" />
            <p className="text-xs text-slate-800 leading-relaxed">{stoppedNotice.message}</p>
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            {stoppedNotice.reportId && onOpenStoppedReport && (
              <button
                type="button"
                onClick={() => onOpenStoppedReport(stoppedNotice.reportId!)}
                className="rounded-lg border border-amber-300 bg-white px-3 py-1.5 text-xs font-semibold text-amber-900 hover:bg-amber-100/70 whitespace-nowrap shrink-0"
              >
                Mở {stoppedNotice.savedCount} bảng đã lưu
              </button>
            )}
            {onDismissStoppedNotice && (
              <button
                type="button"
                onClick={onDismissStoppedNotice}
                aria-label="Đóng thông báo"
                className="rounded-lg p-1 text-slate-500 hover:bg-amber-100 hover:text-slate-800 shrink-0"
              >
                <X className="h-4 w-4" />
              </button>
            )}
          </div>
        </section>
      )}

      {/* Live Per-Sheet Progress Checklist with % Bar and Pause/Resume/Stop Controls */}
      {isSynthesizing && batchProgress.length > 0 && (() => {
        const doneTables = batchProgress.filter((b) => b.status === 'done').length;
        const totalTables = batchProgress.length;
        const hasNarrativeStep = narrativeStepStatus !== 'none';
        const narrativeDone = narrativeStepStatus === 'done' ? 1 : 0;
        const totalSteps = totalTables + (hasNarrativeStep && totalTables > 1 ? 1 : 0);
        const completedSteps = doneTables + (totalTables > 1 ? narrativeDone : 0);
        const percent = totalSteps > 0 ? Math.min(100, Math.round((completedSteps / totalSteps) * 100)) : 0;
        const isPaused = controlState === 'paused';
        const isPausing = controlState === 'pausing';
        const isMulti = totalTables > 1;

        return (
          <section
            aria-live="polite"
            className={`rounded-xl border bg-white px-5 py-4 space-y-3 ${
              isPaused ? 'border-amber-300 bg-amber-50/30' : 'border-slate-200'
            }`}
          >
            <div className="flex flex-col gap-2.5 sm:flex-row sm:items-start sm:justify-between">
              <div className="min-w-0 space-y-0.5">
                <p className="text-xs font-semibold text-slate-900">
                  {progressMessage || 'Tiến trình xử lý từng bảng dữ liệu'}
                </p>
                <p className="text-[11px] text-slate-500 font-mono-num">
                  {doneTables}/{totalTables} bảng hoàn tất
                  {hasNarrativeStep && totalTables > 1 && (
                    <> · Báo cáo Tổng kết: {narrativeStepStatus === 'done' ? 'Xong' : narrativeStepStatus === 'running' ? 'Đang soạn' : narrativeStepStatus === 'error' ? 'Cần thử lại' : 'Chờ lượt'}</>
                  )}
                  {' '}· {percent}%
                </p>
              </div>

              <div className="flex flex-wrap items-center gap-2 shrink-0">
                {isMulti && isPaused && onResumePausedSynthesis && (
                  <button
                    type="button"
                    onClick={onResumePausedSynthesis}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-[var(--theme-primary)] px-3 py-1.5 text-xs font-semibold text-white transition-colors hover:bg-[var(--theme-primary-hover)] whitespace-nowrap shrink-0"
                  >
                    <Play className="h-3.5 w-3.5" />
                    <span>Chạy tiếp</span>
                  </button>
                )}
                {isMulti && !isPaused && onPauseSynthesis && (
                  <button
                    type="button"
                    disabled={isPausing}
                    onClick={onPauseSynthesis}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 transition-colors hover:bg-slate-50 disabled:opacity-60 whitespace-nowrap shrink-0"
                    title="Hoàn tất & lưu bảng hiện tại rồi tạm dừng trước khi sang bảng tiếp theo"
                  >
                    <Pause className="h-3.5 w-3.5 text-amber-700" />
                    <span>{isPausing ? 'Đang chờ lưu...' : 'Tạm dừng'}</span>
                  </button>
                )}
                {onStopSynthesis && (
                  <button
                    type="button"
                    onClick={onStopSynthesis}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-rose-200 bg-white px-3 py-1.5 text-xs font-medium text-rose-700 transition-colors hover:bg-rose-50 whitespace-nowrap shrink-0"
                    title="Ngưng lượt chạy để bổ sung thêm nguồn dữ liệu (các bảng đã xong vẫn được giữ nguyên)"
                  >
                    <Square className="h-3 w-3" />
                    <span>{isMulti ? 'Ngưng & thêm nguồn' : 'Hủy lượt chạy'}</span>
                  </button>
                )}
              </div>
            </div>

            {/* Progress Bar */}
            <div className="space-y-1">
              <div className="h-2 w-full overflow-hidden rounded-full bg-slate-100">
                <div
                  className={`h-full rounded-full transition-all duration-300 ${
                    isPaused || isPausing
                      ? 'bg-amber-600'
                      : 'bg-[var(--theme-primary)]'
                  }`}
                  style={{ width: `${Math.max(percent, isPaused ? 0 : 4)}%` }}
                />
              </div>
            </div>

            <div className="divide-y divide-slate-100 rounded-lg border border-slate-200 bg-white">
              {batchProgress.map((item, idx) => {
                const engineText =
                  item.engine === 'fast-algorithm'
                    ? 'Tự động khớp nhanh'
                    : item.engine === 'hybrid-ai'
                      ? 'Kết hợp tự động & AI'
                      : item.engine === 'ai'
                        ? 'AI đối chiếu'
                        : '';
                const statusText =
                  item.status === 'done'
                    ? `Đã lưu an toàn${engineText ? ` · ${engineText}` : ''}${typeof item.rowCount === 'number' ? ` · ${item.rowCount} dòng` : ''}`
                    : item.status === 'running'
                      ? isPausing
                        ? 'Đang hoàn tất rồi tạm dừng...'
                        : 'Đang xử lý...'
                      : item.status === 'error'
                        ? `Tạm dừng: ${item.error || 'Lỗi kết nối'}`
                        : 'Chờ lượt';
                const sec =
                  typeof item.durationMs === 'number'
                    ? `${(item.durationMs / 1000).toFixed(1)}s`
                    : '';
                return (
                  <div
                    key={`${item.sheetName}-${idx}`}
                    className="flex flex-wrap items-center justify-between gap-2 px-3.5 py-2 text-xs"
                  >
                    <div className="flex items-center gap-2 min-w-0">
                      {item.status === 'done' ? (
                        <CheckCircle2 className="h-4 w-4 text-emerald-700 shrink-0" />
                      ) : item.status === 'running' ? (
                        <Loader2 className="h-4 w-4 animate-spin text-[var(--theme-primary)] shrink-0" />
                      ) : item.status === 'error' ? (
                        <AlertCircle className="h-4 w-4 text-amber-700 shrink-0" />
                      ) : (
                        <Clock className="h-4 w-4 text-slate-400 shrink-0" />
                      )}
                      <span className="font-medium text-slate-900 truncate">
                        {item.sheetName}
                      </span>
                    </div>
                    <div className="flex items-center gap-2 shrink-0">
                      <span
                        className={
                          item.status === 'done'
                            ? 'text-emerald-800'
                            : item.status === 'error'
                              ? 'text-amber-800'
                              : item.status === 'running'
                                ? 'text-[var(--theme-primary-text)] font-medium'
                                : 'text-slate-500'
                        }
                      >
                        {statusText}
                      </span>
                      {sec && (
                        <span className="font-mono-num text-slate-400">{sec}</span>
                      )}
                    </div>
                  </div>
                );
              })}

              {hasNarrativeStep && totalTables > 1 && (
                <div className="flex flex-wrap items-center justify-between gap-2 px-3.5 py-2 text-xs bg-slate-50/50">
                  <div className="flex items-center gap-2 min-w-0">
                    {narrativeStepStatus === 'done' ? (
                      <CheckCircle2 className="h-4 w-4 text-emerald-700 shrink-0" />
                    ) : narrativeStepStatus === 'running' ? (
                      <Loader2 className="h-4 w-4 animate-spin text-[var(--theme-primary)] shrink-0" />
                    ) : narrativeStepStatus === 'error' ? (
                      <AlertCircle className="h-4 w-4 text-amber-700 shrink-0" />
                    ) : (
                      <Clock className="h-4 w-4 text-slate-400 shrink-0" />
                    )}
                    <span className="font-medium text-slate-800 truncate">
                      Báo cáo Tổng kết &amp; Đề xuất năm sau (văn bản Word)
                    </span>
                  </div>
                  <span
                    className={
                      narrativeStepStatus === 'done'
                        ? 'text-emerald-800 shrink-0'
                        : narrativeStepStatus === 'running'
                          ? 'text-[var(--theme-primary-text)] font-medium shrink-0'
                          : narrativeStepStatus === 'error'
                            ? 'text-amber-800 shrink-0'
                            : 'text-slate-500 shrink-0'
                    }
                  >
                    {narrativeStepStatus === 'done'
                      ? 'Đã soạn xong'
                      : narrativeStepStatus === 'running'
                        ? 'Đang soạn thảo...'
                        : narrativeStepStatus === 'error'
                          ? 'Chưa hoàn tất'
                          : 'Chờ sau khi xong các bảng'}
                  </span>
                </div>
              )}
            </div>

            <p className="text-[11px] text-slate-500">
              {isPaused
                ? 'Toàn bộ bảng đã xong đã được lưu an toàn. Thầy có thể bấm Chạy tiếp, hoặc Ngưng & thêm nguồn để nạp thêm tệp thiếu.'
                : isMulti
                  ? 'Mỗi bảng hoàn tất sẽ được lưu ngay lập tức. Nếu bấm Tạm dừng, hệ thống sẽ hoàn tất và lưu xong bảng hiện tại rồi mới dừng an toàn.'
                  : 'Lượt chạy này chỉ có 1 bảng nên không cần nút Tạm dừng giữa các bảng. Kết quả sẽ được lưu ngay khi xử lý xong, hoặc Thầy có thể bấm Hủy lượt chạy.'}
            </p>
          </section>
        );
      })()}

      {/* Primary Action Button */}
      <div className="flex flex-col justify-between gap-4 rounded-xl border border-slate-300 bg-slate-50/90 p-5 sm:flex-row sm:items-center">
        <div className="space-y-2">
          <div className="text-xs text-slate-600">
            Đã nạp:{' '}
            <span className="font-mono-num font-semibold text-slate-900">
              {sourceFiles.length}
            </span>{' '}
            tệp nguồn ·{' '}
            <span className="font-mono-num font-semibold text-slate-900">{urls.length}</span>{' '}
            liên kết Web
            {selectedVaultIds.length > 0 && (
              <>
                {' '}
                ·{' '}
                <span className="font-mono-num font-semibold text-[var(--theme-primary-text)]">
                  {selectedVaultIds.length}
                </span>{' '}
                bộ Kho Tổng
              </>
            )}{' '}
            · Biểu mẫu gốc:{' '}
            <span className="font-semibold text-slate-900">
              {templateFile ? templateFile.name : `Tự tạo chuẩn theo ${reportType}`}
            </span>
          </div>

          <label className="inline-flex items-center gap-2 rounded-md border border-indigo-200 bg-indigo-50/80 px-2.5 py-1.5 text-xs font-medium text-indigo-950 cursor-pointer select-none hover:bg-indigo-100/70">
            <input
              type="checkbox"
              checked={generateNarrativeReport}
              onChange={(e) => setGenerateNarrativeReport(e.target.checked)}
              className="h-3.5 w-3.5 rounded border-slate-300 text-indigo-700 focus:ring-indigo-600"
            />
            <span>
              Tự động viết kèm Báo cáo Tổng kết &amp; Đề xuất năm sau (xuất Word)
            </span>
          </label>
        </div>

        <button
          type="submit"
          disabled={isSynthesizing}
          className="inline-flex w-full items-center justify-center gap-2.5 rounded-lg bg-[var(--theme-primary)] px-6 py-3 text-sm font-semibold text-white transition-colors hover:bg-[var(--theme-primary-hover)] disabled:cursor-not-allowed disabled:opacity-60 sm:w-auto whitespace-nowrap shrink-0"
        >
          {isSynthesizing ? (
            <>
              <Loader2 className="h-4 w-4 animate-spin" />
              <span>{progressMessage || 'Đang đọc OCR & đối chiếu dữ liệu...'}</span>
            </>
          ) : (
            <>
              <Sparkles className="h-4 w-4" />
              <span>
                {generateNarrativeReport
                  ? 'Tổng hợp số liệu & Viết Báo cáo Tổng kết'
                  : 'Tiến hành Đối chiếu & Tổng hợp Báo cáo'}
              </span>
            </>
          )}
        </button>
      </div>

      {/* Bottom Error Alert directly below the action bar so users always see why a run stopped */}
      {(validationError || errorMessage) && (() => {
        const displayErr = validationError || errorMessage || '';
        const isSessionOrNetworkErr = isSessionOrNetworkMessage(displayErr);
        return (
          <div
            ref={bottomErrorRef}
            role="alert"
            className="flex items-start gap-3 rounded-xl border border-red-200 bg-red-50 px-4 py-3.5 text-sm text-red-900"
          >
            <AlertCircle className="mt-0.5 h-4 w-4 shrink-0 text-red-600" />
            <div className="flex-1 space-y-2">
              <p className="text-xs font-semibold text-red-900">
                {errorMessage && !validationError
                  ? 'Lượt tổng hợp tạm dừng do sự cố'
                  : 'Cần kiểm tra trước khi chạy'}
              </p>
              <div className="text-xs leading-relaxed text-red-800">{displayErr}</div>
              <div className="flex flex-wrap items-center gap-2 pt-0.5">
                {!isSynthesizing && errorMessage && !validationError && (
                  <button
                    type="submit"
                    className="inline-flex items-center gap-1.5 rounded-md border border-red-300 bg-white px-3 py-1.5 text-xs font-semibold text-red-800 transition-colors hover:bg-red-100 whitespace-nowrap"
                  >
                    <Sparkles className="h-3.5 w-3.5" />
                    <span>Thử chạy lại</span>
                  </button>
                )}
                {isSessionOrNetworkErr && (
                  <SessionRecoveryButtons onRecovered={() => setValidationError(null)} />
                )}
              </div>
            </div>
          </div>
        );
      })()}
    </form>

    <GoogleSheetsImportModal
      isOpen={showGoogleSheetsModal}
      onClose={() => setShowGoogleSheetsModal(false)}
      defaultAcademicYear={academicYear}
      onImportedDatasets={(datasets, summary) => {
        onAddVaultItems?.(datasets, summary);
        const nextIds = Array.from(new Set([...datasets.map((d) => d.id), ...selectedVaultIds]));
        handleVaultIdsChange(nextIds);
        setSheetsImportFeedback(
          `${summary} Đã tự động chọn sẵn trong Bước 05 bên dưới để đối chiếu.`
        );
      }}
    />
    </>
  );
};
