import React, { useEffect, useMemo, useRef, useState } from 'react';
import { onAuthStateChanged } from 'firebase/auth';
import {
  AlertTriangle,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Database,
  Download,
  FileSpreadsheet,
  FileText,
  Link2,
  Loader2,
  LogOut,
  MessageSquareText,
  Pause,
  Play,
  RefreshCw,
  Save,
  Search,
  Sparkles,
  Square,
  Trash2,
  UploadCloud,
} from 'lucide-react';
import { HorizontalScrollFrame } from './HorizontalScrollFrame';
import type { MasterDatasetRecord, ReportRecord } from '../types/report';
import {
  DEFAULT_DEPARTMENT_LIST,
  analyzeSurveyTables,
  buildSurveyReportRecord,
  parseSurveyFileLocally,
  vaultDatasetToSurveyTable,
  type SurveyDatasetTable,
  type SurveyGroupBreakdown,
  type SurveyUnitAiCommentary,
} from '../utils/surveyAnalyzer';
import {
  exportSurveyCombinedWord,
  exportSurveySingleUnitWord,
  exportSurveyToExcel,
} from '../utils/surveyExporter';
import { parseJsonApiResponse, warmUpSession } from '../utils/apiSession';
import {
  auth,
  clearGoogleFormsAccessToken,
  connectGoogleFormsAccount,
  getGoogleFormsAccessToken,
  getGoogleFormsUserEmail,
} from '../firebase';
import {
  GoogleFormsApiError,
  fetchGoogleFormSurveyTable,
} from '../utils/googleFormsClient';

interface LoadedSurveyTable extends SurveyDatasetTable {
  googleFormId?: string;
  googleFormInput?: string;
  fetchedAt?: string;
}

interface SurveyReportViewProps {
  vaultItems: MasterDatasetRecord[];
  onSaveToHistory: (report: ReportRecord) => void;
}

type SurveySubTab = 'questions' | 'faculty' | 'cohort' | 'department' | 'comments';

function buildUnitStatsMarkdown(group: SurveyGroupBreakdown): string {
  const lines: string[] = [];
  const likerts = group.questionStats.filter((q) => q.kind === 'likert');
  if (likerts.length > 0) {
    lines.push('Thang 1-5:');
    for (const q of likerts) {
      lines.push(
        `- ${q.header}: n=${q.responseCount}, ĐTB=${q.mean?.toFixed(2)}/5, SD=${q.stdDev?.toFixed(2)}, HL=${q.satisfiedPct?.toFixed(1)}%, Chưa HL=${q.dissatisfiedPct?.toFixed(1)}%`
      );
    }
  }
  const yns = group.questionStats.filter((q) => q.kind === 'yes_no');
  if (yns.length > 0) {
    lines.push('Câu hỏi Có/Không:');
    for (const q of yns) {
      lines.push(
        `- ${q.header}: n=${q.responseCount}, Có=${q.yesCount} (${q.yesPct?.toFixed(1)}%), Không=${q.noCount} (${q.noPct?.toFixed(1)}%)`
      );
    }
  }
  return lines.join('\n');
}

function getUnitKey(group: SurveyGroupBreakdown): string {
  return group.kind === 'overall' ? 'overall:all' : `${group.kind}:${group.name}`;
}

export const SurveyReportView: React.FC<SurveyReportViewProps> = ({
  vaultItems,
  onSaveToHistory,
}) => {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const pauseRef = useRef(false);
  const stopRef = useRef(false);
  const pauseResolverRef = useRef<((a: 'resume' | 'stop') => void) | null>(null);

  const [tables, setTables] = useState<LoadedSurveyTable[]>([]);
  const [selectedVaultIds, setSelectedVaultIds] = useState<string[]>([]);
  const [selectedFaculty, setSelectedFaculty] = useState<string>('__ALL__');
  const [selectedCohort, setSelectedCohort] = useState<string>('__ALL__');
  const [departmentOverrides, setDepartmentOverrides] = useState<Record<string, string>>({});
  const [showMappingEditor, setShowMappingEditor] = useState(false);
  const [showVaultPicker, setShowVaultPicker] = useState(false);
  const [showGoogleFormsPanel, setShowGoogleFormsPanel] = useState(false);

  // Google Forms client-side connection state (access token cached in memory only inside firebase.ts)
  const [formsToken, setFormsToken] = useState<string | null>(() => getGoogleFormsAccessToken());
  const [formsUserEmail, setFormsUserEmail] = useState<string | null>(() =>
    getGoogleFormsAccessToken() ? getGoogleFormsUserEmail() : null
  );
  const [formsUrlInput, setFormsUrlInput] = useState('');
  const [isConnectingForms, setIsConnectingForms] = useState(false);
  const [isFetchingForm, setIsFetchingForm] = useState(false);
  const [refreshingFormId, setRefreshingFormId] = useState<string | null>(null);
  const [formsError, setFormsError] = useState<string | null>(null);
  const [formsNotice, setFormsNotice] = useState<string | null>(null);

  const [surveyTitle, setSurveyTitle] = useState('Khảo sát ý kiến phản hồi người học Sau đại học');
  const [extraGuidance, setExtraGuidance] = useState('');
  const [subTab, setSubTab] = useState<SurveySubTab>('questions');
  const [commentSearch, setCommentSearch] = useState('');

  const [isParsingFiles, setIsParsingFiles] = useState(false);
  const [parseError, setParseError] = useState<string | null>(null);

  const [commentaries, setCommentaries] = useState<Record<string, SurveyUnitAiCommentary>>({});
  const [isRunningAi, setIsRunningAi] = useState(false);
  const [aiControl, setAiControl] = useState<'idle' | 'running' | 'pausing' | 'paused'>('idle');
  const [aiProgressText, setAiProgressText] = useState<string | null>(null);
  const [aiDoneCount, setAiDoneCount] = useState(0);
  const [aiTotalCount, setAiTotalCount] = useState(0);
  const [aiError, setAiError] = useState<string | null>(null);
  const [savedNotice, setSavedNotice] = useState<string | null>(null);

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (user) => {
      if (!user) {
        setFormsToken(null);
        setFormsUserEmail(null);
      } else {
        const memToken = getGoogleFormsAccessToken();
        if (memToken) {
          setFormsToken(memToken);
          setFormsUserEmail(user.email || getGoogleFormsUserEmail());
        }
      }
    });
    return unsubscribe;
  }, []);

  const combinedTables = useMemo(() => {
    const vaultTables = vaultItems
      .filter((v) => selectedVaultIds.includes(v.id))
      .map(vaultDatasetToSurveyTable);
    return [...tables, ...vaultTables];
  }, [tables, vaultItems, selectedVaultIds]);

  const analysis = useMemo(() => {
    if (combinedTables.length === 0) return null;
    try {
      return analyzeSurveyTables(combinedTables, {
        selectedFaculty,
        selectedCohort,
        departmentOverrides,
      });
    } catch {
      return null;
    }
  }, [combinedTables, selectedFaculty, selectedCohort, departmentOverrides]);

  const handleUploadFiles = async (fileList: FileList | null) => {
    if (!fileList || fileList.length === 0) return;
    setIsParsingFiles(true);
    setParseError(null);
    try {
      const parsed: SurveyDatasetTable[] = [];
      for (const file of Array.from(fileList)) {
        const res = await parseSurveyFileLocally(file);
        parsed.push(res);
      }
      setTables((prev) => [...prev, ...parsed]);
      setCommentaries({});
    } catch (err) {
      setParseError(
        err instanceof Error ? err.message : 'Không đọc được tệp khảo sát. Thầy vui lòng dùng .xlsx hoặc .csv.'
      );
    } finally {
      setIsParsingFiles(false);
    }
  };

  const handleConnectGoogleForms = async () => {
    setIsConnectingForms(true);
    setFormsError(null);
    setFormsNotice(null);
    try {
      const { user, accessToken } = await connectGoogleFormsAccount();
      setFormsToken(accessToken);
      setFormsUserEmail(user.email ?? null);
      setFormsNotice(
        `Đã kết nối Google Forms${user.email ? ` (${user.email})` : ''}. Thầy dán link chỉnh sửa biểu mẫu bên dưới để tải câu trả lời.`
      );
    } catch (err) {
      setFormsError(
        err instanceof Error
          ? err.message
          : 'Không thể kết nối Google Forms. Thầy vui lòng cho phép cửa sổ bật lên và thử lại.'
      );
    } finally {
      setIsConnectingForms(false);
    }
  };

  const handleDisconnectGoogleForms = () => {
    clearGoogleFormsAccessToken();
    setFormsToken(null);
    setFormsUserEmail(null);
    setFormsNotice(null);
    setFormsError(null);
  };

  const loadFormByInput = async (rawInput: string, replaceFormId?: string) => {
    const activeToken = formsToken || getGoogleFormsAccessToken();
    if (!activeToken) {
      setShowGoogleFormsPanel(true);
      setFormsError('Thầy vui lòng bấm "Đăng nhập bằng Google" để kết nối Google Forms trước khi tải dữ liệu.');
      return;
    }

    if (replaceFormId) {
      setRefreshingFormId(replaceFormId);
    } else {
      setIsFetchingForm(true);
    }
    setFormsError(null);
    setFormsNotice(null);

    try {
      const result = await fetchGoogleFormSurveyTable(rawInput, activeToken);
      const entry: LoadedSurveyTable = {
        ...result.table,
        googleFormId: result.formId,
        googleFormInput: rawInput.trim(),
        fetchedAt: result.fetchedAt,
      };
      setTables((prev) => {
        const existingIdx = prev.findIndex((t) => t.googleFormId === result.formId);
        if (existingIdx >= 0) {
          const next = [...prev];
          next[existingIdx] = entry;
          return next;
        }
        return [...prev, entry];
      });
      setCommentaries({});
      if (!replaceFormId) {
        setFormsUrlInput('');
      }
      if (tables.length === 0 && !replaceFormId && result.title) {
        setSurveyTitle(result.title);
      }
      setFormsNotice(
        result.responseCount > 0
          ? `Đã ${replaceFormId ? 'làm mới' : 'tải'} ${result.responseCount.toLocaleString('vi-VN')} phiếu trả lời từ "${result.title}".`
          : `Đã kết nối "${result.title}", hiện chưa có phiếu trả lời nào.`
      );
    } catch (err) {
      if (err instanceof GoogleFormsApiError && err.status === 401) {
        clearGoogleFormsAccessToken();
        setFormsToken(null);
        setFormsUserEmail(null);
        setShowGoogleFormsPanel(true);
      }
      setFormsError(
        err instanceof Error
          ? err.message
          : 'Không thể đọc dữ liệu từ Google Forms. Thầy vui lòng thử lại.'
      );
    } finally {
      setIsFetchingForm(false);
      setRefreshingFormId(null);
    }
  };

  const requestUnitCommentary = async (
    group: SurveyGroupBreakdown,
    overallMean: number | null,
    overallSat: number | null
  ): Promise<SurveyUnitAiCommentary> => {
    await warmUpSession(true);
    const startRes = await fetch('/api/survey-commentary?async=1', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      credentials: 'same-origin',
      body: JSON.stringify({
        surveyTitle,
        unitName: group.name,
        unitKind: group.kind,
        responseCount: group.responseCount,
        overallMean,
        overallSatisfiedPct: overallSat,
        unitMean: group.likertMean,
        unitSatisfiedPct: group.satisfiedPct,
        unitDissatisfiedPct: group.dissatisfiedPct,
        unitYesPct: group.yesPct,
        statsMarkdown: buildUnitStatsMarkdown(group),
        strengthsMarkdown: group.topStrengths
          .map((s) => `- ${s.header}: ${s.scoreLabel}`)
          .join('\n'),
        alertsMarkdown: group.alertItems
          .map((a) => `- ${a.header} (${a.scoreLabel}): ${a.reason}`)
          .join('\n'),
        commentsSample: group.openComments.map((c) => c.text),
        extraGuidance: extraGuidance.trim() || undefined,
      }),
    });

    const startData = await parseJsonApiResponse<{
      jobId?: string;
      commentary?: Omit<SurveyUnitAiCommentary, 'unitKey' | 'unitName' | 'unitKind'>;
      error?: string;
    }>(startRes);

    let result = startData.commentary;
    if (!result) {
      if (!startData.jobId) throw new Error('Không khởi tạo được phiên phân tích.');
      for (let i = 0; i < 80; i++) {
        await new Promise((r) => setTimeout(r, 1500));
        if (stopRef.current) throw new Error('__CANCELLED__');
        const pollRes = await fetch(
          `/api/survey-commentary-status/${encodeURIComponent(startData.jobId)}`,
          { method: 'GET', credentials: 'same-origin', cache: 'no-store' }
        );
        const pollData = await parseJsonApiResponse<{
          status?: 'pending' | 'done' | 'error';
          result?: { commentary?: Omit<SurveyUnitAiCommentary, 'unitKey' | 'unitName' | 'unitKind'> };
          error?: string;
        }>(pollRes);
        if (pollData.status === 'done' && pollData.result?.commentary) {
          result = pollData.result.commentary;
          break;
        }
        if (pollData.status === 'error') {
          throw new Error(pollData.error || 'Lỗi khi viết nhận xét đơn vị.');
        }
      }
    }

    if (!result) throw new Error('Quá thời gian chờ AI phân tích.');
    return {
      ...result,
      unitKey: getUnitKey(group),
      unitName: group.name,
      unitKind: group.kind,
    };
  };

  const runBatchCommentary = async (units: SurveyGroupBreakdown[]) => {
    if (!analysis || units.length === 0) return;
    pauseRef.current = false;
    stopRef.current = false;
    setIsRunningAi(true);
    setAiControl('running');
    setAiError(null);
    setAiDoneCount(0);
    setAiTotalCount(units.length);

    try {
      for (let i = 0; i < units.length; i++) {
        if (pauseRef.current || stopRef.current) {
          if (stopRef.current) break;
          setAiControl('paused');
          setAiProgressText(`Đã tạm dừng tại ${i}/${units.length} đơn vị.`);
          const act = await new Promise<'resume' | 'stop'>((resolve) => {
            pauseResolverRef.current = resolve;
          });
          if (act === 'stop') break;
          setAiControl('running');
        }

        const unit = units[i];
        setAiProgressText(`Đang viết nhận xét (${i + 1}/${units.length}): ${unit.name}...`);
        try {
          const comm = await requestUnitCommentary(
            unit,
            analysis.overall.likertMean,
            analysis.overall.satisfiedPct
          );
          setCommentaries((prev) => ({ ...prev, [comm.unitKey]: comm }));
          setAiDoneCount(i + 1);
          if (i < units.length - 1 && !stopRef.current) {
            await new Promise((r) => setTimeout(r, 900));
          }
        } catch (err) {
          if (err instanceof Error && err.message === '__CANCELLED__') break;
          setAiError(
            `Tạm dừng tại "${unit.name}": ${err instanceof Error ? err.message : 'Lỗi kết nối'}. Các đơn vị đã xong vẫn được giữ nguyên.`
          );
          break;
        }
      }
    } finally {
      pauseRef.current = false;
      stopRef.current = false;
      pauseResolverRef.current = null;
      setAiControl('idle');
      setIsRunningAi(false);
      setAiProgressText(null);
    }
  };

  const allAiUnits = useMemo<SurveyGroupBreakdown[]>(() => {
    if (!analysis) return [];
    return [analysis.overall, ...analysis.byFaculty, ...analysis.byDepartment];
  }, [analysis]);

  const pendingAiUnits = useMemo(
    () => allAiUnits.filter((unit) => !commentaries[getUnitKey(unit)]),
    [allAiUnits, commentaries]
  );

  const handleRunAllUnits = () => {
    if (allAiUnits.length === 0) return;
    void runBatchCommentary(allAiUnits);
  };

  const handleRunPendingUnits = () => {
    if (pendingAiUnits.length === 0) return;
    void runBatchCommentary(pendingAiUnits);
  };

  const handleSaveReport = () => {
    if (!analysis) return;
    const rec = buildSurveyReportRecord({
      analysis,
      title: surveyTitle.trim() || 'Báo cáo Khảo sát người học',
      selectedFaculty,
      selectedCohort,
      commentaries,
    });
    onSaveToHistory(rec);
    setSavedNotice('Đã lưu báo cáo khảo sát vào Lịch sử bên trái và đồng bộ!');
    window.setTimeout(() => setSavedNotice(null), 4000);
  };

  const visibleComments = useMemo(() => {
    if (!analysis) return [];
    const q = commentSearch.trim().toLowerCase();
    if (!q) return analysis.overall.openComments;
    return analysis.overall.openComments.filter(
      (c) =>
        c.text.toLowerCase().includes(q) ||
        c.faculty.toLowerCase().includes(q) ||
        c.cohort.toLowerCase().includes(q) ||
        c.department.toLowerCase().includes(q) ||
        c.question.toLowerCase().includes(q)
    );
  }, [analysis, commentSearch]);

  const pctBarWidth = (val: number | null) =>
    val !== null && Number.isFinite(val) ? Math.max(0, Math.min(100, Math.round(val))) : 0;

  return (
    <div className="space-y-5 pb-14">
      {/* Input & Upload Header */}
      <section className="rounded-xl border border-[#DDD6FE] bg-white overflow-hidden">
        <div className="flex flex-col gap-3 lg:flex-row lg:items-start lg:justify-between border-b border-[#EDE9FE] bg-[#F5F3FF] px-5 py-4">
          <div className="space-y-1">
            <h1 className="font-display text-lg font-bold text-[#5B21B6]">
              Báo cáo Khảo sát người học (Thang 1–5 &amp; Có/Không)
            </h1>
            <p className="text-xs text-slate-700 max-w-3xl">
              Nạp trực tiếp file CSV/Excel phiếu trả lời của học viên, kết nối trực tiếp <span className="font-semibold text-[#5B21B6]">Google Forms</span> riêng tư, hoặc chọn từ Kho Tổng. Hệ thống tự tính chính xác tại máy — không cắt bớt dòng — tách theo <span className="font-medium text-slate-900">Khoa</span>, <span className="font-medium text-slate-900">Khóa học</span> và <span className="font-medium text-slate-900">Phòng ban</span>, rồi viết nhận xét gọn từng đơn vị và cho tải Word tổng hợp hoặc Word riêng từng Khoa/Phòng.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <input
              ref={fileInputRef}
              type="file"
              multiple
              accept=".xlsx,.csv,.tsv"
              className="hidden"
              onChange={(e) => {
                void handleUploadFiles(e.target.files);
                e.target.value = '';
              }}
            />
            <button
              type="button"
              onClick={() => setShowVaultPicker((v) => !v)}
              className="inline-flex items-center gap-1.5 rounded-lg border border-[#99F6E4] bg-[#F0FDFA] px-3 py-2 text-xs font-semibold text-[#0F766E] hover:bg-[#CCFBF1] whitespace-nowrap shrink-0"
            >
              <Database className="h-3.5 w-3.5" />
              <span>Chọn từ Kho Tổng ({selectedVaultIds.length})</span>
            </button>
            <button
              type="button"
              onClick={() => setShowGoogleFormsPanel((v) => !v)}
              className={`inline-flex items-center gap-1.5 rounded-lg border px-3 py-2 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
                showGoogleFormsPanel || formsToken
                  ? 'border-[#5B21B6] bg-[#5B21B6] text-white hover:bg-[#4C1D95]'
                  : 'border-[#DDD6FE] bg-white text-[#5B21B6] hover:bg-[#EDE9FE]'
              }`}
            >
              <Link2 className="h-3.5 w-3.5" />
              <span>
                {formsToken ? 'Google Forms (đã kết nối)' : 'Kết nối Google Forms'}
              </span>
            </button>
            <button
              type="button"
              disabled={isParsingFiles}
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-lg bg-[#5B21B6] px-4 py-2 text-xs font-semibold text-white hover:bg-[#4C1D95] disabled:opacity-60 whitespace-nowrap shrink-0"
            >
              {isParsingFiles ? (
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
              ) : (
                <UploadCloud className="h-3.5 w-3.5" />
              )}
              <span>Nạp file khảo sát (.xlsx / .csv)</span>
            </button>
          </div>
        </div>
        {(showGoogleFormsPanel ||
          tables.length > 0 ||
          selectedVaultIds.length > 0 ||
          showVaultPicker ||
          parseError ||
          analysis) && (
          <div className="p-5 space-y-4">

        {/* Google Forms connection panel */}
        {showGoogleFormsPanel && (
          <div className="rounded-lg border border-violet-200 bg-violet-50/40 p-4 space-y-3">
            <div className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
              <div className="space-y-0.5">
                <h2 className="text-xs font-bold text-slate-900">
                  Kết nối Google Forms (đọc trực tiếp biểu mẫu riêng tư)
                </h2>
                <p className="text-[11px] text-slate-600">
                  Đọc tự động câu hỏi (kể cả thang điểm 1–5 dạng bảng lưới, Có/Không và góp ý mở) cùng toàn bộ phiếu trả lời — dữ liệu không cần công khai link.
                </p>
              </div>
              {formsToken && (
                <button
                  type="button"
                  onClick={handleDisconnectGoogleForms}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-[11px] font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
                >
                  <LogOut className="h-3 w-3" />
                  <span>Ngắt kết nối</span>
                </button>
              )}
            </div>

            {!formsToken ? (
              <div className="flex flex-col gap-3 rounded-lg border border-slate-200 bg-white p-3.5 sm:flex-row sm:items-center sm:justify-between">
                <p className="text-xs text-slate-700">
                  Đăng nhập tài khoản Google có quyền quản lý biểu mẫu khảo sát để đọc danh sách câu hỏi và kết quả trả lời trực tiếp.
                </p>
                <button
                  type="button"
                  disabled={isConnectingForms}
                  onClick={() => void handleConnectGoogleForms()}
                  className="inline-flex items-center justify-center gap-2.5 rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-800 shadow-xs hover:bg-slate-50 disabled:opacity-60 whitespace-nowrap shrink-0"
                >
                  {isConnectingForms ? (
                    <Loader2 className="h-4 w-4 animate-spin text-slate-600" />
                  ) : (
                    <svg
                      version="1.1"
                      xmlns="http://www.w3.org/2000/svg"
                      viewBox="0 0 48 48"
                      className="h-4 w-4 shrink-0"
                      aria-hidden="true"
                    >
                      <path
                        fill="#EA4335"
                        d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"
                      />
                      <path
                        fill="#4285F4"
                        d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"
                      />
                      <path
                        fill="#FBBC05"
                        d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"
                      />
                      <path
                        fill="#34A853"
                        d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.15 1.45-4.92 2.3-8.16 2.3-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"
                      />
                    </svg>
                  )}
                  <span>Sign in with Google</span>
                </button>
              </div>
            ) : (
              <div className="space-y-2.5">
                {formsUserEmail && (
                  <p className="text-[11px] font-medium text-emerald-800">
                    Đang kết nối bằng tài khoản: <span className="font-semibold">{formsUserEmail}</span>
                  </p>
                )}
                <div className="flex flex-col gap-2 sm:flex-row">
                  <input
                    type="text"
                    value={formsUrlInput}
                    onChange={(e) => setFormsUrlInput(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' && formsUrlInput.trim() && !isFetchingForm) {
                        void loadFormByInput(formsUrlInput);
                      }
                    }}
                    placeholder="Dán link chỉnh sửa Google Forms (https://docs.google.com/forms/d/.../edit) hoặc mã biểu mẫu"
                    className="flex-1 rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
                  />
                  <button
                    type="button"
                    disabled={isFetchingForm || !formsUrlInput.trim()}
                    onClick={() => void loadFormByInput(formsUrlInput)}
                    className="inline-flex items-center justify-center gap-1.5 rounded-lg bg-[var(--theme-primary)] px-4 py-2 text-xs font-semibold text-white hover:bg-[var(--theme-primary-hover)] disabled:opacity-60 whitespace-nowrap shrink-0"
                  >
                    {isFetchingForm ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    ) : (
                      <Link2 className="h-3.5 w-3.5" />
                    )}
                    <span>Lấy dữ liệu Form</span>
                  </button>
                </div>
                <p className="text-[11px] text-slate-500">
                  Lưu ý: Copy đường dẫn ở trang <strong>chỉnh sửa</strong> biểu mẫu (chứa <code className="rounded bg-slate-200/70 px-1">/forms/d/.../edit</code>), không phải link gửi học viên điền (<code className="rounded bg-slate-200/70 px-1">/d/e/...</code>).
                </p>
              </div>
            )}

            {formsNotice && (
              <p className="text-xs font-medium text-emerald-800">{formsNotice}</p>
            )}
            {formsError && (
              <div className="rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-xs text-rose-800">
                {formsError}
              </div>
            )}
          </div>
        )}

        {/* Loaded sources list */}
        {(tables.length > 0 || selectedVaultIds.length > 0) && (
          <div className="flex flex-wrap items-center gap-2 border-t border-slate-100 pt-3">
            <span className="text-[11px] font-semibold text-slate-500">Nguồn đang dùng:</span>
            {tables.map((t, idx) => (
              <span
                key={`${t.sourceName}-${t.googleFormId || idx}`}
                className={`inline-flex items-center gap-1.5 rounded-md border px-2.5 py-1 text-[11px] text-slate-800 ${
                  t.googleFormId
                    ? 'border-violet-200 bg-violet-50/70'
                    : 'border-slate-200 bg-slate-50'
                }`}
              >
                {t.googleFormId ? (
                  <Link2 className="h-3 w-3 text-violet-700 shrink-0" />
                ) : (
                  <FileSpreadsheet className="h-3 w-3 text-emerald-700 shrink-0" />
                )}
                <span className="font-medium truncate max-w-[220px]">{t.sourceName}</span>
                <span className="font-mono-num text-slate-500">({t.rows.length} phiếu)</span>
                {t.googleFormId && (
                  <button
                    type="button"
                    disabled={refreshingFormId === t.googleFormId}
                    onClick={() =>
                      void loadFormByInput(t.googleFormInput || t.googleFormId!, t.googleFormId)
                    }
                    className="inline-flex items-center gap-0.5 text-violet-700 hover:text-violet-900 disabled:opacity-50"
                    title="Làm mới câu trả lời mới nhất từ Google Forms"
                    aria-label="Làm mới Google Forms"
                  >
                    <RefreshCw
                      className={`h-3 w-3 ${refreshingFormId === t.googleFormId ? 'animate-spin' : ''}`}
                    />
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => setTables((prev) => prev.filter((_, i) => i !== idx))}
                  className="text-slate-400 hover:text-rose-600"
                  aria-label="Xóa nguồn"
                >
                  <Trash2 className="h-3 w-3" />
                </button>
              </span>
            ))}
          </div>
        )}

        {showVaultPicker && (
          <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-3 space-y-2">
            <p className="text-[11px] font-semibold text-slate-700">
              Chọn bộ dữ liệu trong Kho Tổng để phân tích khảo sát:
            </p>
            {vaultItems.length === 0 ? (
              <p className="text-xs text-slate-500">Kho Tổng hiện chưa có dữ liệu.</p>
            ) : (
              <div className="grid grid-cols-1 gap-1.5 sm:grid-cols-2 lg:grid-cols-3">
                {vaultItems.map((v) => {
                  const checked = selectedVaultIds.includes(v.id);
                  return (
                    <label
                      key={v.id}
                      className={`flex items-start gap-2 rounded-md border px-2.5 py-2 text-xs cursor-pointer ${
                        checked
                          ? 'border-[var(--theme-primary)] bg-[var(--theme-primary-soft)]/60'
                          : 'border-slate-200 bg-white'
                      }`}
                    >
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={(e) => {
                          setSelectedVaultIds((prev) =>
                            e.target.checked ? [...prev, v.id] : prev.filter((id) => id !== v.id)
                          );
                        }}
                        className="mt-0.5 h-3.5 w-3.5 rounded"
                      />
                      <span className="min-w-0">
                        <span className="block font-medium text-slate-900 truncate">{v.title}</span>
                        <span className="block text-[10px] text-slate-500">
                          {v.domain} · {v.academicYear} · {v.rows.length} dòng
                        </span>
                      </span>
                    </label>
                  );
                })}
              </div>
            )}
          </div>
        )}

        {parseError && (
          <div className="rounded-lg border border-rose-200 bg-rose-50 px-3.5 py-2 text-xs text-rose-800">
            {parseError}
          </div>
        )}

        {/* Filters + Title */}
        {analysis && (
          <div className="grid grid-cols-1 gap-3 border-t border-slate-100 pt-4 sm:grid-cols-2 lg:grid-cols-4">
            <label className="space-y-1 sm:col-span-2">
              <span className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                Tên báo cáo khảo sát
              </span>
              <input
                type="text"
                value={surveyTitle}
                onChange={(e) => setSurveyTitle(e.target.value)}
                className="w-full rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
              />
            </label>

            <label className="space-y-1">
              <span className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                Lọc theo Khoa
              </span>
              <select
                value={selectedFaculty}
                onChange={(e) => setSelectedFaculty(e.target.value)}
                className="w-full rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
              >
                <option value="__ALL__">
                  Tất cả Khoa ({analysis.availableFaculties.length})
                </option>
                {analysis.availableFaculties.map((f) => (
                  <option key={f} value={f}>
                    {f}
                  </option>
                ))}
              </select>
            </label>

            <label className="space-y-1">
              <span className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                Lọc theo Khóa học
              </span>
              <select
                value={selectedCohort}
                onChange={(e) => setSelectedCohort(e.target.value)}
                className="w-full rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs text-slate-900 focus:border-[var(--theme-primary)] focus:outline-none"
              >
                <option value="__ALL__">
                  Tất cả Khóa ({analysis.availableCohorts.length})
                </option>
                {analysis.availableCohorts.map((c) => (
                  <option key={c} value={c}>
                    {c}
                  </option>
                ))}
              </select>
            </label>
          </div>
        )}

        {/* Collapsible question -> department mapper */}
        {analysis && (
          <div className="border-t border-slate-100 pt-3">
            <button
              type="button"
              onClick={() => setShowMappingEditor((v) => !v)}
              className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-700 hover:text-slate-900"
            >
              {showMappingEditor ? (
                <ChevronUp className="h-3.5 w-3.5" />
              ) : (
                <ChevronDown className="h-3.5 w-3.5" />
              )}
              <span>
                Phân bổ câu hỏi về đúng Phòng ban / Đơn vị ({analysis.likertQuestions.length} câu thang 1–5 · {analysis.yesNoQuestions.length} câu Có/Không · {analysis.openTextColumns.length} cột góp ý mở)
              </span>
            </button>
            {showMappingEditor && (
              <div className="mt-3 max-h-60 overflow-y-auto divide-y divide-slate-100 rounded-lg border border-slate-200">
                {analysis.columnMeta
                  .filter((c) => c.kind === 'likert' || c.kind === 'yes_no' || c.kind === 'open_text')
                  .map((c) => (
                    <div
                      key={c.colIndex}
                      className="flex flex-col gap-1.5 px-3 py-2 text-xs sm:flex-row sm:items-center sm:justify-between"
                    >
                      <div className="min-w-0">
                        <span className="font-medium text-slate-900">{c.header}</span>
                        <span className="ml-2 text-[10px] text-slate-500">
                          [{c.kind === 'likert' ? 'Thang 1–5' : c.kind === 'yes_no' ? 'Có / Không' : 'Tự luận'}]
                        </span>
                      </div>
                      <select
                        value={c.department}
                        onChange={(e) =>
                          setDepartmentOverrides((prev) => ({
                            ...prev,
                            [c.header]: e.target.value,
                          }))
                        }
                        className="rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs text-slate-800 shrink-0"
                      >
                        {DEFAULT_DEPARTMENT_LIST.map((d) => (
                          <option key={d} value={d}>
                            {d}
                          </option>
                        ))}
                      </select>
                    </div>
                  ))}
              </div>
            )}
          </div>
        )}
          </div>
        )}
      </section>

      {!analysis ? (
        <div className="rounded-xl border border-dashed border-slate-300 bg-white px-6 py-14 text-center space-y-2">
          <FileSpreadsheet className="mx-auto h-10 w-10 text-slate-300" />
          <p className="text-sm font-semibold text-slate-800">
            Hãy nạp file CSV/Excel, kết nối Google Forms, hoặc chọn từ Kho Tổng
          </p>
          <p className="text-xs text-slate-500 max-w-lg mx-auto">
            Cả 2 phương án đều xử lý chung trên một bảng báo cáo: tự nhận diện câu hỏi <strong>thang điểm 1–5</strong> (kể cả bảng lưới trên Google Forms), <strong>Có / Không</strong>, <strong>góp ý tự luận</strong>, cột <strong>Khoa</strong> và <strong>Khóa học</strong> ngay trên máy — có thể kết hợp nhiều nguồn cùng lúc.
          </p>
        </div>
      ) : (
        <>
          {/* KPI Cards */}
          <section className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
            <div className="rounded-xl border border-slate-200 bg-white px-4 py-3.5 space-y-1">
              <p className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                Tổng phiếu phản hồi
              </p>
              <p className="font-mono-num text-xl font-bold text-slate-900">
                {analysis.filteredResponses.toLocaleString('vi-VN')}
              </p>
              <p className="text-[11px] text-slate-500 font-mono-num">
                {analysis.byFaculty.length} Khoa · {analysis.byCohort.length} Khóa
              </p>
            </div>
            <div className="rounded-xl border border-emerald-200 bg-emerald-50/40 px-4 py-3.5 space-y-1">
              <p className="text-[11px] font-semibold uppercase tracking-wide text-emerald-800">
                ĐTB thang 1–5 / Hài lòng
              </p>
              <p className="font-mono-num text-xl font-bold text-emerald-900">
                {analysis.overall.likertMean?.toFixed(2) ?? '—'}{' '}
                <span className="text-sm font-medium text-emerald-700">
                  / 5 ({analysis.overall.satisfiedPct?.toFixed(1) ?? '—'}%)
                </span>
              </p>
              <p className="text-[11px] text-emerald-800 font-mono-num">
                Chưa HL (1–2): {analysis.overall.dissatisfiedPct?.toFixed(1) ?? '—'}%
              </p>
            </div>
            <div className="rounded-xl border border-sky-200 bg-sky-50/40 px-4 py-3.5 space-y-1">
              <p className="text-[11px] font-semibold uppercase tracking-wide text-sky-800">
                Tỷ lệ "Có" (Có / Không)
              </p>
              <p className="font-mono-num text-xl font-bold text-sky-900">
                {analysis.overall.yesPct !== null ? `${analysis.overall.yesPct.toFixed(1)}%` : '—'}
              </p>
              <p className="text-[11px] text-sky-800 font-mono-num">
                {analysis.yesNoQuestions.length} câu hỏi Có/Không
              </p>
            </div>
            <div className="rounded-xl border border-amber-200 bg-amber-50/40 px-4 py-3.5 space-y-1">
              <p className="text-[11px] font-semibold uppercase tracking-wide text-amber-800">
                Cảnh báo / Góp ý mở
              </p>
              <p className="font-mono-num text-xl font-bold text-amber-900">
                {analysis.overall.alertItems.length}{' '}
                <span className="text-sm font-medium text-slate-500">
                  / {analysis.filteredCommentCount} góp ý
                </span>
              </p>
              <p className="text-[11px] text-amber-900 font-mono-num">
                Đã lọc bỏ {analysis.droppedNoiseCommentCount} ô cụt/nhiễu
              </p>
            </div>
          </section>

          {/* Batch AI Commentary Bar + Export Actions */}
          <section className="rounded-xl border border-slate-200 bg-white p-4 space-y-3">
            <div className="flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between">
              <div className="flex-1 min-w-0">
                <input
                  type="text"
                  value={extraGuidance}
                  onChange={(e) => setExtraGuidance(e.target.value)}
                  placeholder="Ghi chú thêm cho AI khi viết nhận xét từng Khoa / Phòng ban (không bắt buộc)..."
                  className="w-full rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 text-xs text-slate-900 focus:border-[var(--theme-primary)] focus:bg-white focus:outline-none"
                />
              </div>
              <div className="flex flex-wrap items-center gap-2 shrink-0">
                <button
                  type="button"
                  disabled={isRunningAi}
                  onClick={handleSaveReport}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-semibold text-slate-800 hover:bg-slate-50 disabled:opacity-60 whitespace-nowrap shrink-0"
                >
                  <Save className="h-3.5 w-3.5" />
                  <span>Lưu Lịch sử</span>
                </button>
                <button
                  type="button"
                  onClick={() =>
                    void exportSurveyToExcel({
                      surveyTitle,
                      analysis,
                      commentaries,
                    })
                  }
                  className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs font-semibold text-emerald-800 hover:bg-emerald-100 whitespace-nowrap shrink-0"
                >
                  <FileSpreadsheet className="h-3.5 w-3.5" />
                  <span>Xuất Excel tổng</span>
                </button>
                <button
                  type="button"
                  onClick={() =>
                    void exportSurveyCombinedWord({
                      surveyTitle,
                      analysis,
                      commentaries,
                    })
                  }
                  className="inline-flex items-center gap-1.5 rounded-lg border border-indigo-200 bg-indigo-50 px-3 py-2 text-xs font-semibold text-indigo-900 hover:bg-indigo-100 whitespace-nowrap shrink-0"
                >
                  <FileText className="h-3.5 w-3.5" />
                  <span>Word tổng hợp</span>
                </button>
                {pendingAiUnits.length > 0 && pendingAiUnits.length < allAiUnits.length && (
                  <button
                    type="button"
                    disabled={isRunningAi}
                    onClick={handleRunPendingUnits}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-amber-300 bg-amber-50 px-3.5 py-2 text-xs font-semibold text-amber-900 hover:bg-amber-100 disabled:opacity-60 whitespace-nowrap shrink-0"
                    title="Chỉ viết nhận xét AI cho các đơn vị chưa có kết quả, giữ nguyên các đơn vị đã xong"
                  >
                    <Sparkles className="h-3.5 w-3.5 text-amber-700" />
                    <span>Viết tiếp còn thiếu ({pendingAiUnits.length})</span>
                  </button>
                )}
                <button
                  type="button"
                  disabled={isRunningAi}
                  onClick={handleRunAllUnits}
                  className="inline-flex items-center gap-1.5 rounded-lg bg-[var(--theme-primary)] px-4 py-2 text-xs font-semibold text-white hover:bg-[var(--theme-primary-hover)] disabled:opacity-60 whitespace-nowrap shrink-0"
                >
                  {isRunningAi ? (
                    <Loader2 className="h-3.5 w-3.5 animate-spin" />
                  ) : (
                    <Sparkles className="h-3.5 w-3.5" />
                  )}
                  <span>Viết nhận xét AI (Trường + Khoa + Phòng)</span>
                </button>
              </div>
            </div>

            {savedNotice && (
              <p className="text-xs font-medium text-emerald-700">{savedNotice}</p>
            )}
            {aiError && (
              <p className="rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-xs text-amber-900">
                {aiError}
              </p>
            )}

            {/* Live AI Batch Progress Bar + Pause/Resume/Stop */}
            {isRunningAi && aiTotalCount > 0 && (() => {
              const pct = Math.round((aiDoneCount / aiTotalCount) * 100);
              return (
                <div className="space-y-2 rounded-lg border border-slate-200 bg-slate-50 p-3">
                  <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                    <span className="font-semibold text-slate-900">
                      {aiProgressText || 'Đang xử lý nhận xét từng đơn vị...'}
                    </span>
                    <div className="flex items-center gap-2 shrink-0">
                      <span className="font-mono-num text-slate-600">
                        {aiDoneCount}/{aiTotalCount} · {pct}%
                      </span>
                      {aiControl === 'paused' ? (
                        <button
                          type="button"
                          onClick={() => {
                            pauseRef.current = false;
                            pauseResolverRef.current?.('resume');
                            pauseResolverRef.current = null;
                          }}
                          className="inline-flex items-center gap-1 rounded bg-[var(--theme-primary)] px-2.5 py-1 text-[11px] font-semibold text-white"
                        >
                          <Play className="h-3 w-3" /> Tiếp tục
                        </button>
                      ) : (
                        <button
                          type="button"
                          disabled={aiControl === 'pausing'}
                          onClick={() => {
                            pauseRef.current = true;
                            setAiControl('pausing');
                          }}
                          className="inline-flex items-center gap-1 rounded border border-slate-300 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-800"
                        >
                          <Pause className="h-3 w-3 text-amber-700" />
                          {aiControl === 'pausing' ? 'Chờ lưu...' : 'Tạm dừng'}
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={() => {
                          stopRef.current = true;
                          pauseRef.current = false;
                          pauseResolverRef.current?.('stop');
                          pauseResolverRef.current = null;
                        }}
                        className="inline-flex items-center gap-1 rounded border border-rose-200 bg-white px-2.5 py-1 text-[11px] font-medium text-rose-700"
                      >
                        <Square className="h-2.5 w-2.5" /> Ngưng
                      </button>
                    </div>
                  </div>
                  <div className="h-2 w-full overflow-hidden rounded-full bg-slate-200">
                    <div
                      className={`h-full rounded-full transition-all duration-300 ${
                        aiControl === 'paused' || aiControl === 'pausing'
                          ? 'bg-amber-600'
                          : 'bg-[var(--theme-primary)]'
                      }`}
                      style={{ width: `${Math.max(pct, 4)}%` }}
                    />
                  </div>
                </div>
              );
            })()}
          </section>

          {/* Sub-view Switcher */}
          <div className="flex flex-wrap items-center gap-1.5 border-b border-slate-200 pb-2">
            {(
              [
                { id: 'questions', label: `Câu hỏi (${analysis.likertQuestions.length + analysis.yesNoQuestions.length})` },
                { id: 'faculty', label: `Theo Khoa (${analysis.byFaculty.length})` },
                { id: 'cohort', label: `Theo Khóa học (${analysis.byCohort.length})` },
                { id: 'department', label: `Theo Phòng ban (${analysis.byDepartment.length})` },
                { id: 'comments', label: `Góp ý mở (${analysis.filteredCommentCount})` },
              ] as const
            ).map((t) => (
              <button
                key={t.id}
                type="button"
                onClick={() => setSubTab(t.id)}
                className={`rounded-lg px-3.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                  subTab === t.id
                    ? 'bg-[var(--theme-primary)] text-white'
                    : 'bg-white border border-slate-200 text-slate-700 hover:bg-slate-50'
                }`}
              >
                {t.label}
              </button>
            ))}
          </div>

          {/* Sub-view 1: Detailed Questions (1-5 + Yes/No) */}
          {subTab === 'questions' && (
            <div className="space-y-4">
              {commentaries['overall:all'] && (
                <div className="rounded-xl border border-indigo-200 bg-indigo-50/40 p-4 space-y-2 text-xs">
                  <p className="font-semibold text-indigo-950">Nhận xét tổng quan toàn Trường</p>
                  <p className="text-slate-800 leading-relaxed">{commentaries['overall:all'].summary}</p>
                  {commentaries['overall:all'].recommendations.length > 0 && (
                    <ul className="list-disc pl-5 text-slate-700 space-y-0.5">
                      {commentaries['overall:all'].recommendations.map((rec, i) => (
                        <li key={i}>{rec}</li>
                      ))}
                    </ul>
                  )}
                </div>
              )}

              {analysis.likertQuestions.length > 0 && (
                <section className="overflow-hidden rounded-xl border border-slate-200 bg-white">
                  <div className="border-b border-slate-100 px-4 py-2.5 text-xs font-semibold text-slate-900">
                    Câu hỏi thang điểm 1–5 ({analysis.likertQuestions.length} câu)
                  </div>
                  <HorizontalScrollFrame>
                    <table className="w-full border-collapse text-xs">
                      <thead className="bg-slate-50 text-[11px] font-semibold text-slate-600">
                        <tr className="border-b border-slate-200">
                          <th className="px-4 py-2 text-left">Nội dung câu hỏi</th>
                          <th className="px-2 py-2 text-left whitespace-nowrap">Phòng ban</th>
                          <th className="px-2 py-2 text-right whitespace-nowrap">SL</th>
                          <th className="px-2 py-2 text-right whitespace-nowrap">ĐTB (/5)</th>
                          <th className="px-2 py-2 text-right whitespace-nowrap">HL (4-5)</th>
                          <th className="px-3 py-2 text-left whitespace-nowrap min-w-[160px]">Phân bố (1–2 · 3 · 4–5)</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {analysis.likertQuestions.map((q) => {
                          const total = Math.max(q.responseCount, 1);
                          const pLow = ((q.distribution[0] + q.distribution[1]) / total) * 100;
                          const pMid = (q.distribution[2] / total) * 100;
                          const pHigh = ((q.distribution[3] + q.distribution[4]) / total) * 100;
                          return (
                            <tr key={q.colIndex} className="hover:bg-slate-50/60">
                              <td className="px-4 py-2.5 font-medium text-slate-900 max-w-md">
                                {q.header}
                                {q.isAlert && (
                                  <span className="ml-1.5 text-[10px] font-semibold text-amber-800">
                                    · {q.alertReason}
                                  </span>
                                )}
                              </td>
                              <td className="px-2 py-2.5 text-[11px] text-slate-600 whitespace-nowrap">
                                {q.department}
                              </td>
                              <td className="px-2 py-2.5 text-right font-mono-num">{q.responseCount}</td>
                              <td
                                className={`px-2 py-2.5 text-right font-mono-num font-semibold ${
                                  q.isAlert ? 'text-amber-800 bg-amber-50' : 'text-slate-900'
                                }`}
                              >
                                {q.mean?.toFixed(2)}
                              </td>
                              <td className="px-2 py-2.5 text-right font-mono-num text-emerald-800">
                                {q.satisfiedPct?.toFixed(1)}%
                              </td>
                              <td className="px-3 py-2.5">
                                <div
                                  className="flex h-2.5 w-full overflow-hidden rounded-full bg-slate-100"
                                  title={`1–2: ${pLow.toFixed(1)}% · 3: ${pMid.toFixed(1)}% · 4–5: ${pHigh.toFixed(1)}%`}
                                >
                                  <div className="bg-rose-500 h-full" style={{ width: `${pLow}%` }} />
                                  <div className="bg-slate-300 h-full" style={{ width: `${pMid}%` }} />
                                  <div className="bg-emerald-600 h-full" style={{ width: `${pHigh}%` }} />
                                </div>
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </HorizontalScrollFrame>
                </section>
              )}

              {analysis.yesNoQuestions.length > 0 && (
                <section className="overflow-hidden rounded-xl border border-slate-200 bg-white">
                  <div className="border-b border-slate-100 px-4 py-2.5 text-xs font-semibold text-slate-900">
                    Câu hỏi Có / Không ({analysis.yesNoQuestions.length} câu)
                  </div>
                  <HorizontalScrollFrame>
                    <table className="w-full border-collapse text-xs">
                      <thead className="bg-slate-50 text-[11px] font-semibold text-slate-600">
                        <tr className="border-b border-slate-200">
                          <th className="px-4 py-2 text-left">Nội dung câu hỏi</th>
                          <th className="px-2 py-2 text-left whitespace-nowrap">Phòng ban</th>
                          <th className="px-2 py-2 text-right whitespace-nowrap">SL</th>
                          <th className="px-2 py-2 text-right whitespace-nowrap">Có (%)</th>
                          <th className="px-2 py-2 text-right whitespace-nowrap">Không (%)</th>
                          <th className="px-3 py-2 text-left whitespace-nowrap min-w-[160px]">Tỷ lệ</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {analysis.yesNoQuestions.map((q) => (
                          <tr key={q.colIndex} className="hover:bg-slate-50/60">
                            <td className="px-4 py-2.5 font-medium text-slate-900 max-w-md">
                              {q.header}
                            </td>
                            <td className="px-2 py-2.5 text-[11px] text-slate-600 whitespace-nowrap">
                              {q.department}
                            </td>
                            <td className="px-2 py-2.5 text-right font-mono-num">{q.responseCount}</td>
                            <td className="px-2 py-2.5 text-right font-mono-num text-emerald-800 whitespace-nowrap">
                              {q.yesCount} ({q.yesPct?.toFixed(1)}%)
                            </td>
                            <td
                              className={`px-2 py-2.5 text-right font-mono-num whitespace-nowrap ${
                                q.isAlert ? 'bg-amber-50 font-semibold text-amber-800' : 'text-slate-700'
                              }`}
                            >
                              {q.noCount} ({q.noPct?.toFixed(1)}%)
                            </td>
                            <td className="px-3 py-2.5">
                              <div className="flex h-2.5 w-full overflow-hidden rounded-full bg-slate-100">
                                <div className="bg-emerald-600 h-full" style={{ width: `${pctBarWidth(q.yesPct)}%` }} />
                                <div className="bg-amber-500 h-full" style={{ width: `${pctBarWidth(q.noPct)}%` }} />
                              </div>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </HorizontalScrollFrame>
                </section>
              )}
            </div>
          )}

          {/* Sub-view 2 & 4: Per-Faculty or Per-Department cards with single Word download */}
          {(subTab === 'faculty' || subTab === 'department') && (
            <div className="space-y-3">
              {(subTab === 'faculty' ? analysis.byFaculty : analysis.byDepartment).length === 0 ? (
                <div className="rounded-xl border border-slate-200 bg-white p-8 text-center text-xs text-slate-500">
                  Không tìm thấy dữ liệu phân nhóm theo {subTab === 'faculty' ? 'Khoa' : 'Phòng ban'}.
                </div>
              ) : (
                (subTab === 'faculty' ? analysis.byFaculty : analysis.byDepartment).map((grp) => {
                  const key = getUnitKey(grp);
                  const comm = commentaries[key];
                  return (
                    <div key={key} className="rounded-xl border border-slate-200 bg-white p-4 space-y-3">
                      <div className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
                        <div className="space-y-0.5 min-w-0">
                          <h3 className="text-sm font-bold text-slate-900">{grp.name}</h3>
                          <p className="text-[11px] text-slate-600 font-mono-num">
                            {grp.responseCount} phiếu
                            {grp.likertMean !== null && ` · ĐTB ${grp.likertMean.toFixed(2)}/5`}
                            {grp.satisfiedPct !== null && ` · Hài lòng ${grp.satisfiedPct.toFixed(1)}%`}
                            {grp.yesPct !== null && ` · Có ${grp.yesPct.toFixed(1)}%`}
                            {` · ${grp.alertItems.length} cảnh báo · ${grp.openComments.length} góp ý mở`}
                          </p>
                        </div>
                        <div className="flex flex-wrap items-center gap-2 shrink-0">
                          <button
                            type="button"
                            disabled={isRunningAi}
                            onClick={() => void runBatchCommentary([grp])}
                            className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] font-semibold text-slate-700 hover:bg-slate-50 whitespace-nowrap"
                          >
                            <Sparkles className="h-3 w-3 text-[var(--theme-primary)]" />
                            <span>{comm ? 'Viết lại nhận xét' : 'Nhận xét AI'}</span>
                          </button>
                          <button
                            type="button"
                            onClick={() =>
                              void exportSurveySingleUnitWord({
                                surveyTitle,
                                group: grp,
                                commentary: comm,
                                overallMean: analysis.overall.likertMean,
                                overallSat: analysis.overall.satisfiedPct,
                              })
                            }
                            className="inline-flex items-center gap-1 rounded-lg border border-indigo-200 bg-indigo-50 px-2.5 py-1.5 text-[11px] font-semibold text-indigo-900 hover:bg-indigo-100 whitespace-nowrap"
                          >
                            <Download className="h-3 w-3" />
                            <span>Tải Word riêng</span>
                          </button>
                        </div>
                      </div>

                      {grp.alertItems.length > 0 && (
                        <div className="flex items-start gap-2 rounded-lg border border-amber-200 bg-amber-50/70 px-3 py-2 text-[11px] text-amber-950">
                          <AlertTriangle className="mt-0.5 h-3.5 w-3.5 text-amber-700 shrink-0" />
                          <span>
                            Tiêu chí cần lưu ý:{' '}
                            {grp.alertItems.slice(0, 4).map((a) => `${a.header} (${a.scoreLabel})`).join(' · ')}
                          </span>
                        </div>
                      )}

                      {comm && (
                        <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-3 space-y-2 text-xs">
                          <div className="flex items-center gap-1.5 text-[11px] font-semibold text-emerald-800">
                            <CheckCircle2 className="h-3.5 w-3.5" />
                            <span>Nhận xét đã sẵn sàng đưa vào file Word</span>
                          </div>
                          <p className="text-slate-800 leading-relaxed">{comm.summary}</p>
                          {comm.commentThemes.length > 0 && (
                            <div>
                              <p className="text-[11px] font-semibold text-slate-700">Chủ đề góp ý mở:</p>
                              <ul className="list-disc pl-5 text-slate-700 space-y-0.5">
                                {comm.commentThemes.map((th, i) => (
                                  <li key={i}>{th}</li>
                                ))}
                              </ul>
                            </div>
                          )}
                          {comm.recommendations.length > 0 && (
                            <div>
                              <p className="text-[11px] font-semibold text-slate-700">Kiến nghị đề xuất:</p>
                              <ul className="list-disc pl-5 text-slate-700 space-y-0.5">
                                {comm.recommendations.map((rc, i) => (
                                  <li key={i}>{rc}</li>
                                ))}
                              </ul>
                            </div>
                          )}
                        </div>
                      )}
                    </div>
                  );
                })
              )}
            </div>
          )}

          {/* Sub-view 3: Cohort comparison */}
          {subTab === 'cohort' && (
            <section className="overflow-hidden rounded-xl border border-slate-200 bg-white">
              {analysis.byCohort.length === 0 ? (
                <div className="p-8 text-center text-xs text-slate-500">
                  File khảo sát chưa có cột Khóa học / Niên khóa riêng.
                </div>
              ) : (
                <HorizontalScrollFrame>
                  <table className="w-full border-collapse text-xs">
                    <thead className="bg-slate-50 text-[11px] font-semibold text-slate-600">
                      <tr className="border-b border-slate-200">
                        <th className="px-4 py-2.5 text-left">Khóa học</th>
                        <th className="px-3 py-2.5 text-right">Số phiếu</th>
                        <th className="px-3 py-2.5 text-right">ĐTB (/5)</th>
                        <th className="px-3 py-2.5 text-right">% Hài lòng</th>
                        <th className="px-3 py-2.5 text-right">% Có</th>
                        <th className="px-3 py-2.5 text-right">Cảnh báo</th>
                        <th className="px-3 py-2.5 text-right">Tải Word</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {analysis.byCohort.map((c) => (
                        <tr key={c.name} className="hover:bg-slate-50/70">
                          <td className="px-4 py-2.5 font-semibold text-slate-900">{c.name}</td>
                          <td className="px-3 py-2.5 text-right font-mono-num">{c.responseCount}</td>
                          <td className="px-3 py-2.5 text-right font-mono-num">
                            {c.likertMean?.toFixed(2) ?? '—'}
                          </td>
                          <td className="px-3 py-2.5 text-right font-mono-num text-emerald-800">
                            {c.satisfiedPct !== null ? `${c.satisfiedPct.toFixed(1)}%` : '—'}
                          </td>
                          <td className="px-3 py-2.5 text-right font-mono-num">
                            {c.yesPct !== null ? `${c.yesPct.toFixed(1)}%` : '—'}
                          </td>
                          <td className="px-3 py-2.5 text-right font-mono-num">
                            {c.alertItems.length}
                          </td>
                          <td className="px-3 py-2.5 text-right">
                            <button
                              type="button"
                              onClick={() =>
                                void exportSurveySingleUnitWord({
                                  surveyTitle,
                                  group: c,
                                  commentary: commentaries[getUnitKey(c)],
                                  overallMean: analysis.overall.likertMean,
                                  overallSat: analysis.overall.satisfiedPct,
                                })
                              }
                              className="inline-flex items-center gap-1 rounded border border-indigo-200 bg-indigo-50 px-2 py-1 text-[11px] font-semibold text-indigo-900 hover:bg-indigo-100"
                            >
                              <Download className="h-3 w-3" /> Word
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </HorizontalScrollFrame>
              )}
            </section>
          )}

          {/* Sub-view 5: Filtered Open Comments */}
          {subTab === 'comments' && (
            <section className="overflow-hidden rounded-xl border border-slate-200 bg-white">
              <div className="flex flex-col gap-2 border-b border-slate-100 px-4 py-3 sm:flex-row sm:items-center sm:justify-between">
                <div className="flex items-center gap-2 text-xs font-semibold text-slate-900">
                  <MessageSquareText className="h-4 w-4 text-slate-500" />
                  <span>Góp ý tự luận có nội dung ({visibleComments.length})</span>
                </div>
                <div className="relative w-full sm:w-64">
                  <Search className="pointer-events-none absolute left-2.5 top-2 h-3.5 w-3.5 text-slate-400" />
                  <input
                    type="text"
                    value={commentSearch}
                    onChange={(e) => setCommentSearch(e.target.value)}
                    placeholder="Lọc theo từ khóa, Khoa, Khóa..."
                    className="w-full rounded-lg border border-slate-200 bg-slate-50 py-1.5 pl-8 pr-3 text-xs focus:border-[var(--theme-primary)] focus:bg-white focus:outline-none"
                  />
                </div>
              </div>
              {visibleComments.length === 0 ? (
                <div className="p-8 text-center text-xs text-slate-500">
                  Chưa có góp ý tự luận phù hợp.
                </div>
              ) : (
                <div className="max-h-[420px] overflow-y-auto divide-y divide-slate-100">
                  {visibleComments.slice(0, 200).map((cm, idx) => (
                    <div key={idx} className="px-4 py-2.5 space-y-1 text-xs">
                      <p className="text-[11px] text-slate-500">
                        <span className="font-semibold text-slate-800">{cm.faculty}</span> · {cm.cohort} · {cm.department}
                      </p>
                      <p className="text-slate-900 leading-relaxed">{cm.text}</p>
                    </div>
                  ))}
                </div>
              )}
            </section>
          )}
        </>
      )}
    </div>
  );
};
