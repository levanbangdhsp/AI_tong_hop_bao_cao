import React, { useCallback, useEffect, useRef, useState } from 'react';
import { onAuthStateChanged, type User } from 'firebase/auth';
import { ArrowLeft, Cloud, Home, LifeBuoy, Loader2, LogIn, Menu, Palette, RefreshCw } from 'lucide-react';
import { AccessGateScreen } from './components/AccessGateScreen';
import { AccessManagementView } from './components/AccessManagementView';
import { CustomReportPresetModal } from './components/CustomReportPresetModal';
import { HistorySidebar } from './components/HistorySidebar';
import { HomeLaunchpad } from './components/HomeLaunchpad';
import { LifecycleReportView } from './components/LifecycleReportView';
import { MasterVaultView } from './components/MasterVaultView';
import { ReportBuilderForm } from './components/ReportBuilderForm';
import { ReconciliationView } from './components/ReconciliationView';
import { SchoolSubmissionsView } from './components/SchoolSubmissionsView';
import { SubmitToSchoolModal } from './components/SubmitToSchoolModal';
import { SupportCenterModal } from './components/SupportCenterModal';
import { SurveyReportView } from './components/SurveyReportView';
import type {
  AccessLogRecord,
  AccessUserRecord,
  CustomReportPreset,
  MasterDatasetRecord,
  MasterDomain,
  NarrativeReportDocument,
  PreapprovedEmailRecord,
  ReportRecord,
  ReportRow,
  ReportSheetData,
  ReportSourceMeta,
  ReportType,
  SavedReportTemplate,
  SheetBatchProgressItem,
  SubmissionStatus,
  SubmittedReportRecord,
  SupportTicketCategory,
  SupportTicketPriority,
  SupportTicketRecord,
  SupportTicketStatus,
  SynthesisControlState,
  SynthesisNarrativeStepStatus,
  SynthesizeRequestMeta,
  SynthesizeResponse,
  ThemeId,
} from './types/report';
import {
  THEME_OPTIONS,
  exportBackupJson,
  getStorageUsageInfo,
  loadCustomPresetsFromStorage,
  loadMasterVaultFromStorage,
  loadReportsFromStorage,
  loadSavedTemplatesFromStorage,
  loadThemeFromStorage,
  parseImportedBackupJson,
  saveThemeToStorage,
  sheetMatchesDomainsOrText,
  splitTableIntoDomainDatasets,
  type StorageUsageInfo,
} from './utils/storage';
import {
  hydrateWorkspaceFromLargeStorage,
  measureLargeStorageUsage,
  saveWorkspaceBucketToLargeStorage,
} from './utils/largeStorage';
import {
  cloneTemplateFileForReport,
  deleteLibraryTemplateBinary,
  deleteTemplateFileForReport,
  exportAllLibraryTemplates,
  exportAllStoredTemplates,
  importLibraryTemplates,
  importStoredTemplates,
  loadTemplateFileForReport,
  saveLibraryTemplateBinary,
  saveTemplateFileForReport,
} from './utils/templateStore';
import {
  parseJsonApiResponse,
  throwFriendlyFetchError,
  warmUpSession,
} from './utils/apiSession';
import {
  auth,
  signInWithGoogleAccount,
  signOutGoogleAccount,
} from './firebase';
import {
  deleteCloudCustomPreset,
  deleteCloudReport,
  deleteCloudSavedTemplate,
  deleteCloudVaultItem,
  getLastCloudSyncTimestamp,
  syncWorkspaceWithCloud,
  type CloudSyncResult,
  updateCloudUserTheme,
  upsertCloudCustomPreset,
  upsertCloudReport,
  upsertCloudSavedTemplate,
  upsertCloudTemplate,
  upsertCloudVaultItem,
} from './utils/cloudSync';
import {
  checkIsSchoolAdmin,
  getSubmissionForLocalReport,
  listSubmittedReports,
  reviewSubmittedReport,
  submitReportToSchool,
  withdrawSubmittedReport,
} from './utils/schoolSubmissions';
import {
  createSupportTicket,
  deleteSupportTicket,
  listSupportTickets,
  replySupportTicket,
} from './utils/supportTickets';
import {
  addPreapprovedEmails,
  approveAccessUser,
  clearVerifiedAccessCache,
  deleteAccessUser,
  deletePreapprovedEmail,
  ensureAndCheckAccessUser,
  isOfflineOrNetworkError,
  isPrimaryAdminEmail,
  isQuotaExceededError,
  listAccessLogsPage,
  listAccessUsers,
  listPreapprovedEmails,
  loadVerifiedAccessCache,
  lockAccessUser,
  recordUserLogout,
  saveVerifiedAccessCache,
  unlockAccessUser,
  updateAccessUserUnit,
  updatePendingRequestInfo,
  type BatchPreapproveItemInput,
} from './utils/accessControl';
import type { QueryDocumentSnapshot } from 'firebase/firestore';

function nextAcademicYear(year: string): string {
  const match = year.match(/^(\d{4})-(\d{4})$/);
  if (!match) return year;
  const y1 = Number(match[1]) + 1;
  const y2 = Number(match[2]) + 1;
  return `${y1}-${y2}`;
}

interface PrepareSessionResult {
  sourceBundleId: string;
  expiresAt: number;
  sourcesMeta: ReportSourceMeta[];
  warnings: string[];
  hasUnstructuredSources: boolean;
  structuredTableCount: number;
  hasTemplate: boolean;
}

async function prepareSynthesisSession(formData: FormData): Promise<PrepareSessionResult> {
  await warmUpSession(true);
  const res = await fetch('/api/synthesis-session/prepare', {
    method: 'POST',
    body: formData,
    credentials: 'same-origin',
    redirect: 'manual',
  });
  return parseJsonApiResponse<PrepareSessionResult>(res);
}

function releaseSynthesisSession(bundleId?: string): void {
  if (!bundleId) return;
  void fetch(`/api/synthesis-session/${encodeURIComponent(bundleId)}`, {
    method: 'DELETE',
    credentials: 'same-origin',
  }).catch(() => {});
}

function sleepWithSignal(ms: number, signal?: AbortSignal): Promise<boolean> {
  if (signal?.aborted) return Promise.resolve(false);
  return new Promise((resolve) => {
    const timer = window.setTimeout(() => {
      signal?.removeEventListener('abort', onAbort);
      resolve(true);
    }, ms);
    const onAbort = () => {
      window.clearTimeout(timer);
      resolve(false);
    };
    signal?.addEventListener('abort', onAbort, { once: true });
  });
}

function isSynthesisAbortError(err: unknown): boolean {
  return (
    err instanceof Error &&
    (err.name === 'AbortError' || err.message === '__SYNTHESIS_CANCELLED__')
  );
}

async function runAsyncSynthesis(
  formData: FormData,
  signal?: AbortSignal
): Promise<SynthesizeResponse> {
  await warmUpSession(true);
  if (signal?.aborted) throw new Error('__SYNTHESIS_CANCELLED__');

  const postStart = () =>
    fetch('/api/synthesize?async=1', {
      method: 'POST',
      body: formData,
      credentials: 'same-origin',
      redirect: 'manual',
      signal,
    });

  let startResponse: Response;
  try {
    startResponse = await postStart();
    if (startResponse.type === 'opaqueredirect' || startResponse.status === 0) {
      const recovered = await warmUpSession(true);
      if (recovered && !signal?.aborted) {
        startResponse = await postStart();
      }
    }
  } catch (err) {
    if (isSynthesisAbortError(err) || signal?.aborted) {
      throw new Error('__SYNTHESIS_CANCELLED__');
    }
    throwFriendlyFetchError(err);
  }

  const startData = await parseJsonApiResponse<
    Partial<SynthesizeResponse> & { jobId?: string; status?: string }
  >(startResponse);

  if (Array.isArray(startData.columns) && Array.isArray(startData.rows)) {
    return startData as SynthesizeResponse;
  }

  if (!startData.jobId) {
    throw new Error('Máy chủ không khởi tạo được phiên tổng hợp dữ liệu. Vui lòng thử lại.');
  }

  const maxPolls = 220; // up to ~7.3 minutes
  for (let i = 0; i < maxPolls; i++) {
    const keepGoing = await sleepWithSignal(2000, signal);
    if (!keepGoing) throw new Error('__SYNTHESIS_CANCELLED__');

    let pollResponse: Response;
    try {
      pollResponse = await fetch(`/api/synthesize-status/${encodeURIComponent(startData.jobId)}`, {
        method: 'GET',
        credentials: 'same-origin',
        redirect: 'follow',
        cache: 'no-store',
        signal,
      });
    } catch (err) {
      if (isSynthesisAbortError(err) || signal?.aborted) {
        throw new Error('__SYNTHESIS_CANCELLED__');
      }
      throwFriendlyFetchError(err);
    }

    const pollData = await parseJsonApiResponse<{
      status?: 'pending' | 'done' | 'error';
      result?: SynthesizeResponse;
      error?: string;
    }>(pollResponse);

    if (pollData.status === 'done' && pollData.result) {
      return pollData.result;
    }
    if (pollData.status === 'error') {
      throw new Error(pollData.error || 'Lỗi tổng hợp báo cáo trên máy chủ.');
    }
  }

  throw new Error(
    'Quá thời gian xử lý tổng hợp. Cô/Thầy vui lòng thử lại hoặc chia nhỏ số lượng tệp nguồn.'
  );
}

async function runAsyncNarrativeGeneration(
  payload: Record<string, unknown>,
  signal?: AbortSignal
): Promise<NarrativeReportDocument> {
  await warmUpSession(true);
  if (signal?.aborted) throw new Error('__SYNTHESIS_CANCELLED__');

  const postStart = () =>
    fetch('/api/generate-narrative-report?async=1', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
      credentials: 'same-origin',
      redirect: 'manual',
      signal,
    });

  let startResponse: Response;
  try {
    startResponse = await postStart();
    if (startResponse.type === 'opaqueredirect' || startResponse.status === 0) {
      const recovered = await warmUpSession(true);
      if (recovered && !signal?.aborted) {
        startResponse = await postStart();
      }
    }
  } catch (err) {
    if (isSynthesisAbortError(err) || signal?.aborted) {
      throw new Error('__SYNTHESIS_CANCELLED__');
    }
    throwFriendlyFetchError(err);
  }

  const startData = await parseJsonApiResponse<{
    jobId?: string;
    status?: string;
    narrativeReport?: NarrativeReportDocument;
    error?: string;
  }>(startResponse);

  if (startData.narrativeReport) {
    return startData.narrativeReport;
  }

  if (!startData.jobId) {
    throw new Error('Máy chủ không khởi tạo được phiên soạn thảo Báo cáo Tổng kết.');
  }

  const maxPolls = 150;
  for (let i = 0; i < maxPolls; i++) {
    const keepGoing = await sleepWithSignal(2000, signal);
    if (!keepGoing) throw new Error('__SYNTHESIS_CANCELLED__');

    let pollResponse: Response;
    try {
      pollResponse = await fetch(`/api/narrative-status/${encodeURIComponent(startData.jobId)}`, {
        method: 'GET',
        credentials: 'same-origin',
        redirect: 'follow',
        cache: 'no-store',
        signal,
      });
    } catch (err) {
      if (isSynthesisAbortError(err) || signal?.aborted) {
        throw new Error('__SYNTHESIS_CANCELLED__');
      }
      throwFriendlyFetchError(err);
    }

    const pollData = await parseJsonApiResponse<{
      status?: 'pending' | 'done' | 'error';
      result?: { narrativeReport?: NarrativeReportDocument };
      error?: string;
    }>(pollResponse);

    if (pollData.status === 'done' && pollData.result?.narrativeReport) {
      return pollData.result.narrativeReport;
    }
    if (pollData.status === 'error') {
      throw new Error(pollData.error || 'Lỗi khi soạn thảo Báo cáo Tổng kết trên máy chủ.');
    }
  }

  throw new Error('Quá thời gian xử lý soạn thảo Báo cáo Tổng kết. Thầy vui lòng thử lại.');
}

export default function App() {
  const [reports, setReports] = useState<ReportRecord[]>(() => loadReportsFromStorage());
  const [masterVault, setMasterVault] = useState<MasterDatasetRecord[]>(() =>
    loadMasterVaultFromStorage()
  );
  const [savedTemplates, setSavedTemplates] = useState<SavedReportTemplate[]>(() =>
    loadSavedTemplatesFromStorage()
  );
  const [customPresets, setCustomPresets] = useState<CustomReportPreset[]>(() =>
    loadCustomPresetsFromStorage()
  );
  const [isPresetModalOpen, setIsPresetModalOpen] = useState(false);
  const [editingPreset, setEditingPreset] = useState<CustomReportPreset | null>(null);
  const [theme, setTheme] = useState<ThemeId>(() => loadThemeFromStorage());

  const [activeReportId, setActiveReportId] = useState<string | null>(null);
  const [mode, setMode] = useState<
    'home' | 'create' | 'view' | 'vault' | 'lifecycle' | 'survey' | 'submissions' | 'accounts'
  >('home');
  const [navHistoryTick, setNavHistoryTick] = useState(0);
  const navHistoryRef = useRef<
    Array<{
      mode: 'home' | 'create' | 'view' | 'vault' | 'lifecycle' | 'survey' | 'submissions' | 'accounts';
      reportId: string | null;
    }>
  >([]);
  const prevNavRef = useRef<{
    mode: 'home' | 'create' | 'view' | 'vault' | 'lifecycle' | 'survey' | 'submissions' | 'accounts';
    reportId: string | null;
  }>({ mode: 'home', reportId: null });
  const isNavigatingBackRef = useRef(false);
  const [preselectedLibraryTemplateId, setPreselectedLibraryTemplateId] = useState<string | null>(
    null
  );

  const [isSidebarMobileOpen, setIsSidebarMobileOpen] = useState(false);
  const [isSynthesizing, setIsSynthesizing] = useState(false);
  const [isAppendingSources, setIsAppendingSources] = useState(false);
  const [isGeneratingNarrative, setIsGeneratingNarrative] = useState(false);
  const [isResumingPending, setIsResumingPending] = useState(false);
  const [synthesisProgress, setSynthesisProgress] = useState<string | null>(null);
  const [batchProgress, setBatchProgress] = useState<SheetBatchProgressItem[]>([]);
  const [controlState, setControlState] = useState<SynthesisControlState>('idle');
  const [narrativeStepStatus, setNarrativeStepStatus] =
    useState<SynthesisNarrativeStepStatus>('none');
  const [builderStoppedNotice, setBuilderStoppedNotice] = useState<{
    reportId?: string;
    savedCount: number;
    totalPlanned: number;
    message: string;
  } | null>(null);
  const [synthesisError, setSynthesisError] = useState<string | null>(null);
  const [lastWarnings, setLastWarnings] = useState<string[] | undefined>(undefined);
  const [backupNotice, setBackupNotice] = useState<string | null>(null);
  const [storageWarning, setStorageWarning] = useState<string | null>(null);
  const [storageUsage, setStorageUsage] = useState<StorageUsageInfo>(() =>
    getStorageUsageInfo()
  );
  const [completionEvent, setCompletionEvent] = useState<{
    reportId: string;
    hasNarrative: boolean;
    completedAt: number;
  } | null>(null);
  const [builderPrefill, setBuilderPrefill] = useState<{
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
  } | null>(null);

  // Firebase Auth & Cloud Sync state
  const [cloudUser, setCloudUser] = useState<User | null>(null);
  const [authReady, setAuthReady] = useState(false);
  const [isCloudSyncing, setIsCloudSyncing] = useState(false);
  const [lastCloudSyncAt, setLastCloudSyncAt] = useState<string | null>(null);
  const [cloudSyncError, setCloudSyncError] = useState<string | null>(null);

  // University submission workflow state
  const [isSchoolAdmin, setIsSchoolAdmin] = useState(false);
  const [submissions, setSubmissions] = useState<SubmittedReportRecord[]>([]);
  const [isLoadingSubmissions, setIsLoadingSubmissions] = useState(false);
  const [submissionsError, setSubmissionsError] = useState<string | null>(null);
  const [submitModalReport, setSubmitModalReport] = useState<ReportRecord | null>(null);
  const [existingSubmissionForModal, setExistingSubmissionForModal] =
    useState<SubmittedReportRecord | null>(null);
  const [isLoadingExistingSubmission, setIsLoadingExistingSubmission] = useState(false);

  // Support & Bug Report Center state
  const [isSupportModalOpen, setIsSupportModalOpen] = useState(false);
  const [supportTickets, setSupportTickets] = useState<SupportTicketRecord[]>([]);
  const [isLoadingSupportTickets, setIsLoadingSupportTickets] = useState(false);
  const [supportTicketsError, setSupportTicketsError] = useState<string | null>(null);

  // Approval-first Access Control state (Cách 1)
  const [accessRecord, setAccessRecord] = useState<AccessUserRecord | null>(null);
  const [isCheckingAccess, setIsCheckingAccess] = useState(false);
  const [accessError, setAccessError] = useState<string | null>(null);
  const [cloudQuotaLimited, setCloudQuotaLimited] = useState(false);
  const [cloudOfflineReason, setCloudOfflineReason] = useState<'quota' | 'network' | null>(null);
  const [accessUsersList, setAccessUsersList] = useState<AccessUserRecord[]>([]);
  const [accessLogsList, setAccessLogsList] = useState<AccessLogRecord[]>([]);
  const [hasMoreAccessLogs, setHasMoreAccessLogs] = useState(false);
  const [isLoadingMoreLogs, setIsLoadingMoreLogs] = useState(false);
  const [preapprovedEmails, setPreapprovedEmails] = useState<PreapprovedEmailRecord[]>([]);
  const [isLoadingAccessAdmin, setIsLoadingAccessAdmin] = useState(false);
  const [accessAdminError, setAccessAdminError] = useState<string | null>(null);
  const lastAccessLogDocRef = useRef<QueryDocumentSnapshot | null>(null);
  const accessRecordRef = useRef<AccessUserRecord | null>(null);
  accessRecordRef.current = accessRecord;
  const activeVerifiedUidRef = useRef<string | null>(null);

  const reportsRef = useRef(reports);
  reportsRef.current = reports;
  const vaultRef = useRef(masterVault);
  vaultRef.current = masterVault;
  const savedTemplatesRef = useRef(savedTemplates);
  savedTemplatesRef.current = savedTemplates;
  const customPresetsRef = useRef(customPresets);
  customPresetsRef.current = customPresets;
  const themeRef = useRef(theme);
  themeRef.current = theme;
  const activeReportIdRef = useRef(activeReportId);
  activeReportIdRef.current = activeReportId;
  const lastAutoSyncedUidRef = useRef<string | null>(null);
  const loggedLoginUidRef = useRef<string | null>(null);
  const isStorageHydratedRef = useRef(false);
  const hydrationPromiseRef = useRef<Promise<void> | null>(null);
  const pauseRequestedRef = useRef(false);
  const stopRequestedRef = useRef(false);
  const abortControllerRef = useRef<AbortController | null>(null);
  const pauseResolverRef = useRef<((action: 'resume' | 'stop') => void) | null>(null);

  const handlePauseSynthesis = useCallback(() => {
    if (pauseRequestedRef.current || stopRequestedRef.current) return;
    pauseRequestedRef.current = true;
    setControlState('pausing');
    setSynthesisProgress('Đang hoàn tất & lưu bảng hiện tại rồi tạm dừng...');
  }, []);

  const handleResumePausedSynthesis = useCallback(() => {
    pauseRequestedRef.current = false;
    setControlState('running');
    const resolver = pauseResolverRef.current;
    pauseResolverRef.current = null;
    resolver?.('resume');
  }, []);

  const handleStopSynthesis = useCallback(() => {
    stopRequestedRef.current = true;
    pauseRequestedRef.current = false;
    setControlState('idle');
    if (pauseResolverRef.current) {
      const resolver = pauseResolverRef.current;
      pauseResolverRef.current = null;
      resolver('stop');
      return;
    }
    abortControllerRef.current?.abort();
  }, []);

  const waitIfPausedBetweenSteps = useCallback(
    async (savedCount: number, totalCount: number): Promise<'continue' | 'stop'> => {
      if (stopRequestedRef.current) return 'stop';
      if (!pauseRequestedRef.current) return 'continue';
      setControlState('paused');
      setSynthesisProgress(
        `Đã tạm dừng an toàn tại ${savedCount}/${totalCount} bảng — Thầy có thể bấm Chạy tiếp hoặc Ngưng để thêm nguồn mới.`
      );
      const action = await new Promise<'resume' | 'stop'>((resolve) => {
        pauseResolverRef.current = resolve;
      });
      return action === 'stop' ? 'stop' : 'continue';
    },
    []
  );

  const estimateWorkspaceBytes = useCallback(() => {
    try {
      return new Blob([
        JSON.stringify({
          r: reportsRef.current,
          v: vaultRef.current,
          t: savedTemplatesRef.current,
          p: customPresetsRef.current,
        }),
      ]).size;
    } catch {
      return 0;
    }
  }, []);

  useEffect(() => {
    let active = true;
    const p = (async () => {
      const hydrated = await hydrateWorkspaceFromLargeStorage();
      if (!active) return;
      reportsRef.current = hydrated.reports;
      vaultRef.current = hydrated.masterVault;
      savedTemplatesRef.current = hydrated.savedTemplates;
      customPresetsRef.current = hydrated.customPresets;
      isStorageHydratedRef.current = true;
      setReports(hydrated.reports);
      setMasterVault(hydrated.masterVault);
      setSavedTemplates(hydrated.savedTemplates);
      setCustomPresets(hydrated.customPresets);

      const approxBytes = new Blob([
        JSON.stringify({
          r: hydrated.reports,
          v: hydrated.masterVault,
          t: hydrated.savedTemplates,
          p: hydrated.customPresets,
        }),
      ]).size;
      const usage = await measureLargeStorageUsage(approxBytes);
      if (active) setStorageUsage(usage);
    })();
    hydrationPromiseRef.current = p;
    return () => {
      active = false;
    };
  }, []);

  useEffect(() => {
    if (!isStorageHydratedRef.current) return;
    let active = true;
    void saveWorkspaceBucketToLargeStorage('reports', reports).then(async (res) => {
      if (!active) return;
      if (!res.ok) {
        setStorageWarning(
          res.quotaExceeded
            ? 'Dung lượng lưu trữ trên máy đã đầy. Thầy vui lòng bấm "Xuất JSON" để sao lưu và xóa bớt báo cáo cũ hoặc đăng nhập Google để đồng bộ đám mây.'
            : 'Không thể lưu lịch sử báo cáo vào bộ nhớ trên máy này.'
        );
      } else {
        setStorageWarning(null);
      }
      const usage = await measureLargeStorageUsage(estimateWorkspaceBytes());
      if (active) setStorageUsage(usage);
    });
    return () => {
      active = false;
    };
  }, [reports, estimateWorkspaceBytes]);

  useEffect(() => {
    if (!isStorageHydratedRef.current) return;
    let active = true;
    void saveWorkspaceBucketToLargeStorage('masterVault', masterVault).then(async (res) => {
      if (!active) return;
      if (!res.ok) {
        setStorageWarning(
          res.quotaExceeded
            ? 'Dung lượng lưu trữ trên máy đã đầy. Kho Tổng vừa cập nhật có thể không lưu được nếu tải lại trang — thầy vui lòng xuất JSON sao lưu.'
            : 'Không thể lưu Kho Tổng vào bộ nhớ trên máy này.'
        );
      } else {
        setStorageWarning(null);
      }
      const usage = await measureLargeStorageUsage(estimateWorkspaceBytes());
      if (active) setStorageUsage(usage);
    });
    return () => {
      active = false;
    };
  }, [masterVault, estimateWorkspaceBytes]);

  useEffect(() => {
    if (!isStorageHydratedRef.current) return;
    let active = true;
    void saveWorkspaceBucketToLargeStorage('savedTemplates', savedTemplates).then(async () => {
      if (!active) return;
      const usage = await measureLargeStorageUsage(estimateWorkspaceBytes());
      if (active) setStorageUsage(usage);
    });
    return () => {
      active = false;
    };
  }, [savedTemplates, estimateWorkspaceBytes]);

  useEffect(() => {
    if (!isStorageHydratedRef.current) return;
    let active = true;
    void saveWorkspaceBucketToLargeStorage('customPresets', customPresets).then(async () => {
      if (!active) return;
      const usage = await measureLargeStorageUsage(estimateWorkspaceBytes());
      if (active) setStorageUsage(usage);
    });
    return () => {
      active = false;
    };
  }, [customPresets, estimateWorkspaceBytes]);

  useEffect(() => {
    document.documentElement.dataset.theme = theme;
    saveThemeToStorage(theme);
  }, [theme]);

  useEffect(() => {
    void warmUpSession(false);
    const timer = window.setInterval(() => {
      void warmUpSession(false);
    }, 3 * 60 * 1000);
    return () => window.clearInterval(timer);
  }, []);

  const runCloudSyncForUser = useCallback(
    async (user: User, showSuccessToast: boolean) => {
      if (hydrationPromiseRef.current) {
        await hydrationPromiseRef.current;
      }
      const QUOTA_BACKOFF_KEY = 'sdh_quota_blocked_until_v1';
      const AUTO_SYNC_COOLDOWN_MS = 60 * 60 * 1000; // 60 minutes (manual "Đồng bộ ngay" always runs immediately)

      if (!showSuccessToast) {
        try {
          const blockedUntil = Number(window.localStorage.getItem(QUOTA_BACKOFF_KEY) || 0);
          if (Number.isFinite(blockedUntil) && blockedUntil > Date.now()) {
            setCloudQuotaLimited(true);
            setCloudOfflineReason('quota');
            return;
          }
        } catch {
          // ignore localStorage errors
        }
        const lastIso = getLastCloudSyncTimestamp(user.uid);
        if (lastIso) {
          const elapsed = Date.now() - new Date(lastIso).getTime();
          if (Number.isFinite(elapsed) && elapsed >= 0 && elapsed < AUTO_SYNC_COOLDOWN_MS) {
            setLastCloudSyncAt(lastIso);
            return;
          }
        }
      } else {
        try {
          window.localStorage.removeItem(QUOTA_BACKOFF_KEY);
        } catch {
          // ignore
        }
      }

      setIsCloudSyncing(true);
      setCloudSyncError(null);
      try {
        let res: CloudSyncResult;
        try {
          // Attempt silent token refresh if near expiry
          await user.getIdToken();
          res = await syncWorkspaceWithCloud({
            user,
            localReports: reportsRef.current,
            localVault: vaultRef.current,
            localSavedTemplates: savedTemplatesRef.current,
            localCustomPresets: customPresetsRef.current,
            localTheme: themeRef.current,
          });
        } catch (initialErr) {
          const initialMsg =
            initialErr instanceof Error ? initialErr.message : String(initialErr);
          if (initialMsg.includes('auth') || initialMsg.includes('permission')) {
            // Force refresh Google token in case it expired in the background
            await user.getIdToken(true);
            res = await syncWorkspaceWithCloud({
              user,
              localReports: reportsRef.current,
              localVault: vaultRef.current,
              localSavedTemplates: savedTemplatesRef.current,
              localCustomPresets: customPresetsRef.current,
              localTheme: themeRef.current,
            });
          } else {
            throw initialErr;
          }
        }

        try {
          window.localStorage.removeItem(QUOTA_BACKOFF_KEY);
        } catch {
          // ignore
        }
        setCloudQuotaLimited(false);
        setCloudOfflineReason(null);
        setReports(res.mergedReports);
        setMasterVault(res.mergedVault);
        setSavedTemplates(res.mergedSavedTemplates);
        setCustomPresets(res.mergedCustomPresets);
        if (res.cloudTheme && res.cloudTheme !== themeRef.current) {
          setTheme(res.cloudTheme);
        }
        setLastCloudSyncAt(new Date().toISOString());

        const hasWarnings =
          res.skippedOversizedTemplates > 0 || res.truncatedItems.length > 0;
        if (
          showSuccessToast ||
          res.pulledCount > 0 ||
          res.pushedCount > 0 ||
          res.chunkedSyncCount > 0 ||
          hasWarnings
        ) {
          const chunkNote =
            res.chunkedSyncCount > 0
              ? ` (đã tự động chia nhỏ & đồng bộ nguyên vẹn ${res.chunkedSyncCount} bảng/tệp cỡ lớn)`
              : '';
          const tplNote =
            res.skippedOversizedTemplates > 0
              ? ` (${res.skippedOversizedTemplates} tệp mẫu quá nặng > 35 MB chỉ giữ ở máy hiện tại)`
              : '';
          const truncateNote =
            res.truncatedItems.length > 0
              ? ` Lưu ý: ${res.truncatedItems.length} bảng quá lớn (> 45 MB) vượt mức chia phần tự động — thầy nên xuất JSON để sao lưu (${res.truncatedItems.slice(0, 2).join('; ')}${res.truncatedItems.length > 2 ? '...' : ''}).`
              : '';
          setBackupNotice(
            `Đã đồng bộ tài khoản (${user.email}): ${res.mergedReports.length} báo cáo, ${res.mergedVault.length} bộ Kho Tổng, ${res.mergedSavedTemplates.length} mẫu báo cáo, ${res.mergedCustomPresets.length} báo cáo đặc thù${chunkNote}${tplNote}.${truncateNote}`
          );
          setTimeout(() => setBackupNotice(null), hasWarnings ? 9000 : 5000);
        }
      } catch (err) {
        if (isQuotaExceededError(err)) {
          try {
            window.localStorage.setItem(QUOTA_BACKOFF_KEY, String(Date.now() + 30 * 60 * 1000));
          } catch {
            // ignore
          }
          setCloudQuotaLimited(true);
          setCloudOfflineReason('quota');
          setCloudSyncError(
            'Đám mây tạm hết hạn mức đọc miễn phí hôm nay (tự đặt lại khoảng 14h–15h giờ VN). Dữ liệu vẫn an toàn trên máy.'
          );
        } else if (isOfflineOrNetworkError(err)) {
          setCloudQuotaLimited(true);
          setCloudOfflineReason('network');
          setCloudSyncError(
            'Kết nối tới đám mây tạm gián đoạn. Dữ liệu vẫn an toàn trên máy và sẽ tự đồng bộ khi có mạng.'
          );
        } else {
          const msg =
            err instanceof Error
              ? err.message
              : 'Không thể đồng bộ dữ liệu lên đám mây.';
          setCloudSyncError(
            msg.includes('auth') || msg.includes('permission')
              ? 'Phiên đăng nhập Google tạm thời hết hạn (dữ liệu trên máy vẫn an toàn 100%). Thầy bấm "Đăng xuất" rồi đăng nhập lại để tiếp tục đồng bộ nhé.'
              : 'Lỗi đồng bộ dữ liệu đám mây. Dữ liệu vẫn được giữ an toàn trên máy.'
          );
        }
      } finally {
        setIsCloudSyncing(false);
      }
    },
    []
  );

  const refreshSubmissions = useCallback(async (user: User, adminFlag?: boolean) => {
    setIsLoadingSubmissions(true);
    setSubmissionsError(null);
    try {
      const resolvedAdmin =
        typeof adminFlag === 'boolean' ? adminFlag : await checkIsSchoolAdmin(user);
      setIsSchoolAdmin(resolvedAdmin);
      const list = await listSubmittedReports(user, resolvedAdmin);
      setSubmissions(list);
    } catch (err) {
      setSubmissionsError(
        err instanceof Error
          ? err.message
          : 'Không thể tải danh sách báo cáo nộp lên Trường.'
      );
    } finally {
      setIsLoadingSubmissions(false);
    }
  }, []);

  const refreshSupportTickets = useCallback(async (user: User, adminFlag?: boolean) => {
    setIsLoadingSupportTickets(true);
    setSupportTicketsError(null);
    try {
      const resolvedAdmin =
        typeof adminFlag === 'boolean' ? adminFlag : await checkIsSchoolAdmin(user);
      const list = await listSupportTickets(user, resolvedAdmin);
      setSupportTickets(list);
    } catch (err) {
      setSupportTicketsError(
        err instanceof Error
          ? err.message
          : 'Không thể tải danh sách yêu cầu hỗ trợ.'
      );
    } finally {
      setIsLoadingSupportTickets(false);
    }
  }, []);

  const handleCreateSupportTicket = useCallback(
    async (params: {
      unitName: string;
      category: SupportTicketCategory;
      priority: SupportTicketPriority;
      subject: string;
      description: string;
      pageContext: string;
    }) => {
      if (!cloudUser) throw new Error('Vui lòng đăng nhập Google để gửi yêu cầu hỗ trợ.');
      const created = await createSupportTicket({ user: cloudUser, ...params });
      setSupportTickets((prev) => [created, ...prev]);
    },
    [cloudUser]
  );

  const handleReplySupportTicket = useCallback(
    async (params: {
      ticketId: string;
      status: SupportTicketStatus;
      adminReply: string;
    }) => {
      if (!cloudUser) return;
      const res = await replySupportTicket({ adminUser: cloudUser, ...params });
      setSupportTickets((prev) =>
        prev.map((t) =>
          t.id === params.ticketId
            ? {
                ...t,
                status: res.status,
                adminReply: res.adminReply || t.adminReply,
                repliedByEmail: res.repliedByEmail,
                repliedAt: res.repliedAt,
              }
            : t
        )
      );
    },
    [cloudUser]
  );

  const handleDeleteSupportTicket = useCallback(async (ticketId: string) => {
    await deleteSupportTicket(ticketId);
    setSupportTickets((prev) => prev.filter((t) => t.id !== ticketId));
  }, []);

  const prependAccessLogs = useCallback((newLogs: Array<AccessLogRecord | null>) => {
    const valid = newLogs.filter((l): l is AccessLogRecord => Boolean(l));
    if (valid.length === 0) return;
    setAccessLogsList((prev) => {
      const ids = new Set(prev.map((item) => item.id));
      const fresh = valid.filter((item) => !ids.has(item.id));
      return [...fresh, ...prev].sort(
        (a, b) => new Date(b.clientTimestamp).getTime() - new Date(a.clientTimestamp).getTime()
      );
    });
  }, []);

  const refreshAccessAdminData = useCallback(async () => {
    setIsLoadingAccessAdmin(true);
    setAccessAdminError(null);
    try {
      const [users, logsPage, preapproved] = await Promise.all([
        listAccessUsers(),
        listAccessLogsPage(50),
        listPreapprovedEmails(),
      ]);
      setAccessUsersList(users);
      setAccessLogsList(logsPage.logs);
      lastAccessLogDocRef.current = logsPage.lastDoc;
      setHasMoreAccessLogs(logsPage.hasMore);
      setPreapprovedEmails(preapproved);
      setCloudQuotaLimited(false);
    } catch (err) {
      if (isQuotaExceededError(err)) {
        setCloudQuotaLimited(true);
        setAccessAdminError(
          'Cơ sở dữ liệu đám mây tạm hết hạn mức đọc miễn phí hôm nay (tự đặt lại khoảng 14h–15h giờ VN).'
        );
      } else {
        setAccessAdminError(
          err instanceof Error
            ? err.message
            : 'Không thể tải danh sách tài khoản và nhật ký truy cập.'
        );
      }
    } finally {
      setIsLoadingAccessAdmin(false);
    }
  }, []);

  const handleLoadMoreAccessLogs = useCallback(async () => {
    if (!lastAccessLogDocRef.current || isLoadingMoreLogs) return;
    setIsLoadingMoreLogs(true);
    try {
      const nextPage = await listAccessLogsPage(50, lastAccessLogDocRef.current);
      setAccessLogsList((prev) => {
        const ids = new Set(prev.map((i) => i.id));
        const extra = nextPage.logs.filter((i) => !ids.has(i.id));
        return [...prev, ...extra];
      });
      lastAccessLogDocRef.current = nextPage.lastDoc;
      setHasMoreAccessLogs(nextPage.hasMore);
    } catch (err) {
      setAccessAdminError(
        isQuotaExceededError(err)
          ? 'Tạm hết hạn mức đọc đám mây hôm nay, vui lòng tải thêm nhật ký sau.'
          : 'Không thể tải thêm nhật ký truy cập.'
      );
    } finally {
      setIsLoadingMoreLogs(false);
    }
  }, [isLoadingMoreLogs]);

  const verifyAndBootstrapAccess = useCallback(
    async (user: User, isInitialCheck: boolean) => {
      const cachedBeforeCheck = loadVerifiedAccessCache(user.uid);
      const isVerifiedPrimaryAdmin =
        user.emailVerified && isPrimaryAdminEmail(user.email);
      const hasImmediateAccess =
        Boolean(accessRecordRef.current?.uid === user.uid && (accessRecordRef.current.status === 'Đang hoạt động' || accessRecordRef.current.role === 'admin')) ||
        Boolean(cachedBeforeCheck) ||
        isVerifiedPrimaryAdmin;

      // Only show the blocking "Đang kiểm tra quyền truy cập" screen when we have no prior verified record
      if (!hasImmediateAccess) {
        setIsCheckingAccess(true);
      }
      setAccessError(null);

      try {
        const adminFlag = await checkIsSchoolAdmin(user);
        setIsSchoolAdmin(adminFlag);
        const shouldLogLogin = isInitialCheck && loggedLoginUidRef.current !== user.uid;
        const record = await ensureAndCheckAccessUser(user, adminFlag, shouldLogLogin);
        if (shouldLogLogin) {
          loggedLoginUidRef.current = user.uid;
        }
        setAccessRecord(record);
        setCloudQuotaLimited(false);
        setCloudOfflineReason(null);
        // Immediately saves active/admin cache, OR clears cache immediately if server says Locked/Pending
        saveVerifiedAccessCache(user.uid, record, adminFlag);

        const canEnter = adminFlag || record.status === 'Đang hoạt động';
        if (canEnter && lastAutoSyncedUidRef.current !== user.uid) {
          lastAutoSyncedUidRef.current = user.uid;
          void runCloudSyncForUser(user, false);
          void refreshSubmissions(user, adminFlag);
          void refreshSupportTickets(user, adminFlag);
        }
      } catch (err) {
        const quotaErr = isQuotaExceededError(err);
        const offlineErr = isOfflineOrNetworkError(err);

        if (quotaErr || offlineErr) {
          const cached = cachedBeforeCheck ?? loadVerifiedAccessCache(user.uid);
          const alreadyLoadedRecord =
            accessRecordRef.current?.uid === user.uid ? accessRecordRef.current : null;

          if (alreadyLoadedRecord || cached || isVerifiedPrimaryAdmin) {
            const fallbackAdmin =
              cached?.isAdmin ??
              (alreadyLoadedRecord
                ? alreadyLoadedRecord.role === 'admin'
                : isVerifiedPrimaryAdmin);
            const fallbackRecord: AccessUserRecord =
              alreadyLoadedRecord ??
              cached?.record ?? {
                uid: user.uid,
                email: user.email || 'banglv@hcmue.edu.vn',
                displayName: user.displayName || 'Quản trị viên Phòng Sau đại học',
                unitName: 'Phòng Sau đại học (Quản trị)',
                status: 'Đang hoạt động',
                role: 'admin',
                lastLoginAt: new Date().toISOString(),
                loginCount: 1,
              };
            setIsSchoolAdmin(fallbackAdmin);
            setAccessRecord(fallbackRecord);
            setCloudQuotaLimited(true);
            setCloudOfflineReason(quotaErr ? 'quota' : 'network');
            setAccessError(null);
            setCloudSyncError(
              quotaErr
                ? 'Đám mây tạm hết hạn mức đọc miễn phí hôm nay (tự đặt lại khoảng 14h–15h giờ VN). Dữ liệu trên máy vẫn an toàn.'
                : 'Kết nối mạng tới máy chủ đám mây tạm gián đoạn. Đang dùng dữ liệu đã lưu trên máy.'
            );
            lastAutoSyncedUidRef.current = user.uid;
            return;
          }

          setAccessError(
            quotaErr
              ? 'Cơ sở dữ liệu đám mây tạm hết hạn mức đọc miễn phí hôm nay (tự đặt lại khoảng 14h–15h giờ VN). Vui lòng thử lại sau.'
              : 'Kết nối mạng tới máy chủ đám mây tạm thời chậm hoặc bị gián đoạn. Vui lòng kiểm tra Internet rồi bấm Thử lại.'
          );
        } else if (!hasImmediateAccess) {
          setAccessError(
            err instanceof Error
              ? err.message
              : 'Không thể kiểm tra quyền truy cập của tài khoản. Vui lòng thử lại.'
          );
        }
      } finally {
        setIsCheckingAccess(false);
      }
    },
    [runCloudSyncForUser, refreshSubmissions, refreshSupportTickets]
  );

  const handleSavePendingAccessInfo = useCallback(
    async (unitName: string, requestNote: string) => {
      if (!cloudUser) throw new Error('Vui lòng đăng nhập Google trước.');
      const updated = await updatePendingRequestInfo(cloudUser, unitName, requestNote);
      setAccessRecord(updated);
    },
    [cloudUser]
  );

  const handleApproveAccount = useCallback(
    async (target: AccessUserRecord, unitName: string) => {
      if (!cloudUser) return;
      const res = await approveAccessUser(cloudUser, target, unitName);
      setAccessUsersList((prev) => prev.map((u) => (u.uid === target.uid ? res.user : u)));
      prependAccessLogs([res.log]);
    },
    [cloudUser, prependAccessLogs]
  );

  const handleLockAccount = useCallback(
    async (target: AccessUserRecord, reason: string) => {
      if (!cloudUser) return;
      const res = await lockAccessUser(cloudUser, target, reason);
      setAccessUsersList((prev) => prev.map((u) => (u.uid === target.uid ? res.user : u)));
      prependAccessLogs([res.log]);
    },
    [cloudUser, prependAccessLogs]
  );

  const handleUnlockAccount = useCallback(
    async (target: AccessUserRecord) => {
      if (!cloudUser) return;
      const res = await unlockAccessUser(cloudUser, target);
      setAccessUsersList((prev) => prev.map((u) => (u.uid === target.uid ? res.user : u)));
      prependAccessLogs([res.log]);
    },
    [cloudUser, prependAccessLogs]
  );

  const handleUpdateAccountUnit = useCallback(
    async (target: AccessUserRecord, unitName: string) => {
      if (!cloudUser) return;
      const res = await updateAccessUserUnit(cloudUser, target, unitName);
      setAccessUsersList((prev) => prev.map((u) => (u.uid === target.uid ? res.user : u)));
      prependAccessLogs([res.log]);
    },
    [cloudUser, prependAccessLogs]
  );

  const handleDeleteAccount = useCallback(async (target: AccessUserRecord) => {
    await deleteAccessUser(target.uid);
    setAccessUsersList((prev) => prev.filter((u) => u.uid !== target.uid));
  }, []);

  const handleAddPreapprovedEmails = useCallback(
    async (items: BatchPreapproveItemInput[]) => {
      if (!cloudUser) throw new Error('Vui lòng đăng nhập Quản trị viên trước.');
      const res = await addPreapprovedEmails({
        adminUser: cloudUser,
        items,
        existingUsers: accessUsersList,
      });

      if (res.addedPreapproved.length > 0) {
        setPreapprovedEmails((prev) => {
          const map = new Map(prev.map((p) => [p.id, p]));
          for (const added of res.addedPreapproved) {
            map.set(added.id, added);
          }
          return Array.from(map.values()).sort((a, b) => {
            if (a.status !== b.status) return a.status === 'Duyệt sẵn' ? -1 : 1;
            return (
              new Date(b.clientCreatedAt).getTime() - new Date(a.clientCreatedAt).getTime()
            );
          });
        });
      }

      if (res.activatedUsers.length > 0) {
        setAccessUsersList((prev) =>
          prev.map((u) => res.activatedUsers.find((upd) => upd.uid === u.uid) || u)
        );
      }

      prependAccessLogs(res.createdLogs);
      return res;
    },
    [cloudUser, accessUsersList, prependAccessLogs]
  );

  const handleDeletePreapprovedEmail = useCallback(async (record: PreapprovedEmailRecord) => {
    await deletePreapprovedEmail(record.id);
    setPreapprovedEmails((prev) => prev.filter((item) => item.id !== record.id));
  }, []);

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (user) => {
      setCloudUser(user);
      setAuthReady(true);
      if (!user) {
        navHistoryRef.current = [];
        prevNavRef.current = { mode: 'home', reportId: null };
        setNavHistoryTick((t) => t + 1);
        lastAutoSyncedUidRef.current = null;
        loggedLoginUidRef.current = null;
        activeVerifiedUidRef.current = null;
        lastAccessLogDocRef.current = null;
        setIsSchoolAdmin(false);
        setAccessRecord(null);
        setIsCheckingAccess(false);
        setAccessError(null);
        setCloudQuotaLimited(false);
        setCloudOfflineReason(null);
        setAccessUsersList([]);
        setAccessLogsList([]);
        setHasMoreAccessLogs(false);
        setPreapprovedEmails([]);
        setAccessAdminError(null);
        setSubmissions([]);
        setSubmissionsError(null);
        setSupportTickets([]);
        setSupportTicketsError(null);
        setMode('home');
        return;
      }

      // Immediately restore verified cache so reloading or token refresh never flashes the checking screen
      if (activeVerifiedUidRef.current !== user.uid) {
        const cached = loadVerifiedAccessCache(user.uid);
        if (cached) {
          setIsSchoolAdmin(cached.isAdmin);
          setAccessRecord(cached.record);
        } else if (user.emailVerified && isPrimaryAdminEmail(user.email)) {
          setIsSchoolAdmin(true);
          setAccessRecord({
            uid: user.uid,
            email: user.email || 'banglv@hcmue.edu.vn',
            displayName: user.displayName || 'Quản trị viên Phòng Sau đại học',
            unitName: 'Phòng Sau đại học (Quản trị)',
            status: 'Đang hoạt động',
            role: 'admin',
            lastLoginAt: new Date().toISOString(),
            loginCount: 1,
          });
        }
        activeVerifiedUidRef.current = user.uid;
        void verifyAndBootstrapAccess(user, true);
      } else {
        // Same user session refreshed silently in background: verify quietly without disrupting current view
        void verifyAndBootstrapAccess(user, false);
      }
    });
    return unsubscribe;
  }, [verifyAndBootstrapAccess]);

  // Track every tab / report transition automatically so "Quay lại" works on every screen
  useEffect(() => {
    const prev = prevNavRef.current;
    const current = { mode, reportId: mode === 'view' ? activeReportId : null };
    if (prev.mode === current.mode && prev.reportId === current.reportId) {
      return;
    }

    if (isNavigatingBackRef.current) {
      isNavigatingBackRef.current = false;
    } else {
      const stack = navHistoryRef.current;
      const top = stack[stack.length - 1];
      if (!top || top.mode !== prev.mode || top.reportId !== prev.reportId) {
        stack.push({ ...prev });
        if (stack.length > 30) {
          stack.shift();
        }
      }
      setNavHistoryTick((t) => t + 1);
    }

    prevNavRef.current = current;
  }, [mode, activeReportId]);

  const getViewLabel = (
    targetMode: 'home' | 'create' | 'view' | 'vault' | 'lifecycle' | 'survey' | 'submissions' | 'accounts',
    targetReportId: string | null
  ): string => {
    switch (targetMode) {
      case 'home':
        return 'Trang chủ';
      case 'create':
        return 'Tạo báo cáo mới';
      case 'vault':
        return 'Kho Dữ liệu Tổng';
      case 'lifecycle':
        return 'Toàn trình Tuyển sinh – Bảo vệ';
      case 'survey':
        return 'Khảo sát người học';
      case 'submissions':
        return 'Báo cáo nộp lên Trường';
      case 'accounts':
        return 'Quản lý Tài khoản';
      case 'view': {
        const found = targetReportId ? reports.find((r) => r.id === targetReportId) : null;
        return found ? found.title : 'Báo cáo đã mở';
      }
    }
  };

  const handleGoBack = () => {
    setSynthesisError(null);
    setLastWarnings(undefined);
    setCompletionEvent(null);

    const stack = navHistoryRef.current;
    while (stack.length > 0) {
      const candidate = stack.pop()!;
      if (candidate.mode === 'view') {
        if (!candidate.reportId || !reports.some((r) => r.id === candidate.reportId)) {
          continue;
        }
        isNavigatingBackRef.current = true;
        setActiveReportId(candidate.reportId);
        setMode('view');
        setNavHistoryTick((t) => t + 1);
        return;
      }
      if (candidate.mode === 'accounts' && !isSchoolAdmin) {
        continue;
      }
      isNavigatingBackRef.current = true;
      setMode(candidate.mode);
      setNavHistoryTick((t) => t + 1);
      return;
    }

    // Fallback cleanly to Home if no previous tab exists in history
    isNavigatingBackRef.current = true;
    setMode('home');
    setNavHistoryTick((t) => t + 1);
  };

  const previousNavEntry =
    navHistoryTick >= 0 && navHistoryRef.current.length > 0
      ? navHistoryRef.current[navHistoryRef.current.length - 1]
      : null;
  const backButtonTooltip = previousNavEntry
    ? `Quay lại: ${getViewLabel(previousNavEntry.mode, previousNavEntry.reportId)}`
    : 'Quay lại Trang chủ';

  const handleOpenSubmitToSchool = useCallback(async (report: ReportRecord) => {
    setSubmitModalReport(report);
    setExistingSubmissionForModal(null);
    if (!authReady || !cloudUser) return;
    setIsLoadingExistingSubmission(true);
    try {
      const existing = await getSubmissionForLocalReport(cloudUser, report.id);
      setExistingSubmissionForModal(existing);
    } catch {
      setExistingSubmissionForModal(null);
    } finally {
      setIsLoadingExistingSubmission(false);
    }
  }, [authReady, cloudUser]);

  const handleSubmitToSchool = useCallback(
    async ({ unitName, submitterNote }: { unitName: string; submitterNote: string }) => {
      if (!cloudUser || !submitModalReport) return;
      const result = await submitReportToSchool({
        user: cloudUser,
        report: submitModalReport,
        unitName,
        submitterNote,
      });
      setExistingSubmissionForModal(result.record);
      setSubmissions((prev) => {
        const idx = prev.findIndex((s) => s.id === result.record.id);
        return idx >= 0
          ? prev.map((s) => (s.id === result.record.id ? result.record : s))
          : [result.record, ...prev];
      });
      setBackupNotice(
        result.wasResubmission
          ? `Đã cập nhật bản nộp báo cáo "${result.record.title}" lên Trường.`
          : `Đã nộp báo cáo "${result.record.title}" (${result.record.unitName}) lên Trường thành công.`
      );
      setTimeout(() => setBackupNotice(null), 5000);
    },
    [cloudUser, submitModalReport]
  );

  const handleReviewSubmission = useCallback(
    async (params: { submissionId: string; status: SubmissionStatus; schoolNote: string }) => {
      if (!cloudUser) return;
      const res = await reviewSubmittedReport({
        adminUser: cloudUser,
        submissionId: params.submissionId,
        status: params.status,
        schoolNote: params.schoolNote,
      });
      setSubmissions((prev) =>
        prev.map((s) =>
          s.id === params.submissionId
            ? {
                ...s,
                submissionStatus: params.status,
                schoolNote: res.schoolNote || s.schoolNote,
                reviewedByEmail: res.reviewedByEmail,
                reviewedAt: res.reviewedAt,
              }
            : s
        )
      );
    },
    [cloudUser]
  );

  const handleWithdrawSubmission = useCallback(async (submissionId: string) => {
    await withdrawSubmittedReport(submissionId);
    setSubmissions((prev) => prev.filter((s) => s.id !== submissionId));
  }, []);

  const handleSignInCloud = async () => {
    setCloudSyncError(null);
    setIsCloudSyncing(true);
    try {
      await signInWithGoogleAccount();
      // onAuthStateChanged triggers verifyAndBootstrapAccess (approval-first gate + sync)
    } catch (err) {
      const msg = err instanceof Error ? err.message : '';
      if (msg.includes('popup-blocked')) {
        setCloudSyncError('Trình duyệt đang chặn cửa sổ đăng nhập Google. Vui lòng cho phép popup hoặc mở ở tab mới.');
      } else if (!msg.includes('popup-closed-by-user')) {
        setCloudSyncError('Không thể đăng nhập Google lúc này. Cô/Thầy vui lòng thử lại.');
      }
    } finally {
      setIsCloudSyncing(false);
    }
  };

  const handleSignOutCloud = async () => {
    setCloudSyncError(null);
    try {
      if (cloudUser) {
        clearVerifiedAccessCache(cloudUser.uid);
        if (!cloudQuotaLimited) {
          await recordUserLogout(cloudUser, accessRecord);
        }
      }
      await signOutGoogleAccount();
      setBackupNotice('Đã đăng xuất an toàn (dữ liệu đã lưu trên máy vẫn được giữ nguyên).');
      setTimeout(() => setBackupNotice(null), 3500);
    } catch {
      setCloudSyncError('Không thể đăng xuất. Vui lòng thử lại.');
    }
  };

  const syncReportAndTemplateToCloud = (report: ReportRecord) => {
    if (!authReady || !cloudUser) return;
    void upsertCloudReport(cloudUser.uid, report).catch((err) => {
      console.error('Background report cloud sync failed:', err);
    });
    void loadTemplateFileForReport(report.id).then((tpl) => {
      if (tpl && cloudUser) {
        const bytes = new Uint8Array(tpl.buffer);
        const chunkSize = 0x8000;
        let binary = '';
        for (let i = 0; i < bytes.length; i += chunkSize) {
          binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
        }
        void upsertCloudTemplate(cloudUser.uid, {
          reportId: tpl.reportId,
          fileName: tpl.fileName,
          mimeType: tpl.mimeType,
          base64: btoa(binary),
        }).catch((err) => {
          console.error('Background template cloud sync failed:', err);
        });
      }
    });
  };

  const activeReport = reports.find((r) => r.id === activeReportId) || null;
  const currentThemeInfo =
    THEME_OPTIONS.find((t) => t.id === theme) || THEME_OPTIONS[0];

  const handleSubmitSynthesis = async ({
    meta,
    templateFile,
    sourceFiles,
  }: {
    meta: SynthesizeRequestMeta;
    templateFile: File | null;
    sourceFiles: File[];
  }) => {
    pauseRequestedRef.current = false;
    stopRequestedRef.current = false;
    const abortController = new AbortController();
    abortControllerRef.current = abortController;

    setIsSynthesizing(true);
    setControlState('running');
    setSynthesisProgress(null);
    setSynthesisError(null);
    setLastWarnings(undefined);
    setBuilderStoppedNotice(null);
    setNarrativeStepStatus(meta.generateNarrativeReport ? 'pending' : 'none');

    let activeBundleId: string | undefined;
    let bundleHasUnstructured = false;
    let keepBundleAlive = false;

    try {
      const selectedDatasets =
        meta.selectedVaultIds && meta.selectedVaultIds.length > 0
          ? masterVault.filter((v) => meta.selectedVaultIds!.includes(v.id))
          : [];

      const sheetQueue =
        templateFile && meta.targetSheetNames && meta.targetSheetNames.length > 0
          ? meta.targetSheetNames
          : templateFile && meta.targetSheetName
            ? [meta.targetSheetName]
            : ['__SINGLE__'];

      const isMultiSheet = sheetQueue.length > 1;
      setBatchProgress(
        sheetQueue.map((sn) => ({
          sheetName: sn === '__SINGLE__' ? meta.reportTitle || 'Bảng chính' : sn,
          status: 'pending',
        }))
      );

      // Prepare & parse all source files + template ONCE for multi-sheet batches
      if (isMultiSheet) {
        setSynthesisProgress('Đang đọc & phân loại toàn bộ tệp nguồn một lần duy nhất...');
        try {
          const prepFd = new FormData();
          prepFd.append('urls', JSON.stringify(meta.urls));
          if (selectedDatasets.length > 0) {
            prepFd.append('masterVaultJson', JSON.stringify(selectedDatasets));
          }
          if (templateFile) {
            prepFd.append('templateFile', templateFile);
          }
          for (const file of sourceFiles) {
            prepFd.append('sourceFiles', file);
          }
          const prepRes = await prepareSynthesisSession(prepFd);
          activeBundleId = prepRes.sourceBundleId;
          bundleHasUnstructured = prepRes.hasUnstructuredSources;
        } catch (prepErr) {
          console.warn('Prepare source bundle failed, falling back to per-sheet upload:', prepErr);
        }
      }

      if (stopRequestedRef.current) {
        setBuilderStoppedNotice({
          savedCount: 0,
          totalPlanned: sheetQueue.length,
          message:
            'Đã ngưng lượt chạy để Thầy bổ sung thêm nguồn dữ liệu. Toàn bộ tệp đã chọn vẫn được giữ nguyên.',
        });
        return;
      }

      const recordId = `rep_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
      const createdAt = new Date().toISOString();
      if (templateFile && /\.xlsx$/i.test(templateFile.name)) {
        await saveTemplateFileForReport(recordId, templateFile);
      }

      const collectedSheets: ReportSheetData[] = [];
      const dedupSourcesMap = new Map<string, ReportSourceMeta>();
      const collectedWarnings: string[] = [];
      let lastHasTemplate = Boolean(templateFile);
      let lastTemplateName = templateFile?.name;
      let lastNarrativeReport: NarrativeReportDocument | undefined;
      let failedSheetInfo: { sheetName: string; error: string } | null = null;
      let pendingRemaining: string[] = [];
      let stoppedByUser = false;
      let checkpointSaved = false;

      const upsertCheckpointRecord = (
        remaining: string[],
        failed?: { sheetName: string; error: string } | null,
        narrativeDoc?: NarrativeReportDocument
      ) => {
        const firstSheet = collectedSheets[0];
        const useSheetsField =
          sheetQueue.length > 1 ||
          collectedSheets.length > 1 ||
          Boolean(
            (templateFile && /\.xlsx$/i.test(templateFile.name)) ||
              firstSheet?.rows.some((r) => r.sheetName)
          );
        const combinedSummary =
          collectedSheets.length > 1
            ? `Đã tổng hợp ${collectedSheets.length}/${sheetQueue.length} bảng (${collectedSheets
                .map((s) => s.sheetName)
                .join(', ')}). ${firstSheet?.executiveSummary || ''}`
            : firstSheet?.executiveSummary || '';

        const checkpoint: ReportRecord = {
          id: recordId,
          title: meta.reportTitle,
          academicYear: meta.academicYear,
          semesterOrBatch: meta.semesterOrBatch,
          reportType: meta.reportType,
          instructions: meta.instructions,
          status: 'Cần rà soát',
          createdAt,
          updatedAt: new Date().toISOString(),
          hasTemplate: lastHasTemplate,
          templateName: lastTemplateName,
          sources: Array.from(dedupSourcesMap.values()),
          executiveSummary: combinedSummary,
          columns: firstSheet?.columns || [],
          rows: firstSheet?.rows || [],
          sheets: useSheetsField ? [...collectedSheets] : undefined,
          narrativeReport: narrativeDoc,
          pipelineState:
            remaining.length > 0
              ? {
                  totalPlannedSheets: sheetQueue.length,
                  pendingSheetNames: remaining,
                  failedSheets: failed ? [failed] : undefined,
                  sourceBundleId: activeBundleId,
                  hasUnstructuredSources: bundleHasUnstructured,
                  generateNarrativeAfter: Boolean(meta.generateNarrativeReport),
                  updatedAt: new Date().toISOString(),
                }
              : undefined,
        };

        setReports((prev) => {
          const exists = prev.some((r) => r.id === recordId);
          return exists
            ? prev.map((r) => (r.id === recordId ? checkpoint : r))
            : [checkpoint, ...prev];
        });
        syncReportAndTemplateToCloud(checkpoint);
        checkpointSaved = true;
        return checkpoint;
      };

      for (let idx = 0; idx < sheetQueue.length; idx++) {
        // Check pause/stop cleanly before starting each sheet
        if (pauseRequestedRef.current || stopRequestedRef.current) {
          const action = await waitIfPausedBetweenSteps(
            collectedSheets.length,
            sheetQueue.length
          );
          if (action === 'stop') {
            stoppedByUser = true;
            pendingRemaining = sheetQueue.slice(idx);
            if (collectedSheets.length > 0) {
              keepBundleAlive = true;
              upsertCheckpointRecord(pendingRemaining, null, lastNarrativeReport);
            }
            break;
          }
        }

        const sheetName = sheetQueue[idx];
        const isNamedSheet = sheetName !== '__SINGLE__';
        const displaySheetName = isNamedSheet ? sheetName : meta.reportTitle || 'Bảng chính';

        setBatchProgress((prev) =>
          prev.map((item, i) => (i === idx ? { ...item, status: 'running' } : item))
        );

        if (sheetQueue.length > 1 && isNamedSheet) {
          setSynthesisProgress(
            pauseRequestedRef.current
              ? `Đang hoàn tất bảng ${idx + 1}/${sheetQueue.length} (${sheetName}) rồi tạm dừng...`
              : `Đang xử lý bảng ${idx + 1}/${sheetQueue.length}: ${sheetName}...`
          );
        } else if (isNamedSheet) {
          setSynthesisProgress(`Đang đối chiếu & điền tab: ${sheetName}...`);
        } else {
          setSynthesisProgress(null);
        }

        // Prioritize Vault datasets matching this sheet's domain if not using shared bundle
        let vaultForThisRun = selectedDatasets;
        if (isNamedSheet && selectedDatasets.length > 0 && !activeBundleId) {
          const matchingVault = selectedDatasets.filter((v) =>
            sheetMatchesDomainsOrText(sheetName, [v.domain], v.title)
          );
          if (matchingVault.length > 0) {
            vaultForThisRun = matchingVault;
          }
        }

        const formData = new FormData();
        formData.append('academicYear', meta.academicYear);
        formData.append('semesterOrBatch', meta.semesterOrBatch);
        formData.append('reportType', meta.reportType);
        formData.append('reportTitle', meta.reportTitle);
        formData.append(
          'instructions',
          isNamedSheet
            ? `[Đang điền riêng cho sheet/tab "${sheetName}" trong file biểu mẫu gốc. Chỉ đối chiếu và điền số liệu phù hợp với chủ đề của tab "${sheetName}"] ${meta.instructions}`.trim()
            : meta.instructions
        );
        if (isNamedSheet) {
          formData.append('targetSheetName', sheetName);
        }
        if (typeof meta.strictTemplateMode === 'boolean') {
          formData.append('strictTemplateMode', String(meta.strictTemplateMode));
        }
        if (meta.generateNarrativeReport && sheetQueue.length === 1) {
          formData.append('generateNarrativeReport', 'true');
        }

        if (activeBundleId) {
          // Reuse already-parsed source bundle & cached template on server!
          formData.append('sourceBundleId', activeBundleId);
          formData.append('urls', JSON.stringify([]));
        } else {
          formData.append('urls', JSON.stringify(meta.urls));
          if (vaultForThisRun.length > 0) {
            formData.append('masterVaultJson', JSON.stringify(vaultForThisRun));
          }
          if (templateFile) {
            formData.append('templateFile', templateFile);
          }
          for (const file of sourceFiles) {
            formData.append('sourceFiles', file);
          }
        }

        const sheetStart = Date.now();
        try {
          const result = await runAsyncSynthesis(formData, abortController.signal);
          const durationMs = Date.now() - sheetStart;
          lastHasTemplate = result.hasTemplate;
          lastTemplateName = result.templateName || lastTemplateName;
          if (result.narrativeReport) {
            lastNarrativeReport = result.narrativeReport;
            setNarrativeStepStatus('done');
          }

          for (const s of result.sources) {
            dedupSourcesMap.set(`${s.kind}:${s.name}`, s);
          }
          if (result.warnings) {
            for (const w of result.warnings) {
              if (!collectedWarnings.includes(w)) collectedWarnings.push(w);
            }
          }

          const resolvedSheetName = isNamedSheet
            ? sheetName
            : result.rows.find((r) => r.sheetName)?.sheetName || 'Bảng chính';

          collectedSheets.push({
            sheetName: resolvedSheetName,
            columns: result.columns,
            rows: result.rows,
            executiveSummary: result.executiveSummary,
            engine: result.engine,
          });

          setBatchProgress((prev) =>
            prev.map((item, i) =>
              i === idx
                ? {
                    ...item,
                    status: 'done',
                    engine: result.engine,
                    rowCount: result.rows.length,
                    durationMs,
                  }
                : item
            )
          );

          // Incremental checkpoint save immediately after EVERY completed sheet
          const remainingAfter = sheetQueue.slice(idx + 1);
          upsertCheckpointRecord(remainingAfter, null, lastNarrativeReport);

          // If user requested soft pause while this sheet was running, pause RIGHT NOW before pacing/next sheet
          if (remainingAfter.length > 0 && (pauseRequestedRef.current || stopRequestedRef.current)) {
            const action = await waitIfPausedBetweenSteps(
              collectedSheets.length,
              sheetQueue.length
            );
            if (action === 'stop') {
              stoppedByUser = true;
              pendingRemaining = remainingAfter;
              keepBundleAlive = true;
              break;
            }
          }

          // Smart pacing: zero wait after algorithmic fast-path, interruptible 1.2s pause between AI calls
          if (remainingAfter.length > 0 && result.engine !== 'fast-algorithm') {
            const keptGoing = await sleepWithSignal(1200, abortController.signal);
            if (!keptGoing || stopRequestedRef.current) {
              stoppedByUser = true;
              pendingRemaining = remainingAfter;
              keepBundleAlive = true;
              break;
            }
          }
        } catch (sheetErr) {
          if (isSynthesisAbortError(sheetErr) || stopRequestedRef.current) {
            stoppedByUser = true;
            setBatchProgress((prev) =>
              prev.map((item, i) => (i === idx ? { ...item, status: 'pending' } : item))
            );
            if (collectedSheets.length > 0) {
              pendingRemaining = sheetQueue.slice(idx);
              keepBundleAlive = true;
              upsertCheckpointRecord(pendingRemaining, null, lastNarrativeReport);
            }
            break;
          }

          const errMsg =
            sheetErr instanceof Error
              ? sheetErr.message
              : 'Lỗi không xác định khi xử lý bảng này.';
          setBatchProgress((prev) =>
            prev.map((item, i) =>
              i === idx ? { ...item, status: 'error', error: errMsg } : item
            )
          );

          if (collectedSheets.length > 0) {
            failedSheetInfo = { sheetName: displaySheetName, error: errMsg };
            pendingRemaining = sheetQueue.slice(idx);
            keepBundleAlive = true;
            collectedWarnings.push(
              `Đã lưu an toàn ${collectedSheets.length}/${sheetQueue.length} bảng. Bảng "${displaySheetName}" tạm gián đoạn (${errMsg}) — Thầy có thể bấm "Chạy tiếp các bảng còn thiếu" ở phía trên.`
            );
            upsertCheckpointRecord(pendingRemaining, failedSheetInfo, lastNarrativeReport);
            break;
          }
          throw sheetErr;
        }
      }

      if (stoppedByUser) {
        if (collectedSheets.length > 0 && checkpointSaved) {
          setBuilderStoppedNotice({
            reportId: recordId,
            savedCount: collectedSheets.length,
            totalPlanned: sheetQueue.length,
            message: `Đã ngưng chạy và lưu an toàn ${collectedSheets.length}/${sheetQueue.length} bảng. Thầy có thể nạp thêm tệp nguồn ở bên dưới rồi chạy lại, hoặc mở ngay các bảng đã lưu để chạy tiếp.`,
          });
        } else {
          setBuilderStoppedNotice({
            savedCount: 0,
            totalPlanned: sheetQueue.length,
            message:
              'Đã ngưng lượt chạy để Thầy bổ sung thêm nguồn dữ liệu. Toàn bộ biểu mẫu và tệp đã chọn vẫn được giữ nguyên.',
          });
        }
        return;
      }

      if (pendingRemaining.length > 0 && checkpointSaved) {
        setActiveReportId(recordId);
        setLastWarnings(collectedWarnings.length > 0 ? collectedWarnings : undefined);
        setCompletionEvent(null);
        setMode('view');
        return;
      }

      if (meta.generateNarrativeReport && sheetQueue.length > 1 && !lastNarrativeReport) {
        if (pauseRequestedRef.current || stopRequestedRef.current) {
          const action = await waitIfPausedBetweenSteps(
            collectedSheets.length,
            sheetQueue.length
          );
          if (action === 'stop') {
            upsertCheckpointRecord([], null, undefined);
            setActiveReportId(recordId);
            setCompletionEvent({
              reportId: recordId,
              hasNarrative: false,
              completedAt: Date.now(),
            });
            setLastWarnings([
              'Đã hoàn tất toàn bộ các bảng số liệu và ngưng trước bước viết Báo cáo Tổng kết. Thầy có thể thêm nguồn hoặc bấm lập Báo cáo Tổng kết bất cứ lúc nào.',
            ]);
            setMode('view');
            return;
          }
        }

        setNarrativeStepStatus('running');
        setSynthesisProgress(
          'Đang tư duy ngược từ toàn bộ các bảng số liệu để soạn Báo cáo Tổng kết & Đề xuất năm sau...'
        );
        try {
          const firstSheet = collectedSheets[0];
          const combinedSummary = collectedSheets
            .map((s) => `[${s.sheetName}] ${s.executiveSummary || ''}`)
            .join(' ');
          lastNarrativeReport = await runAsyncNarrativeGeneration(
            {
              reportTitle: meta.reportTitle,
              academicYear: meta.academicYear,
              semesterOrBatch: meta.semesterOrBatch,
              reportType: meta.reportType,
              instructions: meta.instructions,
              executiveSummary: combinedSummary,
              columns: firstSheet?.columns || [],
              rows: firstSheet?.rows || [],
              sheets: collectedSheets,
              vaultDatasets: selectedDatasets.length > 0 ? selectedDatasets : undefined,
            },
            abortController.signal
          );
          setNarrativeStepStatus('done');
        } catch (narrErr) {
          if (isSynthesisAbortError(narrErr) || stopRequestedRef.current) {
            setNarrativeStepStatus('error');
            collectedWarnings.push(
              'Đã hoàn tất toàn bộ bảng số liệu và ngưng ở bước viết Báo cáo Tổng kết. Thầy có thể bấm "Lập Báo cáo Tổng kết & Đề xuất" ở màn hình kết quả.'
            );
          } else {
            setNarrativeStepStatus('error');
            const narrMsg =
              narrErr instanceof Error
                ? narrErr.message
                : 'Chưa soạn được phần văn bản Báo cáo Tổng kết.';
            collectedWarnings.push(
              `Đã tổng hợp xong toàn bộ bảng số liệu, nhưng phần soạn văn bản Tổng kết gặp sự cố: ${narrMsg}. Thầy có thể bấm "Lập Báo cáo Tổng kết & Đề xuất" ở màn hình kết quả để thử lại.`
            );
          }
        }
      }

      upsertCheckpointRecord([], null, lastNarrativeReport);
      setActiveReportId(recordId);
      setLastWarnings(collectedWarnings.length > 0 ? collectedWarnings : undefined);
      setCompletionEvent({
        reportId: recordId,
        hasNarrative: Boolean(lastNarrativeReport),
        completedAt: Date.now(),
      });
      setMode('view');
    } catch (err) {
      if (isSynthesisAbortError(err) || stopRequestedRef.current) {
        setBuilderStoppedNotice({
          savedCount: 0,
          totalPlanned: 1,
          message:
            'Đã ngưng lượt chạy để Thầy bổ sung thêm nguồn dữ liệu. Toàn bộ biểu mẫu và tệp đã chọn vẫn được giữ nguyên.',
        });
        return;
      }
      const msg =
        err instanceof Error
          ? err.message
          : 'Không thể kết nối máy chủ tổng hợp báo cáo.';
      setSynthesisError(msg);
    } finally {
      if (!keepBundleAlive && activeBundleId) {
        releaseSynthesisSession(activeBundleId);
      }
      abortControllerRef.current = null;
      pauseResolverRef.current = null;
      pauseRequestedRef.current = false;
      stopRequestedRef.current = false;
      setControlState('idle');
      setNarrativeStepStatus('none');
      setIsSynthesizing(false);
      setSynthesisProgress(null);
      setBatchProgress([]);
    }
  };

  const handleResumePendingSheets = async (extraFiles: File[] = []) => {
    const target = reportsRef.current.find((r) => r.id === activeReportIdRef.current);
    if (!target?.pipelineState?.pendingSheetNames?.length) return;

    pauseRequestedRef.current = false;
    stopRequestedRef.current = false;
    const abortController = new AbortController();
    abortControllerRef.current = abortController;

    setIsResumingPending(true);
    setControlState('running');
    setSynthesisProgress(null);
    const pendingQueue = [...target.pipelineState.pendingSheetNames];
    const totalPlanned = target.pipelineState.totalPlannedSheets || (target.sheets?.length || 0) + pendingQueue.length;
    const generateNarrativeAfter = Boolean(target.pipelineState.generateNarrativeAfter);
    setNarrativeStepStatus(generateNarrativeAfter && !target.narrativeReport ? 'pending' : 'none');
    let activeBundleId = extraFiles.length === 0 ? target.pipelineState.sourceBundleId : undefined;
    let keepBundleAlive = false;

    setBatchProgress(pendingQueue.map((sn) => ({ sheetName: sn, status: 'pending' })));

    try {
      const storedTpl = await loadTemplateFileForReport(target.id);
      const templateFileObj = storedTpl
        ? new File([storedTpl.buffer], storedTpl.fileName, {
            type:
              storedTpl.mimeType ||
              'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          })
        : null;

      const vaultSourceNames = target.sources.filter((s) => s.kind === 'vault').map((s) => s.name);
      const matchedVaultDatasets = vaultRef.current.filter((v) => {
        const exactTag = `[Kho Tổng - ${v.domain}] ${v.title} (${v.academicYear})`;
        return vaultSourceNames.some((sn) => sn === exactTag || sn.includes(v.title));
      });

      // If no active bundle or user added extra files, prepare a fresh bundle ONCE
      if (!activeBundleId && (extraFiles.length > 0 || matchedVaultDatasets.length > 0)) {
        setSynthesisProgress('Đang đọc lại nguồn dữ liệu một lần trước khi chạy tiếp...');
        const prepFd = new FormData();
        prepFd.append('urls', JSON.stringify([]));
        if (matchedVaultDatasets.length > 0) {
          prepFd.append('masterVaultJson', JSON.stringify(matchedVaultDatasets));
        }
        if (templateFileObj) {
          prepFd.append('templateFile', templateFileObj);
        }
        for (const f of extraFiles) {
          prepFd.append('sourceFiles', f);
        }
        const prepRes = await prepareSynthesisSession(prepFd);
        activeBundleId = prepRes.sourceBundleId;
      }

      const collectedSheets: ReportSheetData[] = [...(target.sheets || [])];
      const dedupSourcesMap = new Map<string, ReportSourceMeta>();
      for (const s of target.sources) {
        dedupSourcesMap.set(`${s.kind}:${s.name}`, s);
      }
      const collectedWarnings: string[] = [];
      let failedInfo: { sheetName: string; error: string } | null = null;
      let remainingSheets: string[] = [];
      let stoppedByUser = false;

      const saveResumeCheckpoint = (
        remaining: string[],
        failed?: { sheetName: string; error: string } | null,
        narrativeDoc?: NarrativeReportDocument
      ) => {
        const firstSheet = collectedSheets[0];
        const updated: ReportRecord = {
          ...target,
          updatedAt: new Date().toISOString(),
          executiveSummary:
            collectedSheets.length > 1
              ? `Đã tổng hợp ${collectedSheets.length}/${totalPlanned} bảng (${collectedSheets
                  .map((s) => s.sheetName)
                  .join(', ')}). ${firstSheet?.executiveSummary || ''}`
              : firstSheet?.executiveSummary || target.executiveSummary,
          columns: firstSheet?.columns || target.columns,
          rows: firstSheet?.rows || target.rows,
          sheets: collectedSheets,
          sources: Array.from(dedupSourcesMap.values()),
          narrativeReport: narrativeDoc ?? target.narrativeReport,
          pipelineState:
            remaining.length > 0
              ? {
                  totalPlannedSheets: totalPlanned,
                  pendingSheetNames: remaining,
                  failedSheets: failed ? [failed] : undefined,
                  sourceBundleId: activeBundleId,
                  hasUnstructuredSources: target.pipelineState?.hasUnstructuredSources,
                  generateNarrativeAfter,
                  updatedAt: new Date().toISOString(),
                }
              : undefined,
        };
        setReports((prev) => prev.map((r) => (r.id === updated.id ? updated : r)));
        syncReportAndTemplateToCloud(updated);
      };

      for (let idx = 0; idx < pendingQueue.length; idx++) {
        if (pauseRequestedRef.current || stopRequestedRef.current) {
          const action = await waitIfPausedBetweenSteps(collectedSheets.length, totalPlanned);
          if (action === 'stop') {
            stoppedByUser = true;
            remainingSheets = pendingQueue.slice(idx);
            keepBundleAlive = true;
            saveResumeCheckpoint(remainingSheets, null);
            break;
          }
        }

        const sheetName = pendingQueue[idx];
        setBatchProgress((prev) =>
          prev.map((item, i) => (i === idx ? { ...item, status: 'running' } : item))
        );
        setSynthesisProgress(
          pauseRequestedRef.current
            ? `Đang hoàn tất bảng ${collectedSheets.length + 1}/${totalPlanned} (${sheetName}) rồi tạm dừng...`
            : `Đang chạy tiếp bảng ${collectedSheets.length + 1}/${totalPlanned}: ${sheetName}...`
        );

        const formData = new FormData();
        formData.append('academicYear', target.academicYear);
        formData.append('semesterOrBatch', target.semesterOrBatch);
        formData.append('reportType', target.reportType);
        formData.append('reportTitle', target.title);
        formData.append(
          'instructions',
          `[Đang điền riêng cho sheet/tab "${sheetName}" trong file biểu mẫu gốc. Chỉ đối chiếu và điền số liệu phù hợp với chủ đề của tab "${sheetName}"] ${target.instructions}`.trim()
        );
        formData.append('targetSheetName', sheetName);
        formData.append('strictTemplateMode', 'true');

        if (activeBundleId) {
          formData.append('sourceBundleId', activeBundleId);
          formData.append('urls', JSON.stringify([]));
        } else {
          formData.append('urls', JSON.stringify([]));
          if (matchedVaultDatasets.length > 0) {
            formData.append('masterVaultJson', JSON.stringify(matchedVaultDatasets));
          }
          if (templateFileObj) {
            formData.append('templateFile', templateFileObj);
          }
          for (const f of extraFiles) {
            formData.append('sourceFiles', f);
          }
        }

        const sheetStart = Date.now();
        try {
          const result = await runAsyncSynthesis(formData, abortController.signal);
          const durationMs = Date.now() - sheetStart;
          for (const s of result.sources) {
            dedupSourcesMap.set(`${s.kind}:${s.name}`, s);
          }
          if (result.warnings) {
            for (const w of result.warnings) {
              if (!collectedWarnings.includes(w)) collectedWarnings.push(w);
            }
          }

          const existingIdx = collectedSheets.findIndex(
            (s) => s.sheetName.trim().toLowerCase() === sheetName.trim().toLowerCase()
          );
          const nextEntry: ReportSheetData = {
            sheetName,
            columns: result.columns,
            rows: result.rows,
            executiveSummary: result.executiveSummary,
            engine: result.engine,
          };
          if (existingIdx >= 0) collectedSheets[existingIdx] = nextEntry;
          else collectedSheets.push(nextEntry);

          setBatchProgress((prev) =>
            prev.map((item, i) =>
              i === idx
                ? {
                    ...item,
                    status: 'done',
                    engine: result.engine,
                    rowCount: result.rows.length,
                    durationMs,
                  }
                : item
            )
          );

          const remainingAfter = pendingQueue.slice(idx + 1);
          saveResumeCheckpoint(remainingAfter, null);

          if (remainingAfter.length > 0 && (pauseRequestedRef.current || stopRequestedRef.current)) {
            const action = await waitIfPausedBetweenSteps(collectedSheets.length, totalPlanned);
            if (action === 'stop') {
              stoppedByUser = true;
              remainingSheets = remainingAfter;
              keepBundleAlive = true;
              break;
            }
          }

          if (remainingAfter.length > 0 && result.engine !== 'fast-algorithm') {
            const keptGoing = await sleepWithSignal(1200, abortController.signal);
            if (!keptGoing || stopRequestedRef.current) {
              stoppedByUser = true;
              remainingSheets = remainingAfter;
              keepBundleAlive = true;
              break;
            }
          }
        } catch (sheetErr) {
          if (isSynthesisAbortError(sheetErr) || stopRequestedRef.current) {
            stoppedByUser = true;
            setBatchProgress((prev) =>
              prev.map((item, i) => (i === idx ? { ...item, status: 'pending' } : item))
            );
            remainingSheets = pendingQueue.slice(idx);
            keepBundleAlive = true;
            saveResumeCheckpoint(remainingSheets, null);
            break;
          }

          const errMsg =
            sheetErr instanceof Error ? sheetErr.message : 'Lỗi khi chạy tiếp bảng này.';
          setBatchProgress((prev) =>
            prev.map((item, i) =>
              i === idx ? { ...item, status: 'error', error: errMsg } : item
            )
          );
          failedInfo = { sheetName, error: errMsg };
          remainingSheets = pendingQueue.slice(idx);
          keepBundleAlive = true;
          saveResumeCheckpoint(remainingSheets, failedInfo);
          collectedWarnings.push(
            `Tạm dừng tại bảng "${sheetName}": ${errMsg}. Các bảng đã xong trước đó vẫn được lưu an toàn.`
          );
          break;
        }
      }

      if (stoppedByUser) {
        setLastWarnings([
          `Đã ngưng chạy và giữ nguyên ${collectedSheets.length}/${totalPlanned} bảng đã hoàn tất. Thầy có thể đính kèm thêm tệp nguồn ngay ở khung bên dưới rồi chạy tiếp.`,
        ]);
        return;
      }

      if (remainingSheets.length > 0) {
        setLastWarnings(collectedWarnings.length > 0 ? collectedWarnings : undefined);
        return;
      }

      let narrativeDoc = target.narrativeReport;
      if (generateNarrativeAfter && !narrativeDoc) {
        setNarrativeStepStatus('running');
        setSynthesisProgress(
          'Đã xong toàn bộ bảng — đang soạn Báo cáo Tổng kết & Đề xuất năm sau...'
        );
        try {
          const firstSheet = collectedSheets[0];
          const combinedSummary = collectedSheets
            .map((s) => `[${s.sheetName}] ${s.executiveSummary || ''}`)
            .join(' ');
          narrativeDoc = await runAsyncNarrativeGeneration(
            {
              reportTitle: target.title,
              academicYear: target.academicYear,
              semesterOrBatch: target.semesterOrBatch,
              reportType: target.reportType,
              instructions: target.instructions,
              executiveSummary: combinedSummary,
              columns: firstSheet?.columns || [],
              rows: firstSheet?.rows || [],
              sheets: collectedSheets,
              vaultDatasets: matchedVaultDatasets.length > 0 ? matchedVaultDatasets : undefined,
            },
            abortController.signal
          );
          setNarrativeStepStatus('done');
        } catch (narrErr) {
          setNarrativeStepStatus('error');
          if (isSynthesisAbortError(narrErr) || stopRequestedRef.current) {
            collectedWarnings.push(
              'Đã hoàn tất toàn bộ bảng số liệu và ngưng ở bước viết Báo cáo Tổng kết.'
            );
          } else {
            const narrMsg =
              narrErr instanceof Error
                ? narrErr.message
                : 'Chưa soạn được phần văn bản Báo cáo Tổng kết.';
            collectedWarnings.push(
              `Đã hoàn tất tất cả các bảng số liệu, nhưng phần văn bản Tổng kết gặp lỗi: ${narrMsg}.`
            );
          }
        }
      }

      saveResumeCheckpoint([], null, narrativeDoc);
      setLastWarnings(collectedWarnings.length > 0 ? collectedWarnings : undefined);
      setCompletionEvent({
        reportId: target.id,
        hasNarrative: Boolean(narrativeDoc),
        completedAt: Date.now(),
      });
    } finally {
      if (!keepBundleAlive && activeBundleId) {
        releaseSynthesisSession(activeBundleId);
      }
      abortControllerRef.current = null;
      pauseResolverRef.current = null;
      pauseRequestedRef.current = false;
      stopRequestedRef.current = false;
      setControlState('idle');
      setNarrativeStepStatus('none');
      setIsResumingPending(false);
      setSynthesisProgress(null);
      setBatchProgress([]);
    }
  };

  const handleAppendSourcesToReport = async ({
    files,
    urls,
    instructions,
    selectedVaultIds,
    targetSheetName,
    targetSheetNames,
    activeSheetIndex,
  }: {
    files: File[];
    urls: string[];
    instructions: string;
    selectedVaultIds?: string[];
    targetSheetName?: string;
    targetSheetNames?: string[];
    activeSheetIndex?: number;
  }) => {
    if (!activeReport) return;
    setIsAppendingSources(true);
    setSynthesisProgress(null);

    try {
      const selectedDatasets =
        selectedVaultIds && selectedVaultIds.length > 0
          ? masterVault.filter((v) => selectedVaultIds.includes(v.id))
          : [];

      const dedupSourcesMap = new Map<string, ReportSourceMeta>();
      for (const s of activeReport.sources) {
        dedupSourcesMap.set(`${s.kind}:${s.name}`, s);
      }

      const sheetsQueue =
        targetSheetNames && targetSheetNames.length > 0
          ? targetSheetNames
          : targetSheetName
            ? [targetSheetName]
            : [];

      if (sheetsQueue.length > 0) {
        const storedTpl = await loadTemplateFileForReport(activeReport.id);
        if (!storedTpl) {
          throw new Error(
            'Không tìm thấy tệp biểu mẫu Excel gốc đã lưu cho báo cáo này. Cô/Thầy vui lòng tạo báo cáo mới và tải lại tệp biểu mẫu.'
          );
        }

        const existingFirstSheetName =
          activeReport.rows.find((r) => r.sheetName)?.sheetName || 'Phần 1';
        let nextSheets: ReportSheetData[] =
          activeReport.sheets && activeReport.sheets.length > 0
            ? [...activeReport.sheets]
            : [
                {
                  sheetName: existingFirstSheetName,
                  columns: activeReport.columns,
                  rows: activeReport.rows,
                  executiveSummary: activeReport.executiveSummary,
                },
              ];

        const collectedWarnings: string[] = [];
        for (let idx = 0; idx < sheetsQueue.length; idx++) {
          const sName = sheetsQueue[idx];
          setSynthesisProgress(
            sheetsQueue.length > 1
              ? `Đang cập nhật tab ${idx + 1}/${sheetsQueue.length}: ${sName}...`
              : `Đang cập nhật tab: ${sName}...`
          );

          let vaultForThisRun = selectedDatasets;
          if (selectedDatasets.length > 0) {
            const matchingVault = selectedDatasets.filter((v) =>
              sheetMatchesDomainsOrText(sName, [v.domain], v.title)
            );
            if (matchingVault.length > 0) {
              vaultForThisRun = matchingVault;
            }
          }

          const formData = new FormData();
          formData.append('academicYear', activeReport.academicYear);
          formData.append('semesterOrBatch', activeReport.semesterOrBatch);
          formData.append('reportType', activeReport.reportType);
          formData.append('reportTitle', activeReport.title);
          formData.append(
            'instructions',
            `[Cập nhật riêng cho sheet/tab "${sName}" trong biểu mẫu Excel gốc] ${instructions || activeReport.instructions || ''}`.trim()
          );
          formData.append('urls', JSON.stringify(urls));
          if (vaultForThisRun.length > 0) {
            formData.append('masterVaultJson', JSON.stringify(vaultForThisRun));
          }
          for (const file of files) {
            formData.append('sourceFiles', file);
          }
          formData.append(
            'templateFile',
            new File([storedTpl.buffer], storedTpl.fileName, {
              type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            })
          );
          formData.append('targetSheetName', sName);
          formData.append('strictTemplateMode', 'true');

          const result = await runAsyncSynthesis(formData);
          for (const s of result.sources) {
            dedupSourcesMap.set(`${s.kind}:${s.name}`, s);
          }
          if (result.warnings) {
            for (const w of result.warnings) {
              if (!collectedWarnings.includes(w)) collectedWarnings.push(w);
            }
          }

          const normTarget = sName.trim().toLowerCase();
          const existingIdx = nextSheets.findIndex(
            (s) => s.sheetName.trim().toLowerCase() === normTarget
          );
          const newSheetEntry: ReportSheetData = {
            sheetName: sName,
            columns: result.columns,
            rows: result.rows,
            executiveSummary: result.executiveSummary,
          };

          if (existingIdx >= 0) {
            nextSheets = nextSheets.map((s, sIdx) =>
              sIdx === existingIdx ? newSheetEntry : s
            );
          } else {
            nextSheets = [...nextSheets, newSheetEntry];
          }
        }

        const updatedReport: ReportRecord = {
          ...activeReport,
          updatedAt: new Date().toISOString(),
          status: 'Cần rà soát',
          hasTemplate: true,
          executiveSummary:
            nextSheets[0]?.executiveSummary || activeReport.executiveSummary,
          columns: nextSheets[0]?.columns || activeReport.columns,
          rows: nextSheets[0]?.rows || activeReport.rows,
          sheets: nextSheets,
          sources: Array.from(dedupSourcesMap.values()),
        };

        setReports((prev) =>
          prev.map((r) => (r.id === updatedReport.id ? updatedReport : r))
        );
        syncReportAndTemplateToCloud(updatedReport);
        setLastWarnings(collectedWarnings.length > 0 ? collectedWarnings : undefined);
        const totalRows = nextSheets.reduce((sum, s) => sum + s.rows.length, 0);
        setBackupNotice(
          sheetsQueue.length > 1
            ? `Đã cập nhật đồng loạt ${sheetsQueue.length} tab (${sheetsQueue.join(', ')}) — tổng ${totalRows} dòng.`
            : `Đã cập nhật phần "${sheetsQueue[0]}" (${totalRows} dòng).`
        );
        setTimeout(() => setBackupNotice(null), 4500);
        return {
          rowCount: totalRows,
          sheetCount: sheetsQueue.length,
          warnings: collectedWarnings,
        };
      }

      const formData = new FormData();
      formData.append('academicYear', activeReport.academicYear);
      formData.append('semesterOrBatch', activeReport.semesterOrBatch);
      formData.append('reportType', activeReport.reportType);
      formData.append('reportTitle', activeReport.title);
      formData.append(
        'instructions',
        instructions || activeReport.instructions || ''
      );
      formData.append('urls', JSON.stringify(urls));
      if (selectedDatasets.length > 0) {
        formData.append('masterVaultJson', JSON.stringify(selectedDatasets));
      }
      for (const file of files) {
        formData.append('sourceFiles', file);
      }

      const hasSheets = Boolean(activeReport.sheets && activeReport.sheets.length > 0);
      const safeIdx = hasSheets
        ? Math.min(activeSheetIndex ?? 0, activeReport.sheets!.length - 1)
        : 0;
      const currentSheet = hasSheets ? activeReport.sheets![safeIdx] : null;
      const currentColumns = currentSheet ? currentSheet.columns : activeReport.columns;
      const currentRows = currentSheet ? currentSheet.rows : activeReport.rows;

      if (activeReport.hasTemplate) {
        const storedTpl = await loadTemplateFileForReport(activeReport.id);
        if (storedTpl) {
          formData.append(
            'templateFile',
            new File([storedTpl.buffer], storedTpl.fileName, {
              type:
                storedTpl.mimeType ||
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            })
          );
          if (currentSheet?.sheetName && currentSheet.sheetName !== 'Bảng chính') {
            formData.append('targetSheetName', currentSheet.sheetName);
          }
          formData.append('strictTemplateMode', 'true');
        }
      }

      formData.append(
        'existingReportJson',
        JSON.stringify({
          title: currentSheet
            ? `${activeReport.title} — ${currentSheet.sheetName}`
            : activeReport.title,
          columns: currentColumns,
          rows: currentRows,
        })
      );

      const result = await runAsyncSynthesis(formData);

      const existingColById = new Map(currentColumns.map((c) => [c.id, c]));
      const mergedColumns = result.columns.map((col) => {
        const prevCol = existingColById.get(col.id);
        return prevCol && prevCol.colLetter && !col.colLetter
          ? { ...col, colLetter: prevCol.colLetter }
          : col;
      });

      const existingRowById = new Map(currentRows.map((r) => [r.id, r]));
      const mergedRows = result.rows.map((row) => {
        const prevRow = existingRowById.get(row.id);
        if (!prevRow) return row;
        return {
          ...row,
          excelRow: typeof row.excelRow === 'number' ? row.excelRow : prevRow.excelRow,
          sheetName: row.sheetName || prevRow.sheetName,
        };
      });

      for (const s of result.sources) {
        dedupSourcesMap.set(`${s.kind}:${s.name}`, s);
      }

      const finalCols = mergedColumns.length > 0 ? mergedColumns : currentColumns;
      const finalRows = mergedRows.length > 0 ? mergedRows : currentRows;

      let nextSheets = activeReport.sheets;
      if (hasSheets && activeReport.sheets) {
        nextSheets = activeReport.sheets.map((s, idx) =>
          idx === safeIdx
            ? {
                ...s,
                columns: finalCols,
                rows: finalRows,
                executiveSummary: result.executiveSummary || s.executiveSummary,
              }
            : s
        );
      }

      const updatedReport: ReportRecord = {
        ...activeReport,
        updatedAt: new Date().toISOString(),
        status: 'Cần rà soát',
        executiveSummary:
          (!hasSheets || safeIdx === 0)
            ? result.executiveSummary || activeReport.executiveSummary
            : activeReport.executiveSummary,
        columns: !hasSheets || safeIdx === 0 ? finalCols : activeReport.columns,
        rows: !hasSheets || safeIdx === 0 ? finalRows : activeReport.rows,
        sheets: nextSheets,
        sources: Array.from(dedupSourcesMap.values()),
      };

      setReports((prev) =>
        prev.map((r) => (r.id === updatedReport.id ? updatedReport : r))
      );
      syncReportAndTemplateToCloud(updatedReport);
      setLastWarnings(result.warnings);
      const yearCol = finalCols.find((c) => /\b(nam|năm)\b/i.test(c.label));
      const majorCol = finalCols.find((c) => /nganh|ngành|chuyen_nganh|chuyên ngành/i.test(`${c.id} ${c.label}`));
      const yearsFound = yearCol
        ? Array.from(
            new Set(
              finalRows
                .map((r) => (r.cells[yearCol.id]?.value || '').match(/\b(20\d{2})\b/)?.[1] || '')
                .filter(Boolean)
            )
          ).sort()
        : [];
      const majorsCount = majorCol
        ? new Set(
            finalRows
              .map((r) => (r.cells[majorCol.id]?.value || '').trim().toUpperCase())
              .filter((v) => v && v !== '—' && v !== '-')
          ).size
        : undefined;
      const yearsLabel =
        yearsFound.length >= 2
          ? `${yearsFound[0]}–${yearsFound[yearsFound.length - 1]}`
          : yearsFound.length === 1
            ? yearsFound[0]
            : undefined;
      setBackupNotice(
        `Đã đối chiếu và cập nhật đủ ${finalRows.length} dòng${majorsCount ? ` (${majorsCount} ngành)` : ''}${yearsLabel ? `, năm ${yearsLabel}` : ''}.`
      );
      setTimeout(() => setBackupNotice(null), 4500);
      return {
        rowCount: finalRows.length,
        sheetCount: 1,
        yearsLabel,
        majorsCount,
        warnings: result.warnings || [],
        engine: result.engine,
      };
    } finally {
      setIsAppendingSources(false);
      setSynthesisProgress(null);
    }
  };

  const handleGenerateNarrativeReport = async (extraGuidance?: string) => {
    const target = reportsRef.current.find((r) => r.id === activeReportIdRef.current);
    if (!target) return;

    setIsGeneratingNarrative(true);
    try {
      const vaultSourceNames = target.sources
        .filter((s) => s.kind === 'vault')
        .map((s) => s.name);
      const matchedVaultDatasets = vaultRef.current.filter((v) => {
        const exactTag = `[Kho Tổng - ${v.domain}] ${v.title} (${v.academicYear})`;
        return vaultSourceNames.some((sn) => sn === exactTag || sn.includes(v.title));
      });

      const narrativeReport = await runAsyncNarrativeGeneration({
        reportTitle: target.title,
        academicYear: target.academicYear,
        semesterOrBatch: target.semesterOrBatch,
        reportType: target.reportType,
        instructions: target.instructions,
        executiveSummary: target.executiveSummary,
        columns: target.columns,
        rows: target.rows,
        sheets: target.sheets,
        extraGuidance: extraGuidance?.trim() || undefined,
        vaultDatasets:
          matchedVaultDatasets.length > 0 ? matchedVaultDatasets : undefined,
      });

      const updated: ReportRecord = {
        ...target,
        narrativeReport,
        updatedAt: new Date().toISOString(),
      };

      setReports((prev) => prev.map((r) => (r.id === updated.id ? updated : r)));
      syncReportAndTemplateToCloud(updated);
      setCompletionEvent({
        reportId: updated.id,
        hasNarrative: true,
        completedAt: Date.now(),
      });
    } finally {
      setIsGeneratingNarrative(false);
    }
  };

  const handleSaveToMasterVault = ({
    domain,
    title,
  }: {
    domain: MasterDomain | 'auto';
    title: string;
  }) => {
    if (!activeReport) return;

    const sourceNote = `Lưu từ báo cáo: ${activeReport.title}`;
    const targetTables =
      activeReport.sheets && activeReport.sheets.length > 0
        ? activeReport.sheets.map((s) => ({
            sheetName: activeReport.sheets!.length > 1 ? s.sheetName : undefined,
            columns: s.columns,
            rows: s.rows,
          }))
        : [
            {
              sheetName: undefined,
              columns: activeReport.columns,
              rows: activeReport.rows,
            },
          ];

    const newItems: MasterDatasetRecord[] = [];
    for (const tbl of targetTables) {
      const splitItems = splitTableIntoDomainDatasets({
        baseTitle: title,
        academicYear: activeReport.academicYear,
        sheetName: tbl.sheetName,
        columns: tbl.columns,
        rows: tbl.rows,
        sourceNote,
        forcedDomain: domain,
      });
      newItems.push(...splitItems);
    }

    if (newItems.length > 0) {
      setMasterVault((prev) => [...newItems, ...prev]);
      if (authReady && cloudUser) {
        for (const item of newItems) {
          void upsertCloudVaultItem(cloudUser.uid, item).catch((err) => {
            console.error('Background vault sync failed:', err);
          });
        }
      }
      const domainList = Array.from(new Set(newItems.map((i) => i.domain))).join(', ');
      setBackupNotice(
        newItems.length > 1
          ? `Đã tự động tách & lưu ${newItems.length} bộ dữ liệu vào Kho Tổng (${domainList}).`
          : `Đã lưu "${newItems[0].title}" vào Kho Dữ liệu Tổng (Mảng: ${newItems[0].domain}).`
      );
      setTimeout(() => setBackupNotice(null), 4000);
    }
  };

  const handleAddVaultItems = (items: MasterDatasetRecord[], noticeText?: string) => {
    if (items.length === 0) return;
    setMasterVault((prev) => [...items, ...prev]);
    if (authReady && cloudUser) {
      for (const item of items) {
        void upsertCloudVaultItem(cloudUser.uid, item).catch((err) => {
          console.error('Background vault sync failed:', err);
        });
      }
    }
    const domainList = Array.from(new Set(items.map((i) => i.domain))).join(', ');
    setBackupNotice(
      noticeText ||
        `Đã phân tích & lưu ${items.length} bộ dữ liệu theo chủ đề vào Kho Tổng (${domainList}).`
    );
    setTimeout(() => setBackupNotice(null), 5000);
  };

  const handleDeleteVaultItem = (id: string) => {
    setMasterVault((prev) => prev.filter((item) => item.id !== id));
    if (authReady && cloudUser) {
      void deleteCloudVaultItem(cloudUser.uid, id).catch((err) => {
        console.error('Background vault delete failed:', err);
      });
    }
  };

  const handleAddSavedTemplates = async (
    entries: Array<{ meta: SavedReportTemplate; file: File }>
  ) => {
    if (entries.length === 0) return;
    for (const entry of entries) {
      await saveLibraryTemplateBinary(entry.meta.id, entry.file);
    }
    const newMetas = entries.map((e) => e.meta);
    setSavedTemplates((prev) => [...newMetas, ...prev]);

    if (authReady && cloudUser) {
      for (const meta of newMetas) {
        void upsertCloudSavedTemplate(cloudUser.uid, meta).catch((err) => {
          console.error('Background saved template sync failed:', err);
        });
      }
    }

    setBackupNotice(
      entries.length > 1
        ? `Đã nạp nhanh ${entries.length} mẫu báo cáo vào Thư viện Kho Tổng.`
        : `Đã lưu mẫu báo cáo "${entries[0].meta.name}" vào Thư viện Kho Tổng.`
    );
    setTimeout(() => setBackupNotice(null), 4000);
  };

  const handleDeleteSavedTemplate = (id: string) => {
    setSavedTemplates((prev) => prev.filter((item) => item.id !== id));
    void deleteLibraryTemplateBinary(id);
    if (authReady && cloudUser) {
      void deleteCloudSavedTemplate(cloudUser.uid, id).catch((err) => {
        console.error('Background saved template delete failed:', err);
      });
    }
  };

  const handleSaveCustomPreset = async (
    preset: CustomReportPreset,
    attachedFile: File | null
  ) => {
    let finalPreset = preset;
    if (attachedFile) {
      const tplId = `tpl_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
      const meta: SavedReportTemplate = {
        id: tplId,
        name: preset.title,
        category: preset.defaultReportType,
        fileName: attachedFile.name,
        mimeType: attachedFile.type || 'application/octet-stream',
        size: attachedFile.size,
        notes: `Mẫu biểu đính kèm của "${preset.title}" (${preset.unitName})`,
        updatedAt: new Date().toISOString(),
      };
      await handleAddSavedTemplates([{ meta, file: attachedFile }]);
      finalPreset = {
        ...preset,
        linkedTemplateId: tplId,
        linkedTemplateName: attachedFile.name,
      };
    }

    setCustomPresets((prev) => {
      const idx = prev.findIndex((p) => p.id === finalPreset.id);
      return idx >= 0
        ? prev.map((p) => (p.id === finalPreset.id ? finalPreset : p))
        : [finalPreset, ...prev];
    });

    if (authReady && cloudUser) {
      void upsertCloudCustomPreset(cloudUser.uid, finalPreset).catch((err) => {
        console.error('Background custom preset sync failed:', err);
      });
    }
  };

  const handleDeleteCustomPreset = (id: string) => {
    setCustomPresets((prev) => prev.filter((p) => p.id !== id));

    if (authReady && cloudUser) {
      void deleteCloudCustomPreset(cloudUser.uid, id).catch((err) => {
        console.error('Background custom preset delete failed:', err);
      });
    }
  };

  const handleRunCustomPreset = (preset: CustomReportPreset) => {
    setSynthesisError(null);
    setLastWarnings(undefined);
    setCompletionEvent(null);
    setBuilderPrefill({
      reportType: preset.defaultReportType,
      reportTitle: preset.title,
      instructions: preset.defaultInstructions,
      templateName: preset.linkedTemplateName,
    });
    if (preset.linkedTemplateId) {
      setPreselectedLibraryTemplateId(preset.linkedTemplateId);
    } else {
      setPreselectedLibraryTemplateId(null);
    }
    setMode('create');
  };

  const handleUseSavedTemplateInCreate = (templateId: string) => {
    setSynthesisError(null);
    setLastWarnings(undefined);
    setCompletionEvent(null);
    setPreselectedLibraryTemplateId(templateId);
    setMode('create');
  };

  const handleUpdateReport = (updated: ReportRecord) => {
    setReports((prev) => prev.map((r) => (r.id === updated.id ? updated : r)));
    syncReportAndTemplateToCloud(updated);
  };

  const handleExplicitSaveToHistory = (updated: ReportRecord) => {
    setReports((prev) => {
      const exists = prev.some((r) => r.id === updated.id);
      const next = exists
        ? prev.map((r) => (r.id === updated.id ? updated : r))
        : [updated, ...prev];
      void saveWorkspaceBucketToLargeStorage('reports', next);
      return next;
    });
    syncReportAndTemplateToCloud(updated);
  };

  const handleRenameReport = (id: string, newTitle: string) => {
    const now = new Date().toISOString();
    let renamed: ReportRecord | null = null;
    setReports((prev) =>
      prev.map((r) => {
        if (r.id === id) {
          renamed = { ...r, title: newTitle, updatedAt: now };
          return renamed;
        }
        return r;
      })
    );
    if (renamed) {
      syncReportAndTemplateToCloud(renamed);
    }
  };

  const handleDuplicateReport = (id: string) => {
    const source = reports.find((r) => r.id === id);
    if (!source) return;
    const now = new Date().toISOString();
    const bumpedYear = nextAcademicYear(source.academicYear);
    const cloned: ReportRecord = {
      ...JSON.parse(JSON.stringify(source)),
      id: `rep_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
      title: `${source.title} (Mẫu ${bumpedYear})`,
      academicYear: bumpedYear,
      status: 'Cần rà soát',
      createdAt: now,
      updatedAt: now,
    };
    setReports((prev) => [cloned, ...prev]);
    void cloneTemplateFileForReport(id, cloned.id).then(() => {
      syncReportAndTemplateToCloud(cloned);
    });
    setActiveReportId(cloned.id);
    setLastWarnings(undefined);
    setCompletionEvent(null);
    setMode('view');
  };

  const handleDeleteReport = (id: string) => {
    void deleteTemplateFileForReport(id);
    if (authReady && cloudUser) {
      void deleteCloudReport(cloudUser.uid, id).catch((err) => {
        console.error('Background report delete failed:', err);
      });
    }
    setReports((prev) => {
      const remaining = prev.filter((r) => r.id !== id);
      if (activeReportId === id) {
        setActiveReportId(null);
        setMode('home');
      }
      return remaining;
    });
  };

  const handleExportBackup = async () => {
    const [templates, libBinaries] = await Promise.all([
      exportAllStoredTemplates(),
      exportAllLibraryTemplates(),
    ]);
    exportBackupJson(reports, masterVault, templates, savedTemplates, libBinaries);
    setBackupNotice(
      `Đã xuất sao lưu ${reports.length} báo cáo, ${masterVault.length} bộ Kho Tổng, ${savedTemplates.length} mẫu báo cáo và ${templates.length} tệp gốc ra tệp JSON.`
    );
    setTimeout(() => setBackupNotice(null), 4000);
  };

  const handleImportBackup = async (file: File) => {
    try {
      const text = await file.text();
      const {
        reports: importedReports,
        masterVault: importedVault,
        templates: importedTemplates,
        savedTemplates: importedSavedTemplates,
        savedTemplateBinaries: importedSavedTemplateBinaries,
      } = parseImportedBackupJson(text);
      if (
        importedReports.length === 0 &&
        importedVault.length === 0 &&
        importedSavedTemplates.length === 0
      ) {
        setBackupNotice('Tệp JSON không chứa dữ liệu báo cáo, Kho Tổng hoặc Mẫu báo cáo hợp lệ.');
        setTimeout(() => setBackupNotice(null), 3500);
        return;
      }

      let restoredTemplates = 0;
      if (importedTemplates.length > 0) {
        restoredTemplates = await importStoredTemplates(importedTemplates);
      }

      let restoredLibTemplates = 0;
      if (importedSavedTemplateBinaries.length > 0) {
        restoredLibTemplates = await importLibraryTemplates(importedSavedTemplateBinaries);
      }

      if (importedReports.length > 0) {
        setReports((prev) => {
          const byId = new Map<string, ReportRecord>();
          for (const r of prev) byId.set(r.id, r);
          for (const r of importedReports) byId.set(r.id, r);
          return Array.from(byId.values()).sort(
            (a, b) => new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime()
          );
        });
        setActiveReportId(importedReports[0].id);
        setMode('view');
      }

      if (importedVault.length > 0) {
        setMasterVault((prev) => {
          const byId = new Map<string, MasterDatasetRecord>();
          for (const v of prev) byId.set(v.id, v);
          for (const v of importedVault) byId.set(v.id, v);
          return Array.from(byId.values()).sort(
            (a, b) => new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime()
          );
        });
      }

      if (importedSavedTemplates.length > 0) {
        setSavedTemplates((prev) => {
          const byId = new Map<string, SavedReportTemplate>();
          for (const t of prev) byId.set(t.id, t);
          for (const t of importedSavedTemplates) byId.set(t.id, t);
          return Array.from(byId.values()).sort(
            (a, b) => new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime()
          );
        });
      }

      if (authReady && cloudUser) {
        for (const r of importedReports) {
          void upsertCloudReport(cloudUser.uid, r).catch(() => {});
        }
        for (const v of importedVault) {
          void upsertCloudVaultItem(cloudUser.uid, v).catch(() => {});
        }
        for (const t of importedTemplates) {
          void upsertCloudTemplate(cloudUser.uid, t).catch(() => {});
        }
        for (const st of importedSavedTemplates) {
          const bin = importedSavedTemplateBinaries.find((b) => b.reportId === st.id) || null;
          void upsertCloudSavedTemplate(cloudUser.uid, st, bin).catch(() => {});
        }
      }

      setBackupNotice(
        `Đã khôi phục ${importedReports.length} báo cáo, ${importedVault.length} bộ Kho Tổng, ${importedSavedTemplates.length} mẫu báo cáo${
          restoredTemplates + restoredLibTemplates > 0
            ? ` (${restoredTemplates + restoredLibTemplates} tệp gốc)`
            : ''
        }.`
      );
      setTimeout(() => setBackupNotice(null), 4000);
    } catch (err) {
      setBackupNotice(
        err instanceof Error ? err.message : 'Không thể đọc tệp sao lưu JSON.'
      );
      setTimeout(() => setBackupNotice(null), 4000);
    }
  };

  if (!authReady) {
    return (
      <AccessGateScreen
        mode="loading"
        onSignIn={() => void handleSignInCloud()}
        onSignOut={() => void handleSignOutCloud()}
        onRefreshStatus={() => {}}
      />
    );
  }

  if (!cloudUser) {
    return (
      <AccessGateScreen
        mode="signed-out"
        errorMessage={cloudSyncError}
        isSigningIn={isCloudSyncing}
        onSignIn={() => void handleSignInCloud()}
        onSignOut={() => void handleSignOutCloud()}
        onRefreshStatus={() => {}}
      />
    );
  }

  if (isCheckingAccess && !accessRecord) {
    return (
      <AccessGateScreen
        mode="loading"
        userEmail={cloudUser.email}
        userName={cloudUser.displayName}
        onSignIn={() => void handleSignInCloud()}
        onSignOut={() => void handleSignOutCloud()}
        onRefreshStatus={() => void verifyAndBootstrapAccess(cloudUser, false)}
      />
    );
  }

  if (accessError && !accessRecord) {
    return (
      <AccessGateScreen
        mode="error"
        userEmail={cloudUser.email}
        userName={cloudUser.displayName}
        errorMessage={accessError}
        onSignIn={() => void handleSignInCloud()}
        onSignOut={() => void handleSignOutCloud()}
        onRefreshStatus={() => void verifyAndBootstrapAccess(cloudUser, false)}
      />
    );
  }

  if (!isSchoolAdmin && accessRecord && accessRecord.status === 'Chờ duyệt') {
    return (
      <AccessGateScreen
        mode="pending"
        userEmail={cloudUser.email}
        userName={cloudUser.displayName}
        record={accessRecord}
        onSignIn={() => void handleSignInCloud()}
        onSignOut={() => void handleSignOutCloud()}
        onRefreshStatus={() => void verifyAndBootstrapAccess(cloudUser, false)}
        onSavePendingInfo={handleSavePendingAccessInfo}
      />
    );
  }

  if (!isSchoolAdmin && accessRecord && accessRecord.status === 'Đã khóa') {
    return (
      <AccessGateScreen
        mode="locked"
        userEmail={cloudUser.email}
        userName={cloudUser.displayName}
        record={accessRecord}
        onSignIn={() => void handleSignInCloud()}
        onSignOut={() => void handleSignOutCloud()}
        onRefreshStatus={() => void verifyAndBootstrapAccess(cloudUser, false)}
      />
    );
  }

  return (
    <div className="flex min-h-screen bg-[var(--theme-bg)] text-[#0F172A]">
      <HistorySidebar
        reports={reports}
        activeReportId={mode === 'view' ? activeReportId : null}
        activeView={mode}
        vaultCount={masterVault.length}
        customPresets={customPresets}
        onAddCustomPreset={() => {
          setEditingPreset(null);
          setIsPresetModalOpen(true);
        }}
        onRunCustomPreset={handleRunCustomPreset}
        onGoHome={() => {
          setSynthesisError(null);
          setLastWarnings(undefined);
          setCompletionEvent(null);
          setMode('home');
        }}
        onSelectReport={(id) => {
          setActiveReportId(id);
          setLastWarnings(undefined);
          setCompletionEvent(null);
          setMode('view');
        }}
        onNewReport={() => {
          setSynthesisError(null);
          setLastWarnings(undefined);
          setCompletionEvent(null);
          setMode('create');
        }}
        onOpenVault={() => {
          setSynthesisError(null);
          setCompletionEvent(null);
          setMode('vault');
        }}
        onOpenLifecycle={() => {
          setSynthesisError(null);
          setCompletionEvent(null);
          setLastWarnings(undefined);
          setMode('lifecycle');
        }}
        onOpenSurvey={() => {
          setSynthesisError(null);
          setCompletionEvent(null);
          setLastWarnings(undefined);
          setMode('survey');
        }}
        onOpenSubmissions={() => {
          setSynthesisError(null);
          setCompletionEvent(null);
          setLastWarnings(undefined);
          setMode('submissions');
          if (cloudUser) void refreshSubmissions(cloudUser, isSchoolAdmin);
        }}
        onOpenAccounts={() => {
          setSynthesisError(null);
          setCompletionEvent(null);
          setLastWarnings(undefined);
          setMode('accounts');
          void refreshAccessAdminData();
        }}
        isSchoolAdmin={isSchoolAdmin}
        submissionsPendingCount={
          submissions.filter((s) =>
            isSchoolAdmin
              ? s.submissionStatus === 'Đã nộp lên Trường'
              : s.submissionStatus === 'Cần bổ sung'
          ).length
        }
        pendingAccountsCount={
          accessUsersList.filter((u) => u.status === 'Chờ duyệt').length
        }
        onRenameReport={handleRenameReport}
        onDuplicateReport={handleDuplicateReport}
        onDeleteReport={handleDeleteReport}
        onExportBackup={handleExportBackup}
        onImportBackup={handleImportBackup}
        cloudUserEmail={cloudUser?.email || null}
        cloudUserName={cloudUser?.displayName || null}
        isCloudSyncing={isCloudSyncing}
        lastCloudSyncAt={lastCloudSyncAt}
        cloudSyncError={cloudSyncError}
        onSignInCloud={handleSignInCloud}
        onSignOutCloud={handleSignOutCloud}
        onSyncNow={() => {
          if (cloudUser) void runCloudSyncForUser(cloudUser, true);
        }}
        storageUsage={storageUsage}
        isOpenMobile={isSidebarMobileOpen}
        onCloseMobile={() => setIsSidebarMobileOpen(false)}
      />

      <div className="flex min-w-0 flex-1 flex-col">
        {/* Clean Top Header Bar */}
        <header className="sticky top-0 z-30 flex h-14 items-center justify-between gap-4 border-b border-slate-200 bg-white px-4 sm:px-6">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setIsSidebarMobileOpen(true)}
              className="rounded-md p-1.5 text-slate-600 hover:bg-slate-100 lg:hidden"
              aria-label="Mở danh sách lịch sử"
            >
              <Menu className="h-5 w-5" />
            </button>
            {(mode !== 'home' || previousNavEntry !== null) && (
              <div className="flex items-center gap-1 shrink-0">
                <button
                  type="button"
                  onClick={handleGoBack}
                  className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs font-semibold text-slate-700 hover:bg-slate-50 hover:text-slate-900 whitespace-nowrap shrink-0"
                  title={backButtonTooltip}
                  aria-label={backButtonTooltip}
                >
                  <ArrowLeft className="h-3.5 w-3.5 shrink-0" />
                  <span>Quay lại</span>
                </button>
                {mode !== 'home' && (
                  <button
                    type="button"
                    onClick={() => {
                      setSynthesisError(null);
                      setLastWarnings(undefined);
                      setCompletionEvent(null);
                      setMode('home');
                    }}
                    className="inline-flex items-center gap-1 rounded-md px-2 py-1 text-xs font-semibold text-[#1E3A8A] hover:bg-[#EEF4FF] whitespace-nowrap shrink-0"
                    title="Quay về Trang chủ lựa chọn"
                  >
                    <Home className="h-3.5 w-3.5 shrink-0" />
                    <span className="hidden sm:inline">Trang chủ</span>
                  </button>
                )}
              </div>
            )}
            <span className="truncate text-sm font-semibold text-slate-800">
              {mode === 'home'
                ? 'Phòng Sau đại học / Trang chủ lựa chọn'
                : mode === 'vault'
                  ? 'Phòng Sau đại học / Kho Dữ liệu Tổng (6 mảng)'
                  : mode === 'lifecycle'
                    ? 'Phòng Sau đại học / Toàn trình Tuyển sinh – Bảo vệ'
                    : mode === 'survey'
                      ? 'Phòng Sau đại học / Khảo sát người học'
                      : mode === 'submissions'
                        ? isSchoolAdmin
                          ? 'Trường ĐHSP TP.HCM / Báo cáo các đơn vị nộp lên Trường'
                          : 'Đơn vị / Báo cáo đã nộp lên Trường'
                        : mode === 'accounts'
                          ? 'Quản trị / Quản lý Tài khoản & Nhật ký vào/ra'
                          : mode === 'view' && activeReport
                            ? `Phòng Sau đại học / ${activeReport.title}`
                            : 'Phòng Sau đại học / Tổng hợp Báo cáo mới'}
            </span>
          </div>

          <div className="flex items-center gap-2.5 shrink-0">
            {/* Cloud Account Sync Pill/Button */}
            {cloudUser ? (
              <button
                type="button"
                disabled={isCloudSyncing}
                onClick={() => void runCloudSyncForUser(cloudUser, true)}
                title={`Đang đồng bộ tài khoản ${cloudUser.email} — Bấm để đồng bộ ngay`}
                className="hidden sm:inline-flex items-center gap-1.5 rounded-lg border border-emerald-200 bg-emerald-50 px-2.5 py-1.5 text-xs font-medium text-emerald-800 hover:bg-emerald-100 disabled:opacity-60 whitespace-nowrap"
              >
                {isCloudSyncing ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin shrink-0" />
                ) : (
                  <Cloud className="h-3.5 w-3.5 shrink-0" />
                )}
                <span className="max-w-[140px] truncate">{cloudUser.email}</span>
                <RefreshCw className="h-3 w-3 opacity-70 shrink-0" />
              </button>
            ) : (
              <button
                type="button"
                disabled={isCloudSyncing}
                onClick={() => void handleSignInCloud()}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50 disabled:opacity-60 whitespace-nowrap"
              >
                {isCloudSyncing ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin shrink-0" />
                ) : (
                  <LogIn className="h-3.5 w-3.5 text-[var(--theme-primary)] shrink-0" />
                )}
                <span className="hidden sm:inline">Đăng nhập đồng bộ</span>
                <span className="sm:hidden">Đồng bộ</span>
              </button>
            )}

            {/* Theme Switcher */}
            <div
              className="flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1"
              title={`Chủ đề màu: ${currentThemeInfo.name} — ${currentThemeInfo.description}`}
            >
              <Palette className="h-3.5 w-3.5 text-slate-500 shrink-0" />
              <span className="hidden md:inline text-[11px] font-medium text-slate-600 mr-1 whitespace-nowrap">
                {currentThemeInfo.name}
              </span>
              <div className="flex items-center gap-1">
                {THEME_OPTIONS.map((opt) => {
                  const selected = opt.id === theme;
                  return (
                    <button
                      key={opt.id}
                      type="button"
                      onClick={() => {
                        setTheme(opt.id);
                        if (authReady && cloudUser) {
                          void updateCloudUserTheme(cloudUser, opt.id).catch(() => {});
                        }
                      }}
                      title={`${opt.name} (${opt.description})`}
                      aria-label={`Chọn chủ đề ${opt.name}`}
                      className={`h-4 w-4 rounded-full transition-transform ${
                        selected
                          ? 'scale-110 ring-2 ring-slate-900 ring-offset-1'
                          : 'opacity-75 hover:opacity-100 hover:scale-105'
                      }`}
                      style={{ backgroundColor: opt.swatch }}
                    />
                  );
                })}
              </div>
            </div>

            {/* Support & Bug Report Button */}
            <button
              type="button"
              onClick={() => {
                setIsSupportModalOpen(true);
                if (cloudUser) void refreshSupportTickets(cloudUser, isSchoolAdmin);
              }}
              title="Trung tâm Hỗ trợ, Hướng dẫn & Báo lỗi"
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-semibold text-slate-700 hover:border-[#1E3A8A]/40 hover:bg-[#EEF4FF] hover:text-[#1E3A8A] whitespace-nowrap shrink-0"
            >
              <LifeBuoy className="h-3.5 w-3.5 text-[#1E3A8A] shrink-0" />
              <span className="hidden md:inline">Hỗ trợ</span>
              {isSchoolAdmin &&
                supportTickets.filter((t) => t.status === 'Mới gửi').length > 0 && (
                  <span className="font-mono-num rounded bg-rose-700 px-1.5 py-0.5 text-[10px] font-bold leading-none text-white">
                    {supportTickets.filter((t) => t.status === 'Mới gửi').length}
                  </span>
                )}
            </button>

            {(mode === 'view' || mode === 'vault' || mode === 'lifecycle' || mode === 'survey') && (
              <button
                type="button"
                onClick={() => {
                  setSynthesisError(null);
                  setBuilderPrefill(null);
                  setCompletionEvent(null);
                  setMode('create');
                }}
                className="rounded-lg bg-[var(--theme-primary)] px-3.5 py-1.5 text-xs font-semibold text-white transition-colors hover:bg-[var(--theme-primary-hover)] whitespace-nowrap"
              >
                Tạo báo cáo mới
              </button>
            )}
          </div>
        </header>

        {/* Offline / Daily Firestore Quota Notice */}
        {cloudQuotaLimited && (
          <div className="mt-4 w-full px-4 sm:px-6 lg:px-8">
            <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-amber-300 bg-amber-50 px-4 py-2.5 text-xs font-medium text-amber-950">
              <span>
                {cloudOfflineReason === 'network'
                  ? 'Kết nối mạng tới máy chủ đám mây tạm gián đoạn — Thầy vẫn làm việc bình thường trên dữ liệu đã lưu ở máy này.'
                  : 'Đang làm việc ở chế độ dữ liệu trên máy (đám mây tạm hết hạn mức đọc miễn phí hôm nay — tự mở lại khoảng 14h–15h giờ VN). Báo cáo và Kho Tổng vẫn lưu an toàn trên máy này.'}
              </span>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={() => {
                    if (cloudUser) void runCloudSyncForUser(cloudUser, true);
                  }}
                  className="rounded-md border border-amber-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-amber-900 hover:bg-amber-100 whitespace-nowrap"
                >
                  Thử đồng bộ lại
                </button>
                <button
                  type="button"
                  onClick={() => setCloudQuotaLimited(false)}
                  className="rounded-md px-2 py-1 text-[11px] font-medium text-amber-800 hover:bg-amber-100 whitespace-nowrap"
                >
                  Ẩn
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Browser Storage Quota Warning */}
        {storageWarning && (
          <div className="mt-4 w-full px-4 sm:px-6 lg:px-8">
            <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-amber-300 bg-amber-50 px-4 py-2.5 text-xs font-medium text-amber-950">
              <span>{storageWarning}</span>
              <button
                type="button"
                onClick={() => setStorageWarning(null)}
                className="rounded-md border border-amber-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-amber-900 hover:bg-amber-100 whitespace-nowrap shrink-0"
              >
                Đã hiểu
              </button>
            </div>
          </div>
        )}

        {/* Backup / Vault / Append Toast */}
        {backupNotice && (
          <div className="mt-4 w-full px-4 sm:px-6 lg:px-8">
            <div className="rounded-lg border border-[var(--theme-primary)]/25 bg-[var(--theme-primary-soft)] px-4 py-2.5 text-xs font-medium text-[var(--theme-primary-text)]">
              {backupNotice}
            </div>
          </div>
        )}

        {/* Main Workspace Viewport */}
        <main className="w-full min-w-0 flex-1 px-4 py-5 sm:px-6 lg:px-8">
          {mode === 'home' ? (
            <HomeLaunchpad
              reports={reports}
              vaultCount={masterVault.length}
              templateCount={savedTemplates.length}
              customPresets={customPresets}
              userEmail={cloudUser?.email || null}
              onAddCustomPreset={() => {
                setEditingPreset(null);
                setIsPresetModalOpen(true);
              }}
              onEditCustomPreset={(preset) => {
                setEditingPreset(preset);
                setIsPresetModalOpen(true);
              }}
              onRunCustomPreset={handleRunCustomPreset}
              onStartCreate={() => {
                setSynthesisError(null);
                setBuilderPrefill(null);
                setLastWarnings(undefined);
                setCompletionEvent(null);
                setMode('create');
              }}
              onOpenVault={() => {
                setSynthesisError(null);
                setCompletionEvent(null);
                setMode('vault');
              }}
              onOpenLifecycle={() => {
                setSynthesisError(null);
                setCompletionEvent(null);
                setLastWarnings(undefined);
                setMode('lifecycle');
              }}
              onOpenSurvey={() => {
                setSynthesisError(null);
                setCompletionEvent(null);
                setLastWarnings(undefined);
                setMode('survey');
              }}
              onOpenSubmissions={() => {
                setSynthesisError(null);
                setCompletionEvent(null);
                setLastWarnings(undefined);
                setMode('submissions');
                if (cloudUser) void refreshSubmissions(cloudUser, isSchoolAdmin);
              }}
              isSchoolAdmin={isSchoolAdmin}
              submissionsCount={submissions.length}
              pendingSubmissionsCount={
                submissions.filter((s) => s.submissionStatus === 'Đã nộp lên Trường').length
              }
              onSelectReport={(id) => {
                setActiveReportId(id);
                setLastWarnings(undefined);
                setCompletionEvent(null);
                setMode('view');
              }}
            />
          ) : mode === 'vault' ? (
            <MasterVaultView
              vaultItems={masterVault}
              savedTemplates={savedTemplates}
              onDeleteVaultItem={handleDeleteVaultItem}
              onAddVaultItems={handleAddVaultItems}
              onAddSavedTemplates={handleAddSavedTemplates}
              onDeleteSavedTemplate={handleDeleteSavedTemplate}
              onUseSavedTemplateInCreate={handleUseSavedTemplateInCreate}
              onSynthesizeMasterReport={handleSubmitSynthesis}
              isSynthesizing={isSynthesizing}
              progressMessage={synthesisProgress}
              errorMessage={synthesisError}
              onGoCreateNew={() => {
                setSynthesisError(null);
                setBuilderPrefill(null);
                setMode('create');
              }}
              onOpenLifecycle={() => {
                setSynthesisError(null);
                setCompletionEvent(null);
                setLastWarnings(undefined);
                setMode('lifecycle');
              }}
            />
          ) : mode === 'lifecycle' ? (
            <LifecycleReportView
              vaultItems={masterVault}
              onOpenVault={() => {
                setSynthesisError(null);
                setCompletionEvent(null);
                setMode('vault');
              }}
              onReportCreated={(report, openNarrative) => {
                setReports((prev) => [report, ...prev]);
                syncReportAndTemplateToCloud(report);
                setActiveReportId(report.id);
                setLastWarnings(undefined);
                setCompletionEvent({
                  reportId: report.id,
                  hasNarrative: openNarrative && Boolean(report.narrativeReport),
                  completedAt: Date.now(),
                });
                setMode('view');
              }}
            />
          ) : mode === 'survey' ? (
            <SurveyReportView
              vaultItems={masterVault}
              onSaveToHistory={(report) => {
                setReports((prev) => [report, ...prev]);
                syncReportAndTemplateToCloud(report);
              }}
            />
          ) : mode === 'submissions' ? (
            <SchoolSubmissionsView
              submissions={submissions}
              isLoading={isLoadingSubmissions}
              error={submissionsError}
              isSignedIn={Boolean(cloudUser)}
              userEmail={cloudUser?.email || null}
              isSchoolAdmin={isSchoolAdmin}
              onSignIn={() => void handleSignInCloud()}
              onRefresh={() => {
                if (cloudUser) void refreshSubmissions(cloudUser, isSchoolAdmin);
              }}
              onReviewSubmission={handleReviewSubmission}
              onWithdrawSubmission={handleWithdrawSubmission}
            />
          ) : mode === 'accounts' && isSchoolAdmin && cloudUser ? (
            <AccessManagementView
              currentAdminUid={cloudUser.uid}
              users={accessUsersList}
              logs={accessLogsList}
              preapprovedEmails={preapprovedEmails}
              isLoading={isLoadingAccessAdmin}
              errorMessage={accessAdminError}
              hasMoreLogs={hasMoreAccessLogs}
              isLoadingMoreLogs={isLoadingMoreLogs}
              onLoadMoreLogs={handleLoadMoreAccessLogs}
              onRefresh={refreshAccessAdminData}
              onApprove={handleApproveAccount}
              onLock={handleLockAccount}
              onUnlock={handleUnlockAccount}
              onUpdateUnit={handleUpdateAccountUnit}
              onDelete={handleDeleteAccount}
              onAddPreapprovedEmails={handleAddPreapprovedEmails}
              onDeletePreapprovedEmail={handleDeletePreapprovedEmail}
            />
          ) : mode === 'view' && activeReport ? (
            <ReconciliationView
              key={activeReport.id}
              report={activeReport}
              warnings={lastWarnings}
              completionEvent={completionEvent}
              onDismissCompletionNotice={() => setCompletionEvent(null)}
              vaultItems={masterVault}
              onUpdateReport={handleUpdateReport}
              onExplicitSaveToHistory={handleExplicitSaveToHistory}
              onCreateNew={() => {
                setSynthesisError(null);
                setLastWarnings(undefined);
                setBuilderPrefill(null);
                setCompletionEvent(null);
                setMode('create');
              }}
              onBackToBuilder={() => {
                const cur = reportsRef.current.find((r) => r.id === activeReportIdRef.current);
                if (cur) {
                  const vaultSourceNames = cur.sources
                    .filter((s) => s.kind === 'vault')
                    .map((s) => s.name);
                  const matchedVaultIds =
                    vaultSourceNames.length > 0
                      ? vaultRef.current
                          .filter((v) => {
                            const exactTag = `[Kho Tổng - ${v.domain}] ${v.title} (${v.academicYear})`;
                            return vaultSourceNames.some(
                              (sn) => sn === exactTag || sn.includes(v.title)
                            );
                          })
                          .map((v) => v.id)
                      : undefined;

                  setBuilderPrefill({
                    sourceReportId: cur.id,
                    academicYear: cur.academicYear,
                    semesterOrBatch: cur.semesterOrBatch,
                    reportType: cur.reportType,
                    reportTitle: cur.title,
                    instructions: cur.instructions,
                    selectedVaultIds:
                      matchedVaultIds && matchedVaultIds.length > 0
                        ? matchedVaultIds
                        : undefined,
                    templateName: cur.templateName,
                    targetSheetNames: cur.sheets
                      ?.map((s) => s.sheetName)
                      .filter((n) => Boolean(n) && n !== 'Bảng chính'),
                    generateNarrativeReport: Boolean(cur.narrativeReport),
                  });
                }
                setSynthesisError(null);
                setCompletionEvent(null);
                setMode('create');
              }}
              onAppendSources={handleAppendSourcesToReport}
              isAppendingSources={isAppendingSources}
              appendingProgress={synthesisProgress}
              onGenerateNarrativeReport={handleGenerateNarrativeReport}
              isGeneratingNarrative={isGeneratingNarrative}
              onSaveToMasterVault={handleSaveToMasterVault}
              onResumePendingSheets={handleResumePendingSheets}
              isResumingPending={isResumingPending}
              resumingProgress={synthesisProgress}
              resumeBatchProgress={batchProgress}
              resumeControlState={controlState}
              resumeNarrativeStatus={narrativeStepStatus}
              onPauseSynthesis={handlePauseSynthesis}
              onResumePausedSynthesis={handleResumePausedSynthesis}
              onStopSynthesis={handleStopSynthesis}
              onOpenSubmitToSchool={() => void handleOpenSubmitToSchool(activeReport)}
            />
          ) : (
            <ReportBuilderForm
              onSubmitSynthesis={handleSubmitSynthesis}
              isSynthesizing={isSynthesizing}
              progressMessage={synthesisProgress}
              batchProgress={batchProgress}
              controlState={controlState}
              narrativeStepStatus={narrativeStepStatus}
              onPauseSynthesis={handlePauseSynthesis}
              onResumePausedSynthesis={handleResumePausedSynthesis}
              onStopSynthesis={handleStopSynthesis}
              stoppedNotice={builderStoppedNotice}
              onDismissStoppedNotice={() => setBuilderStoppedNotice(null)}
              onOpenStoppedReport={(reportId) => {
                setBuilderStoppedNotice(null);
                setActiveReportId(reportId);
                setMode('view');
              }}
              errorMessage={synthesisError}
              vaultItems={masterVault}
              onAddVaultItems={handleAddVaultItems}
              savedTemplates={savedTemplates}
              preselectedLibraryTemplateId={preselectedLibraryTemplateId}
              onConsumedPreselectedTemplate={() => setPreselectedLibraryTemplateId(null)}
              initialValues={builderPrefill}
              onClearInitialValues={() => setBuilderPrefill(null)}
            />
          )}
        </main>

        <footer className="flex flex-wrap items-center justify-center gap-x-3 gap-y-1 border-t border-slate-200/80 bg-white/70 px-4 py-2 text-center text-[11px] text-slate-500 sm:px-6">
          <span>© 2026 Phòng Sau Đại học - Trường Đại học Sư phạm TP. Hồ Chí Minh.</span>
          <span aria-hidden="true" className="hidden sm:inline text-slate-300">|</span>
          <button
            type="button"
            onClick={() => {
              setIsSupportModalOpen(true);
              if (cloudUser) void refreshSupportTickets(cloudUser, isSchoolAdmin);
            }}
            className="inline-flex items-center gap-1 font-semibold text-[#1E3A8A] hover:underline whitespace-nowrap"
          >
            <LifeBuoy className="h-3 w-3" />
            <span>Hỗ trợ &amp; Báo lỗi</span>
          </button>
        </footer>
      </div>

      <CustomReportPresetModal
        isOpen={isPresetModalOpen}
        editingPreset={editingPreset}
        savedTemplates={savedTemplates}
        onClose={() => {
          setIsPresetModalOpen(false);
          setEditingPreset(null);
        }}
        onSave={handleSaveCustomPreset}
        onDelete={handleDeleteCustomPreset}
      />

      {submitModalReport && (
        <SubmitToSchoolModal
          isOpen={Boolean(submitModalReport)}
          onClose={() => {
            setSubmitModalReport(null);
            setExistingSubmissionForModal(null);
          }}
          report={submitModalReport}
          isSignedIn={Boolean(cloudUser)}
          userEmail={cloudUser?.email || null}
          existingSubmission={existingSubmissionForModal}
          isLoadingExisting={isLoadingExistingSubmission}
          onSignIn={() => void handleSignInCloud()}
          onSubmit={handleSubmitToSchool}
        />
      )}

      <SupportCenterModal
        isOpen={isSupportModalOpen}
        onClose={() => setIsSupportModalOpen(false)}
        pageContext={
          mode === 'home'
            ? 'Trang chủ lựa chọn'
            : mode === 'vault'
              ? 'Kho Dữ liệu Tổng (6 mảng)'
              : mode === 'lifecycle'
                ? 'Toàn trình Tuyển sinh – Bảo vệ'
                : mode === 'survey'
                  ? 'Khảo sát người học'
                  : mode === 'submissions'
                    ? 'Báo cáo nộp lên Trường'
                    : mode === 'accounts'
                      ? 'Quản lý Tài khoản & Nhật ký vào/ra'
                      : mode === 'view' && activeReport
                        ? `Xem báo cáo: ${activeReport.title.slice(0, 80)}`
                        : 'Tạo báo cáo mới'
        }
        isSignedIn={Boolean(cloudUser)}
        userEmail={cloudUser?.email || null}
        isSchoolAdmin={isSchoolAdmin}
        tickets={supportTickets}
        isLoadingTickets={isLoadingSupportTickets}
        ticketsError={supportTicketsError}
        onSignIn={() => void handleSignInCloud()}
        onRefreshTickets={() => {
          if (cloudUser) void refreshSupportTickets(cloudUser, isSchoolAdmin);
        }}
        onCreateTicket={handleCreateSupportTicket}
        onReplyTicket={handleReplySupportTicket}
        onDeleteTicket={handleDeleteSupportTicket}
      />
    </div>
  );
}
