import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  CheckSquare,
  FileSpreadsheet,
  Link2,
  Loader2,
  LogIn,
  LogOut,
  RefreshCw,
  Search,
  ShieldAlert,
  Square,
  X,
} from 'lucide-react';
import {
  clearGoogleFormsAccessToken,
  connectGoogleSheetsAccount,
  getGoogleFormsUserEmail,
  getGoogleSheetsAccessToken,
} from '../firebase';
import {
  MASTER_DOMAINS,
  type MasterDatasetRecord,
  type MasterDomain,
} from '../types/report';
import {
  GoogleSheetsApiError,
  fetchAndBuildGoogleSheetVaultDatasets,
  fetchGoogleSpreadsheetMetadata,
  type GoogleSpreadsheetMetaResult,
} from '../utils/googleSheetsClient';

interface GoogleSheetsImportModalProps {
  isOpen: boolean;
  onClose: () => void;
  defaultAcademicYear?: string;
  onImportedDatasets: (datasets: MasterDatasetRecord[], summaryText: string) => void;
}

const ACADEMIC_YEARS = ['2027-2028', '2026-2027', '2025-2026', '2024-2025', '2023-2024'];

export const GoogleSheetsImportModal: React.FC<GoogleSheetsImportModalProps> = ({
  isOpen,
  onClose,
  defaultAcademicYear = '2026-2027',
  onImportedDatasets,
}) => {
  const [accessToken, setAccessToken] = useState<string | null>(() => getGoogleSheetsAccessToken());
  const [userEmail, setUserEmail] = useState<string | null>(() => getGoogleFormsUserEmail());
  const [isConnecting, setIsConnecting] = useState(false);

  const [sheetUrl, setSheetUrl] = useState('');
  const [academicYear, setAcademicYear] = useState(defaultAcademicYear);
  const [isLoadingMeta, setIsLoadingMeta] = useState(false);
  const [spreadsheetMeta, setSpreadsheetMeta] = useState<GoogleSpreadsheetMetaResult | null>(null);

  const [tabSearch, setTabSearch] = useState('');
  const [selectedTabTitles, setSelectedTabTitles] = useState<string[]>([]);
  const [tabDomains, setTabDomains] = useState<Record<string, MasterDomain | 'auto'>>({});
  const [isImportingTabs, setIsImportingTabs] = useState(false);

  const [error, setError] = useState<string | null>(null);
  const [notice, setNotice] = useState<string | null>(null);

  useEffect(() => {
    if (!isOpen) return;
    const currentToken = getGoogleSheetsAccessToken();
    setAccessToken(currentToken);
    setUserEmail(currentToken ? getGoogleFormsUserEmail() : null);
    setError(null);
    setNotice(null);
  }, [isOpen]);

  const filteredTabs = useMemo(() => {
    if (!spreadsheetMeta) return [];
    const q = tabSearch.trim().toLowerCase();
    if (!q) return spreadsheetMeta.tabs;
    return spreadsheetMeta.tabs.filter((t) => t.title.toLowerCase().includes(q));
  }, [spreadsheetMeta, tabSearch]);

  const hasSelectedSensitiveTab = useMemo(() => {
    if (!spreadsheetMeta) return false;
    return spreadsheetMeta.tabs.some(
      (t) => t.isLikelySensitive && selectedTabTitles.includes(t.title)
    );
  }, [spreadsheetMeta, selectedTabTitles]);

  if (!isOpen) return null;

  const handleConnectGoogle = async () => {
    setIsConnecting(true);
    setError(null);
    setNotice(null);
    try {
      const { user, accessToken: token } = await connectGoogleSheetsAccount();
      setAccessToken(token);
      setUserEmail(user.email ?? null);
      setNotice(
        `Đã xác thực tài khoản Google (${user.email || 'đã cấp quyền'}). Thầy dán đường link Google Sheet bên dưới để xem danh sách trang tính (tab).`
      );
    } catch (err) {
      setError(
        err instanceof Error
          ? err.message
          : 'Không thể kết nối tài khoản Google. Thầy vui lòng cho phép cửa sổ bật lên và thử lại.'
      );
    } finally {
      setIsConnecting(false);
    }
  };

  const handleDisconnect = () => {
    clearGoogleFormsAccessToken();
    setAccessToken(null);
    setUserEmail(null);
    setSpreadsheetMeta(null);
    setSelectedTabTitles([]);
    setError(null);
    setNotice('Đã ngắt kết nối Google Sheets trên phiên làm việc này.');
  };

  const handleFetchTabs = async () => {
    const token = accessToken || getGoogleSheetsAccessToken();
    if (!token) {
      setError('Thầy vui lòng đăng nhập bằng tài khoản Google có quyền xem file này trước.');
      return;
    }
    setIsLoadingMeta(true);
    setError(null);
    setNotice(null);
    try {
      const meta = await fetchGoogleSpreadsheetMetadata(sheetUrl, token);
      setSpreadsheetMeta(meta);

      const initialDomains: Record<string, MasterDomain | 'auto'> = {};
      for (const tab of meta.tabs) {
        initialDomains[tab.title] = tab.suggestedDomain;
      }
      setTabDomains(initialDomains);

      // If URL included a specific gid and that tab isn't sensitive, pre-check it
      if (typeof meta.urlGid === 'number') {
        const matched = meta.tabs.find((t) => t.sheetId === meta.urlGid && !t.isLikelySensitive);
        setSelectedTabTitles(matched ? [matched.title] : []);
      } else {
        setSelectedTabTitles([]);
      }
      setTabSearch('');
    } catch (err) {
      if (err instanceof GoogleSheetsApiError && err.status === 401) {
        clearGoogleFormsAccessToken();
        setAccessToken(null);
      }
      setError(err instanceof Error ? err.message : 'Không thể đọc danh sách tab từ Google Sheets.');
    } finally {
      setIsLoadingMeta(false);
    }
  };

  const toggleTab = (title: string) => {
    setSelectedTabTitles((prev) =>
      prev.includes(title) ? prev.filter((t) => t !== title) : [...prev, title]
    );
  };

  const selectAllSafeTabs = () => {
    if (!spreadsheetMeta) return;
    const safeVisible = filteredTabs
      .filter((t) => !t.isLikelySensitive && !t.hidden)
      .map((t) => t.title);
    setSelectedTabTitles((prev) => Array.from(new Set([...prev, ...safeVisible])));
  };

  const handleImportSelectedTabs = async () => {
    const token = accessToken || getGoogleSheetsAccessToken();
    if (!token || !spreadsheetMeta) return;
    if (selectedTabTitles.length === 0) {
      setError('Thầy vui lòng tick chọn ít nhất 1 trang tính (tab) cần đưa vào Kho.');
      return;
    }

    setIsImportingTabs(true);
    setError(null);
    setNotice(null);
    try {
      const selectedInputs = selectedTabTitles.map((title) => ({
        title,
        domain: tabDomains[title] || 'auto',
      }));
      const res = await fetchAndBuildGoogleSheetVaultDatasets({
        spreadsheetId: spreadsheetMeta.spreadsheetId,
        spreadsheetTitle: spreadsheetMeta.title,
        selectedTabs: selectedInputs,
        academicYear,
        accessToken: token,
      });

      if (res.datasets.length === 0) {
        throw new Error(
          res.emptyTabs.length > 0
            ? `Các tab đã chọn (${res.emptyTabs.join(', ')}) không có dòng dữ liệu hợp lệ.`
            : 'Không đọc được bảng dữ liệu nào từ các tab đã chọn.'
        );
      }

      const importedTabCount = Math.max(1, selectedTabTitles.length - res.emptyTabs.length);
      const totalRows = res.datasets.reduce((sum, ds) => sum + (ds.rows?.length || 0), 0);
      const emptyNote =
        res.emptyTabs.length > 0 ? ` (bỏ qua ${res.emptyTabs.length} tab trống)` : '';
      const summary = `Đã nạp ${res.datasets.length} tập dữ liệu (từ ${importedTabCount} tab, tổng ${totalRows.toLocaleString('vi-VN')} dòng) từ Google Sheet "${spreadsheetMeta.title}" vào Kho Dữ liệu Tổng${emptyNote} và đã tự động ngắt kết nối Google Sheets để bảo mật.`;

      onImportedDatasets(res.datasets, summary);

      // Tự động ngắt kết nối tạm thời ngay sau khi đồng bộ vào Kho để an toàn trên máy dùng chung
      clearGoogleFormsAccessToken();
      setAccessToken(null);
      setUserEmail(null);
      setSpreadsheetMeta(null);
      setSelectedTabTitles([]);
      setTabSearch('');
      onClose();
    } catch (err) {
      if (err instanceof GoogleSheetsApiError && err.status === 401) {
        clearGoogleFormsAccessToken();
        setAccessToken(null);
      }
      setError(
        err instanceof Error
          ? err.message
          : 'Không thể nạp dữ liệu các tab đã chọn từ Google Sheets.'
      );
    } finally {
      setIsImportingTabs(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
      <div className="flex max-h-[90vh] w-full max-w-3xl flex-col overflow-hidden rounded-2xl border border-teal-200 bg-white shadow-xl">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-teal-100 bg-[#F0FDFA] px-5 py-4">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-[#0F766E] text-white">
              <FileSpreadsheet className="h-5 w-5" />
            </div>
            <div className="min-w-0">
              <h2 className="truncate font-display text-sm sm:text-base font-bold text-[#0F766E]">
                Nạp dữ liệu từ Google Sheets vào Kho Tổng
              </h2>
              <p className="truncate text-[11px] text-slate-600">
                Chọn đúng từng tab số liệu (Bảo vệ, Kết quả học tập, Đề cương...) để lưu sẵn vào Kho, không tải lại khi lập báo cáo.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-md p-1.5 text-slate-500 hover:bg-teal-100"
            aria-label="Đóng"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Scrollable Body */}
        <div className="flex-1 overflow-y-auto p-5 space-y-4">
          {/* Step 1: Google Account Auth */}
          <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-2.5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="space-y-0.5">
                <p className="text-xs font-bold text-slate-900">
                  Bước 1 · Tài khoản Google quản lý link (chỉ-đọc Google Sheets)
                </p>
                <p className="text-[11px] text-slate-600">
                  {accessToken
                    ? `Đang kết nối: ${userEmail || 'Tài khoản Google đã xác thực'} (Google tự xác thực email & mật khẩu, chỉ đọc tab được chọn).`
                    : 'Đăng nhập bằng chính tài khoản Google có quyền xem file Google Sheet (file vẫn giữ ở chế độ riêng tư).'}
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2 shrink-0">
                <button
                  type="button"
                  disabled={isConnecting}
                  onClick={() => void handleConnectGoogle()}
                  className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F766E] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#115E59] disabled:opacity-60 whitespace-nowrap"
                >
                  {isConnecting ? (
                    <Loader2 className="h-3.5 w-3.5 animate-spin" />
                  ) : (
                    <LogIn className="h-3.5 w-3.5" />
                  )}
                  <span>
                    {accessToken ? 'Đổi tài khoản / Cấp lại quyền' : 'Đăng nhập tài khoản Google'}
                  </span>
                </button>
                {accessToken && (
                  <button
                    type="button"
                    onClick={handleDisconnect}
                    className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 whitespace-nowrap"
                  >
                    <LogOut className="h-3.5 w-3.5" />
                    <span>Ngắt kết nối</span>
                  </button>
                )}
              </div>
            </div>
          </div>

          {/* Step 2: Paste Link & Fetch Tab List */}
          <div className="space-y-2">
            <label className="block text-xs font-bold text-slate-900">
              Bước 2 · Dán đường link Google Sheets &amp; chọn năm học lưu Kho
            </label>
            <div className="flex flex-col gap-2 sm:flex-row">
              <div className="relative flex-1">
                <Link2 className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                <input
                  type="url"
                  value={sheetUrl}
                  onChange={(e) => setSheetUrl(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      e.preventDefault();
                      void handleFetchTabs();
                    }
                  }}
                  placeholder="https://docs.google.com/spreadsheets/d/.../edit"
                  className="w-full rounded-lg border border-slate-300 bg-white py-2 pl-8 pr-3 text-xs text-slate-900 placeholder:text-slate-400 focus:border-[#0F766E] focus:outline-none"
                />
              </div>
              <select
                value={academicYear}
                onChange={(e) => setAcademicYear(e.target.value)}
                className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs text-slate-800 focus:border-[#0F766E] focus:outline-none"
              >
                {ACADEMIC_YEARS.map((y) => (
                  <option key={y} value={y}>
                    Năm học {y}
                  </option>
                ))}
              </select>
              <button
                type="button"
                disabled={isLoadingMeta || !sheetUrl.trim()}
                onClick={() => void handleFetchTabs()}
                className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-[#0F766E] bg-[#F0FDFA] px-3.5 py-2 text-xs font-semibold text-[#0F766E] hover:bg-teal-100 disabled:opacity-50 whitespace-nowrap shrink-0"
              >
                {isLoadingMeta ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin" />
                ) : (
                  <RefreshCw className="h-3.5 w-3.5" />
                )}
                <span>Lấy danh sách tab</span>
              </button>
            </div>
          </div>

          {notice && (
            <div className="flex items-start gap-2 rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs text-emerald-900">
              <CheckCircle2 className="h-4 w-4 shrink-0 mt-0.5 text-emerald-700" />
              <span>{notice}</span>
            </div>
          )}

          {error && (
            <div className="flex items-start gap-2 rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-xs text-rose-800">
              <AlertTriangle className="h-4 w-4 shrink-0 mt-0.5 text-rose-700" />
              <span>{error}</span>
            </div>
          )}

          {/* Step 3: Select Specific Tabs + Map Domain */}
          {spreadsheetMeta && (
            <div className="rounded-xl border border-teal-200 bg-white overflow-hidden">
              <div className="flex flex-wrap items-center justify-between gap-2 border-b border-teal-100 bg-teal-50/60 px-4 py-3">
                <div className="min-w-0">
                  <p className="text-xs font-bold text-teal-950 truncate">
                    Bước 3 · Chọn các trang tính (tab) trong &ldquo;{spreadsheetMeta.title}&rdquo;
                  </p>
                  <p className="text-[11px] text-slate-600">
                    Tìm thấy {spreadsheetMeta.tabs.length} tab · Đã tick{' '}
                    <span className="font-mono-num font-bold text-teal-800">
                      {selectedTabTitles.length}
                    </span>{' '}
                    tab (chỉ tải đúng các tab đã tick)
                  </p>
                </div>
                <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                  <button
                    type="button"
                    onClick={selectAllSafeTabs}
                    className="rounded-md border border-teal-200 bg-white px-2.5 py-1 text-[11px] font-semibold text-teal-900 hover:bg-teal-50"
                  >
                    Chọn hết tab số liệu
                  </button>
                  <button
                    type="button"
                    onClick={() => setSelectedTabTitles([])}
                    className="rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-50"
                  >
                    Bỏ chọn hết
                  </button>
                </div>
              </div>

              {spreadsheetMeta.tabs.length > 6 && (
                <div className="border-b border-slate-100 px-4 py-2 bg-slate-50/50">
                  <div className="relative">
                    <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                    <input
                      type="text"
                      value={tabSearch}
                      onChange={(e) => setTabSearch(e.target.value)}
                      placeholder="Tìm nhanh tên tab (VD: BaoVe, KetQua, DeCuong, ChuyenDe)..."
                      className="w-full rounded-md border border-slate-200 bg-white py-1.5 pl-8 pr-3 text-xs text-slate-800 focus:border-[#0F766E] focus:outline-none"
                    />
                  </div>
                </div>
              )}

              {hasSelectedSensitiveTab && (
                <div className="flex items-start gap-2 border-b border-amber-200 bg-amber-50 px-4 py-2.5 text-[11px] text-amber-950">
                  <ShieldAlert className="h-4 w-4 shrink-0 mt-0.5 text-amber-700" />
                  <span>
                    Cảnh báo bảo mật: Thầy đang tick một tab có tên giống dữ liệu tài khoản/mật khẩu/hệ thống. Nên bỏ tick để tránh lưu thông tin nhạy cảm vào Kho báo cáo.
                  </span>
                </div>
              )}

              <div className="max-h-72 overflow-y-auto divide-y divide-slate-100">
                {filteredTabs.map((tab) => {
                  const isChecked = selectedTabTitles.includes(tab.title);
                  return (
                    <div
                      key={`${tab.sheetId}_${tab.title}`}
                      className={`flex flex-col gap-2 px-4 py-2.5 sm:flex-row sm:items-center sm:justify-between ${
                        isChecked
                          ? 'bg-teal-50/50'
                          : tab.isLikelySensitive
                            ? 'bg-amber-50/30'
                            : 'hover:bg-slate-50/70'
                      }`}
                    >
                      <button
                        type="button"
                        onClick={() => toggleTab(tab.title)}
                        className="flex flex-1 items-start gap-2.5 text-left min-w-0"
                      >
                        {isChecked ? (
                          <CheckSquare className="h-4 w-4 shrink-0 mt-0.5 text-[#0F766E]" />
                        ) : (
                          <Square className="h-4 w-4 shrink-0 mt-0.5 text-slate-400" />
                        )}
                        <div className="min-w-0">
                          <div className="flex flex-wrap items-center gap-1.5">
                            <span className="text-xs font-semibold text-slate-900 truncate">
                              {tab.title}
                            </span>
                            {tab.hidden && (
                              <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[10px] text-slate-600">
                                Đang ẩn
                              </span>
                            )}
                            {tab.isLikelySensitive && (
                              <span className="rounded border border-amber-200 bg-amber-50 px-1.5 py-0.5 text-[10px] font-semibold text-amber-800">
                                Tab tài khoản / hệ thống — nên bỏ qua
                              </span>
                            )}
                          </div>
                          <p className="text-[10px] text-slate-500 font-mono-num">
                            {tab.rowCount.toLocaleString('vi-VN')} dòng × {tab.columnCount} cột
                          </p>
                        </div>
                      </button>

                      <div className="shrink-0 pl-6 sm:pl-0">
                        <select
                          value={tabDomains[tab.title] || 'auto'}
                          onChange={(e) =>
                            setTabDomains((prev) => ({
                              ...prev,
                              [tab.title]: e.target.value as MasterDomain | 'auto',
                            }))
                          }
                          className="rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] text-slate-800 focus:border-[#0F766E] focus:outline-none"
                          aria-label={`Chọn mảng cho tab ${tab.title}`}
                        >
                          <option value="auto">Tự động xếp vào 6 mảng</option>
                          {MASTER_DOMAINS.map((d) => (
                            <option key={d} value={d}>
                              Mảng: {d}
                            </option>
                          ))}
                        </select>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-200 bg-slate-50 px-5 py-3.5">
          <p className="text-[11px] text-slate-500">
            Sau khi nạp xong vào Kho Dữ liệu Tổng, kết nối Google Sheets sẽ tự động ngắt ngay để đảm bảo an toàn.
          </p>
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={onClose}
              className="rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-100"
            >
              Đóng
            </button>
            <button
              type="button"
              disabled={!spreadsheetMeta || selectedTabTitles.length === 0 || isImportingTabs}
              onClick={() => void handleImportSelectedTabs()}
              className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F766E] px-4 py-2 text-xs font-semibold text-white hover:bg-[#115E59] disabled:opacity-50 whitespace-nowrap"
            >
              {isImportingTabs ? (
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
              ) : (
                <FileSpreadsheet className="h-3.5 w-3.5" />
              )}
              <span>
                {isImportingTabs
                  ? 'Đang lọc & lưu vào Kho...'
                  : `Lọc & Lưu ${selectedTabTitles.length || ''} tab vào Kho Tổng`.trim()}
              </span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
