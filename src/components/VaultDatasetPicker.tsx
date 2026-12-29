import React, { useMemo, useState } from 'react';
import {
  CheckSquare,
  ChevronDown,
  ChevronUp,
  Database,
  Search,
  Square,
  X,
} from 'lucide-react';
import {
  MASTER_DOMAINS,
  type MasterDatasetRecord,
  type MasterDomain,
} from '../types/report';

interface VaultDatasetPickerProps {
  vaultItems: MasterDatasetRecord[];
  selectedIds: string[];
  onChangeSelectedIds: (nextIds: string[]) => void;
  compact?: boolean;
}

const DOMAIN_TEXT_COLOR: Record<MasterDomain, string> = {
  'Tuyển sinh': 'text-blue-700',
  'Quy mô đào tạo': 'text-indigo-700',
  'Đào tạo': 'text-teal-700',
  'Bảo vệ': 'text-amber-700',
  'Nghỉ học': 'text-rose-700',
  'Tốt nghiệp': 'text-emerald-700',
};

export const VaultDatasetPicker: React.FC<VaultDatasetPickerProps> = ({
  vaultItems,
  selectedIds,
  onChangeSelectedIds,
  compact = false,
}) => {
  const [isOpen, setIsOpen] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [domainFilter, setDomainFilter] = useState<'Tất cả' | MasterDomain>('Tất cả');

  const countsByDomain = useMemo(() => {
    const counts: Record<string, number> = { 'Tất cả': vaultItems.length };
    for (const d of MASTER_DOMAINS) counts[d] = 0;
    for (const item of vaultItems) {
      counts[item.domain] = (counts[item.domain] || 0) + 1;
    }
    return counts;
  }, [vaultItems]);

  const filteredItems = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return vaultItems.filter((item) => {
      if (domainFilter !== 'Tất cả' && item.domain !== domainFilter) return false;
      if (q) {
        return (
          item.title.toLowerCase().includes(q) ||
          item.domain.toLowerCase().includes(q) ||
          item.academicYear.toLowerCase().includes(q)
        );
      }
      return true;
    });
  }, [vaultItems, domainFilter, searchQuery]);

  const selectedItems = useMemo(
    () => vaultItems.filter((item) => selectedIds.includes(item.id)),
    [vaultItems, selectedIds]
  );

  const toggleItem = (id: string) => {
    if (selectedIds.includes(id)) {
      onChangeSelectedIds(selectedIds.filter((x) => x !== id));
    } else {
      onChangeSelectedIds([...selectedIds, id]);
    }
  };

  const selectFiltered = () => {
    const filteredIds = filteredItems.map((i) => i.id);
    onChangeSelectedIds(Array.from(new Set([...selectedIds, ...filteredIds])));
  };

  const selectAllVault = () => {
    onChangeSelectedIds(vaultItems.map((i) => i.id));
  };

  const clearAll = () => {
    onChangeSelectedIds([]);
  };

  const isAllSelected = vaultItems.length > 0 && selectedIds.length === vaultItems.length;

  return (
    <div className="space-y-2.5">
      {/* Compact Trigger Bar + Quick Bulk Controls */}
      <div className="flex flex-col gap-2 sm:flex-row sm:items-center">
        <button
          type="button"
          onClick={() => setIsOpen((prev) => !prev)}
          aria-expanded={isOpen}
          className={`flex flex-1 items-center justify-between gap-3 rounded-lg border bg-white text-left transition-colors ${
            compact ? 'px-3 py-2 text-xs' : 'px-3.5 py-2.5 text-xs'
          } ${
            isOpen
              ? 'border-emerald-600 ring-2 ring-emerald-500/15'
              : selectedIds.length > 0
                ? 'border-emerald-500/60 hover:border-emerald-600'
                : 'border-slate-300 hover:border-slate-400'
          }`}
        >
          <div className="flex items-center gap-2.5 min-w-0">
            <Database className="h-4 w-4 shrink-0 text-emerald-700" />
            <div className="min-w-0">
              {selectedIds.length === 0 ? (
                <span className="font-medium text-slate-700">
                  Bấm để chọn từng bộ dữ liệu hoặc nhiều tệp từ Kho Tổng ({vaultItems.length} bộ có sẵn)...
                </span>
              ) : (
                <span className="font-semibold text-emerald-900">
                  Đã chọn{' '}
                  <span className="font-mono-num">
                    {selectedIds.length}/{vaultItems.length}
                  </span>{' '}
                  bộ dữ liệu từ Kho Tổng
                </span>
              )}
            </div>
          </div>
          <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-emerald-700 shrink-0 whitespace-nowrap">
            <span>{isOpen ? 'Thu gọn danh sách' : 'Mở danh sách chọn'}</span>
            {isOpen ? (
              <ChevronUp className="h-4 w-4" />
            ) : (
              <ChevronDown className="h-4 w-4" />
            )}
          </span>
        </button>

        <div className="flex items-center gap-1.5 shrink-0">
          {!isAllSelected && (
            <button
              type="button"
              onClick={selectAllVault}
              className="rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs font-semibold text-emerald-800 hover:bg-emerald-100 whitespace-nowrap"
            >
              Chọn hết ({vaultItems.length})
            </button>
          )}
          {selectedIds.length > 0 && (
            <button
              type="button"
              onClick={clearAll}
              className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-600 hover:bg-slate-50 whitespace-nowrap"
            >
              Bỏ chọn
            </button>
          )}
        </div>
      </div>

      {/* Expandable Searchable Multi-Select List */}
      {isOpen && (
        <div className="rounded-lg border border-emerald-200 bg-white shadow-sm overflow-hidden">
          {/* Search + Filter Header */}
          <div className="border-b border-slate-200 bg-emerald-50/50 p-3 space-y-2.5">
            <div className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
              <div className="relative flex-1">
                <Search className="pointer-events-none absolute left-2.5 top-2 h-3.5 w-3.5 text-slate-400" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="Tìm nhanh theo tên tệp, mảng công tác hoặc năm học..."
                  className="w-full rounded-md border border-slate-200 bg-white py-1.5 pl-8 pr-7 text-xs text-slate-900 placeholder:text-slate-400 focus:border-emerald-600 focus:outline-none"
                />
                {searchQuery && (
                  <button
                    type="button"
                    onClick={() => setSearchQuery('')}
                    className="absolute right-2 top-1.5 text-slate-400 hover:text-slate-700"
                    aria-label="Xóa từ khóa tìm kiếm"
                  >
                    <X className="h-3.5 w-3.5" />
                  </button>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                <button
                  type="button"
                  onClick={selectFiltered}
                  className="rounded-md border border-emerald-200 bg-white px-2.5 py-1.5 text-[11px] font-semibold text-emerald-800 hover:bg-emerald-50 whitespace-nowrap"
                >
                  Chọn các mục đang lọc ({filteredItems.length})
                </button>
                <button
                  type="button"
                  onClick={selectAllVault}
                  className="rounded-md border border-emerald-200 bg-emerald-600 px-2.5 py-1.5 text-[11px] font-semibold text-white hover:bg-emerald-700 whitespace-nowrap"
                >
                  Chọn hết ({vaultItems.length})
                </button>
                <button
                  type="button"
                  onClick={clearAll}
                  className="rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] font-medium text-slate-600 hover:bg-slate-50 whitespace-nowrap"
                >
                  Bỏ chọn
                </button>
              </div>
            </div>

            {/* Domain Segmented Filter Buttons */}
            <div className="flex flex-wrap items-center gap-1">
              {(['Tất cả', ...MASTER_DOMAINS] as const).map((domain) => {
                const count = countsByDomain[domain] || 0;
                if (domain !== 'Tất cả' && count === 0) return null;
                const active = domainFilter === domain;
                return (
                  <button
                    key={domain}
                    type="button"
                    onClick={() => setDomainFilter(domain)}
                    className={`rounded-md px-2.5 py-1 text-[11px] font-medium transition-colors whitespace-nowrap ${
                      active
                        ? 'bg-emerald-700 text-white'
                        : 'bg-white text-slate-600 border border-slate-200 hover:bg-slate-100'
                    }`}
                  >
                    {domain} ({count})
                  </button>
                );
              })}
            </div>
          </div>

          {/* Compact Scrollable Checkbox Rows (handles 100+ items cleanly) */}
          <div className="max-h-64 overflow-y-auto divide-y divide-slate-100">
            {filteredItems.length === 0 ? (
              <div className="px-4 py-6 text-center text-xs text-slate-500">
                Không tìm thấy bộ dữ liệu nào khớp với bộ lọc hiện tại.
              </div>
            ) : (
              filteredItems.map((item) => {
                const checked = selectedIds.includes(item.id);
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => toggleItem(item.id)}
                    className={`flex w-full items-center justify-between gap-3 px-3.5 py-2 text-left transition-colors ${
                      checked
                        ? 'bg-emerald-50/70 hover:bg-emerald-50'
                        : 'bg-white hover:bg-slate-50'
                    }`}
                  >
                    <div className="flex items-center gap-2.5 min-w-0">
                      {checked ? (
                        <CheckSquare className="h-4 w-4 shrink-0 text-emerald-700" />
                      ) : (
                        <Square className="h-4 w-4 shrink-0 text-slate-400" />
                      )}
                      <span
                        className={`truncate text-xs ${
                          checked
                            ? 'font-semibold text-emerald-950'
                            : 'font-medium text-slate-800'
                        }`}
                      >
                        {item.title}
                      </span>
                    </div>

                    <div className="flex items-center gap-1.5 text-[11px] text-slate-500 shrink-0 whitespace-nowrap">
                      <span className={`font-semibold ${DOMAIN_TEXT_COLOR[item.domain]}`}>
                        {item.domain}
                      </span>
                      <span aria-hidden="true">·</span>
                      <span className="font-mono-num">NH {item.academicYear}</span>
                      <span aria-hidden="true">·</span>
                      <span className="font-mono-num">{item.rows.length} dòng</span>
                    </div>
                  </button>
                );
              })
            )}
          </div>

          {/* Footer Close Bar */}
          <div className="flex items-center justify-between border-t border-slate-200 bg-slate-50 px-3.5 py-2 text-[11px] text-slate-600">
            <span>
              Hiển thị <span className="font-mono-num font-semibold">{filteredItems.length}</span>/{vaultItems.length} bộ · Đã chọn{' '}
              <span className="font-mono-num font-semibold text-emerald-800">
                {selectedIds.length}
              </span>
            </span>
            <button
              type="button"
              onClick={() => setIsOpen(false)}
              className="rounded-md bg-emerald-700 px-3 py-1 text-[11px] font-semibold text-white hover:bg-emerald-800"
            >
              Xong ({selectedIds.length})
            </button>
          </div>
        </div>
      )}

      {/* Compact Summary of Selected Datasets when Dropdown is Closed */}
      {!isOpen && selectedItems.length > 0 && (
        <div className="rounded-lg border border-emerald-200/80 bg-emerald-50/40 px-3 py-2 space-y-1">
          <div className="flex flex-wrap items-center justify-between gap-2 text-[11px] text-emerald-900">
            <span className="font-medium">
              Các bộ dữ liệu sẽ đưa vào báo cáo ({selectedItems.length}):
            </span>
            <button
              type="button"
              onClick={() => setIsOpen(true)}
              className="font-semibold text-emerald-700 hover:underline"
            >
              Chỉnh sửa danh sách
            </button>
          </div>
          <div className="max-h-24 overflow-y-auto divide-y divide-emerald-100/80">
            {selectedItems.slice(0, 5).map((item) => (
              <div
                key={item.id}
                className="flex items-center justify-between gap-2 py-1 text-[11px]"
              >
                <div className="flex items-center gap-1.5 min-w-0">
                  <span className={`font-semibold shrink-0 ${DOMAIN_TEXT_COLOR[item.domain]}`}>
                    [{item.domain}]
                  </span>
                  <span className="truncate text-slate-800">{item.title}</span>
                </div>
                <button
                  type="button"
                  onClick={() => toggleItem(item.id)}
                  className="rounded p-0.5 text-slate-400 hover:bg-emerald-100 hover:text-red-600 shrink-0"
                  title="Bỏ chọn bộ này"
                >
                  <X className="h-3 w-3" />
                </button>
              </div>
            ))}
            {selectedItems.length > 5 && (
              <div className="pt-1 text-[11px] font-medium text-emerald-800">
                ... và{' '}
                <span className="font-mono-num">{selectedItems.length - 5}</span> bộ dữ liệu khác (bấm &ldquo;Mở danh sách chọn&rdquo; để xem hoặc bỏ chọn từng bộ).
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
};
