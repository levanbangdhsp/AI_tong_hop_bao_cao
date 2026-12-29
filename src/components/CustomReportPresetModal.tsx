import React, { useEffect, useRef, useState } from 'react';
import { FileSpreadsheet, Plus, Trash2, UploadCloud, X } from 'lucide-react';
import type {
  CustomReportAccent,
  CustomReportPreset,
  ReportType,
  SavedReportTemplate,
} from '../types/report';

export const CUSTOM_ACCENT_STYLES: Record<
  CustomReportAccent,
  {
    label: string;
    swatch: string;
    bg: string;
    hoverBg: string;
    border: string;
    text: string;
    iconBg: string;
  }
> = {
  blue: {
    label: 'Xanh lam',
    swatch: '#1E3A8A',
    bg: 'bg-[#EEF4FF]',
    hoverBg: 'hover:bg-[#E1ECFF]',
    border: 'border-[#BFDBFE]',
    text: 'text-[#1E3A8A]',
    iconBg: 'bg-[#1E3A8A] text-white',
  },
  teal: {
    label: 'Xanh cổ vịt',
    swatch: '#0F766E',
    bg: 'bg-[#F0FDFA]',
    hoverBg: 'hover:bg-[#E0FAF3]',
    border: 'border-[#99F6E4]',
    text: 'text-[#0F766E]',
    iconBg: 'bg-[#0F766E] text-white',
  },
  amber: {
    label: 'Vàng hổ phách',
    swatch: '#B45309',
    bg: 'bg-[#FFFBEB]',
    hoverBg: 'hover:bg-[#FEF3C7]',
    border: 'border-[#FDE68A]',
    text: 'text-[#B45309]',
    iconBg: 'bg-[#B45309] text-white',
  },
  violet: {
    label: 'Tím chàm',
    swatch: '#5B21B6',
    bg: 'bg-[#F5F3FF]',
    hoverBg: 'hover:bg-[#EDE9FE]',
    border: 'border-[#DDD6FE]',
    text: 'text-[#5B21B6]',
    iconBg: 'bg-[#5B21B6] text-white',
  },
  emerald: {
    label: 'Xanh lục bảo',
    swatch: '#047857',
    bg: 'bg-[#ECFDF5]',
    hoverBg: 'hover:bg-[#D1FAE5]',
    border: 'border-[#A7F3D0]',
    text: 'text-[#047857]',
    iconBg: 'bg-[#047857] text-white',
  },
  rose: {
    label: 'Đỏ đô',
    swatch: '#9F1239',
    bg: 'bg-[#FFF1F2]',
    hoverBg: 'hover:bg-[#FFE4E6]',
    border: 'border-[#FECDD3]',
    text: 'text-[#9F1239]',
    iconBg: 'bg-[#9F1239] text-white',
  },
};

const QUICK_STARTERS: Array<{
  title: string;
  unitName: string;
  accent: CustomReportAccent;
  defaultReportType: ReportType;
  defaultInstructions: string;
}> = [
  {
    title: 'Báo cáo Nghiên cứu khoa học',
    unitName: 'Phòng KHCN / Khoa',
    accent: 'emerald',
    defaultReportType: 'Tùy chỉnh',
    defaultInstructions:
      'Tổng hợp số lượng đề tài, bài báo quốc tế/trong nước, hội thảo khoa học và kinh phí theo từng bộ môn/giảng viên; so sánh với kỳ trước và nêu điểm nổi bật cùng kiến nghị.',
  },
  {
    title: 'Báo cáo Học phí & Tài chính',
    unitName: 'Phòng Tài chính – Kế toán',
    accent: 'amber',
    defaultReportType: 'Tùy chỉnh',
    defaultInstructions:
      'Tổng hợp dự toán, thực thu, công nợ học phí và kinh phí đào tạo theo khóa/hệ; đánh dấu rõ các mục chênh lệch lớn hoặc chưa hoàn tất thu.',
  },
  {
    title: 'Báo cáo Kiểm định chất lượng',
    unitName: 'Phòng KT&ĐBCL',
    accent: 'teal',
    defaultReportType: 'Báo cáo Kiểm định chất lượng',
    defaultInstructions:
      'Đối chiếu minh chứng theo từng tiêu chuẩn/tiêu chí kiểm định, tổng hợp tỷ lệ đạt/chưa đạt và đề xuất kế hoạch cải tiến chất lượng ưu tiên.',
  },
  {
    title: 'Báo cáo Công tác Khoa & Giảng viên',
    unitName: 'Khoa chuyên môn',
    accent: 'rose',
    defaultReportType: 'Báo cáo Tổng kết năm học',
    defaultInstructions:
      'Tổng hợp khối lượng giảng dạy, hướng dẫn luận văn/đề án, hoạt động cố vấn học tập và đề xuất hỗ trợ từ Nhà trường cho năm học tiếp theo.',
  },
];

interface CustomReportPresetModalProps {
  isOpen: boolean;
  editingPreset: CustomReportPreset | null;
  savedTemplates: SavedReportTemplate[];
  onClose: () => void;
  onSave: (
    preset: CustomReportPreset,
    attachedFile: File | null
  ) => Promise<void> | void;
  onDelete?: (id: string) => void;
}

export const CustomReportPresetModal: React.FC<CustomReportPresetModalProps> = ({
  isOpen,
  editingPreset,
  savedTemplates,
  onClose,
  onSave,
  onDelete,
}) => {
  const fileRef = useRef<HTMLInputElement | null>(null);
  const [title, setTitle] = useState('');
  const [unitName, setUnitName] = useState('');
  const [accent, setAccent] = useState<CustomReportAccent>('emerald');
  const [defaultInstructions, setDefaultInstructions] = useState('');
  const [defaultReportType, setDefaultReportType] = useState<ReportType>('Tùy chỉnh');
  const [linkedTemplateId, setLinkedTemplateId] = useState<string>('');
  const [attachedFile, setAttachedFile] = useState<File | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [confirmDelete, setConfirmDelete] = useState(false);
  const [isSaving, setIsSaving] = useState(false);

  useEffect(() => {
    if (!isOpen) return;
    if (editingPreset) {
      setTitle(editingPreset.title);
      setUnitName(editingPreset.unitName);
      setAccent(editingPreset.accent);
      setDefaultInstructions(editingPreset.defaultInstructions);
      setDefaultReportType(editingPreset.defaultReportType);
      setLinkedTemplateId(editingPreset.linkedTemplateId || '');
    } else {
      setTitle('');
      setUnitName('');
      setAccent('emerald');
      setDefaultInstructions('');
      setDefaultReportType('Tùy chỉnh');
      setLinkedTemplateId('');
    }
    setAttachedFile(null);
    setErrorMsg(null);
    setConfirmDelete(false);
  }, [isOpen, editingPreset]);

  if (!isOpen) return null;

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const cleanTitle = title.trim();
    if (!cleanTitle) {
      setErrorMsg('Thầy vui lòng nhập tên loại báo cáo đặc thù.');
      return;
    }
    setIsSaving(true);
    setErrorMsg(null);
    try {
      const now = new Date().toISOString();
      const matchedTpl = savedTemplates.find((t) => t.id === linkedTemplateId);
      const preset: CustomReportPreset = {
        id: editingPreset?.id || `preset_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        title: cleanTitle,
        unitName: unitName.trim() || 'Đơn vị / Khoa chuyên môn',
        accent,
        defaultReportType,
        defaultInstructions: defaultInstructions.trim(),
        linkedTemplateId: attachedFile ? undefined : linkedTemplateId || undefined,
        linkedTemplateName: attachedFile ? attachedFile.name : matchedTpl?.name || undefined,
        createdAt: editingPreset?.createdAt || now,
        updatedAt: now,
      };
      await onSave(preset, attachedFile);
      onClose();
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'Chưa thể lưu mẫu báo cáo đặc thù này.'
      );
    } finally {
      setIsSaving(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4"
      role="dialog"
      aria-modal="true"
      aria-label={editingPreset ? 'Chỉnh sửa báo cáo đặc thù' : 'Thêm báo cáo đặc thù'}
    >
      <div className="flex max-h-[90vh] w-full max-w-2xl flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-xl">
        {/* Header */}
        <div className="flex items-start justify-between gap-3 border-b border-slate-200 bg-[#F8FAFC] px-5 py-4">
          <div>
            <h2 className="font-display text-base font-bold text-slate-900">
              {editingPreset ? 'Chỉnh sửa báo cáo đặc thù' : 'Thêm báo cáo đặc thù mới (+)'}
            </h2>
            <p className="mt-0.5 text-xs text-slate-600">
              Lưu riêng cho đơn vị / Khoa của bạn — mỗi kỳ sau chỉ cần bấm vào thẻ là nạp số liệu và chạy ngay.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-200/70"
            aria-label="Đóng"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Body */}
        <form onSubmit={(e) => void handleSubmit(e)} className="flex-1 overflow-y-auto p-5 space-y-4">
          {!editingPreset && (
            <div className="space-y-1.5">
              <p className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                Chọn nhanh gợi ý mẫu (không bắt buộc)
              </p>
              <div className="flex flex-wrap gap-1.5">
                {QUICK_STARTERS.map((s) => (
                  <button
                    key={s.title}
                    type="button"
                    onClick={() => {
                      setTitle(s.title);
                      setUnitName(s.unitName);
                      setAccent(s.accent);
                      setDefaultReportType(s.defaultReportType);
                      setDefaultInstructions(s.defaultInstructions);
                    }}
                    className={`rounded-lg border px-2.5 py-1 text-[11px] font-semibold transition-colors ${CUSTOM_ACCENT_STYLES[s.accent].bg} ${CUSTOM_ACCENT_STYLES[s.accent].border} ${CUSTOM_ACCENT_STYLES[s.accent].text} ${CUSTOM_ACCENT_STYLES[s.accent].hoverBg}`}
                  >
                    + {s.title}
                  </button>
                ))}
              </div>
            </div>
          )}

          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
            <label className="space-y-1">
              <span className="text-xs font-semibold text-slate-800">
                Tên báo cáo đặc thù <span className="text-rose-600">*</span>
              </span>
              <input
                type="text"
                value={title}
                onChange={(e) => setTitle(e.target.value)}
                placeholder="Vd: Báo cáo NCKH học kỳ I"
                className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs text-slate-900 focus:border-[#1E3A8A] focus:outline-none"
              />
            </label>

            <label className="space-y-1">
              <span className="text-xs font-semibold text-slate-800">
                Khoa / Phòng ban phụ trách
              </span>
              <input
                type="text"
                value={unitName}
                onChange={(e) => setUnitName(e.target.value)}
                placeholder="Vd: Khoa Toán – Tin học / Phòng KT&ĐBCL"
                className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs text-slate-900 focus:border-[#1E3A8A] focus:outline-none"
              />
            </label>
          </div>

          {/* Color accent picker */}
          <div className="space-y-1.5">
            <span className="text-xs font-semibold text-slate-800">Màu nhận diện thẻ báo cáo</span>
            <div className="flex flex-wrap gap-2">
              {(Object.keys(CUSTOM_ACCENT_STYLES) as CustomReportAccent[]).map((key) => {
                const style = CUSTOM_ACCENT_STYLES[key];
                const selected = accent === key;
                return (
                  <button
                    key={key}
                    type="button"
                    onClick={() => setAccent(key)}
                    className={`inline-flex items-center gap-1.5 rounded-lg border px-2.5 py-1.5 text-[11px] font-semibold transition-colors ${
                      selected
                        ? `${style.bg} ${style.border} ${style.text} ring-2 ring-slate-900/20`
                        : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                    }`}
                  >
                    <span
                      className="h-3 w-3 rounded-full shrink-0"
                      style={{ backgroundColor: style.swatch }}
                    />
                    <span>{style.label}</span>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Optional template file */}
          <div className="space-y-2 rounded-xl border border-slate-200 bg-slate-50/70 p-3.5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <p className="text-xs font-semibold text-slate-800">
                  Biểu mẫu Excel / Word chuẩn của đơn vị (tùy chọn)
                </p>
                <p className="text-[11px] text-slate-500">
                  Đính kèm 1 lần để lưu vào Thư viện mẫu và tự động gắn sẵn mỗi khi mở báo cáo này.
                </p>
              </div>
              <input
                ref={fileRef}
                type="file"
                accept=".xlsx,.xls,.docx"
                className="hidden"
                onChange={(e) => {
                  const f = e.target.files?.[0] || null;
                  setAttachedFile(f);
                  if (f) setLinkedTemplateId('');
                  e.target.value = '';
                }}
              />
              <button
                type="button"
                onClick={() => fileRef.current?.click()}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-semibold text-slate-800 hover:bg-slate-100 whitespace-nowrap"
              >
                <UploadCloud className="h-3.5 w-3.5 text-[#0F766E]" />
                <span>Chọn file mẫu mới</span>
              </button>
            </div>

            {attachedFile && (
              <div className="flex items-center justify-between gap-2 rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-1.5 text-xs text-emerald-900">
                <span className="flex items-center gap-1.5 truncate">
                  <FileSpreadsheet className="h-3.5 w-3.5 shrink-0" />
                  <span className="truncate font-medium">{attachedFile.name}</span>
                </span>
                <button
                  type="button"
                  onClick={() => setAttachedFile(null)}
                  className="text-emerald-700 hover:text-rose-700"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              </div>
            )}

            {!attachedFile && savedTemplates.length > 0 && (
              <select
                value={linkedTemplateId}
                onChange={(e) => setLinkedTemplateId(e.target.value)}
                className="w-full rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs text-slate-800 focus:border-[#1E3A8A] focus:outline-none"
              >
                <option value="">-- Không gắn mẫu sẵn (hoặc chọn file mẫu đã lưu) --</option>
                {savedTemplates.map((t) => (
                  <option key={t.id} value={t.id}>
                    {t.name} ({t.fileName})
                  </option>
                ))}
              </select>
            )}
          </div>

          {/* Default instructions */}
          <label className="block space-y-1">
            <span className="text-xs font-semibold text-slate-800">
              Yêu cầu tổng hợp &amp; nhận xét mặc định
            </span>
            <textarea
              rows={4}
              value={defaultInstructions}
              onChange={(e) => setDefaultInstructions(e.target.value)}
              placeholder="Ví dụ: Tổng hợp theo từng bộ môn/ngành, giữ nguyên số liệu gốc, so sánh với năm học trước và nêu rõ 3 điểm nhấn cần Ban Giám hiệu lưu ý..."
              className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs leading-relaxed text-slate-900 focus:border-[#1E3A8A] focus:outline-none"
            />
          </label>

          {errorMsg && (
            <div className="rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-xs text-rose-800">
              {errorMsg}
            </div>
          )}

          {/* Footer actions */}
          <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 pt-3">
            <div>
              {editingPreset && onDelete && (
                confirmDelete ? (
                  <div className="flex items-center gap-2 text-xs">
                    <span className="text-rose-700 font-medium">Xác nhận xóa thẻ này?</span>
                    <button
                      type="button"
                      onClick={() => {
                        onDelete(editingPreset.id);
                        onClose();
                      }}
                      className="rounded-md bg-rose-600 px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-rose-700"
                    >
                      Xóa ngay
                    </button>
                    <button
                      type="button"
                      onClick={() => setConfirmDelete(false)}
                      className="rounded-md border border-slate-300 px-2 py-1 text-[11px] text-slate-700"
                    >
                      Hủy
                    </button>
                  </div>
                ) : (
                  <button
                    type="button"
                    onClick={() => setConfirmDelete(true)}
                    className="inline-flex items-center gap-1 rounded-lg px-2.5 py-1.5 text-xs font-medium text-rose-700 hover:bg-rose-50"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                    <span>Xóa báo cáo đặc thù</span>
                  </button>
                )
              )}
            </div>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={onClose}
                className="rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
              >
                Đóng
              </button>
              <button
                type="submit"
                disabled={isSaving}
                className="inline-flex items-center gap-1.5 rounded-lg bg-[#1E3A8A] px-4 py-2 text-xs font-semibold text-white hover:bg-[#172E6E] disabled:opacity-60"
              >
                <Plus className="h-3.5 w-3.5" />
                <span>{editingPreset ? 'Lưu thay đổi' : 'Lưu thẻ báo cáo đặc thù'}</span>
              </button>
            </div>
          </div>
        </form>
      </div>
    </div>
  );
};
