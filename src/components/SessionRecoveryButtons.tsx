import React, { useState } from 'react';
import { ExternalLink, RefreshCw, ShieldCheck } from 'lucide-react';
import { warmUpSession } from '../utils/apiSession';

interface SessionRecoveryButtonsProps {
  onRecovered?: () => void;
}

export const SessionRecoveryButtons: React.FC<SessionRecoveryButtonsProps> = ({
  onRecovered,
}) => {
  const [checking, setChecking] = useState(false);
  const [checkMsg, setCheckMsg] = useState<string | null>(null);

  const handleGrantCookieAndRetry = async () => {
    setChecking(true);
    setCheckMsg(null);
    try {
      const ok = await warmUpSession(true);
      if (ok) {
        setCheckMsg('Đã khôi phục kết nối thành công! Cô/Thầy có thể bấm thao tác lại.');
        if (onRecovered) onRecovered();
      } else {
        setCheckMsg(
          'Trình duyệt vẫn đang chặn cookie trong khung nhúng. Cô/Thầy vui lòng bấm "Mở ứng dụng ở tab mới" bên cạnh để dùng ổn định nhất.'
        );
      }
    } finally {
      setChecking(false);
    }
  };

  return (
    <div className="space-y-1.5 pt-0.5">
      <div className="flex flex-wrap items-center gap-2">
        <a
          href={typeof window !== 'undefined' ? window.location.href : '#'}
          target="_blank"
          rel="noopener noreferrer"
          className="inline-flex items-center gap-1.5 rounded-md bg-red-700 px-3 py-1.5 text-xs font-semibold text-white transition-colors hover:bg-red-800"
        >
          <ExternalLink className="h-3.5 w-3.5" />
          <span>Mở ứng dụng ở tab mới (Khuyên dùng)</span>
        </a>
        <button
          type="button"
          onClick={handleGrantCookieAndRetry}
          disabled={checking}
          className="inline-flex items-center gap-1.5 rounded-md border border-red-300 bg-white px-2.5 py-1.5 text-xs font-semibold text-red-800 transition-colors hover:bg-red-100 disabled:opacity-60"
        >
          <ShieldCheck className="h-3.5 w-3.5" />
          <span>{checking ? 'Đang thử kết nối lại...' : 'Cấp quyền Cookie & Thử lại'}</span>
        </button>
        <button
          type="button"
          onClick={() => window.location.reload()}
          className="inline-flex items-center gap-1.5 rounded-md border border-red-300 bg-white px-2.5 py-1.5 text-xs font-semibold text-red-800 transition-colors hover:bg-red-100"
        >
          <RefreshCw className="h-3.5 w-3.5" />
          <span>Tải lại trang (F5)</span>
        </button>
      </div>
      {checkMsg && <p className="text-[11px] font-medium text-red-900">{checkMsg}</p>}
    </div>
  );
};
