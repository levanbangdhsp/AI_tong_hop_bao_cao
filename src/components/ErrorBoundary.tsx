import React from 'react';

interface ErrorBoundaryState {
  hasError: boolean;
  message: string;
}

export class ErrorBoundary extends React.Component<
  { children: React.ReactNode },
  ErrorBoundaryState
> {
  constructor(props: { children: React.ReactNode }) {
    super(props);
    this.state = { hasError: false, message: '' };
  }

  static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    return {
      hasError: true,
      message: error?.message || 'Đã xảy ra lỗi không mong muốn trong ứng dụng.',
    };
  }

  componentDidCatch(error: Error, info: React.ErrorInfo): void {
    console.error('Application ErrorBoundary caught error:', error, info);
  }

  render() {
    if (this.state.hasError) {
      return (
        <div className="flex min-h-screen items-center justify-center bg-slate-50 p-6">
          <div className="max-w-md rounded-xl border border-red-200 bg-white p-6 shadow-sm space-y-3">
            <h2 className="font-display text-base font-bold text-slate-900">
              Ứng dụng gặp sự cố tạm thời
            </h2>
            <p className="text-xs leading-relaxed text-slate-600">
              Hệ thống vừa gặp lỗi hiển thị hoặc kết nối dữ liệu. Cô/Thầy vui lòng tải lại trang để tiếp tục.
            </p>
            {this.state.message && (
              <p className="rounded bg-red-50 px-3 py-2 text-[11px] text-red-700 break-words">
                {this.state.message.slice(0, 240)}
              </p>
            )}
            <button
              type="button"
              onClick={() => window.location.reload()}
              className="rounded-lg bg-blue-900 px-4 py-2 text-xs font-semibold text-white hover:bg-blue-800"
            >
              Tải lại trang
            </button>
          </div>
        </div>
      );
    }
    return this.props.children;
  }
}
