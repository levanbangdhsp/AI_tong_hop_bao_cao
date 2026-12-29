export async function warmUpSession(tryStorageAccess = false): Promise<boolean> {
  const probe = async (url: string): Promise<boolean> => {
    try {
      const res = await fetch(url, {
        method: 'GET',
        credentials: 'same-origin',
        redirect: 'follow',
        cache: 'no-store',
      });
      const ct = (res.headers.get('content-type') || '').toLowerCase();
      if (res.ok && ct.includes('application/json')) {
        return true;
      }
    } catch {
      // Cross-origin redirect to auth bridge or network issue
    }
    return false;
  };

  if (await probe('/api/health')) {
    return true;
  }

  if (
    tryStorageAccess &&
    typeof document !== 'undefined' &&
    typeof document.requestStorageAccess === 'function'
  ) {
    try {
      await document.requestStorageAccess();
      if (await probe('/api/health?__storage_access_granted=1')) {
        return true;
      }
    } catch {
      // Browser denied automatic storage access without direct interaction on prompt
    }
  }

  return false;
}

export function isSessionOrNetworkMessage(message: string): boolean {
  return /tải lại|tab mới|phiên|cookie|NetworkError|kết nối/i.test(message);
}

export function throwFriendlyFetchError(err: unknown): never {
  const msg = err instanceof Error ? err.message : String(err);
  if (/NetworkError|Failed to fetch|Load failed|network/i.test(msg)) {
    throw new Error(
      'Trình duyệt đang chặn cookie hoặc phiên xem trước đã hết hạn. Cô/Thầy vui lòng bấm "Mở ứng dụng ở tab mới" (khuyên dùng trên Firefox/Safari) hoặc bấm "Tải lại trang" rồi thử lại.'
    );
  }
  throw err instanceof Error ? err : new Error(msg);
}

export async function parseJsonApiResponse<T>(response: Response): Promise<T> {
  if (response.type === 'opaqueredirect' || response.status === 0) {
    throw new Error(
      'Phiên kết nối trình duyệt vừa hết hạn hoặc trình duyệt đang chặn cookie trong khung xem trước. Cô/Thầy vui lòng bấm "Mở ứng dụng ở tab mới" (nếu dùng Firefox/Safari) hoặc "Tải lại trang" rồi thử lại.'
    );
  }

  const rawText = await response.text();
  const contentType = (response.headers.get('content-type') || '').toLowerCase();
  const trimmed = rawText.trim();
  const looksLikeHtml =
    contentType.includes('text/html') ||
    trimmed.startsWith('<!doctype') ||
    trimmed.startsWith('<html') ||
    trimmed.startsWith('<');

  if (response.redirected || looksLikeHtml) {
    const isAuthOrCookieRedirect =
      response.url.includes('__cookie_check') ||
      response.url.includes('aistudio.google.com') ||
      response.url.includes('accounts.google.com') ||
      rawText.includes('__cookie_check') ||
      rawText.includes('storageAccess') ||
      rawText.includes('applet-auth-bridge');

    if (isAuthOrCookieRedirect) {
      throw new Error(
        'Phiên kết nối trình duyệt vừa hết hạn hoặc trình duyệt đang chặn cookie trong khung xem trước. Cô/Thầy vui lòng bấm "Mở ứng dụng ở tab mới" (nếu dùng Firefox/Safari) hoặc "Tải lại trang" rồi thử lại.'
      );
    }

    throw new Error(
      `Máy chủ trả về trang HTML thay vì dữ liệu JSON (HTTP ${response.status}). Cô/Thầy vui lòng tải lại trang (F5) và thử lại.`
    );
  }

  let data: Partial<T> & { error?: string } = {};
  try {
    data = rawText ? (JSON.parse(rawText) as Partial<T> & { error?: string }) : {};
  } catch {
    const statusMsg =
      response.status === 413
        ? 'Tổng dung lượng tệp tải lên vượt quá giới hạn của máy chủ (413). Vui lòng giảm kích thước tệp hoặc chia nhỏ nguồn.'
        : response.status === 504 || response.status === 502
          ? `Máy chủ xử lý quá thời gian chờ (${response.status}). Vui lòng thử lại hoặc giảm số lượng ảnh/PDF cùng lúc.`
          : `Máy chủ trả về phản hồi không phải JSON hợp lệ (HTTP ${response.status}). Vui lòng tải lại trang (F5) rồi thử lại.`;
    throw new Error(statusMsg);
  }

  if (!response.ok) {
    throw new Error(data?.error || `Lỗi máy chủ (${response.status})`);
  }

  return data as T;
}
