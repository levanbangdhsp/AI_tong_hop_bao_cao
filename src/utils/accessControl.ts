import type { User } from 'firebase/auth';
import {
  collection,
  deleteDoc,
  deleteField,
  doc,
  getDoc,
  getDocs,
  limit,
  orderBy,
  query,
  serverTimestamp,
  setDoc,
  startAfter,
  updateDoc,
  type QueryDocumentSnapshot,
} from 'firebase/firestore';
import { OperationType, db, handleFirestoreError } from '../firebase';
import type {
  AccessLogAction,
  AccessLogRecord,
  AccessUserRecord,
  AccessUserRole,
  AccessUserStatus,
  PreapprovedEmailRecord,
  PreapprovedEmailStatus,
} from '../types/report';
import { sanitizeFirestoreId } from './cloudSync';
import { saveLastUnitName } from './schoolSubmissions';

const ADMIN_DEFAULT_EMAIL = 'banglv@hcmue.edu.vn';
const EMAIL_REGEX = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;
const VERIFIED_ACCESS_CACHE_PREFIX = 'sdh_verified_access_cache_v1_';
const ACCESS_CACHE_TTL_MS = 7 * 24 * 60 * 60 * 1000;

export interface CachedVerifiedAccess {
  record: AccessUserRecord;
  isAdmin: boolean;
  verifiedAt: string;
}

export function isQuotaExceededError(err: unknown): boolean {
  const msg = (err instanceof Error ? err.message : String(err || '')).toLowerCase();
  return (
    msg.includes('quota limit exceeded') ||
    msg.includes('quota exceeded') ||
    msg.includes('resource-exhausted') ||
    msg.includes('free daily read units') ||
    msg.includes('free daily write units') ||
    msg.includes('free tier database')
  );
}

export function isOfflineOrNetworkError(err: unknown): boolean {
  const msg = (err instanceof Error ? err.message : String(err || '')).toLowerCase();
  return (
    msg.includes('client is offline') ||
    msg.includes('could not reach cloud firestore') ||
    msg.includes('backend didn\'t respond') ||
    msg.includes('unavailable') ||
    msg.includes('deadline-exceeded') ||
    msg.includes('failed to fetch') ||
    msg.includes('network error') ||
    msg.includes('network-request-failed')
  );
}

export function isPrimaryAdminEmail(email?: string | null): boolean {
  return (email || '').trim().toLowerCase() === ADMIN_DEFAULT_EMAIL;
}

export function saveVerifiedAccessCache(
  uid: string,
  record: AccessUserRecord,
  isAdmin: boolean
): void {
  if (typeof window === 'undefined' || !window.localStorage) return;
  if (!isAdmin && record.status !== 'Đang hoạt động') {
    clearVerifiedAccessCache(uid);
    return;
  }
  try {
    const payload: CachedVerifiedAccess = {
      record,
      isAdmin,
      verifiedAt: new Date().toISOString(),
    };
    window.localStorage.setItem(
      `${VERIFIED_ACCESS_CACHE_PREFIX}${uid}`,
      JSON.stringify(payload)
    );
  } catch {
    // ignore storage errors
  }
}

export function loadVerifiedAccessCache(uid: string): CachedVerifiedAccess | null {
  if (typeof window === 'undefined' || !window.localStorage) return null;
  try {
    const raw = window.localStorage.getItem(`${VERIFIED_ACCESS_CACHE_PREFIX}${uid}`);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<CachedVerifiedAccess>;
    if (!parsed.record || !parsed.verifiedAt) return null;
    const age = Date.now() - new Date(parsed.verifiedAt).getTime();
    if (!Number.isFinite(age) || age > ACCESS_CACHE_TTL_MS) return null;
    if (!parsed.isAdmin && parsed.record.status !== 'Đang hoạt động') return null;
    return {
      record: parsed.record,
      isAdmin: Boolean(parsed.isAdmin),
      verifiedAt: parsed.verifiedAt,
    };
  } catch {
    return null;
  }
}

export function clearVerifiedAccessCache(uid: string): void {
  if (typeof window === 'undefined' || !window.localStorage) return;
  try {
    window.localStorage.removeItem(`${VERIFIED_ACCESS_CACHE_PREFIX}${uid}`);
  } catch {
    // ignore
  }
}

export function preapprovedEmailToDocId(email: string): string {
  return email
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9_-]/g, '_');
}

function docToPreapprovedEmail(data: Record<string, unknown>): PreapprovedEmailRecord {
  const status: PreapprovedEmailStatus =
    data.status === 'Đã kích hoạt' ? 'Đã kích hoạt' : 'Duyệt sẵn';
  return {
    id: String(data.id || ''),
    email: String(data.email || ''),
    unitName: String(data.unitName || ''),
    note: typeof data.note === 'string' && data.note ? data.note : undefined,
    status,
    addedByEmail: String(data.addedByEmail || ADMIN_DEFAULT_EMAIL),
    clientCreatedAt: String(data.clientCreatedAt || new Date().toISOString()),
  };
}

function clampString(val: unknown, maxLen: number): string {
  return String(val ?? '').slice(0, maxLen);
}

export function getDeviceSummary(): string {
  if (typeof navigator === 'undefined') return 'Trình duyệt web';
  const ua = navigator.userAgent || '';

  let browser = 'Trình duyệt';
  if (/Edg\//i.test(ua)) browser = 'Edge';
  else if (/OPR\/|Opera/i.test(ua)) browser = 'Opera';
  else if (/Chrome\//i.test(ua) && !/Chromium/i.test(ua)) browser = 'Chrome';
  else if (/Firefox\//i.test(ua)) browser = 'Firefox';
  else if (/Safari\//i.test(ua) && !/Chrome\//i.test(ua)) browser = 'Safari';

  let os = 'Máy tính';
  if (/Windows/i.test(ua)) os = 'Windows';
  else if (/Macintosh|Mac OS X/i.test(ua)) os = 'macOS';
  else if (/Android/i.test(ua)) os = 'Android';
  else if (/iPhone|iPad|iPod/i.test(ua)) os = 'iOS';
  else if (/Linux/i.test(ua)) os = 'Linux';

  return clampString(`${browser} · ${os}`, 160);
}

function docToAccessUser(data: Record<string, unknown>): AccessUserRecord {
  const rawStatus = data.status;
  const status: AccessUserStatus =
    rawStatus === 'Đang hoạt động' || rawStatus === 'Đã khóa' ? rawStatus : 'Chờ duyệt';

  const role: AccessUserRole = data.role === 'admin' ? 'admin' : 'unit';

  return {
    uid: String(data.uid || ''),
    email: String(data.email || ''),
    displayName: String(data.displayName || ''),
    unitName: String(data.unitName || ''),
    requestNote:
      typeof data.requestNote === 'string' && data.requestNote ? data.requestNote : undefined,
    status,
    role,
    lockReason:
      typeof data.lockReason === 'string' && data.lockReason ? data.lockReason : undefined,
    lastDevice:
      typeof data.lastDevice === 'string' && data.lastDevice ? data.lastDevice : undefined,
    lastLoginAt: String(data.lastLoginAt || new Date().toISOString()),
    lastLogoutAt:
      typeof data.lastLogoutAt === 'string' && data.lastLogoutAt ? data.lastLogoutAt : undefined,
    approvedByEmail:
      typeof data.approvedByEmail === 'string' && data.approvedByEmail
        ? data.approvedByEmail
        : undefined,
    approvedAt:
      typeof data.approvedAt === 'string' && data.approvedAt ? data.approvedAt : undefined,
    loginCount: typeof data.loginCount === 'number' && Number.isFinite(data.loginCount)
      ? Math.max(0, Math.floor(data.loginCount))
      : 0,
  };
}

function docToAccessLog(data: Record<string, unknown>): AccessLogRecord {
  const rawAction = data.action;
  const allowed: AccessLogAction[] = [
    'Đăng nhập',
    'Đăng xuất',
    'Yêu cầu cấp quyền',
    'Phê duyệt',
    'Khóa tài khoản',
    'Mở khóa',
    'Cập nhật đơn vị',
    'Duyệt sẵn email',
  ];
  const action: AccessLogAction = allowed.includes(rawAction as AccessLogAction)
    ? (rawAction as AccessLogAction)
    : 'Đăng nhập';

  return {
    id: String(data.id || ''),
    userUid: String(data.userUid || ''),
    userEmail: String(data.userEmail || ''),
    userName: String(data.userName || ''),
    unitName: String(data.unitName || ''),
    action,
    deviceInfo: String(data.deviceInfo || 'Trình duyệt web'),
    note: typeof data.note === 'string' && data.note ? data.note : undefined,
    clientTimestamp: String(data.clientTimestamp || new Date().toISOString()),
  };
}

async function writeAccessLog(params: {
  userUid: string;
  userEmail: string;
  userName: string;
  unitName: string;
  action: AccessLogAction;
  note?: string;
}): Promise<AccessLogRecord | null> {
  const safeUid = sanitizeFirestoreId(params.userUid).slice(0, 32);
  const rand = Math.random().toString(36).slice(2, 7);
  const logId = sanitizeFirestoreId(`log_${safeUid}_${Date.now()}_${rand}`);
  const path = `accessLogs/${logId}`;
  const clientTimestamp = new Date().toISOString();

  const payload: Record<string, unknown> = {
    id: logId,
    userUid: params.userUid,
    userEmail: clampString(params.userEmail || ADMIN_DEFAULT_EMAIL, 256),
    userName: clampString(params.userName || '', 200),
    unitName: clampString(params.unitName || '', 200),
    action: params.action,
    deviceInfo: getDeviceSummary(),
    clientTimestamp,
    createdAt: serverTimestamp(),
  };

  if (params.note && params.note.trim()) {
    payload.note = clampString(params.note.trim(), 500);
  }

  try {
    await setDoc(doc(db, 'accessLogs', logId), payload);
    return docToAccessLog(payload);
  } catch (err) {
    // Audit logging should not break sign-in or sign-out UX
    console.warn('Unable to write access log:', path, err);
    return null;
  }
}

export async function ensureAndCheckAccessUser(
  user: User,
  isAdmin: boolean,
  shouldLogLogin = false
): Promise<AccessUserRecord> {
  const userId = user.uid;
  const ref = doc(db, 'accessUsers', userId);
  const path = `accessUsers/${userId}`;
  const nowIso = new Date().toISOString();
  const device = getDeviceSummary();
  const email = clampString(user.email || '', 256);
  const displayName = clampString(user.displayName || email.split('@')[0] || '', 200);

  let snapData: Record<string, unknown> | null = null;
  try {
    const snap = await getDoc(ref);
    if (snap.exists()) {
      snapData = snap.data() as Record<string, unknown>;
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }

  if (!snapData) {
    let matchedPreapproval: PreapprovedEmailRecord | null = null;
    if (!isAdmin && email && email.length <= 120) {
      try {
        const preId = preapprovedEmailToDocId(email);
        const preSnap = await getDoc(doc(db, 'preapprovedEmails', preId));
        if (preSnap.exists()) {
          const candidate = docToPreapprovedEmail(preSnap.data() as Record<string, unknown>);
          if (
            candidate.status === 'Duyệt sẵn' &&
            candidate.email.toLowerCase() === email.trim().toLowerCase()
          ) {
            matchedPreapproval = candidate;
          }
        }
      } catch {
        // Ignore optional pre-approval lookup error; falls back to Chờ duyệt safely
      }
    }

    const initialStatus: AccessUserStatus =
      isAdmin || matchedPreapproval ? 'Đang hoạt động' : 'Chờ duyệt';
    const initialRole: AccessUserRole = isAdmin ? 'admin' : 'unit';
    const initialUnit = isAdmin
      ? 'Phòng Sau đại học (Quản trị)'
      : matchedPreapproval
        ? matchedPreapproval.unitName
        : '';

    const payload: Record<string, unknown> = {
      uid: userId,
      email,
      displayName,
      unitName: initialUnit,
      status: initialStatus,
      role: initialRole,
      lastDevice: device,
      lastLoginAt: nowIso,
      loginCount: 1,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    };

    if (isAdmin) {
      payload.approvedByEmail = clampString(user.email || ADMIN_DEFAULT_EMAIL, 256);
      payload.approvedAt = nowIso;
    } else if (matchedPreapproval) {
      payload.approvedByEmail = matchedPreapproval.addedByEmail;
      payload.approvedAt = nowIso;
    }

    try {
      await setDoc(ref, payload);
    } catch (error) {
      handleFirestoreError(error, OperationType.CREATE, path);
    }

    if (matchedPreapproval) {
      try {
        await updateDoc(doc(db, 'preapprovedEmails', matchedPreapproval.id), {
          status: 'Đã kích hoạt',
          updatedAt: serverTimestamp(),
        });
      } catch {
        // Optional status update on preapproved record
      }
    }

    if ((isAdmin || matchedPreapproval) && initialUnit) {
      saveLastUnitName(initialUnit);
    }

    await writeAccessLog({
      userUid: userId,
      userEmail: email,
      userName: displayName,
      unitName: initialUnit || 'Chưa khai báo',
      action: isAdmin ? 'Đăng nhập' : matchedPreapproval ? 'Duyệt sẵn email' : 'Yêu cầu cấp quyền',
      note: isAdmin
        ? 'Khởi tạo phiên làm việc Quản trị hệ thống'
        : matchedPreapproval
          ? `Tự động kích hoạt theo danh sách duyệt sẵn bởi ${matchedPreapproval.addedByEmail}`
          : 'Tài khoản Google mới đăng nhập, đang chờ Thầy duyệt',
    });

    return docToAccessUser(payload);
  }

  const existing = docToAccessUser(snapData);

  // Never attempt to mutate a locked account from the client
  if (existing.status === 'Đã khóa' && !isAdmin) {
    return existing;
  }

  // Admin account self-heals to active admin if ever out of sync
  if (isAdmin && (existing.status !== 'Đang hoạt động' || existing.role !== 'admin')) {
    const healPayload: Record<string, unknown> = {
      status: 'Đang hoạt động',
      role: 'admin',
      displayName,
      email,
      lastDevice: device,
      lastLoginAt: nowIso,
      loginCount: existing.loginCount + (shouldLogLogin ? 1 : 0),
      approvedByEmail: email || ADMIN_DEFAULT_EMAIL,
      approvedAt: nowIso,
      lockReason: deleteField(),
      updatedAt: serverTimestamp(),
    };
    try {
      await updateDoc(ref, healPayload);
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, path);
    }
    return {
      ...existing,
      status: 'Đang hoạt động',
      role: 'admin',
      displayName,
      email,
      lastDevice: device,
      lastLoginAt: nowIso,
      loginCount: existing.loginCount + (shouldLogLogin ? 1 : 0),
      lockReason: undefined,
    };
  }

  // If previously pending, check whether admin subsequently pre-approved this email
  if (!isAdmin && existing.status === 'Chờ duyệt' && email && email.length <= 120) {
    try {
      const preId = preapprovedEmailToDocId(email);
      const preSnap = await getDoc(doc(db, 'preapprovedEmails', preId));
      if (preSnap.exists()) {
        const pre = docToPreapprovedEmail(preSnap.data() as Record<string, unknown>);
        if (pre.status === 'Duyệt sẵn' && pre.email.toLowerCase() === email.trim().toLowerCase()) {
          const nextCount = existing.loginCount + (shouldLogLogin ? 1 : 0);
          await updateDoc(ref, {
            status: 'Đang hoạt động',
            unitName: pre.unitName,
            approvedByEmail: pre.addedByEmail,
            approvedAt: nowIso,
            displayName,
            email,
            lastLoginAt: nowIso,
            lastDevice: device,
            loginCount: nextCount,
            updatedAt: serverTimestamp(),
          });
          try {
            await updateDoc(doc(db, 'preapprovedEmails', pre.id), {
              status: 'Đã kích hoạt',
              updatedAt: serverTimestamp(),
            });
          } catch {
            // ignore optional status flip
          }
          saveLastUnitName(pre.unitName);
          await writeAccessLog({
            userUid: userId,
            userEmail: email,
            userName: displayName,
            unitName: pre.unitName,
            action: 'Duyệt sẵn email',
            note: `Tự động kích hoạt từ trạng thái chờ theo danh sách duyệt sẵn của ${pre.addedByEmail}`,
          });
          return {
            ...existing,
            status: 'Đang hoạt động',
            unitName: pre.unitName,
            approvedByEmail: pre.addedByEmail,
            approvedAt: nowIso,
            displayName,
            email,
            lastLoginAt: nowIso,
            lastDevice: device,
            loginCount: nextCount,
          };
        }
      }
    } catch {
      // keep pending safely if pre-approval activation fails
    }
  }

  if (existing.status === 'Đang hoạt động' && existing.unitName) {
    saveLastUnitName(existing.unitName);
  }

  if (shouldLogLogin) {
    const nextCount = existing.loginCount + 1;
    const heartbeat: Record<string, unknown> = {
      displayName,
      email,
      lastDevice: device,
      lastLoginAt: nowIso,
      loginCount: nextCount,
      updatedAt: serverTimestamp(),
    };

    try {
      await updateDoc(ref, heartbeat);
      existing.displayName = displayName;
      existing.email = email;
      existing.lastDevice = device;
      existing.lastLoginAt = nowIso;
      existing.loginCount = nextCount;
    } catch (err) {
      console.warn('Unable to update login heartbeat:', err);
    }

    if (existing.status === 'Đang hoạt động') {
      await writeAccessLog({
        userUid: userId,
        userEmail: email,
        userName: displayName,
        unitName: existing.unitName || 'Chưa phân đơn vị',
        action: 'Đăng nhập',
      });
    }
  }

  return existing;
}

export async function updatePendingRequestInfo(
  user: User,
  unitName: string,
  requestNote: string
): Promise<AccessUserRecord> {
  const safeUnit = clampString(unitName.trim(), 200);
  const safeNote = clampString(requestNote.trim(), 1000);
  if (!safeUnit) {
    throw new Error('Vui lòng nhập tên Khoa / Phòng / Ban của Thầy/Cô.');
  }

  const ref = doc(db, 'accessUsers', user.uid);
  const path = `accessUsers/${user.uid}`;
  const email = clampString(user.email || '', 256);
  const displayName = clampString(user.displayName || email.split('@')[0] || '', 200);

  const payload: Record<string, unknown> = {
    displayName,
    email,
    unitName: safeUnit,
    requestNote: safeNote,
    lastDevice: getDeviceSummary(),
    updatedAt: serverTimestamp(),
  };

  try {
    await updateDoc(ref, payload);
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }

  saveLastUnitName(safeUnit);

  const fresh = await getDoc(ref);
  if (fresh.exists()) {
    return docToAccessUser(fresh.data() as Record<string, unknown>);
  }
  return docToAccessUser({
    ...payload,
    uid: user.uid,
    status: 'Chờ duyệt',
    role: 'unit',
    lastLoginAt: new Date().toISOString(),
    loginCount: 1,
  });
}

export async function recordUserLogout(
  user: User,
  record: AccessUserRecord | null
): Promise<void> {
  if (!user || !record || record.status === 'Đã khóa') return;

  const nowIso = new Date().toISOString();
  const ref = doc(db, 'accessUsers', user.uid);
  try {
    await updateDoc(ref, {
      lastLogoutAt: nowIso,
      lastDevice: getDeviceSummary(),
      updatedAt: serverTimestamp(),
    });
  } catch {
    // Do not block sign-out if network or rule prevents heartbeat write
  }

  await writeAccessLog({
    userUid: user.uid,
    userEmail: user.email || record.email,
    userName: user.displayName || record.displayName,
    unitName: record.unitName || 'Chưa phân đơn vị',
    action: 'Đăng xuất',
  });
}

export async function listAccessUsers(): Promise<AccessUserRecord[]> {
  const path = 'accessUsers';
  try {
    const q = query(collection(db, 'accessUsers'), limit(200));
    const snap = await getDocs(q);
    return snap.docs
      .map((d) => docToAccessUser(d.data() as Record<string, unknown>))
      .sort((a, b) => {
        const order: Record<AccessUserStatus, number> = {
          'Chờ duyệt': 0,
          'Đã khóa': 1,
          'Đang hoạt động': 2,
        };
        const diff = order[a.status] - order[b.status];
        if (diff !== 0) return diff;
        return new Date(b.lastLoginAt).getTime() - new Date(a.lastLoginAt).getTime();
      });
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, path);
  }
}

export interface AccessLogsPageResult {
  logs: AccessLogRecord[];
  lastDoc: QueryDocumentSnapshot | null;
  hasMore: boolean;
}

export async function listAccessLogsPage(
  pageSize = 50,
  afterDoc?: QueryDocumentSnapshot | null
): Promise<AccessLogsPageResult> {
  const path = 'accessLogs';
  const safeSize = Math.max(10, Math.min(pageSize, 100));
  try {
    const q = afterDoc
      ? query(
          collection(db, 'accessLogs'),
          orderBy('clientTimestamp', 'desc'),
          startAfter(afterDoc),
          limit(safeSize)
        )
      : query(
          collection(db, 'accessLogs'),
          orderBy('clientTimestamp', 'desc'),
          limit(safeSize)
        );
    const snap = await getDocs(q);
    return {
      logs: snap.docs.map((d) => docToAccessLog(d.data() as Record<string, unknown>)),
      lastDoc: snap.docs.length > 0 ? snap.docs[snap.docs.length - 1] : null,
      hasMore: snap.docs.length === safeSize,
    };
  } catch (error) {
    // Fallback without orderBy only if needed (still strictly bounded to safeSize)
    const fallbackMsg = error instanceof Error ? error.message : String(error);
    if (fallbackMsg.toLowerCase().includes('index')) {
      const snap = await getDocs(query(collection(db, 'accessLogs'), limit(safeSize)));
      const logs = snap.docs
        .map((d) => docToAccessLog(d.data() as Record<string, unknown>))
        .sort(
          (a, b) =>
            new Date(b.clientTimestamp).getTime() - new Date(a.clientTimestamp).getTime()
        );
      return { logs, lastDoc: null, hasMore: false };
    }
    handleFirestoreError(error, OperationType.LIST, path);
  }
}

export async function listAccessLogs(pageSize = 50): Promise<AccessLogRecord[]> {
  const page = await listAccessLogsPage(pageSize);
  return page.logs;
}

export async function approveAccessUser(
  adminUser: User,
  target: AccessUserRecord,
  unitName: string
): Promise<{ user: AccessUserRecord; log: AccessLogRecord | null }> {
  const safeUnit = clampString(unitName.trim() || target.unitName || 'Đơn vị', 200);
  const nowIso = new Date().toISOString();
  const approvedByEmail = clampString(adminUser.email || ADMIN_DEFAULT_EMAIL, 256);
  const ref = doc(db, 'accessUsers', target.uid);
  const path = `accessUsers/${target.uid}`;

  try {
    await updateDoc(ref, {
      status: 'Đang hoạt động',
      unitName: safeUnit,
      approvedByEmail,
      approvedAt: nowIso,
      lockReason: deleteField(),
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }

  const log = await writeAccessLog({
    userUid: target.uid,
    userEmail: target.email,
    userName: target.displayName,
    unitName: safeUnit,
    action: 'Phê duyệt',
    note: `Duyệt bởi ${approvedByEmail} · Đơn vị cố định: ${safeUnit}`,
  });

  return {
    user: {
      ...target,
      status: 'Đang hoạt động',
      unitName: safeUnit,
      approvedByEmail,
      approvedAt: nowIso,
      lockReason: undefined,
    },
    log,
  };
}

export async function lockAccessUser(
  adminUser: User,
  target: AccessUserRecord,
  lockReason: string
): Promise<{ user: AccessUserRecord; log: AccessLogRecord | null }> {
  if (target.uid === adminUser.uid || target.role === 'admin') {
    throw new Error('Không thể tự khóa tài khoản Quản trị hệ thống.');
  }
  const safeReason = clampString(
    lockReason.trim() || 'Tạm khóa bởi Quản trị viên Phòng Sau đại học.',
    500
  );
  const ref = doc(db, 'accessUsers', target.uid);
  const path = `accessUsers/${target.uid}`;

  try {
    await updateDoc(ref, {
      status: 'Đã khóa',
      lockReason: safeReason,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }

  const log = await writeAccessLog({
    userUid: target.uid,
    userEmail: target.email,
    userName: target.displayName,
    unitName: target.unitName || 'Chưa phân đơn vị',
    action: 'Khóa tài khoản',
    note: `Khóa bởi ${adminUser.email || ADMIN_DEFAULT_EMAIL}: ${safeReason}`,
  });

  return {
    user: {
      ...target,
      status: 'Đã khóa',
      lockReason: safeReason,
    },
    log,
  };
}

export async function unlockAccessUser(
  adminUser: User,
  target: AccessUserRecord
): Promise<{ user: AccessUserRecord; log: AccessLogRecord | null }> {
  const ref = doc(db, 'accessUsers', target.uid);
  const path = `accessUsers/${target.uid}`;

  try {
    await updateDoc(ref, {
      status: 'Đang hoạt động',
      lockReason: deleteField(),
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }

  const log = await writeAccessLog({
    userUid: target.uid,
    userEmail: target.email,
    userName: target.displayName,
    unitName: target.unitName || 'Chưa phân đơn vị',
    action: 'Mở khóa',
    note: `Mở khóa bởi ${adminUser.email || ADMIN_DEFAULT_EMAIL}`,
  });

  return {
    user: {
      ...target,
      status: 'Đang hoạt động',
      lockReason: undefined,
    },
    log,
  };
}

export async function updateAccessUserUnit(
  adminUser: User,
  target: AccessUserRecord,
  unitName: string
): Promise<{ user: AccessUserRecord; log: AccessLogRecord | null }> {
  const safeUnit = clampString(unitName.trim(), 200);
  if (!safeUnit) {
    throw new Error('Tên đơn vị không được để trống.');
  }
  const ref = doc(db, 'accessUsers', target.uid);
  const path = `accessUsers/${target.uid}`;

  try {
    await updateDoc(ref, {
      unitName: safeUnit,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }

  const log = await writeAccessLog({
    userUid: target.uid,
    userEmail: target.email,
    userName: target.displayName,
    unitName: safeUnit,
    action: 'Cập nhật đơn vị',
    note: `Đổi từ "${target.unitName || 'Chưa đặt'}" sang "${safeUnit}" bởi ${adminUser.email || ADMIN_DEFAULT_EMAIL}`,
  });

  return {
    user: {
      ...target,
      unitName: safeUnit,
    },
    log,
  };
}

export async function deleteAccessUser(targetUid: string): Promise<void> {
  const path = `accessUsers/${targetUid}`;
  try {
    await deleteDoc(doc(db, 'accessUsers', targetUid));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

export async function listPreapprovedEmails(): Promise<PreapprovedEmailRecord[]> {
  const path = 'preapprovedEmails';
  try {
    const q = query(collection(db, 'preapprovedEmails'), limit(200));
    const snap = await getDocs(q);
    return snap.docs
      .map((d) => docToPreapprovedEmail(d.data() as Record<string, unknown>))
      .sort((a, b) => {
        if (a.status !== b.status) return a.status === 'Duyệt sẵn' ? -1 : 1;
        return new Date(b.clientCreatedAt).getTime() - new Date(a.clientCreatedAt).getTime();
      });
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, path);
  }
}

export interface BatchPreapproveItemInput {
  email: string;
  unitName: string;
  note?: string;
}

export interface BatchPreapproveResult {
  addedPreapproved: PreapprovedEmailRecord[];
  activatedUsers: AccessUserRecord[];
  createdLogs: AccessLogRecord[];
  skippedMessages: string[];
}

export async function addPreapprovedEmails(params: {
  adminUser: User;
  items: BatchPreapproveItemInput[];
  existingUsers: AccessUserRecord[];
}): Promise<BatchPreapproveResult> {
  const { adminUser, items, existingUsers } = params;
  const addedByEmail = clampString(adminUser.email || ADMIN_DEFAULT_EMAIL, 256);

  const addedPreapproved: PreapprovedEmailRecord[] = [];
  const activatedUsers: AccessUserRecord[] = [];
  const createdLogs: AccessLogRecord[] = [];
  const skippedMessages: string[] = [];
  const seenEmails = new Set<string>();

  for (const raw of items) {
    const email = raw.email.trim().toLowerCase();
    const unitName = clampString(raw.unitName.trim(), 200);
    const note = raw.note ? clampString(raw.note.trim(), 500) : '';

    if (!email) continue;
    if (seenEmails.has(email)) continue;
    seenEmails.add(email);

    if (email.length > 120 || !EMAIL_REGEX.test(email)) {
      skippedMessages.push(`Email không hợp lệ hoặc quá dài: ${raw.email}`);
      continue;
    }
    if (!unitName) {
      skippedMessages.push(`Thiếu tên đơn vị cho email ${email}`);
      continue;
    }

    const matchedExisting = existingUsers.find(
      (u) => u.email.trim().toLowerCase() === email
    );

    if (matchedExisting) {
      if (matchedExisting.status === 'Đang hoạt động') {
        if (matchedExisting.unitName !== unitName && matchedExisting.role !== 'admin') {
          const updated = await updateAccessUserUnit(adminUser, matchedExisting, unitName);
          activatedUsers.push(updated.user);
          if (updated.log) createdLogs.push(updated.log);
        } else {
          skippedMessages.push(`${email} đã đang hoạt động sẵn.`);
        }
        continue;
      }

      if (matchedExisting.status === 'Chờ duyệt') {
        const approved = await approveAccessUser(adminUser, matchedExisting, unitName);
        activatedUsers.push(approved.user);
        if (approved.log) createdLogs.push(approved.log);
        continue;
      }

      if (matchedExisting.status === 'Đã khóa') {
        skippedMessages.push(
          `${email} hiện đang ở trạng thái Đã khóa (Thầy dùng nút Mở khóa trực tiếp nếu muốn mở lại).`
        );
        continue;
      }
    }

    const docId = preapprovedEmailToDocId(email);
    const path = `preapprovedEmails/${docId}`;
    const clientCreatedAt = new Date().toISOString();

    const payload: Record<string, unknown> = {
      id: docId,
      email,
      unitName,
      status: 'Duyệt sẵn' as PreapprovedEmailStatus,
      addedByEmail,
      clientCreatedAt,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    };
    if (note) {
      payload.note = note;
    }

    try {
      await setDoc(doc(db, 'preapprovedEmails', docId), payload);
    } catch (error) {
      handleFirestoreError(error, OperationType.CREATE, path);
    }

    const log = await writeAccessLog({
      userUid: docId,
      userEmail: email,
      userName: unitName,
      unitName,
      action: 'Duyệt sẵn email',
      note: `Thêm vào danh sách duyệt sẵn bởi ${addedByEmail}${note ? ` · ${note}` : ''}`,
    });
    if (log) createdLogs.push(log);

    addedPreapproved.push(docToPreapprovedEmail(payload));
  }

  return { addedPreapproved, activatedUsers, createdLogs, skippedMessages };
}

export async function deletePreapprovedEmail(id: string): Promise<void> {
  const safeId = sanitizeFirestoreId(id);
  const path = `preapprovedEmails/${safeId}`;
  try {
    await deleteDoc(doc(db, 'preapprovedEmails', safeId));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

