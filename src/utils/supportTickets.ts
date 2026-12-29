import type { User } from 'firebase/auth';
import {
  collection,
  deleteDoc,
  doc,
  getDocs,
  limit,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  where,
} from 'firebase/firestore';
import { OperationType, db, handleFirestoreError } from '../firebase';
import type {
  SupportTicketCategory,
  SupportTicketPriority,
  SupportTicketRecord,
  SupportTicketStatus,
} from '../types/report';
import { sanitizeFirestoreId } from './cloudSync';
import { saveLastUnitName } from './schoolSubmissions';

const SUPPORT_ADMIN_EMAIL = 'banglv@hcmue.edu.vn';

function clampString(val: unknown, maxLen: number): string {
  return String(val ?? '').slice(0, maxLen);
}

function docToSupportTicket(data: Record<string, unknown>): SupportTicketRecord {
  const rawCategory = data.category;
  const category: SupportTicketCategory =
    rawCategory === 'Báo lỗi kỹ thuật' || rawCategory === 'Đề xuất cải tiến'
      ? rawCategory
      : 'Hỗ trợ sử dụng';

  const priority: SupportTicketPriority = data.priority === 'Gấp' ? 'Gấp' : 'Bình thường';

  const rawStatus = data.status;
  const status: SupportTicketStatus =
    rawStatus === 'Đang xử lý' || rawStatus === 'Đã giải quyết' ? rawStatus : 'Mới gửi';

  return {
    id: String(data.id || ''),
    createdByUid: String(data.createdByUid || ''),
    createdByEmail: String(data.createdByEmail || ''),
    createdByName: String(data.createdByName || ''),
    unitName: String(data.unitName || 'Đơn vị'),
    category,
    priority,
    subject: String(data.subject || ''),
    description: String(data.description || ''),
    pageContext: String(data.pageContext || ''),
    status,
    adminReply: typeof data.adminReply === 'string' && data.adminReply ? data.adminReply : undefined,
    repliedByEmail:
      typeof data.repliedByEmail === 'string' && data.repliedByEmail
        ? data.repliedByEmail
        : undefined,
    repliedAt: typeof data.repliedAt === 'string' && data.repliedAt ? data.repliedAt : undefined,
    clientCreatedAt: String(data.clientCreatedAt || new Date().toISOString()),
  };
}

export async function createSupportTicket(params: {
  user: User;
  unitName: string;
  category: SupportTicketCategory;
  priority: SupportTicketPriority;
  subject: string;
  description: string;
  pageContext: string;
}): Promise<SupportTicketRecord> {
  const { user, unitName, category, priority, subject, description, pageContext } = params;
  const trimmedUnit = clampString(unitName.trim(), 200);
  const trimmedSubject = clampString(subject.trim(), 200);
  const trimmedDescription = clampString(description.trim(), 3000);

  if (!trimmedUnit) {
    throw new Error('Vui lòng nhập tên đơn vị công tác (Khoa/Phòng/Ban).');
  }
  if (!trimmedSubject) {
    throw new Error('Vui lòng nhập tiêu đề ngắn gọn.');
  }
  if (!trimmedDescription) {
    throw new Error('Vui lòng mô tả chi tiết lỗi hoặc nội dung cần hỗ trợ.');
  }

  saveLastUnitName(trimmedUnit);

  const safeUid = sanitizeFirestoreId(user.uid).slice(0, 32);
  const rand = Math.random().toString(36).slice(2, 7);
  const ticketId = sanitizeFirestoreId(`tk_${safeUid}_${Date.now()}_${rand}`);
  const path = `supportTickets/${ticketId}`;

  const safeEmail = clampString(user.email || '', 256);
  const safeName = clampString(user.displayName || safeEmail || trimmedUnit, 200);
  const safeContext = clampString(pageContext.trim() || 'Trang chủ', 120);
  const clientCreatedAt = new Date().toISOString();

  const payload = {
    id: ticketId,
    createdByUid: user.uid,
    createdByEmail: safeEmail,
    createdByName: safeName,
    unitName: trimmedUnit,
    category,
    priority,
    subject: trimmedSubject,
    description: trimmedDescription,
    pageContext: safeContext,
    status: 'Mới gửi' as SupportTicketStatus,
    clientCreatedAt,
    createdAt: serverTimestamp(),
    updatedAt: serverTimestamp(),
  };

  try {
    await setDoc(doc(db, 'supportTickets', ticketId), payload);
  } catch (error) {
    handleFirestoreError(error, OperationType.CREATE, path);
  }

  return docToSupportTicket(payload);
}

export async function listSupportTickets(
  user: User,
  isAdmin: boolean
): Promise<SupportTicketRecord[]> {
  const path = 'supportTickets';
  try {
    const q = isAdmin
      ? query(collection(db, 'supportTickets'), limit(200))
      : query(
          collection(db, 'supportTickets'),
          where('createdByUid', '==', user.uid),
          limit(100)
        );
    const snap = await getDocs(q);
    return snap.docs
      .map((d) => docToSupportTicket(d.data()))
      .sort(
        (a, b) =>
          new Date(b.clientCreatedAt).getTime() - new Date(a.clientCreatedAt).getTime()
      );
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, path);
  }
}

export async function replySupportTicket(params: {
  adminUser: User;
  ticketId: string;
  status: SupportTicketStatus;
  adminReply: string;
}): Promise<{ status: SupportTicketStatus; adminReply: string; repliedByEmail: string; repliedAt: string }> {
  const { adminUser, ticketId, status, adminReply } = params;
  const safeId = sanitizeFirestoreId(ticketId);
  const path = `supportTickets/${safeId}`;
  const safeReply = clampString(adminReply.trim(), 2000);
  const repliedByEmail = clampString(adminUser.email || SUPPORT_ADMIN_EMAIL, 256);
  const repliedAt = new Date().toISOString();

  const payload: Record<string, unknown> = {
    status,
    repliedByEmail,
    repliedAt,
    updatedAt: serverTimestamp(),
  };
  if (safeReply) {
    payload.adminReply = safeReply;
  }

  try {
    await updateDoc(doc(db, 'supportTickets', safeId), payload);
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }

  return { status, adminReply: safeReply, repliedByEmail, repliedAt };
}

export async function deleteSupportTicket(ticketId: string): Promise<void> {
  const safeId = sanitizeFirestoreId(ticketId);
  const path = `supportTickets/${safeId}`;
  try {
    await deleteDoc(doc(db, 'supportTickets', safeId));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}
