import type { User } from 'firebase/auth';
import {
  collection,
  deleteDoc,
  doc,
  getDoc,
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
  CustomReportAccent,
  CustomReportPreset,
  MasterDatasetRecord,
  MasterDomain,
  ReportRecord,
  ReportType,
  SavedReportTemplate,
  ThemeId,
} from '../types/report';
import {
  type SerializedTemplateBinary,
  exportAllLibraryTemplates,
  exportAllStoredTemplates,
  importLibraryTemplates,
  importStoredTemplates,
  loadLibraryTemplateBinary,
  serializeStoredTemplateBinary,
} from './templateStore';

const VALID_THEMES: ThemeId[] = [
  'hcmue-blue',
  'emerald-campus',
  'warm-ivory',
  'indigo-plum',
];

const VALID_DOMAINS: MasterDomain[] = [
  'Tuyển sinh',
  'Quy mô đào tạo',
  'Đào tạo',
  'Bảo vệ',
  'Nghỉ học',
  'Tốt nghiệp',
];

const MAX_INLINE_BASE64_LEN = 700_000;
const CHUNK_BYTE_BUDGET = 480_000;
const CHUNK_BASE64_LEN = 550_000;
const SINGLE_DOC_JSON_BUDGET = 450_000;
const MAX_CHUNKS_PER_ITEM = 90;
const CHUNKED_TEMPLATE_MARKER = '__CHUNKED__';

type SyncChunkParentType = 'report' | 'vault' | 'template' | 'savedTemplate';

interface StoredSyncChunkRecord {
  id: string;
  parentType: SyncChunkParentType;
  parentId: string;
  chunkIndex: number;
  totalChunks: number;
  payload: string;
}

interface SyncItemMeta {
  updatedAt: string;
  hash: string;
  chunkCount: number;
  chunkHashes?: string[];
}

interface LocalCloudSyncMeta {
  lastSyncedAt?: string;
  items: Record<string, SyncItemMeta>;
}

const SYNC_META_PREFIX = 'sdh_cloud_sync_meta_v1_';

function makeMetaKey(parentType: SyncChunkParentType, parentId: string): string {
  return `${parentType}::${sanitizeFirestoreId(parentId)}`;
}

function loadLocalSyncMeta(uid: string): LocalCloudSyncMeta {
  if (typeof window === 'undefined' || !window.localStorage) {
    return { items: {} };
  }
  try {
    const raw = window.localStorage.getItem(`${SYNC_META_PREFIX}${uid}`);
    if (!raw) return { items: {} };
    const parsed = JSON.parse(raw) as Partial<LocalCloudSyncMeta>;
    return {
      lastSyncedAt: typeof parsed.lastSyncedAt === 'string' ? parsed.lastSyncedAt : undefined,
      items: parsed.items && typeof parsed.items === 'object' ? parsed.items : {},
    };
  } catch {
    return { items: {} };
  }
}

function saveLocalSyncMeta(uid: string, meta: LocalCloudSyncMeta): void {
  if (typeof window === 'undefined' || !window.localStorage) return;
  try {
    window.localStorage.setItem(`${SYNC_META_PREFIX}${uid}`, JSON.stringify(meta));
  } catch {
    // Ignore storage quota errors for tiny sync metadata
  }
}

function recordItemSyncMeta(
  uid: string,
  parentType: SyncChunkParentType,
  parentId: string,
  entry: SyncItemMeta,
  existingMeta?: LocalCloudSyncMeta
): void {
  const meta = existingMeta ?? loadLocalSyncMeta(uid);
  meta.items[makeMetaKey(parentType, parentId)] = entry;
  if (!existingMeta) {
    saveLocalSyncMeta(uid, meta);
  }
}

function removeItemSyncMeta(
  uid: string,
  parentType: SyncChunkParentType,
  parentId: string,
  existingMeta?: LocalCloudSyncMeta
): void {
  const meta = existingMeta ?? loadLocalSyncMeta(uid);
  delete meta.items[makeMetaKey(parentType, parentId)];
  if (!existingMeta) {
    saveLocalSyncMeta(uid, meta);
  }
}

export function getLastCloudSyncTimestamp(uid: string): string | null {
  return loadLocalSyncMeta(uid).lastSyncedAt || null;
}

export function clearLocalSyncMeta(uid: string): void {
  if (typeof window === 'undefined' || !window.localStorage) return;
  try {
    window.localStorage.removeItem(`${SYNC_META_PREFIX}${uid}`);
  } catch {
    // ignore
  }
}

const utf8Encoder = new TextEncoder();

function utf8ByteLength(text: string): number {
  if (!text) return 0;
  return utf8Encoder.encode(text).length;
}

function splitStringByUtf8ByteBudget(text: string, maxBytes = CHUNK_BYTE_BUDGET): string[] {
  if (!text) return [];
  if (utf8ByteLength(text) <= maxBytes) return [text];

  const chunks: string[] = [];
  let cursor = 0;
  const totalLen = text.length;

  while (cursor < totalLen) {
    // Initial conservative slice estimate (UTF-8 max 3 bytes/char for Vietnamese BMP, 4 for astral)
    let end = Math.min(totalLen, cursor + Math.max(1000, Math.floor(maxBytes / 2)));
    // Expand greedily in medium steps while comfortably under budget
    while (end < totalLen) {
      const nextEnd = Math.min(totalLen, end + 60_000);
      if (utf8ByteLength(text.slice(cursor, nextEnd)) <= maxBytes) {
        end = nextEnd;
      } else {
        break;
      }
    }
    // Fine-tune downward if needed so we never exceed maxBytes
    while (end > cursor + 1 && utf8ByteLength(text.slice(cursor, end)) > maxBytes) {
      const overshootRatio = utf8ByteLength(text.slice(cursor, end)) / maxBytes;
      const stepBack = Math.max(1024, Math.floor((end - cursor) * (1 - 1 / overshootRatio)) + 256);
      end = Math.max(cursor + 1, end - stepBack);
    }
    // Avoid splitting inside UTF-16 surrogate pair
    if (end < totalLen && end > cursor + 1) {
      const prevCode = text.charCodeAt(end - 1);
      if (prevCode >= 0xd800 && prevCode <= 0xdbff) {
        end -= 1;
      }
    }

    chunks.push(text.slice(cursor, end));
    cursor = end;
  }

  return chunks;
}

function splitAsciiStringFixed(text: string, chunkSize = CHUNK_BASE64_LEN): string[] {
  if (!text) return [];
  const parts: string[] = [];
  for (let i = 0; i < text.length; i += chunkSize) {
    parts.push(text.slice(i, i + chunkSize));
  }
  return parts;
}

function shortHash(input: string): string {
  let h = 2166136261;
  for (let i = 0; i < input.length; i++) {
    h ^= input.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return (h >>> 0).toString(36);
}

const PARENT_PREFIX: Record<SyncChunkParentType, string> = {
  report: 'rp',
  vault: 'vt',
  template: 'tp',
  savedTemplate: 'st',
};

function makeChunkDocId(
  parentType: SyncChunkParentType,
  parentId: string,
  chunkIndex: number
): string {
  const prefix = PARENT_PREFIX[parentType];
  const suffix = `c${String(chunkIndex).padStart(3, '0')}`;
  const safeParent = sanitizeFirestoreId(parentId);
  if (safeParent.length <= 105) {
    return `${prefix}_${safeParent}_${suffix}`;
  }
  return `${prefix}_${safeParent.slice(0, 94)}_${shortHash(safeParent)}_${suffix}`;
}

export function sanitizeFirestoreId(rawId: string): string {
  const cleaned = (rawId || '').replace(/[^a-zA-Z0-9_\-]/g, '_').slice(0, 128);
  return cleaned || `id_${Date.now()}`;
}

function clampString(val: unknown, maxLen: number): string {
  return String(val ?? '').slice(0, maxLen);
}

function stripUndefinedDeep<T>(value: T): T {
  if (Array.isArray(value)) {
    return value.map((item) => stripUndefinedDeep(item)) as unknown as T;
  }
  if (value && typeof value === 'object') {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
      if (v !== undefined) {
        out[k] = stripUndefinedDeep(v);
      }
    }
    return out as T;
  }
  return value;
}

function trimArrayToByteBudget<T>(
  items: T[],
  maxCount: number,
  buildCandidate: (slice: T[]) => Record<string, unknown>,
  byteBudget = SINGLE_DOC_JSON_BUDGET
): T[] {
  let take = Math.min(items.length, maxCount);
  let candidate = items.slice(0, take);
  while (take > 0) {
    const size = utf8ByteLength(JSON.stringify(buildCandidate(candidate)));
    if (size <= byteBudget) {
      return candidate;
    }
    take = take <= 10 ? Math.max(0, take - 1) : Math.floor(take * 0.6);
    candidate = items.slice(0, take);
  }
  return [];
}

function vaultNeedsChunking(item: MasterDatasetRecord): boolean {
  const rows = item.rows || [];
  if (rows.length > 350) return true;
  const serialized = JSON.stringify({
    columns: item.columns || [],
    rows,
  });
  return utf8ByteLength(serialized) > SINGLE_DOC_JSON_BUDGET;
}

function reportNeedsChunking(report: ReportRecord): boolean {
  const rows = report.rows || [];
  const sheets = report.sheets || [];
  if (rows.length > 350 || sheets.length > 15) return true;
  const serialized = JSON.stringify({
    sources: report.sources || [],
    columns: report.columns || [],
    rows,
    sheets,
    narrativeReport: report.narrativeReport,
  });
  return utf8ByteLength(serialized) > SINGLE_DOC_JSON_BUDGET;
}

function buildReportPayload(
  uid: string,
  report: ReportRecord,
  isUpdate: boolean
): Record<string, unknown> {
  const safeId = sanitizeFirestoreId(report.id);
  const safeStatus = report.status === 'Đã duyệt' ? 'Đã duyệt' : 'Cần rà soát';
  const cleanSources = stripUndefinedDeep((report.sources || []).slice(0, 100));
  const cleanColumns = stripUndefinedDeep((report.columns || []).slice(0, 120));
  const rawRows = stripUndefinedDeep(report.rows || []);
  const rawSheets = Array.isArray(report.sheets)
    ? stripUndefinedDeep(report.sheets)
    : [];

  let narrativeForMain = report.narrativeReport
    ? stripUndefinedDeep(report.narrativeReport)
    : undefined;

  const baseFields: Record<string, unknown> = {
    ownerId: uid,
    id: safeId,
    title: clampString(report.title.trim() || 'Báo cáo Sau đại học', 300),
    academicYear: clampString(report.academicYear, 32),
    semesterOrBatch: clampString(report.semesterOrBatch, 100),
    reportType: clampString(report.reportType, 120),
    instructions: clampString(report.instructions, 5000),
    status: safeStatus,
    hasTemplate: Boolean(report.hasTemplate),
    executiveSummary: clampString(report.executiveSummary, 10000),
    sources: cleanSources,
    columns: cleanColumns,
    clientCreatedAt: clampString(report.createdAt || new Date().toISOString(), 64),
    clientUpdatedAt: clampString(report.updatedAt || new Date().toISOString(), 64),
  };

  if (report.templateName && report.templateName.trim()) {
    baseFields.templateName = clampString(report.templateName.trim(), 300);
  }

  // Ensure narrativeReport doesn't blow the single-doc budget
  if (
    narrativeForMain &&
    utf8ByteLength(JSON.stringify(narrativeForMain)) > 240_000
  ) {
    narrativeForMain = undefined;
  }

  const boundedSheets = trimArrayToByteBudget(
    rawSheets,
    25,
    (sheetSlice) => ({
      ...baseFields,
      rows: [],
      ...(sheetSlice.length > 0 ? { sheets: sheetSlice } : {}),
      ...(narrativeForMain ? { narrativeReport: narrativeForMain } : {}),
    }),
    SINGLE_DOC_JSON_BUDGET - 120_000
  );

  const boundedRows = trimArrayToByteBudget(
    rawRows,
    500,
    (rowSlice) => ({
      ...baseFields,
      rows: rowSlice,
      ...(boundedSheets.length > 0 ? { sheets: boundedSheets } : {}),
      ...(narrativeForMain ? { narrativeReport: narrativeForMain } : {}),
    }),
    SINGLE_DOC_JSON_BUDGET
  );

  const finalPayload: Record<string, unknown> = {
    ...baseFields,
    rows: boundedRows,
    updatedAt: serverTimestamp(),
  };

  if (boundedSheets.length > 0) {
    finalPayload.sheets = boundedSheets;
  }
  if (narrativeForMain) {
    finalPayload.narrativeReport = narrativeForMain;
  }
  if (!isUpdate) {
    finalPayload.createdAt = serverTimestamp();
  }
  return finalPayload;
}

function buildVaultPayload(
  uid: string,
  item: MasterDatasetRecord,
  isUpdate: boolean
): Record<string, unknown> {
  const safeId = sanitizeFirestoreId(item.id);
  const safeDomain = VALID_DOMAINS.includes(item.domain) ? item.domain : 'Đào tạo';
  const cleanColumns = stripUndefinedDeep((item.columns || []).slice(0, 120));
  const rawRows = stripUndefinedDeep(item.rows || []);

  const baseFields: Record<string, unknown> = {
    ownerId: uid,
    id: safeId,
    domain: safeDomain,
    title: clampString(item.title.trim() || 'Dữ liệu Kho Tổng', 300),
    academicYear: clampString(item.academicYear, 32),
    columns: cleanColumns,
    clientUpdatedAt: clampString(item.updatedAt || new Date().toISOString(), 64),
  };

  if (item.sourceNote && item.sourceNote.trim()) {
    baseFields.sourceNote = clampString(item.sourceNote.trim(), 500);
  }

  const boundedRows = trimArrayToByteBudget(
    rawRows,
    500,
    (rowSlice) => ({
      ...baseFields,
      rows: rowSlice,
    }),
    SINGLE_DOC_JSON_BUDGET
  );

  const base: Record<string, unknown> = {
    ...baseFields,
    rows: boundedRows,
    updatedAt: serverTimestamp(),
  };

  if (!isUpdate) {
    base.createdAt = serverTimestamp();
  }
  return base;
}

function docDataToChunkRecord(id: string, data: Record<string, unknown>): StoredSyncChunkRecord {
  return {
    id: String(data.id || id),
    parentType: data.parentType as SyncChunkParentType,
    parentId: String(data.parentId || ''),
    chunkIndex: Number(data.chunkIndex ?? 0),
    totalChunks: Number(data.totalChunks ?? 1),
    payload: String(data.payload || ''),
  };
}

/**
 * Targeted per-parent chunk loader using deterministic doc IDs (rp_/vt_/tp_/st_<id>_c000...).
 * Reads only the exact chunks belonging to one item — zero full-collection scans, zero extra indexes.
 */
async function fetchSyncChunksForParent(
  uid: string,
  parentType: SyncChunkParentType,
  parentId: string
): Promise<StoredSyncChunkRecord[]> {
  const safeParentId = sanitizeFirestoreId(parentId);
  const firstId = makeChunkDocId(parentType, safeParentId, 0);
  const firstRef = doc(db, 'users', uid, 'syncChunks', firstId);
  const firstSnap = await getDoc(firstRef);
  if (!firstSnap.exists()) return [];

  const first = docDataToChunkRecord(firstSnap.id, firstSnap.data() as Record<string, unknown>);
  const totalChunks = Math.min(Math.max(1, first.totalChunks), MAX_CHUNKS_PER_ITEM + 1);
  if (totalChunks === 1) return [first];

  const restPromises: Promise<StoredSyncChunkRecord | null>[] = [];
  for (let i = 1; i < totalChunks; i++) {
    const cid = makeChunkDocId(parentType, safeParentId, i);
    restPromises.push(
      getDoc(doc(db, 'users', uid, 'syncChunks', cid)).then((s) =>
        s.exists() ? docDataToChunkRecord(s.id, s.data() as Record<string, unknown>) : null
      )
    );
  }
  const rest = await Promise.all(restPromises);
  const all: StoredSyncChunkRecord[] = [first];
  for (const item of rest) {
    if (item) all.push(item);
  }
  all.sort((a, b) => a.chunkIndex - b.chunkIndex);
  return all;
}

async function fetchReassembledChunkString(
  uid: string,
  parentType: SyncChunkParentType,
  parentId: string
): Promise<{ text: string | null; chunkCount: number }> {
  const list = await fetchSyncChunksForParent(uid, parentType, parentId);
  if (list.length === 0) return { text: null, chunkCount: 0 };
  const expectedTotal = list[0]?.totalChunks || 0;
  if (
    expectedTotal > 0 &&
    list.length === expectedTotal &&
    list.every((c, idx) => c.chunkIndex === idx && c.totalChunks === expectedTotal)
  ) {
    return { text: list.map((c) => c.payload).join(''), chunkCount: expectedTotal };
  }
  return { text: null, chunkCount: list.length };
}

async function probeParentHasChunks(
  uid: string,
  parentType: SyncChunkParentType,
  parentId: string
): Promise<number> {
  const safeParentId = sanitizeFirestoreId(parentId);
  const firstId = makeChunkDocId(parentType, safeParentId, 0);
  const snap = await getDoc(doc(db, 'users', uid, 'syncChunks', firstId));
  if (!snap.exists()) return 0;
  const total = Number(snap.data()?.totalChunks ?? 1);
  return Number.isFinite(total) && total > 0 ? Math.min(total, MAX_CHUNKS_PER_ITEM + 1) : 1;
}

async function deleteSyncChunksForParent(
  uid: string,
  parentType: SyncChunkParentType,
  parentId: string,
  keepCount = 0,
  knownPrevCount?: number
): Promise<void> {
  const safeParentId = sanitizeFirestoreId(parentId);
  let upperBound = knownPrevCount ?? 0;

  // When exact previous chunk count is unknown, probe chunk 0 (1 tiny read) instead of scanning the entire collection
  if (knownPrevCount === undefined) {
    upperBound = await probeParentHasChunks(uid, parentType, safeParentId);
  }
  if (upperBound <= keepCount) return;

  const deleteTasks: Promise<void>[] = [];
  for (let i = keepCount; i < upperBound; i++) {
    const cid = makeChunkDocId(parentType, safeParentId, i);
    const ref = doc(db, 'users', uid, 'syncChunks', cid);
    deleteTasks.push(
      deleteDoc(ref).catch(() => {
        // Ignore already-absent tail chunks
      })
    );
  }
  await Promise.all(deleteTasks);
}

async function writeSyncChunksForParent(params: {
  uid: string;
  parentType: SyncChunkParentType;
  parentId: string;
  chunks: string[];
  updatedAt: string;
  fullHash: string;
  syncMeta?: LocalCloudSyncMeta;
}): Promise<{ chunked: boolean; oversized: boolean }> {
  const { uid, parentType, parentId, chunks, updatedAt, fullHash, syncMeta } = params;
  const safeParentId = sanitizeFirestoreId(parentId);
  const metaKey = makeMetaKey(parentType, safeParentId);
  const prevMeta = (syncMeta ?? loadLocalSyncMeta(uid)).items[metaKey];

  if (chunks.length === 0) {
    if (prevMeta?.chunkCount && prevMeta.chunkCount > 0) {
      await deleteSyncChunksForParent(uid, parentType, safeParentId, 0, prevMeta.chunkCount);
    }
    removeItemSyncMeta(uid, parentType, safeParentId, syncMeta);
    return { chunked: false, oversized: false };
  }
  if (chunks.length > MAX_CHUNKS_PER_ITEM) {
    return { chunked: false, oversized: true };
  }

  const chunkHashes = chunks.map((c) => shortHash(c));
  const totalChunks = chunks.length;

  // Skip ALL chunk reads and writes if exact same payload was already synced from this device
  if (
    prevMeta &&
    prevMeta.hash === fullHash &&
    prevMeta.chunkCount === totalChunks
  ) {
    recordItemSyncMeta(
      uid,
      parentType,
      safeParentId,
      { updatedAt, hash: fullHash, chunkCount: totalChunks, chunkHashes },
      syncMeta
    );
    return { chunked: true, oversized: false };
  }

  const prevChunkCount = prevMeta?.chunkCount;
  const prevTotalChanged = prevChunkCount !== totalChunks;

  for (let i = 0; i < totalChunks; i++) {
    // Skip untouched chunk when local meta proves this exact chunk index already matches
    if (
      !prevTotalChanged &&
      prevMeta?.chunkHashes &&
      prevMeta.chunkHashes[i] === chunkHashes[i]
    ) {
      continue;
    }

    const chunkId = makeChunkDocId(parentType, safeParentId, i);
    const ref = doc(db, 'users', uid, 'syncChunks', chunkId);

    // Zero-read write: try updateDoc directly; only create with setDoc if the chunk does not exist yet
    try {
      await updateDoc(ref, {
        totalChunks,
        payload: chunks[i],
        updatedAt: serverTimestamp(),
      });
    } catch (err) {
      const code = (err as { code?: string })?.code || '';
      const msg = err instanceof Error ? err.message : String(err);
      if (code === 'not-found' || /No document to update|NOT_FOUND/i.test(msg)) {
        await setDoc(ref, {
          ownerId: uid,
          id: chunkId,
          parentType,
          parentId: safeParentId,
          chunkIndex: i,
          totalChunks,
          payload: chunks[i],
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      } else {
        throw err;
      }
    }
  }

  if (prevChunkCount !== undefined && prevChunkCount > totalChunks) {
    await deleteSyncChunksForParent(uid, parentType, safeParentId, totalChunks, prevChunkCount);
  } else if (prevChunkCount === undefined) {
    // Check one index past new end to clean up any orphaned chunk safely (1 tiny read)
    const nextRef = doc(db, 'users', uid, 'syncChunks', makeChunkDocId(parentType, safeParentId, totalChunks));
    const nextSnap = await getDoc(nextRef);
    if (nextSnap.exists()) {
      const oldTotal = Number(nextSnap.data()?.totalChunks ?? totalChunks + 1);
      await deleteSyncChunksForParent(uid, parentType, safeParentId, totalChunks, Math.max(oldTotal, totalChunks + 1));
    }
  }

  recordItemSyncMeta(
    uid,
    parentType,
    safeParentId,
    { updatedAt, hash: fullHash, chunkCount: totalChunks, chunkHashes },
    syncMeta
  );
  return { chunked: true, oversized: false };
}

export async function ensureUserProfile(
  user: User,
  theme: ThemeId
): Promise<ThemeId> {
  const uid = user.uid;
  const safeTheme: ThemeId = VALID_THEMES.includes(theme) ? theme : 'hcmue-blue';
  const path = `users/${uid}`;
  const ref = doc(db, 'users', uid);

  let snap;
  try {
    snap = await getDoc(ref);
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }

  try {
    const email = clampString(user.email || '', 256);
    const displayName = clampString(user.displayName || user.email || 'Chuyên viên SĐH', 200);

    if (!snap.exists()) {
      await setDoc(ref, {
        ownerId: uid,
        email,
        displayName,
        theme: safeTheme,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
      return safeTheme;
    }

    const existing = snap.data();
    const cloudTheme = VALID_THEMES.includes(existing?.theme)
      ? (existing.theme as ThemeId)
      : safeTheme;

    if (existing?.email !== email || existing?.displayName !== displayName) {
      await updateDoc(ref, {
        email,
        displayName,
        theme: cloudTheme,
        updatedAt: serverTimestamp(),
      });
    }
    return cloudTheme;
  } catch (error) {
    handleFirestoreError(error, snap.exists() ? OperationType.UPDATE : OperationType.CREATE, path);
  }
}

export async function updateCloudUserTheme(
  user: User,
  theme: ThemeId
): Promise<void> {
  const uid = user.uid;
  const safeTheme: ThemeId = VALID_THEMES.includes(theme) ? theme : 'hcmue-blue';
  const path = `users/${uid}`;
  try {
    await ensureUserProfile(user, safeTheme);
    await updateDoc(doc(db, 'users', uid), {
      email: clampString(user.email || '', 256),
      displayName: clampString(user.displayName || user.email || 'Chuyên viên SĐH', 200),
      theme: safeTheme,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }
}

async function upsertCloudReportInternal(
  uid: string,
  report: ReportRecord,
  syncMeta?: LocalCloudSyncMeta
): Promise<{ chunked: boolean; oversized: boolean }> {
  const safeId = sanitizeFirestoreId(report.id);
  const path = `users/${uid}/reports/${safeId}`;
  const ref = doc(db, 'users', uid, 'reports', safeId);
  const metaKey = makeMetaKey('report', safeId);
  const prevMeta = (syncMeta ?? loadLocalSyncMeta(uid)).items[metaKey];

  let chunked = false;
  let oversized = false;

  try {
    if (reportNeedsChunking(report)) {
      const fullPayload = JSON.stringify(
        stripUndefinedDeep({
          rows: report.rows || [],
          sheets: report.sheets,
          narrativeReport: report.narrativeReport,
        })
      );
      const chunks = splitStringByUtf8ByteBudget(fullPayload, CHUNK_BYTE_BUDGET);
      const chunkRes = await writeSyncChunksForParent({
        uid,
        parentType: 'report',
        parentId: safeId,
        chunks,
        updatedAt: report.updatedAt || '',
        fullHash: shortHash(fullPayload),
        syncMeta,
      });
      chunked = chunkRes.chunked;
      oversized = chunkRes.oversized;
    } else if (prevMeta?.chunkCount && prevMeta.chunkCount > 0) {
      await deleteSyncChunksForParent(uid, 'report', safeId, 0, prevMeta.chunkCount);
      removeItemSyncMeta(uid, 'report', safeId, syncMeta);
    }

    const snap = await getDoc(ref);
    if (!snap.exists()) {
      await setDoc(ref, buildReportPayload(uid, report, false));
      return { chunked, oversized };
    }

    const existing = snap.data();
    if (existing?.status === 'Đã duyệt') {
      await updateDoc(ref, {
        status: 'Cần rà soát',
        clientUpdatedAt: clampString(report.updatedAt, 64),
        updatedAt: serverTimestamp(),
      });
    }

    const updatePayload = buildReportPayload(uid, report, true);
    delete updatePayload.ownerId;
    delete updatePayload.id;
    delete updatePayload.clientCreatedAt;
    await updateDoc(ref, updatePayload);
    return { chunked, oversized };
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function upsertCloudReport(
  uid: string,
  report: ReportRecord
): Promise<void> {
  await upsertCloudReportInternal(uid, report);
}

export async function deleteCloudReport(
  uid: string,
  reportId: string
): Promise<void> {
  const safeId = sanitizeFirestoreId(reportId);
  const reportPath = `users/${uid}/reports/${safeId}`;
  const syncMeta = loadLocalSyncMeta(uid);
  try {
    const reportRef = doc(db, 'users', uid, 'reports', safeId);
    const snap = await getDoc(reportRef);
    if (snap.exists()) {
      await deleteDoc(reportRef);
    }
    const tplRef = doc(db, 'users', uid, 'templates', safeId);
    const tplSnap = await getDoc(tplRef);
    const tplWasChunked = tplSnap.exists() && tplSnap.data()?.base64 === CHUNKED_TEMPLATE_MARKER;
    if (tplSnap.exists()) {
      await deleteDoc(tplRef);
    }
    const reportMeta = syncMeta.items[makeMetaKey('report', safeId)];
    if (reportMeta?.chunkCount && reportMeta.chunkCount > 0) {
      await deleteSyncChunksForParent(uid, 'report', safeId, 0, reportMeta.chunkCount);
    }
    const tplMeta = syncMeta.items[makeMetaKey('template', safeId)];
    if (tplWasChunked || (tplMeta?.chunkCount && tplMeta.chunkCount > 0)) {
      await deleteSyncChunksForParent(uid, 'template', safeId, 0, tplMeta?.chunkCount);
    }
    removeItemSyncMeta(uid, 'report', safeId, syncMeta);
    removeItemSyncMeta(uid, 'template', safeId, syncMeta);
    saveLocalSyncMeta(uid, syncMeta);
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, reportPath);
  }
}

async function upsertCloudVaultItemInternal(
  uid: string,
  item: MasterDatasetRecord,
  syncMeta?: LocalCloudSyncMeta
): Promise<{ chunked: boolean; oversized: boolean }> {
  const safeId = sanitizeFirestoreId(item.id);
  const path = `users/${uid}/vaultItems/${safeId}`;
  const ref = doc(db, 'users', uid, 'vaultItems', safeId);
  const metaKey = makeMetaKey('vault', safeId);
  const prevMeta = (syncMeta ?? loadLocalSyncMeta(uid)).items[metaKey];

  let chunked = false;
  let oversized = false;

  try {
    if (vaultNeedsChunking(item)) {
      const fullPayload = JSON.stringify(
        stripUndefinedDeep({
          rows: item.rows || [],
        })
      );
      const chunks = splitStringByUtf8ByteBudget(fullPayload, CHUNK_BYTE_BUDGET);
      const chunkRes = await writeSyncChunksForParent({
        uid,
        parentType: 'vault',
        parentId: safeId,
        chunks,
        updatedAt: item.updatedAt || '',
        fullHash: shortHash(fullPayload),
        syncMeta,
      });
      chunked = chunkRes.chunked;
      oversized = chunkRes.oversized;
    } else if (prevMeta?.chunkCount && prevMeta.chunkCount > 0) {
      await deleteSyncChunksForParent(uid, 'vault', safeId, 0, prevMeta.chunkCount);
      removeItemSyncMeta(uid, 'vault', safeId, syncMeta);
    }

    const snap = await getDoc(ref);
    if (!snap.exists()) {
      await setDoc(ref, buildVaultPayload(uid, item, false));
      return { chunked, oversized };
    }
    const updatePayload = buildVaultPayload(uid, item, true);
    delete updatePayload.ownerId;
    delete updatePayload.id;
    await updateDoc(ref, updatePayload);
    return { chunked, oversized };
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function upsertCloudVaultItem(
  uid: string,
  item: MasterDatasetRecord
): Promise<void> {
  await upsertCloudVaultItemInternal(uid, item);
}

export async function deleteCloudVaultItem(
  uid: string,
  vaultId: string
): Promise<void> {
  const safeId = sanitizeFirestoreId(vaultId);
  const path = `users/${uid}/vaultItems/${safeId}`;
  const syncMeta = loadLocalSyncMeta(uid);
  try {
    const ref = doc(db, 'users', uid, 'vaultItems', safeId);
    const snap = await getDoc(ref);
    if (snap.exists()) {
      await deleteDoc(ref);
    }
    const vaultMeta = syncMeta.items[makeMetaKey('vault', safeId)];
    if (vaultMeta?.chunkCount && vaultMeta.chunkCount > 0) {
      await deleteSyncChunksForParent(uid, 'vault', safeId, 0, vaultMeta.chunkCount);
    }
    removeItemSyncMeta(uid, 'vault', safeId, syncMeta);
    saveLocalSyncMeta(uid, syncMeta);
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

async function upsertCloudTemplateInternal(
  uid: string,
  tpl: SerializedTemplateBinary,
  syncMeta?: LocalCloudSyncMeta
): Promise<{ uploaded: boolean; chunked: boolean }> {
  if (!tpl.base64) {
    return { uploaded: false, chunked: false };
  }
  const safeId = sanitizeFirestoreId(tpl.reportId);
  const path = `users/${uid}/templates/${safeId}`;
  const ref = doc(db, 'users', uid, 'templates', safeId);
  const prevMeta = (syncMeta ?? loadLocalSyncMeta(uid)).items[makeMetaKey('template', safeId)];

  const needsChunking = tpl.base64.length > MAX_INLINE_BASE64_LEN;
  let storedMainBase64 = tpl.base64;
  let chunked = false;

  try {
    if (needsChunking) {
      const parts = splitAsciiStringFixed(tpl.base64, CHUNK_BASE64_LEN);
      const chunkRes = await writeSyncChunksForParent({
        uid,
        parentType: 'template',
        parentId: safeId,
        chunks: parts,
        updatedAt: new Date().toISOString(),
        fullHash: shortHash(tpl.base64),
        syncMeta,
      });
      if (chunkRes.oversized) {
        return { uploaded: false, chunked: false };
      }
      chunked = chunkRes.chunked;
      storedMainBase64 = CHUNKED_TEMPLATE_MARKER;
    } else if (prevMeta?.chunkCount && prevMeta.chunkCount > 0) {
      await deleteSyncChunksForParent(uid, 'template', safeId, 0, prevMeta.chunkCount);
      removeItemSyncMeta(uid, 'template', safeId, syncMeta);
    }

    const snap = await getDoc(ref);
    if (!snap.exists()) {
      await setDoc(ref, {
        ownerId: uid,
        reportId: safeId,
        fileName: clampString(tpl.fileName, 300),
        mimeType: clampString(tpl.mimeType || '', 200),
        base64: storedMainBase64,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    } else if (snap.data()?.base64 !== storedMainBase64) {
      await updateDoc(ref, {
        fileName: clampString(tpl.fileName, 300),
        mimeType: clampString(tpl.mimeType || '', 200),
        base64: storedMainBase64,
        updatedAt: serverTimestamp(),
      });
    }
    return { uploaded: true, chunked };
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function upsertCloudTemplate(
  uid: string,
  tpl: SerializedTemplateBinary
): Promise<boolean> {
  const res = await upsertCloudTemplateInternal(uid, tpl);
  return res.uploaded;
}

async function upsertCloudSavedTemplateInternal(
  uid: string,
  tpl: SavedReportTemplate,
  binary?: SerializedTemplateBinary | null,
  syncMeta?: LocalCloudSyncMeta
): Promise<{ syncedBinary: boolean; chunked: boolean }> {
  const safeId = sanitizeFirestoreId(tpl.id);
  const path = `users/${uid}/savedTemplates/${safeId}`;
  const ref = doc(db, 'users', uid, 'savedTemplates', safeId);
  const prevMeta = (syncMeta ?? loadLocalSyncMeta(uid)).items[makeMetaKey('savedTemplate', safeId)];

  let serializedBinary = binary || null;
  if (!serializedBinary) {
    const stored = await loadLibraryTemplateBinary(tpl.id);
    if (stored) {
      serializedBinary = serializeStoredTemplateBinary(stored);
    }
  }

  const base64Str = serializedBinary?.base64 || '';
  const hasBinary = Boolean(base64Str);
  const canStoreInline = hasBinary && base64Str.length <= MAX_INLINE_BASE64_LEN;
  let syncedBinary = canStoreInline;
  let chunked = false;

  const basePayload: Record<string, unknown> = {
    ownerId: uid,
    id: safeId,
    name: clampString(tpl.name.trim() || tpl.fileName || 'Mẫu báo cáo', 300),
    category: clampString(tpl.category || 'Tùy chỉnh', 120),
    fileName: clampString(tpl.fileName || 'mau_bao_cao.xlsx', 300),
    mimeType: clampString(
      tpl.mimeType || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      200
    ),
    size: typeof tpl.size === 'number' && tpl.size >= 0 ? Math.min(tpl.size, 52428800) : 0,
    clientUpdatedAt: clampString(tpl.updatedAt || new Date().toISOString(), 64),
    updatedAt: serverTimestamp(),
  };

  if (Array.isArray(tpl.sheetNames) && tpl.sheetNames.length > 0) {
    basePayload.sheetNames = tpl.sheetNames
      .slice(0, 50)
      .map((s) => clampString(s, 120));
  }
  if (tpl.notes && tpl.notes.trim()) {
    basePayload.notes = clampString(tpl.notes.trim(), 500);
  }
  if (canStoreInline) {
    basePayload.base64 = base64Str;
  }

  try {
    if (hasBinary && !canStoreInline) {
      const parts = splitAsciiStringFixed(base64Str, CHUNK_BASE64_LEN);
      const chunkRes = await writeSyncChunksForParent({
        uid,
        parentType: 'savedTemplate',
        parentId: safeId,
        chunks: parts,
        updatedAt: tpl.updatedAt || '',
        fullHash: shortHash(base64Str),
        syncMeta,
      });
      if (!chunkRes.oversized && chunkRes.chunked) {
        syncedBinary = true;
        chunked = true;
      }
    } else if (canStoreInline && prevMeta?.chunkCount && prevMeta.chunkCount > 0) {
      await deleteSyncChunksForParent(uid, 'savedTemplate', safeId, 0, prevMeta.chunkCount);
      removeItemSyncMeta(uid, 'savedTemplate', safeId, syncMeta);
    }

    const snap = await getDoc(ref);
    if (!snap.exists()) {
      await setDoc(ref, {
        ...basePayload,
        createdAt: serverTimestamp(),
      });
    } else {
      const updatePayload = { ...basePayload };
      delete updatePayload.ownerId;
      delete updatePayload.id;
      await updateDoc(ref, updatePayload);
    }
    return { syncedBinary, chunked };
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function upsertCloudSavedTemplate(
  uid: string,
  tpl: SavedReportTemplate,
  binary?: SerializedTemplateBinary | null
): Promise<{ syncedBinary: boolean }> {
  const res = await upsertCloudSavedTemplateInternal(uid, tpl, binary);
  return { syncedBinary: res.syncedBinary };
}

export async function deleteCloudSavedTemplate(
  uid: string,
  templateId: string
): Promise<void> {
  const safeId = sanitizeFirestoreId(templateId);
  const path = `users/${uid}/savedTemplates/${safeId}`;
  const syncMeta = loadLocalSyncMeta(uid);
  try {
    const ref = doc(db, 'users', uid, 'savedTemplates', safeId);
    const snap = await getDoc(ref);
    if (snap.exists()) {
      await deleteDoc(ref);
    }
    const meta = syncMeta.items[makeMetaKey('savedTemplate', safeId)];
    if (meta?.chunkCount && meta.chunkCount > 0) {
      await deleteSyncChunksForParent(uid, 'savedTemplate', safeId, 0, meta.chunkCount);
    }
    removeItemSyncMeta(uid, 'savedTemplate', safeId, syncMeta);
    saveLocalSyncMeta(uid, syncMeta);
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

const VALID_ACCENTS: CustomReportAccent[] = [
  'blue',
  'teal',
  'amber',
  'violet',
  'emerald',
  'rose',
];

function docToCustomPreset(data: Record<string, unknown>): CustomReportPreset {
  const rawAccent = String(data.accent || 'blue') as CustomReportAccent;
  return {
    id: String(data.id || ''),
    title: String(data.title || 'Báo cáo đặc thù'),
    unitName: String(data.unitName || 'Đơn vị / Khoa chuyên môn'),
    accent: VALID_ACCENTS.includes(rawAccent) ? rawAccent : 'blue',
    defaultReportType: String(data.defaultReportType || 'Tùy chỉnh') as ReportType,
    defaultInstructions: String(data.defaultInstructions || ''),
    linkedTemplateId: data.linkedTemplateId ? String(data.linkedTemplateId) : undefined,
    linkedTemplateName: data.linkedTemplateName ? String(data.linkedTemplateName) : undefined,
    createdAt: String(data.clientCreatedAt || new Date().toISOString()),
    updatedAt: String(data.clientUpdatedAt || new Date().toISOString()),
  };
}

export async function upsertCloudCustomPreset(
  uid: string,
  preset: CustomReportPreset
): Promise<void> {
  const safeId = sanitizeFirestoreId(preset.id);
  const path = `users/${uid}/customPresets/${safeId}`;
  const ref = doc(db, 'users', uid, 'customPresets', safeId);
  const nowIso = new Date().toISOString();
  const basePayload: Record<string, unknown> = {
    ownerId: uid,
    id: safeId,
    title: clampString(preset.title.trim() || 'Báo cáo đặc thù', 200),
    unitName: clampString(preset.unitName.trim() || 'Đơn vị / Khoa chuyên môn', 200),
    accent: VALID_ACCENTS.includes(preset.accent) ? preset.accent : 'blue',
    defaultReportType: clampString(preset.defaultReportType || 'Tùy chỉnh', 120),
    defaultInstructions: clampString(preset.defaultInstructions || '', 5000),
    clientCreatedAt: clampString(preset.createdAt || nowIso, 64),
    clientUpdatedAt: clampString(preset.updatedAt || nowIso, 64),
    updatedAt: serverTimestamp(),
  };
  if (preset.linkedTemplateId?.trim()) {
    basePayload.linkedTemplateId = sanitizeFirestoreId(preset.linkedTemplateId);
  }
  if (preset.linkedTemplateName?.trim()) {
    basePayload.linkedTemplateName = clampString(preset.linkedTemplateName.trim(), 300);
  }

  try {
    const snap = await getDoc(ref);
    if (!snap.exists()) {
      await setDoc(ref, {
        ...basePayload,
        createdAt: serverTimestamp(),
      });
    } else {
      const updatePayload = { ...basePayload };
      delete updatePayload.ownerId;
      delete updatePayload.id;
      delete updatePayload.clientCreatedAt;
      await updateDoc(ref, updatePayload);
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function deleteCloudCustomPreset(
  uid: string,
  presetId: string
): Promise<void> {
  const safeId = sanitizeFirestoreId(presetId);
  const path = `users/${uid}/customPresets/${safeId}`;
  try {
    const ref = doc(db, 'users', uid, 'customPresets', safeId);
    const snap = await getDoc(ref);
    if (snap.exists()) {
      await deleteDoc(ref);
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

function docToReportRecord(data: Record<string, unknown>): ReportRecord {
  return {
    id: String(data.id || ''),
    title: String(data.title || 'Báo cáo Sau đại học'),
    academicYear: String(data.academicYear || ''),
    semesterOrBatch: String(data.semesterOrBatch || ''),
    reportType: (data.reportType as ReportRecord['reportType']) || 'Báo cáo Khác',
    instructions: String(data.instructions || ''),
    status: data.status === 'Đã duyệt' ? 'Đã duyệt' : 'Cần rà soát',
    createdAt: String(data.clientCreatedAt || new Date().toISOString()),
    updatedAt: String(data.clientUpdatedAt || new Date().toISOString()),
    hasTemplate: Boolean(data.hasTemplate),
    templateName:
      typeof data.templateName === 'string' && data.templateName
        ? data.templateName
        : undefined,
    sources: Array.isArray(data.sources) ? (data.sources as ReportRecord['sources']) : [],
    executiveSummary: String(data.executiveSummary || ''),
    columns: Array.isArray(data.columns) ? (data.columns as ReportRecord['columns']) : [],
    rows: Array.isArray(data.rows) ? (data.rows as ReportRecord['rows']) : [],
    sheets: Array.isArray(data.sheets) ? (data.sheets as ReportRecord['sheets']) : undefined,
    narrativeReport:
      data.narrativeReport && typeof data.narrativeReport === 'object'
        ? (data.narrativeReport as ReportRecord['narrativeReport'])
        : undefined,
  };
}

function docToVaultRecord(data: Record<string, unknown>): MasterDatasetRecord {
  return {
    id: String(data.id || ''),
    domain: VALID_DOMAINS.includes(data.domain as MasterDomain)
      ? (data.domain as MasterDomain)
      : 'Đào tạo',
    title: String(data.title || ''),
    academicYear: String(data.academicYear || ''),
    updatedAt: String(data.clientUpdatedAt || new Date().toISOString()),
    columns: Array.isArray(data.columns)
      ? (data.columns as MasterDatasetRecord['columns'])
      : [],
    rows: Array.isArray(data.rows) ? (data.rows as MasterDatasetRecord['rows']) : [],
    sourceNote:
      typeof data.sourceNote === 'string' && data.sourceNote ? data.sourceNote : undefined,
  };
}

function docToSavedTemplate(
  data: Record<string, unknown>
): { meta: SavedReportTemplate; binary?: SerializedTemplateBinary } {
  const id = String(data.id || '');
  const fileName = String(data.fileName || 'mau_bao_cao.xlsx');
  const mimeType = String(
    data.mimeType || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  );
  const meta: SavedReportTemplate = {
    id,
    name: String(data.name || fileName),
    category: (data.category as ReportType) || 'Tùy chỉnh',
    fileName,
    mimeType,
    size: typeof data.size === 'number' ? data.size : 0,
    sheetNames: Array.isArray(data.sheetNames)
      ? data.sheetNames.map((s) => String(s))
      : undefined,
    notes: typeof data.notes === 'string' && data.notes ? data.notes : undefined,
    updatedAt: String(data.clientUpdatedAt || new Date().toISOString()),
  };
  const base64 = typeof data.base64 === 'string' ? data.base64 : '';
  return {
    meta,
    binary: base64
      ? {
          reportId: id,
          fileName,
          mimeType,
          base64,
        }
      : undefined,
  };
}

export interface CloudSyncResult {
  mergedReports: ReportRecord[];
  mergedVault: MasterDatasetRecord[];
  mergedSavedTemplates: SavedReportTemplate[];
  mergedCustomPresets: CustomReportPreset[];
  cloudTheme: ThemeId;
  pushedCount: number;
  pulledCount: number;
  chunkedSyncCount: number;
  skippedOversizedTemplates: number;
  truncatedItems: string[];
}

export async function syncWorkspaceWithCloud(params: {
  user: User;
  localReports: ReportRecord[];
  localVault: MasterDatasetRecord[];
  localSavedTemplates?: SavedReportTemplate[];
  localCustomPresets?: CustomReportPreset[];
  localTheme: ThemeId;
}): Promise<CloudSyncResult> {
  const {
    user,
    localReports,
    localVault,
    localSavedTemplates = [],
    localCustomPresets = [],
    localTheme,
  } = params;
  const uid = user.uid;
  const truncatedItems: string[] = [];

  const syncMeta = loadLocalSyncMeta(uid);
  const cloudTheme = await ensureUserProfile(user, localTheme);

  const reportsPath = `users/${uid}/reports`;
  const vaultPath = `users/${uid}/vaultItems`;
  const templatesPath = `users/${uid}/templates`;
  const savedTemplatesPath = `users/${uid}/savedTemplates`;

  const localReportMap = new Map<string, ReportRecord>();
  for (const lr of localReports) {
    const key = sanitizeFirestoreId(lr.id);
    localReportMap.set(key, { ...lr, id: key });
  }
  const localVaultMap = new Map<string, MasterDatasetRecord>();
  for (const lv of localVault) {
    const key = sanitizeFirestoreId(lv.id);
    localVaultMap.set(key, { ...lv, id: key });
  }
  const localSavedTplMap = new Map<string, SavedReportTemplate>();
  for (const lt of localSavedTemplates) {
    const key = sanitizeFirestoreId(lt.id);
    localSavedTplMap.set(key, { ...lt, id: key });
  }

  let cloudReports: ReportRecord[] = [];
  let cloudVault: MasterDatasetRecord[] = [];
  let cloudTemplates: Array<SerializedTemplateBinary & { isChunked?: boolean }> = [];

  try {
    const q = query(
      collection(db, 'users', uid, 'reports'),
      where('ownerId', '==', uid),
      limit(100)
    );
    const snap = await getDocs(q);
    cloudReports = snap.docs.map((d) => docToReportRecord(d.data()));
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, reportsPath);
  }

  try {
    const q = query(
      collection(db, 'users', uid, 'vaultItems'),
      where('ownerId', '==', uid),
      limit(200)
    );
    const snap = await getDocs(q);
    cloudVault = snap.docs.map((d) => docToVaultRecord(d.data()));
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, vaultPath);
  }

  try {
    const q = query(
      collection(db, 'users', uid, 'templates'),
      where('ownerId', '==', uid),
      limit(100)
    );
    const snap = await getDocs(q);
    cloudTemplates = snap.docs.map((d) => {
      const data = d.data();
      const reportId = sanitizeFirestoreId(String(data.reportId || d.id));
      const rawBase64 = String(data.base64 || '');
      const isChunked = rawBase64 === CHUNKED_TEMPLATE_MARKER;
      return {
        reportId,
        fileName: String(data.fileName || 'template.xlsx'),
        mimeType: String(
          data.mimeType ||
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        ),
        base64: isChunked ? '' : rawBase64,
        isChunked,
      };
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, templatesPath);
  }

  let pushedCount = 0;
  let pulledCount = 0;
  let chunkedSyncCount = 0;

  // Delta-merge reports: ONLY fetch syncChunks for items that are missing locally or strictly newer on cloud!
  const reportMap = new Map<string, ReportRecord>();
  const cloudReportMap = new Map<string, ReportRecord>();
  for (const cr of cloudReports) {
    const key = sanitizeFirestoreId(cr.id);
    const localMatch = localReportMap.get(key);
    const localTs = localMatch ? new Date(localMatch.updatedAt).getTime() || 0 : 0;
    const cloudTs = new Date(cr.updatedAt).getTime() || 0;
    const cloudIsNewerOrMissing = !localMatch || cloudTs > localTs + 1000;

    let resolvedReport: ReportRecord = { ...cr, id: key };
    if (cloudIsNewerOrMissing && (reportNeedsChunking(cr) || (cr.rows?.length || 0) >= 350)) {
      const chunkRes = await fetchReassembledChunkString(uid, 'report', key);
      if (chunkRes.text) {
        try {
          const parsed = JSON.parse(chunkRes.text) as {
            rows?: ReportRecord['rows'];
            sheets?: ReportRecord['sheets'];
            narrativeReport?: ReportRecord['narrativeReport'];
          };
          if (Array.isArray(parsed.rows)) resolvedReport.rows = parsed.rows;
          if (Array.isArray(parsed.sheets)) resolvedReport.sheets = parsed.sheets;
          if (parsed.narrativeReport) resolvedReport.narrativeReport = parsed.narrativeReport;
          recordItemSyncMeta(
            uid,
            'report',
            key,
            {
              updatedAt: resolvedReport.updatedAt,
              hash: shortHash(chunkRes.text),
              chunkCount: chunkRes.chunkCount,
            },
            syncMeta
          );
        } catch {
          // Keep preview doc data if chunk JSON is malformed
        }
      }
    } else if (localMatch && !cloudIsNewerOrMissing && localTs <= cloudTs + 1000) {
      // Keep full local copy (avoids downloading megabytes of unchanged chunks!)
      resolvedReport = localMatch;
    }

    cloudReportMap.set(key, { ...cr, id: key });
    reportMap.set(key, resolvedReport);
    if (!localMatch) pulledCount++;
  }

  for (const lr of localReports) {
    const key = sanitizeFirestoreId(lr.id);
    const normalizedLocal = { ...lr, id: key };
    const existingCloud = cloudReportMap.get(key);
    const localTs = new Date(normalizedLocal.updatedAt).getTime() || 0;
    const cloudTs = existingCloud ? new Date(existingCloud.updatedAt).getTime() || 0 : 0;
    const isLocalNewer = !existingCloud || localTs > cloudTs + 1000;

    let needsChunkBackfill = false;
    if (!isLocalNewer && reportNeedsChunking(normalizedLocal)) {
      const existingMeta = syncMeta.items[makeMetaKey('report', key)];
      if (!existingMeta || existingMeta.chunkCount <= 0) {
        const remoteChunks = await probeParentHasChunks(uid, 'report', key);
        if (remoteChunks > 0) {
          recordItemSyncMeta(
            uid,
            'report',
            key,
            {
              updatedAt: existingCloud?.updatedAt || normalizedLocal.updatedAt,
              hash: existingMeta?.hash || '',
              chunkCount: remoteChunks,
            },
            syncMeta
          );
        } else {
          needsChunkBackfill = true;
        }
      }
    }

    if (isLocalNewer || needsChunkBackfill) {
      reportMap.set(key, normalizedLocal);
      const pushRes = await upsertCloudReportInternal(uid, normalizedLocal, syncMeta);
      pushedCount++;
      if (pushRes.chunked) chunkedSyncCount++;
      if (pushRes.oversized) {
        truncatedItems.push(
          `Báo cáo "${normalizedLocal.title}" (${normalizedLocal.rows?.length || 0} dòng — vượt ~45 MB)`
        );
      }
    }
  }

  // Delta-merge Master Vault items: ONLY fetch syncChunks when missing locally or strictly newer on cloud!
  const vaultMap = new Map<string, MasterDatasetRecord>();
  const cloudVaultMap = new Map<string, MasterDatasetRecord>();
  for (const cv of cloudVault) {
    const key = sanitizeFirestoreId(cv.id);
    const localMatch = localVaultMap.get(key);
    const localTs = localMatch ? new Date(localMatch.updatedAt).getTime() || 0 : 0;
    const cloudTs = new Date(cv.updatedAt).getTime() || 0;
    const cloudIsNewerOrMissing = !localMatch || cloudTs > localTs + 1000;

    let resolvedVault: MasterDatasetRecord = { ...cv, id: key };
    if (cloudIsNewerOrMissing && (vaultNeedsChunking(cv) || (cv.rows?.length || 0) >= 350)) {
      const chunkRes = await fetchReassembledChunkString(uid, 'vault', key);
      if (chunkRes.text) {
        try {
          const parsed = JSON.parse(chunkRes.text) as {
            rows?: MasterDatasetRecord['rows'];
          };
          if (Array.isArray(parsed.rows)) resolvedVault.rows = parsed.rows;
          recordItemSyncMeta(
            uid,
            'vault',
            key,
            {
              updatedAt: resolvedVault.updatedAt,
              hash: shortHash(chunkRes.text),
              chunkCount: chunkRes.chunkCount,
            },
            syncMeta
          );
        } catch {
          // Keep main doc data if chunk JSON is malformed
        }
      }
    } else if (localMatch && !cloudIsNewerOrMissing && localTs <= cloudTs + 1000) {
      resolvedVault = localMatch;
    }

    cloudVaultMap.set(key, { ...cv, id: key });
    vaultMap.set(key, resolvedVault);
    if (!localMatch) pulledCount++;
  }

  for (const lv of localVault) {
    const key = sanitizeFirestoreId(lv.id);
    const normalizedLocal = { ...lv, id: key };
    const existingCloud = cloudVaultMap.get(key);
    const localTs = new Date(normalizedLocal.updatedAt).getTime() || 0;
    const cloudTs = existingCloud ? new Date(existingCloud.updatedAt).getTime() || 0 : 0;
    const isLocalNewer = !existingCloud || localTs > cloudTs + 1000;

    let needsChunkBackfill = false;
    if (!isLocalNewer && vaultNeedsChunking(normalizedLocal)) {
      const existingMeta = syncMeta.items[makeMetaKey('vault', key)];
      if (!existingMeta || existingMeta.chunkCount <= 0) {
        const remoteChunks = await probeParentHasChunks(uid, 'vault', key);
        if (remoteChunks > 0) {
          recordItemSyncMeta(
            uid,
            'vault',
            key,
            {
              updatedAt: existingCloud?.updatedAt || normalizedLocal.updatedAt,
              hash: existingMeta?.hash || '',
              chunkCount: remoteChunks,
            },
            syncMeta
          );
        } else {
          needsChunkBackfill = true;
        }
      }
    }

    if (isLocalNewer || needsChunkBackfill) {
      vaultMap.set(key, normalizedLocal);
      const pushRes = await upsertCloudVaultItemInternal(uid, normalizedLocal, syncMeta);
      pushedCount++;
      if (pushRes.chunked) chunkedSyncCount++;
      if (pushRes.oversized) {
        truncatedItems.push(
          `Kho Tổng "${normalizedLocal.title}" (${normalizedLocal.rows.length} dòng — vượt ~45 MB)`
        );
      }
    }
  }

  // Delta-merge stored Excel templates: ONLY download chunked templates missing from local IndexedDB!
  const localTemplates = await exportAllStoredTemplates();
  const cloudTplMap = new Map<string, SerializedTemplateBinary & { isChunked?: boolean }>();
  for (const ct of cloudTemplates) {
    cloudTplMap.set(sanitizeFirestoreId(ct.reportId), ct);
  }
  const localTplIds = new Set(localTemplates.map((t) => sanitizeFirestoreId(t.reportId)));

  let skippedOversizedTemplates = 0;
  for (const lt of localTemplates) {
    const key = sanitizeFirestoreId(lt.reportId);
    const existingCloudTpl = cloudTplMap.get(key);
    const cloudMissingBinary =
      !existingCloudTpl || (!existingCloudTpl.base64 && !existingCloudTpl.isChunked);
    if (cloudMissingBinary) {
      const res = await upsertCloudTemplateInternal(
        uid,
        { ...lt, reportId: key },
        syncMeta
      );
      if (!res.uploaded) {
        skippedOversizedTemplates++;
      } else if (res.chunked) {
        chunkedSyncCount++;
      }
    }
  }

  const templatesToImport: SerializedTemplateBinary[] = [];
  for (const ct of cloudTemplates) {
    const key = sanitizeFirestoreId(ct.reportId);
    if (localTplIds.has(key)) continue;
    if (ct.base64) {
      templatesToImport.push({
        reportId: key,
        fileName: ct.fileName,
        mimeType: ct.mimeType,
        base64: ct.base64,
      });
    } else if (ct.isChunked) {
      const chunkRes = await fetchReassembledChunkString(uid, 'template', key);
      if (chunkRes.text) {
        templatesToImport.push({
          reportId: key,
          fileName: ct.fileName,
          mimeType: ct.mimeType,
          base64: chunkRes.text,
        });
        recordItemSyncMeta(
          uid,
          'template',
          key,
          {
            updatedAt: new Date().toISOString(),
            hash: shortHash(chunkRes.text),
            chunkCount: chunkRes.chunkCount,
          },
          syncMeta
        );
      }
    }
  }
  if (templatesToImport.length > 0) {
    await importStoredTemplates(templatesToImport);
  }

  // Delta-merge Saved Report Templates library & binaries: ONLY download missing chunked binaries!
  let cloudSavedTemplatesRaw: Array<{
    meta: SavedReportTemplate;
    binary?: SerializedTemplateBinary;
  }> = [];
  try {
    const q = query(
      collection(db, 'users', uid, 'savedTemplates'),
      where('ownerId', '==', uid),
      limit(100)
    );
    const snap = await getDocs(q);
    cloudSavedTemplatesRaw = snap.docs.map((d) => docToSavedTemplate(d.data()));
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, savedTemplatesPath);
  }

  const localLibraryBinaries = await exportAllLibraryTemplates();
  const localLibBinMap = new Map<string, SerializedTemplateBinary>();
  for (const b of localLibraryBinaries) {
    localLibBinMap.set(sanitizeFirestoreId(b.reportId), b);
  }

  const savedTplMap = new Map<string, SavedReportTemplate>();
  const cloudSavedTplMap = new Map<
    string,
    { meta: SavedReportTemplate; binary?: SerializedTemplateBinary }
  >();
  for (const item of cloudSavedTemplatesRaw) {
    const key = sanitizeFirestoreId(item.meta.id);
    const normalizedMeta = { ...item.meta, id: key };
    cloudSavedTplMap.set(key, {
      meta: normalizedMeta,
      binary: item.binary ? { ...item.binary, reportId: key } : undefined,
    });
    const localMeta = localSavedTplMap.get(key);
    const localTs = localMeta ? new Date(localMeta.updatedAt).getTime() || 0 : 0;
    const cloudTs = new Date(normalizedMeta.updatedAt).getTime() || 0;
    savedTplMap.set(key, localMeta && localTs >= cloudTs ? localMeta : normalizedMeta);
  }

  for (const lt of localSavedTemplates) {
    const key = sanitizeFirestoreId(lt.id);
    const normalizedLocal = { ...lt, id: key };
    const existingCloud = cloudSavedTplMap.get(key);
    const localBin = localLibBinMap.get(key);
    const localTs = new Date(normalizedLocal.updatedAt).getTime() || 0;
    const cloudTs = existingCloud ? new Date(existingCloud.meta.updatedAt).getTime() || 0 : 0;
    const hasKnownCloudChunks =
      (syncMeta.items[makeMetaKey('savedTemplate', key)]?.chunkCount || 0) > 0;

    let cloudMissingBin = false;
    if (existingCloud && !existingCloud.binary && localBin && !hasKnownCloudChunks) {
      if (localBin.base64.length > MAX_INLINE_BASE64_LEN) {
        const remoteChunks = await probeParentHasChunks(uid, 'savedTemplate', key);
        if (remoteChunks > 0) {
          recordItemSyncMeta(
            uid,
            'savedTemplate',
            key,
            {
              updatedAt: existingCloud.meta.updatedAt,
              hash: shortHash(localBin.base64),
              chunkCount: remoteChunks,
            },
            syncMeta
          );
        } else {
          cloudMissingBin = true;
        }
      } else {
        cloudMissingBin = true;
      }
    }

    if (!existingCloud || localTs > cloudTs + 1000 || cloudMissingBin) {
      savedTplMap.set(key, normalizedLocal);
      const res = await upsertCloudSavedTemplateInternal(
        uid,
        normalizedLocal,
        localBin,
        syncMeta
      );
      if (localBin && !res.syncedBinary) skippedOversizedTemplates++;
      if (res.chunked) chunkedSyncCount++;
      pushedCount++;
    }
  }

  const libBinariesToImport: SerializedTemplateBinary[] = [];
  for (const item of cloudSavedTemplatesRaw) {
    const key = sanitizeFirestoreId(item.meta.id);
    const hasLocal = localSavedTplMap.has(key);
    if (!hasLocal) pulledCount++;
    if (localLibBinMap.has(key)) continue;

    if (item.binary?.base64) {
      libBinariesToImport.push({ ...item.binary, reportId: key });
    } else {
      const chunkRes = await fetchReassembledChunkString(uid, 'savedTemplate', key);
      if (chunkRes.text) {
        libBinariesToImport.push({
          reportId: key,
          fileName: item.meta.fileName,
          mimeType: item.meta.mimeType,
          base64: chunkRes.text,
        });
        recordItemSyncMeta(
          uid,
          'savedTemplate',
          key,
          {
            updatedAt: item.meta.updatedAt,
            hash: shortHash(chunkRes.text),
            chunkCount: chunkRes.chunkCount,
          },
          syncMeta
        );
      }
    }
  }
  if (libBinariesToImport.length > 0) {
    await importLibraryTemplates(libBinariesToImport);
  }

  // Merge custom report blueprints (+ Báo cáo đặc thù) across devices
  const customPresetsPath = `users/${uid}/customPresets`;
  let cloudCustomPresets: CustomReportPreset[] = [];
  try {
    const q = query(
      collection(db, 'users', uid, 'customPresets'),
      where('ownerId', '==', uid),
      limit(100)
    );
    const snap = await getDocs(q);
    cloudCustomPresets = snap.docs.map((d) => docToCustomPreset(d.data()));
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, customPresetsPath);
  }

  const presetMap = new Map<string, CustomReportPreset>();
  const cloudPresetMap = new Map<string, CustomReportPreset>();
  for (const cp of cloudCustomPresets) {
    const key = sanitizeFirestoreId(cp.id);
    const normalized = { ...cp, id: key };
    cloudPresetMap.set(key, normalized);
    presetMap.set(key, normalized);
  }
  for (const lp of localCustomPresets) {
    const key = sanitizeFirestoreId(lp.id);
    const normalizedLocal = { ...lp, id: key };
    const existingCloud = cloudPresetMap.get(key);
    if (!existingCloud) {
      presetMap.set(key, normalizedLocal);
      await upsertCloudCustomPreset(uid, normalizedLocal);
      pushedCount++;
    } else {
      const localTs = new Date(normalizedLocal.updatedAt).getTime() || 0;
      const cloudTs = new Date(existingCloud.updatedAt).getTime() || 0;
      if (localTs > cloudTs + 1000) {
        presetMap.set(key, normalizedLocal);
        await upsertCloudCustomPreset(uid, normalizedLocal);
        pushedCount++;
      }
    }
  }
  for (const cp of cloudCustomPresets) {
    const key = sanitizeFirestoreId(cp.id);
    const hasLocal = localCustomPresets.some((lp) => sanitizeFirestoreId(lp.id) === key);
    if (!hasLocal) pulledCount++;
  }

  syncMeta.lastSyncedAt = new Date().toISOString();
  saveLocalSyncMeta(uid, syncMeta);

  const mergedReports = Array.from(reportMap.values()).sort(
    (a, b) => new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime()
  );
  const mergedVault = Array.from(vaultMap.values()).sort(
    (a, b) => new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime()
  );
  const mergedSavedTemplates = Array.from(savedTplMap.values()).sort(
    (a, b) => new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime()
  );
  const mergedCustomPresets = Array.from(presetMap.values()).sort(
    (a, b) => new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime()
  );

  return {
    mergedReports,
    mergedVault,
    mergedSavedTemplates,
    mergedCustomPresets,
    cloudTheme,
    pushedCount,
    pulledCount,
    chunkedSyncCount,
    skippedOversizedTemplates,
    truncatedItems,
  };
}
