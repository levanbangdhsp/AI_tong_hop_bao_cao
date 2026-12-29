import type {
  CustomReportPreset,
  MasterDatasetRecord,
  ReportRecord,
  SavedReportTemplate,
} from '../types/report';
import {
  getStorageUsageInfo,
  loadCustomPresetsFromStorage,
  loadMasterVaultFromStorage,
  loadReportsFromStorage,
  loadSavedTemplatesFromStorage,
  saveCustomPresetsToStorage,
  saveMasterVaultToStorage,
  saveReportsToStorage,
  saveSavedTemplatesToStorage,
  type StorageUsageInfo,
} from './storage';

const WORKSPACE_DB_NAME = 'hcmue_sdh_workspace_db';
const WORKSPACE_STORE_NAME = 'kv_store';
const WORKSPACE_DB_VERSION = 1;

export type WorkspaceBucketKey =
  | 'reports'
  | 'masterVault'
  | 'savedTemplates'
  | 'customPresets';

const LEGACY_LOCALSTORAGE_KEYS: Record<WorkspaceBucketKey, string> = {
  reports: 'hcmue_sdh_reports_v1',
  masterVault: 'hcmue_sdh_master_vault_v1',
  savedTemplates: 'hcmue_sdh_saved_templates_v1',
  customPresets: 'hcmue_sdh_custom_presets_v1',
};

function openWorkspaceDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB không khả dụng trên trình duyệt này.'));
      return;
    }
    const req = indexedDB.open(WORKSPACE_DB_NAME, WORKSPACE_DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(WORKSPACE_STORE_NAME)) {
        db.createObjectStore(WORKSPACE_STORE_NAME);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('Không thể mở kho lưu trữ lớn IndexedDB.'));
  });
}

async function readIdbKey<T>(db: IDBDatabase, key: WorkspaceBucketKey): Promise<T | undefined> {
  return new Promise((resolve, reject) => {
    const tx = db.transaction(WORKSPACE_STORE_NAME, 'readonly');
    const req = tx.objectStore(WORKSPACE_STORE_NAME).get(key);
    req.onsuccess = () => resolve(req.result as T | undefined);
    req.onerror = () => reject(req.error);
  });
}

async function writeIdbKey<T>(db: IDBDatabase, key: WorkspaceBucketKey, value: T): Promise<void> {
  return new Promise((resolve, reject) => {
    const tx = db.transaction(WORKSPACE_STORE_NAME, 'readwrite');
    tx.objectStore(WORKSPACE_STORE_NAME).put(value, key);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

function clearLegacyLocalStorageKey(key: WorkspaceBucketKey): void {
  try {
    localStorage.removeItem(LEGACY_LOCALSTORAGE_KEYS[key]);
  } catch {
    // ignore cleanup failures
  }
}

export interface HydratedWorkspaceData {
  reports: ReportRecord[];
  masterVault: MasterDatasetRecord[];
  savedTemplates: SavedReportTemplate[];
  customPresets: CustomReportPreset[];
  usingLargeStorage: boolean;
  migratedCount: number;
}

export async function hydrateWorkspaceFromLargeStorage(): Promise<HydratedWorkspaceData> {
  const legacyReports = loadReportsFromStorage();
  const legacyVault = loadMasterVaultFromStorage();
  const legacyTemplates = loadSavedTemplatesFromStorage();
  const legacyPresets = loadCustomPresetsFromStorage();

  try {
    const db = await openWorkspaceDb();
    let migratedCount = 0;

    const idbReports = await readIdbKey<ReportRecord[]>(db, 'reports');
    const idbVault = await readIdbKey<MasterDatasetRecord[]>(db, 'masterVault');
    const idbTemplates = await readIdbKey<SavedReportTemplate[]>(db, 'savedTemplates');
    const idbPresets = await readIdbKey<CustomReportPreset[]>(db, 'customPresets');

    let finalReports: ReportRecord[];
    if (Array.isArray(idbReports)) {
      finalReports = idbReports;
    } else {
      finalReports = legacyReports;
      await writeIdbKey(db, 'reports', finalReports);
      if (finalReports.length > 0) migratedCount += finalReports.length;
    }
    clearLegacyLocalStorageKey('reports');

    let finalVault: MasterDatasetRecord[];
    if (Array.isArray(idbVault)) {
      finalVault = idbVault;
    } else {
      finalVault = legacyVault;
      await writeIdbKey(db, 'masterVault', finalVault);
      if (finalVault.length > 0) migratedCount += finalVault.length;
    }
    clearLegacyLocalStorageKey('masterVault');

    let finalTemplates: SavedReportTemplate[];
    if (Array.isArray(idbTemplates)) {
      finalTemplates = idbTemplates;
    } else {
      finalTemplates = legacyTemplates;
      await writeIdbKey(db, 'savedTemplates', finalTemplates);
      if (finalTemplates.length > 0) migratedCount += finalTemplates.length;
    }
    clearLegacyLocalStorageKey('savedTemplates');

    let finalPresets: CustomReportPreset[];
    if (Array.isArray(idbPresets)) {
      finalPresets = idbPresets;
    } else {
      finalPresets = legacyPresets;
      await writeIdbKey(db, 'customPresets', finalPresets);
      if (finalPresets.length > 0) migratedCount += finalPresets.length;
    }
    clearLegacyLocalStorageKey('customPresets');

    db.close();
    return {
      reports: finalReports,
      masterVault: finalVault,
      savedTemplates: finalTemplates,
      customPresets: finalPresets,
      usingLargeStorage: true,
      migratedCount,
    };
  } catch (err) {
    console.warn('IndexedDB unavailable, falling back to localStorage:', err);
    return {
      reports: legacyReports,
      masterVault: legacyVault,
      savedTemplates: legacyTemplates,
      customPresets: legacyPresets,
      usingLargeStorage: false,
      migratedCount: 0,
    };
  }
}

export async function saveWorkspaceBucketToLargeStorage<T>(
  key: WorkspaceBucketKey,
  value: T
): Promise<{ ok: boolean; quotaExceeded: boolean; usingLargeStorage: boolean }> {
  try {
    const db = await openWorkspaceDb();
    await writeIdbKey(db, key, value);
    db.close();
    clearLegacyLocalStorageKey(key);
    return { ok: true, quotaExceeded: false, usingLargeStorage: true };
  } catch (err) {
    const isQuota =
      err instanceof DOMException &&
      (err.name === 'QuotaExceededError' || err.code === 22 || err.code === 1014);
    if (isQuota) {
      return { ok: false, quotaExceeded: true, usingLargeStorage: true };
    }
    // Fallback to localStorage if IndexedDB itself is blocked
    if (key === 'reports') {
      const res = saveReportsToStorage(value as unknown as ReportRecord[]);
      return { ...res, usingLargeStorage: false };
    }
    if (key === 'masterVault') {
      const res = saveMasterVaultToStorage(value as unknown as MasterDatasetRecord[]);
      return { ...res, usingLargeStorage: false };
    }
    if (key === 'savedTemplates') {
      saveSavedTemplatesToStorage(value as unknown as SavedReportTemplate[]);
      return { ok: true, quotaExceeded: false, usingLargeStorage: false };
    }
    saveCustomPresetsToStorage(value as unknown as CustomReportPreset[]);
    return { ok: true, quotaExceeded: false, usingLargeStorage: false };
  }
}

function formatStorageSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(0)} KB`;
  if (bytes < 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(1)} GB`;
}

export async function measureLargeStorageUsage(
  approximateDataSizeBytes?: number
): Promise<StorageUsageInfo> {
  if (typeof indexedDB !== 'undefined' && navigator.storage?.estimate) {
    try {
      const est = await navigator.storage.estimate();
      const rawQuota = typeof est.quota === 'number' && est.quota > 0 ? est.quota : 512 * 1024 * 1024;
      // Display at least the actual serialized payload size if browser estimate lags slightly
      const rawUsed = Math.max(
        typeof est.usage === 'number' && est.usage >= 0 ? est.usage : 0,
        approximateDataSizeBytes || 0
      );
      const pct = Math.min(100, Math.round((rawUsed / rawQuota) * 100));
      return {
        usedBytes: rawUsed,
        limitBytes: rawQuota,
        pct,
        isNearLimit: pct >= 70,
        isLargeBackend: true,
        usedLabel: formatStorageSize(rawUsed),
        limitLabel: formatStorageSize(rawQuota),
      };
    } catch {
      // fall through
    }
  }
  const fallback = getStorageUsageInfo();
  return {
    ...fallback,
    isLargeBackend: false,
    usedLabel: formatStorageSize(fallback.usedBytes),
    limitLabel: formatStorageSize(fallback.limitBytes),
  };
}
