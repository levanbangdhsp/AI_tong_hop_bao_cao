const DB_NAME = 'hcmue_sdh_templates_db';
const STORE_NAME = 'templates';
const LIBRARY_STORE_NAME = 'saved_report_templates';
const DB_VERSION = 2;

export interface StoredTemplateBinary {
  reportId: string;
  fileName: string;
  mimeType: string;
  buffer: ArrayBuffer;
}

function openTemplatesDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB không khả dụng trên trình duyệt này.'));
      return;
    }
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME, { keyPath: 'reportId' });
      }
      if (!db.objectStoreNames.contains(LIBRARY_STORE_NAME)) {
        db.createObjectStore(LIBRARY_STORE_NAME, { keyPath: 'reportId' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('Không thể mở IndexedDB.'));
  });
}

export async function saveTemplateFileForReport(
  reportId: string,
  file: File
): Promise<void> {
  try {
    const buffer = await file.arrayBuffer();
    const db = await openTemplatesDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).put({
        reportId,
        fileName: file.name,
        mimeType: file.type,
        buffer,
      } satisfies StoredTemplateBinary);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch (err) {
    console.warn('Không thể lưu bản gốc biểu mẫu vào IndexedDB:', err);
  }
}

export async function loadTemplateFileForReport(
  reportId: string
): Promise<StoredTemplateBinary | null> {
  try {
    const db = await openTemplatesDb();
    const record = await new Promise<StoredTemplateBinary | null>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const req = tx.objectStore(STORE_NAME).get(reportId);
      req.onsuccess = () => resolve((req.result as StoredTemplateBinary) || null);
      req.onerror = () => reject(req.error);
    });
    db.close();
    return record;
  } catch {
    return null;
  }
}

export async function cloneTemplateFileForReport(
  sourceReportId: string,
  targetReportId: string
): Promise<void> {
  const existing = await loadTemplateFileForReport(sourceReportId);
  if (!existing) return;
  try {
    const db = await openTemplatesDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).put({
        ...existing,
        reportId: targetReportId,
      });
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch (err) {
    console.warn('Không thể nhân bản biểu mẫu gốc:', err);
  }
}

export async function deleteTemplateFileForReport(reportId: string): Promise<void> {
  try {
    const db = await openTemplatesDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).delete(reportId);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch {
    // ignore cleanup error
  }
}

export interface SerializedTemplateBinary {
  reportId: string;
  fileName: string;
  mimeType: string;
  base64: string;
}

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

function base64ToArrayBuffer(base64: string): ArrayBuffer {
  const binary = atob(base64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes.buffer;
}

export async function exportAllStoredTemplates(): Promise<SerializedTemplateBinary[]> {
  try {
    const db = await openTemplatesDb();
    const records = await new Promise<StoredTemplateBinary[]>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const req = tx.objectStore(STORE_NAME).getAll();
      req.onsuccess = () => resolve((req.result as StoredTemplateBinary[]) || []);
      req.onerror = () => reject(req.error);
    });
    db.close();
    return records.map((rec) => ({
      reportId: rec.reportId,
      fileName: rec.fileName,
      mimeType: rec.mimeType,
      base64: arrayBufferToBase64(rec.buffer),
    }));
  } catch {
    return [];
  }
}

export async function importStoredTemplates(
  items: SerializedTemplateBinary[]
): Promise<number> {
  if (!items || items.length === 0) return 0;
  try {
    const db = await openTemplatesDb();
    let count = 0;
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      for (const item of items) {
        if (!item?.reportId || !item?.base64 || !item?.fileName) continue;
        store.put({
          reportId: item.reportId,
          fileName: item.fileName,
          mimeType: item.mimeType || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          buffer: base64ToArrayBuffer(item.base64),
        } satisfies StoredTemplateBinary);
        count++;
      }
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
    return count;
  } catch (err) {
    console.warn('Không thể khôi phục tệp biểu mẫu gốc:', err);
    return 0;
  }
}

export async function saveLibraryTemplateBinary(
  templateId: string,
  file: File
): Promise<void> {
  try {
    const buffer = await file.arrayBuffer();
    const db = await openTemplatesDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(LIBRARY_STORE_NAME, 'readwrite');
      tx.objectStore(LIBRARY_STORE_NAME).put({
        reportId: templateId,
        fileName: file.name,
        mimeType:
          file.type ||
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        buffer,
      } satisfies StoredTemplateBinary);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch (err) {
    console.warn('Không thể lưu tệp mẫu báo cáo vào IndexedDB:', err);
  }
}

export async function loadLibraryTemplateBinary(
  templateId: string
): Promise<StoredTemplateBinary | null> {
  try {
    const db = await openTemplatesDb();
    const record = await new Promise<StoredTemplateBinary | null>((resolve, reject) => {
      const tx = db.transaction(LIBRARY_STORE_NAME, 'readonly');
      const req = tx.objectStore(LIBRARY_STORE_NAME).get(templateId);
      req.onsuccess = () => resolve((req.result as StoredTemplateBinary) || null);
      req.onerror = () => reject(req.error);
    });
    db.close();
    return record;
  } catch {
    return null;
  }
}

export async function loadLibraryTemplateAsFile(
  templateId: string
): Promise<File | null> {
  const rec = await loadLibraryTemplateBinary(templateId);
  if (!rec) return null;
  return new File([rec.buffer], rec.fileName, {
    type:
      rec.mimeType ||
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

export async function deleteLibraryTemplateBinary(templateId: string): Promise<void> {
  try {
    const db = await openTemplatesDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(LIBRARY_STORE_NAME, 'readwrite');
      tx.objectStore(LIBRARY_STORE_NAME).delete(templateId);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch {
    // ignore cleanup error
  }
}

export async function exportAllLibraryTemplates(): Promise<SerializedTemplateBinary[]> {
  try {
    const db = await openTemplatesDb();
    const records = await new Promise<StoredTemplateBinary[]>((resolve, reject) => {
      const tx = db.transaction(LIBRARY_STORE_NAME, 'readonly');
      const req = tx.objectStore(LIBRARY_STORE_NAME).getAll();
      req.onsuccess = () => resolve((req.result as StoredTemplateBinary[]) || []);
      req.onerror = () => reject(req.error);
    });
    db.close();
    return records.map((rec) => ({
      reportId: rec.reportId,
      fileName: rec.fileName,
      mimeType: rec.mimeType,
      base64: arrayBufferToBase64(rec.buffer),
    }));
  } catch {
    return [];
  }
}

export async function importLibraryTemplates(
  items: SerializedTemplateBinary[]
): Promise<number> {
  if (!items || items.length === 0) return 0;
  try {
    const db = await openTemplatesDb();
    let count = 0;
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(LIBRARY_STORE_NAME, 'readwrite');
      const store = tx.objectStore(LIBRARY_STORE_NAME);
      for (const item of items) {
        if (!item?.reportId || !item?.base64 || !item?.fileName) continue;
        store.put({
          reportId: item.reportId,
          fileName: item.fileName,
          mimeType:
            item.mimeType ||
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          buffer: base64ToArrayBuffer(item.base64),
        } satisfies StoredTemplateBinary);
        count++;
      }
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
    return count;
  } catch (err) {
    console.warn('Không thể khôi phục mẫu báo cáo thư viện:', err);
    return 0;
  }
}

export function serializeStoredTemplateBinary(
  rec: StoredTemplateBinary
): SerializedTemplateBinary {
  return {
    reportId: rec.reportId,
    fileName: rec.fileName,
    mimeType: rec.mimeType,
    base64: arrayBufferToBase64(rec.buffer),
  };
}


