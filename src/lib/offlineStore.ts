import type { CorrespondenceItem, OfficeDocument } from '../types/office';

const DB_NAME = 'cortexa_office_offline_db';
const DB_VERSION = 1;

export type SyncOpType = 'create_doc' | 'save_doc' | 'create_corr' | 'link_corr';

export interface SyncQueueOp {
  opId: string;
  type: SyncOpType;
  orgId: string;
  createdAt: string;
  payload: Record<string, unknown>;
}

export interface StoredScanPage {
  id: string;
  name: string;
  originalDataUrl: string;
  rotation: number;
  preset: 'auto' | 'receipt' | 'clean_bw' | 'photo' | 'original';
  ocrText?: string;
  ocrConfidence?: number;
  createdAt: string;
}

function hasIndexedDb(): boolean {
  return typeof indexedDB !== 'undefined';
}

function openDb(): Promise<IDBDatabase | null> {
  if (!hasIndexedDb()) return Promise.resolve(null);
  return new Promise((resolve) => {
    try {
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains('docs_cache')) {
          db.createObjectStore('docs_cache', { keyPath: 'id' });
        }
        if (!db.objectStoreNames.contains('corr_cache')) {
          db.createObjectStore('corr_cache', { keyPath: 'id' });
        }
        if (!db.objectStoreNames.contains('sync_queue')) {
          db.createObjectStore('sync_queue', { keyPath: 'opId' });
        }
        if (!db.objectStoreNames.contains('scan_pages')) {
          db.createObjectStore('scan_pages', { keyPath: 'id' });
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

async function putAll<T>(storeName: string, items: T[]): Promise<void> {
  const db = await openDb();
  if (!db) return;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(storeName, 'readwrite');
      const store = tx.objectStore(storeName);
      for (const item of items) store.put(item);
      tx.oncomplete = () => {
        db.close();
        resolve();
      };
      tx.onerror = () => {
        db.close();
        resolve();
      };
    } catch {
      db.close();
      resolve();
    }
  });
}

async function getAll<T>(storeName: string): Promise<T[]> {
  const db = await openDb();
  if (!db) return [];
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(storeName, 'readonly');
      const store = tx.objectStore(storeName);
      const req = store.getAll();
      req.onsuccess = () => {
        db.close();
        resolve((req.result as T[]) || []);
      };
      req.onerror = () => {
        db.close();
        resolve([]);
      };
    } catch {
      db.close();
      resolve([]);
    }
  });
}

async function deleteKey(storeName: string, key: string): Promise<void> {
  const db = await openDb();
  if (!db) return;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(storeName, 'readwrite');
      tx.objectStore(storeName).delete(key);
      tx.oncomplete = () => {
        db.close();
        resolve();
      };
      tx.onerror = () => {
        db.close();
        resolve();
      };
    } catch {
      db.close();
      resolve();
    }
  });
}

async function clearStore(storeName: string): Promise<void> {
  const db = await openDb();
  if (!db) return;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(storeName, 'readwrite');
      tx.objectStore(storeName).clear();
      tx.oncomplete = () => {
        db.close();
        resolve();
      };
      tx.onerror = () => {
        db.close();
        resolve();
      };
    } catch {
      db.close();
      resolve();
    }
  });
}

export async function cacheDocuments(docs: OfficeDocument[]): Promise<void> {
  await putAll('docs_cache', docs);
}

export async function upsertCachedDocument(doc: OfficeDocument): Promise<void> {
  await putAll('docs_cache', [doc]);
}

export async function removeCachedDocument(docId: string): Promise<void> {
  await deleteKey('docs_cache', docId);
}

export async function getCachedDocuments(orgId: string): Promise<OfficeDocument[]> {
  const all = await getAll<OfficeDocument>('docs_cache');
  return all
    .filter((d) => d.orgId === orgId)
    .sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
}

export async function cacheCorrespondence(items: CorrespondenceItem[]): Promise<void> {
  await putAll('corr_cache', items);
}

export async function upsertCachedCorrespondence(item: CorrespondenceItem): Promise<void> {
  await putAll('corr_cache', [item]);
}

export async function getCachedCorrespondence(orgId: string): Promise<CorrespondenceItem[]> {
  const all = await getAll<CorrespondenceItem>('corr_cache');
  return all.filter((c) => c.orgId === orgId);
}

export async function enqueueSyncOp(op: Omit<SyncQueueOp, 'opId' | 'createdAt'>): Promise<SyncQueueOp> {
  const full: SyncQueueOp = {
    ...op,
    opId: `op-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`,
    createdAt: new Date().toISOString(),
  };
  await putAll('sync_queue', [full]);
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent('cortexa-sync-queue-changed'));
  }
  return full;
}

export async function listSyncOps(): Promise<SyncQueueOp[]> {
  const ops = await getAll<SyncQueueOp>('sync_queue');
  return ops.sort((a, b) => a.createdAt.localeCompare(b.createdAt));
}

export async function removeSyncOp(opId: string): Promise<void> {
  await deleteKey('sync_queue', opId);
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent('cortexa-sync-queue-changed'));
  }
}

export async function countSyncOps(): Promise<number> {
  const ops = await getAll<SyncQueueOp>('sync_queue');
  return ops.length;
}

export async function saveScanBatch(pages: StoredScanPage[]): Promise<void> {
  await clearStore('scan_pages');
  if (pages.length) {
    await putAll('scan_pages', pages);
  }
}

export async function loadScanBatch(): Promise<StoredScanPage[]> {
  return getAll<StoredScanPage>('scan_pages');
}
