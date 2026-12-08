/**
 * draftStorage.ts — 纯本地 IndexedDB 防丢暂存.
 *
 * 学生单人模式发生编辑 / 修复后，把当前进度暂存到浏览器本地 IndexedDB，
 * 刷新或重新打开页面时可以一键恢复。数据只留在本机，绝不上传。
 */

export interface DraftSnapshot {
  fileName: string;
  bytes: Uint8Array;
  savedAt: number;
  /** 触发暂存的动作说明，例如「一键无损修复」。 */
  label: string;
}

export interface DraftStore {
  save(draft: DraftSnapshot): Promise<void>;
  load(): Promise<DraftSnapshot | null>;
  clear(): Promise<void>;
  /** `indexeddb` 表示真实本地库，`memory` 表示降级内存实现。 */
  readonly kind: 'indexeddb' | 'memory';
}

const DB_NAME = 'uniform-grid-local-drafts';
const DB_VERSION = 1;
const STORE_NAME = 'drafts';
const DRAFT_KEY = 'current';

/** 内存降级实现：IndexedDB 不可用（隐私模式 / 老浏览器）时兜底。 */
export function createMemoryDraftStore(): DraftStore {
  let current: DraftSnapshot | null = null;
  return {
    kind: 'memory',
    async save(draft) {
      current = { ...draft, bytes: draft.bytes.slice() };
    },
    async load() {
      return current ? { ...current, bytes: current.bytes.slice() } : null;
    },
    async clear() {
      current = null;
    },
  };
}

function openDraftDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('当前环境不支持 IndexedDB'));
      return;
    }
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME);
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error ?? new Error('打开本地暂存库失败'));
  });
}

function runTransaction<T>(
  db: IDBDatabase,
  mode: IDBTransactionMode,
  work: (store: IDBObjectStore) => IDBRequest<T>,
): Promise<T> {
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(STORE_NAME, mode);
    const store = transaction.objectStore(STORE_NAME);
    const request = work(store);
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error ?? new Error('本地暂存操作失败'));
  });
}

export function createIndexedDbDraftStore(): DraftStore {
  return {
    kind: 'indexeddb',
    async save(draft) {
      const db = await openDraftDb();
      try {
        await runTransaction(db, 'readwrite', (store) =>
          store.put({ ...draft, bytes: draft.bytes.slice() }, DRAFT_KEY),
        );
      } finally {
        db.close();
      }
    },
    async load() {
      const db = await openDraftDb();
      try {
        const value = await runTransaction<unknown>(db, 'readonly', (store) =>
          store.get(DRAFT_KEY),
        );
        if (!value || typeof value !== 'object') return null;
        const draft = value as DraftSnapshot;
        if (!(draft.bytes instanceof Uint8Array)) return null;
        return draft;
      } finally {
        db.close();
      }
    },
    async clear() {
      const db = await openDraftDb();
      try {
        await runTransaction(db, 'readwrite', (store) => store.delete(DRAFT_KEY));
      } finally {
        db.close();
      }
    },
  };
}

let cached: DraftStore | null = null;

/** 优先真实 IndexedDB，不可用时自动降级为内存实现。 */
export function getDraftStore(): DraftStore {
  if (cached) return cached;
  cached = typeof indexedDB === 'undefined' ? createMemoryDraftStore() : createIndexedDbDraftStore();
  return cached;
}

/** 供测试替换底层实现。 */
export function setDraftStoreForTesting(store: DraftStore | null): void {
  cached = store;
}

export function formatDraftTime(savedAt: number): string {
  const date = new Date(savedAt);
  const pad = (value: number): string => String(value).padStart(2, '0');
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())} ${pad(
    date.getHours(),
  )}:${pad(date.getMinutes())}`;
}
