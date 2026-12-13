import type {
  ReaderPreferences,
  StoredDocument,
  StoredDocumentMeta,
} from '../types';

const DB_NAME = 'osondoc_local_library_v1';
const DB_VERSION = 1;
const STORE_NAME = 'documents';
const PREFS_KEY = 'osondoc_reader_prefs_v1';

const DEFAULT_PREFS: ReaderPreferences = {
  theme: 'light',
  viewMode: 'reader',
  fontSize: 18,
  fontFamily: 'serif',
  pageZoom: 0, // 0 = auto-fit to container width
};

export function loadPreferences(): ReaderPreferences {
  try {
    const raw = localStorage.getItem(PREFS_KEY);
    if (!raw) return DEFAULT_PREFS;
    const parsed = JSON.parse(raw) as Partial<ReaderPreferences>;
    return {
      theme:
        parsed.theme === 'dark' || parsed.theme === 'sepia' || parsed.theme === 'light'
          ? parsed.theme
          : DEFAULT_PREFS.theme,
      viewMode: parsed.viewMode === 'page' ? 'page' : 'reader',
      fontSize:
        typeof parsed.fontSize === 'number'
          ? Math.min(26, Math.max(14, parsed.fontSize))
          : DEFAULT_PREFS.fontSize,
      fontFamily: parsed.fontFamily === 'sans' ? 'sans' : 'serif',
      pageZoom:
        typeof parsed.pageZoom === 'number'
          ? parsed.pageZoom === 0
            ? 0
            : Math.min(200, Math.max(50, parsed.pageZoom))
          : DEFAULT_PREFS.pageZoom,
    };
  } catch {
    return DEFAULT_PREFS;
  }
}

export function savePreferences(prefs: ReaderPreferences): void {
  try {
    localStorage.setItem(PREFS_KEY, JSON.stringify(prefs));
  } catch {
    // Ignore storage quota errors for preferences
  }
}

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB unavailable'));
      return;
    }
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        const store = db.createObjectStore(STORE_NAME, { keyPath: 'id' });
        store.createIndex('openedAt', 'openedAt', { unique: false });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

export async function listStoredDocuments(): Promise<StoredDocumentMeta[]> {
  try {
    const db = await openDb();
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const store = tx.objectStore(STORE_NAME);
      const req = store.getAll();
      req.onsuccess = () => {
        const all = (req.result as StoredDocument[]) || [];
        const metas: StoredDocumentMeta[] = all
          .map(({ data: _data, ...meta }) => meta)
          .sort((a, b) => b.openedAt - a.openedAt);
        resolve(metas);
      };
      req.onerror = () => reject(req.error);
    });
  } catch {
    return [];
  }
}

export async function getStoredDocument(
  id: string
): Promise<StoredDocument | null> {
  try {
    const db = await openDb();
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const req = tx.objectStore(STORE_NAME).get(id);
      req.onsuccess = () => resolve((req.result as StoredDocument) || null);
      req.onerror = () => reject(req.error);
    });
  } catch {
    return null;
  }
}

export async function saveStoredDocument(
  doc: Omit<StoredDocument, 'id' | 'favorite'> & { id?: string; favorite?: boolean }
): Promise<StoredDocumentMeta> {
  const db = await openDb();

  // Reuse existing entry if same name + size was opened previously
  const existingMetas = await listStoredDocuments();
  const duplicate = existingMetas.find(
    (m) => m.name === doc.name && m.size === doc.size
  );

  const id = doc.id || duplicate?.id || `doc_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
  const favorite = doc.favorite ?? duplicate?.favorite ?? false;

  const fullRecord: StoredDocument = {
    id,
    name: doc.name,
    size: doc.size,
    openedAt: doc.openedAt,
    favorite,
    wordCount: doc.wordCount,
    readingMinutes: doc.readingMinutes,
    previewText: doc.previewText,
    data: doc.data.slice(0),
  };

  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite');
    tx.objectStore(STORE_NAME).put(fullRecord);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });

  // Trim old non-favorite documents if over 30 items
  const updated = await listStoredDocuments();
  const nonFavs = updated.filter((d) => !d.favorite);
  if (nonFavs.length > 30) {
    const toRemove = nonFavs.slice(30);
    await Promise.all(toRemove.map((item) => deleteStoredDocument(item.id)));
  }

  const { data: _data, ...meta } = fullRecord;
  return meta;
}

export async function toggleFavoriteDocument(id: string): Promise<boolean> {
  const existing = await getStoredDocument(id);
  if (!existing) return false;
  const db = await openDb();
  const nextFav = !existing.favorite;
  existing.favorite = nextFav;
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite');
    tx.objectStore(STORE_NAME).put(existing);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
  return nextFav;
}

export async function deleteStoredDocument(id: string): Promise<void> {
  try {
    const db = await openDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).delete(id);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  } catch {
    // Ignore delete errors
  }
}

export async function touchDocumentOpenedAt(id: string): Promise<void> {
  const existing = await getStoredDocument(id);
  if (!existing) return;
  const db = await openDb();
  existing.openedAt = Date.now();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite');
    tx.objectStore(STORE_NAME).put(existing);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}
