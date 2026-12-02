// IndexedDB Cache for Gemini AI Responses

const DB_NAME = 'sgf_ai_cache_db';
const STORE_NAME = 'ai_responses';
const DB_VERSION = 1;

interface CacheEntry {
  key: string;
  data: any;
  timestamp: number;
  expiresAt?: number;
}

// In-memory memory cache fallback for ultra-fast (0ms) synchronous access
const memoryCache = new Map<string, { data: any; timestamp: number }>();

function openDB(): Promise<IDBDatabase | null> {
  if (typeof window === 'undefined' || !window.indexedDB) {
    return Promise.resolve(null);
  }

  return new Promise((resolve) => {
    try {
      const request = indexedDB.open(DB_NAME, DB_VERSION);

      request.onupgradeneeded = (event: any) => {
        const db = event.target.result;
        if (!db.objectStoreNames.contains(STORE_NAME)) {
          db.createObjectStore(STORE_NAME, { keyPath: 'key' });
        }
      };

      request.onsuccess = (event: any) => {
        resolve(event.target.result);
      };

      request.onerror = () => {
        console.warn("[AICache] IndexedDB unavailable, falling back to memory/localStorage");
        resolve(null);
      };
    } catch {
      resolve(null);
    }
  });
}

/**
 * Creates a deterministic string hash from any object or string
 */
export function generateAICacheKey(prefix: string, payload: any): string {
  try {
    const raw = typeof payload === 'string' ? payload : JSON.stringify(payload);
    let hash = 0;
    for (let i = 0; i < raw.length; i++) {
      const char = raw.charCodeAt(i);
      hash = (hash << 5) - hash + char;
      hash |= 0; // Convert to 32bit integer
    }
    return `${prefix}_${Math.abs(hash).toString(36)}_${raw.length}`;
  } catch {
    return `${prefix}_${Date.now()}`;
  }
}

/**
 * Get cached AI response from Memory -> IndexedDB -> LocalStorage
 */
export async function getCachedAI<T = any>(key: string): Promise<T | null> {
  // 1. Check memory cache (0ms lookup)
  if (memoryCache.has(key)) {
    const entry = memoryCache.get(key)!;
    return entry.data as T;
  }

  // 2. Check IndexedDB
  try {
    const db = await openDB();
    if (db) {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const store = tx.objectStore(STORE_NAME);
      const req = store.get(key);

      const dbResult: CacheEntry | undefined = await new Promise((resolve) => {
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => resolve(undefined);
      });

      if (dbResult && dbResult.data !== undefined) {
        // Populate memory cache
        memoryCache.set(key, { data: dbResult.data, timestamp: dbResult.timestamp });
        return dbResult.data as T;
      }
    }
  } catch (e) {
    console.warn("[AICache] Error reading from IndexedDB:", e);
  }

  // 3. Check localStorage fallback
  try {
    const lsItem = localStorage.getItem(`ai_cache_${key}`);
    if (lsItem) {
      const parsed = JSON.parse(lsItem);
      memoryCache.set(key, { data: parsed.data, timestamp: parsed.timestamp });
      return parsed.data as T;
    }
  } catch {}

  return null;
}

/**
 * Save AI response to Memory, IndexedDB and LocalStorage
 */
export async function setCachedAI(key: string, data: any, ttlDays = 30): Promise<void> {
  if (data === null || data === undefined) return;

  const now = Date.now();
  const expiresAt = now + ttlDays * 24 * 60 * 60 * 1000;

  // 1. Save to memory cache
  memoryCache.set(key, { data, timestamp: now });

  // 2. Save to IndexedDB
  let gravouNoIndexedDB = false;
  try {
    const db = await openDB();
    if (db) {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      store.put({
        key,
        data,
        timestamp: now,
        expiresAt
      });
      gravouNoIndexedDB = true;
    }
  } catch (e) {
    console.warn("[AICache] Error saving to IndexedDB:", e);
  }

  // 3. localStorage só quando o IndexedDB não está disponível: o localStorage tem limite de ~5 MB
  //    e é onde ficam os dados do app (clientes, plano de ação); o cache da IA não deve ocupá-lo.
  if (!gravouNoIndexedDB) {
    try {
      const serialized = JSON.stringify({ data, timestamp: now });
      if (serialized.length < 50000) {
        localStorage.setItem(`ai_cache_${key}`, serialized);
      }
    } catch {}
  }
}

/** Chaves antigas que não são mais usadas e não devem ficar guardadas no navegador. */
const CHAVES_OBSOLETAS = ['custom_groq_api_key'];

/**
 * Libera espaço no localStorage: leva as respostas de IA guardadas lá (versões antigas do app)
 * para o IndexedDB, apaga as cópias do localStorage e remove chaves obsoletas (como a chave
 * antiga da Groq, que ficava em texto aberto). Seguro para rodar a cada abertura do app.
 */
export async function migrarCacheLocalParaIndexedDB(): Promise<{ movidos: number; removidos: number }> {
  let movidos = 0;
  let removidos = 0;
  if (typeof window === 'undefined' || !window.localStorage) return { movidos, removidos };

  CHAVES_OBSOLETAS.forEach((k) => {
    try {
      if (localStorage.getItem(k) !== null) {
        localStorage.removeItem(k);
        removidos++;
      }
    } catch {}
  });

  const chaves: string[] = [];
  try {
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (k && k.startsWith('ai_cache_')) chaves.push(k);
    }
  } catch {
    return { movidos, removidos };
  }
  if (chaves.length === 0) return { movidos, removidos };

  const db = await openDB();
  if (!db) return { movidos, removidos }; // sem IndexedDB: mantém o cache onde está

  for (const k of chaves) {
    try {
      const bruto = localStorage.getItem(k);
      if (bruto) {
        const parsed = JSON.parse(bruto);
        const key = k.slice('ai_cache_'.length);
        await new Promise<void>((resolve) => {
          try {
            const tx = db.transaction(STORE_NAME, 'readwrite');
            tx.objectStore(STORE_NAME).put({ key, data: parsed?.data, timestamp: parsed?.timestamp || Date.now() });
            tx.oncomplete = () => resolve();
            tx.onerror = () => resolve();
            tx.onabort = () => resolve();
          } catch {
            resolve();
          }
        });
        movidos++;
      }
      localStorage.removeItem(k);
      removidos++;
    } catch {
      try { localStorage.removeItem(k); removidos++; } catch {}
    }
  }
  return { movidos, removidos };
}

/**
 * Clear all cached AI entries
 */
export async function clearAICache(): Promise<void> {
  memoryCache.clear();
  try {
    const db = await openDB();
    if (db) {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      store.clear();
    }
  } catch {}

  try {
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (k && k.startsWith('ai_cache_')) {
        localStorage.removeItem(k);
      }
    }
  } catch {}
}
