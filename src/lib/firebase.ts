import { initializeApp } from 'firebase/app';
import { 
  getFirestore, 
  doc, 
  setDoc, 
  getDoc,
  onSnapshot, 
  collection, 
  getDocs,
  deleteDoc,
  updateDoc,
  setLogLevel
} from 'firebase/firestore';
import { getAuth, signInAnonymously, onAuthStateChanged, User } from 'firebase/auth';
import config from '../../firebase-applet-config.json';

// Explicitly set projectId and authDomain as requested
export const firebaseConfig = {
  ...config,
  projectId: "immi-log-sys",
  authDomain: "immi-log-sys.firebaseapp.com",
};

// Initialize Firebase App
export const app = initializeApp(firebaseConfig);

// Clean Default Firestore Database Instance
export const db = getFirestore(app);
export const auth = getAuth(app);

// Mute non-fatal Firestore network warning logs in console
try {
  setLogLevel('error');
} catch {}

// LocalStorage Collection Key Mapping for Offline Fallback
export const LOCAL_STORAGE_COLLECTIONS: Record<string, string> = {
  records: 'imm_records_react',
  tempRecords: 'imm_temp_records_react',
  masterData: 'imm_master_react',
  vehicleSummaries: 'imm_vehicle_summaries',
  dossierHistory: 'imm_dossier_history_react',
  watchList: 'imm_watchlist_records_v1',
  activityLogs: 'imm_activity_logs_v1',
  activeSessions: 'imm_pwa_device_sessions',
  deletedRecords: 'imm_deleted_records_v1',
};

export const getFromLocalStorageFallback = <T = any>(collectionName: string): T[] | null => {
  const localKey = LOCAL_STORAGE_COLLECTIONS[collectionName] || `imm_fallback_${collectionName}`;
  if (typeof localStorage === 'undefined') return null;
  try {
    const raw = localStorage.getItem(localKey);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) return parsed as T[];
    }
  } catch {
    // Completely silent fail
  }
  return null;
};

export const saveToLocalStorageFallback = (collectionName: string, items: any[]): void => {
  const localKey = LOCAL_STORAGE_COLLECTIONS[collectionName] || `imm_fallback_${collectionName}`;
  if (typeof localStorage === 'undefined') return;
  try {
    localStorage.setItem(localKey, JSON.stringify(items || []));
  } catch {
    // Completely silent fail
  }
};

// Global switch indicating cloud firestore is unavailable / not found / offline
let isFirestoreUnavailable = false;

export const setFirestoreUnavailable = (val: boolean) => {
  isFirestoreUnavailable = val;
};

export const checkIsFirestoreUnavailable = (): boolean => isFirestoreUnavailable;

// Safe error detection helper: matches connection, unavailable, and offline errors
export const isOfflineOrNetworkError = (err: any): boolean => {
  if (!err) return false;
  if (typeof navigator !== 'undefined' && !navigator.onLine) return true;
  const code = String(err?.code || '').toLowerCase();
  const msg = String(err?.message || err || '').toLowerCase();
  return (
    code.includes('offline') ||
    code.includes('unavailable') ||
    msg.includes('client is offline') ||
    msg.includes('unavailable') ||
    msg.includes('could not reach cloud firestore') ||
    msg.includes('connection failed') ||
    msg.includes('failed to get document because the client is offline')
  );
};

// Trackers to prevent infinite auth and console error loops
let isAuthRestricted = false;
let isAuthAttempting = false;

export const checkIsAuthRestricted = (): boolean => isAuthRestricted;

// Initialize anonymous auth with complete error suppression and fallback
export const initAuth = (onUserChanged?: (user: User | null) => void) => {
  if (onUserChanged) onUserChanged(auth.currentUser);

  return onAuthStateChanged(auth, (user) => {
    if (user) {
      if (onUserChanged) onUserChanged(user);
      return;
    }

    if (isAuthRestricted || isFirestoreUnavailable || (typeof navigator !== 'undefined' && !navigator.onLine)) {
      if (onUserChanged) onUserChanged(null);
      return;
    }

    if (!isAuthAttempting) {
      isAuthAttempting = true;
      signInAnonymously(auth)
        .then((cred) => {
          isAuthAttempting = false;
          if (onUserChanged) onUserChanged(cred.user);
        })
        .catch((err: any) => {
          isAuthAttempting = false;
          // Silent fail / suppress error loop
          const code = String(err?.code || '').toLowerCase();
          const msg = String(err?.message || err || '').toLowerCase();
          if (
            code.includes('admin-restricted-operation') ||
            code.includes('operation-not-allowed') ||
            msg.includes('admin-restricted-operation') ||
            msg.includes('restricted to administrators')
          ) {
            isAuthRestricted = true;
          }
          if (onUserChanged) onUserChanged(null);
        });
    } else {
      if (onUserChanged) onUserChanged(null);
    }
  });
};

export const ensureAuthenticated = (): Promise<User | null> => {
  if (auth.currentUser) {
    return Promise.resolve(auth.currentUser);
  }
  if (isAuthRestricted || isFirestoreUnavailable || (typeof navigator !== 'undefined' && !navigator.onLine)) {
    return Promise.resolve(null);
  }
  if (isAuthAttempting) {
    return Promise.resolve(auth.currentUser || null);
  }

  isAuthAttempting = true;
  return signInAnonymously(auth)
    .then((cred) => {
      isAuthAttempting = false;
      return cred.user;
    })
    .catch((err: any) => {
      isAuthAttempting = false;
      const code = String(err?.code || '').toLowerCase();
      const msg = String(err?.message || err || '').toLowerCase();
      if (
        code.includes('admin-restricted-operation') ||
        code.includes('operation-not-allowed') ||
        msg.includes('admin-restricted-operation') ||
        msg.includes('restricted to administrators')
      ) {
        isAuthRestricted = true;
      }
      // Silently resolve null - no console.error / warn
      return null;
    });
};

// Sync helpers for main collections & app state
const lastSyncedHashes = new Map<string, string>();

export const setSyncedHash = (collectionName: string, items: any[]) => {
  try {
    lastSyncedHashes.set(collectionName, JSON.stringify(items || []));
  } catch {
    // silent catch
  }
};

export const getSyncedHash = (collectionName: string): string | undefined => {
  return lastSyncedHashes.get(collectionName);
};

let isQuotaExhausted = false;
let quotaResetTimeout: any = null;
const quotaListeners = new Set<(exhausted: boolean) => void>();

export type WriteErrorInfo = {
  collectionName: string;
  reason: string;
  error?: any;
};

type WriteErrorCallback = (info: WriteErrorInfo) => void;
const writeErrorCallbacks: WriteErrorCallback[] = [];

export const onWriteError = (cb: WriteErrorCallback) => {
  writeErrorCallbacks.push(cb);
  return () => {
    const idx = writeErrorCallbacks.indexOf(cb);
    if (idx >= 0) writeErrorCallbacks.splice(idx, 1);
  };
};

export const triggerWriteErrorAlert = (collectionName: string, reason: string, err?: any) => {
  // If firestore is unavailable or offline, suppress alarm popup to keep UI completely calm
  if (isFirestoreUnavailable || isOfflineOrNetworkError(err)) return;
  writeErrorCallbacks.forEach(cb => {
    try { cb({ collectionName, reason, error: err }); } catch {}
  });
};

export const isQuotaError = (err: any): boolean => {
  if (!err) return false;
  const code = String(err?.code || '').toLowerCase();
  const msg = String(err?.message || err || '').toLowerCase();
  return (
    code === 'resource-exhausted' ||
    code === '8' ||
    code.includes('resource-exhausted') ||
    msg.includes('resource_exhausted') ||
    msg.includes('resource-exhausted') ||
    msg.includes('quota exceeded') ||
    msg.includes('quota_exceeded') ||
    msg.includes('over quota') ||
    msg.includes('429')
  );
};

export const notifyQuotaListeners = (exhausted: boolean) => {
  quotaListeners.forEach(cb => {
    try { cb(exhausted); } catch {}
  });
};

export const onQuotaStatusChange = (cb: (exhausted: boolean) => void) => {
  quotaListeners.add(cb);
  cb(isQuotaExhausted);
  return () => {
    quotaListeners.delete(cb);
  };
};

export const setQuotaExhausted = (exhausted: boolean) => {
  if (isQuotaExhausted !== exhausted) {
    isQuotaExhausted = exhausted;
    notifyQuotaListeners(exhausted);
  }
};

export const resetQuotaState = () => {
  setQuotaExhausted(false);
  isFirestoreUnavailable = false;
  if (quotaResetTimeout) clearTimeout(quotaResetTimeout);
};

export const resetFirestoreAvailability = () => {
  isFirestoreUnavailable = false;
  isAuthRestricted = false;
  isAuthAttempting = false;
};

export const getIsQuotaExhausted = () => isQuotaExhausted;

export const getLocalTimestamps = (): Record<string, string> => {
  try {
    const saved = localStorage.getItem('imm_pwa_local_timestamps');
    return saved ? JSON.parse(saved) : {};
  } catch {
    return {};
  }
};

export const setLocalTimestamp = (collectionName: string, timestamp: string) => {
  try {
    const timestamps = getLocalTimestamps();
    timestamps[collectionName] = timestamp;
    localStorage.setItem('imm_pwa_local_timestamps', JSON.stringify(timestamps));
  } catch {
    // silent catch
  }
};

// In-memory cache for metadata to prevent repeated Firestore reads
let cachedMetadata: { data: Record<string, string>; fetchedAt: number } | null = null;
const METADATA_CACHE_TTL_MS = 15000; // 15 seconds cache

export const getCloudMetadata = async (force: boolean = false): Promise<Record<string, string> | null> => {
  if (force) {
    isFirestoreUnavailable = false;
  }
  if (isFirestoreUnavailable || isQuotaExhausted || (typeof navigator !== 'undefined' && !navigator.onLine)) {
    return null;
  }

  const now = Date.now();
  if (!force && cachedMetadata && (now - cachedMetadata.fetchedAt < METADATA_CACHE_TTL_MS)) {
    return cachedMetadata.data;
  }

  try {
    await ensureAuthenticated();
    const metaRef = doc(db, 'appData', '_metadata');
    const snapshot = await getDoc(metaRef);
    if (snapshot && snapshot.exists()) {
      const data = snapshot.data() as Record<string, string>;
      cachedMetadata = { data, fetchedAt: Date.now() };
      return data;
    }
    return null;
  } catch (err: any) {
    if (isOfflineOrNetworkError(err)) {
      isFirestoreUnavailable = true;
    }
    if (isQuotaError(err)) {
      setQuotaExhausted(true);
    }
    return null;
  }
};

export const mergeCollectionItems = <T extends Record<string, any>>(localArr: T[], remoteArr: T[], key: string = 'id'): T[] => {
  const map = new Map<string, T>();

  const getItemKey = (item: any): string | null => {
    if (!item) return null;
    // For master data items with type and name, group by normalized type and name so duplicates merge properly
    if (item.name && item.type) {
      return `master_${String(item.type).trim().toLowerCase()}_${String(item.name).trim().toLowerCase().replace(/\s+/g, ' ')}`;
    }
    if (item[key] !== undefined && item[key] !== null && String(item[key]).trim() !== '') {
      return `${key}_${item[key]}`;
    }
    if (item.date && item.vehicleNo) {
      return `veh_${item.date}_${String(item.vehicleNo).toUpperCase().trim()}_${item.time || ''}_${item.id || ''}`;
    }
    if (item.timestamp && item.passport) {
      return `ts_pp_${item.timestamp}_${item.passport.toUpperCase().trim()}`;
    }
    if (item.timestamp) {
      return `ts_${item.timestamp}`;
    }
    return JSON.stringify(item);
  };

  if (Array.isArray(localArr)) {
    localArr.forEach(item => {
      const k = getItemKey(item);
      if (k) map.set(k, item);
    });
  }

  if (Array.isArray(remoteArr)) {
    remoteArr.forEach(item => {
      const k = getItemKey(item);
      if (k) {
        if (!map.has(k)) {
          map.set(k, { ...item, syncStatus: 'synced' });
        } else {
          const localItem = map.get(k)!;
          const isLocalPendingOrFailed = localItem.syncStatus === 'pending_sync' || localItem.syncStatus === 'upload_failed';
          const localTime = localItem.updatedAt ? new Date(localItem.updatedAt).getTime() : 0;
          const remoteTime = item.updatedAt ? new Date(item.updatedAt).getTime() : 0;

          if (isLocalPendingOrFailed) {
            map.set(k, { ...item, ...localItem });
          } else if (remoteTime > localTime) {
            map.set(k, { ...localItem, ...item, syncStatus: 'synced' });
          } else if (localTime > remoteTime) {
            map.set(k, { ...item, ...localItem });
          } else {
            map.set(k, { ...localItem, ...item, syncStatus: 'synced' });
          }
        }
      }
    });
  }

  return Array.from(map.values());
};

export const extractItemsFromDocs = (docs: Array<{ id: string; data: () => any }>, collectionName: string): any[] => {
  if (!docs || docs.length === 0) return [];
  
  // Find all matching docs and chunk parts for this collection
  // e.g. 'records', 'records_part_0', 'records_part_1', 'records_chunk_0', etc.
  const matchingDocs = docs.filter(d => {
    const id = d.id;
    if (id === collectionName) return true;
    if (id.startsWith(`${collectionName}_part_`)) return true;
    if (id.startsWith(`${collectionName}_chunk_`)) return true;
    if (id.startsWith(`${collectionName}_`)) {
      const suffix = id.substring(collectionName.length + 1);
      if (/^\d+$/.test(suffix) || suffix.startsWith('part') || suffix.startsWith('chunk')) {
        return true;
      }
    }
    return false;
  });

  if (matchingDocs.length === 0) return [];

  // Sort chunks in numerical order so rows remain in correct sequence
  matchingDocs.sort((a, b) => {
    if (a.id === collectionName) return -1;
    if (b.id === collectionName) return 1;
    const numA = parseInt(a.id.match(/\d+$/)?.[0] || '0', 10);
    const numB = parseInt(b.id.match(/\d+$/)?.[0] || '0', 10);
    return numA - numB;
  });

  // Flatten and merge all chunk arrays
  const allItems: any[] = [];
  const seenKeys = new Set<string>();

  for (const d of matchingDocs) {
    const data = d.data();
    if (data && Array.isArray(data.items)) {
      for (const item of data.items) {
        if (!item) continue;
        const k = (item.name && item.type)
          ? `master_${String(item.type).trim().toLowerCase()}_${String(item.name).trim().toLowerCase().replace(/\s+/g, ' ')}`
          : item.id !== undefined && item.id !== null
          ? `id_${item.id}`
          : item.date && item.vehicleNo
          ? `veh_${item.date}_${String(item.vehicleNo).toUpperCase().trim()}_${item.time || ''}`
          : item.timestamp && item.passport
          ? `ts_pp_${item.timestamp}_${item.passport.toUpperCase().trim()}`
          : item.timestamp
          ? `ts_${item.timestamp}`
          : JSON.stringify(item);

        if (!seenKeys.has(k)) {
          seenKeys.add(k);
          allItems.push(item);
        }
      }
    }
  }

  return allItems;
};

export const saveCollectionToFirestore = async (
  collectionName: string, 
  items: any[], 
  force: boolean = false,
  _deprecatedMerge?: boolean
): Promise<boolean> => {
  // Always safely back up items to localStorage fallback immediately (0ms local save)
  saveToLocalStorageFallback(collectionName, items);

  if (isFirestoreUnavailable || (typeof navigator !== 'undefined' && !navigator.onLine)) {
    return true;
  }

  if (isQuotaExhausted) {
    return false;
  }

  try {
    const currentJson = JSON.stringify(items || []);
    // Skip network if hash has not changed and not forced
    if (!force && lastSyncedHashes.get(collectionName) === currentJson) {
      return true;
    }

    await ensureAuthenticated();
    const cleanItems: any[] = JSON.parse(currentJson);
    const now = new Date().toISOString();

    const serverItems = cleanItems.map(item => ({
      ...item,
      syncStatus: 'synced',
      serverSyncedAt: item.serverSyncedAt || now
    }));

    // If large collection (> 350 items), chunk into multiple parts
    const CHUNK_SIZE = 350;
    const docRef = doc(db, 'appData', collectionName);

    if (serverItems.length > CHUNK_SIZE) {
      const totalParts = Math.ceil(serverItems.length / CHUNK_SIZE);
      const writePromises: Promise<any>[] = [];

      for (let i = 0; i < totalParts; i++) {
        const chunk = serverItems.slice(i * CHUNK_SIZE, (i + 1) * CHUNK_SIZE);
        const partRef = doc(db, 'appData', `${collectionName}_part_${i}`);
        writePromises.push(setDoc(partRef, {
          items: chunk,
          partIndex: i,
          totalParts,
          collectionName,
          lastUpdated: now
        }));
      }

      writePromises.push(setDoc(docRef, {
        items: serverItems.slice(0, CHUNK_SIZE),
        totalCount: serverItems.length,
        totalParts,
        isChunked: true,
        lastUpdated: now
      }));

      await Promise.all(writePromises);
    } else {
      await setDoc(docRef, { 
        items: serverItems, 
        totalCount: serverItems.length, 
        totalParts: 1, 
        lastUpdated: now 
      });
    }
    
    // Update lightweight metadata timestamp (1 small write)
    const metaRef = doc(db, 'appData', '_metadata');
    setDoc(metaRef, { 
      [collectionName]: now,
      [`${collectionName}_count`]: serverItems.length 
    }, { merge: true }).catch(() => {});

    // Invalidate local metadata cache so future checks see latest
    cachedMetadata = null;

    const newHash = JSON.stringify(serverItems);
    lastSyncedHashes.set(collectionName, newHash);
    setLocalTimestamp(collectionName, now);
    saveToLocalStorageFallback(collectionName, serverItems);
    return true;
  } catch (err: any) {
    if (isOfflineOrNetworkError(err)) {
      isFirestoreUnavailable = true;
      return true;
    }
    if (isQuotaError(err)) {
      setQuotaExhausted(true);
      return false;
    }
    return false;
  }
};

export interface CloudStats {
  recordsCount: number;
  tempRecordsCount: number;
  masterDataCount: number;
  vehicleSummariesCount: number;
  dossierHistoryCount: number;
  watchListCount: number;
  lastUpdated?: string;
  metadata?: Record<string, string>;
}

/**
 * Universally extract records/items array from any Firestore document structure.
 * Supports:
 * - data.items
 * - data.records, data.logs, data.data, data.list, data[collectionName]
 * - documents structured as key-value dictionaries of records: { [id]: record }
 * - sub-objects containing flight / movement / master records
 */
export const extractItemsFromFirestoreDoc = (data: any, collectionName?: string): any[] => {
  if (!data || typeof data !== 'object') return [];

  // 1. Direct array under known property keys
  if (Array.isArray(data.items)) return data.items;
  if (Array.isArray(data.records)) return data.records;
  if (Array.isArray(data.logs)) return data.logs;
  if (Array.isArray(data.data)) return data.data;
  if (Array.isArray(data.list)) return data.list;
  if (collectionName && Array.isArray(data[collectionName])) return data[collectionName];

  // 2. Scan all properties for any non-empty array
  for (const [key, val] of Object.entries(data)) {
    if (Array.isArray(val) && val.length > 0) {
      return val;
    }
  }

  // 3. Document storing records as key-value pairs / dictionary { [id]: record }
  const systemKeys = new Set([
    'totalCount', 'totalParts', 'isChunked', 'lastUpdated', 'updatedAt', 
    'serverSyncedAt', 'collectionName', 'partIndex', 'id', 'name', 'type', 'status', '_metadata'
  ]);
  const candidateObjects: any[] = [];
  for (const [key, val] of Object.entries(data)) {
    if (!systemKeys.has(key) && val && typeof val === 'object' && !Array.isArray(val)) {
      candidateObjects.push(val);
    }
  }
  if (candidateObjects.length > 0) {
    return candidateObjects;
  }

  return [];
};

/**
 * Universally extract record count from any Firestore document structure.
 * Accurately reads:
 * - data.totalCount, data.count, data.total
 * - array lengths for .items, .records, .logs, .data, etc.
 * - total count across chunked parts if specified
 */
export const extractCountFromFirestoreDoc = (data: any, collectionName?: string): number => {
  if (!data || typeof data !== 'object') return 0;

  // 1. Explicit count properties
  if (typeof data.totalCount === 'number' && !isNaN(data.totalCount) && data.totalCount >= 0) {
    return data.totalCount;
  }
  if (typeof data.count === 'number' && !isNaN(data.count) && data.count >= 0) {
    return data.count;
  }
  if (typeof data.total === 'number' && !isNaN(data.total) && data.total >= 0) {
    return data.total;
  }

  // 2. Extracted items array length
  const items = extractItemsFromFirestoreDoc(data, collectionName);
  return items.length;
};

const getFallbackCount = (colName: string): number => {
  const items = getFromLocalStorageFallback(colName);
  return items && Array.isArray(items) ? items.length : 0;
};

export const fetchCloudCollectionStats = async (force: boolean = false): Promise<CloudStats> => {
  if (force) {
    isFirestoreUnavailable = false;
  }

  const fallbackResult: CloudStats = {
    recordsCount: getFallbackCount('records'),
    tempRecordsCount: getFallbackCount('tempRecords'),
    masterDataCount: getFallbackCount('masterData'),
    vehicleSummariesCount: getFallbackCount('vehicleSummaries'),
    dossierHistoryCount: getFallbackCount('dossierHistory'),
    watchListCount: getFallbackCount('watchList'),
    metadata: {},
    lastUpdated: new Date().toISOString()
  };

  if (isFirestoreUnavailable || isQuotaExhausted || (typeof navigator !== 'undefined' && !navigator.onLine)) {
    return fallbackResult;
  }

  try {
    const cols = ['records', 'tempRecords', 'masterData', 'vehicleSummaries', 'dossierHistory', 'watchList'];
    const counts: Record<string, number> = {};

    // 1. Fetch direct collection documents on default database
    await ensureAuthenticated();
    const docPromises = cols.map(col => getDoc(doc(db, 'appData', col)).catch(() => null));
    const docSnaps = await Promise.all(docPromises);

    for (let idx = 0; idx < cols.length; idx++) {
      const colName = cols[idx];
      const snap = docSnaps[idx];
      if (snap && snap.exists()) {
        const data = snap.data();
        counts[colName] = extractCountFromFirestoreDoc(data, colName);
      } else {
        counts[colName] = getFallbackCount(colName);
      }
    }

    // 2. Also check _metadata if available for secondary verification or timestamps
    const meta = await getCloudMetadata(force).catch(() => null);
    if (meta) {
      for (const col of cols) {
        const metaCountStr = meta[`${col}_count`];
        if (metaCountStr !== undefined && metaCountStr !== null) {
          const metaCount = parseInt(metaCountStr, 10);
          if (!isNaN(metaCount) && metaCount > (counts[col] || 0)) {
            counts[col] = metaCount;
          }
        }
      }
    }

    const resultStats: CloudStats = {
      recordsCount: counts['records'] ?? getFallbackCount('records'),
      tempRecordsCount: counts['tempRecords'] ?? getFallbackCount('tempRecords'),
      masterDataCount: counts['masterData'] ?? getFallbackCount('masterData'),
      vehicleSummariesCount: counts['vehicleSummaries'] ?? getFallbackCount('vehicleSummaries'),
      dossierHistoryCount: counts['dossierHistory'] ?? getFallbackCount('dossierHistory'),
      watchListCount: counts['watchList'] ?? getFallbackCount('watchList'),
      metadata: meta || {},
      lastUpdated: meta?.records || new Date().toISOString()
    };

    return resultStats;
  } catch (err: any) {
    if (isOfflineOrNetworkError(err)) {
      isFirestoreUnavailable = true;
    }
    return fallbackResult;
  }
};

// Deprecated continuous snapshot listener: Serves local data immediately and returns noop cleanup
export const subscribeToFirestoreCollection = (
  collectionName: string, 
  onUpdate: (items: any[]) => void
) => {
  const localFallback = getFromLocalStorageFallback(collectionName);
  if (localFallback && localFallback.length > 0) {
    try { onUpdate(localFallback); } catch {}
  }
  return () => {};
};

// Single-document direct fetcher supporting all document schemas and chunking
export const fetchCollectionFromFirestore = async (collectionName: string): Promise<any[] | null> => {
  if (isFirestoreUnavailable || isQuotaExhausted || (typeof navigator !== 'undefined' && !navigator.onLine)) {
    return getFromLocalStorageFallback(collectionName);
  }
  try {
    await ensureAuthenticated();
    
    const mainDocRef = doc(db, 'appData', collectionName);
    const mainSnap = await getDoc(mainDocRef);
    
    if (!mainSnap.exists()) {
      return getFromLocalStorageFallback(collectionName);
    }

    const mainData = mainSnap.data();
    if (!mainData) return getFromLocalStorageFallback(collectionName);

    let allItems: any[] = extractItemsFromFirestoreDoc(mainData, collectionName);

    // If chunked and totalParts > 1, fetch all chunk documents in parallel
    if (mainData.isChunked && typeof mainData.totalParts === 'number' && mainData.totalParts > 1) {
      const partPromises: Promise<any>[] = [];
      for (let i = 0; i < mainData.totalParts; i++) {
        const partRef = doc(db, 'appData', `${collectionName}_part_${i}`);
        partPromises.push(getDoc(partRef).catch(() => null));
      }
      const partSnaps = await Promise.all(partPromises);
      const chunkedItems: any[] = [];
      for (const pSnap of partSnaps) {
        if (pSnap && pSnap.exists()) {
          const pData = pSnap.data();
          const pItems = extractItemsFromFirestoreDoc(pData, collectionName);
          if (pItems.length > 0) {
            chunkedItems.push(...pItems);
          }
        }
      }
      if (chunkedItems.length > 0) {
        allItems = chunkedItems;
      }
    }

    if (allItems.length > 0) {
      saveToLocalStorageFallback(collectionName, allItems);
      setSyncedHash(collectionName, allItems);
      return allItems;
    }

    return getFromLocalStorageFallback(collectionName);
  } catch (err: any) {
    if (isOfflineOrNetworkError(err)) {
      isFirestoreUnavailable = true;
    }
    return getFromLocalStorageFallback(collectionName);
  }
};

/**
 * Smart metadata-based conditional sync:
 * 1. Reads ONLY 1 metadata document to compare timestamps.
 * 2. Only fetches records if the remote timestamp is strictly newer than local timestamp.
 * 3. Skips unchanged collections completely (0 reads).
 */
export const checkAndFetchUpdatedCollections = async (
  collectionNames: string[],
  forceAll: boolean = false,
  onProgress?: (percent: number, currentCollection: string) => void
): Promise<Record<string, any[]>> => {
  const results: Record<string, any[]> = {};

  if (forceAll) {
    isFirestoreUnavailable = false;
  }

  if (isFirestoreUnavailable || isQuotaExhausted || (typeof navigator !== 'undefined' && !navigator.onLine)) {
    for (const col of collectionNames) {
      const local = getFromLocalStorageFallback(col);
      if (local) results[col] = local;
    }
    return results;
  }
  
  onProgress?.(5, 'Checking Cloud Metadata...');
  let cloudMeta: Record<string, string> | null = null;
  try {
    cloudMeta = await getCloudMetadata(forceAll);
  } catch {
    cloudMeta = null;
  }

  const localTimestamps = getLocalTimestamps();
  const total = collectionNames.length;
  let count = 0;

  for (const col of collectionNames) {
    count++;
    const currentPercent = Math.min(95, Math.round((count / total) * 90) + 5);
    onProgress?.(currentPercent, col);

    try {
      const remoteTime = cloudMeta ? cloudMeta[col] : null;
      const localTime = localTimestamps[col];
      const localHash = getSyncedHash(col);

      const isRemoteNewerByMeta = remoteTime && (!localTime || new Date(remoteTime).getTime() > new Date(localTime).getTime());

      // STRICT CHECK: Only query Firestore document if remote timestamp is strictly newer, forced, or missing metadata
      if (forceAll || !cloudMeta || isRemoteNewerByMeta || !localHash) {
        const items = await fetchCollectionFromFirestore(col);
        if (Array.isArray(items) && items.length > 0) {
          results[col] = items;
          if (remoteTime) setLocalTimestamp(col, remoteTime);
        }
      }
    } catch {
      const local = getFromLocalStorageFallback(col);
      if (local) results[col] = local;
    }
  }

  onProgress?.(100, 'Complete');
  return results;
};

// In-memory throttling for device session heartbeats (10 minutes)
let lastDeviceSessionPingTime = 0;
const SESSION_PING_THROTTLE_MS = 10 * 60 * 1000;

export interface DeviceSessionResult {
  success: boolean;
  kicked?: boolean;
  accountRole?: string;
}

export const saveDeviceSession = async (session: any, force: boolean = false): Promise<DeviceSessionResult> => {
  if (!session || !session.deviceId) return { success: false };

  // Always update local session storage fallback
  try {
    const saved = localStorage.getItem('imm_pwa_device_sessions');
    let sessions: any[] = saved ? JSON.parse(saved) : [];
    if (!Array.isArray(sessions)) sessions = [];
    const idx = sessions.findIndex(s => s.deviceId === session.deviceId);
    if (idx >= 0) {
      sessions[idx] = { ...sessions[idx], ...session, lastPingTimestamp: Date.now() };
    } else {
      sessions.push({ ...session, lastPingTimestamp: Date.now() });
    }
    localStorage.setItem('imm_pwa_device_sessions', JSON.stringify(sessions));
  } catch {}

  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    return { success: true };
  }

  const now = Date.now();
  if (!force && (now - lastDeviceSessionPingTime < SESSION_PING_THROTTLE_MS)) {
    return { success: true }; // Throttled in-memory to save writes
  }

  try {
    try { await ensureAuthenticated(); } catch {}
    const docRef = doc(db, 'activeSessions', session.deviceId);
    const docSnap = await getDoc(docRef);

    if (docSnap.exists()) {
      const existing = docSnap.data();
      // CRITICAL: Preserve Superadmin authority!
      // Heartbeats must NEVER overwrite 'kicked' or 'accountRole' if Superadmin modified them!
      const updatePayload: any = {
        lastActive: session.lastActive || new Date().toLocaleString(),
        lastPingTimestamp: Date.now(),
        deviceName: session.deviceName || existing.deviceName || 'PWA Client Device',
        username: session.username || existing.username || 'USER'
      };

      if (!existing.accountRole) {
        updatePayload.accountRole = session.accountRole || 'Editor';
      }

      await updateDoc(docRef, updatePayload);
      lastDeviceSessionPingTime = Date.now();
      return {
        success: true,
        kicked: !!existing.kicked,
        accountRole: existing.accountRole || session.accountRole
      };
    } else {
      // First-time registration for this device
      const initialPayload = {
        ...session,
        kicked: false,
        accountRole: session.accountRole || 'Editor',
        lastPingTimestamp: Date.now()
      };
      await setDoc(docRef, initialPayload);
      lastDeviceSessionPingTime = Date.now();
      return {
        success: true,
        kicked: false,
        accountRole: session.accountRole || 'Editor'
      };
    }
  } catch (err: any) {
    console.warn("saveDeviceSession error:", err);
    return { success: false };
  }
};

export const getDeviceSession = async (deviceId: string): Promise<any | null> => {
  if (!deviceId) return null;
  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    try {
      const saved = localStorage.getItem('imm_pwa_device_sessions');
      if (saved) {
        const sessions = JSON.parse(saved);
        return sessions.find((s: any) => s.deviceId === deviceId) || null;
      }
    } catch {}
    return null;
  }
  try {
    try { await ensureAuthenticated(); } catch {}
    const docRef = doc(db, 'activeSessions', deviceId);
    const snap = await getDoc(docRef);
    if (snap.exists()) {
      return snap.data();
    }
    return null;
  } catch (err) {
    console.warn("getDeviceSession error:", err);
    return null;
  }
};

export const setDeviceKickedStatus = async (deviceId: string, kicked: boolean): Promise<boolean> => {
  if (!deviceId) return false;

  // 1. Update localStorage fallback immediately
  try {
    const saved = localStorage.getItem('imm_pwa_device_sessions');
    let sessions: any[] = saved ? JSON.parse(saved) : [];
    if (Array.isArray(sessions)) {
      sessions = sessions.map(s => s.deviceId === deviceId ? { ...s, kicked } : s);
      localStorage.setItem('imm_pwa_device_sessions', JSON.stringify(sessions));
    }
  } catch {}

  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    return true;
  }

  // 2. Commit directly to Firestore
  try {
    try { await ensureAuthenticated(); } catch {}
    const docRef = doc(db, 'activeSessions', deviceId);
    await setDoc(docRef, { kicked, lastKickedAt: Date.now() }, { merge: true });
    cachedDeviceSessions = null;
    return true;
  } catch (err: any) {
    console.error("setDeviceKickedStatus Firestore error:", err);
    return false;
  }
};

export const updateDeviceRole = async (deviceId: string, accountRole: string): Promise<boolean> => {
  if (!deviceId) return false;

  // 1. Update localStorage fallback immediately
  try {
    const saved = localStorage.getItem('imm_pwa_device_sessions');
    let sessions: any[] = saved ? JSON.parse(saved) : [];
    if (Array.isArray(sessions)) {
      sessions = sessions.map(s => s.deviceId === deviceId ? { ...s, accountRole } : s);
      localStorage.setItem('imm_pwa_device_sessions', JSON.stringify(sessions));
    }
  } catch {}

  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    return true;
  }

  // 2. Commit directly to Firestore
  try {
    try { await ensureAuthenticated(); } catch {}
    const docRef = doc(db, 'activeSessions', deviceId);
    await setDoc(docRef, { accountRole, lastRoleUpdateAt: Date.now() }, { merge: true });
    cachedDeviceSessions = null;
    return true;
  } catch (err: any) {
    console.error("updateDeviceRole Firestore error:", err);
    return false;
  }
};

export const deleteDeviceSession = async (deviceId: string): Promise<boolean> => {
  if (!deviceId) return false;

  try {
    const saved = localStorage.getItem('imm_pwa_device_sessions');
    let sessions: any[] = saved ? JSON.parse(saved) : [];
    if (Array.isArray(sessions)) {
      sessions = sessions.filter(s => s.deviceId !== deviceId);
      localStorage.setItem('imm_pwa_device_sessions', JSON.stringify(sessions));
    }
  } catch {}

  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    return true;
  }

  try {
    try { await ensureAuthenticated(); } catch {}
    const docRef = doc(db, 'activeSessions', deviceId);
    await deleteDoc(docRef);
    cachedDeviceSessions = null;
    return true;
  } catch (err: any) {
    console.error("deleteDeviceSession Firestore error:", err);
    return false;
  }
};

// Real-time single-device listener for kick status and role sync
export const subscribeToMyDeviceSession = (deviceId: string, onUpdate: (data: any) => void) => {
  if (!deviceId) return () => {};

  // First emit locally if available
  try {
    const saved = localStorage.getItem('imm_pwa_device_sessions');
    if (saved) {
      const sessions = JSON.parse(saved);
      const mySession = sessions.find((s: any) => s.deviceId === deviceId);
      if (mySession) onUpdate(mySession);
    }
  } catch {}

  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    return () => {};
  }

  try {
    ensureAuthenticated().catch(() => {});
    const docRef = doc(db, 'activeSessions', deviceId);
    const unsubscribe = onSnapshot(docRef, (docSnap) => {
      if (docSnap.exists()) {
        const data = docSnap.data();
        onUpdate(data);
      }
    }, (err) => {
      console.warn("subscribeToMyDeviceSession snapshot error:", err);
    });
    return unsubscribe;
  } catch (err) {
    console.warn("Failed to subscribeToMyDeviceSession:", err);
    return () => {};
  }
};

// Throttled in-memory session fetcher (10 minutes cache)
let cachedDeviceSessions: { data: any[]; fetchedAt: number } | null = null;
const SESSIONS_CACHE_TTL_MS = 10 * 60 * 1000;

export const fetchDeviceSessions = async (force: boolean = false): Promise<any[]> => {
  const localFallback = getFromLocalStorageFallback('activeSessions') || [];
  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    return localFallback;
  }

  const now = Date.now();
  if (!force && cachedDeviceSessions && (now - cachedDeviceSessions.fetchedAt < SESSIONS_CACHE_TTL_MS)) {
    return cachedDeviceSessions.data;
  }

  try {
    try { await ensureAuthenticated(); } catch {}
    const colRef = collection(db, 'activeSessions');
    const snapshot = await getDocs(colRef);
    const sessions: any[] = [];
    snapshot.forEach((docSnap) => {
      if (docSnap.exists()) {
        sessions.push(docSnap.data());
      }
    });
    if (sessions.length > 0) {
      cachedDeviceSessions = { data: sessions, fetchedAt: Date.now() };
      saveToLocalStorageFallback('activeSessions', sessions);
      return sessions;
    }
    return localFallback;
  } catch (err: any) {
    console.warn("fetchDeviceSessions error:", err);
    return localFallback;
  }
};

// Real-time listener for Superadmin to monitor connected sessions
export const subscribeToDeviceSessions = (onUpdate: (sessions: any[]) => void) => {
  const localFallback = getFromLocalStorageFallback('activeSessions');
  if (localFallback && localFallback.length > 0) {
    try { onUpdate(localFallback); } catch {}
  }

  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    return () => {};
  }

  try {
    ensureAuthenticated().catch(() => {});
    const colRef = collection(db, 'activeSessions');
    const unsubscribe = onSnapshot(colRef, (snapshot) => {
      const sessions: any[] = [];
      snapshot.forEach((docSnap) => {
        if (docSnap.exists()) {
          sessions.push(docSnap.data());
        }
      });
      if (sessions.length > 0) {
        saveToLocalStorageFallback('activeSessions', sessions);
        cachedDeviceSessions = { data: sessions, fetchedAt: Date.now() };
        onUpdate(sessions);
      }
    }, (err) => {
      console.warn("subscribeToDeviceSessions error:", err);
    });
    return unsubscribe;
  } catch (err) {
    console.warn("subscribeToDeviceSessions failed:", err);
    return () => {};
  }
};

// --- SOFT DELETE & RECYCLE BIN MANAGEMENT ---

export const softDeleteRecord = async (
  collectionName: 'records' | 'tempRecords' | 'masterData' | 'watchList' | 'dossierHistory' | 'vehicleSummaries',
  item: any,
  officerName: string,
  officerRole?: string,
  reason?: string
): Promise<any> => {
  try {
    const localDeleted = getFromLocalStorageFallback<any>('deletedRecords') || [];
    const activeDeviceId = (typeof localStorage !== 'undefined' && localStorage.getItem('imm_pwa_device_id')) || 'local_device';
    
    let title = 'Deleted Entry';
    if (item.fullname) {
      title = `${item.fullname} (${item.passport || ''})`;
    } else if (item.name) {
      title = `${item.name} [${item.type || 'Master'}]`;
    } else if (item.passport) {
      title = `Passport: ${item.passport}`;
    } else if (item.dossierTitle) {
      title = item.dossierTitle;
    } else if (item.letterNo) {
      title = `WatchList Letter: ${item.letterNo}`;
    } else if (item.vehicleNo) {
      title = `Vehicle: ${item.vehicleNo} (${item.date || ''})`;
    }

    const deletedEntry = {
      id: `del_${Date.now()}_${Math.random().toString(36).substring(2, 7)}`,
      originalCollection: collectionName,
      originalId: item.id || item.passport || item.name || Date.now(),
      originalData: item,
      title,
      subtitle: item.timestamp || item.updatedAt || item.createdAt || new Date().toLocaleString(),
      deletedAt: new Date().toISOString(),
      deletedBy: officerName || 'Duty Officer',
      deletedByRole: officerRole || 'Editor',
      deviceId: activeDeviceId,
      reason: reason || 'Manual Delete'
    };

    const nextDeleted = [deletedEntry, ...localDeleted.filter((d: any) => d.id !== deletedEntry.id)];
    saveToLocalStorageFallback('deletedRecords', nextDeleted);

    // Save to Firestore appData/deletedRecords doc
    if (typeof navigator !== 'undefined' && navigator.onLine && !isFirestoreUnavailable && !isQuotaExhausted) {
      try {
        await ensureAuthenticated();
        const docRef = doc(db, 'appData', 'deletedRecords');
        await setDoc(docRef, { items: nextDeleted, updatedAt: new Date().toISOString() }, { merge: true });
      } catch (err: any) {
        console.warn("softDeleteRecord cloud save warning:", err);
      }
    }

    return deletedEntry;
  } catch (err) {
    console.error("softDeleteRecord failed:", err);
    return null;
  }
};

export const fetchDeletedRecords = async (): Promise<any[]> => {
  const localFallback = getFromLocalStorageFallback<any>('deletedRecords') || [];
  if (isFirestoreUnavailable || isQuotaExhausted || (typeof navigator !== 'undefined' && !navigator.onLine)) {
    return localFallback;
  }

  try {
    await ensureAuthenticated();
    const docRef = doc(db, 'appData', 'deletedRecords');
    const snapshot = await getDoc(docRef);
    if (snapshot && snapshot.exists()) {
      const data = snapshot.data();
      if (data && Array.isArray(data.items)) {
        saveToLocalStorageFallback('deletedRecords', data.items);
        return data.items;
      }
    }
    return localFallback;
  } catch (err) {
    console.warn("fetchDeletedRecords warning:", err);
    return localFallback;
  }
};

export const restoreDeletedRecord = async (deletedRecordId: string, officerName: string): Promise<any | null> => {
  try {
    const deletedList = getFromLocalStorageFallback<any>('deletedRecords') || [];
    const targetIndex = deletedList.findIndex((d: any) => d.id === deletedRecordId);
    if (targetIndex === -1) return null;

    const target = deletedList[targetIndex];
    const restoredItem = {
      ...target.originalData,
      syncStatus: 'pending_sync',
      updatedAt: new Date().toISOString(),
      restoredAt: new Date().toISOString(),
      restoredBy: officerName || 'Duty Officer'
    };

    // Remove from deleted list
    const updatedDeletedList = deletedList.filter((d: any) => d.id !== deletedRecordId);
    saveToLocalStorageFallback('deletedRecords', updatedDeletedList);

    // Restore to primary local collection
    const primaryLocalList = getFromLocalStorageFallback<any>(target.originalCollection) || [];
    const restoredPrimaryList = [restoredItem, ...primaryLocalList.filter((x: any) => (x.id !== restoredItem.id && x.passport !== restoredItem.passport && x.name !== restoredItem.name))];
    saveToLocalStorageFallback(target.originalCollection, restoredPrimaryList);

    // Sync to Firestore
    if (typeof navigator !== 'undefined' && navigator.onLine && !isFirestoreUnavailable && !isQuotaExhausted) {
      try {
        await ensureAuthenticated();
        // Update deletedRecords
        const delRef = doc(db, 'appData', 'deletedRecords');
        await setDoc(delRef, { items: updatedDeletedList, updatedAt: new Date().toISOString() }, { merge: true });
        
        // Save restored collection
        await saveCollectionToFirestore(target.originalCollection, restoredPrimaryList, true, false);
      } catch (err) {
        console.warn("restoreDeletedRecord cloud sync warning:", err);
      }
    }

    return { item: restoredItem, collection: target.originalCollection };
  } catch (err) {
    console.error("restoreDeletedRecord error:", err);
    return null;
  }
};

export const permanentlyDeleteDeletedRecord = async (deletedRecordId: string): Promise<boolean> => {
  try {
    const deletedList = getFromLocalStorageFallback<any>('deletedRecords') || [];
    const targetExists = deletedList.some((d: any) => d.id === deletedRecordId);
    if (!targetExists) return false;

    const updatedDeletedList = deletedList.filter((d: any) => d.id !== deletedRecordId);
    saveToLocalStorageFallback('deletedRecords', updatedDeletedList);

    if (typeof navigator !== 'undefined' && navigator.onLine && !isFirestoreUnavailable && !isQuotaExhausted) {
      try {
        await ensureAuthenticated();
        const delRef = doc(db, 'appData', 'deletedRecords');
        await setDoc(delRef, { items: updatedDeletedList, updatedAt: new Date().toISOString() }, { merge: true });
      } catch (err) {
        console.warn("permanentlyDeleteDeletedRecord cloud sync warning:", err);
      }
    }

    return true;
  } catch (err) {
    console.error("permanentlyDeleteDeletedRecord error:", err);
    return false;
  }
};

export const permanentlyDeleteAllDeletedRecords = async (targetIds?: string[]): Promise<boolean> => {
  try {
    const deletedList = getFromLocalStorageFallback<any>('deletedRecords') || [];
    const idSet = Array.isArray(targetIds) && targetIds.length > 0 ? new Set(targetIds) : null;
    const updatedDeletedList = idSet ? deletedList.filter((d: any) => !idSet.has(d.id)) : [];
    saveToLocalStorageFallback('deletedRecords', updatedDeletedList);

    if (typeof navigator !== 'undefined' && navigator.onLine && !isFirestoreUnavailable && !isQuotaExhausted) {
      try {
        await ensureAuthenticated();
        const delRef = doc(db, 'appData', 'deletedRecords');
        await setDoc(delRef, { items: updatedDeletedList, updatedAt: new Date().toISOString() }, { merge: true });
      } catch (err) {
        console.warn("permanentlyDeleteAllDeletedRecords cloud sync warning:", err);
      }
    }

    return true;
  } catch (err) {
    console.error("permanentlyDeleteAllDeletedRecords error:", err);
    return false;
  }
};

