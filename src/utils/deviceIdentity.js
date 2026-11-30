/**
 * Persistent Device Identity & Hardware Fingerprint Utility
 * Survives Safari ITP localStorage purges, Chrome cache clears, and in-app browsers.
 */

const STORAGE_KEY = 'tara_device_id';
const COOKIE_MAX_AGE_SECONDS = 365 * 24 * 60 * 60; // 1 year
const IDB_NAME = 'tara_connect_device_db';
const IDB_STORE = 'device_store';

function getCookie(name) {
  try {
    if (typeof document === 'undefined' || !document.cookie) return '';
    const match = document.cookie.match(new RegExp('(?:^|; )' + name + '=([^;]*)'));
    return match ? decodeURIComponent(match[1]) : '';
  } catch {
    return '';
  }
}

function setCookie(name, value) {
  try {
    if (typeof document === 'undefined') return;
    const secure = typeof window !== 'undefined' && window.location?.protocol === 'https:' ? '; Secure' : '';
    document.cookie = `${name}=${encodeURIComponent(value)}; Max-Age=${COOKIE_MAX_AGE_SECONDS}; Path=/; SameSite=Lax${secure}`;
  } catch {
    // Ignore cookie errors in restricted contexts
  }
}

function saveToIndexedDB(deviceId) {
  try {
    if (typeof window === 'undefined' || !window.indexedDB || !deviceId) return;
    const req = window.indexedDB.open(IDB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(IDB_STORE)) {
        db.createObjectStore(IDB_STORE);
      }
    };
    req.onsuccess = () => {
      try {
        const db = req.result;
        const tx = db.transaction(IDB_STORE, 'readwrite');
        tx.objectStore(IDB_STORE).put(deviceId, STORAGE_KEY);
        tx.oncomplete = () => db.close();
      } catch {
        // Ignore transaction errors
      }
    };
  } catch {
    // IndexedDB unavailable (e.g. strict private mode)
  }
}

export function syncDeviceIdFromIndexedDB() {
  try {
    if (typeof window === 'undefined' || !window.indexedDB) return;
    const req = window.indexedDB.open(IDB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(IDB_STORE)) {
        db.createObjectStore(IDB_STORE);
      }
    };
    req.onsuccess = () => {
      try {
        const db = req.result;
        const tx = db.transaction(IDB_STORE, 'readonly');
        const getReq = tx.objectStore(IDB_STORE).get(STORAGE_KEY);
        getReq.onsuccess = () => {
          const idbVal = getReq.result;
          const lsVal = window.localStorage ? window.localStorage.getItem(STORAGE_KEY) : '';
          const ckVal = getCookie(STORAGE_KEY);
          if (idbVal && !lsVal && !ckVal) {
            try { window.localStorage?.setItem(STORAGE_KEY, idbVal); } catch {}
            setCookie(STORAGE_KEY, idbVal);
          } else if ((lsVal || ckVal) && !idbVal) {
            saveToIndexedDB(lsVal || ckVal);
          }
          db.close();
        };
      } catch {
        // Ignore
      }
    };
  } catch {
    // Ignore
  }
}

export function getOrCreateDeviceId() {
  if (typeof window === 'undefined') return 'dev_default';

  let id = '';
  try {
    id = window.localStorage ? (window.localStorage.getItem(STORAGE_KEY) || '') : '';
  } catch {
    id = '';
  }

  if (!id) {
    id = getCookie(STORAGE_KEY);
  }

  if (!id) {
    id = 'dev_' + Date.now().toString(36) + '_' + Math.random().toString(36).substring(2, 10);
  }

  // Persist across all 3 layers
  try {
    if (window.localStorage) window.localStorage.setItem(STORAGE_KEY, id);
  } catch {
    // Ignore storage quota / private mode errors
  }
  setCookie(STORAGE_KEY, id);
  saveToIndexedDB(id);

  return id;
}

export function getDeviceInfo() {
  if (typeof navigator === 'undefined') return 'Unknown';
  const ua = navigator.userAgent || '';
  if (ua.includes('Android')) return 'Android';
  if (/iPhone|iPad|iPod/i.test(ua)) return 'iOS';
  if (ua.includes('Windows')) return 'Windows';
  if (ua.includes('Macintosh') || ua.includes('Mac OS')) return 'Mac';
  return 'Browser';
}

function getWebGLRenderer() {
  try {
    if (typeof document === 'undefined') return '';
    const canvas = document.createElement('canvas');
    const gl = canvas.getContext('webgl') || canvas.getContext('experimental-webgl');
    if (!gl) return '';
    const debugInfo = gl.getExtension('WEBGL_debug_renderer_info');
    if (debugInfo) {
      return String(gl.getParameter(debugInfo.UNMASKED_RENDERER_WEBGL) || '');
    }
    return String(gl.getParameter(gl.RENDERER) || '');
  } catch {
    return '';
  }
}

function fnv1aHash(str, seed = 2166136261) {
  let hash = seed;
  for (let i = 0; i < str.length; i++) {
    hash ^= str.charCodeAt(i);
    hash = Math.imul(hash, 16777619);
  }
  return (hash >>> 0).toString(36);
}

/**
 * Generates a deterministic hardware/OS fingerprint that remains identical
 * across Chrome, Safari, PWA, Incognito, and cache clears on the same device.
 */
export function getDeviceFingerprint() {
  try {
    if (typeof window === 'undefined' || typeof navigator === 'undefined') return '';

    const os = getDeviceInfo();
    const screenDims = typeof window.screen !== 'undefined'
      ? [window.screen.width || 0, window.screen.height || 0].sort((a, b) => a - b).join('x')
      : '0x0';
    const dpr = Math.round((window.devicePixelRatio || 1) * 100);
    const cores = navigator.hardwareConcurrency || 0;
    const touchPoints = navigator.maxTouchPoints || 0;
    const tz = (() => {
      try {
        return Intl.DateTimeFormat().resolvedOptions().timeZone || '';
      } catch {
        return '';
      }
    })();
    const gpu = getWebGLRenderer();

    const raw = [os, screenDims, dpr, cores, touchPoints, tz, gpu].join('|');
    const h1 = fnv1aHash(raw, 2166136261);
    const h2 = fnv1aHash(raw.split('').reverse().join(''), 3735928559);
    return `fp_${h1}_${h2}`;
  } catch {
    return '';
  }
}

// Automatically sync IndexedDB backup on module load
syncDeviceIdFromIndexedDB();
