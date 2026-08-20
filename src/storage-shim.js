// Recreates the window.storage API (get/set/delete/list) that the app calls
// everywhere it needs to save data.
//
// window.storage itself is a Claude.ai ARTIFACT-ONLY API. It does not exist
// on a normal website. Without this shim, every save/load in the app would
// throw "window.storage is undefined" and nothing would ever persist.
//
// ============================================================================
// NOW BACKED BY MYSQL ON THE SERVER (was: this browser's localStorage)
// ============================================================================
// Case data used to live in localStorage, which is PER BROWSER, PER DEVICE —
// two teammates on two computers each had their own separate, disconnected
// set of cases. That is what this change fixes: get/set/delete/list now call
// /api/storage/* on the server, which stores the values in MySQL, so every
// user of the same server sees the same data.
//
// The original localStorage implementation is kept below, commented out, as
// the fallback record of what this did before.
//
// TWO THINGS DELIBERATELY STILL USE localStorage:
//
// 1. `file-blob:*` keys — the app caches uploaded file BYTES under these so
//    the in-page viewer can reopen a document without a round trip. Those are
//    multi-MB base64 strings; pushing them into MySQL would bloat the
//    database and every backup for no benefit, since the real files are
//    already saved to disk on the server (FILES_ROOT / the Documents tab).
//    They stay a per-browser cache, exactly as before.
//
// 2. Anything at all, if the server is unreachable — see the catch blocks.
//    A failed read returns null (the app treats that as "nothing saved yet")
//    rather than throwing and breaking the page.

// Keys with this prefix are large binary caches, not shared case data — see
// note 1 above. Everything else goes to the server.
const LOCAL_ONLY_PREFIX = 'file-blob:';

function isLocalOnly(key) {
  return String(key).startsWith(LOCAL_ONLY_PREFIX);
}

const PREFIX = 'ct-storage:';

function fullKey(key, shared) {
  return `${PREFIX}${shared ? 'shared' : 'personal'}:${key}`;
}

// ---- localStorage implementations, used for file-blob:* keys only ----

function localGet(key, shared) {
  try {
    const raw = localStorage.getItem(fullKey(key, shared));
    if (raw === null) return null;
    return { key, value: raw, shared };
  } catch (e) {
    console.error('storage.get failed', key, e);
    return null;
  }
}

function localSet(key, value, shared) {
  try {
    localStorage.setItem(fullKey(key, shared), value);
    return { key, value, shared };
  } catch (e) {
    // Most likely QuotaExceededError — localStorage is full.
    console.error('storage.set failed (possibly out of storage space)', key, e);
    return null;
  }
}

function localDelete(key, shared) {
  try {
    const existed = localStorage.getItem(fullKey(key, shared)) !== null;
    localStorage.removeItem(fullKey(key, shared));
    return { key, deleted: existed, shared };
  } catch (e) {
    console.error('storage.delete failed', key, e);
    return null;
  }
}

function localList(prefix, shared) {
  try {
    const scanPrefix = fullKey(prefix, shared);
    const stripLen = fullKey('', shared).length;
    const keys = [];
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (k && k.startsWith(scanPrefix)) keys.push(k.slice(stripLen));
    }
    return { keys, prefix, shared };
  } catch (e) {
    console.error('storage.list failed', prefix, e);
    return null;
  }
}

// ---- Server-backed implementation (MySQL) ----

window.storage = {
  async get(key, shared = false) {
    if (isLocalOnly(key)) return localGet(key, shared);
    // ORIGINAL localStorage version:
    // const raw = localStorage.getItem(fullKey(key, shared));
    // if (raw === null) return null;
    // return { key, value: raw, shared };
    try {
      const res = await fetch(`/api/storage/${encodeURIComponent(key)}?shared=${shared}`);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      // Server returns { value: null } when nothing is saved under this key,
      // which must read back as null so the app falls back to its defaults.
      if (data.value == null) return null;
      return { key, value: data.value, shared };
    } catch (e) {
      console.error('storage.get failed — is the server running?', key, e);
      return null;
    }
  },

  async set(key, value, shared = false) {
    if (isLocalOnly(key)) return localSet(key, value, shared);
    // ORIGINAL localStorage version:
    // localStorage.setItem(fullKey(key, shared), value);
    // return { key, value, shared };
    try {
      const res = await fetch(`/api/storage/${encodeURIComponent(key)}`, {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ value, shared }),
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      return { key, value, shared };
    } catch (e) {
      console.error('storage.set failed — is the server running?', key, e);
      return null;
    }
  },

  async delete(key, shared = false) {
    if (isLocalOnly(key)) return localDelete(key, shared);
    // ORIGINAL localStorage version:
    // const existed = localStorage.getItem(fullKey(key, shared)) !== null;
    // localStorage.removeItem(fullKey(key, shared));
    // return { key, deleted: existed, shared };
    try {
      const res = await fetch(`/api/storage/${encodeURIComponent(key)}?shared=${shared}`, { method: 'DELETE' });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      return { key, deleted: !!data.deleted, shared };
    } catch (e) {
      console.error('storage.delete failed — is the server running?', key, e);
      return null;
    }
  },

  async list(prefix = '', shared = false) {
    if (isLocalOnly(prefix)) return localList(prefix, shared);
    // ORIGINAL localStorage version: scanned localStorage keys by prefix —
    // see localList() above, still used for file-blob:* keys.
    try {
      const res = await fetch(`/api/storage/list?prefix=${encodeURIComponent(prefix)}&shared=${shared}`);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      return { keys: data.keys || [], prefix, shared };
    } catch (e) {
      console.error('storage.list failed — is the server running?', prefix, e);
      return null;
    }
  },
};
