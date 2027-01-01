import * as XLSX from 'xlsx';

const HF_DATASET_REPO = ''; // Isolated (No external account linked)
const HF_READ_URL = `https://huggingface.co/datasets/${HF_DATASET_REPO}/resolve/main/sales_data.json`;
const HF_INTEL_READ_URL = `https://huggingface.co/datasets/${HF_DATASET_REPO}/resolve/main/intel_payments.json`;
const HF_LEAD_SOURCES_READ_URL = `https://huggingface.co/datasets/${HF_DATASET_REPO}/resolve/main/lead_sources.json`;
const HF_COMMIT_URL = `https://huggingface.co/api/datasets/${HF_DATASET_REPO}/commit/main`;

function getHfToken() {
  return ''; // Isolated (No token/account)
}

let cachedCloudDb = null;

export function hashStr(s) {
  const bytes = new TextEncoder().encode(s);
  let h1 = 0x811c9dc5;
  let h2 = 0x01000193;
  for (let i = 0; i < bytes.length; i++) {
    h1 = Math.imul(h1 ^ bytes[i], 0x01000193) >>> 0;
    h2 = Math.imul(h2 ^ bytes[i], 0x811c9dc5) >>> 0;
  }
  return (h1.toString(16).padStart(8, '0') + h2.toString(16).padStart(8, '0')).slice(0, 12);
}

export function fmtNum(v) {
  const num = Number(v) || 0;
  const r = Math.round(num * 100) / 100;
  return Number.isInteger(r) ? String(Math.trunc(r)) : String(r);
}

export function arabicDigitsToEnglish(str) {
  if (!str) return '';
  return String(str).replace(/[٠-٩۰-۹]/g, (ch) => {
    const code = ch.charCodeAt(0);
    if (code >= 0x0660 && code <= 0x0669) return String(code - 0x0660);
    if (code >= 0x06f0 && code <= 0x06f9) return String(code - 0x06f0);
    return ch;
  });
}

export function cleanPhone(val) {
  if (val === null || val === undefined) return null;
  let s = arabicDigitsToEnglish(String(val).trim());
  if (!s || s.toLowerCase() === 'nan' || s.toLowerCase() === 'none' || s === '-') return null;
  if (s.endsWith('.0')) s = s.slice(0, -2);
  if (s.toLowerCase().includes('e+')) {
    const n = Number(s);
    if (!isNaN(n) && isFinite(n)) s = String(Math.round(n));
  }
  let digits = s.replace(/\D/g, '');
  if (!digits) return null;
  if (digits.startsWith('0020') && digits.length >= 14) {
    digits = '0' + digits.slice(4);
  } else if (digits.startsWith('00') && digits.length > 11) {
    digits = digits.slice(2);
  } else if (digits.startsWith('20') && digits.length === 12 && digits[2] === '1') {
    digits = '0' + digits.slice(2);
  } else if (digits.startsWith('20') && digits.length === 13 && digits.slice(2, 4) === '01') {
    digits = digits.slice(2);
  } else if (digits.startsWith('0201') && digits.length === 13) {
    digits = '0' + digits.slice(3);
  } else if (digits.length === 10 && ['10', '11', '12', '15'].some((p) => digits.startsWith(p))) {
    digits = '0' + digits;
  } else if (digits.length === 12 && digits.startsWith('001') && ['10', '11', '12', '15'].some((p) => digits.slice(2, 4) === p)) {
    digits = digits.slice(1);
  }
  if (digits.length === 11 && digits.startsWith('01')) {
    return digits;
  }
  return digits.length >= 9 ? digits : null;
}

function excelSerialToYmd(serial) {
  if (typeof serial !== 'number' || !isFinite(serial) || serial <= 20000 || serial >= 90000) {
    return null;
  }
  // Safe even in xlsx.mjs (where XLSX.SSF is not exported): Excel 1900 epoch starts at 1899-12-30 UTC
  if (XLSX?.SSF?.parse_date_code) {
    const p = XLSX.SSF.parse_date_code(serial);
    if (p && p.y && p.m && p.d) {
      return `${p.y}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}`;
    }
  }
  const wholeDays = Math.floor(serial + 1e-9);
  const utcMs = Date.UTC(1899, 11, 30) + wholeDays * 86400000;
  const d = new Date(utcMs);
  if (isNaN(d.getTime())) return null;
  return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}-${String(d.getUTCDate()).padStart(2, '0')}`;
}

export function parseUnifiedDate(val) {
  if (val === null || val === undefined) return null;
  if (typeof val === 'number' && val > 20000 && val < 90000) {
    const ymd = excelSerialToYmd(val);
    if (ymd) return ymd;
  }
  if (val instanceof Date && !isNaN(val.getTime())) {
    const safeDate = new Date(val.getTime() + 12 * 3600 * 1000);
    const yyyy = safeDate.getUTCFullYear();
    const mm = String(safeDate.getUTCMonth() + 1).padStart(2, '0');
    const dd = String(safeDate.getUTCDate()).padStart(2, '0');
    return `${yyyy}-${mm}-${dd}`;
  }
  let s = String(val).trim();
  if (!s || s.toLowerCase() === 'nan' || s.toLowerCase() === 'none') return null;
  if (/^\d{5}(\.\d+)?$/.test(s)) {
    const num = parseFloat(s);
    const ymd = excelSerialToYmd(num);
    if (ymd) return ymd;
  }
  const token = s.split(/\s+/)[0];
  // YYYY-MM-DD or YYYY/MM/DD
  let m = token.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (m) {
    return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  }
  // DD-MM-YYYY or DD/MM/YYYY
  m = token.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (m) {
    const d1 = parseInt(m[1], 10);
    const d2 = parseInt(m[2], 10);
    if (d1 > 12) {
      return `${m[3]}-${String(d2).padStart(2, '0')}-${String(d1).padStart(2, '0')}`;
    }
    // In Egypt / Fawry & Vodafone exports, DD-MM-YYYY is standard
    return `${m[3]}-${String(d2).padStart(2, '0')}-${String(d1).padStart(2, '0')}`;
  }
  const parsed = new Date(s);
  if (!isNaN(parsed.getTime())) {
    const yyyy = parsed.getFullYear();
    const mm = String(parsed.getMonth() + 1).padStart(2, '0');
    const dd = String(parsed.getDate()).padStart(2, '0');
    return `${yyyy}-${mm}-${dd}`;
  }
  return null;
}

function unpackIntelPayments(intelObj) {
  if (!intelObj) return null;
  if (Array.isArray(intelObj)) return intelObj;
  const d = intelObj.d || [];
  const rows = intelObj.r || [];
  const out = new Array(rows.length);
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const stPh = r[0] || '';
    const parPh = r[1] || stPh;
    const sec = d[r[2]] ?? '';
    const pkg = d[r[3]] ?? '';
    const sbj = d[r[4]] ?? '';
    const amt = r[5] || 0;
    const dt = d[r[6]] ?? '';
    const meth = r[7] === 1 ? 'Fawry' : 'VC';
    const req = r[8] === 1 ? 'UPGRADE' : 'COMPLETED';
    out[i] = [stPh, parPh, sec, pkg, sbj, amt, dt, meth, req];
  }
  return out;
}

function packIntelPayments(rows, metaInfo) {
  const strs = [];
  const strMap = new Map();
  const sid = (s) => {
    const key = String(s || '');
    if (strMap.has(key)) return strMap.get(key);
    const idx = strs.length;
    strs.push(key);
    strMap.set(key, idx);
    return idx;
  };
  const packed = new Array(rows.length);
  for (let i = 0; i < rows.length; i++) {
    const [stPh, parPh, sec, pkg, sbj, amt, dt, meth, req] = rows[i];
    const cPar = parPh === stPh ? '' : parPh || '';
    const cMeth = meth === 'Fawry' || meth === 'F' ? 1 : 0;
    const cReq = req === 'UPGRADE' || req === 'U' ? 1 : 0;
    const vAmt = Number.isInteger(amt) ? amt : Math.round((Number(amt) || 0) * 100) / 100;
    packed[i] = [stPh || '', cPar, sid(sec), sid(pkg), sid(sbj), vAmt, sid(dt), cMeth, cReq];
  }
  return { d: strs, r: packed, meta: metaInfo || {} };
}

const IDB_NAME = 'elkheta_sales_isolated_db';
const IDB_STORE = 'kv';
const SUPABASE_CONFIG_KEY = 'elkheta_supabase_config';

export function getSupabaseConfig() {
  const envUrl = (typeof import.meta !== 'undefined' && import.meta.env?.VITE_SUPABASE_URL) || '';
  const envKey = (typeof import.meta !== 'undefined' && import.meta.env?.VITE_SUPABASE_ANON_KEY) || '';
  const envBucket = (typeof import.meta !== 'undefined' && import.meta.env?.VITE_SUPABASE_BUCKET) || 'elkheta-sales-db';
  try {
    if (typeof localStorage !== 'undefined') {
      const raw = localStorage.getItem(SUPABASE_CONFIG_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && parsed.url && parsed.anonKey) {
          return {
            url: String(parsed.url).trim().replace(/\/+$/, ''),
            anonKey: String(parsed.anonKey).trim(),
            bucket: String(parsed.bucket || envBucket || 'elkheta-sales-db').trim(),
            source: 'localStorage'
          };
        }
      }
    }
  } catch (_) {
    // ignore storage errors
  }
  if (envUrl && envKey) {
    return {
      url: String(envUrl).trim().replace(/\/+$/, ''),
      anonKey: String(envKey).trim(),
      bucket: String(envBucket || 'elkheta-sales-db').trim(),
      source: 'env'
    };
  }
  return { url: '', anonKey: '', bucket: 'elkheta-sales-db', source: 'none' };
}

export function saveSupabaseConfig({ url = '', anonKey = '', bucket = 'elkheta-sales-db' }) {
  const cleanUrl = String(url || '').trim().replace(/\/+$/, '');
  const cleanKey = String(anonKey || '').trim();
  const cleanBucket = String(bucket || 'elkheta-sales-db').trim() || 'elkheta-sales-db';
  if (typeof localStorage !== 'undefined') {
    if (!cleanUrl || !cleanKey) {
      localStorage.removeItem(SUPABASE_CONFIG_KEY);
    } else {
      localStorage.setItem(
        SUPABASE_CONFIG_KEY,
        JSON.stringify({ url: cleanUrl, anonKey: cleanKey, bucket: cleanBucket })
      );
    }
  }
  cachedCloudDb = null;
  return getSupabaseConfig();
}

export function getStorageStatus() {
  const sb = getSupabaseConfig();
  if (sb.url && sb.anonKey) {
    return { mode: 'supabase', configured: true, url: sb.url, bucket: sb.bucket, source: sb.source };
  }
  if (HF_DATASET_REPO) {
    return { mode: 'huggingface', configured: true, repo: HF_DATASET_REPO };
  }
  return { mode: 'local', configured: false, url: '', bucket: sb.bucket };
}

async function supabaseDownloadJson(cfg, filename, ts) {
  if (!cfg?.url || !cfg?.anonKey || !cfg?.bucket) return null;
  const endpoint = `${cfg.url}/storage/v1/object/${encodeURIComponent(cfg.bucket)}/${filename}?t=${ts}`;
  try {
    const res = await fetch(endpoint, {
      cache: 'no-store',
      headers: {
        apikey: cfg.anonKey,
        Authorization: `Bearer ${cfg.anonKey}`
      }
    });
    if (!res.ok) return null;
    const ct = (res.headers.get('content-type') || '').toLowerCase();
    if (ct.includes('text/html')) return null;
    return await res.json();
  } catch (_) {
    return null;
  }
}

async function supabaseUploadJson(cfg, filename, dataObj) {
  const endpoint = `${cfg.url}/storage/v1/object/${encodeURIComponent(cfg.bucket)}/${filename}`;
  const res = await fetch(endpoint, {
    method: 'POST',
    headers: {
      apikey: cfg.anonKey,
      Authorization: `Bearer ${cfg.anonKey}`,
      'Content-Type': 'application/json',
      'x-upsert': 'true'
    },
    body: JSON.stringify(dataObj)
  });
  if (!res.ok) {
    const errText = await res.text().catch(() => res.statusText);
    throw new Error(`فشل الحفظ على Supabase (${filename}): ${errText}`);
  }
  return true;
}

export async function testSupabaseConnection({ url, anonKey, bucket = 'elkheta-sales-db' }) {
  const cleanUrl = String(url || '').trim().replace(/\/+$/, '');
  const cleanKey = String(anonKey || '').trim();
  const cleanBucket = String(bucket || 'elkheta-sales-db').trim() || 'elkheta-sales-db';
  if (!cleanUrl || !cleanKey) {
    throw new Error('يرجى إدخال رابط المشروع (Supabase URL) والمفتاح (Anon Key).');
  }
  const res = await fetch(`${cleanUrl}/storage/v1/object/list/${encodeURIComponent(cleanBucket)}`, {
    method: 'POST',
    headers: {
      apikey: cleanKey,
      Authorization: `Bearer ${cleanKey}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({ prefix: '', limit: 10 })
  });
  if (!res.ok) {
    const txt = await res.text().catch(() => res.statusText);
    throw new Error(`تعذر الوصول للـ Bucket "${cleanBucket}": ${txt}`);
  }
  const files = await res.json();
  return { ok: true, filesCount: Array.isArray(files) ? files.length : 0 };
}

function openLocalIdb() {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') return reject(new Error('IndexedDB unavailable'));
    const req = indexedDB.open(IDB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(IDB_STORE)) {
        db.createObjectStore(IDB_STORE);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function idbGet(key) {
  try {
    const db = await openLocalIdb();
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, 'readonly');
      const req = tx.objectStore(IDB_STORE).get(key);
      req.onsuccess = () => resolve(req.result ?? null);
      req.onerror = () => reject(req.error);
    });
  } catch (_) {
    return null;
  }
}

async function idbSet(key, value) {
  try {
    const db = await openLocalIdb();
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.objectStore(IDB_STORE).put(value, key);
      tx.oncomplete = () => resolve(true);
      tx.onerror = () => reject(tx.error);
    });
  } catch (_) {
    return false;
  }
}

async function safeFetchJson(url) {
  try {
    const res = await fetch(url, { cache: 'no-store' });
    if (!res.ok) return null;
    const ct = (res.headers.get('content-type') || '').toLowerCase();
    if (ct.includes('text/html')) return null;
    return await res.json();
  } catch (_) {
    return null;
  }
}

function createEmptyIsolatedDb() {
  return {
    leads_total: 0,
    emp_list: [],
    emp_counts: {},
    emp_names: {
      'EMP-mw9ajqvk-99fc5a': 'Hagar Sabra',
      'EMP-mw9ahp8y-99c577': 'Laila Shaban'
    },
    phone_to_idx: {},
    parent_map: {},
    intel_payments: [],
    lead_sources: null,
    teams: [],
    meta: {}
  };
}

async function fetchIntelPaymentsWithFallback(ts, sbCfg) {
  if (sbCfg?.url && sbCfg?.anonKey) {
    const remoteSb = await supabaseDownloadJson(sbCfg, 'intel_payments.json', ts);
    if (remoteSb) {
      idbSet('intel_payments', remoteSb);
      return remoteSb;
    }
  }
  if (HF_DATASET_REPO) {
    const remote = await safeFetchJson(`${HF_INTEL_READ_URL}?t=${ts}`);
    if (remote) return remote;
  } else {
    const localIdb = await idbGet('intel_payments');
    if (localIdb) return localIdb;
  }
  return await safeFetchJson(`./intel_payments.json?t=${ts}`);
}

async function fetchLeadSourcesWithFallback(ts, sbCfg) {
  if (sbCfg?.url && sbCfg?.anonKey) {
    const remoteSb = await supabaseDownloadJson(sbCfg, 'lead_sources.json', ts);
    if (remoteSb) {
      idbSet('lead_sources', remoteSb);
      return remoteSb;
    }
  }
  if (HF_DATASET_REPO) {
    const remote = await safeFetchJson(`${HF_LEAD_SOURCES_READ_URL}?t=${ts}`);
    if (remote) return remote;
  } else {
    const localIdb = await idbGet('lead_sources');
    if (localIdb) return localIdb;
  }
  return await safeFetchJson(`./lead_sources.json?t=${ts}`);
}

export async function loadCloudDb(forceRefresh = false) {
  if (cachedCloudDb && !forceRefresh) {
    return cachedCloudDb;
  }
  const ts = Date.now();
  const sbCfg = getSupabaseConfig();
  const useSupabase = Boolean(sbCfg.url && sbCfg.anonKey);
  let mainDb = null;
  const intelPromise = fetchIntelPaymentsWithFallback(ts, sbCfg);
  const leadSourcesPromise = fetchLeadSourcesWithFallback(ts, sbCfg);

  if (useSupabase) {
    mainDb = await supabaseDownloadJson(sbCfg, 'sales_data.json', ts);
    if (mainDb) {
      idbSet('sales_data', mainDb);
    }
  }
  if (!mainDb && HF_DATASET_REPO) {
    mainDb = await safeFetchJson(`${HF_READ_URL}?t=${ts}`);
  }
  if (!mainDb) {
    mainDb = await idbGet('sales_data');
  }
  if (!mainDb) {
    mainDb = await safeFetchJson(`./sales_data.json?t=${ts}`);
  }
  if (!mainDb) {
    if (useSupabase || !HF_DATASET_REPO) {
      mainDb = createEmptyIsolatedDb();
    } else {
      throw new Error('تعذر تحميل قاعدة البيانات السحابية.');
    }
  }

  const [intelObj, leadSourcesObj] = await Promise.all([intelPromise, leadSourcesPromise]);
  if (intelObj) {
    const unpacked = unpackIntelPayments(intelObj);
    if (unpacked && unpacked.length > 0) {
      mainDb.intel_payments = unpacked;
      if (!mainDb.meta) mainDb.meta = {};
      if (intelObj.meta) {
        mainDb.meta.intel_payment_file = intelObj.meta;
      }
    }
  }
  if (leadSourcesObj) {
    mainDb.lead_sources = leadSourcesObj;
  }

  if (!mainDb.emp_names) mainDb.emp_names = {};
  if (!mainDb.emp_names['EMP-mw9ajqvk-99fc5a']) mainDb.emp_names['EMP-mw9ajqvk-99fc5a'] = 'Hagar Sabra';
  if (!mainDb.emp_names['EMP-mw9ahp8y-99c577']) mainDb.emp_names['EMP-mw9ahp8y-99c577'] = 'Laila Shaban';

  const cloudCustomNames =
    mainDb.custom_emp_names && typeof mainDb.custom_emp_names === 'object' ? mainDb.custom_emp_names : null;
  if (cloudCustomNames) {
    try {
      localStorage.setItem('elkheta_custom_emp_names', JSON.stringify(cloudCustomNames));
    } catch (_) {
      // ignore storage errors
    }
    mainDb.custom_emp_names = { ...cloudCustomNames };
    Object.entries(cloudCustomNames).forEach(([id, nm]) => {
      const clean = String(nm || '').trim();
      if (id && clean) mainDb.emp_names[id] = clean;
    });
  } else {
    const localCustomNames = getStoredCustomAgentNames(mainDb);
    if (Object.keys(localCustomNames).length > 0) {
      mainDb.custom_emp_names = { ...localCustomNames };
      Object.entries(localCustomNames).forEach(([id, nm]) => {
        const clean = String(nm || '').trim();
        if (id && clean) mainDb.emp_names[id] = clean;
      });
    } else {
      mainDb.custom_emp_names = {};
    }
  }

  if (mainDb.target_config && typeof mainDb.target_config === 'object') {
    try {
      localStorage.setItem('elkheta_target_config', JSON.stringify(mainDb.target_config));
    } catch (_) {
      // ignore storage errors
    }
  }

  cachedCloudDb = mainDb;
  return cachedCloudDb;
}

function uint8ToBase64(bytes) {
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const sub = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode.apply(null, sub);
  }
  return btoa(binary);
}

export async function saveCloudDb(db, summary = 'Update sales_data.json from web app', options = {}) {
  const { skipIntelAndSources = false } = options || {};
  cachedCloudDb = db;
  const mainCopy = { ...db };
  const intelRows = !skipIntelAndSources && Array.isArray(mainCopy.intel_payments) ? mainCopy.intel_payments : null;
  const leadSourcesObj = !skipIntelAndSources ? mainCopy.lead_sources || null : null;
  delete mainCopy.intel_payments;
  delete mainCopy.lead_sources;
  // Remove legacy separate sheets so database stays lean and unified
  delete mainCopy.fawry;
  delete mainCopy.voda;
  delete mainCopy.payment_map;
  if (mainCopy.meta) {
    mainCopy.meta = { ...mainCopy.meta };
    delete mainCopy.meta.fawry_file;
    delete mainCopy.meta.voda_file;
    delete mainCopy.meta.payment_file;
  }

  // Always cache locally in IndexedDB for instant loads
  let lsClean = null;
  if (leadSourcesObj && leadSourcesObj._updatedInBrowser) {
    lsClean = { ...leadSourcesObj };
    delete lsClean._updatedInBrowser;
    delete lsClean._unpacked;
    await idbSet('lead_sources', lsClean);
  }
  let packedIntel = null;
  if (intelRows) {
    packedIntel = packIntelPayments(intelRows, mainCopy.meta?.intel_payment_file);
    await idbSet('intel_payments', packedIntel);
  }
  await idbSet('sales_data', mainCopy);

  // 1. Supabase Storage Cloud Sync (Primary Cloud Mode)
  const sbCfg = getSupabaseConfig();
  if (sbCfg.url && sbCfg.anonKey) {
    const uploads = [supabaseUploadJson(sbCfg, 'sales_data.json', mainCopy)];
    if (packedIntel) {
      uploads.push(supabaseUploadJson(sbCfg, 'intel_payments.json', packedIntel));
    }
    if (lsClean) {
      uploads.push(supabaseUploadJson(sbCfg, 'lead_sources.json', lsClean));
    }
    await Promise.all(uploads);
    return { ok: true, mode: 'supabase' };
  }

  // 2. Local-only fallback when no cloud credentials configured
  if (!HF_DATASET_REPO || !getHfToken()) {
    return { ok: true, local: true };
  }

  if (leadSourcesObj && leadSourcesObj._updatedInBrowser) {
    const lsClean = { ...leadSourcesObj };
    delete lsClean._updatedInBrowser;
    delete lsClean._unpacked;
    const lsBytes = new TextEncoder().encode(JSON.stringify(lsClean));
    const lsB64 = uint8ToBase64(lsBytes);
    const lLine1 = JSON.stringify({ key: 'header', value: { summary: `${summary} (lead_sources.json)` } });
    const lLine2 = JSON.stringify({
      key: 'file',
      value: { content: lsB64, path: 'lead_sources.json', encoding: 'base64' }
    });
    await fetch(HF_COMMIT_URL, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${getHfToken()}`,
        'Content-Type': 'application/x-ndjson'
      },
      body: `${lLine1}\n${lLine2}`
    }).catch(() => {});
  }

  if (intelRows) {
    const packedIntel = packIntelPayments(intelRows, mainCopy.meta?.intel_payment_file);
    const intelBytes = new TextEncoder().encode(JSON.stringify(packedIntel));
    const intelB64 = uint8ToBase64(intelBytes);
    const iLine1 = JSON.stringify({ key: 'header', value: { summary: `${summary} (intel_payments.json)` } });
    const iLine2 = JSON.stringify({
      key: 'file',
      value: { content: intelB64, path: 'intel_payments.json', encoding: 'base64' }
    });
    const iResp = await fetch(HF_COMMIT_URL, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${getHfToken()}`,
        'Content-Type': 'application/x-ndjson'
      },
      body: `${iLine1}\n${iLine2}`
    });
    if (!iResp.ok) {
      const errText = await iResp.text();
      throw new Error(`فشل حفظ شيت Payment على السحابة: ${errText}`);
    }
  }

  const jsonStr = JSON.stringify(mainCopy);
  const bytes = new TextEncoder().encode(jsonStr);
  const b64 = uint8ToBase64(bytes);

  const line1 = JSON.stringify({ key: 'header', value: { summary } });
  const line2 = JSON.stringify({
    key: 'file',
    value: { content: b64, path: 'sales_data.json', encoding: 'base64' }
  });

  const resp = await fetch(HF_COMMIT_URL, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${getHfToken()}`,
      'Content-Type': 'application/x-ndjson'
    },
    body: `${line1}\n${line2}`
  });

  if (!resp.ok) {
    const errText = await resp.text();
    throw new Error(`فشل حفظ التعديلات على السحابة: ${errText}`);
  }
  return await resp.json();
}

const ARABIC_MONTH_NAMES = {
  '01': 'يناير',
  '02': 'فبراير',
  '03': 'مارس',
  '04': 'أبريل',
  '05': 'مايو',
  '06': 'يونيو',
  '07': 'يوليو',
  '08': 'أغسطس',
  '09': 'سبتمبر',
  '10': 'أكتوبر',
  '11': 'نوفمبر',
  '12': 'ديسمبر'
};

function getTodayYmdLocal() {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function getCurrentBusinessCycle(refDate = new Date()) {
  const yNum = refDate.getFullYear();
  const mNum = refDate.getMonth() + 1;
  const dNum = refDate.getDate();
  const startY = dNum >= 21 ? yNum : mNum === 1 ? yNum - 1 : yNum;
  const startM = dNum >= 21 ? mNum : mNum === 1 ? 12 : mNum - 1;
  const endY = dNum >= 21 ? (mNum === 12 ? yNum + 1 : yNum) : yNum;
  const endM = dNum >= 21 ? (mNum === 12 ? 1 : mNum + 1) : mNum;
  const sM = String(startM).padStart(2, '0');
  const eM = String(endM).padStart(2, '0');
  const mName = ARABIC_MONTH_NAMES[eM] || eM;
  return {
    ym: `${endY}-${eM}`,
    endM,
    startDate: `${startY}-${sM}-21`,
    endDate: `${endY}-${eM}-20`,
    label: `شهر ${endM} (${mName} • 21/${sM} ➔ 20/${eM})`,
    shortLabel: `شهر ${endM} (21/${sM} - 20/${eM})`
  };
}

function getLastDayOfMonth(ym) {
  const [yStr, mStr] = String(ym).split('-');
  const y = parseInt(yStr, 10);
  const m = parseInt(mStr, 10);
  if (!y || !m) return `${ym}-31`;
  const lastDay = new Date(Date.UTC(y, m, 0)).getUTCDate();
  return `${ym}-${String(lastDay).padStart(2, '0')}`;
}

function buildSubscribedStudentPhonesSet(intelPayments, startDate = '', endDate = '') {
  const subscribedStudentPhones = new Set();
  for (let i = 0; i < intelPayments.length; i++) {
    const [stPh, , , pkg, , , dt, , reqT] = intelPayments[i];
    if (reqT === 'REFUNDED' || String(pkg || '').toUpperCase().includes('REFUND')) continue;
    if (startDate && (!dt || dt < startDate)) continue;
    if (endDate && (!dt || dt > endDate)) continue;
    if (stPh) subscribedStudentPhones.add(stPh);
  }
  return subscribedStudentPhones;
}

function createUniqueParentResolver(parentMap, empList, subscribedStudentPhones) {
  return function resolveUniqueCrmParent(candPhone) {
    if (!candPhone || !parentMap[candPhone]) return null;
    const leads = parentMap[candPhone]; // array of [empIdx, studentPhone]
    if (!leads || leads.length === 0) return null;
    for (let j = 0; j < leads.length; j++) {
      const sp = leads[j][1];
      if (sp && subscribedStudentPhones.has(sp)) {
        return null;
      }
    }
    const uniqueEmpIndices = Array.from(new Set(leads.map(([eidx]) => eidx)));
    if (uniqueEmpIndices.length !== 1) return null;
    return empList[uniqueEmpIndices[0]] || null;
  };
}

function resolveIntelRowAgent(
  stPh,
  parPh,
  meth,
  phoneToIdx,
  empList,
  subscribedStudentPhones,
  resolveUniqueCrmParent
) {
  // 1. Direct Student Phone (Col 1 in Payment.xlsx) matched in Leads
  if (stPh && phoneToIdx[stPh] !== undefined) {
    return {
      empId: empList[phoneToIdx[stPh]],
      matchCategory: 'direct',
      matchedPhone: stPh
    };
  }
  // 2. Payment / Parent Phone (Col 2 in Payment.xlsx) matched in Leads (if not already a subscribed student phone)
  if (parPh && parPh !== stPh && phoneToIdx[parPh] !== undefined && !subscribedStudentPhones.has(parPh)) {
    return {
      empId: empList[phoneToIdx[parPh]],
      matchCategory: meth === 'Fawry' ? 'payment' : 'parent',
      matchedPhone: parPh
    };
  }
  // 3. Unique CRM Parent Phone in parent_map
  const pEmp1 = stPh ? resolveUniqueCrmParent(stPh) : null;
  if (pEmp1) {
    return {
      empId: pEmp1,
      matchCategory: 'parent',
      matchedPhone: stPh
    };
  }
  const pEmp2 = parPh && parPh !== stPh ? resolveUniqueCrmParent(parPh) : null;
  if (pEmp2) {
    return {
      empId: pEmp2,
      matchCategory: 'parent',
      matchedPhone: parPh
    };
  }
  return { empId: null, matchCategory: null, matchedPhone: null };
}

function getBusinessCycleKey(dt) {
  if (!dt || dt.length < 10) return '';
  const yNum = parseInt(dt.slice(0, 4), 10);
  const mNum = parseInt(dt.slice(5, 7), 10);
  const dNum = parseInt(dt.slice(8, 10), 10);
  if (isNaN(yNum) || isNaN(mNum) || isNaN(dNum)) return '';
  const endY = dNum >= 21 ? (mNum === 12 ? yNum + 1 : yNum) : yNum;
  const endM = dNum >= 21 ? (mNum === 12 ? 1 : mNum + 1) : mNum;
  return `${endY}-${String(endM).padStart(2, '0')}`;
}

function buildStudentFirstPaymentMap(intelPayments) {
  const firstMap = new Map();
  for (let i = 0; i < intelPayments.length; i++) {
    const [stPh, parPh, , pkg, , , dt, , reqT] = intelPayments[i];
    if (reqT === 'REFUNDED' || String(pkg || '').toUpperCase().includes('REFUND')) continue;
    const studentKey = stPh || parPh || '';
    if (!studentKey) continue;
    const cyc = getBusinessCycleKey(dt);
    const prev = firstMap.get(studentKey);
    if (!prev) {
      firstMap.set(studentKey, {
        firstDate: dt || '',
        firstCycle: cyc,
        totalOrdersAllTime: 1
      });
    } else {
      prev.totalOrdersAllTime += 1;
      if (dt && (!prev.firstDate || dt < prev.firstDate)) {
        prev.firstDate = dt;
        prev.firstCycle = cyc;
      }
    }
  }
  return firstMap;
}

function classifyStudentPaymentType(studentKey, dt, startDate, firstMap) {
  const info = studentKey ? firstMap.get(studentKey) : null;
  const firstEverDate = info?.firstDate || dt || '';
  if (startDate) {
    // 100% consistent with LeadSourcesPage: any payment strictly before period startDate => Renewal
    const isRenewal = Boolean(firstEverDate && firstEverDate < startDate);
    return {
      studentType: isRenewal ? 'renewal' : 'new',
      firstEverDate: firstEverDate || '-'
    };
  }
  // In All Time mode: first business cycle (21st-20th) => New, any later business cycle => Renewal
  const txCycle = getBusinessCycleKey(dt);
  const isRenewal = Boolean(info?.firstCycle && txCycle && txCycle > info.firstCycle);
  return {
    studentType: isRenewal ? 'renewal' : 'new',
    firstEverDate: firstEverDate || '-'
  };
}

export function computePerformanceFromCloudDb(
  db,
  startDate = '',
  endDate = '',
  studentTypeFilter = 'all',
  egpPerPointInput = 250
) {
  const egpPerPoint = Number(egpPerPointInput) > 0 ? Number(egpPerPointInput) : 250;
  const normalizedStudentFilter =
    studentTypeFilter === 'new' || studentTypeFilter === 'renewal' ? studentTypeFilter : 'all';
  const intelPayments = Array.isArray(db?.intel_payments) ? db.intel_payments : [];
  const empList = db?.emp_list || [];
  const empCounts = db?.emp_counts || {};
  const empNames = db?.emp_names || {};
  const empDirectory = db?.emp_directory && typeof db.emp_directory === 'object' ? db.emp_directory : {};
  const hasEmpDirectory = Object.keys(empDirectory).length > 0;
  const phoneToIdx = db?.phone_to_idx || {};
  const parentMap = db?.parent_map || {};

  // Precompute each student's first-ever payment date & cycle across the entire payment history
  const studentFirstMap = buildStudentFirstPaymentMap(intelPayments);

  // Overall DB stats from Unified Payment.xlsx (intel_payments)
  let fawryMin = null;
  let fawryMax = null;
  let fawryRawTotal = 0;
  let fawryTotalCount = 0;

  let vodaMin = null;
  let vodaMax = null;
  let vodaRawTotal = 0;
  let vodaTotalCount = 0;

  const monthStatsMap = {};

  for (let i = 0; i < intelPayments.length; i++) {
    const [, , , pkg, , amt, dt, meth, reqT] = intelPayments[i];
    if (reqT === 'REFUNDED' || String(pkg || '').toUpperCase().includes('REFUND')) continue;
    const val = Number(amt) || 0;
    const isFawry = meth === 'Fawry';
    if (isFawry) {
      fawryTotalCount += 1;
      fawryRawTotal += val;
      if (dt) {
        if (!fawryMin || dt < fawryMin) fawryMin = dt;
        if (!fawryMax || dt > fawryMax) fawryMax = dt;
      }
    } else {
      vodaTotalCount += 1;
      vodaRawTotal += val;
      if (dt) {
        if (!vodaMin || dt < vodaMin) vodaMin = dt;
        if (!vodaMax || dt > vodaMax) vodaMax = dt;
      }
    }
    if (dt && dt.length >= 10) {
      const yNum = parseInt(dt.slice(0, 4), 10);
      const mNum = parseInt(dt.slice(5, 7), 10);
      const dNum = parseInt(dt.slice(8, 10), 10);
      if (!isNaN(yNum) && !isNaN(mNum) && !isNaN(dNum)) {
        const startY = dNum >= 21 ? yNum : mNum === 1 ? yNum - 1 : yNum;
        const startM = dNum >= 21 ? mNum : mNum === 1 ? 12 : mNum - 1;
        const endY = dNum >= 21 ? (mNum === 12 ? yNum + 1 : yNum) : yNum;
        const endM = dNum >= 21 ? (mNum === 12 ? 1 : mNum + 1) : mNum;
        const startStr = `${startY}-${String(startM).padStart(2, '0')}-21`;
        const endStr = `${endY}-${String(endM).padStart(2, '0')}-20`;
        const cycKey = `${endY}-${String(endM).padStart(2, '0')}`;
        if (!monthStatsMap[cycKey]) {
          monthStatsMap[cycKey] = {
            count: 0,
            revenue: 0,
            minDate: dt,
            maxDate: dt,
            startDate: startStr,
            endDate: endStr,
            startM,
            endM,
            endY
          };
        }
        monthStatsMap[cycKey].count += 1;
        monthStatsMap[cycKey].revenue += val;
        if (dt < monthStatsMap[cycKey].minDate) monthStatsMap[cycKey].minDate = dt;
        if (dt > monthStatsMap[cycKey].maxDate) monthStatsMap[cycKey].maxDate = dt;
      }
    }
  }

  const todayYmd = getTodayYmdLocal();
  const currentCycleInfo = getCurrentBusinessCycle();
  if (!monthStatsMap[currentCycleInfo.ym]) {
    monthStatsMap[currentCycleInfo.ym] = {
      count: 0,
      revenue: 0,
      minDate: null,
      maxDate: null,
      startDate: currentCycleInfo.startDate,
      endDate: currentCycleInfo.endDate,
      startM: parseInt(currentCycleInfo.startDate.slice(5, 7), 10),
      endM: currentCycleInfo.endM,
      endY: parseInt(currentCycleInfo.endDate.slice(0, 4), 10)
    };
  }

  const available_months = Object.keys(monthStatsMap)
    .sort()
    .reverse()
    .map((ym) => {
      const info = monthStatsMap[ym];
      const sM = String(info.startM).padStart(2, '0');
      const eM = String(info.endM).padStart(2, '0');
      const mName = ARABIC_MONTH_NAMES[eM] || eM;
      const isCurrentCycle = ym === currentCycleInfo.ym;
      const isCompletedCycle = info.endDate < todayYmd;
      return {
        ym,
        label: `شهر ${info.endM} (${mName} • 21/${sM} ➔ 20/${eM})`,
        shortLabel: `شهر ${info.endM} (21/${sM} - 20/${eM})`,
        count: info.count,
        revenue: Math.round(info.revenue * 100) / 100,
        startDate: info.startDate,
        endDate: info.endDate,
        actualMinDate: info.minDate,
        actualMaxDate: info.maxDate,
        isCurrentCycle,
        isCompletedCycle,
        hasData: info.count > 0
      };
    });

  const minCandidates = [fawryMin, vodaMin].filter(Boolean);
  const maxCandidates = [fawryMax, vodaMax].filter(Boolean);

  const db_summary = {
    leads_count: db?.leads_total || 0,
    payment_total_count: fawryTotalCount + vodaTotalCount,
    payment_raw_total: Math.round((fawryRawTotal + vodaRawTotal) * 100) / 100,
    fawry_count: fawryTotalCount,
    fawry_min_date: fawryMin,
    fawry_max_date: fawryMax,
    fawry_raw_total: Math.round(fawryRawTotal * 100) / 100,
    voda_count: vodaTotalCount,
    voda_min_date: vodaMin,
    voda_max_date: vodaMax,
    voda_raw_total: Math.round(vodaRawTotal * 100) / 100,
    payment_count: fawryTotalCount + vodaTotalCount,
    min_date: minCandidates.length ? minCandidates.sort()[0] : null,
    max_date: maxCandidates.length ? maxCandidates.sort().reverse()[0] : null,
    available_months,
    has_emp_directory: hasEmpDirectory,
    meta: db?.meta || {}
  };

  if (!db?.leads_total || empList.length === 0) {
    return {
      status: 'success',
      data: [],
      db_summary,
      period_summary: {
        student_type_filter: normalizedStudentFilter,
        fawry_raw_revenue: 0,
        voda_raw_revenue: 0,
        total_raw_revenue: 0,
        fawry_raw_orders: 0,
        voda_raw_orders: 0,
        total_raw_orders: 0,
        matched_fawry_revenue: 0,
        matched_voda_revenue: 0,
        matched_total_revenue: 0,
        matched_fawry_orders: 0,
        matched_voda_orders: 0,
        matched_total_orders: 0,
        all_matched_new_students: 0,
        all_matched_renewal_students: 0,
        all_matched_total_students: 0,
        all_matched_new_orders: 0,
        all_matched_renewal_orders: 0,
        all_matched_total_orders: 0,
        all_matched_new_revenue: 0,
        all_matched_renewal_revenue: 0,
        all_matched_total_revenue: 0,
        top_new_agent: null,
        top_renewal_agent: null
      }
    };
  }

  const fawryOrdersByEmp = {};
  const fawryRevByEmp = {};
  const fawryDirectOrdersByEmp = {};
  const fawryDirectRevByEmp = {};
  const fawryPaymentOrdersByEmp = {};
  const fawryPaymentRevByEmp = {};
  const fawryParentOrdersByEmp = {};
  const fawryParentRevByEmp = {};

  const vodaOrdersByEmp = {};
  const vodaRevByEmp = {};
  const vodaDirectOrdersByEmp = {};
  const vodaDirectRevByEmp = {};
  const vodaParentOrdersByEmp = {};
  const vodaParentRevByEmp = {};

  // Per-agent New vs Renewal & Package Mix breakdown (for Target Pacing root-cause diagnostics)
  const newStudentsByEmp = {};
  const renewalStudentsByEmp = {};
  const totalStudentsByEmp = {};
  const newOrdersByEmp = {};
  const newRevByEmp = {};
  const renewalOrdersByEmp = {};
  const renewalRevByEmp = {};
  const bundleOrdersByEmp = {};
  const singleOrdersByEmp = {};
  const activeDatesByEmp = {};
  let periodMinDate = null;
  let periodMaxDate = null;

  // Period-wide matched New vs Renewal totals (unfiltered by studentTypeFilter so filter pills stay live)
  const allMatchedNewStudentsSet = new Set();
  const allMatchedRenewalStudentsSet = new Set();
  const allMatchedTotalStudentsSet = new Set();
  let allMatchedNewOrders = 0;
  let allMatchedRenewalOrders = 0;
  let allMatchedNewRev = 0;
  let allMatchedRenewalRev = 0;

  // Step 0: Collect subscribed student phones strictly within the selected date period (full period so attribution never drifts)
  const subscribedStudentPhones = buildSubscribedStudentPhonesSet(intelPayments, startDate, endDate);
  const resolveUniqueCrmParent = createUniqueParentResolver(parentMap, empList, subscribedStudentPhones);

  let periodFawryRaw = 0;
  let periodFawryRawOrders = 0;
  let matchedFawryRev = 0;
  let matchedFawryOrd = 0;
  let directFawryRev = 0;
  let directFawryOrd = 0;
  let paymentFawryRev = 0;
  let paymentFawryOrd = 0;
  let parentFawryRev = 0;
  let parentFawryOrd = 0;

  let periodVodaRaw = 0;
  let periodVodaRawOrders = 0;
  let matchedVodaRev = 0;
  let matchedVodaOrd = 0;
  let directVodaRev = 0;
  let directVodaOrd = 0;
  let parentVodaRev = 0;
  let parentVodaOrd = 0;

  for (let i = 0; i < intelPayments.length; i++) {
    const [stPh, parPh, , pkg, sbj, amt, dt, meth, reqT] = intelPayments[i];
    if (reqT === 'REFUNDED' || String(pkg || '').toUpperCase().includes('REFUND')) continue;
    if (startDate && (!dt || dt < startDate)) continue;
    if (endDate && (!dt || dt > endDate)) continue;
    if (dt) {
      if (!periodMinDate || dt < periodMinDate) periodMinDate = dt;
      if (!periodMaxDate || dt > periodMaxDate) periodMaxDate = dt;
    }

    const val = Number(amt) || 0;
    const isFawry = meth === 'Fawry';
    const pkgL = String(pkg || '').toLowerCase();
    const sbjU = String(sbj || '').trim().toUpperCase();
    const isSingleRow = pkgL.includes('subject') || (Boolean(sbjU) && sbjU !== 'ALL SUBJECTS');
    const isBundleRow = !isSingleRow;
    const studentKey = stPh || parPh || `row_${i}`;
    const { studentType } = classifyStudentPaymentType(studentKey, dt, startDate, studentFirstMap);
    const passesStudentFilter =
      normalizedStudentFilter === 'all' || studentType === normalizedStudentFilter;

    if (passesStudentFilter) {
      if (isFawry) {
        periodFawryRaw += val;
        periodFawryRawOrders += 1;
      } else {
        periodVodaRaw += val;
        periodVodaRawOrders += 1;
      }
    }

    const { empId, matchCategory } = resolveIntelRowAgent(
      stPh,
      parPh,
      meth,
      phoneToIdx,
      empList,
      subscribedStudentPhones,
      resolveUniqueCrmParent
    );

    if (!empId) continue;

    // Always record New vs Renewal breakdown for this agent & period
    if (!newStudentsByEmp[empId]) newStudentsByEmp[empId] = new Set();
    if (!renewalStudentsByEmp[empId]) renewalStudentsByEmp[empId] = new Set();
    if (!totalStudentsByEmp[empId]) totalStudentsByEmp[empId] = new Set();

    totalStudentsByEmp[empId].add(studentKey);
    allMatchedTotalStudentsSet.add(studentKey);
    if (studentType === 'renewal') {
      renewalStudentsByEmp[empId].add(studentKey);
      renewalOrdersByEmp[empId] = (renewalOrdersByEmp[empId] || 0) + 1;
      renewalRevByEmp[empId] = (renewalRevByEmp[empId] || 0) + val;
      allMatchedRenewalStudentsSet.add(studentKey);
      allMatchedRenewalOrders += 1;
      allMatchedRenewalRev += val;
    } else {
      newStudentsByEmp[empId].add(studentKey);
      newOrdersByEmp[empId] = (newOrdersByEmp[empId] || 0) + 1;
      newRevByEmp[empId] = (newRevByEmp[empId] || 0) + val;
      allMatchedNewStudentsSet.add(studentKey);
      allMatchedNewOrders += 1;
      allMatchedNewRev += val;
    }

    if (!passesStudentFilter) continue;

    if (isBundleRow) {
      bundleOrdersByEmp[empId] = (bundleOrdersByEmp[empId] || 0) + 1;
    } else {
      singleOrdersByEmp[empId] = (singleOrdersByEmp[empId] || 0) + 1;
    }
    if (dt) {
      if (!activeDatesByEmp[empId]) activeDatesByEmp[empId] = new Set();
      activeDatesByEmp[empId].add(dt);
    }

    if (isFawry) {
      fawryOrdersByEmp[empId] = (fawryOrdersByEmp[empId] || 0) + 1;
      fawryRevByEmp[empId] = (fawryRevByEmp[empId] || 0) + val;
      matchedFawryOrd += 1;
      matchedFawryRev += val;

      if (matchCategory === 'direct') {
        fawryDirectOrdersByEmp[empId] = (fawryDirectOrdersByEmp[empId] || 0) + 1;
        fawryDirectRevByEmp[empId] = (fawryDirectRevByEmp[empId] || 0) + val;
        directFawryOrd += 1;
        directFawryRev += val;
      } else if (matchCategory === 'payment') {
        fawryPaymentOrdersByEmp[empId] = (fawryPaymentOrdersByEmp[empId] || 0) + 1;
        fawryPaymentRevByEmp[empId] = (fawryPaymentRevByEmp[empId] || 0) + val;
        paymentFawryOrd += 1;
        paymentFawryRev += val;
      } else {
        fawryParentOrdersByEmp[empId] = (fawryParentOrdersByEmp[empId] || 0) + 1;
        fawryParentRevByEmp[empId] = (fawryParentRevByEmp[empId] || 0) + val;
        parentFawryOrd += 1;
        parentFawryRev += val;
      }
    } else {
      vodaOrdersByEmp[empId] = (vodaOrdersByEmp[empId] || 0) + 1;
      vodaRevByEmp[empId] = (vodaRevByEmp[empId] || 0) + val;
      matchedVodaOrd += 1;
      matchedVodaRev += val;

      if (matchCategory === 'direct') {
        vodaDirectOrdersByEmp[empId] = (vodaDirectOrdersByEmp[empId] || 0) + 1;
        vodaDirectRevByEmp[empId] = (vodaDirectRevByEmp[empId] || 0) + val;
        directVodaOrd += 1;
        directVodaRev += val;
      } else {
        vodaParentOrdersByEmp[empId] = (vodaParentOrdersByEmp[empId] || 0) + 1;
        vodaParentRevByEmp[empId] = (vodaParentRevByEmp[empId] || 0) + val;
        parentVodaOrd += 1;
        parentVodaRev += val;
      }
    }
  }

  const rows = Object.keys(empCounts).map((empId) => {
    const totalLeads = Number(empCounts[empId]) || 0;
    const fOrd = fawryOrdersByEmp[empId] || 0;
    const fRev = Math.round((fawryRevByEmp[empId] || 0) * 100) / 100;
    const fDirOrd = fawryDirectOrdersByEmp[empId] || 0;
    const fDirRev = Math.round((fawryDirectRevByEmp[empId] || 0) * 100) / 100;
    const fPayOrd = fawryPaymentOrdersByEmp[empId] || 0;
    const fPayRev = Math.round((fawryPaymentRevByEmp[empId] || 0) * 100) / 100;
    const fParOrd = fawryParentOrdersByEmp[empId] || 0;
    const fParRev = Math.round((fawryParentRevByEmp[empId] || 0) * 100) / 100;

    const vOrd = vodaOrdersByEmp[empId] || 0;
    const vRev = Math.round((vodaRevByEmp[empId] || 0) * 100) / 100;
    const vDirOrd = vodaDirectOrdersByEmp[empId] || 0;
    const vDirRev = Math.round((vodaDirectRevByEmp[empId] || 0) * 100) / 100;
    const vParOrd = vodaParentOrdersByEmp[empId] || 0;
    const vParRev = Math.round((vodaParentRevByEmp[empId] || 0) * 100) / 100;

    const totOrd = fOrd + vOrd;
    const totRev = Math.round((fRev + vRev) * 100) / 100;
    const points = Math.round((totRev / egpPerPoint) * 100) / 100;
    const convRate = totalLeads > 0 ? Math.round((totOrd / totalLeads) * 10000) / 100 : 0;
    const aov = totOrd > 0 ? Math.round((totRev / totOrd) * 100) / 100 : 0;
    const bundleOrd = bundleOrdersByEmp[empId] || 0;
    const singleOrd = singleOrdersByEmp[empId] || 0;
    const bundlePct = totOrd > 0 ? Math.round((bundleOrd / totOrd) * 1000) / 10 : 0;
    const activeDays = activeDatesByEmp[empId] ? activeDatesByEmp[empId].size : 0;

    const newStu = newStudentsByEmp[empId] ? newStudentsByEmp[empId].size : 0;
    const renStu = renewalStudentsByEmp[empId] ? renewalStudentsByEmp[empId].size : 0;
    const totStu = totalStudentsByEmp[empId] ? totalStudentsByEmp[empId].size : 0;
    const newOrd = newOrdersByEmp[empId] || 0;
    const newRev = Math.round((newRevByEmp[empId] || 0) * 100) / 100;
    const renOrd = renewalOrdersByEmp[empId] || 0;
    const renRev = Math.round((renewalRevByEmp[empId] || 0) * 100) / 100;
    const denomStu = newStu + renStu;
    const newPct = denomStu > 0 ? Math.round((newStu / denomStu) * 1000) / 10 : 0;
    const renPct = denomStu > 0 ? Math.round((renStu / denomStu) * 1000) / 10 : 0;
    const dominantType =
      denomStu === 0 ? 'none' : newPct >= 60 ? 'new' : renPct >= 60 ? 'renewal' : 'balanced';

    const dirRec = empDirectory[empId] || null;
    const roleGroup = dirRec ? String(dirRec.roleGroup || 'SALES') : 'SALES';
    const isActive = dirRec ? Boolean(dirRec.active) : true;
    const isActiveSales = dirRec ? Boolean(dirRec.active && roleGroup === 'SALES') : true;

    return {
      employeeId: empId,
      employeeName: String(empNames[empId] || '').trim() || empId,
      Role_Group: roleGroup,
      Raw_Role: dirRec ? String(dirRec.rawRole || '') : '',
      Is_Active: isActive,
      Is_Active_Sales: isActiveSales,
      Coordinator_Id: dirRec ? String(dirRec.coordinatorId || '') : '',
      Coordinator_Name: dirRec ? String(dirRec.coordinatorName || '') : '',
      Total_Leads: totalLeads,
      Fawry_Orders: fOrd,
      Fawry_Revenue: fRev,
      Fawry_Direct_Orders: fDirOrd,
      Fawry_Direct_Revenue: fDirRev,
      Fawry_Payment_Orders: fPayOrd,
      Fawry_Payment_Revenue: fPayRev,
      Fawry_Parent_Orders: fParOrd,
      Fawry_Parent_Revenue: fParRev,
      Vodafone_Orders: vOrd,
      Vodafone_Revenue: vRev,
      Voda_Direct_Orders: vDirOrd,
      Voda_Direct_Revenue: vDirRev,
      Voda_Parent_Orders: vParOrd,
      Voda_Parent_Revenue: vParRev,
      Payment_Orders: fPayOrd,
      Payment_Revenue: fPayRev,
      Parent_Orders: fParOrd + vParOrd,
      Parent_Revenue: Math.round((fParRev + vParRev) * 100) / 100,
      Total_Orders: totOrd,
      Total_Revenue: totRev,
      Points: points,
      Conversion_Rate: convRate,
      AOV: aov,
      Bundle_Orders: bundleOrd,
      Single_Orders: singleOrd,
      Bundle_Pct: bundlePct,
      Active_Days: activeDays,
      New_Students: newStu,
      Renewal_Students: renStu,
      Total_Students: totStu,
      New_Orders: newOrd,
      New_Revenue: newRev,
      New_Points: Math.round((newRev / egpPerPoint) * 100) / 100,
      Renewal_Orders: renOrd,
      Renewal_Revenue: renRev,
      Renewal_Points: Math.round((renRev / egpPerPoint) * 100) / 100,
      New_Pct: newPct,
      Renewal_Pct: renPct,
      Dominant_Type: dominantType
    };
  });

  rows.sort((a, b) => b.Total_Revenue - a.Total_Revenue || b.Total_Orders - a.Total_Orders);

  const topNewAgent =
    rows.reduce(
      (best, r) =>
        !best || r.New_Students > best.New_Students || (r.New_Students === best.New_Students && r.New_Revenue > best.New_Revenue)
          ? r
          : best,
      null
    ) || null;
  const topRenewalAgent =
    rows.reduce(
      (best, r) =>
        !best ||
        r.Renewal_Students > best.Renewal_Students ||
        (r.Renewal_Students === best.Renewal_Students && r.Renewal_Revenue > best.Renewal_Revenue)
          ? r
          : best,
      null
    ) || null;

  return {
    status: 'success',
    data: rows,
    db_summary,
    period_summary: {
      student_type_filter: normalizedStudentFilter,
      egp_per_point: egpPerPoint,
      period_min_date: periodMinDate,
      period_max_date: periodMaxDate,
      fawry_raw_revenue: Math.round(periodFawryRaw * 100) / 100,
      voda_raw_revenue: Math.round(periodVodaRaw * 100) / 100,
      total_raw_revenue: Math.round((periodFawryRaw + periodVodaRaw) * 100) / 100,
      fawry_raw_orders: periodFawryRawOrders,
      voda_raw_orders: periodVodaRawOrders,
      total_raw_orders: periodFawryRawOrders + periodVodaRawOrders,
      matched_fawry_revenue: Math.round(matchedFawryRev * 100) / 100,
      matched_voda_revenue: Math.round(matchedVodaRev * 100) / 100,
      matched_total_revenue: Math.round((matchedFawryRev + matchedVodaRev) * 100) / 100,
      matched_fawry_orders: matchedFawryOrd,
      matched_voda_orders: matchedVodaOrd,
      matched_total_orders: matchedFawryOrd + matchedVodaOrd,
      direct_fawry_orders: directFawryOrd,
      direct_fawry_revenue: Math.round(directFawryRev * 100) / 100,
      payment_fawry_orders: paymentFawryOrd,
      payment_fawry_revenue: Math.round(paymentFawryRev * 100) / 100,
      parent_fawry_orders: parentFawryOrd,
      parent_fawry_revenue: Math.round(parentFawryRev * 100) / 100,
      direct_voda_orders: directVodaOrd,
      direct_voda_revenue: Math.round(directVodaRev * 100) / 100,
      parent_voda_orders: parentVodaOrd,
      parent_voda_revenue: Math.round(parentVodaRev * 100) / 100,
      parent_total_orders: parentFawryOrd + parentVodaOrd,
      parent_total_revenue: Math.round((parentFawryRev + parentVodaRev) * 100) / 100,
      all_matched_new_students: allMatchedNewStudentsSet.size,
      all_matched_renewal_students: allMatchedRenewalStudentsSet.size,
      all_matched_total_students: allMatchedTotalStudentsSet.size,
      all_matched_new_orders: allMatchedNewOrders,
      all_matched_renewal_orders: allMatchedRenewalOrders,
      all_matched_total_orders: allMatchedNewOrders + allMatchedRenewalOrders,
      all_matched_new_revenue: Math.round(allMatchedNewRev * 100) / 100,
      all_matched_renewal_revenue: Math.round(allMatchedRenewalRev * 100) / 100,
      all_matched_total_revenue: Math.round((allMatchedNewRev + allMatchedRenewalRev) * 100) / 100,
      top_new_agent:
        topNewAgent && topNewAgent.New_Students > 0
          ? {
              employeeId: topNewAgent.employeeId,
              employeeName: topNewAgent.employeeName,
              count: topNewAgent.New_Students,
              orders: topNewAgent.New_Orders,
              revenue: topNewAgent.New_Revenue,
              pct: topNewAgent.New_Pct
            }
          : null,
      top_renewal_agent:
        topRenewalAgent && topRenewalAgent.Renewal_Students > 0
          ? {
              employeeId: topRenewalAgent.employeeId,
              employeeName: topRenewalAgent.employeeName,
              count: topRenewalAgent.Renewal_Students,
              orders: topRenewalAgent.Renewal_Orders,
              revenue: topRenewalAgent.Renewal_Revenue,
              pct: topRenewalAgent.Renewal_Pct
            }
          : null
    }
  };
}

async function parseFileToRows(file) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array', cellDates: false });
  const firstSheet = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(firstSheet, { raw: true, defval: '' });
}

function nowFormatted() {
  const d = new Date();
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  const hh = String(d.getHours()).padStart(2, '0');
  const min = String(d.getMinutes()).padStart(2, '0');
  return `${yyyy}-${mm}-${dd} ${hh}:${min}`;
}

function pickSubscriptionsSheet(wb) {
  const names = wb?.SheetNames || [];
  if (names.length === 0) return { sheetName: '', sheet: null };
  // 1. Prefer known subscription/order sheet names (e.g., "orders" in Subscriptions.xlsx)
  const preferred = ['orders', 'subscriptions', 'subscription', 'all_data', 'all data', 'payments', 'payment'];
  for (const target of preferred) {
    const match = names.find((n) => String(n || '').trim().toLowerCase() === target);
    if (match) return { sheetName: match, sheet: wb.Sheets[match] };
  }
  // 2. Otherwise scan sheets for a header containing "student phone" + ("price" or "amount" or "paid date")
  for (const n of names) {
    const ws = wb.Sheets[n];
    const headRows = XLSX.utils.sheet_to_json(ws, { header: 1, range: 0, raw: true, defval: '' });
    const first = Array.isArray(headRows[0]) ? headRows[0].map((h) => String(h || '').trim().toLowerCase()) : [];
    const hasPhone = first.some((h) => h.includes('student phone') || h.includes('student_phone') || h.includes('student mobile'));
    const hasPriceOrDate = first.some((h) => h.includes('price') || h.includes('amount') || h.includes('paid date') || h.includes('payment date'));
    if (hasPhone && hasPriceOrDate) {
      return { sheetName: n, sheet: ws };
    }
  }
  // 3. Fallback to first sheet
  return { sheetName: names[0], sheet: wb.Sheets[names[0]] };
}

export function parseSubscriptionsRowsFromRaw(rawRows, existingRows = [], mode = 'replace', sheetName = '') {
  if (!Array.isArray(rawRows) || rawRows.length <= 1) {
    return {
      rows: existingRows,
      processed: 0,
      added: 0,
      sheetName,
      excluded: { refunded: 0, cancelled: 0, zeroOrNeg: 0, missingPhone: 0 }
    };
  }

  const hdr = rawRows[0].map((h) => String(h || '').trim().toLowerCase());
  // Pattern-priority lookup: exact matches first (in pattern order), then substring matches (in pattern order)
  const findIdx = (patterns, fallback, exclude = []) => {
    const isExcluded = (h) => exclude.some((ex) => h.includes(ex));
    for (let p = 0; p < patterns.length; p++) {
      const pat = patterns[p];
      const exact = hdr.findIndex((h) => h === pat && !isExcluded(h));
      if (exact !== -1) return exact;
    }
    for (let p = 0; p < patterns.length; p++) {
      const pat = patterns[p];
      const sub = hdr.findIndex((h) => h.includes(pat) && !isExcluded(h));
      if (sub !== -1) return sub;
    }
    return fallback;
  };

  // Supports Subscriptions.xlsx (orders), ALL_Vodafone_Fawry.xlsx, and legacy Payment.xlsx seamlessly
  const idxStudent = findIdx(['student phone', 'student_phone', 'student mobile'], 0);
  const idxParent = findIdx(['parent phone', 'parent_phone', 'payment phone', 'parent mobile'], 1);
  const idxSection = findIdx(['section', 'grade'], 2);
  const idxPackage = findIdx(['package', 'pkg'], 3);
  const idxSubject = findIdx(['subject'], 4);
  const idxAmount = findIdx(
    ['price (egp)', 'net amount', 'price', 'amount', 'paid amount', 'paid'],
    5,
    ['original', 'date']
  );
  const idxDate = findIdx(['paid date', 'payment date', 'order date', 'date'], 6);
  const idxMethod = findIdx(['channel', 'payment method', 'method', 'gateway', 'source'], 7);
  const idxRequest = findIdx(['request', 'request type', 'type'], 8);
  const idxStatus = findIdx(['status'], -1);

  const parsedPayments = [];
  const excluded = { refunded: 0, cancelled: 0, zeroOrNeg: 0, missingPhone: 0 };

  for (let i = 1; i < rawRows.length; i++) {
    const r = rawRows[i];
    if (!r || r.length === 0) continue;
    const stPh = cleanPhone(r[idxStudent]) || '';
    const parPh = cleanPhone(r[idxParent]) || '';
    if (!stPh && !parPh) {
      excluded.missingPhone += 1;
      continue;
    }

    const sec = String(r[idxSection] ?? '').trim();
    const pkg = String(r[idxPackage] ?? '').trim();
    const sbj = String(r[idxSubject] ?? '').trim();
    const rawAmt = String(r[idxAmount] ?? '0').replace(/,/g, '').trim();
    const amt = Math.round((Number(rawAmt) || 0) * 100) / 100;
    const dt = parseUnifiedDate(r[idxDate]) || '';
    const methRaw = String(r[idxMethod] ?? '').trim();
    const meth = methRaw.toLowerCase().includes('fawry') ? 'Fawry' : 'VC';
    const req = String(idxRequest >= 0 ? r[idxRequest] ?? 'COMPLETED' : 'COMPLETED')
      .trim()
      .toUpperCase() || 'COMPLETED';
    const status = idxStatus >= 0 ? String(r[idxStatus] ?? '').trim().toUpperCase() : '';

    if (req === 'REFUNDED' || req.includes('REFUND') || status === 'REFUNDED' || pkg.toUpperCase().includes('REFUND')) {
      excluded.refunded += 1;
      continue;
    }
    if (status === 'CANCEL' || status === 'CANCELLED' || req === 'CANCEL' || req === 'CANCELLED') {
      excluded.cancelled += 1;
      continue;
    }
    if (amt <= 0) {
      excluded.zeroOrNeg += 1;
      continue;
    }
    parsedPayments.push([stPh, parPh, sec, pkg, sbj, amt, dt, meth, req]);
  }

  if (mode === 'replace' || !Array.isArray(existingRows) || existingRows.length === 0) {
    return {
      rows: parsedPayments,
      processed: parsedPayments.length,
      added: parsedPayments.length,
      sheetName,
      excluded
    };
  }

  // Deduplicated Append Mode: preserve multi-occurrence rows within each file while preventing duplicate re-uploads
  const rowMap = new Map();
  const existingOcc = {};
  for (let i = 0; i < existingRows.length; i++) {
    const row = existingRows[i];
    const base = `${row[0] || ''}|${row[1] || ''}|${row[2] || ''}|${row[3] || ''}|${row[4] || ''}|${fmtNum(row[5])}|${row[6] || ''}|${row[7] || ''}|${row[8] || ''}`;
    const c = existingOcc[base] || 0;
    existingOcc[base] = c + 1;
    rowMap.set(`${base}#${c}`, row);
  }
  const beforeCount = rowMap.size;

  const newOcc = {};
  for (let i = 0; i < parsedPayments.length; i++) {
    const row = parsedPayments[i];
    const base = `${row[0] || ''}|${row[1] || ''}|${row[2] || ''}|${row[3] || ''}|${row[4] || ''}|${fmtNum(row[5])}|${row[6] || ''}|${row[7] || ''}|${row[8] || ''}`;
    const c = newOcc[base] || 0;
    newOcc[base] = c + 1;
    rowMap.set(`${base}#${c}`, row);
  }

  const merged = Array.from(rowMap.values());
  return {
    rows: merged,
    processed: parsedPayments.length,
    added: merged.length - beforeCount,
    sheetName,
    excluded
  };
}

async function parseUnifiedPaymentSheetRows(file, existingRows = [], mode = 'replace') {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array', cellDates: false });
  const { sheetName, sheet } = pickSubscriptionsSheet(wb);
  if (!sheet) {
    return {
      rows: existingRows,
      processed: 0,
      added: 0,
      sheetName: '',
      excluded: { refunded: 0, cancelled: 0, zeroOrNeg: 0, missingPhone: 0 }
    };
  }
  const rawRows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: '' });
  return parseSubscriptionsRowsFromRaw(rawRows, existingRows, mode, sheetName);
}

export async function processUploadedFilesInBrowser(
  db,
  { leadsFile, paymentFile, unifiedPaymentFile, paymentMode = 'replace' }
) {
  const report = {};
  const nextDb = {
    ...db,
    meta: { ...(db.meta || {}) }
  };

  if (leadsFile) {
    const rows = await parseFileToRows(leadsFile);
    if (rows.length > 0) {
      const cols = Object.keys(rows[0]);
      const phoneCol =
        cols.find((c) => c.toLowerCase() === 'phone') ||
        cols.find((c) => c.toLowerCase().includes('phone') && !c.toLowerCase().includes('parent')) ||
        cols[0];
      const parentCol =
        cols.find((c) =>
          ['parentphone', 'parent_phone', 'parent phone', 'parent_mobile', 'parentmobile'].includes(
            c.toLowerCase().trim()
          )
        ) ||
        cols.find(
          (c) =>
            c.toLowerCase().includes('parent') &&
            (c.toLowerCase().includes('phone') ||
              c.toLowerCase().includes('mobile') ||
              c.toLowerCase().includes('num'))
        ) ||
        cols.find((c) => c.toLowerCase().includes('parent') && !c.toLowerCase().includes('name')) ||
        null;
      const empCol =
        cols.find((c) => c.toLowerCase() === 'employeeid') ||
        cols.find((c) => c.toLowerCase().includes('employee')) ||
        'employeeId';
      const empNameCol =
        cols.find((c) =>
          ['employeename', 'employee_name', 'agent_name', 'sales_name'].includes(c.toLowerCase().trim())
        ) || null;
      const gradeCol =
        cols.find((c) => ['grade', 'class', 'section', 'stage'].includes(c.toLowerCase().trim())) || null;
      const sourceCol =
        cols.find((c) => ['source', 'lead_source', 'lead source', 'channel'].includes(c.toLowerCase().trim())) || null;
      const createdCol =
        cols.find((c) => ['createdat', 'created_at', 'created at', 'date'].includes(c.toLowerCase().trim())) || null;

      const empSet = new Set();
      const empCounts = {};
      const gradeLeads = {};
      const empNames = { ...(nextDb.emp_names || {}) };
      const phoneToEmp = {};
      const rawLeadPairs = [];

      const lsSourceSet = new Set();
      const lsDateSet = new Set();
      const lsSourcePhones = {};
      const lsSourceDatePhones = {};
      const lsPhoneToSrc = {};
      const lsParentToSrc = {};
      const lsPhoneToDate = {};
      const lsCleaningStats = {
        fixed_20_prefix: 0,
        fixed_missing_zero: 0,
        already_standard_01: 0,
        fixed_other_or_intl: 0
      };

      for (let i = 0; i < rows.length; i++) {
        const r = rows[i];
        const rawPhStr = String(r[phoneCol] ?? '').trim();
        const digitsOnly = rawPhStr.replace(/\D/g, '');
        if (rawPhStr.startsWith('20') && digitsOnly.length === 12) {
          lsCleaningStats.fixed_20_prefix += 1;
        } else if (digitsOnly.length === 10) {
          lsCleaningStats.fixed_missing_zero += 1;
        } else if (digitsOnly.length === 11 && rawPhStr.startsWith('01')) {
          lsCleaningStats.already_standard_01 += 1;
        } else {
          lsCleaningStats.fixed_other_or_intl += 1;
        }

        const p1 = cleanPhone(r[phoneCol]);
        const p2 = parentCol ? cleanPhone(r[parentCol]) : null;
        const effPhone = p1 || p2;

        const srcRaw = sourceCol && r[sourceCol] ? String(r[sourceCol]).trim() || 'EMPTY / UNSPECIFIED' : 'EMPTY / UNSPECIFIED';
        const cDay = createdCol && r[createdCol] ? parseUnifiedDate(r[createdCol]) || '' : '';

        lsSourceSet.add(srcRaw);
        if (cDay) lsDateSet.add(cDay);
        if (effPhone) {
          if (!lsSourcePhones[srcRaw]) lsSourcePhones[srcRaw] = new Set();
          lsSourcePhones[srcRaw].add(effPhone);
          if (cDay) {
            if (!lsSourceDatePhones[srcRaw]) lsSourceDatePhones[srcRaw] = {};
            if (!lsSourceDatePhones[srcRaw][cDay]) lsSourceDatePhones[srcRaw][cDay] = new Set();
            lsSourceDatePhones[srcRaw][cDay].add(effPhone);
            lsPhoneToDate[effPhone] = cDay;
          }
          lsPhoneToSrc[effPhone] = srcRaw;
        }
        if (p2) {
          lsParentToSrc[p2] = srcRaw;
        }

        const rawEmp = r[empCol];
        const empId = rawEmp !== undefined && rawEmp !== null ? String(rawEmp).trim() : '';
        if (!empId || empId.toLowerCase() === 'nan') continue;

        if (empNameCol && r[empNameCol]) {
          const nm = String(r[empNameCol]).trim();
          if (nm) empNames[empId] = nm;
        }

        if (gradeCol && r[gradeCol]) {
          const gCode = String(r[gradeCol]).split('-')[0].trim().toUpperCase();
          if (['J4', 'J5', 'J6', 'M1', 'M2', 'M3', 'S1', 'S2', 'S3'].includes(gCode)) {
            gradeLeads[gCode] = (gradeLeads[gCode] || 0) + 1;
          }
        }

        empSet.add(empId);
        empCounts[empId] = (empCounts[empId] || 0) + 1;

        if (effPhone && !(effPhone in phoneToEmp)) {
          phoneToEmp[effPhone] = empId;
        }
        rawLeadPairs.push([effPhone, p2, empId]);
      }

      const lsSources = Array.from(lsSourceSet).sort();
      const lsSrcToIdx = Object.fromEntries(lsSources.map((s, idx) => [s, idx]));
      const lsDates = Array.from(lsDateSet).sort();
      const lsDateToIdx = Object.fromEntries(lsDates.map((d, idx) => [d, idx]));
      const gPhones = {};
      Object.entries(lsPhoneToSrc).forEach(([ph, s]) => {
        const sIdx = lsSrcToIdx[s];
        const dIdx = lsPhoneToDate[ph] !== undefined ? lsDateToIdx[lsPhoneToDate[ph]] : -1;
        const k = `${sIdx}|${dIdx}`;
        if (!gPhones[k]) gPhones[k] = [];
        gPhones[k].push(ph);
      });
      const gParents = {};
      Object.entries(lsParentToSrc).forEach(([pph, s]) => {
        if (!(pph in lsPhoneToSrc)) {
          const k = String(lsSrcToIdx[s]);
          if (!gParents[k]) gParents[k] = [];
          gParents[k].push(pph);
        }
      });
      const sourceCountsObj = {};
      Object.entries(lsSourcePhones).forEach(([s, setObj]) => {
        sourceCountsObj[s] = setObj.size;
      });
      const sourceDateCountsObj = {};
      Object.entries(lsSourceDatePhones).forEach(([s, dMap]) => {
        sourceDateCountsObj[s] = {};
        Object.entries(dMap).forEach(([d, setObj]) => {
          sourceDateCountsObj[s][d] = setObj.size;
        });
      });

      nextDb.lead_sources = {
        total_rows: rows.length,
        unique_phones: Object.keys(lsPhoneToSrc).length,
        cleaning_stats: lsCleaningStats,
        sources: lsSources,
        dates: lsDates,
        source_counts: sourceCountsObj,
        source_date_counts: sourceDateCountsObj,
        g_phones: gPhones,
        g_parents: gParents,
        meta: { file: leadsFile.name, rows: rows.length, updated_at: nowFormatted() },
        _updatedInBrowser: true
      };

      const empList = Array.from(empSet).sort();
      const empToIdx = {};
      empList.forEach((e, idx) => {
        empToIdx[e] = idx;
      });

      const phoneToIdx = {};
      Object.entries(phoneToEmp).forEach(([ph, emp]) => {
        if (emp in empToIdx) {
          phoneToIdx[ph] = empToIdx[emp];
        }
      });

      const fullMap = {};
      for (let i = 0; i < rawLeadPairs.length; i++) {
        const [p1, p2, emp] = rawLeadPairs[i];
        const eidx = empToIdx[emp];
        if (eidx === undefined) continue;
        const sp = p1 || '';
        if (p1) {
          if (!fullMap[p1]) fullMap[p1] = [];
          fullMap[p1].push([eidx, sp]);
        }
        if (p2 && p2 !== p1) {
          if (!fullMap[p2]) fullMap[p2] = [];
          fullMap[p2].push([eidx, sp]);
        }
      }

      const compactParentMap = {};
      Object.entries(fullMap).forEach(([k, arr]) => {
        const seen = new Set();
        const dedup = [];
        for (let j = 0; j < arr.length; j++) {
          const key = `${arr[j][0]}|${arr[j][1]}`;
          if (!seen.has(key)) {
            seen.add(key);
            dedup.push(arr[j]);
          }
        }
        if (!(k in phoneToIdx) || dedup.length > 1 || dedup.some((item) => item[1] !== k)) {
          compactParentMap[k] = dedup;
        }
      });

      nextDb.leads_total = rows.length;
      nextDb.emp_list = empList;
      nextDb.emp_counts = empCounts;
      const preservedCustom = getStoredCustomAgentNames(nextDb);
      if (Object.keys(preservedCustom).length > 0) {
        nextDb.custom_emp_names = preservedCustom;
        Object.entries(preservedCustom).forEach(([id, nm]) => {
          const clean = String(nm || '').trim();
          if (id && clean) empNames[id] = clean;
        });
      }
      nextDb.emp_names = empNames;
      nextDb.phone_to_idx = phoneToIdx;
      nextDb.parent_map = compactParentMap;
      if (Object.keys(gradeLeads).length > 0) {
        nextDb.grade_leads = gradeLeads;
      }
      nextDb.meta.leads_file = { file: leadsFile.name, updated_at: nowFormatted() };
      report.leads = { total: rows.length, file: leadsFile.name };
    }
  }

  const targetPaymentFile = unifiedPaymentFile || paymentFile;
  if (targetPaymentFile) {
    const { rows: updatedPayments, processed, added, sheetName, excluded } = await parseUnifiedPaymentSheetRows(
      targetPaymentFile,
      nextDb.intel_payments || [],
      paymentMode
    );
    nextDb.intel_payments = updatedPayments;
    nextDb.meta.intel_payment_file = {
      file: targetPaymentFile.name,
      sheet: sheetName || 'orders',
      rows: updatedPayments.length,
      excluded: excluded || null,
      updated_at: nowFormatted()
    };
    report.payment = {
      processed,
      added,
      total: updatedPayments.length,
      sheetName: sheetName || 'orders',
      excluded: excluded || null,
      file: targetPaymentFile.name
    };
  }

  await saveCloudDb(nextDb, 'Update unified sales database from web app upload');
  return { db: nextDb, report };
}

export async function clearCloudTable(db, table) {
  const nextDb = {
    ...db,
    meta: { ...(db.meta || {}) }
  };
  if (table === 'payment' || table === 'intel_payments') {
    nextDb.intel_payments = [];
    delete nextDb.meta.intel_payment_file;
  } else if (table === 'leads') {
    nextDb.leads_total = 0;
    nextDb.emp_list = [];
    nextDb.emp_counts = {};
    nextDb.phone_to_idx = {};
    nextDb.parent_map = {};
    delete nextDb.meta.leads_file;
  } else if (table === 'all') {
    nextDb.leads_total = 0;
    nextDb.emp_list = [];
    nextDb.emp_counts = {};
    nextDb.phone_to_idx = {};
    nextDb.parent_map = {};
    nextDb.intel_payments = [];
    nextDb.meta = {};
  }
  await saveCloudDb(nextDb, `Clear ${table} from web app`);
  return nextDb;
}

export function getStoredTeams(db) {
  if (db && Array.isArray(db.teams) && db.teams.length > 0) {
    try {
      localStorage.setItem('elkheta_sales_teams', JSON.stringify(db.teams));
    } catch (e) {
      // ignore storage errors
    }
    return db.teams;
  }
  try {
    const raw = localStorage.getItem('elkheta_sales_teams');
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) return parsed;
    }
  } catch (e) {
    // ignore parse errors
  }
  return [];
}

export async function saveTeamsToCloud(teams) {
  try {
    localStorage.setItem('elkheta_sales_teams', JSON.stringify(teams));
  } catch (e) {
    // ignore storage errors
  }
  const db = await loadCloudDb(false);
  const nextDb = {
    ...db,
    teams
  };
  await saveCloudDb(nextDb, 'Update Sales Teams configuration', { skipIntelAndSources: true });
  return nextDb;
}

const DEFAULT_FALLBACK_EMP_NAMES = {
  'EMP-mw9ajqvk-99fc5a': 'Hagar Sabra',
  'EMP-mw9ahp8y-99c577': 'Laila Shaban'
};

/**
 * Return the map of manually customized sales rep display names { [empId]: displayName }.
 */
export function getStoredCustomAgentNames(db) {
  if (db && db.custom_emp_names && typeof db.custom_emp_names === 'object') {
    const clean = {};
    Object.entries(db.custom_emp_names).forEach(([k, v]) => {
      const val = String(v || '').trim();
      if (k && val) clean[k] = val;
    });
    try {
      localStorage.setItem('elkheta_custom_emp_names', JSON.stringify(clean));
    } catch (_) {
      // ignore storage errors
    }
    return clean;
  }
  try {
    const raw = localStorage.getItem('elkheta_custom_emp_names');
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        return parsed;
      }
    }
  } catch (_) {
    // ignore parse errors
  }
  return {};
}

/**
 * Save (or clear if displayName is empty) a display name for an employee code already in the dashboard.
 * Persists to localStorage, IndexedDB, and Supabase Storage (sales_data.json only, fast).
 */
export async function saveCustomAgentNameToCloud(empIdInput, displayNameInput) {
  const db = await loadCloudDb(false);
  const rawCode = String(empIdInput || '').trim();
  if (!rawCode) {
    throw new Error('يرجى إدخال كود الموظف أولاً.');
  }

  const allKnownIds = new Set([
    ...Object.keys(db?.emp_counts || {}),
    ...(Array.isArray(db?.emp_list) ? db.emp_list : [])
  ]);
  const lowerLookup = new Map();
  allKnownIds.forEach((id) => lowerLookup.set(String(id).toLowerCase(), id));

  const canonicalId = lowerLookup.get(rawCode.toLowerCase());
  if (!canonicalId) {
    throw new Error(`الكود "${rawCode}" غير موجود حالياً في الداشبورد.`);
  }

  const trimmedName = String(displayNameInput || '').trim();
  const nextCustom = { ...(getStoredCustomAgentNames(db) || {}) };
  const nextEmpNames = { ...(db?.emp_names || {}) };
  const nextMeta = { ...(db?.meta || {}) };
  const originalNames = { ...(nextMeta.original_emp_names || {}) };

  if (trimmedName) {
    if (!(canonicalId in originalNames) && nextEmpNames[canonicalId] && !(canonicalId in nextCustom)) {
      originalNames[canonicalId] = nextEmpNames[canonicalId];
    }
    nextCustom[canonicalId] = trimmedName;
    nextEmpNames[canonicalId] = trimmedName;
  } else {
    delete nextCustom[canonicalId];
    if (canonicalId in originalNames) {
      nextEmpNames[canonicalId] = originalNames[canonicalId];
      delete originalNames[canonicalId];
    } else if (canonicalId in DEFAULT_FALLBACK_EMP_NAMES) {
      nextEmpNames[canonicalId] = DEFAULT_FALLBACK_EMP_NAMES[canonicalId];
    } else {
      delete nextEmpNames[canonicalId];
    }
  }

  if (Object.keys(originalNames).length > 0) {
    nextMeta.original_emp_names = originalNames;
  } else {
    delete nextMeta.original_emp_names;
  }

  try {
    localStorage.setItem('elkheta_custom_emp_names', JSON.stringify(nextCustom));
  } catch (_) {
    // ignore storage errors
  }

  const nextDb = {
    ...db,
    emp_names: nextEmpNames,
    custom_emp_names: nextCustom,
    meta: nextMeta
  };
  const saveResult = await saveCloudDb(nextDb, `Update employee name for ${canonicalId}`, {
    skipIntelAndSources: true
  });
  return { db: nextDb, empId: canonicalId, displayName: trimmedName, saveResult };
}

// ============================================================================
// TARGET PACING, DYNAMIC EGP/POINT, TIERS (A / B / C) & DIAGNOSTICS ENGINE
// ============================================================================

export const DEFAULT_TARGET_CONFIG = {
  egpPerPoint: 250,
  mode: 'points', // 'points' | 'egp'
  activeTier: 'A', // 'A' | 'B' | 'C'
  tiers: {
    A: 390, // Auto-updated to highest monthly average when useAutoPeakDefault is true
    B: 295,
    C: 195
  },
  useAutoPeakDefault: true,
  workingDaysPerCycle: 22, // ~5 working days/week (2 days off/week) across 30-day cycle
  elapsedWorkingDays: null, // null = auto from period dates; number = manual pacing day override
  onTrackThreshold: 90,
  followUpThreshold: 75,
  perAgentTargets: {}, // { [empId]: { value: number, tier?: 'A'|'B'|'C'|'CUSTOM', workingDays?: number } }
  updatedAt: ''
};

export function normalizeTargetConfig(raw) {
  const src = raw && typeof raw === 'object' ? raw : {};
  const egpPerPoint = Math.max(1, Number(src.egpPerPoint) || DEFAULT_TARGET_CONFIG.egpPerPoint);
  const mode = src.mode === 'egp' ? 'egp' : 'points';
  const activeTier = ['A', 'B', 'C'].includes(src.activeTier) ? src.activeTier : 'A';
  const rawTiers = src.tiers && typeof src.tiers === 'object' ? src.tiers : {};
  const tierA = Math.max(1, Number(rawTiers.A) || DEFAULT_TARGET_CONFIG.tiers.A);
  const tierB = Math.max(1, Number(rawTiers.B) || Math.round(tierA * 0.75));
  const tierC = Math.max(1, Number(rawTiers.C) || Math.round(tierA * 0.5));
  const workingDaysPerCycle = Math.min(31, Math.max(1, Math.round(Number(src.workingDaysPerCycle) || 22)));
  const elapsedRaw = src.elapsedWorkingDays;
  const elapsedWorkingDays =
    elapsedRaw === null || elapsedRaw === undefined || elapsedRaw === ''
      ? null
      : Math.min(workingDaysPerCycle, Math.max(0.5, Number(elapsedRaw) || 1));
  const onTrackThreshold = Math.min(150, Math.max(50, Number(src.onTrackThreshold) || 90));
  const followUpThreshold = Math.min(onTrackThreshold - 1, Math.max(20, Number(src.followUpThreshold) || 75));
  const perAgentTargets =
    src.perAgentTargets && typeof src.perAgentTargets === 'object' && !Array.isArray(src.perAgentTargets)
      ? src.perAgentTargets
      : {};

  return {
    egpPerPoint,
    mode,
    activeTier,
    tiers: { A: tierA, B: tierB, C: tierC },
    useAutoPeakDefault: src.useAutoPeakDefault !== false,
    workingDaysPerCycle,
    elapsedWorkingDays,
    onTrackThreshold,
    followUpThreshold,
    perAgentTargets,
    updatedAt: String(src.updatedAt || '')
  };
}

export function getStoredTargetConfig(db) {
  if (db && db.target_config && typeof db.target_config === 'object') {
    const clean = normalizeTargetConfig(db.target_config);
    try {
      localStorage.setItem('elkheta_target_config', JSON.stringify(clean));
    } catch (_) {
      // ignore storage errors
    }
    return clean;
  }
  try {
    const raw = localStorage.getItem('elkheta_target_config');
    if (raw) {
      return normalizeTargetConfig(JSON.parse(raw));
    }
  } catch (_) {
    // ignore parse errors
  }
  return normalizeTargetConfig(DEFAULT_TARGET_CONFIG);
}

export async function saveTargetConfigToCloud(nextConfigInput) {
  const db = await loadCloudDb(false);
  const normalized = normalizeTargetConfig({
    ...nextConfigInput,
    updatedAt: nowFormatted()
  });
  try {
    localStorage.setItem('elkheta_target_config', JSON.stringify(normalized));
  } catch (_) {
    // ignore storage errors
  }
  const nextDb = {
    ...db,
    target_config: normalized
  };
  const saveResult = await saveCloudDb(nextDb, 'Update Target Pacing & Points Configuration', {
    skipIntelAndSources: true
  });
  return { db: nextDb, targetConfig: normalized, saveResult };
}

/**
 * Compute active sales reps' average Points & Revenue per business cycle (21 -> 20)
 * and identify the peak monthly average to serve as the smart default target.
 * Automatically excludes Inactive/departed employees, Coordinators, Data Team, Admins, & Test accounts when emp_directory is available.
 */
export function computeMonthlyPointsBenchmarks(
  db,
  egpPerPointInput = 250,
  { activeSalesOnly = true } = {}
) {
  const egpPerPoint = Number(egpPerPointInput) > 0 ? Number(egpPerPointInput) : 250;
  const intelPayments = Array.isArray(db?.intel_payments) ? db.intel_payments : [];
  const empList = db?.emp_list || [];
  const phoneToIdx = db?.phone_to_idx || {};
  const parentMap = db?.parent_map || {};
  const empDirectory = db?.emp_directory && typeof db.emp_directory === 'object' ? db.emp_directory : {};
  const hasDir = Object.keys(empDirectory).length > 0;

  if (!intelPayments.length || !empList.length) {
    return { months: [], peakMonth: null, filteredToActiveSales: false };
  }

  // Group matched revenue per (business cycle ym -> empId -> revenue)
  const cycMap = {};
  const subscribedAll = buildSubscribedStudentPhonesSet(intelPayments, '', '');
  const resolveParent = createUniqueParentResolver(parentMap, empList, subscribedAll);

  for (let i = 0; i < intelPayments.length; i++) {
    const [stPh, parPh, , pkg, , amt, dt, meth, reqT] = intelPayments[i];
    if (reqT === 'REFUNDED' || String(pkg || '').toUpperCase().includes('REFUND')) continue;
    if (!dt || dt.length < 10) continue;
    const val = Number(amt) || 0;
    if (val <= 0) continue;

    const { empId } = resolveIntelRowAgent(
      stPh,
      parPh,
      meth,
      phoneToIdx,
      empList,
      subscribedAll,
      resolveParent
    );
    if (!empId) continue;
    if (hasDir && activeSalesOnly) {
      const rec = empDirectory[empId];
      if (!rec || !rec.active || rec.roleGroup !== 'SALES') continue;
    }

    const yNum = parseInt(dt.slice(0, 4), 10);
    const mNum = parseInt(dt.slice(5, 7), 10);
    const dNum = parseInt(dt.slice(8, 10), 10);
    if (isNaN(yNum) || isNaN(mNum) || isNaN(dNum)) continue;

    const startY = dNum >= 21 ? yNum : mNum === 1 ? yNum - 1 : yNum;
    const startM = dNum >= 21 ? mNum : mNum === 1 ? 12 : mNum - 1;
    const endY = dNum >= 21 ? (mNum === 12 ? yNum + 1 : yNum) : yNum;
    const endM = dNum >= 21 ? (mNum === 12 ? 1 : mNum + 1) : mNum;
    const ym = `${endY}-${String(endM).padStart(2, '0')}`;

    if (!cycMap[ym]) {
      const sMS = String(startM).padStart(2, '0');
      const eMS = String(endM).padStart(2, '0');
      cycMap[ym] = {
        ym,
        endM,
        startDate: `${startY}-${sMS}-21`,
        endDate: `${endY}-${eMS}-20`,
        shortLabel: `M${endM} (${sMS}/21→${eMS}/20)`,
        shortLabelAr: `شهر ${endM}`,
        revByEmp: {},
        totalRev: 0
      };
    }
    cycMap[ym].revByEmp[empId] = (cycMap[ym].revByEmp[empId] || 0) + val;
    cycMap[ym].totalRev += val;
  }

  const months = Object.values(cycMap)
    .map((c) => {
      const revs = Object.values(c.revByEmp).filter((v) => v > 0);
      const activeReps = revs.length;
      const ptsList = revs.map((v) => v / egpPerPoint).sort((a, b) => a - b);
      const avgRev = activeReps > 0 ? c.totalRev / activeReps : 0;
      const avgPoints = Math.round((avgRev / egpPerPoint) * 10) / 10;
      const medianPoints =
        ptsList.length > 0 ? Math.round(ptsList[Math.floor(ptsList.length / 2)] * 10) / 10 : 0;
      return {
        ym: c.ym,
        endM: c.endM,
        startDate: c.startDate,
        endDate: c.endDate,
        shortLabel: c.shortLabel,
        shortLabelAr: c.shortLabelAr,
        activeReps,
        totalRev: Math.round(c.totalRev),
        avgRev: Math.round(avgRev),
        avgPoints,
        medianPoints
      };
    })
    .filter((m) => m.activeReps >= 5)
    .sort((a, b) => b.ym.localeCompare(a.ym));

  const peakMonth = months.reduce(
    (best, m) => (!best || m.avgPoints > best.avgPoints ? m : best),
    null
  );

  return { months, peakMonth, filteredToActiveSales: Boolean(hasDir && activeSalesOnly) };
}

function diffDaysInclusive(startYmd, endYmd) {
  if (!startYmd || !endYmd) return 30;
  const a = new Date(`${startYmd}T00:00:00Z`).getTime();
  const b = new Date(`${endYmd}T00:00:00Z`).getTime();
  if (isNaN(a) || isNaN(b) || b < a) return 1;
  return Math.max(1, Math.round((b - a) / 86400000) + 1);
}

/**
 * Compute full Target Pacing, Expected To-Date (5 working days/week), vs Team Average,
 * 3-Stage Milestone Progress (A/B/C), and multi-factor Root-Cause Diagnostics per rep.
 */
export function computeTargetPacingAnalytics(
  rows,
  dbSummary,
  periodSummary,
  targetConfigInput,
  { startDate = '', endDate = '', benchmarks = null, activeSalesOnly = true } = {}
) {
  const cfg = normalizeTargetConfig(targetConfigInput);
  const egpPerPoint = cfg.egpPerPoint;
  const isPointsMode = cfg.mode === 'points';

  // Resolve effective tiers (auto-default to Peak Monthly Average when useAutoPeakDefault is true)
  let tierA = cfg.tiers.A;
  let tierB = cfg.tiers.B;
  let tierC = cfg.tiers.C;
  const peakMonth = benchmarks?.peakMonth || null;
  if (cfg.useAutoPeakDefault && peakMonth && peakMonth.avgPoints > 0) {
    const peakBase = isPointsMode ? Math.round(peakMonth.avgPoints) : Math.round(peakMonth.avgRev);
    tierA = peakBase;
    tierB = Math.round(peakBase * 0.75);
    tierC = Math.round(peakBase * 0.5);
  }
  const effectiveTiers = { A: tierA, B: tierB, C: tierC };

  // Determine Period Scope, Cycle Status & Working Days Elapsed (5 working days / week = 2 days off / week)
  const todayYmd = getTodayYmdLocal();
  const currentCycle = getCurrentBusinessCycle();
  const hasCurrentCycleData = Boolean(
    (dbSummary?.available_months || []).find((m) => m.ym === currentCycle.ym && m.count > 0)
  );
  const isAllTime = !startDate && !endDate;
  const dataMonthsCount = Math.max(
    1,
    (dbSummary?.available_months || []).filter((m) => (m.count || 0) > 0).length || 1
  );
  const monthsCountInPeriod = isAllTime ? dataMonthsCount : 1;
  const totalWorkingDays = cfg.workingDaysPerCycle;

  let autoElapsedWorkingDays = totalWorkingDays;
  let cycleCalendarDays = 30;
  let elapsedCalendarDays = 30;
  let referenceDate = periodSummary?.period_max_date || dbSummary?.max_date || '';
  const periodMatchedOrders = Number(periodSummary?.matched_total_orders) || 0;
  const periodRawOrders = Number(periodSummary?.total_raw_orders) || 0;

  let cycleStatus = 'completed_past'; // 'all_time' | 'empty_current' | 'live_current' | 'completed_past' | 'custom'
  if (isAllTime) {
    cycleStatus = 'all_time';
  } else if (startDate && endDate && startDate <= todayYmd && endDate >= todayYmd) {
    cycleStatus = periodRawOrders > 0 || periodMatchedOrders > 0 ? 'live_current' : 'empty_current';
  } else if (endDate && endDate < todayYmd) {
    cycleStatus = 'completed_past';
  } else {
    cycleStatus = 'custom';
  }

  if (startDate && endDate) {
    cycleCalendarDays = diffDaysInclusive(startDate, endDate);
    if (cycleStatus === 'live_current' || cycleStatus === 'empty_current') {
      const liveRef =
        periodSummary?.period_max_date && periodSummary.period_max_date >= startDate
          ? periodSummary.period_max_date
          : todayYmd;
      const cappedLive = liveRef > endDate ? endDate : liveRef;
      elapsedCalendarDays = Math.min(cycleCalendarDays, diffDaysInclusive(startDate, cappedLive));
    } else {
      const cappedRef =
        referenceDate && referenceDate >= startDate && referenceDate < endDate ? referenceDate : endDate;
      elapsedCalendarDays = Math.min(cycleCalendarDays, diffDaysInclusive(startDate, cappedRef));
    }
    autoElapsedWorkingDays = Math.min(
      totalWorkingDays,
      Math.max(1, Math.round((elapsedCalendarDays / cycleCalendarDays) * totalWorkingDays * 10) / 10)
    );
  } else if (startDate && !endDate) {
    const refEnd = referenceDate || todayYmd;
    elapsedCalendarDays = diffDaysInclusive(startDate, refEnd);
    cycleCalendarDays = Math.max(30, elapsedCalendarDays);
    autoElapsedWorkingDays = Math.min(
      totalWorkingDays,
      Math.max(1, Math.round((elapsedCalendarDays / 30) * totalWorkingDays * 10) / 10)
    );
  }

  const isSimulatedPace = cfg.elapsedWorkingDays !== null;
  const elapsedWorkingDays =
    cfg.elapsedWorkingDays !== null ? Math.min(totalWorkingDays, cfg.elapsedWorkingDays) : autoElapsedWorkingDays;
  const paceRatio = totalWorkingDays > 0 ? Math.min(1, elapsedWorkingDays / totalWorkingDays) : 1;

  // Active cohort benchmarks for Root-Cause Diagnostics (only reps with Leads or Orders)
  const rawRows = Array.isArray(rows) ? rows : [];
  const hasDirectory = Boolean(dbSummary?.has_emp_directory);
  let inactiveCount = 0;
  let nonSalesCount = 0;
  let testCount = 0;
  if (hasDirectory) {
    for (let i = 0; i < rawRows.length; i++) {
      const r = rawRows[i];
      if (r.Role_Group === 'TEST') testCount += 1;
      else if (r.Is_Active === false) inactiveCount += 1;
      else if (r.Role_Group && r.Role_Group !== 'SALES') nonSalesCount += 1;
    }
  }
  const excludedCounts = {
    inactiveCount,
    nonSalesCount,
    testCount,
    totalExcluded: inactiveCount + nonSalesCount + testCount
  };
  const safeRows =
    hasDirectory && activeSalesOnly ? rawRows.filter((r) => r.Is_Active_Sales === true) : rawRows;

  const sellingPool = safeRows.filter((r) => (Number(r.Total_Revenue) || 0) > 0 && (Number(r.Total_Orders) || 0) > 0);
  const activePool = safeRows.filter((r) => (Number(r.Total_Revenue) || 0) > 0 || (Number(r.Total_Leads) || 0) > 0);
  const avgPool = sellingPool.length > 0 ? sellingPool : activePool;
  const nAvg = avgPool.length || 1;

  // TRUE WEIGHTED team benchmarks (never distorted by 1-order high-ticket reps!)
  const sumPoolRev = avgPool.reduce((s, r) => s + (Number(r.Total_Revenue) || 0), 0);
  const sumPoolOrders = avgPool.reduce((s, r) => s + (Number(r.Total_Orders) || 0), 0);
  const sumPoolBundles = avgPool.reduce((s, r) => s + (Number(r.Bundle_Orders) || 0), 0);
  const sumPoolLeads = avgPool.reduce((s, r) => s + (Number(r.Total_Leads) || 0), 0);
  const sumPoolStudents = avgPool.reduce((s, r) => s + (Number(r.Total_Students) || 0), 0);

  const avgLeads = Math.round(sumPoolLeads / nAvg);
  // True Student Conversion Rate (Unique Subscribed Students / Leads) — never exceeds 100%
  const avgCR =
    sumPoolLeads > 0 ? Math.min(100, Math.round((sumPoolStudents / sumPoolLeads) * 10000) / 100) : 0;
  const avgAOV = sumPoolOrders > 0 ? Math.round(sumPoolRev / sumPoolOrders) : 0;
  const avgBundlePct =
    sumPoolOrders > 0 ? Math.round((sumPoolBundles / sumPoolOrders) * 1000) / 10 : 0;
  const avgRenewalStu =
    Math.round((avgPool.reduce((s, r) => s + (Number(r.Renewal_Students) || 0), 0) / nAvg) * 10) / 10;

  const getActualVal = (r) =>
    isPointsMode
      ? Math.round(((Number(r.Total_Revenue) || 0) / egpPerPoint) * 100) / 100
      : Math.round((Number(r.Total_Revenue) || 0) * 100) / 100;

  const teamAvgValue =
    Math.round((avgPool.reduce((s, r) => s + getActualVal(r), 0) / nAvg) * 100) / 100;

  // Build per-rep Pacing & Diagnostic rows
  const items = safeRows.map((r) => {
    const actualValue = getActualVal(r);
    const custom = cfg.perAgentTargets?.[r.employeeId];
    const assignedTier =
      custom && ['A', 'B', 'C'].includes(custom.tier)
        ? custom.tier
        : custom && Number(custom.value) > 0
        ? 'CUSTOM'
        : cfg.activeTier;

    const baseMonthlyTarget =
      custom && Number(custom.value) > 0
        ? Number(custom.value)
        : effectiveTiers[assignedTier] || effectiveTiers[cfg.activeTier] || tierA;

    const periodTarget = Math.round(baseMonthlyTarget * monthsCountInPeriod * 100) / 100;
    const repWorkDays =
      custom && Number(custom.workingDays) > 0
        ? Math.min(31, Math.max(1, Number(custom.workingDays)))
        : totalWorkingDays;
    const repElapsedDays = Math.min(repWorkDays, elapsedWorkingDays);
    const repPaceRatio = repWorkDays > 0 ? Math.min(1, repElapsedDays / repWorkDays) : paceRatio;

    const expectedToDate = Math.round(periodTarget * repPaceRatio * 100) / 100;
    const attainmentPct = periodTarget > 0 ? Math.round((actualValue / periodTarget) * 1000) / 10 : 0;
    const pacingPct = expectedToDate > 0 ? Math.round((actualValue / expectedToDate) * 1000) / 10 : 0;
    const gapValue = Math.round((expectedToDate - actualValue) * 100) / 100; // > 0 means lagging, < 0 means surplus
    const vsTeamAvgPct =
      teamAvgValue > 0 ? Math.round(((actualValue - teamAvgValue) / teamAvgValue) * 1000) / 10 : 0;

    // 3-Stage Milestone Check (C -> B -> A scaled to period)
    const scaledA = effectiveTiers.A * monthsCountInPeriod;
    const scaledB = effectiveTiers.B * monthsCountInPeriod;
    const scaledC = effectiveTiers.C * monthsCountInPeriod;
    const stageReached =
      actualValue >= scaledA
        ? 'A'
        : actualValue >= scaledB
        ? 'B'
        : actualValue >= scaledC
        ? 'C'
        : 'BELOW';

    const status =
      pacingPct >= cfg.onTrackThreshold
        ? 'on_track'
        : pacingPct >= cfg.followUpThreshold
        ? 'follow_up'
        : 'coaching';

    const leads = Number(r.Total_Leads) || 0;
    const totStu = Number(r.Total_Students) || 0;
    // True Student Conversion Rate (Unique Subscribed Students ÷ Leads, capped cleanly at 100%)
    const studentCR = leads > 0 ? Math.min(100, Math.round((totStu / leads) * 10000) / 100) : 0;
    const aov = Number(r.AOV) || 0;
    const bundlePct = Number(r.Bundle_Pct) || 0;
    const orders = Number(r.Total_Orders) || 0;
    const renStu = Number(r.Renewal_Students) || 0;

    // Status-Aware Diagnostics:
    // - On-Track reps show positive Strengths (and at most a soft neutral Up-Sell opportunity tip)
    // - Follow-up / Coaching Priority reps show objective Root-Cause lagging reasons vs TRUE weighted averages
    const reasons = [];
    const strengths = [];

    if (status === 'on_track') {
      if (pacingPct >= 125) {
        strengths.push({
          code: 'top_performer',
          tone: 'good',
          labelAr: '⭐ متجاوز التارجت',
          labelEn: 'Exceeding Target',
          detailAr: `محقق ${pacingPct}% من المتوقع حتى اليوم`,
          detailEn: `At ${pacingPct}% of expected to-date pace`
        });
      }
      if (avgCR > 0 && studentCR >= avgCR * 1.15) {
        strengths.push({
          code: 'high_cr',
          tone: 'teal',
          labelAr: '🔥 تحويل قوي',
          labelEn: 'Strong CR%',
          detailAr: `تحويل ${studentCR}% مقابل متوسط ${avgCR}%`,
          detailEn: `CR ${studentCR}% vs ${avgCR}% weighted avg`
        });
      }
      if (avgBundlePct > 0 && bundlePct >= avgBundlePct * 1.15) {
        strengths.push({
          code: 'strong_bundles',
          tone: 'good',
          labelAr: '📦 متميز في الباقات',
          labelEn: 'Strong Bundles',
          detailAr: `نسبة الباقات ${bundlePct}% مقابل متوسط ${avgBundlePct}%`,
          detailEn: `Bundles ${bundlePct}% vs ${avgBundlePct}% team avg`
        });
      }
      if (avgAOV > 0 && aov >= avgAOV * 1.12) {
        strengths.push({
          code: 'high_aov',
          tone: 'good',
          labelAr: '💎 فاتورة عالية (AOV)',
          labelEn: 'High AOV',
          detailAr: `AOV ${Math.round(aov)} ج مقابل متوسط ${avgAOV} ج`,
          detailEn: `AOV ${Math.round(aov)} vs ${avgAOV} EGP avg`
        });
      }
      if (
        avgAOV > 0 &&
        aov < avgAOV * 0.78 &&
        avgBundlePct > 0 &&
        bundlePct < avgBundlePct * 0.7
      ) {
        strengths.push({
          code: 'upsell_opportunity',
          tone: 'tip',
          labelAr: '💡 فرصة رفع الباقات',
          labelEn: 'Up-Sell Opportunity',
          detailAr: `أداء ممتاز ويمكن مضاعفته برفع الباقات (${bundlePct}% مقابل ${avgBundlePct}%)`,
          detailEn: `Strong rep; upside in Bundles (${bundlePct}% vs ${avgBundlePct}%)`
        });
      }
    } else if (orders === 0) {
      reasons.push({
        code: 'zero_sales',
        severity: 'high',
        labelAr: 'بدون اشتراكات مسجلة',
        labelEn: 'Zero Sales in Period',
        detailAr: `0 أوردرات من ${leads.toLocaleString()} ليد`,
        detailEn: `0 orders from ${leads.toLocaleString()} leads`
      });
    } else {
      if (avgLeads > 0 && leads < avgLeads * 0.72) {
        reasons.push({
          code: 'low_leads',
          severity: 'medium',
          labelAr: 'حجم داتا أقل من المتوسط',
          labelEn: 'Low Lead Volume',
          detailAr: `${leads.toLocaleString()} ليد مقابل متوسط ${avgLeads.toLocaleString()}`,
          detailEn: `${leads.toLocaleString()} leads vs ${avgLeads.toLocaleString()} avg`
        });
      }
      if (avgCR > 0 && studentCR < avgCR * 0.78) {
        reasons.push({
          code: 'low_cr',
          severity: 'high',
          labelAr: 'معدل تحويل (CR%) منخفض',
          labelEn: 'Low Conversion Rate',
          detailAr: `CR طلاب ${studentCR}% مقابل متوسط ${avgCR}%`,
          detailEn: `Student CR ${studentCR}% vs ${avgCR}% weighted avg`
        });
      }
      const isLowAov = avgAOV > 0 && aov < avgAOV * 0.85;
      const isLowBundle = avgBundlePct >= 10 && bundlePct < avgBundlePct * 0.8;
      if ((isLowAov && isLowBundle) || (avgAOV > 0 && aov < avgAOV * 0.72)) {
        reasons.push({
          code: 'low_upsell',
          severity: 'medium',
          labelAr: 'ضعف الـ Up-Sell (AOV/باقات)',
          labelEn: 'Low Up-Sell (AOV / Bundles)',
          detailAr: `AOV ${Math.round(aov)} ج (متوسط مرجّح ${avgAOV}) • باقات ${bundlePct}% (متوسط ${avgBundlePct}%)`,
          detailEn: `AOV ${Math.round(aov)} EGP (weighted avg ${avgAOV}) • Bundles ${bundlePct}% (avg ${avgBundlePct}%)`
        });
      }
      if (avgRenewalStu >= 3 && renStu === 0) {
        reasons.push({
          code: 'low_renewal',
          severity: 'low',
          labelAr: 'غياب التجديدات (Renewal)',
          labelEn: 'No Renewals',
          detailAr: `0 تجديد مقابل متوسط ${avgRenewalStu} طالب`,
          detailEn: `0 renewals vs ${avgRenewalStu} team avg`
        });
      }
      if (reasons.length === 0) {
        reasons.push({
          code: 'pacing_volume',
          severity: 'low',
          labelAr: 'تباطؤ وتيرة الإغلاق اليومية',
          labelEn: 'Slower Daily Closing Pace',
          detailAr: `محتاج تسريع الإغلاق لسد فجوة ${Math.round(Math.max(0, gapValue)).toLocaleString()}`,
          detailEn: `Needs faster closing pace to cover ${Math.round(Math.max(0, gapValue)).toLocaleString()} gap`
        });
      }
    }

    return {
      ...r,
      Student_CR: studentCR,
      actualValue,
      assignedTier,
      hasCustomTarget: Boolean(custom && (Number(custom.value) > 0 || custom.tier)),
      monthlyTarget: baseMonthlyTarget,
      periodTarget,
      expectedToDate,
      attainmentPct,
      pacingPct,
      gapValue,
      vsTeamAvgPct,
      stageReached,
      status,
      reasons,
      strengths,
      primaryReason: reasons[0] || null
    };
  });

  // Aggregate Status & Pacing Totals
  const onTrackList = items.filter((x) => x.status === 'on_track');
  const followUpList = items.filter((x) => x.status === 'follow_up');
  const coachingList = items.filter((x) => x.status === 'coaching');

  const totalActual = Math.round(items.reduce((s, x) => s + x.actualValue, 0) * 100) / 100;
  const totalExpected = Math.round(items.reduce((s, x) => s + x.expectedToDate, 0) * 100) / 100;
  const totalTarget = Math.round(items.reduce((s, x) => s + x.periodTarget, 0) * 100) / 100;
  const overallPacingPct = totalExpected > 0 ? Math.round((totalActual / totalExpected) * 1000) / 10 : 0;
  const overallAttainmentPct = totalTarget > 0 ? Math.round((totalActual / totalTarget) * 1000) / 10 : 0;
  const totalGap = Math.round((totalExpected - totalActual) * 100) / 100;

  return {
    config: cfg,
    effectiveTiers,
    peakMonth,
    isPointsMode,
    isAllTime,
    cycleStatus,
    todayYmd,
    currentCycle,
    hasCurrentCycleData,
    latestUploadedDate: dbSummary?.max_date || '',
    isSimulatedPace,
    hasDirectory,
    activeSalesOnly: Boolean(hasDirectory && activeSalesOnly),
    excludedCounts,
    monthsCountInPeriod,
    totalWorkingDays,
    elapsedWorkingDays,
    autoElapsedWorkingDays,
    paceRatio,
    paceRatioPct: Math.round(paceRatio * 1000) / 10,
    referenceDate,
    teamBenchmarks: {
      teamAvgValue,
      avgLeads,
      avgCR,
      avgAOV,
      avgBundlePct,
      avgRenewalStu,
      activeRepsCount: sellingPool.length
    },
    summary: {
      totalReps: items.length,
      onTrackCount: onTrackList.length,
      followUpCount: followUpList.length,
      coachingCount: coachingList.length,
      onTrackPct: items.length > 0 ? Math.round((onTrackList.length / items.length) * 1000) / 10 : 0,
      followUpPct: items.length > 0 ? Math.round((followUpList.length / items.length) * 1000) / 10 : 0,
      coachingPct: items.length > 0 ? Math.round((coachingList.length / items.length) * 1000) / 10 : 0,
      totalActual,
      totalExpected,
      totalTarget,
      totalGap,
      overallPacingPct,
      overallAttainmentPct
    },
    items
  };
}

export function getUnmatchedOrdersFromCloudDb(db, startDate = '', endDate = '') {
  const intelPayments = Array.isArray(db?.intel_payments) ? db.intel_payments : [];
  const empList = db?.emp_list || [];
  const phoneToIdx = db?.phone_to_idx || {};
  const parentMap = db?.parent_map || {};

  const subscribedStudentPhones = buildSubscribedStudentPhonesSet(intelPayments, startDate, endDate);
  const resolveUniqueCrmParent = createUniqueParentResolver(parentMap, empList, subscribedStudentPhones);

  const unmatchedFawry = [];
  const unmatchedVoda = [];

  for (let i = 0; i < intelPayments.length; i++) {
    const [stPh, parPh, sec, pkg, sbj, amt, dt, meth, reqT] = intelPayments[i];
    if (reqT === 'REFUNDED' || String(pkg || '').toUpperCase().includes('REFUND')) continue;
    if (startDate && (!dt || dt < startDate)) continue;
    if (endDate && (!dt || dt > endDate)) continue;

    const { empId } = resolveIntelRowAgent(
      stPh,
      parPh,
      meth,
      phoneToIdx,
      empList,
      subscribedStudentPhones,
      resolveUniqueCrmParent
    );

    if (!empId) {
      const item = {
        source: meth === 'Fawry' ? 'Fawry (فوري)' : 'Vodafone (فودافون)',
        phone: stPh || parPh || '',
        parentPhone: parPh || '',
        section: sec || '',
        package: pkg || '',
        subject: sbj || '',
        amount: Math.round((Number(amt) || 0) * 100) / 100,
        date: dt || '',
        uid: `unm_${i}`
      };
      if (meth === 'Fawry') {
        unmatchedFawry.push(item);
      } else {
        unmatchedVoda.push(item);
      }
    }
  }

  return {
    unmatchedFawry,
    unmatchedVoda,
    allUnmatched: [...unmatchedFawry, ...unmatchedVoda]
  };
}

export function computeParentPhoneAnalytics(db, startDate = '', endDate = '') {
  const res = computePerformanceFromCloudDb(db, startDate, endDate);
  return {
    summary: {
      baseFawryRev: res.period_summary?.direct_fawry_revenue || 0,
      baseFawryOrd: res.period_summary?.direct_fawry_orders || 0,
      baseVodaRev: res.period_summary?.direct_voda_revenue || 0,
      baseVodaOrd: res.period_summary?.direct_voda_orders || 0,
      baseTotalRev:
        Math.round(
          ((res.period_summary?.direct_fawry_revenue || 0) + (res.period_summary?.direct_voda_revenue || 0)) * 100
        ) / 100,
      baseTotalOrd: (res.period_summary?.direct_fawry_orders || 0) + (res.period_summary?.direct_voda_orders || 0),
      addedFawryRev: res.period_summary?.parent_fawry_revenue || 0,
      addedFawryOrd: res.period_summary?.parent_fawry_orders || 0,
      addedVodaRev: res.period_summary?.parent_voda_revenue || 0,
      addedVodaOrd: res.period_summary?.parent_voda_orders || 0,
      addedTotalRev: res.period_summary?.parent_total_revenue || 0,
      addedTotalOrd: res.period_summary?.parent_total_orders || 0,
      addedPoints: Math.round(((res.period_summary?.parent_total_revenue || 0) / 250) * 100) / 100,
      newFawryTotalRev: res.period_summary?.matched_fawry_revenue || 0,
      newFawryTotalOrd: res.period_summary?.matched_fawry_orders || 0,
      newVodaTotalRev: res.period_summary?.matched_voda_revenue || 0,
      newVodaTotalOrd: res.period_summary?.matched_voda_orders || 0,
      newGrandTotalRev: res.period_summary?.matched_total_revenue || 0,
      newGrandTotalOrd: res.period_summary?.matched_total_orders || 0,
      newGrandTotalPoints: Math.round(((res.period_summary?.matched_total_revenue || 0) / 250) * 100) / 100,
      uniqueParentPhones: res.period_summary?.parent_total_orders || 0,
      singleAgentCount: res.period_summary?.parent_total_orders || 0,
      multiAgentCount: 0
    },
    matchedOrders: [],
    agentRows: res.data || []
  };
}

export function computePaymentCodeAnalytics(db, startDate = '', endDate = '', filterMode = 'strict') {
  const res = computePerformanceFromCloudDb(db, startDate, endDate);
  return {
    filterMode,
    summary: {
      totalPaymentRecords: res.db_summary?.payment_total_count || 0,
      totalFawryOrders: res.period_summary?.fawry_raw_orders || 0,
      matchedDirectFawryOrders: res.period_summary?.direct_fawry_orders || 0,
      unmatchedFawryOrders:
        (res.period_summary?.fawry_raw_orders || 0) - (res.period_summary?.matched_fawry_orders || 0),
      unmatchedWithPaymentRef: res.period_summary?.payment_fawry_orders || 0,
      baseFawryRev: res.period_summary?.direct_fawry_revenue || 0,
      baseFawryOrd: res.period_summary?.direct_fawry_orders || 0,
      baseVodaRev: res.period_summary?.matched_voda_revenue || 0,
      baseVodaOrd: res.period_summary?.matched_voda_orders || 0,
      baseTotalRev:
        Math.round(
          ((res.period_summary?.direct_fawry_revenue || 0) + (res.period_summary?.matched_voda_revenue || 0)) * 100
        ) / 100,
      baseTotalOrd: (res.period_summary?.direct_fawry_orders || 0) + (res.period_summary?.matched_voda_orders || 0),
      addedPaymentOrd: res.period_summary?.payment_fawry_orders || 0,
      addedPaymentRev: res.period_summary?.payment_fawry_revenue || 0,
      newFawryTotalOrd: res.period_summary?.matched_fawry_orders || 0,
      newFawryTotalRev: res.period_summary?.matched_fawry_revenue || 0,
      newGrandTotalOrd: res.period_summary?.matched_total_orders || 0,
      newGrandTotalRev: res.period_summary?.matched_total_revenue || 0,
      newGrandTotalPoints: Math.round(((res.period_summary?.matched_total_revenue || 0) / 250) * 100) / 100,
      strictCount: res.period_summary?.payment_fawry_orders || 0,
      strictRev: res.period_summary?.payment_fawry_revenue || 0,
      allRescuedCount: res.period_summary?.payment_fawry_orders || 0,
      allRescuedRev: res.period_summary?.payment_fawry_revenue || 0
    },
    matchedOrders: [],
    agentRows: res.data || []
  };
}

export function getAgentSubscriptionsDetails(db, targetEmpId, startDate = '', endDate = '') {
  const intelPayments = Array.isArray(db?.intel_payments) ? db.intel_payments : [];
  const empList = db?.emp_list || [];
  const empCounts = db?.emp_counts || {};
  const empNames = db?.emp_names || {};
  const empDirectory = db?.emp_directory && typeof db.emp_directory === 'object' ? db.emp_directory : {};
  const hasEmpDirectory = Object.keys(empDirectory).length > 0;
  const phoneToIdx = db?.phone_to_idx || {};
  const parentMap = db?.parent_map || {};

  const targetIdx = empList.indexOf(targetEmpId);
  const directOrders = [];
  const paymentOrders = [];
  const parentOrders = [];
  const phoneStats = {}; // phone -> { orders, rev, sources: Set, studentType, firstEverDate }

  // Precompute each student's first-ever payment date & cycle across the entire payment history
  const studentFirstMap = buildStudentFirstPaymentMap(intelPayments);
  const subscribedStudentPhones = buildSubscribedStudentPhonesSet(intelPayments, startDate, endDate);
  const resolveUniqueCrmParent = createUniqueParentResolver(parentMap, empList, subscribedStudentPhones);

  // Optional lead_sources lookup to see which lead sources drive this agent's students
  const lsUnpacked = db?.lead_sources ? ensureUnpackedLeadSources(db.lead_sources) : null;
  const lsPhoneToSrc = lsUnpacked ? lsUnpacked.phoneToSrc || {} : {};
  const lsParentToSrc = lsUnpacked ? lsUnpacked.parentToSrc || {} : {};

  // Per-student aggregation & Sales Behavior analytics
  const studentMap = new Map();
  let newOrdersCount = 0;
  let renewalOrdersCount = 0;
  let newRev = 0;
  let renewalRev = 0;

  let bundleOrdersCount = 0;
  let bundleRev = 0;
  let singleOrdersCount = 0;
  let singleRev = 0;
  let termOrdersCount = 0;
  let monthlyOrdersCount = 0;

  const gradeStats = {};
  const subjectStats = {};

  for (let i = 0; i < intelPayments.length; i++) {
    const [stPh, parPh, sec, pkg, sbj, amt, dt, meth, reqT] = intelPayments[i];
    if (reqT === 'REFUNDED' || String(pkg || '').toUpperCase().includes('REFUND')) continue;
    if (startDate && (!dt || dt < startDate)) continue;
    if (endDate && (!dt || dt > endDate)) continue;

    const { empId, matchCategory, matchedPhone } = resolveIntelRowAgent(
      stPh,
      parPh,
      meth,
      phoneToIdx,
      empList,
      subscribedStudentPhones,
      resolveUniqueCrmParent
    );

    if (empId !== targetEmpId) continue;

    const val = Math.round((Number(amt) || 0) * 100) / 100;
    const isFawry = meth === 'Fawry';
    const sourceLabel = isFawry ? 'Fawry' : 'Vodafone';
    const parsed = parseVodafoneIntelRow(sec, pkg, sbj, reqT);
    const gradePkgLabel = [sec, pkg].filter(Boolean).join(' • ') || parsed.grade;
    const subjectLabel = parsed.subject || sbj || 'All Subjects Bundle';
    const isBundle = parsed.pkgType === 'Bundle';
    const isLongDuration = parsed.duration === 'Term' || parsed.duration === 'Year' || parsed.duration === 'Quarter';

    const studentKey = stPh || parPh || `row_${i}`;
    const { studentType, firstEverDate } = classifyStudentPaymentType(studentKey, dt, startDate, studentFirstMap);
    const allTimeInfo = studentFirstMap.get(studentKey);

    // Track New vs Renewal orders & revenue
    if (studentType === 'renewal') {
      renewalOrdersCount += 1;
      renewalRev += val;
    } else {
      newOrdersCount += 1;
      newRev += val;
    }

    // Track Product Behavior (Bundle vs Single, Term vs Monthly, Grades & Subjects)
    if (isBundle) {
      bundleOrdersCount += 1;
      bundleRev += val;
    } else {
      singleOrdersCount += 1;
      singleRev += val;
    }
    if (isLongDuration) termOrdersCount += 1;
    else monthlyOrdersCount += 1;

    const gKey = parsed.grade && parsed.grade !== 'Other' ? parsed.grade : sec ? String(sec).split('-')[0].trim() : 'أخرى';
    if (!gradeStats[gKey]) gradeStats[gKey] = { grade: gKey, orders: 0, rev: 0 };
    gradeStats[gKey].orders += 1;
    gradeStats[gKey].rev = Math.round((gradeStats[gKey].rev + val) * 100) / 100;

    if (!subjectStats[subjectLabel]) {
      subjectStats[subjectLabel] = { subject: subjectLabel, orders: 0, rev: 0, isBundle };
    }
    subjectStats[subjectLabel].orders += 1;
    subjectStats[subjectLabel].rev = Math.round((subjectStats[subjectLabel].rev + val) * 100) / 100;

    // Resolve Lead Source for this student if lead_sources is loaded
    let rawLeadSrc = lsPhoneToSrc[stPh] || lsPhoneToSrc[parPh] || lsParentToSrc[stPh] || lsParentToSrc[parPh] || '';
    const unifiedSrc = rawLeadSrc ? unifyLeadSource(rawLeadSrc) : null;
    const leadSourceLabel = unifiedSrc ? unifiedSrc.shortAr : '';

    // Per-unique-student aggregation
    if (!studentMap.has(studentKey)) {
      studentMap.set(studentKey, {
        studentPhone: stPh || '-',
        parentPhone: parPh || '-',
        studentType,
        firstEverDate,
        totalOrdersAllTime: allTimeInfo?.totalOrdersAllTime || 1,
        ordersCount: 0,
        totalRevenue: 0,
        channels: new Set(),
        matchTypes: new Set(),
        grades: new Set(),
        subjects: new Set(),
        hasBundle: false,
        leadSource: leadSourceLabel || '-',
        lastDate: dt || '-'
      });
    }
    const stuObj = studentMap.get(studentKey);
    // In All Time mode, if student has ANY renewal order in the list, note both or preserve renewal flag
    if (studentType === 'renewal') stuObj.studentType = 'renewal';
    stuObj.ordersCount += 1;
    stuObj.totalRevenue = Math.round((stuObj.totalRevenue + val) * 100) / 100;
    stuObj.channels.add(sourceLabel);
    stuObj.matchTypes.add(
      matchCategory === 'direct' ? 'Direct' : matchCategory === 'payment' ? 'Payment Phone' : 'Parent Phone'
    );
    if (gKey) stuObj.grades.add(gKey);
    if (subjectLabel) stuObj.subjects.add(subjectLabel);
    if (isBundle) stuObj.hasBundle = true;
    if (dt && (!stuObj.lastDate || stuObj.lastDate === '-' || dt > stuObj.lastDate)) {
      stuObj.lastDate = dt;
    }

    if (matchedPhone && phoneToIdx[matchedPhone] === targetIdx) {
      if (!phoneStats[matchedPhone]) {
        phoneStats[matchedPhone] = {
          orders: 0,
          rev: 0,
          sources: new Set(),
          studentType,
          firstEverDate
        };
      }
      phoneStats[matchedPhone].orders += 1;
      phoneStats[matchedPhone].rev = Math.round((phoneStats[matchedPhone].rev + val) * 100) / 100;
      if (studentType === 'renewal') phoneStats[matchedPhone].studentType = 'renewal';
      phoneStats[matchedPhone].sources.add(
        matchCategory === 'direct'
          ? sourceLabel
          : `${sourceLabel} (${matchCategory === 'payment' ? 'Payment Phone' : 'Parent Phone'})`
      );
    }

    const commonOrderFields = {
      source: sourceLabel,
      phone: stPh || '-',
      parentPhone: parPh || (matchCategory === 'parent' ? matchedPhone : stPh) || '-',
      studentName: gradePkgLabel,
      subject: subjectLabel,
      grade: gKey,
      isBundle,
      duration: parsed.duration || 'Month',
      amount: val,
      date: dt || '-',
      studentType,
      firstEverDate,
      leadSource: leadSourceLabel || '-'
    };

    if (matchCategory === 'direct') {
      directOrders.push({
        uid: `ip_dir_${i}`,
        matchType: 'Direct (Student Phone)',
        ...commonOrderFields
      });
    } else if (matchCategory === 'payment') {
      paymentOrders.push({
        uid: `ip_pay_${i}`,
        matchType: 'Payment Phone (Col 2)',
        ...commonOrderFields,
        isPaymentMatch: true,
        isPaymentCodeMatch: true
      });
    } else {
      parentOrders.push({
        uid: `ip_par_${i}`,
        matchType: 'Parent Phone (Unique CRM)',
        ...commonOrderFields,
        isParentMatch: true,
        isMultiAgent: false
      });
    }
  }

  // Build sorted Unique Students list & Lead Sources breakdown for this agent
  const leadSourceStats = {};
  const studentsList = Array.from(studentMap.values())
    .map((s) => {
      if (s.leadSource && s.leadSource !== '-') {
        if (!leadSourceStats[s.leadSource]) {
          leadSourceStats[s.leadSource] = {
            source: s.leadSource,
            students: 0,
            newStudents: 0,
            renewalStudents: 0,
            rev: 0
          };
        }
        leadSourceStats[s.leadSource].students += 1;
        if (s.studentType === 'renewal') leadSourceStats[s.leadSource].renewalStudents += 1;
        else leadSourceStats[s.leadSource].newStudents += 1;
        leadSourceStats[s.leadSource].rev = Math.round((leadSourceStats[s.leadSource].rev + s.totalRevenue) * 100) / 100;
      }
      return {
        studentPhone: s.studentPhone,
        parentPhone: s.parentPhone,
        studentType: s.studentType,
        firstEverDate: s.firstEverDate,
        totalOrdersAllTime: s.totalOrdersAllTime,
        ordersCount: s.ordersCount,
        totalRevenue: s.totalRevenue,
        channels: Array.from(s.channels).join(' + '),
        matchTypes: Array.from(s.matchTypes).join(' + '),
        grades: Array.from(s.grades).join(', ') || '-',
        subjects: Array.from(s.subjects).join(' • ') || '-',
        hasBundle: s.hasBundle,
        leadSource: s.leadSource,
        lastDate: s.lastDate
      };
    })
    .sort((a, b) => b.totalRevenue - a.totalRevenue || b.ordersCount - a.ordersCount);

  let newStudentsCount = 0;
  let renewalStudentsCount = 0;
  const newStuSet = new Set();
  const renStuSet = new Set();
  for (let i = 0; i < directOrders.length; i++) {
    const o = directOrders[i];
    if (o.studentType === 'renewal') renStuSet.add(o.phone !== '-' ? o.phone : o.parentPhone);
    else newStuSet.add(o.phone !== '-' ? o.phone : o.parentPhone);
  }
  for (let i = 0; i < paymentOrders.length; i++) {
    const o = paymentOrders[i];
    if (o.studentType === 'renewal') renStuSet.add(o.phone !== '-' ? o.phone : o.parentPhone);
    else newStuSet.add(o.phone !== '-' ? o.phone : o.parentPhone);
  }
  for (let i = 0; i < parentOrders.length; i++) {
    const o = parentOrders[i];
    if (o.studentType === 'renewal') renStuSet.add(o.phone !== '-' ? o.phone : o.parentPhone);
    else newStuSet.add(o.phone !== '-' ? o.phone : o.parentPhone);
  }
  newStudentsCount = newStuSet.size;
  renewalStudentsCount = renStuSet.size;

  // All Registered Lead Phone Numbers for targetEmpId
  const leadPhones = [];
  if (targetIdx !== -1) {
    Object.entries(phoneToIdx).forEach(([ph, idx]) => {
      if (idx === targetIdx) {
        const st = phoneStats[ph];
        leadPhones.push({
          phone: ph,
          isSubscribed: Boolean(st && st.orders > 0),
          ordersCount: st ? st.orders : 0,
          totalRevenue: st ? st.rev : 0,
          sources: st ? Array.from(st.sources).join(' + ') : '-',
          studentType: st ? st.studentType : null,
          firstEverDate: st ? st.firstEverDate : '-'
        });
      }
    });
  }
  leadPhones.sort((a, b) => b.totalRevenue - a.totalRevenue || b.ordersCount - a.ordersCount);

  const allOrders = [...directOrders, ...paymentOrders, ...parentOrders].sort((a, b) =>
    (b.date || '').localeCompare(a.date || '')
  );

  const fawryDirectRev =
    Math.round(directOrders.filter((o) => o.source === 'Fawry').reduce((acc, o) => acc + o.amount, 0) * 100) / 100;
  const vodaDirectRev =
    Math.round(directOrders.filter((o) => o.source === 'Vodafone').reduce((acc, o) => acc + o.amount, 0) * 100) / 100;
  const parentRev = Math.round(parentOrders.reduce((acc, o) => acc + o.amount, 0) * 100) / 100;
  const paymentRev = Math.round(paymentOrders.reduce((acc, o) => acc + o.amount, 0) * 100) / 100;
  const directTotalRev = Math.round((fawryDirectRev + vodaDirectRev) * 100) / 100;
  const grandTotalRev = Math.round((directTotalRev + paymentRev + parentRev) * 100) / 100;

  const newRevRounded = Math.round(newRev * 100) / 100;
  const renewalRevRounded = Math.round(renewalRev * 100) / 100;
  const bundleRevRounded = Math.round(bundleRev * 100) / 100;
  const singleRevRounded = Math.round(singleRev * 100) / 100;
  const totalUniqueStudents = studentsList.length;
  const denomStudents = newStudentsCount + renewalStudentsCount;
  const newPct = denomStudents > 0 ? Math.round((newStudentsCount / denomStudents) * 1000) / 10 : 0;
  const renewalPct = denomStudents > 0 ? Math.round((renewalStudentsCount / denomStudents) * 1000) / 10 : 0;
  const newRevPct = grandTotalRev > 0 ? Math.round((newRevRounded / grandTotalRev) * 1000) / 10 : 0;
  const renewalRevPct = grandTotalRev > 0 ? Math.round((renewalRevRounded / grandTotalRev) * 1000) / 10 : 0;
  const bundlePct = allOrders.length > 0 ? Math.round((bundleOrdersCount / allOrders.length) * 1000) / 10 : 0;
  const termPct = allOrders.length > 0 ? Math.round((termOrdersCount / allOrders.length) * 1000) / 10 : 0;

  const newARPU = newStudentsCount > 0 ? Math.round(newRevRounded / newStudentsCount) : 0;
  const renewalARPU = renewalStudentsCount > 0 ? Math.round(renewalRevRounded / renewalStudentsCount) : 0;
  const overallARPU = totalUniqueStudents > 0 ? Math.round(grandTotalRev / totalUniqueStudents) : 0;
  const overallAOV = allOrders.length > 0 ? Math.round(grandTotalRev / allOrders.length) : 0;

  let profileBadge = '⚖️ متوازن (New + Renewal)';
  let profileType = 'balanced';
  let profileSummaryAr = 'توزيع متوازن بين استقطاب الطلاب الجدد وتجديد الطلاب الحاليين.';
  if (denomStudents === 0) {
    profileBadge = '⏳ لا توجد اشتراكات بالفترة';
    profileType = 'none';
    profileSummaryAr = 'لم يتم تسجيل اشتراكات لهذا الموظف في الفترة المحددة.';
  } else if (newPct >= 60) {
    profileBadge = '🟢 قوي في الطلاب الجدد (New Hunter)';
    profileType = 'new';
    profileSummaryAr = `أغلب شغله استقطاب طلاب جدد لأول مرة (${newPct}% من طلابه New بإيراد ${Math.round(newRevRounded).toLocaleString()} ج).`;
  } else if (renewalPct >= 60) {
    profileBadge = '🔵 قوي في التجديدات (Renewal Specialist)';
    profileType = 'renewal';
    profileSummaryAr = `أغلب شغله متابعة وتجديد طلاب قدامى (${renewalPct}% من طلابه Renewal بإيراد ${Math.round(renewalRevRounded).toLocaleString()} ج).`;
  }

  const topGrades = Object.values(gradeStats)
    .sort((a, b) => b.orders - a.orders || b.rev - a.rev)
    .slice(0, 5);
  const topSubjects = Object.values(subjectStats)
    .sort((a, b) => b.orders - a.orders || b.rev - a.rev)
    .slice(0, 5);
  const topLeadSources = Object.values(leadSourceStats)
    .sort((a, b) => b.students - a.students || b.rev - a.rev)
    .slice(0, 5);

  return {
    employeeId: targetEmpId,
    employeeName: String(empNames[targetEmpId] || '').trim() || targetEmpId,
    totalLeads: Number(empCounts[targetEmpId]) || leadPhones.length,
    directOrdersCount: directOrders.length,
    directFawryCount: directOrders.filter((o) => o.source === 'Fawry').length,
    directFawryRev: fawryDirectRev,
    directVodaCount: directOrders.filter((o) => o.source === 'Vodafone').length,
    directVodaRev: vodaDirectRev,
    directTotalRev,
    paymentOrdersCount: paymentOrders.length,
    paymentTotalRev: paymentRev,
    paymentCodeOrdersCount: paymentOrders.length,
    paymentCodeTotalRev: paymentRev,
    parentOrdersCount: parentOrders.length,
    parentTotalRev: parentRev,
    grandTotalRev,
    // New vs Renewal & Sales Activity Profile
    newStudentsCount,
    renewalStudentsCount,
    totalUniqueStudents,
    newOrdersCount,
    renewalOrdersCount,
    newRev: newRevRounded,
    renewalRev: renewalRevRounded,
    newPct,
    renewalPct,
    newRevPct,
    renewalRevPct,
    newARPU,
    renewalARPU,
    overallARPU,
    overallAOV,
    profileBadge,
    profileType,
    profileSummaryAr,
    bundleOrdersCount,
    bundleRev: bundleRevRounded,
    singleOrdersCount,
    singleRev: singleRevRounded,
    bundlePct,
    termOrdersCount,
    monthlyOrdersCount,
    termPct,
    topGrades,
    topSubjects,
    topLeadSources,
    studentsList,
    allOrders,
    directOrders,
    paymentOrders,
    parentOrders,
    leadPhones
  };
}

// ============================================================================
// PRODUCT, BUNDLES, MARKET BASKET & CROSS-SELL INTELLIGENCE ENGINE
// ============================================================================

export const GRADE_META = {
  J4: { code: 'J4', label: 'J4 (رابعة ابتدائي)', stage: 'Primary (ابتدائي)', order: 1 },
  J5: { code: 'J5', label: 'J5 (خامسة ابتدائي)', stage: 'Primary (ابتدائي)', order: 2 },
  J6: { code: 'J6', label: 'J6 (سادسة ابتدائي)', stage: 'Primary (ابتدائي)', order: 3 },
  M1: { code: 'M1', label: 'M1 (أولى إعدادي)', stage: 'Prep (إعدادي)', order: 4 },
  M2: { code: 'M2', label: 'M2 (تانية إعدادي)', stage: 'Prep (إعدادي)', order: 5 },
  M3: { code: 'M3', label: 'M3 (تالتة إعدادي)', stage: 'Prep (إعدادي)', order: 6 },
  S1: { code: 'S1', label: 'S1 (أولى ثانوي)', stage: 'Secondary (ثانوي)', order: 7 },
  S2: { code: 'S2', label: 'S2 (تانية ثانوي)', stage: 'Secondary (ثانوي)', order: 8 },
  S3: { code: 'S3', label: 'S3 (تالتة ثانوي)', stage: 'Secondary (ثانوي)', order: 9 }
};

const TRACK_SPLIT_SUBJECT_MAP = {
  SCIENCE: { AR: 'علوم (عربي)', EN: 'Science (ساينس - لغات)' },
  MATH: { AR: 'رياضيات (عربي)', EN: 'Math (ماث - لغات)' },
  MATHS: { AR: 'رياضيات (عربي)', EN: 'Math (ماث - لغات)' },
  'MATH C1': { AR: 'رياضيات (عربي)', EN: 'Math (ماث - لغات)' },
  'PURE MATH': { AR: 'رياضة بحتة (عربي)', EN: 'Pure Math (بحتة - لغات)' },
  'APPLIED MATH': { AR: 'رياضة تطبيقية (عربي)', EN: 'Applied Math (تطبيقية - لغات)' },
  'INTEGRATED SCIENCE': { AR: 'علوم متكاملة (عربي)', EN: 'Integrated Science (علوم متكاملة - لغات)' },
  'INTEGRATED SCIENCES': { AR: 'علوم متكاملة (عربي)', EN: 'Integrated Science (علوم متكاملة - لغات)' },
  PHYSICS: { AR: 'فيزياء (عربي)', EN: 'Physics (فيزياء - لغات)' },
  'PHYSICS C1': { AR: 'فيزياء (عربي)', EN: 'Physics (فيزياء - لغات)' },
  CHEMISTRY: { AR: 'كيمياء (عربي)', EN: 'Chemistry (كيمياء - لغات)' },
  BIOLOGY: { AR: 'أحياء (عربي)', EN: 'Biology (أحياء - لغات)' },
  STATISTICS: { AR: 'إحصاء (عربي)', EN: 'Statistics (إحصاء - لغات)' }
};

const INTEL_SUBJECT_MAP = {
  ARABIC: 'Arabic (عربي)',
  ENGLISH: 'English (إنجليزي)',
  'SOCIAL STUDIES': 'Social Studies (دراسات)',
  HISTORY: 'History (تاريخ)',
  'HISTORY C1': 'History (تاريخ)',
  GEOGRAPHY: 'Geography (جغرافيا)',
  PHILOSOPHY: 'Philosophy (فلسفة)',
  PSYCHOLOGY: 'Psychology (علم نفس)',
  FRENCH: 'French (فرنساوي)',
  DEUTSCH: 'German (ألماني)',
  GERMAN: 'German (ألماني)',
  'ALL SUBJECTS': 'All Subjects Bundle (باقة شاملة)'
};

export function normalizeIntelSubject(raw, isBundle = false, track = 'AR') {
  if (isBundle) return 'All Subjects Bundle (باقة شاملة)';
  if (!raw) return 'All Subjects Bundle (باقة شاملة)';
  const u = String(raw)
    .trim()
    .toUpperCase()
    .replace(/\s+C\d+$/i, '')
    .trim();
  if (!u || u === 'NAN' || u === 'NONE') return 'All Subjects Bundle (باقة شاملة)';
  if (TRACK_SPLIT_SUBJECT_MAP[u]) {
    return track === 'EN' ? TRACK_SPLIT_SUBJECT_MAP[u].EN : TRACK_SPLIT_SUBJECT_MAP[u].AR;
  }
  return INTEL_SUBJECT_MAP[u] || String(raw).trim();
}

const AR_TRACK_ONLY_SUBJECTS = new Set(Object.values(TRACK_SPLIT_SUBJECT_MAP).map((x) => x.AR));
const EN_TRACK_ONLY_SUBJECTS = new Set(Object.values(TRACK_SPLIT_SUBJECT_MAP).map((x) => x.EN));

const SECOND_LANG_SET = new Set(['French (فرنساوي)', 'German (ألماني)']);
const BIO_SUBJECT_SET = new Set(['أحياء (عربي)', 'Biology (أحياء - لغات)']);
const PURE_MATH_SUBJECT_SET = new Set(['رياضة بحتة (عربي)', 'Pure Math (بحتة - لغات)']);
const APPLIED_MATH_SUBJECT_SET = new Set(['رياضة تطبيقية (عربي)', 'Applied Math (تطبيقية - لغات)']);
const GEN_MATH_SUBJECT_SET = new Set(['رياضيات (عربي)', 'Math (ماث - لغات)']);
const PHYS_SUBJECT_SET = new Set(['فيزياء (عربي)', 'Physics (فيزياء - لغات)']);
const CHEM_SUBJECT_SET = new Set(['كيمياء (عربي)', 'Chemistry (كيمياء - لغات)']);
const ART_ONLY_S3_SET = new Set(['History (تاريخ)', 'Geography (جغرافيا)', 'إحصاء (عربي)', 'Statistics (إحصاء - لغات)']);
const SCI_ONLY_S2_SET = new Set([...CHEM_SUBJECT_SET, ...APPLIED_MATH_SUBJECT_SET]);
const SCI_ONLY_S3_SET = new Set([
  ...PHYS_SUBJECT_SET,
  ...CHEM_SUBJECT_SET,
  ...BIO_SUBJECT_SET,
  ...PURE_MATH_SUBJECT_SET,
  ...APPLIED_MATH_SUBJECT_SET
]);

const GRADE_ALLOWED_SUBJECTS = {
  J4: new Set(['Arabic (عربي)', 'English (إنجليزي)', 'Social Studies (دراسات)', 'علوم (عربي)', 'Science (ساينس - لغات)', 'رياضيات (عربي)', 'Math (ماث - لغات)']),
  J5: new Set(['Arabic (عربي)', 'English (إنجليزي)', 'Social Studies (دراسات)', 'علوم (عربي)', 'Science (ساينس - لغات)', 'رياضيات (عربي)', 'Math (ماث - لغات)']),
  J6: new Set(['Arabic (عربي)', 'English (إنجليزي)', 'Social Studies (دراسات)', 'علوم (عربي)', 'Science (ساينس - لغات)', 'رياضيات (عربي)', 'Math (ماث - لغات)']),
  M1: new Set(['Arabic (عربي)', 'English (إنجليزي)', 'Social Studies (دراسات)', 'علوم (عربي)', 'Science (ساينس - لغات)', 'رياضيات (عربي)', 'Math (ماث - لغات)']),
  M2: new Set(['Arabic (عربي)', 'English (إنجليزي)', 'Social Studies (دراسات)', 'علوم (عربي)', 'Science (ساينس - لغات)', 'رياضيات (عربي)', 'Math (ماث - لغات)']),
  M3: new Set(['Arabic (عربي)', 'English (إنجليزي)', 'Social Studies (دراسات)', 'علوم (عربي)', 'Science (ساينس - لغات)', 'رياضيات (عربي)', 'Math (ماث - لغات)']),
  S1: new Set([
    'Arabic (عربي)', 'English (إنجليزي)', 'French (فرنساوي)', 'German (ألماني)',
    'History (تاريخ)', 'Philosophy (فلسفة)',
    'رياضيات (عربي)', 'Math (ماث - لغات)', 'علوم متكاملة (عربي)', 'Integrated Science (علوم متكاملة - لغات)'
  ]),
  S2: new Set([
    'Arabic (عربي)', 'English (إنجليزي)', 'French (فرنساوي)', 'German (ألماني)',
    'History (تاريخ)', 'Geography (جغرافيا)', 'Psychology (علم نفس)',
    'رياضيات (عربي)', 'Math (ماث - لغات)',
    'رياضة بحتة (عربي)', 'Pure Math (بحتة - لغات)', 'رياضة تطبيقية (عربي)', 'Applied Math (تطبيقية - لغات)',
    'فيزياء (عربي)', 'Physics (فيزياء - لغات)', 'كيمياء (عربي)', 'Chemistry (كيمياء - لغات)'
  ]),
  S3: new Set([
    'Arabic (عربي)', 'English (إنجليزي)', 'French (فرنساوي)', 'German (ألماني)',
    'History (تاريخ)', 'Geography (جغرافيا)', 'إحصاء (عربي)', 'Statistics (إحصاء - لغات)',
    'فيزياء (عربي)', 'Physics (فيزياء - لغات)', 'كيمياء (عربي)', 'Chemistry (كيمياء - لغات)',
    'أحياء (عربي)', 'Biology (أحياء - لغات)',
    'رياضة بحتة (عربي)', 'Pure Math (بحتة - لغات)', 'رياضة تطبيقية (عربي)', 'Applied Math (تطبيقية - لغات)'
  ])
};

export const TRACK_LABELS = {
  AR: { ar: 'عربي (AR)', en: 'Arabic (AR)' },
  EN: { ar: 'لغات (EN)', en: 'Languages (EN)' },
  Shared: { ar: 'مشترك (AR/EN)', en: 'Shared (AR/EN)' }
};

export const STREAM_LABELS = {
  General: { ar: 'عام', en: 'General' },
  Shared: { ar: 'مشترك بين الشعب', en: 'Shared Streams' },
  Baccalaureate: { ar: 'بكالوريا', en: 'Baccalaureate' },
  Scientific: { ar: 'علمي', en: 'Scientific' },
  Art: { ar: 'أدبي', en: 'Literary (Art)' },
  SciBio: { ar: 'علمي علوم', en: 'Sci-Bio' },
  SciMath: { ar: 'علمي رياضة', en: 'Sci-Math' },
  SciCommon: { ar: 'علمي (علوم/رياضة)', en: 'Scientific (Common)' }
};

function detectSectionStream(grade, secUpper) {
  if (grade === 'S2') {
    if (secUpper.includes('BAC') || /\bBC\b/.test(secUpper)) return 'Baccalaureate';
    if (/\bART\b/.test(secUpper)) return 'Art';
    if (secUpper.includes('SCIENTIFIC') || /\bSC\b/.test(secUpper)) return 'Scientific';
    return 'Shared';
  }
  if (grade === 'S3') {
    if (/\bART\b/.test(secUpper)) return 'Art';
    if (secUpper.includes('SC SCN') || secUpper.includes('SC-SCN') || secUpper.includes('SCIENCE')) return 'SciBio';
    if (secUpper.includes('SC MTH') || secUpper.includes('SC-MTH') || secUpper.includes('MATH')) return 'SciMath';
    if ((/\bAR\b/.test(secUpper) || /\bEN\b/.test(secUpper)) && secUpper.includes('SHARED')) return 'SciCommon';
    return 'Shared';
  }
  return 'General';
}

function getItemsetAcademicContext(grade, items) {
  const hasAR = items.some((s) => AR_TRACK_ONLY_SUBJECTS.has(s));
  const hasEN = items.some((s) => EN_TRACK_ONLY_SUBJECTS.has(s));
  const track = hasAR ? 'AR' : hasEN ? 'EN' : 'Shared';

  let stream = 'General';
  if (grade === 'S2') {
    if (items.some((s) => GEN_MATH_SUBJECT_SET.has(s))) stream = 'Baccalaureate';
    else if (items.some((s) => SCI_ONLY_S2_SET.has(s))) stream = 'Scientific';
    else if (items.includes('Geography (جغرافيا)')) stream = 'Art';
    else if (items.includes('Psychology (علم نفس)')) stream = 'ArtOrBac';
    else if (items.some((s) => PHYS_SUBJECT_SET.has(s))) stream = 'SciOrBac';
    else if (items.some((s) => PURE_MATH_SUBJECT_SET.has(s))) stream = 'SciOrArt';
    else stream = 'Shared';
  } else if (grade === 'S3') {
    if (items.some((s) => ART_ONLY_S3_SET.has(s))) stream = 'Art';
    else if (items.some((s) => BIO_SUBJECT_SET.has(s))) stream = 'SciBio';
    else if (items.some((s) => PURE_MATH_SUBJECT_SET.has(s) || APPLIED_MATH_SUBJECT_SET.has(s))) stream = 'SciMath';
    else if (items.some((s) => PHYS_SUBJECT_SET.has(s) || CHEM_SUBJECT_SET.has(s))) stream = 'SciCommon';
    else stream = 'Shared';
  }
  return { track, stream };
}

function isBasketInItemsetCohort(basket, itemTrack, itemStream) {
  if (itemTrack === 'AR' && basket.track === 'EN') return false;
  if (itemTrack === 'EN' && basket.track === 'AR') return false;
  if (basket.grade === 'S2') {
    if (itemStream === 'Baccalaureate' && basket.stream !== 'Baccalaureate' && basket.stream !== 'Shared') return false;
    if (itemStream === 'Scientific' && basket.stream !== 'Scientific' && basket.stream !== 'Shared') return false;
    if (itemStream === 'Art' && basket.stream !== 'Art' && basket.stream !== 'Shared') return false;
    if (itemStream === 'ArtOrBac' && basket.stream === 'Scientific') return false;
    if (itemStream === 'SciOrBac' && basket.stream === 'Art') return false;
    if (itemStream === 'SciOrArt' && basket.stream === 'Baccalaureate') return false;
  } else if (basket.grade === 'S3') {
    if (itemStream === 'Art' && basket.stream !== 'Art' && basket.stream !== 'Shared') return false;
    if (itemStream === 'SciBio' && basket.stream !== 'SciBio' && basket.stream !== 'SciCommon' && basket.stream !== 'Shared') return false;
    if (itemStream === 'SciMath' && basket.stream !== 'SciMath' && basket.stream !== 'SciCommon' && basket.stream !== 'Shared') return false;
    if (itemStream === 'SciCommon' && basket.stream === 'Art') return false;
  }
  return true;
}

export function parseStructuredProductCode(itemStr) {
  if (!itemStr) return null;
  const parts = String(itemStr)
    .split('-')
    .map((p) => p.trim());
  if (parts.length < 6) return null;
  const gRaw = parts[0].toUpperCase();
  const grade = GRADE_META[gRaw] ? gRaw : 'Other';
  const tRaw = parts[1].toUpperCase();
  const track = /\bEN\b/.test(tRaw) ? 'EN' : /\bAR\b/.test(tRaw) ? 'AR' : 'Shared';
  const stream = detectSectionStream(grade, String(itemStr).toUpperCase());
  const durRaw = parts[2].toLowerCase();
  const duration =
    durRaw === 'term' ? 'Term' : durRaw === 'year' ? 'Year' : durRaw === 'quarter' ? 'Quarter' : 'Month';
  const isBundle = parts[3].toLowerCase() === 'bundle' || parts.slice(5).join('-').toUpperCase() === 'ALL SUBJECTS';
  const pkgType = isBundle ? 'Bundle' : 'Single';
  const tier = parts[4].toLowerCase() === 'class' ? 'Class / Follow-up' : 'Content';
  const subjRaw = parts.slice(5).join('-').trim();
  const subject = normalizeIntelSubject(subjRaw, isBundle, track);
  return {
    grade,
    track,
    stream,
    duration,
    pkgType,
    tier,
    subject,
    request: 'COMPLETED'
  };
}

export function parseVodafoneIntelRow(sec, pkg, sbj, reqT) {
  const secS = String(sec || '').trim();
  const pkgS = String(pkg || '').trim();
  const sbjS = String(sbj || '').trim();
  const reqS = String(reqT || 'COMPLETED').trim().toUpperCase();

  const structured = parseStructuredProductCode(pkgS);
  if (structured) {
    structured.request = reqS || 'COMPLETED';
    return structured;
  }

  const secU = secS.toUpperCase();
  const gMatch = secU.match(/\b(J[4-6]|M[1-3]|S[1-3])\b/);
  const grade = gMatch && GRADE_META[gMatch[1]] ? gMatch[1] : 'Other';
  // Strict word-boundary track check so "-ART" never matches "AR" and "S3-AR-SHARED" keeps "AR"
  const track = /\bEN\b/.test(secU) ? 'EN' : /\bAR\b/.test(secU) ? 'AR' : 'Shared';
  const stream = detectSectionStream(grade, secU);

  const pkgL = pkgS.toLowerCase();
  const duration = pkgL.includes('term')
    ? 'Term'
    : pkgL.includes('year')
    ? 'Year'
    : pkgL.includes('quarter')
    ? 'Quarter'
    : 'Month';
  const tier = pkgL.includes('follow') || pkgL.includes('class') ? 'Class / Follow-up' : 'Content';
  const isSingle = pkgL.includes('subject') || (Boolean(sbjS) && sbjS.toUpperCase() !== 'ALL SUBJECTS');
  const pkgType = isSingle ? 'Single' : 'Bundle';
  const subject = normalizeIntelSubject(sbjS, pkgType === 'Bundle', track);

  return {
    grade,
    track,
    stream,
    duration,
    pkgType,
    tier,
    subject,
    request: reqS || 'COMPLETED'
  };
}

export async function processIntelPaymentAndLeadsInBrowser(
  db,
  { unifiedPaymentFile, leadsFile, paymentMode = 'replace' }
) {
  const { db: updatedDb } = await processUploadedFilesInBrowser(db, {
    leadsFile,
    unifiedPaymentFile,
    paymentMode
  });
  return updatedDb;
}

export function computeProductAndCrossSellIntelligence(
  rawDb,
  { startDate = '', endDate = '', selectedGrade = 'ALL' } = {}
) {
  const db = rawDb?.intel_override || rawDb || {};
  const intelPayments = Array.isArray(db.intel_payments) ? db.intel_payments : [];
  const empList = db.emp_list || [];
  const empNames = db.emp_names || {};
  const empCounts = db.emp_counts || {};
  const phoneToIdx = db.phone_to_idx || {};
  const parentMap = db.parent_map || {};
  const gradeLeads = db.grade_leads || {};

  // Step 0: Collect subscribedStudentPhones in period for accurate 3-stage agent attribution
  const subscribedStudentPhones = buildSubscribedStudentPhonesSet(intelPayments, startDate, endDate);
  const resolveUniqueCrmParent = createUniqueParentResolver(parentMap, empList, subscribedStudentPhones);

  // Unified normalized transactions list from Payment.xlsx (intel_payments)
  const transactions = [];

  for (let i = 0; i < intelPayments.length; i++) {
    const [stPh, parPh, sec, pkg, sbj, amt, dt, meth, reqT] = intelPayments[i];
    if (startDate && (!dt || dt < startDate)) continue;
    if (endDate && (!dt || dt > endDate)) continue;
    const val = Math.round((Number(amt) || 0) * 100) / 100;
    const parsed = parseVodafoneIntelRow(sec, pkg, sbj, reqT);
    if (parsed.request === 'REFUNDED') continue;
    if (selectedGrade !== 'ALL' && parsed.grade !== selectedGrade) continue;

    // Primary Identity: Student Phone (رقم الطالب هو الأساس)
    const studentPhone = stPh || parPh || `intel_anon_${i}`;
    const parentPhone = parPh || '';

    const { empId } = resolveIntelRowAgent(
      stPh,
      parPh,
      meth,
      phoneToIdx,
      empList,
      subscribedStudentPhones,
      resolveUniqueCrmParent
    );

    transactions.push({
      uid: `ip_${i}`,
      source: meth === 'Fawry' ? 'Fawry' : 'Vodafone',
      studentPhone,
      parentPhone,
      studentName: '',
      date: dt || '',
      amount: val,
      grade: parsed.grade,
      track: parsed.track,
      stream: parsed.stream || 'General',
      duration: parsed.duration,
      pkgType: parsed.pkgType,
      tier: parsed.tier,
      subject: parsed.subject,
      request: parsed.request,
      empId: empId || null,
      empName: empId ? String(empNames[empId] || '').trim() || empId : 'Unmatched'
    });
  }

  // Group into Student-Grade Baskets (by studentPhone + grade) so different grades on the same phone never merge
  // Keep uniquePhonesSet strictly by studentPhone so KPI Unique Students & ARPU never inflate
  const basketsMap = new Map();
  const uniquePhonesSet = new Set();
  let totalRevenue = 0;
  let monthOrders = 0;
  let monthRev = 0;
  let termOrders = 0;
  let termRev = 0;
  let yearOrders = 0;
  let yearRev = 0;
  let yearOnlyOrders = 0;
  let yearOnlyRev = 0;
  let quarterOrders = 0;
  let quarterRev = 0;
  let singleOrders = 0;
  let singleRev = 0;
  let bundleOrders = 0;
  let bundleRev = 0;
  let contentOrders = 0;
  let contentRev = 0;
  let classOrders = 0;
  let classRev = 0;
  let upgradeOrders = 0;
  let upgradeRev = 0;

  for (let i = 0; i < transactions.length; i++) {
    const tx = transactions[i];
    uniquePhonesSet.add(tx.studentPhone);
    totalRevenue += tx.amount;

    if (tx.duration === 'Term') {
      termOrders += 1;
      termRev += tx.amount;
    } else if (tx.duration === 'Year') {
      yearOrders += 1;
      yearRev += tx.amount;
      yearOnlyOrders += 1;
      yearOnlyRev += tx.amount;
    } else if (tx.duration === 'Quarter') {
      yearOrders += 1;
      yearRev += tx.amount;
      quarterOrders += 1;
      quarterRev += tx.amount;
    } else {
      monthOrders += 1;
      monthRev += tx.amount;
    }

    if (tx.pkgType === 'Bundle') {
      bundleOrders += 1;
      bundleRev += tx.amount;
    } else {
      singleOrders += 1;
      singleRev += tx.amount;
    }

    if (tx.tier === 'Class / Follow-up') {
      classOrders += 1;
      classRev += tx.amount;
    } else {
      contentOrders += 1;
      contentRev += tx.amount;
    }

    if (tx.request === 'UPGRADE') {
      upgradeOrders += 1;
      upgradeRev += tx.amount;
    }

    const basketKey = `${tx.studentPhone}|${tx.grade}`;
    let b = basketsMap.get(basketKey);
    if (!b) {
      b = {
        studentPhone: tx.studentPhone,
        parentPhone: tx.parentPhone || '',
        studentName: tx.studentName || '',
        grade: tx.grade,
        tracksSet: new Set(),
        streamsSet: new Set(),
        track: tx.track,
        stream: tx.stream || 'General',
        empId: tx.empId,
        empName: tx.empName,
        totalPaid: 0,
        ordersCount: 0,
        singleSubjectsSet: new Set(),
        allSubjectsSet: new Set(),
        durationsSet: new Set(),
        pkgTypesSet: new Set(),
        tiersSet: new Set(),
        sourcesSet: new Set(),
        hasBundle: false,
        hasTerm: false,
        hasUpgrade: false,
        latestDate: tx.date || ''
      };
      basketsMap.set(basketKey, b);
    }
    if (!b.studentName && tx.studentName) b.studentName = tx.studentName;
    if (!b.parentPhone && tx.parentPhone && tx.parentPhone !== tx.studentPhone) b.parentPhone = tx.parentPhone;
    if (tx.track && tx.track !== 'Shared') b.tracksSet.add(tx.track);
    if (AR_TRACK_ONLY_SUBJECTS.has(tx.subject)) b.tracksSet.add('AR');
    if (EN_TRACK_ONLY_SUBJECTS.has(tx.subject)) b.tracksSet.add('EN');
    if (tx.stream && tx.stream !== 'General' && tx.stream !== 'Shared') b.streamsSet.add(tx.stream);
    if (!b.empId && tx.empId) {
      b.empId = tx.empId;
      b.empName = tx.empName;
    }
    b.totalPaid = Math.round((b.totalPaid + tx.amount) * 100) / 100;
    b.ordersCount += 1;
    b.allSubjectsSet.add(tx.subject);
    if (tx.pkgType === 'Single' && tx.subject !== 'All Subjects Bundle (باقة شاملة)') {
      b.singleSubjectsSet.add(tx.subject);
    }
    if (tx.pkgType === 'Bundle') b.hasBundle = true;
    if (tx.duration === 'Term' || tx.duration === 'Year') b.hasTerm = true;
    if (tx.request === 'UPGRADE') b.hasUpgrade = true;
    b.durationsSet.add(tx.duration);
    b.pkgTypesSet.add(tx.pkgType);
    b.tiersSet.add(tx.tier);
    b.sourcesSet.add(tx.source);
    if (tx.date && tx.date > b.latestDate) b.latestDate = tx.date;
  }

  const allBaskets = Array.from(basketsMap.values()).map((b) => {
    const resolvedTrack =
      b.tracksSet.has('AR') && b.tracksSet.has('EN')
        ? 'AR/EN (تعارض)'
        : b.tracksSet.has('EN')
        ? 'EN'
        : b.tracksSet.has('AR')
        ? 'AR'
        : 'Shared';
    const resolvedStream =
      b.streamsSet.size === 1
        ? Array.from(b.streamsSet)[0]
        : b.streamsSet.size > 1
        ? Array.from(b.streamsSet).join(' / ')
        : b.grade === 'S2' || b.grade === 'S3'
        ? 'Shared'
        : 'General';
    return { ...b, track: resolvedTrack, stream: resolvedStream };
  });

  const totalUniqueStudents = uniquePhonesSet.size;
  const totalTxCount = transactions.length;
  totalRevenue = Math.round(totalRevenue * 100) / 100;
  const avgRevenuePerStudent = totalUniqueStudents > 0 ? Math.round((totalRevenue / totalUniqueStudents) * 100) / 100 : 0;
  const avgOrderValue = totalTxCount > 0 ? Math.round((totalRevenue / totalTxCount) * 100) / 100 : 0;

  const multiSubjectPhonesSet = new Set();
  const multiOrBundlePhonesSet = new Set();
  for (let i = 0; i < allBaskets.length; i++) {
    const b = allBaskets[i];
    const singleCount = b.singleSubjectsSet.size;
    if (singleCount >= 2 && b.track !== 'AR/EN (تعارض)') multiSubjectPhonesSet.add(b.studentPhone);
    if ((singleCount >= 2 && b.track !== 'AR/EN (تعارض)') || b.hasBundle) multiOrBundlePhonesSet.add(b.studentPhone);
  }
  const multiSubjectStudents = multiSubjectPhonesSet.size;
  const multiOrBundleStudents = multiOrBundlePhonesSet.size;

  const avgBasketSize =
    totalUniqueStudents > 0 ? Math.round((totalTxCount / totalUniqueStudents) * 100) / 100 : 0;
  const multiSubjectRate =
    totalUniqueStudents > 0 ? Math.round((multiSubjectStudents / totalUniqueStudents) * 1000) / 10 : 0;
  const multiOrBundleRate =
    totalUniqueStudents > 0 ? Math.round((multiOrBundleStudents / totalUniqueStudents) * 1000) / 10 : 0;

  // ==========================================================================
  // 1. GRADE & SUBJECT POPULARITY TRENDS
  // ==========================================================================
  const gradeStatsMap = {};
  Object.keys(GRADE_META).forEach((g) => {
    gradeStatsMap[g] = {
      grade: g,
      label: GRADE_META[g].label,
      stage: GRADE_META[g].stage,
      order: GRADE_META[g].order,
      totalLeads: Number(gradeLeads[g]) || 0,
      uniqueStudentsSet: new Set(),
      orders: 0,
      revenue: 0,
      bundleOrders: 0,
      singleOrders: 0,
      termOrders: 0,
      monthOrders: 0,
      classOrders: 0,
      contentOrders: 0,
      subjectsMap: {}
    };
  });

  const globalSubjectsMap = {};

  for (let i = 0; i < transactions.length; i++) {
    const tx = transactions[i];
    const g = GRADE_META[tx.grade] ? tx.grade : null;

    // Global subject counter
    if (!globalSubjectsMap[tx.subject]) {
      globalSubjectsMap[tx.subject] = {
        subject: tx.subject,
        isBundle: tx.pkgType === 'Bundle',
        orders: 0,
        revenue: 0,
        studentsSet: new Set(),
        termOrders: 0,
        monthOrders: 0,
        classOrders: 0,
        contentOrders: 0
      };
    }
    const gs = globalSubjectsMap[tx.subject];
    gs.orders += 1;
    gs.revenue = Math.round((gs.revenue + tx.amount) * 100) / 100;
    gs.studentsSet.add(tx.studentPhone);
    if (tx.duration === 'Term' || tx.duration === 'Year') gs.termOrders += 1;
    else gs.monthOrders += 1;
    if (tx.tier === 'Class / Follow-up') gs.classOrders += 1;
    else gs.contentOrders += 1;

    if (!g) continue;
    const st = gradeStatsMap[g];
    st.uniqueStudentsSet.add(tx.studentPhone);
    st.orders += 1;
    st.revenue = Math.round((st.revenue + tx.amount) * 100) / 100;
    if (tx.pkgType === 'Bundle') st.bundleOrders += 1;
    else st.singleOrders += 1;
    if (tx.duration === 'Term' || tx.duration === 'Year') st.termOrders += 1;
    else st.monthOrders += 1;
    if (tx.tier === 'Class / Follow-up') st.classOrders += 1;
    else st.contentOrders += 1;

    if (!st.subjectsMap[tx.subject]) {
      st.subjectsMap[tx.subject] = {
        subject: tx.subject,
        isBundle: tx.pkgType === 'Bundle',
        orders: 0,
        revenue: 0,
        studentsSet: new Set(),
        termOrders: 0,
        monthOrders: 0,
        classOrders: 0,
        contentOrders: 0
      };
    }
    const sb = st.subjectsMap[tx.subject];
    sb.orders += 1;
    sb.revenue = Math.round((sb.revenue + tx.amount) * 100) / 100;
    sb.studentsSet.add(tx.studentPhone);
    if (tx.duration === 'Term' || tx.duration === 'Year') sb.termOrders += 1;
    else sb.monthOrders += 1;
    if (tx.tier === 'Class / Follow-up') sb.classOrders += 1;
    else sb.contentOrders += 1;
  }

  const gradeTrends = Object.values(gradeStatsMap)
    .filter((g) => g.orders > 0 || g.totalLeads > 0)
    .sort((a, b) => b.revenue - a.revenue)
    .map((g) => {
      const uniqueStudents = g.uniqueStudentsSet.size;
      const allRanked = Object.values(g.subjectsMap)
        .map((s) => ({
          subject: s.subject,
          isBundle: s.isBundle,
          orders: s.orders,
          uniqueStudents: s.studentsSet.size,
          revenue: s.revenue,
          shareOfGradeStudentsPct:
            uniqueStudents > 0 ? Math.round((s.studentsSet.size / uniqueStudents) * 1000) / 10 : 0,
          shareOfGradeOrdersPct: g.orders > 0 ? Math.round((s.orders / g.orders) * 1000) / 10 : 0,
          termPct: s.orders > 0 ? Math.round((s.termOrders / s.orders) * 1000) / 10 : 0,
          classPct: s.orders > 0 ? Math.round((s.classOrders / s.orders) * 1000) / 10 : 0
        }))
        .sort((a, b) => b.uniqueStudents - a.uniqueStudents || b.revenue - a.revenue);

      const singleSubjectsRanked = allRanked.filter((s) => !s.isBundle);
      return {
        grade: g.grade,
        label: g.label,
        stage: g.stage,
        order: g.order,
        totalLeads: g.totalLeads,
        uniqueStudents,
        leadConvRate: g.totalLeads > 0 ? Math.round((uniqueStudents / g.totalLeads) * 10000) / 100 : 0,
        orders: g.orders,
        revenue: g.revenue,
        arpu: uniqueStudents > 0 ? Math.round((g.revenue / uniqueStudents) * 100) / 100 : 0,
        bundleOrders: g.bundleOrders,
        singleOrders: g.singleOrders,
        bundlePct: g.orders > 0 ? Math.round((g.bundleOrders / g.orders) * 1000) / 10 : 0,
        termOrders: g.termOrders,
        monthOrders: g.monthOrders,
        termPct: g.orders > 0 ? Math.round((g.termOrders / g.orders) * 1000) / 10 : 0,
        classPct: g.orders > 0 ? Math.round((g.classOrders / g.orders) * 1000) / 10 : 0,
        top1: singleSubjectsRanked[0] || null,
        top2: singleSubjectsRanked[1] || null,
        top3: singleSubjectsRanked[2] || null,
        singleSubjectsRanked,
        allRanked
      };
    });

  const globalSubjectRanking = Object.values(globalSubjectsMap)
    .map((s) => ({
      subject: s.subject,
      isBundle: s.isBundle,
      orders: s.orders,
      uniqueStudents: s.studentsSet.size,
      revenue: s.revenue,
      shareOfStudentsPct:
        totalUniqueStudents > 0 ? Math.round((s.studentsSet.size / totalUniqueStudents) * 1000) / 10 : 0,
      termPct: s.orders > 0 ? Math.round((s.termOrders / s.orders) * 1000) / 10 : 0,
      classPct: s.orders > 0 ? Math.round((s.classOrders / s.orders) * 1000) / 10 : 0
    }))
    .sort((a, b) => b.uniqueStudents - a.uniqueStudents || b.revenue - a.revenue);

  // ==========================================================================
  // 2. MARKET BASKET ANALYSIS (ACADEMICALLY ISOLATED BY GRADE + TRACK + STREAM)
  // ==========================================================================
  // Step 2A: Build raw (studentPhone | grade) single-subject baskets with per-subject revenue
  const rawGradeBasketsMap = new Map();
  let skippedOutOfGradeRows = 0;

  for (let i = 0; i < transactions.length; i++) {
    const tx = transactions[i];
    if (tx.pkgType !== 'Single' || tx.subject === 'All Subjects Bundle (باقة شاملة)') continue;
    const g = GRADE_META[tx.grade] ? tx.grade : 'Other';
    if (g === 'Other') continue;
    if (GRADE_ALLOWED_SUBJECTS[g] && !GRADE_ALLOWED_SUBJECTS[g].has(tx.subject)) {
      skippedOutOfGradeRows += 1;
      continue;
    }

    const key = `${tx.studentPhone}|${g}`;
    let gb = rawGradeBasketsMap.get(key);
    if (!gb) {
      gb = {
        studentPhone: tx.studentPhone,
        grade: g,
        tracksSet: new Set(),
        streamsSet: new Set(),
        singleSubjectsSet: new Set(),
        revBySubj: {},
        totalSinglePaid: 0
      };
      rawGradeBasketsMap.set(key, gb);
    }
    if (tx.track && tx.track !== 'Shared') gb.tracksSet.add(tx.track);
    if (AR_TRACK_ONLY_SUBJECTS.has(tx.subject)) gb.tracksSet.add('AR');
    if (EN_TRACK_ONLY_SUBJECTS.has(tx.subject)) gb.tracksSet.add('EN');
    if (tx.stream && tx.stream !== 'General' && tx.stream !== 'Shared') gb.streamsSet.add(tx.stream);
    gb.singleSubjectsSet.add(tx.subject);
    gb.revBySubj[tx.subject] = Math.round(((gb.revBySubj[tx.subject] || 0) + tx.amount) * 100) / 100;
    gb.totalSinglePaid = Math.round((gb.totalSinglePaid + tx.amount) * 100) / 100;
  }

  // Step 2B: Academic Contradiction Quarantine (eliminates shared-wallet AR+EN, Sci+Lit, Bio+Math, Baccalaureate+Thanaweya collisions)
  const cleanBasketsByGrade = {};
  const gradeSingleStudentCounts = {};
  let allSingleStudentCount = 0;
  const basketQuarantine = {
    totalRawBaskets: rawGradeBasketsMap.size,
    cleanBaskets: 0,
    quarantinedTotal: 0,
    arEnConflict: 0,
    streamConflict: 0,
    secondLangConflict: 0,
    megaWalletConflict: 0,
    skippedOutOfGradeRows
  };

  rawGradeBasketsMap.forEach((gb) => {
    const subArr = Array.from(gb.singleSubjectsSet).sort();
    if (subArr.length === 0) return;

    if (gb.tracksSet.has('AR') && gb.tracksSet.has('EN')) {
      basketQuarantine.arEnConflict += 1;
      basketQuarantine.quarantinedTotal += 1;
      return;
    }
    if (subArr.filter((s) => SECOND_LANG_SET.has(s)).length >= 2) {
      basketQuarantine.secondLangConflict += 1;
      basketQuarantine.quarantinedTotal += 1;
      return;
    }
    const maxLogicalSubj = ['J4', 'J5', 'J6', 'M1', 'M2', 'M3'].includes(gb.grade) ? 5 : 6;
    if (subArr.length > maxLogicalSubj) {
      basketQuarantine.megaWalletConflict += 1;
      basketQuarantine.quarantinedTotal += 1;
      return;
    }

    let resolvedStream = 'General';
    if (gb.grade === 'S2') {
      const hasBac = gb.streamsSet.has('Baccalaureate') || subArr.some((s) => GEN_MATH_SUBJECT_SET.has(s));
      const hasArt = gb.streamsSet.has('Art') || subArr.includes('Geography (جغرافيا)');
      const hasSci = gb.streamsSet.has('Scientific') || subArr.some((s) => SCI_ONLY_S2_SET.has(s));
      const hasPsych = subArr.includes('Psychology (علم نفس)');
      const hasPhys = subArr.some((s) => PHYS_SUBJECT_SET.has(s));
      const hasPureM = subArr.some((s) => PURE_MATH_SUBJECT_SET.has(s));

      if (
        (hasBac && hasSci) ||
        (hasBac && hasArt) ||
        (hasArt && hasSci) ||
        (hasBac && hasPureM) ||
        (hasArt && hasPhys) ||
        (hasPsych && (hasSci || hasPhys))
      ) {
        basketQuarantine.streamConflict += 1;
        basketQuarantine.quarantinedTotal += 1;
        return;
      }

      if (hasBac) resolvedStream = 'Baccalaureate';
      else if (hasArt) resolvedStream = 'Art';
      else if (hasSci) resolvedStream = 'Scientific';
      else resolvedStream = 'Shared';
    } else if (gb.grade === 'S3') {
      const hasArt = gb.streamsSet.has('Art') || subArr.some((s) => ART_ONLY_S3_SET.has(s));
      const hasBio = gb.streamsSet.has('SciBio') || subArr.some((s) => BIO_SUBJECT_SET.has(s));
      const hasMath =
        gb.streamsSet.has('SciMath') ||
        subArr.some((s) => PURE_MATH_SUBJECT_SET.has(s) || APPLIED_MATH_SUBJECT_SET.has(s));
      const hasSciCommon =
        gb.streamsSet.has('SciCommon') ||
        subArr.some((s) => PHYS_SUBJECT_SET.has(s) || CHEM_SUBJECT_SET.has(s));

      if ((hasArt && (hasBio || hasMath || hasSciCommon)) || (hasBio && hasMath)) {
        basketQuarantine.streamConflict += 1;
        basketQuarantine.quarantinedTotal += 1;
        return;
      }

      if (hasArt) resolvedStream = 'Art';
      else if (hasBio) resolvedStream = 'SciBio';
      else if (hasMath) resolvedStream = 'SciMath';
      else if (hasSciCommon) resolvedStream = 'SciCommon';
      else resolvedStream = 'Shared';
    }

    const resolvedTrack = gb.tracksSet.has('EN') ? 'EN' : gb.tracksSet.has('AR') ? 'AR' : 'Shared';
    if (!cleanBasketsByGrade[gb.grade]) cleanBasketsByGrade[gb.grade] = [];
    cleanBasketsByGrade[gb.grade].push({
      grade: gb.grade,
      track: resolvedTrack,
      stream: resolvedStream,
      subArr,
      revBySubj: gb.revBySubj
    });
    gradeSingleStudentCounts[gb.grade] = (gradeSingleStudentCounts[gb.grade] || 0) + 1;
    allSingleStudentCount += 1;
    basketQuarantine.cleanBaskets += 1;
  });

  // Step 2C: Aggregate clean 2-Itemsets & 3-Itemsets with exact per-itemset revenue (no double-counting)
  const pairCountsByCohort = {};
  const tripleCountsByCohort = {};
  const AMBIGUOUS_STREAM_KEYS = new Set(['Shared', 'ArtOrBac', 'SciOrBac', 'SciOrArt']);

  Object.values(cleanBasketsByGrade).forEach((gradeList) => {
    for (let bi = 0; bi < gradeList.length; bi++) {
      const b = gradeList[bi];
      const subjs = b.subArr;
      const g = b.grade;

      if (subjs.length >= 2) {
        for (let j = 0; j < subjs.length; j++) {
          for (let k = j + 1; k < subjs.length; k++) {
            const s1 = subjs[j];
            const s2 = subjs[k];
            const ctx = getItemsetAcademicContext(g, [s1, s2]);
            const streamKey =
              (g === 'S2' || g === 'S3') && AMBIGUOUS_STREAM_KEYS.has(ctx.stream) && b.stream !== 'Shared'
                ? b.stream
                : ctx.stream;
            const pk = `${g}|${ctx.track}|${streamKey}|${s1}|${s2}`;
            if (!pairCountsByCohort[pk]) {
              pairCountsByCohort[pk] = { grade: g, track: ctx.track, stream: streamKey, s1, s2, count: 0, rev: 0 };
            }
            pairCountsByCohort[pk].count += 1;
            const pairRev = (b.revBySubj[s1] || 0) + (b.revBySubj[s2] || 0);
            pairCountsByCohort[pk].rev = Math.round((pairCountsByCohort[pk].rev + pairRev) * 100) / 100;
          }
        }
      }

      if (subjs.length >= 3) {
        for (let j = 0; j < subjs.length; j++) {
          for (let k = j + 1; k < subjs.length; k++) {
            for (let m = k + 1; m < subjs.length; m++) {
              const s1 = subjs[j];
              const s2 = subjs[k];
              const s3 = subjs[m];
              const ctx = getItemsetAcademicContext(g, [s1, s2, s3]);
              const streamKey =
                (g === 'S2' || g === 'S3') && AMBIGUOUS_STREAM_KEYS.has(ctx.stream) && b.stream !== 'Shared'
                  ? b.stream
                  : ctx.stream;
              const tk = `${g}|${ctx.track}|${streamKey}|${s1}|${s2}|${s3}`;
              if (!tripleCountsByCohort[tk]) {
                tripleCountsByCohort[tk] = {
                  grade: g,
                  track: ctx.track,
                  stream: streamKey,
                  s1,
                  s2,
                  s3,
                  count: 0,
                  rev: 0
                };
              }
              tripleCountsByCohort[tk].count += 1;
              const tripleRev = (b.revBySubj[s1] || 0) + (b.revBySubj[s2] || 0) + (b.revBySubj[s3] || 0);
              tripleCountsByCohort[tk].rev = Math.round((tripleCountsByCohort[tk].rev + tripleRev) * 100) / 100;
            }
          }
        }
      }
    }
  });

  // Step 2D: Cached cohort denominator lookup (Grade + Track + Stream) so Support, Confidence, & Lift never mix tracks or streams
  const cohortStatsCache = new Map();
  const getCohortStats = (grade, track, stream) => {
    const ck = `${grade}|${track}|${stream}`;
    if (cohortStatsCache.has(ck)) return cohortStatsCache.get(ck);
    const pool = (cleanBasketsByGrade[grade] || []).filter((b) => isBasketInItemsetCohort(b, track, stream));
    const subjCounts = {};
    const pairCounts = {};
    for (let i = 0; i < pool.length; i++) {
      const subs = pool[i].subArr;
      for (let j = 0; j < subs.length; j++) {
        subjCounts[subs[j]] = (subjCounts[subs[j]] || 0) + 1;
        for (let k = j + 1; k < subs.length; k++) {
          const pk = `${subs[j]}|${subs[k]}`;
          pairCounts[pk] = (pairCounts[pk] || 0) + 1;
        }
      }
    }
    const res = { N: pool.length || 1, subjCounts, pairCounts };
    cohortStatsCache.set(ck, res);
    return res;
  };

  // Minimum threshold to filter out random 1-2 student coincidences (صدف فردية)
  const minPairStudents = totalUniqueStudents >= 5000 ? 10 : 3;
  const minTripleStudents = totalUniqueStudents >= 5000 ? 5 : 2;

  const formatStreamLabel = (grade, stream) => {
    if (grade !== 'S2' && grade !== 'S3') return '';
    return STREAM_LABELS[stream]?.ar || '';
  };

  // Build directional affinity rules & 2-Itemset rows
  const affinityPairs = [];
  Object.values(pairCountsByCohort).forEach((p) => {
    if (p.grade === 'Other') return;
    if (p.count < minPairStudents) return;
    const coh = getCohortStats(p.grade, p.track, p.stream);
    const totalCohort = coh.N;
    const countA = coh.subjCounts[p.s1] || 1;
    const countB = coh.subjCounts[p.s2] || 1;
    const confAtoB = Math.min(100, Math.round((p.count / countA) * 1000) / 10);
    const confBtoA = Math.min(100, Math.round((p.count / countB) * 1000) / 10);
    const supportPct = Math.round((p.count / totalCohort) * 1000) / 10;
    const lift = Math.round(((p.count / countA) / (countB / totalCohort)) * 100) / 100;

    const primaryFrom = confAtoB >= confBtoA ? p.s1 : p.s2;
    const primaryTo = confAtoB >= confBtoA ? p.s2 : p.s1;
    const primaryConf = confAtoB >= confBtoA ? confAtoB : confBtoA;
    const reverseConf = confAtoB >= confBtoA ? confBtoA : confAtoB;
    const trackLabel = TRACK_LABELS[p.track]?.ar || p.track;
    const streamLabel = formatStreamLabel(p.grade, p.stream);

    affinityPairs.push({
      grade: p.grade,
      gradeLabel: GRADE_META[p.grade]?.label || p.grade,
      track: p.track,
      trackLabel,
      stream: p.stream,
      streamLabel,
      contextBadge: streamLabel ? `${trackLabel} • ${streamLabel}` : trackLabel,
      subjectA: p.s1,
      subjectB: p.s2,
      coStudents: p.count,
      gradeSingleStudents: totalCohort,
      cohortStudents: totalCohort,
      studentsA: countA,
      studentsB: countB,
      confAtoB,
      confBtoA,
      primaryFrom,
      primaryTo,
      primaryConf,
      reverseConf,
      supportPct,
      lift,
      combinedRevenue: p.rev,
      statementAtoB: `${confAtoB}% من طلبة ${p.s1} بيشتركوا معاها في ${p.s2}`,
      statementBtoA: `${confBtoA}% من طلبة ${p.s2} بيشتركوا معاها في ${p.s1}`,
      headlineStatement: `${primaryConf}% من طلبة ${primaryFrom} بيشتركوا معاها في ${primaryTo}`
    });
  });

  affinityPairs.sort((a, b) => b.coStudents - a.coStudents || b.primaryConf - a.primaryConf);

  // Build 3-Itemsets evaluating all 3 directional rules (A+B->C, A+C->B, B+C->A) to select the strongest rule + exact Lift
  const affinityTriples = Object.values(tripleCountsByCohort)
    .filter((t) => t.grade !== 'Other' && t.count >= minTripleStudents)
    .map((t) => {
      const coh = getCohortStats(t.grade, t.track, t.stream);
      const totalCohort = coh.N;
      const supportPct = Math.round((t.count / totalCohort) * 1000) / 10;

      const candidates = [
        { from: [t.s1, t.s2], to: t.s3 },
        { from: [t.s1, t.s3], to: t.s2 },
        { from: [t.s2, t.s3], to: t.s1 }
      ].map((cand) => {
        const fSorted = [...cand.from].sort();
        const pairCnt = coh.pairCounts[`${fSorted[0]}|${fSorted[1]}`] || 1;
        const toCnt = coh.subjCounts[cand.to] || 1;
        const conf = Math.min(100, Math.round((t.count / pairCnt) * 1000) / 10);
        const lift = Math.round(((t.count / pairCnt) / (toCnt / totalCohort)) * 100) / 100;
        return { fromA: fSorted[0], fromB: fSorted[1], to: cand.to, pairCnt, conf, lift };
      });
      candidates.sort((a, b) => b.conf - a.conf || b.lift - a.lift);
      const best = candidates[0];
      const trackLabel = TRACK_LABELS[t.track]?.ar || t.track;
      const streamLabel = formatStreamLabel(t.grade, t.stream);

      return {
        grade: t.grade,
        gradeLabel: GRADE_META[t.grade]?.label || t.grade,
        track: t.track,
        trackLabel,
        stream: t.stream,
        streamLabel,
        contextBadge: streamLabel ? `${trackLabel} • ${streamLabel}` : trackLabel,
        subjects: `${t.s1} + ${t.s2} + ${t.s3}`,
        s1: t.s1,
        s2: t.s2,
        s3: t.s3,
        bestFrom: `${best.fromA} + ${best.fromB}`,
        bestTo: best.to,
        coStudents: t.count,
        gradeSingleStudents: totalCohort,
        cohortStudents: totalCohort,
        supportPct,
        confPairToThird: best.conf,
        lift: best.lift,
        combinedRevenue: t.rev,
        statement: `${best.conf}% من طلبة (${best.fromA} + ${best.fromB}) بيكملوا معاهم المادة التالتة (${best.to})`
      };
    })
    .sort((a, b) => b.coStudents - a.coStudents || b.confPairToThird - a.confPairToThird);

  // ==========================================================================
  // 3. CRM SMART POPUP RULES & READY BUNDLES GENERATOR (TRACK & STREAM SAFE)
  // ==========================================================================
  const directionalMap = {}; // key: `${grade}|${track}|${stream}|${triggerSubject}`
  affinityPairs.forEach((p) => {
    const k1 = `${p.grade}|${p.track}|${p.stream}|${p.subjectA}`;
    if (!directionalMap[k1]) directionalMap[k1] = [];
    directionalMap[k1].push({
      grade: p.grade,
      gradeLabel: p.gradeLabel,
      track: p.track,
      stream: p.stream,
      triggerSubject: p.subjectA,
      triggerStudents: p.studentsA,
      targetSubject: p.subjectB,
      confPct: p.confAtoB,
      coStudents: p.coStudents,
      lift: p.lift
    });

    const k2 = `${p.grade}|${p.track}|${p.stream}|${p.subjectB}`;
    if (!directionalMap[k2]) directionalMap[k2] = [];
    directionalMap[k2].push({
      grade: p.grade,
      gradeLabel: p.gradeLabel,
      track: p.track,
      stream: p.stream,
      triggerSubject: p.subjectB,
      triggerStudents: p.studentsB,
      targetSubject: p.subjectA,
      confPct: p.confBtoA,
      coStudents: p.coStudents,
      lift: p.lift
    });
  });

  const crmRules = [];
  Object.values(directionalMap).forEach((arr) => {
    arr.sort((a, b) => b.confPct - a.confPct || b.coStudents - a.coStudents);
    const best = arr[0];
    if (!best || best.coStudents < 2) return;
    const second = arr[1] || null;
    const targetKpi = Math.min(85, Math.max(25, Math.round(best.confPct * 1.25)));
    crmRules.push({
      grade: best.grade,
      gradeLabel: best.gradeLabel,
      track: best.track,
      stream: best.stream,
      triggerSubject: best.triggerSubject,
      triggerStudents: best.triggerStudents,
      recommendedSubject: best.targetSubject,
      confidencePct: best.confPct,
      coStudents: best.coStudents,
      lift: best.lift,
      secondSubject: second ? second.targetSubject : 'All Subjects Bundle (باقة شاملة)',
      secondConfPct: second ? second.confPct : 0,
      suggestedBundleName: second
        ? `باقة الـ 3 مواد (${best.triggerSubject} + ${best.targetSubject} + ${second.targetSubject})`
        : `باقة المادتين (${best.triggerSubject} + ${best.targetSubject})`,
      crmPopupText: `🔔 تنبيه CRM: العميل يحجز [${best.triggerSubject}] في [${best.grade}] — (${best.confPct}% من طلاب هذه المادة يشتركون معها في [${best.targetSubject}]). اقترح عليه إضافة [${best.targetSubject}] الآن${
        second ? ` أو باقة (${best.triggerSubject} + ${best.targetSubject} + ${second.targetSubject})` : ''
      }!`,
      targetAttachRatePct: targetKpi
    });
  });

  crmRules.sort((a, b) => b.coStudents - a.coStudents || b.confidencePct - a.confidencePct);

  // Quick track-and-stream-safe lookup for Next Best Offer per (grade, track, stream, singleSubject)
  const bestOfferLookup = {};
  crmRules.forEach((r) => {
    const exactKey = `${r.grade}|${r.track}|${r.stream}|${r.triggerSubject}`;
    if (!bestOfferLookup[exactKey] || r.confidencePct > bestOfferLookup[exactKey].confidencePct) {
      bestOfferLookup[exactKey] = r;
    }
    const trackKey = `${r.grade}|${r.track}|${r.triggerSubject}`;
    if (!bestOfferLookup[trackKey] || r.coStudents > bestOfferLookup[trackKey].coStudents) {
      bestOfferLookup[trackKey] = r;
    }
    const gradeKey = `${r.grade}|${r.triggerSubject}`;
    if (!bestOfferLookup[gradeKey] || r.coStudents > bestOfferLookup[gradeKey].coStudents) {
      bestOfferLookup[gradeKey] = r;
    }
  });

  // ==========================================================================
  // 4. SALES AGENT DNA & CROSS-SELL LEADERBOARD
  // ==========================================================================
  const agentMap = {};
  for (let i = 0; i < transactions.length; i++) {
    const tx = transactions[i];
    if (!tx.empId) continue;
    if (!agentMap[tx.empId]) {
      agentMap[tx.empId] = {
        employeeId: tx.empId,
        employeeName: tx.empName,
        totalLeads: Number(empCounts[tx.empId]) || 0,
        studentsSet: new Set(),
        studentBasketsMap: new Map(),
        totalOrders: 0,
        totalRevenue: 0,
        bundleOrders: 0,
        bundleRevenue: 0,
        singleOrders: 0,
        singleRevenue: 0,
        termOrders: 0,
        termRevenue: 0,
        monthOrders: 0,
        monthRevenue: 0,
        yearOrders: 0,
        yearRevenue: 0,
        quarterOrders: 0,
        quarterRevenue: 0,
        classOrders: 0,
        contentOrders: 0,
        upgradeOrders: 0,
        gradesCount: {},
        subjectsCount: {}
      };
    }
    const ag = agentMap[tx.empId];
    ag.studentsSet.add(tx.studentPhone);
    ag.totalOrders += 1;
    ag.totalRevenue = Math.round((ag.totalRevenue + tx.amount) * 100) / 100;

    if (tx.pkgType === 'Bundle') {
      ag.bundleOrders += 1;
      ag.bundleRevenue = Math.round((ag.bundleRevenue + tx.amount) * 100) / 100;
    } else {
      ag.singleOrders += 1;
      ag.singleRevenue = Math.round((ag.singleRevenue + tx.amount) * 100) / 100;
    }

    if (tx.duration === 'Term') {
      ag.termOrders += 1;
      ag.termRevenue = Math.round((ag.termRevenue + tx.amount) * 100) / 100;
    } else if (tx.duration === 'Year') {
      ag.yearOrders += 1;
      ag.yearRevenue = Math.round((ag.yearRevenue + tx.amount) * 100) / 100;
    } else if (tx.duration === 'Quarter') {
      ag.quarterOrders += 1;
      ag.quarterRevenue = Math.round((ag.quarterRevenue + tx.amount) * 100) / 100;
    } else {
      ag.monthOrders += 1;
      ag.monthRevenue = Math.round((ag.monthRevenue + tx.amount) * 100) / 100;
    }

    if (tx.tier === 'Class / Follow-up') ag.classOrders += 1;
    else ag.contentOrders += 1;

    if (tx.request === 'UPGRADE') ag.upgradeOrders += 1;

    if (tx.grade && tx.grade !== 'Other') {
      ag.gradesCount[tx.grade] = (ag.gradesCount[tx.grade] || 0) + 1;
    }
    ag.subjectsCount[tx.subject] = (ag.subjectsCount[tx.subject] || 0) + 1;

    if (!ag.studentBasketsMap.has(tx.studentPhone)) {
      ag.studentBasketsMap.set(tx.studentPhone, { singleSubjs: new Set(), hasBundle: false, orders: 0 });
    }
    const sb = ag.studentBasketsMap.get(tx.studentPhone);
    sb.orders += 1;
    if (tx.pkgType === 'Bundle') sb.hasBundle = true;
    else sb.singleSubjs.add(tx.subject);
  }

  const agentDnaRows = Object.values(agentMap)
    .map((ag) => {
      const uniqueStudents = ag.studentsSet.size;
      let multiSubjStudents = 0;
      let crossSoldOrBundleStudents = 0;
      ag.studentBasketsMap.forEach((sb) => {
        if (sb.singleSubjs.size >= 2) multiSubjStudents += 1;
        if (sb.singleSubjs.size >= 2 || sb.hasBundle) crossSoldOrBundleStudents += 1;
      });

      const arpu = uniqueStudents > 0 ? Math.round((ag.totalRevenue / uniqueStudents) * 100) / 100 : 0;
      const basketSize = uniqueStudents > 0 ? Math.round((ag.totalOrders / uniqueStudents) * 100) / 100 : 0;
      const multiSubjectRatePct =
        uniqueStudents > 0 ? Math.round((multiSubjStudents / uniqueStudents) * 1000) / 10 : 0;
      const crossSellSuccessPct =
        uniqueStudents > 0 ? Math.round((crossSoldOrBundleStudents / uniqueStudents) * 1000) / 10 : 0;
      const bundlePct = ag.totalOrders > 0 ? Math.round((ag.bundleOrders / ag.totalOrders) * 1000) / 10 : 0;
      const singlePct = ag.totalOrders > 0 ? Math.round((ag.singleOrders / ag.totalOrders) * 1000) / 10 : 0;
      const termPct = ag.totalOrders > 0 ? Math.round((ag.termOrders / ag.totalOrders) * 1000) / 10 : 0;
      const monthPct = ag.totalOrders > 0 ? Math.round((ag.monthOrders / ag.totalOrders) * 1000) / 10 : 0;
      const yearPct = ag.totalOrders > 0 ? Math.round((ag.yearOrders / ag.totalOrders) * 1000) / 10 : 0;
      const quarterPct = ag.totalOrders > 0 ? Math.round((ag.quarterOrders / ag.totalOrders) * 1000) / 10 : 0;
      const longTermPct = Math.round((termPct + yearPct) * 10) / 10;
      const classPct = ag.totalOrders > 0 ? Math.round((ag.classOrders / ag.totalOrders) * 1000) / 10 : 0;
      const contentPct = ag.totalOrders > 0 ? Math.round((ag.contentOrders / ag.totalOrders) * 1000) / 10 : 0;

      const topGradeEntry = Object.entries(ag.gradesCount).sort((a, b) => b[1] - a[1])[0];
      const topSubjectEntry = Object.entries(ag.subjectsCount).sort((a, b) => b[1] - a[1])[0];

      let dnaBadge = 'مبيعات مواد منفردة (Single-Subject)';
      if (bundlePct >= 30 && longTermPct >= 40) {
        dnaBadge = 'تميز مزدوج: باقات واشتراكات طويلة (Bundle & Long-Term)';
      } else if (bundlePct >= 25) {
        dnaBadge = 'متخصص باقات شاملة (Full Bundle Specialist)';
      } else if (longTermPct >= 48) {
        dnaBadge = 'متخصص اشتراكات فصلية وسنوية (Term & Annual)';
      } else if (multiSubjectRatePct >= 28 || basketSize >= 1.75) {
        dnaBadge = 'متميز في البيع المتعدد (Cross-Sell Specialist)';
      }

      return {
        employeeId: ag.employeeId,
        employeeName: ag.employeeName,
        totalLeads: ag.totalLeads,
        uniqueStudents,
        totalOrders: ag.totalOrders,
        totalRevenue: ag.totalRevenue,
        arpu,
        basketSize,
        multiSubjStudents,
        multiSubjectRatePct,
        crossSoldOrBundleStudents,
        crossSellSuccessPct,
        bundleOrders: ag.bundleOrders,
        bundleRevenue: ag.bundleRevenue,
        singleOrders: ag.singleOrders,
        singleRevenue: ag.singleRevenue,
        bundlePct,
        singlePct,
        termOrders: ag.termOrders,
        termRevenue: ag.termRevenue,
        termPct,
        monthOrders: ag.monthOrders,
        monthRevenue: ag.monthRevenue,
        monthPct,
        yearOrders: ag.yearOrders,
        yearRevenue: ag.yearRevenue,
        yearPct,
        quarterOrders: ag.quarterOrders,
        quarterRevenue: ag.quarterRevenue,
        quarterPct,
        longTermPct,
        classOrders: ag.classOrders,
        contentOrders: ag.contentOrders,
        classPct,
        contentPct,
        upgradeOrders: ag.upgradeOrders,
        topGrade: topGradeEntry ? topGradeEntry[0] : '-',
        topGradeCount: topGradeEntry ? topGradeEntry[1] : 0,
        topSubject: topSubjectEntry ? topSubjectEntry[0] : '-',
        topSubjectCount: topSubjectEntry ? topSubjectEntry[1] : 0,
        dnaBadge
      };
    })
    .sort((a, b) => b.totalRevenue - a.totalRevenue);

  // ==========================================================================
  // 5. HOT UPSELL CANDIDATES & STUDENT BASKETS LIST
  // ==========================================================================
  const studentBasketsList = [];
  const hotUpsellList = [];

  for (let i = 0; i < allBaskets.length; i++) {
    const b = allBaskets[i];
    const singleArr = Array.from(b.singleSubjectsSet);
    const allSubjArr = Array.from(b.allSubjectsSet);
    let nextBestOffer = 'مشترك باقة شاملة / متعدد المواد ✅';
    let recommendedSubj = '-';
    let ruleConfidence = 0;
    let isHotUpsell = false;

    if (!b.hasBundle && singleArr.length === 1) {
      const s0 = singleArr[0];
      const rule =
        bestOfferLookup[`${b.grade}|${b.track}|${b.stream}|${s0}`] ||
        bestOfferLookup[`${b.grade}|${b.track}|${s0}`] ||
        bestOfferLookup[`${b.grade}|Shared|${s0}`] ||
        bestOfferLookup[`${b.grade}|${s0}`];
      if (rule) {
        recommendedSubj = rule.recommendedSubject;
        ruleConfidence = rule.confidencePct;
        nextBestOffer = `اقترح [${rule.recommendedSubject}] (ارتباط ${rule.confidencePct}%) أو ترقية لباقة ${b.grade}`;
        isHotUpsell = true;
      } else {
        nextBestOffer = `اقترح ترقية لباقة كل المواد (${b.grade})`;
        isHotUpsell = true;
      }
    } else if (!b.hasTerm) {
      nextBestOffer = `اقترح ترقية من شهري (Month) إلى ترم كامل (Term)`;
    }

    const rowObj = {
      studentPhone: b.studentPhone,
      parentPhone: b.parentPhone || '-',
      studentName: b.studentName || '-',
      grade: b.grade,
      gradeLabel: GRADE_META[b.grade]?.label || b.grade,
      track: b.track,
      stream: b.stream || 'General',
      streamLabel: STREAM_LABELS[b.stream]?.ar || b.stream || 'عام',
      ordersCount: b.ordersCount,
      distinctSubjectsCount: allSubjArr.length,
      subjectsList: allSubjArr.join(' + '),
      durations: Array.from(b.durationsSet).join(' / '),
      pkgTypes: Array.from(b.pkgTypesSet).join(' / '),
      tiers: Array.from(b.tiersSet).join(' / '),
      sources: Array.from(b.sourcesSet).join(' + '),
      totalPaid: b.totalPaid,
      empId: b.empId || '-',
      empName: b.empName || 'Unmatched',
      hasBundle: b.hasBundle,
      hasTerm: b.hasTerm,
      hasUpgrade: b.hasUpgrade,
      latestDate: b.latestDate,
      recommendedSubj,
      ruleConfidence,
      nextBestOffer
    };

    studentBasketsList.push(rowObj);
    if (isHotUpsell && b.empId) {
      hotUpsellList.push(rowObj);
    }
  }

  studentBasketsList.sort((a, b) => b.totalPaid - a.totalPaid || b.ordersCount - a.ordersCount);
  hotUpsellList.sort((a, b) => b.ruleConfidence - a.ruleConfidence || b.totalPaid - a.totalPaid);

  return {
    summary: {
      totalUniqueStudents,
      totalTransactions: totalTxCount,
      totalRevenue,
      avgRevenuePerStudent,
      avgOrderValue,
      avgBasketSize,
      multiSubjectStudents,
      multiSubjectRate,
      multiOrBundleStudents,
      multiOrBundleRate,
      monthOrders,
      monthRev: Math.round(monthRev * 100) / 100,
      monthPct: totalTxCount > 0 ? Math.round((monthOrders / totalTxCount) * 1000) / 10 : 0,
      termOrders,
      termRev: Math.round(termRev * 100) / 100,
      termPct: totalTxCount > 0 ? Math.round((termOrders / totalTxCount) * 1000) / 10 : 0,
      yearOrders,
      yearRev: Math.round(yearRev * 100) / 100,
      yearPct: totalTxCount > 0 ? Math.round((yearOrders / totalTxCount) * 1000) / 10 : 0,
      yearOnlyOrders,
      yearOnlyRev: Math.round(yearOnlyRev * 100) / 100,
      yearOnlyPct: totalTxCount > 0 ? Math.round((yearOnlyOrders / totalTxCount) * 1000) / 10 : 0,
      quarterOrders,
      quarterRev: Math.round(quarterRev * 100) / 100,
      quarterPct: totalTxCount > 0 ? Math.round((quarterOrders / totalTxCount) * 1000) / 10 : 0,
      singleOrders,
      singleRev: Math.round(singleRev * 100) / 100,
      singlePct: totalTxCount > 0 ? Math.round((singleOrders / totalTxCount) * 1000) / 10 : 0,
      bundleOrders,
      bundleRev: Math.round(bundleRev * 100) / 100,
      bundlePct: totalTxCount > 0 ? Math.round((bundleOrders / totalTxCount) * 1000) / 10 : 0,
      contentOrders,
      contentRev: Math.round(contentRev * 100) / 100,
      contentPct: totalTxCount > 0 ? Math.round((contentOrders / totalTxCount) * 1000) / 10 : 0,
      classOrders,
      classRev: Math.round(classRev * 100) / 100,
      classPct: totalTxCount > 0 ? Math.round((classOrders / totalTxCount) * 1000) / 10 : 0,
      upgradeOrders,
      upgradeRev: Math.round(upgradeRev * 100) / 100,
      hasIsolatedDataset: Boolean(rawDb?.intel_override),
      usingUnifiedPayment: Boolean(intelPayments && intelPayments.length > 0),
      meta: db.meta || {}
    },
    gradeTrends,
    globalSubjectRanking,
    gradeSingleStudentCounts,
    allSingleStudentCount,
    basketQuality: basketQuarantine,
    affinityPairs,
    affinityTriples,
    crmRules,
    agentDnaRows,
    studentBasketsList,
    hotUpsellList
  };
}

export function unifyLeadSource(rawSource) {
  const s = String(rawSource || '').trim();
  const sl = s.toLowerCase();
  if (!s || sl === 'none' || sl === 'null' || sl === 'empty' || sl === 'empty / unspecified') {
    return {
      id: 'UNSPECIFIED',
      label: 'Unspecified (بدون سورس محدد)',
      shortAr: 'بدون سورس محدد',
      category: 'self_coded',
      categoryLabel: '✍️ تكويد السيلز (Sales Entry)'
    };
  }
  if (sl.includes('website')) {
    return {
      id: 'WEBSITE',
      label: 'Website (داتا الموقع الإلكتروني)',
      shortAr: 'داتا الموقع (Website)',
      category: 'distributed',
      categoryLabel: '📦 داتا موزعة على السيلز (Distributed Data)'
    };
  }
  if (sl.includes('retention')) {
    return {
      id: 'RETENTION',
      label: 'Retention (داتا الريتنشن والتجديدات)',
      shortAr: 'الريتنشن (Retention)',
      category: 'distributed',
      categoryLabel: '📦 داتا موزعة على السيلز (Distributed Data)'
    };
  }
  if (sl.includes('referral')) {
    return {
      id: 'REFERRAL',
      label: 'Customer Referral (ترشيحات العملاء)',
      shortAr: 'ترشيحات العملاء (Referral)',
      category: 'self_coded',
      categoryLabel: '✍️ تكويد السيلز (Sales Entry)'
    };
  }
  if (sl.includes('old database')) {
    return {
      id: 'OLD_DB',
      label: 'Old Database (داتا قديمة)',
      shortAr: 'داتا قديمة (Old DB)',
      category: 'self_coded',
      categoryLabel: '✍️ تكويد السيلز (Sales Entry)'
    };
  }
  if (sl.includes('facebook') || sl.includes('ads')) {
    return {
      id: 'FACEBOOK_ADS',
      label: 'Facebook Ads (إعلانات فيسبوك)',
      shortAr: 'إعلانات فيسبوك',
      category: 'distributed',
      categoryLabel: '📦 داتا موزعة على السيلز (Distributed Data)'
    };
  }
  if (sl.includes('need to pay') || sl.includes('ntp')) {
    return {
      id: 'NEED_TO_PAY',
      label: 'Need To Pay (طلاب مطلوب متابعة الدفع - NTP)',
      shortAr: 'Need To Pay (متابعة الدفع)',
      category: 'distributed',
      categoryLabel: '📦 داتا موزعة على السيلز (Distributed Data)'
    };
  }
  if (sl.includes('fawry') || sl.includes('expired')) {
    return {
      id: 'FAWRY_EXPIRED',
      label: 'Expired Fawry (أكواد فوري منتهية / فوري)',
      shortAr: 'أكواد فوري (Fawry / Expired)',
      category: 'distributed',
      categoryLabel: '📦 داتا موزعة على السيلز (Distributed Data)'
    };
  }
  if (sl.includes('upgrade')) {
    return {
      id: 'CHATWOOT_UPGRADE',
      label: 'Chatwoot Upgrade (ترقية باقات شات وت)',
      shortAr: 'ترقية شات وت (Upgrade)',
      category: 'distributed',
      categoryLabel: '📦 داتا موزعة على السيلز (Distributed Data)'
    };
  }
  if (sl.includes('sales entry') && sl.includes('chatwoot')) {
    return {
      id: 'SALES_ENTRY_CHATWOOT',
      label: 'Sales Entry | Chatwoot (شات وت - تكويد السيلز)',
      shortAr: 'شات وت - تكويد السيلز',
      category: 'self_coded',
      categoryLabel: '✍️ تكويد السيلز (Sales Entry)'
    };
  }
  if (sl.includes('chatwoot') || sl.includes('chat woot') || sl.includes('ctw')) {
    return {
      id: 'CHATWOOT_DISTRIBUTED',
      label: 'Chatwoot Channels (قنوات شات وت الموزعة)',
      shortAr: 'قنوات شات وت الموزعة',
      category: 'distributed',
      categoryLabel: '📦 داتا موزعة على السيلز (Distributed Data)'
    };
  }
  return {
    id: `OTHER_${s.toUpperCase()}`,
    label: s,
    shortAr: s,
    category: 'distributed',
    categoryLabel: '📦 داتا موزعة على السيلز (Distributed Data)'
  };
}

function ensureUnpackedLeadSources(ls) {
  if (!ls) return null;
  if (ls._unpacked) return ls._unpacked;
  const sources = ls.sources || [];
  const dates = ls.dates || [];
  const phoneToSrc = {};
  const phoneToDate = {};
  const parentToSrc = {};

  const gPhones = ls.g_phones || {};
  Object.entries(gPhones).forEach(([key, phoneArr]) => {
    const [sIdxStr, dIdxStr] = key.split('|');
    const sIdx = parseInt(sIdxStr, 10);
    const dIdx = parseInt(dIdxStr, 10);
    const srcName = sources[sIdx] || 'EMPTY / UNSPECIFIED';
    const dtName = dIdx >= 0 && dIdx < dates.length ? dates[dIdx] : '';
    for (let i = 0; i < phoneArr.length; i++) {
      const ph = phoneArr[i];
      phoneToSrc[ph] = srcName;
      if (dtName) phoneToDate[ph] = dtName;
    }
  });

  const gParents = ls.g_parents || {};
  Object.entries(gParents).forEach(([sIdxStr, phoneArr]) => {
    const sIdx = parseInt(sIdxStr, 10);
    const srcName = sources[sIdx] || 'EMPTY / UNSPECIFIED';
    for (let i = 0; i < phoneArr.length; i++) {
      parentToSrc[phoneArr[i]] = srcName;
    }
  });

  ls._unpacked = {
    phoneToSrc,
    phoneToDate,
    parentToSrc,
    sources,
    dates,
    sourceCounts: ls.source_counts || {},
    sourceDateCounts: ls.source_date_counts || {},
    totalRows: ls.total_rows || 0,
    uniquePhones: ls.unique_phones || 0,
    cleaningStats: ls.cleaning_stats || {},
    meta: ls.meta || {}
  };
  return ls._unpacked;
}

export function computeLeadSourcesAnalytics(
  db,
  startDate = '2026-10-21',
  endDate = '2026-11-20'
) {
  if (!db) return null;
  const intelPayments = Array.isArray(db.intel_payments) ? db.intel_payments : [];
  const lsUnpacked = ensureUnpackedLeadSources(db.lead_sources);

  const phoneToSrc = lsUnpacked ? lsUnpacked.phoneToSrc : {};
  const phoneToDate = lsUnpacked ? lsUnpacked.phoneToDate : {};
  const parentToSrc = lsUnpacked ? lsUnpacked.parentToSrc : {};
  const sourceCounts = lsUnpacked ? lsUnpacked.sourceCounts : {};
  const sourceDateCounts = lsUnpacked ? lsUnpacked.sourceDateCounts : {};

  // 1. Group all payment transactions by unique student phone (Col 1, fallback Col 2)
  const studentTxMap = new Map();
  for (let i = 0; i < intelPayments.length; i++) {
    const r = intelPayments[i];
    const sp = cleanPhone(r[0]) || cleanPhone(r[1]) || '';
    if (!sp) continue;
    const pp = cleanPhone(r[1]) || '';
    const grade = String(r[2] || '').trim();
    const pkg = String(r[3] || '').trim();
    const subj = String(r[4] || '').trim();
    const amt = Number(r[5]) || 0;
    const dt = String(r[6] || '').trim();
    const meth = String(r[7] || '').trim();
    const reqT = String(r[8] || '').trim().toUpperCase();
    if (reqT === 'REFUNDED' || pkg.toUpperCase().includes('REFUND') || amt <= 0) continue;
    if (!studentTxMap.has(sp)) {
      studentTxMap.set(sp, []);
    }
    studentTxMap.get(sp).push({ dt, amt, pp, grade, pkg, subj, meth });
  }

  // 2. Dynamically build Business Cycles (21st to 20th) from actual payment dates (supports Month 12, 2027+, etc.)
  const discoveredCyclesMap = new Map();
  studentTxMap.forEach((ords) => {
    for (let i = 0; i < ords.length; i++) {
      const dt = ords[i].dt;
      if (!dt || dt.length < 10) continue;
      const yNum = parseInt(dt.slice(0, 4), 10);
      const mNum = parseInt(dt.slice(5, 7), 10);
      const dNum = parseInt(dt.slice(8, 10), 10);
      if (isNaN(yNum) || isNaN(mNum) || isNaN(dNum)) continue;
      const startY = dNum >= 21 ? yNum : mNum === 1 ? yNum - 1 : yNum;
      const startM = dNum >= 21 ? mNum : mNum === 1 ? 12 : mNum - 1;
      const endY = dNum >= 21 ? (mNum === 12 ? yNum + 1 : yNum) : yNum;
      const endM = dNum >= 21 ? (mNum === 12 ? 1 : mNum + 1) : mNum;
      const key = `${endY}-${String(endM).padStart(2, '0')}`;
      if (!discoveredCyclesMap.has(key)) {
        const sM = String(startM).padStart(2, '0');
        const eM = String(endM).padStart(2, '0');
        discoveredCyclesMap.set(key, {
          key,
          id: `M${endM}_${endY}`,
          endM,
          sM,
          eM,
          startDate: `${startY}-${sM}-21`,
          endDate: `${endY}-${eM}-20`
        });
      }
    }
  });

  const sortedCycleKeys = Array.from(discoveredCyclesMap.keys()).sort().reverse();
  const businessCyclesDef =
    sortedCycleKeys.length > 0
      ? sortedCycleKeys.map((k, idx) => {
          const c = discoveredCyclesMap.get(k);
          return {
            id: c.id,
            label: `شهر ${c.endM}${idx === 0 ? ' الحالي' : ''} (21/${c.sM} ➔ 20/${c.eM})`,
            shortLabel: `شهر ${c.endM} (21/${c.sM} - 20/${c.eM})`,
            startDate: c.startDate,
            endDate: c.endDate
          };
        })
      : [
          {
            id: 'M12',
            label: 'شهر 12 الحالي (21/11 ➔ 20/12)',
            shortLabel: 'شهر 12 (21/11 - 20/12)',
            startDate: '2026-11-21',
            endDate: '2026-12-20'
          },
          {
            id: 'M11',
            label: 'شهر 11 (21/10 ➔ 20/11)',
            shortLabel: 'شهر 11 (21/10 - 20/11)',
            startDate: '2026-10-21',
            endDate: '2026-11-20'
          }
        ];

  const businessCycles = businessCyclesDef.map((cyc) => {
    let totalStudents = 0;
    let newStudents = 0;
    let renewalStudents = 0;
    let totalOrders = 0;
    let newOrders = 0;
    let renewalOrders = 0;
    let totalRevenue = 0;
    let newRevenue = 0;
    let renewalRevenue = 0;

    studentTxMap.forEach((ords) => {
      let hasBefore = false;
      let inCycOrd = 0;
      let inCycRev = 0;
      for (let i = 0; i < ords.length; i++) {
        const { dt, amt } = ords[i];
        if (!dt) continue;
        if (dt < cyc.startDate) hasBefore = true;
        if (dt >= cyc.startDate && dt <= cyc.endDate) {
          inCycOrd += 1;
          inCycRev += amt;
        }
      }
      if (inCycOrd > 0) {
        totalStudents += 1;
        totalOrders += inCycOrd;
        totalRevenue += inCycRev;
        if (hasBefore) {
          renewalStudents += 1;
          renewalOrders += inCycOrd;
          renewalRevenue += inCycRev;
        } else {
          newStudents += 1;
          newOrders += inCycOrd;
          newRevenue += inCycRev;
        }
      }
    });

    return {
      ...cyc,
      totalStudents,
      newStudents,
      renewalStudents,
      newPct: totalStudents > 0 ? Math.round((newStudents / totalStudents) * 1000) / 10 : 0,
      renewalPct: totalStudents > 0 ? Math.round((renewalStudents / totalStudents) * 1000) / 10 : 0,
      totalOrders,
      newOrders,
      renewalOrders,
      totalRevenue: Math.round(totalRevenue * 100) / 100,
      newRevenue: Math.round(newRevenue * 100) / 100,
      renewalRevenue: Math.round(renewalRevenue * 100) / 100,
      newARPU: newStudents > 0 ? Math.round((newRevenue / newStudents) * 10) / 10 : 0,
      renewalARPU: renewalStudents > 0 ? Math.round((renewalRevenue / renewalStudents) * 10) / 10 : 0,
      newAOV: newOrders > 0 ? Math.round((newRevenue / newOrders) * 10) / 10 : 0,
      renewalAOV: renewalOrders > 0 ? Math.round((renewalRevenue / renewalOrders) * 10) / 10 : 0
    };
  });

  // 3. Initialize Raw Source buckets from lead_sources
  const rawStatsMap = {};
  const ensureRawBucket = (rawSrc) => {
    if (!rawStatsMap[rawSrc]) {
      const uni = unifyLeadSource(rawSrc);
      const totalLeads = Number(sourceCounts[rawSrc]) || 0;
      let periodCreatedLeads = 0;
      const dMap = sourceDateCounts[rawSrc] || {};
      Object.entries(dMap).forEach(([dt, cnt]) => {
        if ((!startDate || dt >= startDate) && (!endDate || dt <= endDate)) {
          periodCreatedLeads += Number(cnt) || 0;
        }
      });
      rawStatsMap[rawSrc] = {
        rawSource: rawSrc,
        unifiedId: uni.id,
        unifiedLabel: uni.label,
        shortAr: uni.shortAr,
        category: uni.category,
        categoryLabel: uni.categoryLabel,
        totalLeads,
        periodCreatedLeads,
        allTimeSubStudents: 0,
        allTimeOrders: 0,
        allTimeRevenue: 0,
        periodTotalStudents: 0,
        periodNewStudents: 0,
        periodRenewalStudents: 0,
        periodOrders: 0,
        periodNewOrders: 0,
        periodRenewalOrders: 0,
        periodRevenue: 0,
        periodNewRevenue: 0,
        periodRenewalRevenue: 0,
        cohortNewStudents: 0
      };
    }
    return rawStatsMap[rawSrc];
  };

  Object.keys(sourceCounts).forEach((s) => ensureRawBucket(s));

  const unmatchedBucket = {
    rawSource: 'Unmatched (غير مربوط بشيت الليدز)',
    unifiedId: 'UNMATCHED',
    unifiedLabel: 'Unmatched (غير مربوط بشيت الليدز)',
    shortAr: 'غير مربوط بالليدز',
    category: 'unmatched',
    categoryLabel: '❓ غير موجود في شيت الليدز',
    totalLeads: 0,
    periodCreatedLeads: 0,
    allTimeSubStudents: 0,
    allTimeOrders: 0,
    allTimeRevenue: 0,
    periodTotalStudents: 0,
    periodNewStudents: 0,
    periodRenewalStudents: 0,
    periodOrders: 0,
    periodNewOrders: 0,
    periodRenewalOrders: 0,
    periodRevenue: 0,
    periodNewRevenue: 0,
    periodRenewalRevenue: 0,
    cohortNewStudents: 0
  };

  let periodGrandStudents = 0;
  let periodGrandNewStudents = 0;
  let periodGrandRenewalStudents = 0;
  let periodGrandOrders = 0;
  let periodGrandNewOrders = 0;
  let periodGrandRenewalOrders = 0;
  let periodGrandRevenue = 0;
  let periodGrandNewRevenue = 0;
  let periodGrandRenewalRevenue = 0;
  let periodMatchedNewStudents = 0;
  let periodMatchedStudents = 0;

  // 4. Match every unique student in Payment.xlsx to their Lead Source and classify New vs Renewal
  studentTxMap.forEach((ords, sp) => {
    let matchedSrc = phoneToSrc[sp] || null;
    let matchedPhone = sp;
    if (!matchedSrc) {
      for (let i = 0; i < ords.length; i++) {
        const pp = ords[i].pp;
        if (pp && phoneToSrc[pp]) {
          matchedSrc = phoneToSrc[pp];
          matchedPhone = pp;
          break;
        }
      }
    }
    if (!matchedSrc) {
      matchedSrc = parentToSrc[sp] || null;
    }
    if (!matchedSrc) {
      for (let i = 0; i < ords.length; i++) {
        const pp = ords[i].pp;
        if (pp && parentToSrc[pp]) {
          matchedSrc = parentToSrc[pp];
          break;
        }
      }
    }

    const bucket = matchedSrc ? ensureRawBucket(matchedSrc) : unmatchedBucket;
    const allOrdCnt = ords.length;
    let allRevSum = 0;
    let hasBeforeStart = false;
    let inPeriodOrdCnt = 0;
    let inPeriodRevSum = 0;

    for (let i = 0; i < ords.length; i++) {
      const { dt, amt } = ords[i];
      allRevSum += amt;
      if (startDate && dt && dt < startDate) {
        hasBeforeStart = true;
      }
      const afterStart = !startDate || (dt && dt >= startDate);
      const beforeEnd = !endDate || (dt && dt <= endDate);
      if (afterStart && beforeEnd) {
        inPeriodOrdCnt += 1;
        inPeriodRevSum += amt;
      }
    }

    bucket.allTimeSubStudents += 1;
    bucket.allTimeOrders += allOrdCnt;
    bucket.allTimeRevenue += allRevSum;

    if (inPeriodOrdCnt > 0) {
      periodGrandStudents += 1;
      periodGrandOrders += inPeriodOrdCnt;
      periodGrandRevenue += inPeriodRevSum;

      bucket.periodTotalStudents += 1;
      bucket.periodOrders += inPeriodOrdCnt;
      bucket.periodRevenue += inPeriodRevSum;

      if (matchedSrc) {
        periodMatchedStudents += 1;
      }

      if (hasBeforeStart) {
        periodGrandRenewalStudents += 1;
        periodGrandRenewalOrders += inPeriodOrdCnt;
        periodGrandRenewalRevenue += inPeriodRevSum;

        bucket.periodRenewalStudents += 1;
        bucket.periodRenewalOrders += inPeriodOrdCnt;
        bucket.periodRenewalRevenue += inPeriodRevSum;
      } else {
        periodGrandNewStudents += 1;
        periodGrandNewOrders += inPeriodOrdCnt;
        periodGrandNewRevenue += inPeriodRevSum;

        bucket.periodNewStudents += 1;
        bucket.periodNewOrders += inPeriodOrdCnt;
        bucket.periodNewRevenue += inPeriodRevSum;

        if (matchedSrc) {
          periodMatchedNewStudents += 1;
          const leadDt = phoneToDate[matchedPhone] || '';
          if (
            leadDt &&
            (!startDate || leadDt >= startDate) &&
            (!endDate || leadDt <= endDate)
          ) {
            bucket.cohortNewStudents += 1;
          }
        }
      }
    }
  });

  // Helper to finalize metrics on any bucket (raw or unified)
  const finalizeBucketMetrics = (b) => {
    const totalLeads = b.totalLeads || 0;
    const allSub = b.allTimeSubStudents || 0;
    const allOrd = b.allTimeOrders || 0;
    const allRev = Math.round((b.allTimeRevenue || 0) * 100) / 100;

    const overallCR = totalLeads > 0 ? Math.round((allSub / totalLeads) * 10000) / 100 : 0;
    const overallAOV = allOrd > 0 ? Math.round((allRev / allOrd) * 10) / 10 : 0;
    const overallARPU = allSub > 0 ? Math.round((allRev / allSub) * 10) / 10 : 0;

    const pTot = b.periodTotalStudents || 0;
    const pNew = b.periodNewStudents || 0;
    const pRen = b.periodRenewalStudents || 0;
    const pOrd = b.periodOrders || 0;
    const pNewOrd = b.periodNewOrders || 0;
    const pRenOrd = b.periodRenewalOrders || 0;
    const pRev = Math.round((b.periodRevenue || 0) * 100) / 100;
    const pNewRev = Math.round((b.periodNewRevenue || 0) * 100) / 100;
    const pRenRev = Math.round((b.periodRenewalRevenue || 0) * 100) / 100;

    const periodNewPct = pTot > 0 ? Math.round((pNew / pTot) * 1000) / 10 : 0;
    const periodRenewalPct = pTot > 0 ? Math.round((pRen / pTot) * 1000) / 10 : 0;
    const shareOfAllNewPct =
      periodMatchedNewStudents > 0 ? Math.round((pNew / periodMatchedNewStudents) * 1000) / 10 : 0;
    const shareOfGrandNewPct =
      periodGrandNewStudents > 0 ? Math.round((pNew / periodGrandNewStudents) * 1000) / 10 : 0;

    const periodAOV = pOrd > 0 ? Math.round((pRev / pOrd) * 10) / 10 : 0;
    const periodARPU = pTot > 0 ? Math.round((pRev / pTot) * 10) / 10 : 0;
    const periodNewAOV = pNewOrd > 0 ? Math.round((pNewRev / pNewOrd) * 10) / 10 : 0;
    const periodNewARPU = pNew > 0 ? Math.round((pNewRev / pNew) * 10) / 10 : 0;

    const cohortNewCR =
      b.periodCreatedLeads > 0
        ? Math.round((b.cohortNewStudents / b.periodCreatedLeads) * 10000) / 100
        : 0;

    // Realistic CR for 1,000 New Students calculator:
    // Use overallCR as the primary stable conversion rate of the source, and also expose cohortNewCR
    const leadsFor1000Overall = overallCR > 0 ? Math.ceil(1000 / (overallCR / 100)) : 0;
    const leadsFor1000CohortNew = cohortNewCR > 0 ? Math.ceil(1000 / (cohortNewCR / 100)) : 0;

    return {
      ...b,
      allTimeRevenue: allRev,
      overallCR,
      overallAOV,
      overallARPU,
      periodRevenue: pRev,
      periodNewRevenue: pNewRev,
      periodRenewalRevenue: pRenRev,
      periodNewPct,
      periodRenewalPct,
      shareOfAllNewPct,
      shareOfGrandNewPct,
      periodAOV,
      periodARPU,
      periodNewAOV,
      periodNewARPU,
      cohortNewCR,
      leadsFor1000Overall,
      leadsFor1000CohortNew
    };
  };

  const rawSourcesList = Object.values(rawStatsMap)
    .map(finalizeBucketMetrics)
    .sort((a, b) => b.periodNewStudents - a.periodNewStudents || b.allTimeSubStudents - a.allTimeSubStudents);

  // 5. Group into Unified Sources (9-10 clean groups) with nested subSources
  const unifiedMap = {};
  rawSourcesList.forEach((rawItem) => {
    const uid = rawItem.unifiedId;
    if (!unifiedMap[uid]) {
      unifiedMap[uid] = {
        unifiedId: uid,
        rawSource: rawItem.unifiedLabel,
        unifiedLabel: rawItem.unifiedLabel,
        shortAr: rawItem.shortAr,
        category: rawItem.category,
        categoryLabel: rawItem.categoryLabel,
        totalLeads: 0,
        periodCreatedLeads: 0,
        allTimeSubStudents: 0,
        allTimeOrders: 0,
        allTimeRevenue: 0,
        periodTotalStudents: 0,
        periodNewStudents: 0,
        periodRenewalStudents: 0,
        periodOrders: 0,
        periodNewOrders: 0,
        periodRenewalOrders: 0,
        periodRevenue: 0,
        periodNewRevenue: 0,
        periodRenewalRevenue: 0,
        cohortNewStudents: 0,
        subSources: []
      };
    }
    const u = unifiedMap[uid];
    u.totalLeads += rawItem.totalLeads;
    u.periodCreatedLeads += rawItem.periodCreatedLeads;
    u.allTimeSubStudents += rawItem.allTimeSubStudents;
    u.allTimeOrders += rawItem.allTimeOrders;
    u.allTimeRevenue += rawItem.allTimeRevenue;
    u.periodTotalStudents += rawItem.periodTotalStudents;
    u.periodNewStudents += rawItem.periodNewStudents;
    u.periodRenewalStudents += rawItem.periodRenewalStudents;
    u.periodOrders += rawItem.periodOrders;
    u.periodNewOrders += rawItem.periodNewOrders;
    u.periodRenewalOrders += rawItem.periodRenewalOrders;
    u.periodRevenue += rawItem.periodRevenue;
    u.periodNewRevenue += rawItem.periodNewRevenue;
    u.periodRenewalRevenue += rawItem.periodRenewalRevenue;
    u.cohortNewStudents += rawItem.cohortNewStudents;
    u.subSources.push(rawItem);
  });

  const unifiedSourcesList = Object.values(unifiedMap)
    .map((u) => {
      const fin = finalizeBucketMetrics(u);
      fin.subSources.sort(
        (a, b) => b.periodNewStudents - a.periodNewStudents || b.totalLeads - a.totalLeads
      );
      return fin;
    })
    .sort((a, b) => b.periodNewStudents - a.periodNewStudents || b.allTimeSubStudents - a.allTimeSubStudents);

  const finalizedUnmatched = finalizeBucketMetrics(unmatchedBucket);

  const totalLeadsInSheet = unifiedSourcesList.reduce((acc, s) => acc + s.totalLeads, 0);
  const totalPeriodCreatedLeads = unifiedSourcesList.reduce((acc, s) => acc + s.periodCreatedLeads, 0);
  const totalAllTimeMatchedStudents = unifiedSourcesList.reduce((acc, s) => acc + s.allTimeSubStudents, 0);

  return {
    summary: {
      startDate,
      endDate,
      totalLeadsRows: lsUnpacked ? lsUnpacked.totalRows : totalLeadsInSheet,
      totalUniqueLeadsPhones: totalLeadsInSheet,
      totalPeriodCreatedLeads,
      totalAllTimeStudentsInPayment: studentTxMap.size,
      totalAllTimeMatchedStudents,
      overallSheetCR:
        totalLeadsInSheet > 0
          ? Math.round((totalAllTimeMatchedStudents / totalLeadsInSheet) * 10000) / 100
          : 0,
      periodGrandStudents,
      periodGrandNewStudents,
      periodGrandRenewalStudents,
      periodGrandNewPct:
        periodGrandStudents > 0
          ? Math.round((periodGrandNewStudents / periodGrandStudents) * 1000) / 10
          : 0,
      periodGrandRenewalPct:
        periodGrandStudents > 0
          ? Math.round((periodGrandRenewalStudents / periodGrandStudents) * 1000) / 10
          : 0,
      periodGrandOrders,
      periodGrandNewOrders,
      periodGrandRenewalOrders,
      periodGrandRevenue: Math.round(periodGrandRevenue * 100) / 100,
      periodGrandNewRevenue: Math.round(periodGrandNewRevenue * 100) / 100,
      periodGrandRenewalRevenue: Math.round(periodGrandRenewalRevenue * 100) / 100,
      periodNewARPU:
        periodGrandNewStudents > 0
          ? Math.round((periodGrandNewRevenue / periodGrandNewStudents) * 10) / 10
          : 0,
      periodRenewalARPU:
        periodGrandRenewalStudents > 0
          ? Math.round((periodGrandRenewalRevenue / periodGrandRenewalStudents) * 10) / 10
          : 0,
      periodNewAOV:
        periodGrandNewOrders > 0
          ? Math.round((periodGrandNewRevenue / periodGrandNewOrders) * 10) / 10
          : 0,
      periodRenewalAOV:
        periodGrandRenewalOrders > 0
          ? Math.round((periodGrandRenewalRevenue / periodGrandRenewalOrders) * 10) / 10
          : 0,
      periodMatchedStudents,
      periodMatchedNewStudents,
      cleaningStats: lsUnpacked ? lsUnpacked.cleaningStats : {},
      meta: lsUnpacked ? lsUnpacked.meta : {}
    },
    businessCycles,
    unifiedSources: unifiedSourcesList,
    rawSources: rawSourcesList,
    unmatchedStats: finalizedUnmatched
  };
}






