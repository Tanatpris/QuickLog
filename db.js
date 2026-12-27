/* =========================================================
   QuickSlipDB — IndexedDB Storage (Entries + Debts),
   Image Compression & Backup/Import
   100% Offline-first, zero dependencies
   ========================================================= */

(function (global) {
  'use strict';

  const DB_NAME = 'QuickSlipLedgerDB';
  const DB_VERSION = 3;
  const STORE_ENTRIES = 'entries';
  const STORE_DEBTS = 'debts';
  const STORE_META = 'meta';
  const BACKUP_APP_ID = 'quick-slip-ledger';
  const BACKUP_VERSION = 2;

  let dbPromise = null;

  function openDB() {
    if (dbPromise) return dbPromise;
    dbPromise = new Promise((resolve, reject) => {
      if (!('indexedDB' in global)) {
        reject(new Error('เบราว์เซอร์นี้ไม่รองรับ IndexedDB'));
        return;
      }

      const request = indexedDB.open(DB_NAME, DB_VERSION);

      request.onupgradeneeded = (event) => {
        const db = event.target.result;
        if (!db.objectStoreNames.contains(STORE_ENTRIES)) {
          const entryStore = db.createObjectStore(STORE_ENTRIES, { keyPath: 'id' });
          entryStore.createIndex('createdAt', 'createdAt', { unique: false });
        }
        if (!db.objectStoreNames.contains(STORE_DEBTS)) {
          const debtStore = db.createObjectStore(STORE_DEBTS, { keyPath: 'id' });
          debtStore.createIndex('createdAt', 'createdAt', { unique: false });
        }
        if (!db.objectStoreNames.contains(STORE_META)) {
          db.createObjectStore(STORE_META, { keyPath: 'key' });
        }
      };

      request.onsuccess = () => resolve(request.result);
      request.onerror = () => {
        dbPromise = null;
        reject(request.error || new Error('เปิดฐานข้อมูลไม่สำเร็จ'));
      };
    });
    return dbPromise;
  }

  function mapStorageError(err) {
    if (!err) return new Error('เกิดข้อผิดพลาดในการบันทึกข้อมูล');
    if (err.name === 'QuotaExceededError') {
      return new Error('พื้นที่จัดเก็บในเบราว์เซอร์เต็ม แนะนำให้ไปที่แท็บ "สำรอง" เพื่อเซฟไฟล์เก็บไว้ก่อน');
    }
    return err;
  }

  function generateId(prefix) {
    if (global.crypto && typeof global.crypto.randomUUID === 'function') {
      return global.crypto.randomUUID();
    }
    return (prefix || 'id') + '_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 10);
  }

  /* ==================== Entries CRUD ==================== */

  async function getAllEntries() {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_ENTRIES, 'readonly');
      const req = tx.objectStore(STORE_ENTRIES).getAll();
      req.onsuccess = () => {
        const items = req.result || [];
        items.sort((a, b) => (b.createdAt || 0) - (a.createdAt || 0));
        resolve(items);
      };
      req.onerror = () => reject(mapStorageError(req.error));
    });
  }

  async function putEntry(entry) {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_ENTRIES, 'readwrite');
      tx.objectStore(STORE_ENTRIES).put(entry);
      tx.oncomplete = () => resolve(entry);
      tx.onerror = () => reject(mapStorageError(tx.error));
      tx.onabort = () => reject(mapStorageError(tx.error));
    });
  }

  async function deleteEntry(id) {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_ENTRIES, 'readwrite');
      tx.objectStore(STORE_ENTRIES).delete(id);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(mapStorageError(tx.error));
    });
  }

  /* ==================== Debts CRUD ==================== */

  async function getAllDebts() {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_DEBTS, 'readonly');
      const req = tx.objectStore(STORE_DEBTS).getAll();
      req.onsuccess = () => {
        const items = req.result || [];
        resolve(items);
      };
      req.onerror = () => reject(mapStorageError(req.error));
    });
  }

  async function putDebt(debt) {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_DEBTS, 'readwrite');
      tx.objectStore(STORE_DEBTS).put(debt);
      tx.oncomplete = () => resolve(debt);
      tx.onerror = () => reject(mapStorageError(tx.error));
      tx.onabort = () => reject(mapStorageError(tx.error));
    });
  }

  async function deleteDebt(id) {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_DEBTS, 'readwrite');
      tx.objectStore(STORE_DEBTS).delete(id);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(mapStorageError(tx.error));
    });
  }

  /* ==================== Meta Store (File Handles, etc.) ==================== */

  async function getMeta(key) {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_META, 'readonly');
      const req = tx.objectStore(STORE_META).get(key);
      req.onsuccess = () => resolve(req.result ? req.result.value : null);
      req.onerror = () => reject(mapStorageError(req.error));
    });
  }

  async function setMeta(key, value) {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_META, 'readwrite');
      tx.objectStore(STORE_META).put({ key, value });
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(mapStorageError(tx.error));
    });
  }

  async function deleteMeta(key) {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_META, 'readwrite');
      tx.objectStore(STORE_META).delete(key);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(mapStorageError(tx.error));
    });
  }

  /* ==================== Multi-Store Operations ==================== */

  async function clearAllData() {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction([STORE_ENTRIES, STORE_DEBTS], 'readwrite');
      tx.objectStore(STORE_ENTRIES).clear();
      tx.objectStore(STORE_DEBTS).clear();
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(mapStorageError(tx.error));
    });
  }

  async function bulkPutAll(entries, debts, replaceAll) {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction([STORE_ENTRIES, STORE_DEBTS], 'readwrite');
      const entryStore = tx.objectStore(STORE_ENTRIES);
      const debtStore = tx.objectStore(STORE_DEBTS);

      if (replaceAll) {
        entryStore.clear();
        debtStore.clear();
      }
      for (const entry of entries || []) {
        entryStore.put(entry);
      }
      for (const debt of debts || []) {
        debtStore.put(debt);
      }
      tx.oncomplete = () => resolve({
        entries: (entries || []).length,
        debts: (debts || []).length
      });
      tx.onerror = () => reject(mapStorageError(tx.error));
      tx.onabort = () => reject(mapStorageError(tx.error));
    });
  }

  /* ==================== Slip Image Compression ==================== */

  function estimateDataUrlBytes(dataUrl) {
    if (!dataUrl || typeof dataUrl !== 'string') return 0;
    const commaIdx = dataUrl.indexOf(',');
    if (commaIdx === -1) return 0;
    const base64Len = dataUrl.length - commaIdx - 1;
    return Math.round((base64Len * 3) / 4);
  }

  function loadImageFromFile(file) {
    return new Promise((resolve, reject) => {
      const url = URL.createObjectURL(file);
      const img = new Image();
      img.onload = () => {
        URL.revokeObjectURL(url);
        resolve(img);
      };
      img.onerror = () => {
        URL.revokeObjectURL(url);
        reject(new Error('ไม่สามารถเปิดไฟล์รูปภาพนี้ได้ กรุณาลองเลือกไฟล์อื่น'));
      };
      img.src = url;
    });
  }

  async function compressSlipImage(file) {
    if (!file) {
      throw new Error('ไม่พบไฟล์ที่เลือก');
    }
    const isImageMime = file.type && file.type.startsWith('image/');
    const isImageExt = /\.(png|jpe?g|webp|gif|bmp|heic|heif)$/i.test(file.name || '');
    if (!isImageMime && !isImageExt) {
      throw new Error('รองรับเฉพาะไฟล์รูปภาพเท่านั้น (เช่น JPG, PNG, WebP)');
    }
    if (file.size > 25 * 1024 * 1024) {
      throw new Error('ไฟล์รูปภาพใหญ่เกิน 25 MB กรุณาเลือกรูปที่ขนาดเล็กลง');
    }

    const img = await loadImageFromFile(file);
    const maxW = 1000;
    const maxH = 1600;
    let width = img.naturalWidth || img.width;
    let height = img.naturalHeight || img.height;

    if (!width || !height) {
      throw new Error('ไฟล์รูปภาพไม่สมบูรณ์หรือเสียหาย');
    }

    const scale = Math.min(1, maxW / width, maxH / height);
    width = Math.max(1, Math.round(width * scale));
    height = Math.max(1, Math.round(height * scale));

    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, width, height);
    ctx.drawImage(img, 0, 0, width, height);

    let dataUrl = canvas.toDataURL('image/webp', 0.76);
    if (!dataUrl.startsWith('data:image/webp')) {
      dataUrl = canvas.toDataURL('image/jpeg', 0.78);
    }

    return {
      dataUrl,
      sizeBytes: estimateDataUrlBytes(dataUrl),
      width,
      height
    };
  }

  /* ==================== Backup Export & Import ==================== */

  function buildBackupJson(entries, debts) {
    const payload = {
      app: BACKUP_APP_ID,
      version: BACKUP_VERSION,
      exportedAt: new Date().toISOString(),
      entries: entries || [],
      debts: debts || []
    };
    return JSON.stringify(payload, null, 2);
  }

  function escapeCsvCell(val) {
    const str = String(val == null ? '' : val);
    if (/[",\r\n]/.test(str)) {
      return '"' + str.replace(/"/g, '""') + '"';
    }
    return str;
  }

  function buildCsv(entries) {
    const header = ['วันที่', 'เวลา', 'ประเภท', 'จำนวนเงิน', 'สถานะ', 'หมวดหมู่', 'โน้ต', 'มีสลิป'];
    const rows = [header.map(escapeCsvCell).join(',')];

    for (const e of entries || []) {
      const d = new Date(e.createdAt);
      const dateStr = d.toLocaleDateString('th-TH', { year: 'numeric', month: '2-digit', day: '2-digit' });
      const timeStr = d.toLocaleTimeString('th-TH', { hour: '2-digit', minute: '2-digit', hour12: false });
      const typeLabel = e.type === 'income' ? 'รายรับ' : 'รายจ่าย';
      const amountVal = e.pendingAmount || e.amount == null ? '' : e.amount.toFixed(2);
      const statusLabel = e.pendingAmount ? 'รอใส่ยอด' : 'สมบูรณ์';
      const hasSlip = e.slipDataUrl ? 'มีสลิป' : 'ไม่มี';

      rows.push(
        [dateStr, timeStr, typeLabel, amountVal, statusLabel, e.category || '', e.note || '', hasSlip]
          .map(escapeCsvCell)
          .join(',')
      );
    }

    return '\uFEFF' + rows.join('\r\n');
  }

  function sanitizeImportedEntry(raw) {
    if (!raw || typeof raw !== 'object') return null;

    const id = typeof raw.id === 'string' && raw.id.trim() ? raw.id.trim() : generateId('entry');
    const type = raw.type === 'income' ? 'income' : 'expense';

    let amount = null;
    let pendingAmount = Boolean(raw.pendingAmount);

    if (raw.amount !== null && raw.amount !== undefined && raw.amount !== '') {
      const num = Number(raw.amount);
      if (!Number.isFinite(num) || num < 0) return null;
      amount = Math.round(num * 100) / 100;
      if (amount > 0) pendingAmount = false;
    }

    const slipDataUrl =
      typeof raw.slipDataUrl === 'string' && raw.slipDataUrl.startsWith('data:image/')
        ? raw.slipDataUrl
        : null;

    if ((amount === null || amount <= 0) && !slipDataUrl) {
      return null;
    }

    if (amount === null || amount <= 0) {
      amount = null;
      pendingAmount = true;
    }

    const createdAt =
      typeof raw.createdAt === 'number' && Number.isFinite(raw.createdAt)
        ? raw.createdAt
        : Date.now();

    return {
      id,
      type,
      amount,
      pendingAmount,
      category: typeof raw.category === 'string' ? raw.category.slice(0, 40) : '',
      note: typeof raw.note === 'string' ? raw.note.slice(0, 80) : '',
      slipDataUrl,
      slipSizeBytes: slipDataUrl ? (Number(raw.slipSizeBytes) || estimateDataUrlBytes(slipDataUrl)) : 0,
      createdAt
    };
  }

  function sanitizeImportedDebt(raw) {
    if (!raw || typeof raw !== 'object') return null;

    const title = typeof raw.title === 'string' ? raw.title.trim().slice(0, 80) : '';
    if (!title) return null;

    const total = Number(raw.totalAmount);
    if (!Number.isFinite(total) || total <= 0) return null;
    const totalAmount = Math.round(total * 100) / 100;

    let paid = Number(raw.paidAmount);
    if (!Number.isFinite(paid) || paid < 0) paid = 0;
    const paidAmount = Math.min(totalAmount, Math.round(paid * 100) / 100);

    const dueDate =
      typeof raw.dueDate === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(raw.dueDate)
        ? raw.dueDate
        : null;

    const payments = Array.isArray(raw.payments)
      ? raw.payments
          .filter((p) => p && typeof p === 'object' && Number.isFinite(Number(p.amount)) && Number(p.amount) > 0)
          .map((p) => ({
            id: typeof p.id === 'string' && p.id ? p.id : generateId('pay'),
            amount: Math.round(Number(p.amount) * 100) / 100,
            paidAt: typeof p.paidAt === 'number' && Number.isFinite(p.paidAt) ? p.paidAt : Date.now(),
            note: typeof p.note === 'string' ? p.note.slice(0, 80) : '',
            entryId: typeof p.entryId === 'string' ? p.entryId : null
          }))
      : [];

    const createdAt =
      typeof raw.createdAt === 'number' && Number.isFinite(raw.createdAt) ? raw.createdAt : Date.now();
    const updatedAt =
      typeof raw.updatedAt === 'number' && Number.isFinite(raw.updatedAt) ? raw.updatedAt : createdAt;

    return {
      id: typeof raw.id === 'string' && raw.id.trim() ? raw.id.trim() : generateId('debt'),
      direction: raw.direction === 'owed' ? 'owed' : 'owe',
      title,
      totalAmount,
      paidAmount,
      dueDate,
      note: typeof raw.note === 'string' ? raw.note.slice(0, 120) : '',
      payments,
      createdAt,
      updatedAt
    };
  }

  function parseBackupFile(text) {
    let parsed;
    try {
      parsed = JSON.parse(text);
    } catch (e) {
      throw new Error('ไฟล์นี้ไม่ใช่ JSON ที่ถูกต้อง หรือไฟล์อาจเสียหาย');
    }

    if (!parsed || typeof parsed !== 'object' || !Array.isArray(parsed.entries)) {
      throw new Error('โครงสร้างไฟล์ไม่ตรงกับไฟล์สำรองของแอป (ไม่พบรายการ entries)');
    }

    if (parsed.app && parsed.app !== BACKUP_APP_ID) {
      throw new Error('ไฟล์สำรองนี้มาจากแอปอื่น ไม่สามารถนำเข้าได้');
    }

    const validEntries = [];
    for (const item of parsed.entries) {
      const clean = sanitizeImportedEntry(item);
      if (clean) validEntries.push(clean);
    }

    const validDebts = [];
    if (Array.isArray(parsed.debts)) {
      for (const item of parsed.debts) {
        const clean = sanitizeImportedDebt(item);
        if (clean) validDebts.push(clean);
      }
    }

    const rawTotal = parsed.entries.length + (Array.isArray(parsed.debts) ? parsed.debts.length : 0);
    if (rawTotal > 0 && validEntries.length === 0 && validDebts.length === 0) {
      throw new Error('ไม่พบข้อมูลที่สมบูรณ์ในไฟล์สำรองนี้');
    }

    return {
      entries: validEntries,
      debts: validDebts,
      exportedAt: parsed.exportedAt || null
    };
  }

  function formatBytes(bytes) {
    if (!bytes || bytes <= 0) return '0 KB';
    if (bytes < 1024) return bytes + ' B';
    if (bytes < 1024 * 1024) return Math.round(bytes / 1024) + ' KB';
    return (bytes / (1024 * 1024)).toFixed(2) + ' MB';
  }

  global.QuickSlipDB = {
    generateId,
    getAllEntries,
    putEntry,
    deleteEntry,
    getAllDebts,
    putDebt,
    deleteDebt,
    getMeta,
    setMeta,
    deleteMeta,
    clearAllData,
    bulkPutAll,
    compressSlipImage,
    buildBackupJson,
    buildCsv,
    parseBackupFile,
    formatBytes
  };
})(window);
