/* =========================================================
   จดไว — Main Application Controller
   Strictly follows UX_RULES.md:
   - Thumb-zone primary actions (>= 44x44px)
   - Tabular numerals on all dynamic numbers
   - Undo on single delete/save + Hold-to-confirm on Reset/Replace
   - Immediate feedback + clear Empty/Error states
   ========================================================= */

(function () {
  'use strict';

  const DB = window.QuickSlipDB;
  const XLSX = window.QuickSlipXLSX;
  const Sync = window.QuickSlipSync;

  const THEME_KEY = 'quicklog_theme';
  const DRAFT_KEY = 'quicklog_draft';
  const LAST_BACKUP_KEY = 'quicklog_last_backup';
  const BACKUP_JSON_FILENAME = 'quicklog-backup.json';
  const BACKUP_CSV_FILENAME = 'quicklog-ledger.csv';
  const BACKUP_XLSX_FILENAME = 'quicklog-report.xlsx';
  const HANDLE_KEY_JSON = 'backupJsonHandle';
  const HANDLE_KEY_CSV = 'backupCsvHandle';
  const HANDLE_KEY_XLSX = 'backupXlsxHandle';

  const CATEGORIES = {
    expense: ['อาหาร', 'เดินทาง', 'ของใช้', 'บิล/ค่าน้ำไฟ', 'ช้อปปิ้ง', 'อื่นๆ'],
    income: ['เงินเดือน', 'ขายของ', 'โอนเข้า', 'คืนเงิน', 'อื่นๆ']
  };

  /* ==================== App State ==================== */
  const state = {
    currentView: 'quick',
    entries: [],
    debts: [],
    // Quick Log form state
    type: 'expense',
    amountRaw: '',
    category: '',
    note: '',
    slip: null, // { dataUrl, sizeBytes }
    isSubmitting: false,
    // History filter
    historyFilter: 'all',
    // Debts filter & modal state
    debtFilter: 'open',
    editingDebtId: null,
    debtDirection: 'owe',
    payingDebtId: null,
    paySlip: null, // { dataUrl, sizeBytes }
    // Edit modal state
    editingId: null,
    editType: 'expense',
    editCategory: '',
    editSlip: null, // { dataUrl, sizeBytes } | null
    // Import modal state
    pendingImport: null, // { filename, entries, debts, fromSync }
    // Sync modal state
    syncSession: null,
    syncMode: null, // 'send' | 'receive'
    syncCode: '',
    // Toast timer & undo callback
    toastTimer: null,
    undoCallback: null
  };

  /* ==================== DOM References ==================== */
  const $ = (id) => document.getElementById(id);

  const views = {
    quick: $('view-quick'),
    history: $('view-history'),
    debts: $('view-debts'),
    backup: $('view-backup')
  };

  const els = {
    // Quick Log
    todayExpense: $('today-expense'),
    todayIncome: $('today-income'),
    quickError: $('quick-error'),
    quickErrorText: $('quick-error-text'),
    btnCloseQuickError: $('btn-close-quick-error'),
    slipPreview: $('slip-preview'),
    slipPreviewImg: $('slip-preview-img'),
    slipPreviewSize: $('slip-preview-size'),
    btnPreviewSlipFull: $('btn-preview-slip-full'),
    btnRemoveSlip: $('btn-remove-slip'),
    amountBox: $('amount-box'),
    amountDisplay: $('amount-display'),
    amountSign: $('amount-sign'),
    amountValue: $('amount-value'),
    amountSubhint: $('amount-subhint'),
    inputNote: $('input-note'),
    btnClearNote: $('btn-clear-note'),
    categoryChips: $('category-chips'),
    btnTypeExpense: $('btn-type-expense'),
    btnTypeIncome: $('btn-type-income'),
    btnAttachSlip: $('btn-attach-slip'),
    slipBtnLabel: $('slip-btn-label'),
    inputSlipFile: $('input-slip-file'),
    numpad: $('numpad'),
    btnSubmit: $('btn-submit'),

    // History
    historyBalance: $('history-balance'),
    historyTotalExpense: $('history-total-expense'),
    historyTotalIncome: $('history-total-income'),
    historyFilters: $('history-filters'),
    pendingCount: $('pending-count'),
    navPendingDot: $('nav-pending-dot'),
    historyError: $('history-error'),
    historyErrorText: $('history-error-text'),
    btnRetryHistory: $('btn-retry-history'),
    historyEmpty: $('history-empty'),
    historyEmptyTitle: $('history-empty-title'),
    historyEmptyDesc: $('history-empty-desc'),
    btnEmptyCta: $('btn-empty-cta'),
    historyList: $('history-list'),

    // Debts
    debtsOverdueSummary: $('debts-overdue-summary'),
    debtsTotalOwe: $('debts-total-owe'),
    debtsTotalOwed: $('debts-total-owed'),
    debtsFilters: $('debts-filters'),
    debtsOpenCount: $('debts-open-count'),
    navOverdueDot: $('nav-overdue-dot'),
    debtsError: $('debts-error'),
    debtsErrorText: $('debts-error-text'),
    btnRetryDebts: $('btn-retry-debts'),
    debtsEmpty: $('debts-empty'),
    debtsEmptyTitle: $('debts-empty-title'),
    debtsEmptyDesc: $('debts-empty-desc'),
    btnDebtsEmptyCta: $('btn-debts-empty-cta'),
    debtsList: $('debts-list'),
    btnAddDebt: $('btn-add-debt'),

    // Backup
    statEntries: $('stat-entries'),
    statDebts: $('stat-debts'),
    statSlips: $('stat-slips'),
    statLastBackup: $('stat-last-backup'),
    backupReminder: $('backup-reminder'),
    backupError: $('backup-error'),
    backupErrorText: $('backup-error-text'),
    btnRetryImport: $('btn-retry-import'),
    btnSyncSend: $('btn-sync-send'),
    btnSyncReceive: $('btn-sync-receive'),
    btnExportXlsx: $('btn-export-xlsx'),
    btnExportJson: $('btn-export-json'),
    exportJsonLabel: $('export-json-label'),
    exportJsonHint: $('export-json-hint'),
    btnChangeBackupFile: $('btn-change-backup-file'),
    btnExportCsv: $('btn-export-csv'),
    btnImportJson: $('btn-import-json'),
    inputImportFile: $('input-import-file'),
    btnResetAll: $('btn-reset-all'),

    // Toast
    toast: $('toast'),
    toastMsg: $('toast-msg'),
    toastUndo: $('toast-undo'),

    // Edit Modal
    modalEdit: $('modal-edit'),
    btnCloseEdit: $('btn-close-edit'),
    editSlipBox: $('edit-slip-box'),
    editSlipImg: $('edit-slip-img'),
    btnEditViewSlip: $('btn-edit-view-slip'),
    btnEditReplaceSlip: $('btn-edit-replace-slip'),
    btnEditRemoveSlip: $('btn-edit-remove-slip'),
    btnEditAddSlip: $('btn-edit-add-slip'),
    inputEditSlip: $('input-edit-slip'),
    editTypeSegmented: $('edit-type-segmented'),
    editAmount: $('edit-amount'),
    editCategoryChips: $('edit-category-chips'),
    editNote: $('edit-note'),
    editError: $('edit-error'),
    editErrorText: $('edit-error-text'),
    btnEditDelete: $('btn-edit-delete'),
    btnEditSave: $('btn-edit-save'),

    // Import Preview Modal
    modalImport: $('modal-import'),
    btnCloseImport: $('btn-close-import'),
    importFilename: $('import-filename'),
    importCount: $('import-count'),
    importDebtCount: $('import-debt-count'),
    importNewCount: $('import-new-count'),
    importSlipCount: $('import-slip-count'),
    btnImportExportXlsx: $('btn-import-export-xlsx'),
    btnImportMerge: $('btn-import-merge'),
    btnImportReplace: $('btn-import-replace'),

    // Sync Modal
    modalSync: $('modal-sync'),
    syncModalTitle: $('sync-modal-title'),
    btnCloseSync: $('btn-close-sync'),
    syncPanelSend: $('sync-panel-send'),
    syncCodeDisplay: $('sync-code-display'),
    btnCopySyncCode: $('btn-copy-sync-code'),
    syncPanelReceive: $('sync-panel-receive'),
    inputSyncCode: $('input-sync-code'),
    syncStatusBox: $('sync-status-box'),
    syncStatusText: $('sync-status-text'),
    syncProgressFill: $('sync-progress-fill'),
    syncProgressPct: $('sync-progress-pct'),
    syncError: $('sync-error'),
    syncErrorText: $('sync-error-text'),
    btnSyncCancel: $('btn-sync-cancel'),
    btnSyncConnect: $('btn-sync-connect'),
    btnSyncRegenerate: $('btn-sync-regenerate'),

    // Debt Add/Edit Modal
    modalDebt: $('modal-debt'),
    debtModalTitle: $('debt-modal-title'),
    btnCloseDebt: $('btn-close-debt'),
    debtDirectionSegmented: $('debt-direction-segmented'),
    debtTitle: $('debt-title'),
    debtTotal: $('debt-total'),
    debtDue: $('debt-due'),
    debtNote: $('debt-note'),
    debtError: $('debt-error'),
    debtErrorText: $('debt-error-text'),
    btnDebtDelete: $('btn-debt-delete'),
    btnDebtSave: $('btn-debt-save'),

    // Debt Pay Modal
    modalDebtPay: $('modal-debt-pay'),
    payModalTitle: $('pay-modal-title'),
    btnClosePay: $('btn-close-pay'),
    payDebtTitle: $('pay-debt-title'),
    payDebtRemaining: $('pay-debt-remaining'),
    payAmount: $('pay-amount'),
    btnPayFull: $('btn-pay-full'),
    btnPayHalf: $('btn-pay-half'),
    paySyncLedger: $('pay-sync-ledger'),
    paySyncLabel: $('pay-sync-label'),
    paySlipGroup: $('pay-slip-group'),
    paySlipPreview: $('pay-slip-preview'),
    btnPayViewSlip: $('btn-pay-view-slip'),
    paySlipImg: $('pay-slip-img'),
    paySlipSize: $('pay-slip-size'),
    btnPayRemoveSlip: $('btn-pay-remove-slip'),
    btnPayAttachSlip: $('btn-pay-attach-slip'),
    inputPaySlip: $('input-pay-slip'),
    payNote: $('pay-note'),
    payError: $('pay-error'),
    payErrorText: $('pay-error-text'),
    btnPayConfirm: $('btn-pay-confirm'),

    // Lightbox
    lightbox: $('lightbox'),
    lightboxTitle: $('lightbox-title'),
    lightboxImg: $('lightbox-img'),
    lightboxStage: $('lightbox-stage'),
    btnCloseLightbox: $('btn-close-lightbox')
  };

  /* ==================== Utilities ==================== */

  function haptic(pattern) {
    try {
      if (navigator.vibrate) navigator.vibrate(pattern || 10);
    } catch (_) {
      // Ignore on unsupported browsers
    }
  }

  function formatMoney(num) {
    const val = Number(num) || 0;
    return val.toLocaleString('th-TH', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2
    });
  }

  function formatRawAmount(raw) {
    if (!raw) return '0';
    const parts = raw.split('.');
    const intPart = parts[0] || '0';
    const formattedInt = Number(intPart).toLocaleString('th-TH');
    if (parts.length > 1) {
      return formattedInt + '.' + parts[1];
    }
    return formattedInt;
  }

  function parseRawAmount(raw) {
    if (!raw) return 0;
    const n = Number(raw);
    if (!Number.isFinite(n) || n < 0) return 0;
    return Math.round(n * 100) / 100;
  }

  function isSameLocalDay(tsA, tsB) {
    const a = new Date(tsA);
    const b = new Date(tsB);
    return (
      a.getFullYear() === b.getFullYear() &&
      a.getMonth() === b.getMonth() &&
      a.getDate() === b.getDate()
    );
  }

  function formatDayHeading(ts) {
    const now = Date.now();
    if (isSameLocalDay(ts, now)) return 'วันนี้';
    const yesterday = now - 86400000;
    if (isSameLocalDay(ts, yesterday)) return 'เมื่อวาน';
    const d = new Date(ts);
    return d.toLocaleDateString('th-TH', {
      day: 'numeric',
      month: 'short',
      year: '2-digit'
    });
  }

  function formatTime(ts) {
    return new Date(ts).toLocaleTimeString('th-TH', {
      hour: '2-digit',
      minute: '2-digit',
      hour12: false
    }) + ' น.';
  }

  function formatDateTime(ts) {
    const d = new Date(ts);
    return (
      d.toLocaleDateString('th-TH', { day: 'numeric', month: 'short', year: '2-digit' }) +
      ' ' +
      d.toLocaleTimeString('th-TH', { hour: '2-digit', minute: '2-digit', hour12: false }) +
      ' น.'
    );
  }

  function buildTimestampFilename(prefix, ext) {
    const d = new Date();
    const pad = (n) => String(n).padStart(2, '0');
    const stamp =
      d.getFullYear() +
      pad(d.getMonth() + 1) +
      pad(d.getDate()) +
      '-' +
      pad(d.getHours()) +
      pad(d.getMinutes());
    return `${prefix}-${stamp}.${ext}`;
  }

  /* ==================== Theme Management ==================== */

  function applyTheme(theme) {
    document.documentElement.setAttribute('data-theme', theme);
    const meta = document.getElementById('meta-theme-color');
    if (meta) meta.setAttribute('content', theme === 'dark' ? '#0f172a' : '#f8fafc');
    try {
      localStorage.setItem(THEME_KEY, theme);
    } catch (_) {}
  }

  function toggleTheme() {
    haptic(10);
    const current = document.documentElement.getAttribute('data-theme') === 'dark' ? 'dark' : 'light';
    const next = current === 'dark' ? 'light' : 'dark';
    applyTheme(next);
    showToast(next === 'dark' ? '🌙 เปลี่ยนเป็นธีมมืดแล้ว' : '☀️ เปลี่ยนเป็นธีมสว่างแล้ว', null, 2000);
  }

  /* ==================== Toast & Undo ==================== */

  function hideToast() {
    if (state.toastTimer) {
      clearTimeout(state.toastTimer);
      state.toastTimer = null;
    }
    state.undoCallback = null;
    els.toast.hidden = true;
    els.toastUndo.hidden = true;
  }

  function positionToast() {
    const bottomNav = document.querySelector('.bottom-nav');
    if (state.currentView === 'quick') {
      const thumbZone = document.querySelector('.thumb-zone');
      if (thumbZone && bottomNav) {
        els.toast.style.bottom = (thumbZone.offsetHeight + bottomNav.offsetHeight + 8) + 'px';
        return;
      }
    } else if (state.currentView === 'debts') {
      const dock = document.querySelector('.bottom-dock');
      if (dock && bottomNav) {
        els.toast.style.bottom = (dock.offsetHeight + bottomNav.offsetHeight + 8) + 'px';
        return;
      }
    }
    els.toast.style.bottom = '';
  }

  function showToast(message, undoFn, durationMs) {
    if (state.toastTimer) clearTimeout(state.toastTimer);
    els.toastMsg.textContent = message;
    state.undoCallback = typeof undoFn === 'function' ? undoFn : null;
    els.toastUndo.hidden = !state.undoCallback;
    positionToast();
    els.toast.hidden = false;

    const timeout = durationMs || (state.undoCallback ? 5000 : 2800);
    state.toastTimer = setTimeout(() => {
      hideToast();
    }, timeout);
  }

  /* ==================== Auto-Draft Persistence ==================== */

  function saveDraft() {
    try {
      localStorage.setItem(
        DRAFT_KEY,
        JSON.stringify({
          type: state.type,
          amountRaw: state.amountRaw,
          category: state.category,
          note: state.note
        })
      );
    } catch (_) {}
  }

  function loadDraft() {
    try {
      const raw = localStorage.getItem(DRAFT_KEY);
      if (!raw) return;
      const d = JSON.parse(raw);
      if (d && typeof d === 'object') {
        state.type = d.type === 'income' ? 'income' : 'expense';
        state.amountRaw = typeof d.amountRaw === 'string' && /^\d*\.?\d{0,2}$/.test(d.amountRaw) ? d.amountRaw : '';
        state.category = typeof d.category === 'string' ? d.category : '';
        state.note = typeof d.note === 'string' ? d.note.slice(0, 80) : '';
      }
    } catch (_) {}
  }

  function clearDraft() {
    state.amountRaw = '';
    state.category = '';
    state.note = '';
    state.slip = null;
    els.inputNote.value = '';
    els.btnClearNote.hidden = true;
    els.inputSlipFile.value = '';
    try {
      localStorage.removeItem(DRAFT_KEY);
    } catch (_) {}
  }

  /* ==================== Navigation ==================== */

  function switchView(viewName) {
    if (!views[viewName]) return;
    haptic(8);
    state.currentView = viewName;

    Object.keys(views).forEach((key) => {
      views[key].hidden = key !== viewName;
    });

    document.querySelectorAll('.nav-btn').forEach((btn) => {
      const active = btn.dataset.view === viewName;
      btn.classList.toggle('nav-btn--active', active);
      if (active) {
        btn.setAttribute('aria-current', 'page');
      } else {
        btn.removeAttribute('aria-current');
      }
    });

    if (viewName === 'history') renderHistory();
    if (viewName === 'debts') renderDebts();
    if (viewName === 'backup') renderBackupStats();
    if (!els.toast.hidden) positionToast();
  }

  /* ==================== Quick Log Rendering ==================== */

  function showQuickError(msg) {
    els.quickErrorText.textContent = msg;
    els.quickError.hidden = false;
  }

  function hideQuickError() {
    els.quickError.hidden = true;
  }

  function renderCategoryChips(container, type, selectedCat, onSelect) {
    container.innerHTML = '';
    const list = CATEGORIES[type] || CATEGORIES.expense;
    list.forEach((cat) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'chip' + (selectedCat === cat ? ' chip--active' : '');
      btn.textContent = cat;
      btn.addEventListener('click', () => {
        haptic(8);
        onSelect(selectedCat === cat ? '' : cat);
      });
      container.appendChild(btn);
    });
  }

  function renderQuickLog() {
    // Type segmented buttons
    const isIncome = state.type === 'income';
    els.btnTypeExpense.classList.toggle('segmented__btn--active', !isIncome);
    els.btnTypeExpense.setAttribute('aria-selected', String(!isIncome));
    els.btnTypeIncome.classList.toggle('segmented__btn--active', isIncome);
    els.btnTypeIncome.setAttribute('aria-selected', String(isIncome));

    // Amount box
    const amountNum = parseRawAmount(state.amountRaw);
    const formatted = formatRawAmount(state.amountRaw);
    els.amountBox.setAttribute('data-type', state.type);
    els.amountBox.classList.toggle('is-zero', amountNum === 0 && !state.amountRaw);
    els.amountSign.textContent = isIncome ? '+' : '-';
    els.amountValue.textContent = formatted;

    // Dynamic font scaling for long numbers (Edge case #9)
    els.amountDisplay.classList.toggle('amount-display--md', formatted.length > 9 && formatted.length <= 12);
    els.amountDisplay.classList.toggle('amount-display--sm', formatted.length > 12);

    // Subhint
    if (state.slip && amountNum === 0) {
      els.amountSubhint.textContent = 'พร้อมส่งสลิปทันที (ติดป้าย "รอใส่ยอด" ไว้เติมทีหลังได้)';
      els.amountSubhint.classList.add('amount-subhint--warn');
    } else if (amountNum > 0) {
      els.amountSubhint.textContent = state.slip
        ? 'พร้อมบันทึกยอดเงิน + สลิป'
        : isIncome
          ? 'บันทึกรายรับ'
          : 'บันทึกรายจ่าย';
      els.amountSubhint.classList.remove('amount-subhint--warn');
    } else {
      els.amountSubhint.textContent = 'แตะตัวเลขด้านล่าง หรือแนบสลิปได้เลย';
      els.amountSubhint.classList.remove('amount-subhint--warn');
    }

    // Slip preview & button state
    if (state.slip) {
      els.slipPreview.hidden = false;
      els.slipPreviewImg.src = state.slip.dataUrl;
      els.slipPreviewSize.textContent = '(' + DB.formatBytes(state.slip.sizeBytes) + ')';
      els.btnAttachSlip.classList.add('slip-btn--attached');
      els.slipBtnLabel.textContent = 'เปลี่ยนสลิป';
    } else {
      els.slipPreview.hidden = true;
      els.slipPreviewImg.removeAttribute('src');
      els.btnAttachSlip.classList.remove('slip-btn--attached');
      els.slipBtnLabel.textContent = 'แนบสลิป';
    }

    // Note sync
    if (els.inputNote.value !== state.note) {
      els.inputNote.value = state.note;
    }
    els.btnClearNote.hidden = !state.note;

    // Categories
    renderCategoryChips(els.categoryChips, state.type, state.category, (cat) => {
      state.category = cat;
      saveDraft();
      renderQuickLog();
    });
  }

  function renderTodaySummary() {
    const now = Date.now();
    let exp = 0;
    let inc = 0;
    let pending = 0;

    for (const e of state.entries) {
      if (e.pendingAmount) pending++;
      if (!e.pendingAmount && e.amount > 0 && isSameLocalDay(e.createdAt, now)) {
        if (e.type === 'income') inc += e.amount;
        else exp += e.amount;
      }
    }

    els.todayExpense.textContent = '-฿' + formatMoney(exp);
    els.todayIncome.textContent = '+฿' + formatMoney(inc);
    els.pendingCount.textContent = String(pending);
    els.navPendingDot.hidden = pending === 0;
  }

  /* ==================== Custom Numpad Logic ==================== */

  function handleNumpadKey(key) {
    hideQuickError();

    if (key === 'submit') {
      submitQuickEntry();
      return;
    }

    haptic(8);

    if (key === 'clear') {
      state.amountRaw = '';
      saveDraft();
      renderQuickLog();
      return;
    }

    if (key === 'backspace') {
      state.amountRaw = state.amountRaw.slice(0, -1);
      saveDraft();
      renderQuickLog();
      return;
    }

    if (key === '.') {
      if (state.amountRaw.includes('.')) return;
      state.amountRaw = state.amountRaw ? state.amountRaw + '.' : '0.';
      saveDraft();
      renderQuickLog();
      return;
    }

    // Digits '0'-'9' or '00'
    const raw = state.amountRaw;
    if (raw.includes('.')) {
      const [, dec] = raw.split('.');
      if (dec.length >= 2) return;
      const toAdd = key === '00' ? '0'.repeat(Math.min(2, 2 - dec.length)) : key;
      state.amountRaw = raw + toAdd;
    } else {
      if ((raw === '' || raw === '0') && (key === '0' || key === '00')) {
        state.amountRaw = '0';
      } else {
        const base = raw === '0' ? '' : raw;
        const candidate = base + key;
        if (candidate.length > 10) return; // Max 9,999,999,999
        state.amountRaw = candidate;
      }
    }

    saveDraft();
    renderQuickLog();
  }

  function flashKeyPress(keyValue) {
    const btn = els.numpad.querySelector(`[data-key="${keyValue}"]`);
    if (!btn) return;
    btn.classList.add('is-pressed');
    setTimeout(() => btn.classList.remove('is-pressed'), 100);
  }

  async function handleSlipFilePicked(file) {
    if (!file) return;
    hideQuickError();
    try {
      const compressed = await DB.compressSlipImage(file);
      state.slip = {
        dataUrl: compressed.dataUrl,
        sizeBytes: compressed.sizeBytes
      };
      haptic(14);
      renderQuickLog();
      showToast(`📷 แนบสลิปแล้ว (${DB.formatBytes(compressed.sizeBytes)})`, null, 2000);
    } catch (err) {
      haptic([20, 40, 20]);
      showQuickError(err.message || 'ไม่สามารถอ่านรูปสลิปได้');
    }
  }

  async function submitQuickEntry() {
    if (state.isSubmitting) return;
    hideQuickError();

    const amount = parseRawAmount(state.amountRaw);
    const hasSlip = Boolean(state.slip);

    if (amount <= 0 && !hasSlip) {
      haptic([18, 35, 18]);
      els.amountBox.classList.remove('is-shaking');
      void els.amountBox.offsetWidth;
      els.amountBox.classList.add('is-shaking');
      showQuickError('ใส่ยอดเงินหรือแนบสลิปก่อนบันทึก');
      return;
    }

    state.isSubmitting = true;
    els.btnSubmit.setAttribute('data-loading', 'true');

    const snapshotDraft = {
      type: state.type,
      amountRaw: state.amountRaw,
      category: state.category,
      note: state.note,
      slip: state.slip ? { ...state.slip } : null
    };

    const entry = {
      id: DB.generateId(),
      type: state.type,
      amount: amount > 0 ? amount : null,
      pendingAmount: amount <= 0,
      category: state.category,
      note: state.note.trim(),
      slipDataUrl: state.slip ? state.slip.dataUrl : null,
      slipSizeBytes: state.slip ? state.slip.sizeBytes : 0,
      createdAt: Date.now()
    };

    try {
      await DB.putEntry(entry);
      state.entries.unshift(entry);
      haptic(16);

      clearDraft();
      renderQuickLog();
      renderTodaySummary();

      const label = entry.pendingAmount
        ? '✓ บันทึกสลิปแล้ว (รอใส่ยอด)'
        : `✓ บันทึก ${entry.type === 'income' ? '+' : '-'}฿${formatMoney(entry.amount)} แล้ว`;

      showToast(
        label,
        async () => {
          await DB.deleteEntry(entry.id);
          state.entries = state.entries.filter((x) => x.id !== entry.id);
          // Restore draft so user can fix mistake immediately
          state.type = snapshotDraft.type;
          state.amountRaw = snapshotDraft.amountRaw;
          state.category = snapshotDraft.category;
          state.note = snapshotDraft.note;
          state.slip = snapshotDraft.slip;
          saveDraft();
          renderQuickLog();
          renderTodaySummary();
          if (state.currentView === 'history') renderHistory();
          if (state.currentView === 'backup') renderBackupStats();
          showToast('↩ ยกเลิกการบันทึกแล้ว นำข้อมูลกลับมาแก้ไขได้', null, 2400);
        },
        5000
      );
    } catch (err) {
      haptic([25, 40, 25]);
      showQuickError(err.message || 'บันทึกข้อมูลไม่สำเร็จ');
    } finally {
      setTimeout(() => {
        state.isSubmitting = false;
        els.btnSubmit.removeAttribute('data-loading');
      }, 300);
    }
  }

  /* ==================== History View ==================== */

  function renderHistory() {
    els.historyError.hidden = true;

    let totalExp = 0;
    let totalInc = 0;
    for (const e of state.entries) {
      if (!e.pendingAmount && e.amount > 0) {
        if (e.type === 'income') totalInc += e.amount;
        else totalExp += e.amount;
      }
    }

    const net = totalInc - totalExp;
    els.historyTotalExpense.textContent = '-฿' + formatMoney(totalExp);
    els.historyTotalIncome.textContent = '+฿' + formatMoney(totalInc);
    els.historyBalance.textContent = (net >= 0 ? '+฿' : '-฿') + formatMoney(Math.abs(net));

    // Sync active filter chip
    els.historyFilters.querySelectorAll('.filter-chip').forEach((btn) => {
      const active = btn.dataset.filter === state.historyFilter;
      btn.classList.toggle('filter-chip--active', active);
      btn.setAttribute('aria-selected', String(active));
    });

    const filtered = state.entries.filter((e) => {
      if (state.historyFilter === 'expense') return e.type === 'expense';
      if (state.historyFilter === 'income') return e.type === 'income';
      if (state.historyFilter === 'pending') return e.pendingAmount;
      return true;
    });

    els.historyList.innerHTML = '';

    if (filtered.length === 0) {
      els.historyEmpty.hidden = false;
      if (state.entries.length === 0) {
        els.historyEmptyTitle.textContent = 'ยังไม่มีรายการบันทึก';
        els.historyEmptyDesc.textContent = 'เริ่มจดรายรับ-รายจ่ายหรือแนบสลิปเก็บไว้ได้เลย ใช้เวลาไม่ถึง 3 วินาที';
        els.btnEmptyCta.textContent = '⚡ ไปจดรายการแรก';
        els.btnEmptyCta.dataset.action = 'go-quick';
      } else {
        els.historyEmptyTitle.textContent = 'ไม่พบรายการในตัวกรองนี้';
        els.historyEmptyDesc.textContent =
          state.historyFilter === 'pending'
            ? 'เยี่ยมมาก! ไม่มีสลิปที่ค้างรอใส่ยอดแล้ว'
            : 'ลองเปลี่ยนตัวกรองเพื่อดูรายการทั้งหมด';
        els.btnEmptyCta.textContent = 'แสดงรายการทั้งหมด';
        els.btnEmptyCta.dataset.action = 'reset-filter';
      }
      return;
    }

    els.historyEmpty.hidden = true;

    // Group by local calendar day
    const groups = new Map();
    for (const entry of filtered) {
      const d = new Date(entry.createdAt);
      const dayKey = `${d.getFullYear()}-${d.getMonth() + 1}-${d.getDate()}`;
      if (!groups.has(dayKey)) {
        groups.set(dayKey, { ts: entry.createdAt, items: [], net: 0 });
      }
      const g = groups.get(dayKey);
      g.items.push(entry);
      if (!entry.pendingAmount && entry.amount > 0) {
        g.net += entry.type === 'income' ? entry.amount : -entry.amount;
      }
    }

    const frag = document.createDocumentFragment();
    groups.forEach((group) => {
      const section = document.createElement('div');
      section.className = 'date-group';

      const header = document.createElement('div');
      header.className = 'date-group__header';
      const dateLabel = document.createElement('span');
      dateLabel.textContent = formatDayHeading(group.ts);
      const netLabel = document.createElement('span');
      netLabel.className = 'date-group__net tnum';
      netLabel.textContent = (group.net >= 0 ? '+฿' : '-฿') + formatMoney(Math.abs(group.net));
      header.append(dateLabel, netLabel);
      section.appendChild(header);

      for (const entry of group.items) {
        section.appendChild(createEntryCard(entry));
      }

      frag.appendChild(section);
    });

    els.historyList.appendChild(frag);
  }

  function createEntryCard(entry) {
    const card = document.createElement('article');
    card.className = 'entry-card' + (entry.pendingAmount ? ' entry-card--pending' : '');

    const mainBtn = document.createElement('button');
    mainBtn.type = 'button';
    mainBtn.className = 'entry-card__main';
    mainBtn.addEventListener('click', () => {
      haptic(8);
      openEditModal(entry.id);
    });

    const thumb = document.createElement('div');
    thumb.className = 'entry-thumb';
    if (entry.slipDataUrl) {
      const img = document.createElement('img');
      img.src = entry.slipDataUrl;
      img.alt = 'สลิป';
      thumb.appendChild(img);
    } else {
      thumb.textContent = entry.type === 'income' ? '💰' : '💸';
    }

    const info = document.createElement('div');
    info.className = 'entry-info';

    const title = document.createElement('div');
    title.className = 'entry-title';
    title.textContent =
      entry.note ||
      entry.category ||
      (entry.pendingAmount ? 'สลิป (รอระบุยอด)' : entry.type === 'income' ? 'รายรับ' : 'รายจ่าย');

    const meta = document.createElement('div');
    meta.className = 'entry-meta';

    const timeSpan = document.createElement('span');
    timeSpan.className = 'tnum';
    timeSpan.textContent = formatTime(entry.createdAt);
    meta.appendChild(timeSpan);

    if (entry.category) {
      const catTag = document.createElement('span');
      catTag.className = 'entry-tag';
      catTag.textContent = entry.category;
      meta.appendChild(catTag);
    }

    if (entry.pendingAmount) {
      const pendTag = document.createElement('span');
      pendTag.className = 'entry-tag entry-tag--pending';
      pendTag.textContent = 'แตะเติมยอด';
      meta.appendChild(pendTag);
    } else if (entry.slipDataUrl) {
      const slipTag = document.createElement('span');
      slipTag.className = 'entry-tag';
      slipTag.textContent = '📷 สลิป';
      meta.appendChild(slipTag);
    }

    info.append(title, meta);

    const right = document.createElement('div');
    right.className = 'entry-right';

    const amt = document.createElement('div');
    if (entry.pendingAmount) {
      amt.className = 'entry-amount entry-amount--pending';
      amt.textContent = 'รอใส่ยอด';
    } else {
      amt.className =
        'entry-amount tnum ' +
        (entry.type === 'income' ? 'entry-amount--income' : 'entry-amount--expense');
      amt.textContent = (entry.type === 'income' ? '+฿' : '-฿') + formatMoney(entry.amount);
    }
    right.appendChild(amt);

    mainBtn.append(thumb, info, right);

    // Delete button (>= 44x44px) — instant delete + Undo Toast (UX Rule #3)
    const delBtn = document.createElement('button');
    delBtn.type = 'button';
    delBtn.className = 'entry-del-btn';
    delBtn.setAttribute('aria-label', 'ลบรายการนี้');
    delBtn.textContent = '🗑';
    delBtn.addEventListener('click', (ev) => {
      ev.stopPropagation();
      deleteEntryWithUndo(entry.id);
    });

    card.append(mainBtn, delBtn);
    return card;
  }

  async function deleteEntryWithUndo(id) {
    const idx = state.entries.findIndex((e) => e.id === id);
    if (idx === -1) return;
    const removed = state.entries[idx];

    haptic(14);
    try {
      await DB.deleteEntry(id);
      state.entries.splice(idx, 1);
      renderTodaySummary();
      if (state.currentView === 'history') renderHistory();
      if (state.currentView === 'backup') renderBackupStats();

      showToast(
        '🗑 ลบรายการแล้ว',
        async () => {
          await DB.putEntry(removed);
          state.entries.push(removed);
          state.entries.sort((a, b) => (b.createdAt || 0) - (a.createdAt || 0));
          renderTodaySummary();
          if (state.currentView === 'history') renderHistory();
          if (state.currentView === 'backup') renderBackupStats();
          showToast('↩ กู้คืนรายการกลับมาแล้ว', null, 2200);
        },
        5000
      );
    } catch (err) {
      showToast('⚠️ ลบรายการไม่สำเร็จ: ' + (err.message || ''), null, 3500);
    }
  }

  /* ==================== Edit Modal ==================== */

  function openEditModal(id) {
    const entry = state.entries.find((e) => e.id === id);
    if (!entry) return;

    state.editingId = entry.id;
    state.editType = entry.type;
    state.editCategory = entry.category || '';
    state.editSlip = entry.slipDataUrl
      ? { dataUrl: entry.slipDataUrl, sizeBytes: entry.slipSizeBytes || 0 }
      : null;

    els.editAmount.value = entry.pendingAmount || entry.amount == null ? '' : String(entry.amount);
    els.editNote.value = entry.note || '';
    els.editError.hidden = true;

    renderEditModalDynamic();
    els.modalEdit.hidden = false;

    if (entry.pendingAmount) {
      setTimeout(() => els.editAmount.focus(), 180);
    }
  }

  function closeEditModal() {
    els.modalEdit.hidden = true;
    state.editingId = null;
    els.inputEditSlip.value = '';
  }

  function renderEditModalDynamic() {
    els.editTypeSegmented.querySelectorAll('[data-edit-type]').forEach((btn) => {
      btn.classList.toggle('segmented__btn--active', btn.dataset.editType === state.editType);
    });

    if (state.editSlip) {
      els.editSlipBox.hidden = false;
      els.editSlipImg.src = state.editSlip.dataUrl;
      els.btnEditAddSlip.hidden = true;
    } else {
      els.editSlipBox.hidden = true;
      els.editSlipImg.removeAttribute('src');
      els.btnEditAddSlip.hidden = false;
    }

    renderCategoryChips(els.editCategoryChips, state.editType, state.editCategory, (cat) => {
      state.editCategory = cat;
      renderEditModalDynamic();
    });
  }

  async function saveEditModal() {
    if (!state.editingId) return;
    els.editError.hidden = true;

    const rawAmt = els.editAmount.value.trim().replace(/,/g, '');
    let amount = null;
    if (rawAmt !== '') {
      const parsed = Number(rawAmt);
      if (!Number.isFinite(parsed) || parsed < 0) {
        els.editErrorText.textContent = 'กรุณากรอกจำนวนเงินให้ถูกต้อง';
        els.editError.hidden = false;
        return;
      }
      if (parsed > 0) {
        amount = Math.round(parsed * 100) / 100;
      }
    }

    if (amount === null && !state.editSlip) {
      els.editErrorText.textContent = 'ต้องระบุจำนวนเงินมากกว่า 0 หรือมีรูปสลิปอย่างน้อย 1 อย่าง';
      els.editError.hidden = false;
      return;
    }

    const existing = state.entries.find((e) => e.id === state.editingId);
    if (!existing) return;

    const updated = {
      ...existing,
      type: state.editType,
      amount: amount,
      pendingAmount: amount === null,
      category: state.editCategory,
      note: els.editNote.value.trim().slice(0, 80),
      slipDataUrl: state.editSlip ? state.editSlip.dataUrl : null,
      slipSizeBytes: state.editSlip ? state.editSlip.sizeBytes : 0
    };

    try {
      await DB.putEntry(updated);
      const idx = state.entries.findIndex((e) => e.id === updated.id);
      if (idx !== -1) state.entries[idx] = updated;
      haptic(14);
      closeEditModal();
      renderTodaySummary();
      renderHistory();
      showToast('✓ บันทึกการแก้ไขแล้ว', null, 2200);
    } catch (err) {
      els.editErrorText.textContent = err.message || 'บันทึกการแก้ไขไม่สำเร็จ';
      els.editError.hidden = false;
    }
  }

  /* ==================== Debts Tracker ==================== */

  function getDebtRemaining(debt) {
    return Math.max(0, Math.round(((debt.totalAmount || 0) - (debt.paidAmount || 0)) * 100) / 100);
  }

  function isDebtPaid(debt) {
    return getDebtRemaining(debt) <= 0;
  }

  function parseLocalDate(isoDateStr) {
    if (!isoDateStr || !/^\d{4}-\d{2}-\d{2}$/.test(isoDateStr)) return null;
    const [y, m, d] = isoDateStr.split('-').map(Number);
    return new Date(y, m - 1, d);
  }

  function getDueStatus(debt) {
    if (isDebtPaid(debt)) {
      return { state: 'paid', label: '✓ ชำระครบแล้ว', diffDays: Infinity };
    }
    const dueObj = parseLocalDate(debt.dueDate);
    if (!dueObj) {
      return { state: 'none', label: '', diffDays: Infinity };
    }

    const now = new Date();
    const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    const diffDays = Math.round((dueObj.getTime() - today.getTime()) / 86400000);

    if (diffDays < 0) {
      return { state: 'overdue', label: `เลยกำหนด ${Math.abs(diffDays)} วัน`, diffDays };
    }
    if (diffDays === 0) {
      return { state: 'soon', label: 'ครบกำหนดวันนี้', diffDays: 0 };
    }
    if (diffDays <= 3) {
      return { state: 'soon', label: `ครบกำหนดใน ${diffDays} วัน`, diffDays };
    }
    const formatted = dueObj.toLocaleDateString('th-TH', { day: 'numeric', month: 'short', year: '2-digit' });
    return { state: 'due', label: `ครบกำหนด ${formatted}`, diffDays };
  }

  function updateDebtIndicators() {
    let openCount = 0;
    let overdueCount = 0;

    for (const d of state.debts) {
      if (!isDebtPaid(d)) {
        openCount++;
        if (getDueStatus(d).state === 'overdue') overdueCount++;
      }
    }

    els.debtsOpenCount.textContent = String(openCount);
    els.navOverdueDot.hidden = overdueCount === 0;
  }

  function renderDebts() {
    els.debtsError.hidden = true;
    updateDebtIndicators();

    let totalOwe = 0;
    let totalOwed = 0;
    let overdueCount = 0;

    for (const d of state.debts) {
      const rem = getDebtRemaining(d);
      if (rem > 0) {
        if (d.direction === 'owed') totalOwed += rem;
        else totalOwe += rem;
        if (getDueStatus(d).state === 'overdue') overdueCount++;
      }
    }

    els.debtsTotalOwe.textContent = '฿' + formatMoney(totalOwe);
    els.debtsTotalOwed.textContent = '฿' + formatMoney(totalOwed);

    if (overdueCount > 0) {
      els.debtsOverdueSummary.innerHTML = `<strong style="color:var(--danger)" class="tnum">⚠ มี ${overdueCount} รายการเลยกำหนดชำระ</strong>`;
    } else {
      els.debtsOverdueSummary.textContent = 'ติดตามยอดค้างจ่าย & เงินรอรับคืน';
    }

    els.debtsFilters.querySelectorAll('[data-debt-filter]').forEach((btn) => {
      const active = btn.dataset.debtFilter === state.debtFilter;
      btn.classList.toggle('filter-chip--active', active);
      btn.setAttribute('aria-selected', String(active));
    });

    const filtered = state.debts.filter((d) => {
      const paid = isDebtPaid(d);
      if (state.debtFilter === 'open') return !paid;
      if (state.debtFilter === 'owe') return !paid && d.direction !== 'owed';
      if (state.debtFilter === 'owed') return !paid && d.direction === 'owed';
      if (state.debtFilter === 'paid') return paid;
      return true;
    });

    // Sort: unpaid first, overdue/earliest dueDate first, then newest createdAt
    filtered.sort((a, b) => {
      const paidDiff = Number(isDebtPaid(a)) - Number(isDebtPaid(b));
      if (paidDiff !== 0) return paidDiff;
      const dueA = getDueStatus(a).diffDays;
      const dueB = getDueStatus(b).diffDays;
      if (dueA !== dueB) return dueA - dueB;
      return (b.createdAt || 0) - (a.createdAt || 0);
    });

    els.debtsList.innerHTML = '';

    if (filtered.length === 0) {
      els.debtsEmpty.hidden = false;
      if (state.debts.length === 0) {
        els.debtsEmptyTitle.textContent = 'ยังไม่มีรายการหนี้ค้างชำระ';
        els.debtsEmptyDesc.textContent = 'เพิ่มบิลค้างจ่าย บัตรเครดิต หรือยอดที่เพื่อนยืมไว้ เพื่อติดตามวันครบกำหนดและทยอยจ่ายได้เลย';
        els.btnDebtsEmptyCta.textContent = '+ เพิ่มรายการหนี้แรก';
        els.btnDebtsEmptyCta.dataset.action = 'add-debt';
      } else if (state.debtFilter === 'open') {
        els.debtsEmptyTitle.textContent = 'ไม่มีหนี้ค้างชำระแล้ว!';
        els.debtsEmptyDesc.textContent = 'เยี่ยมมาก คุณจัดการรายการหนี้ทั้งหมดครบเรียบร้อยแล้ว';
        els.btnDebtsEmptyCta.textContent = 'ดูรายการที่ชำระครบแล้ว';
        els.btnDebtsEmptyCta.dataset.action = 'show-paid';
      } else {
        els.debtsEmptyTitle.textContent = 'ไม่พบรายการในตัวกรองนี้';
        els.debtsEmptyDesc.textContent = 'ลองสลับตัวกรองด้านบน หรือเพิ่มรายการหนี้ใหม่';
        els.btnDebtsEmptyCta.textContent = 'ดูรายการที่ค้างอยู่';
        els.btnDebtsEmptyCta.dataset.action = 'show-open';
      }
      return;
    }

    els.debtsEmpty.hidden = true;
    const frag = document.createDocumentFragment();
    for (const debt of filtered) {
      frag.appendChild(createDebtCard(debt));
    }
    els.debtsList.appendChild(frag);
  }

  function createDebtCard(debt) {
    const remaining = getDebtRemaining(debt);
    const paid = remaining <= 0;
    const dueInfo = getDueStatus(debt);
    const isOwed = debt.direction === 'owed';
    const pct = debt.totalAmount > 0 ? Math.min(100, Math.round((debt.paidAmount / debt.totalAmount) * 100)) : 100;

    const card = document.createElement('article');
    card.className = 'debt-card';
    if (paid) card.classList.add('debt-card--paid');
    else if (dueInfo.state === 'overdue') card.classList.add('debt-card--overdue');
    else if (dueInfo.state === 'soon') card.classList.add('debt-card--soon');

    // Top row
    const top = document.createElement('div');
    top.className = 'debt-card__top';

    const titleWrap = document.createElement('div');
    titleWrap.className = 'debt-card__title-wrap';

    const titleEl = document.createElement('div');
    titleEl.className = 'debt-card__title';
    titleEl.textContent = debt.title;

    const badges = document.createElement('div');
    badges.className = 'debt-card__badges';

    const dirBadge = document.createElement('span');
    dirBadge.className = 'debt-badge ' + (isOwed ? 'debt-badge--owed' : 'debt-badge--owe');
    dirBadge.textContent = isOwed ? 'เขาค้างเรา' : 'เราต้องจ่าย';
    badges.appendChild(dirBadge);

    if (dueInfo.label) {
      const dueBadge = document.createElement('span');
      dueBadge.className = 'debt-badge tnum debt-badge--' + dueInfo.state;
      dueBadge.textContent = dueInfo.label;
      badges.appendChild(dueBadge);
    }

    titleWrap.append(titleEl, badges);

    const amountCol = document.createElement('div');
    amountCol.className = 'debt-card__amount-col';
    const remLabel = document.createElement('div');
    remLabel.className = 'debt-card__remaining-label';
    remLabel.textContent = paid ? 'ยอดเดิม' : 'คงเหลือ';
    const remVal = document.createElement('div');
    remVal.className =
      'debt-card__remaining tnum ' +
      (paid ? 'debt-card__remaining--paid' : isOwed ? 'debt-card__remaining--owed' : 'debt-card__remaining--owe');
    remVal.textContent = '฿' + formatMoney(paid ? debt.totalAmount : remaining);
    amountCol.append(remLabel, remVal);

    top.append(titleWrap, amountCol);
    card.appendChild(top);

    // Progress bar
    const prog = document.createElement('div');
    prog.className = 'debt-progress';
    const bar = document.createElement('div');
    bar.className = 'debt-progress__bar';
    const fill = document.createElement('div');
    fill.className = 'debt-progress__fill' + (paid ? ' debt-progress__fill--done' : '');
    fill.style.width = pct + '%';
    bar.appendChild(fill);

    const meta = document.createElement('div');
    meta.className = 'debt-progress__meta tnum';
    const leftMeta = document.createElement('span');
    leftMeta.textContent = `ชำระแล้ว ฿${formatMoney(debt.paidAmount)} / ฿${formatMoney(debt.totalAmount)}`;
    const rightMeta = document.createElement('span');
    rightMeta.textContent = pct + '%';
    meta.append(leftMeta, rightMeta);
    prog.append(bar, meta);
    card.appendChild(prog);

    if (debt.note) {
      const noteEl = document.createElement('p');
      noteEl.className = 'debt-card__note';
      noteEl.textContent = debt.note;
      card.appendChild(noteEl);
    }

    // Actions row (all >= 44px)
    const actions = document.createElement('div');
    actions.className = 'debt-card__actions';

    if (!paid) {
      const payBtn = document.createElement('button');
      payBtn.type = 'button';
      payBtn.className = 'btn btn--primary btn--pay';
      payBtn.textContent = isOwed ? '✓ บันทึกรับเงินคืน' : '💳 บันทึกการจ่ายหนี้';
      payBtn.addEventListener('click', () => {
        haptic(10);
        openPayDebtModal(debt.id);
      });
      actions.appendChild(payBtn);
    }

    const editBtn = document.createElement('button');
    editBtn.type = 'button';
    editBtn.className = 'btn btn--secondary btn--sm';
    editBtn.textContent = 'แก้ไข';
    editBtn.addEventListener('click', () => {
      haptic(8);
      openDebtModal(debt.id);
    });

    const delBtn = document.createElement('button');
    delBtn.type = 'button';
    delBtn.className = 'entry-del-btn';
    delBtn.setAttribute('aria-label', 'ลบรายการหนี้นี้');
    delBtn.textContent = '🗑';
    delBtn.addEventListener('click', () => deleteDebtWithUndo(debt.id));

    actions.append(editBtn, delBtn);
    card.appendChild(actions);

    return card;
  }

  function openDebtModal(debtId) {
    els.debtError.hidden = true;
    const existing = debtId ? state.debts.find((d) => d.id === debtId) : null;

    if (existing) {
      state.editingDebtId = existing.id;
      state.debtDirection = existing.direction === 'owed' ? 'owed' : 'owe';
      els.debtModalTitle.textContent = 'แก้ไขรายการหนี้';
      els.debtTitle.value = existing.title;
      els.debtTotal.value = String(existing.totalAmount);
      els.debtDue.value = existing.dueDate || '';
      els.debtNote.value = existing.note || '';
      els.btnDebtDelete.hidden = false;
      els.btnDebtSave.textContent = '✓ บันทึกการแก้ไข';
    } else {
      state.editingDebtId = null;
      state.debtDirection = state.debtFilter === 'owed' ? 'owed' : 'owe';
      els.debtModalTitle.textContent = 'เพิ่มหนี้ค้างชำระ';
      els.debtTitle.value = '';
      els.debtTotal.value = '';
      els.debtDue.value = '';
      els.debtNote.value = '';
      els.btnDebtDelete.hidden = true;
      els.btnDebtSave.textContent = '✓ บันทึกรายการหนี้';
    }

    renderDebtDirectionButtons();
    els.modalDebt.hidden = false;
    setTimeout(() => els.debtTitle.focus(), 160);
  }

  function closeDebtModal() {
    els.modalDebt.hidden = true;
    state.editingDebtId = null;
  }

  function renderDebtDirectionButtons() {
    els.debtDirectionSegmented.querySelectorAll('[data-debt-dir]').forEach((btn) => {
      btn.classList.toggle('segmented__btn--active', btn.dataset.debtDir === state.debtDirection);
    });
  }

  async function saveDebtModal() {
    els.debtError.hidden = true;
    const title = els.debtTitle.value.trim().slice(0, 80);
    const rawTotal = els.debtTotal.value.trim().replace(/,/g, '');
    const totalNum = Number(rawTotal);

    if (!title) {
      els.debtErrorText.textContent = 'กรุณาใส่ชื่อรายการหนี้ หรือชื่อเจ้าหนี้/ลูกหนี้';
      els.debtError.hidden = false;
      els.debtTitle.focus();
      return;
    }

    if (!rawTotal || !Number.isFinite(totalNum) || totalNum <= 0) {
      els.debtErrorText.textContent = 'กรุณาระบุยอดหนี้ที่มากกว่า 0';
      els.debtError.hidden = false;
      els.debtTotal.focus();
      return;
    }

    const totalAmount = Math.round(totalNum * 100) / 100;
    const dueDate = /^\d{4}-\d{2}-\d{2}$/.test(els.debtDue.value) ? els.debtDue.value : null;
    const note = els.debtNote.value.trim().slice(0, 120);
    const now = Date.now();

    const existing = state.editingDebtId ? state.debts.find((d) => d.id === state.editingDebtId) : null;
    const debt = existing
      ? {
          ...existing,
          direction: state.debtDirection,
          title,
          totalAmount,
          paidAmount: Math.min(totalAmount, existing.paidAmount || 0),
          dueDate,
          note,
          updatedAt: now
        }
      : {
          id: DB.generateId('debt'),
          direction: state.debtDirection,
          title,
          totalAmount,
          paidAmount: 0,
          dueDate,
          note,
          payments: [],
          createdAt: now,
          updatedAt: now
        };

    try {
      await DB.putDebt(debt);
      if (existing) {
        const idx = state.debts.findIndex((d) => d.id === debt.id);
        if (idx !== -1) state.debts[idx] = debt;
      } else {
        state.debts.unshift(debt);
      }

      haptic(14);
      closeDebtModal();
      renderDebts();
      if (state.currentView === 'backup') renderBackupStats();
      showToast(existing ? '✓ แก้ไขรายการหนี้แล้ว' : `✓ เพิ่มหนี้ "${debt.title}" แล้ว`, null, 2500);
    } catch (err) {
      els.debtErrorText.textContent = err.message || 'บันทึกรายการหนี้ไม่สำเร็จ';
      els.debtError.hidden = false;
    }
  }

  async function deleteDebtWithUndo(id) {
    const idx = state.debts.findIndex((d) => d.id === id);
    if (idx === -1) return;
    const removed = state.debts[idx];

    haptic(14);
    try {
      await DB.deleteDebt(id);
      state.debts.splice(idx, 1);
      renderDebts();
      if (state.currentView === 'backup') renderBackupStats();

      showToast(
        `🗑 ลบหนี้ "${removed.title}" แล้ว`,
        async () => {
          await DB.putDebt(removed);
          state.debts.push(removed);
          renderDebts();
          if (state.currentView === 'backup') renderBackupStats();
          showToast('↩ กู้คืนรายการหนี้กลับมาแล้ว', null, 2200);
        },
        5000
      );
    } catch (err) {
      showToast('⚠️ ลบรายการหนี้ไม่สำเร็จ: ' + (err.message || ''), null, 3500);
    }
  }

  function openPayDebtModal(debtId) {
    const debt = state.debts.find((d) => d.id === debtId);
    if (!debt) return;
    const remaining = getDebtRemaining(debt);
    if (remaining <= 0) return;

    state.payingDebtId = debt.id;
    state.paySlip = null;
    const isOwed = debt.direction === 'owed';

    els.payModalTitle.textContent = isOwed ? 'บันทึกรับเงินคืน' : 'บันทึกการชำระหนี้';
    els.payDebtTitle.textContent = debt.title;
    els.payDebtRemaining.textContent = '฿' + formatMoney(remaining);
    els.payAmount.value = String(remaining);
    els.paySyncLedger.checked = true;
    els.paySyncLabel.textContent = isOwed
      ? 'บันทึกลงรายการรายรับอัตโนมัติ'
      : 'บันทึกลงรายการรายจ่ายอัตโนมัติ';
    els.payNote.value = '';
    els.payError.hidden = true;
    els.inputPaySlip.value = '';
    renderPaySlipUI();

    els.modalDebtPay.hidden = false;
  }

  function closePayDebtModal() {
    els.modalDebtPay.hidden = true;
    state.payingDebtId = null;
    state.paySlip = null;
    els.inputPaySlip.value = '';
  }

  function renderPaySlipUI() {
    const syncOn = els.paySyncLedger.checked;
    els.paySlipGroup.hidden = !syncOn;

    if (state.paySlip) {
      els.paySlipPreview.hidden = false;
      els.paySlipImg.src = state.paySlip.dataUrl;
      els.paySlipSize.textContent = '(' + DB.formatBytes(state.paySlip.sizeBytes) + ')';
      els.btnPayAttachSlip.textContent = '📷 เปลี่ยนสลิปการจ่ายหนี้';
    } else {
      els.paySlipPreview.hidden = true;
      els.paySlipImg.removeAttribute('src');
      els.btnPayAttachSlip.textContent = '📷 แนบสลิปการจ่ายหนี้ (ไม่บังคับ)';
    }
  }

  async function confirmDebtPayment() {
    if (!state.payingDebtId) return;
    els.payError.hidden = true;

    const debt = state.debts.find((d) => d.id === state.payingDebtId);
    if (!debt) return;

    const remaining = getDebtRemaining(debt);
    const rawVal = els.payAmount.value.trim().replace(/,/g, '');
    const payNum = Number(rawVal);

    if (!rawVal || !Number.isFinite(payNum) || payNum <= 0) {
      els.payErrorText.textContent = 'กรุณาระบุยอดชำระที่มากกว่า 0';
      els.payError.hidden = false;
      return;
    }

    const payAmount = Math.round(payNum * 100) / 100;
    if (payAmount > remaining + 0.001) {
      els.payErrorText.textContent = `ยอดชำระเกินยอดคงเหลือ (฿${formatMoney(remaining)})`;
      els.payError.hidden = false;
      return;
    }

    const priorDebtSnapshot = JSON.parse(JSON.stringify(debt));
    const syncToLedger = els.paySyncLedger.checked;
    const payNote = els.payNote.value.trim().slice(0, 80);
    const now = Date.now();
    let createdEntry = null;

    if (syncToLedger) {
      const isOwed = debt.direction === 'owed';
      createdEntry = {
        id: DB.generateId('entry'),
        type: isOwed ? 'income' : 'expense',
        amount: payAmount,
        pendingAmount: false,
        category: isOwed ? 'รับคืนหนี้' : 'ชำระหนี้',
        note: debt.title + (payNote ? ' - ' + payNote : ''),
        slipDataUrl: state.paySlip ? state.paySlip.dataUrl : null,
        slipSizeBytes: state.paySlip ? state.paySlip.sizeBytes : 0,
        createdAt: now
      };
    }

    const updatedDebt = {
      ...debt,
      paidAmount: Math.min(debt.totalAmount, Math.round((debt.paidAmount + payAmount) * 100) / 100),
      payments: [
        ...(debt.payments || []),
        {
          id: DB.generateId('pay'),
          amount: payAmount,
          paidAt: now,
          note: payNote,
          entryId: createdEntry ? createdEntry.id : null
        }
      ],
      updatedAt: now
    };

    try {
      await DB.putDebt(updatedDebt);
      if (createdEntry) {
        await DB.putEntry(createdEntry);
        state.entries.unshift(createdEntry);
      }

      const idx = state.debts.findIndex((d) => d.id === updatedDebt.id);
      if (idx !== -1) state.debts[idx] = updatedDebt;

      haptic(16);
      closePayDebtModal();
      renderTodaySummary();
      renderDebts();
      if (state.currentView === 'backup') renderBackupStats();

      const doneNow = isDebtPaid(updatedDebt);
      const msg = doneNow
        ? `🎉 ปิดยอด "${updatedDebt.title}" ครบแล้ว!`
        : `✓ บันทึกชำระ ฿${formatMoney(payAmount)} แล้ว`;

      showToast(
        msg,
        async () => {
          await DB.putDebt(priorDebtSnapshot);
          const curIdx = state.debts.findIndex((d) => d.id === priorDebtSnapshot.id);
          if (curIdx !== -1) state.debts[curIdx] = priorDebtSnapshot;
          if (createdEntry) {
            await DB.deleteEntry(createdEntry.id);
            state.entries = state.entries.filter((e) => e.id !== createdEntry.id);
          }
          renderTodaySummary();
          renderDebts();
          if (state.currentView === 'history') renderHistory();
          if (state.currentView === 'backup') renderBackupStats();
          showToast('↩ ยกเลิกการบันทึกชำระหนี้แล้ว', null, 2400);
        },
        5000
      );
    } catch (err) {
      els.payErrorText.textContent = err.message || 'บันทึกการชำระไม่สำเร็จ';
      els.payError.hidden = false;
    }
  }

  /* ==================== Backup & Restore ==================== */

  function supportsFileSystemAccess() {
    return typeof window.showSaveFilePicker === 'function';
  }

  function createShareFile(content, filename, mimeType) {
    try {
      return new File([content], filename, { type: mimeType.split(';')[0] });
    } catch (_) {
      return null;
    }
  }

  function canShareFile(file) {
    try {
      return (
        Boolean(file) &&
        typeof navigator.share === 'function' &&
        typeof navigator.canShare === 'function' &&
        navigator.canShare({ files: [file] })
      );
    } catch (_) {
      return false;
    }
  }

  async function updateBackupButtonHint() {
    if (supportsFileSystemAccess()) {
      let savedHandle = null;
      try {
        savedHandle = await DB.getMeta(HANDLE_KEY_JSON);
      } catch (_) {}

      if (savedHandle && savedHandle.name) {
        els.exportJsonLabel.textContent = `⬇ บันทึกทับไฟล์เดิม (${savedHandle.name})`;
        els.exportJsonHint.textContent = 'เขียนทับไฟล์เดิมทันที ไม่มีไฟล์ซ้ำ';
        els.btnChangeBackupFile.hidden = false;
      } else {
        els.exportJsonLabel.textContent = `⬇ บันทึกไฟล์สำรอง (${BACKUP_JSON_FILENAME})`;
        els.exportJsonHint.textContent = 'เลือกตำแหน่งครั้งแรก ครั้งถัดไปเขียนทับไฟล์เดิมทันที';
        els.btnChangeBackupFile.hidden = true;
      }
      return;
    }

    els.btnChangeBackupFile.hidden = true;
    const probe = createShareFile('{}', BACKUP_JSON_FILENAME, 'application/json');
    if (canShareFile(probe)) {
      els.exportJsonLabel.textContent = `⬇ บันทึกไฟล์สำรอง (${BACKUP_JSON_FILENAME})`;
      els.exportJsonHint.textContent = 'เลือก "บันทึกไปยังแอปไฟล์" → กด "แทนที่" เพื่อทับไฟล์เก่า';
    } else {
      els.exportJsonLabel.textContent = `⬇ บันทึกไฟล์สำรอง (${BACKUP_JSON_FILENAME})`;
      els.exportJsonHint.textContent = 'ใช้ชื่อไฟล์เดิมคงที่ เก็บครบรับ-จ่าย สลิป และหนี้';
    }
  }

  function renderBackupStats() {
    const total = state.entries.length;
    const totalDebts = state.debts.length;
    const openDebts = state.debts.filter((d) => !isDebtPaid(d)).length;
    let slipCount = 0;
    let totalSlipBytes = 0;

    for (const e of state.entries) {
      if (e.slipDataUrl) {
        slipCount++;
        totalSlipBytes += e.slipSizeBytes || 0;
      }
    }

    els.statEntries.textContent = total.toLocaleString('th-TH') + ' รายการ';
    els.statDebts.textContent =
      totalDebts > 0
        ? `${totalDebts.toLocaleString('th-TH')} รายการ (ค้าง ${openDebts})`
        : '0 รายการ';
    els.statSlips.textContent = `${slipCount.toLocaleString('th-TH')} รูป (${DB.formatBytes(totalSlipBytes)})`;

    let lastTs = null;
    try {
      const saved = localStorage.getItem(LAST_BACKUP_KEY);
      if (saved) lastTs = Number(saved);
    } catch (_) {}

    if (lastTs && Number.isFinite(lastTs)) {
      els.statLastBackup.textContent = formatDateTime(lastTs);
    } else {
      els.statLastBackup.textContent = 'ยังไม่เคยสำรอง';
    }

    const daysSinceBackup = lastTs ? (Date.now() - lastTs) / 86400000 : Infinity;
    els.backupReminder.hidden = !((total + totalDebts) > 0 && daysSinceBackup > 14);
    updateBackupButtonHint();
  }

  function triggerDownload(content, filename, mimeType) {
    const blob = content instanceof Blob ? content : new Blob([content], { type: mimeType });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  async function saveWithOverwrite(content, options) {
    const { filename, mimeType, handleKey, description, extension, forcePickNew, shareTitle } = options;

    // Tier 1: Desktop Chrome/Edge — File System Access API (true silent in-place overwrite)
    if (supportsFileSystemAccess()) {
      let handle = null;
      if (!forcePickNew) {
        try {
          handle = await DB.getMeta(handleKey);
        } catch (_) {}
      }

      if (handle) {
        try {
          let perm = await handle.queryPermission({ mode: 'readwrite' });
          if (perm !== 'granted') {
            perm = await handle.requestPermission({ mode: 'readwrite' });
          }
          if (perm !== 'granted') handle = null;
        } catch (_) {
          handle = null;
        }
      }

      if (!handle) {
        try {
          handle = await window.showSaveFilePicker({
            suggestedName: filename,
            types: [{ description, accept: { [mimeType.split(';')[0]]: [extension] } }]
          });
          try {
            await DB.setMeta(handleKey, handle);
          } catch (_) {}
        } catch (err) {
          if (err && err.name === 'AbortError') {
            return { status: 'cancelled' };
          }
          handle = null;
        }
      }

      if (handle) {
        try {
          const writable = await handle.createWritable();
          await writable.write(content);
          await writable.close();
          return { status: 'overwritten', filename: handle.name || filename };
        } catch (err) {
          if (err && err.name === 'AbortError') {
            return { status: 'cancelled' };
          }
          // Saved handle may point to a moved/deleted file; clear it and re-pick next time
          try {
            await DB.deleteMeta(handleKey);
          } catch (_) {}
        }
      }
    }

    // Tier 2: iOS Safari / Mobile — Web Share Sheet (Save to Files -> Replace existing file!)
    const file = createShareFile(content, filename, mimeType);
    if (canShareFile(file)) {
      try {
        await navigator.share({
          files: [file],
          title: shareTitle || filename
        });
        return { status: 'shared', filename };
      } catch (err) {
        if (err && err.name === 'AbortError') {
          return { status: 'cancelled' };
        }
        // Non-cancel failure falls through to standard download
      }
    }

    // Tier 3: Standard fixed-filename download fallback
    triggerDownload(content, filename, mimeType);
    return { status: 'downloaded', filename };
  }

  async function exportJsonBackup(forcePickNew) {
    haptic(14);
    els.backupError.hidden = true;
    const json = DB.buildBackupJson(state.entries, state.debts);

    const result = await saveWithOverwrite(json, {
      filename: BACKUP_JSON_FILENAME,
      mimeType: 'application/json;charset=utf-8',
      handleKey: HANDLE_KEY_JSON,
      description: 'QuickLog Backup JSON',
      extension: '.json',
      forcePickNew: Boolean(forcePickNew),
      shareTitle: 'ไฟล์สำรองข้อมูล จดไว'
    });

    if (result.status === 'cancelled') return;

    try {
      localStorage.setItem(LAST_BACKUP_KEY, String(Date.now()));
    } catch (_) {}
    renderBackupStats();

    if (result.status === 'overwritten') {
      showToast(`✓ เขียนทับไฟล์ ${result.filename} เรียบร้อยแล้ว`, null, 3000);
    } else if (result.status === 'shared') {
      showToast(`✓ ส่งออก ${result.filename} แล้ว (กด "แทนที่" ในแอปไฟล์เพื่อทับไฟล์เก่า)`, null, 3600);
    } else {
      showToast(`⬇ บันทึกไฟล์ ${result.filename} แล้ว`, null, 3000);
    }
  }

  async function exportExcelReport(entriesOverride, debtsOverride) {
    haptic(14);
    els.backupError.hidden = true;
    const entries = entriesOverride || state.entries;
    const debts = debtsOverride || state.debts;

    try {
      const xlsxBlob = XLSX.buildExcelBlob(entries, debts);
      const result = await saveWithOverwrite(xlsxBlob, {
        filename: BACKUP_XLSX_FILENAME,
        mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        handleKey: HANDLE_KEY_XLSX,
        description: 'Excel Workbook',
        extension: '.xlsx',
        forcePickNew: false,
        shareTitle: 'รายงาน Excel รายรับ-รายจ่าย จดไว'
      });

      if (result.status === 'cancelled') return;

      if (result.status === 'overwritten') {
        showToast(`📗 เขียนทับ Excel (${result.filename}) เรียบร้อยแล้ว`, null, 3200);
      } else if (result.status === 'shared') {
        showToast(`📗 ส่งออก ${result.filename} แล้ว (กด "แทนที่" เพื่อทับไฟล์เดิม)`, null, 3600);
      } else {
        showToast(`📗 ดาวน์โหลด ${result.filename} แล้ว`, null, 3200);
      }
    } catch (err) {
      showToast('⚠️ สร้างไฟล์ Excel ไม่สำเร็จ: ' + (err.message || ''), null, 3500);
    }
  }

  async function exportCsvBackup() {
    haptic(14);
    els.backupError.hidden = true;
    const csv = DB.buildCsv(state.entries);

    const result = await saveWithOverwrite(csv, {
      filename: BACKUP_CSV_FILENAME,
      mimeType: 'text/csv;charset=utf-8',
      handleKey: HANDLE_KEY_CSV,
      description: 'QuickLog Ledger CSV',
      extension: '.csv',
      forcePickNew: false,
      shareTitle: 'ตารางรายรับ-รายจ่าย จดไว'
    });

    if (result.status === 'cancelled') return;

    if (result.status === 'overwritten') {
      showToast(`✓ เขียนทับไฟล์ ${result.filename} เรียบร้อยแล้ว`, null, 3000);
    } else if (result.status === 'shared') {
      showToast(`📊 ส่งออก ${result.filename} แล้ว`, null, 3000);
    } else {
      showToast(`📊 ส่งออกไฟล์ ${result.filename} แล้ว`, null, 3000);
    }
  }

  function openImportPreview(filename, parsed, fromSync) {
    const existingIds = new Set(state.entries.map((e) => e.id));
    const existingDebtIds = new Set(state.debts.map((d) => d.id));
    let newCount = 0;
    let slipCount = 0;
    for (const item of parsed.entries) {
      if (!existingIds.has(item.id)) newCount++;
      if (item.slipDataUrl) slipCount++;
    }
    for (const item of parsed.debts) {
      if (!existingDebtIds.has(item.id)) newCount++;
    }

    state.pendingImport = {
      filename,
      entries: parsed.entries,
      debts: parsed.debts,
      fromSync: Boolean(fromSync)
    };

    els.importFilename.textContent = filename;
    els.importCount.textContent = parsed.entries.length.toLocaleString('th-TH') + ' รายการ';
    els.importDebtCount.textContent = parsed.debts.length.toLocaleString('th-TH') + ' รายการ';
    els.importNewCount.textContent = newCount.toLocaleString('th-TH') + ' รายการ';
    els.importSlipCount.textContent = slipCount.toLocaleString('th-TH') + ' รูป';
    els.btnImportExportXlsx.hidden = !fromSync;
    els.modalImport.hidden = false;
    haptic(12);
  }

  async function handleImportFilePicked(file) {
    if (!file) return;
    els.backupError.hidden = true;

    try {
      const text = await file.text();
      const parsed = DB.parseBackupFile(text);
      openImportPreview(file.name, parsed, false);
    } catch (err) {
      haptic([20, 40, 20]);
      els.backupErrorText.textContent = err.message || 'ไม่สามารถอ่านไฟล์สำรองนี้ได้';
      els.backupError.hidden = false;
    } finally {
      els.inputImportFile.value = '';
    }
  }

  /* ==================== P2P Encrypted Sync Modal ==================== */

  function stopSyncSession() {
    if (state.syncSession && typeof state.syncSession.destroy === 'function') {
      state.syncSession.destroy();
    }
    state.syncSession = null;
  }

  function closeSyncModal() {
    stopSyncSession();
    state.syncMode = null;
    state.syncCode = '';
    els.modalSync.hidden = true;
  }

  function formatSixDigitCode(code) {
    const clean = String(code || '').replace(/\D/g, '').slice(0, 6);
    return clean.length > 3 ? clean.slice(0, 3) + ' ' + clean.slice(3) : clean;
  }

  function setSyncProgress(pct, statusText) {
    els.syncStatusBox.hidden = false;
    if (statusText != null) els.syncStatusText.textContent = statusText;
    const clamped = Math.max(0, Math.min(100, Number(pct) || 0));
    els.syncProgressFill.style.width = clamped + '%';
    els.syncProgressPct.textContent = clamped + '%';
  }

  function showSyncError(msg) {
    els.syncErrorText.textContent = msg;
    els.syncError.hidden = false;
  }

  async function openSyncSendModal() {
    stopSyncSession();
    state.syncMode = 'send';
    state.syncCode = '';

    els.syncModalTitle.textContent = '📤 ส่งข้อมูลไปอีกเครื่อง';
    els.syncPanelSend.hidden = false;
    els.syncPanelReceive.hidden = true;
    els.btnSyncConnect.hidden = true;
    els.btnSyncRegenerate.hidden = false;
    els.syncError.hidden = true;
    els.syncCodeDisplay.textContent = '... ...';
    setSyncProgress(0, 'กำลังเตรียมรหัสเข้ารหัส 6 หลัก...');
    els.modalSync.hidden = false;

    try {
      const session = await Sync.startSenderSession(
        () => DB.buildBackupJson(state.entries, state.debts),
        {
          onStatus: (text) => setSyncProgress(parseInt(els.syncProgressPct.textContent, 10) || 0, text),
          onProgress: (pct) => setSyncProgress(pct),
          onComplete: () => {
            haptic([15, 30, 15]);
            setSyncProgress(100, '✓ ส่งข้อมูลครบถ้วนและอีกเครื่องรับเรียบร้อยแล้ว!');
            showToast('✓ ส่งข้อมูลไปอีกเครื่องสำเร็จแล้ว', null, 3500);
          },
          onError: (msg) => {
            haptic([20, 40, 20]);
            showSyncError(msg);
          }
        }
      );

      state.syncSession = session;
      state.syncCode = session.code;
      els.syncCodeDisplay.textContent = formatSixDigitCode(session.code);
    } catch (err) {
      showSyncError(err.message || 'ไม่สามารถสร้างรหัสเชื่อมต่อได้');
    }
  }

  function openSyncReceiveModal() {
    stopSyncSession();
    state.syncMode = 'receive';
    state.syncCode = '';

    els.syncModalTitle.textContent = '📥 รับข้อมูลจากอีกเครื่อง';
    els.syncPanelSend.hidden = true;
    els.syncPanelReceive.hidden = false;
    els.btnSyncConnect.hidden = false;
    els.btnSyncConnect.disabled = false;
    els.btnSyncRegenerate.hidden = true;
    els.syncError.hidden = true;
    els.syncStatusBox.hidden = true;
    els.inputSyncCode.value = '';
    els.modalSync.hidden = false;
    setTimeout(() => els.inputSyncCode.focus(), 160);
  }

  async function startReceiveConnect() {
    const clean = els.inputSyncCode.value.replace(/\D/g, '');
    if (clean.length !== 6) {
      showSyncError('กรุณากรอกรหัส 6 หลักให้ครบถ้วน');
      els.inputSyncCode.focus();
      return;
    }

    stopSyncSession();
    els.syncError.hidden = true;
    els.btnSyncConnect.disabled = true;
    setSyncProgress(0, 'กำลังค้นหาเครื่องส่ง...');

    try {
      state.syncSession = await Sync.startReceiverSession(clean, {
        onStatus: (text) => setSyncProgress(parseInt(els.syncProgressPct.textContent, 10) || 0, text),
        onProgress: (pct) => setSyncProgress(pct),
        onReceived: (jsonText) => {
          try {
            const parsed = DB.parseBackupFile(jsonText);
            closeSyncModal();
            openImportPreview(`ซิงก์จากรหัส ${formatSixDigitCode(clean)}`, parsed, true);
            showToast('✓ รับข้อมูลเข้ารหัสสำเร็จ! เลือกโหลด Excel หรือผสานได้เลย', null, 3800);
          } catch (parseErr) {
            els.btnSyncConnect.disabled = false;
            showSyncError(parseErr.message || 'ข้อมูลที่ได้รับไม่ถูกต้อง');
          }
        },
        onError: (msg) => {
          haptic([20, 40, 20]);
          els.btnSyncConnect.disabled = false;
          showSyncError(msg);
        }
      });
    } catch (err) {
      els.btnSyncConnect.disabled = false;
      showSyncError(err.message || 'เชื่อมต่อไม่สำเร็จ');
    }
  }

  async function executeImport(replaceAll) {
    if (!state.pendingImport) return;
    const incomingEntries = state.pendingImport.entries;
    const incomingDebts = state.pendingImport.debts || [];

    try {
      await DB.bulkPutAll(incomingEntries, incomingDebts, replaceAll);
      state.entries = await DB.getAllEntries();
      state.debts = await DB.getAllDebts();
      els.modalImport.hidden = true;
      state.pendingImport = null;

      renderTodaySummary();
      updateDebtIndicators();
      renderBackupStats();
      haptic(18);

      showToast(
        replaceAll
          ? `✓ แทนที่ข้อมูลทั้งหมดแล้ว (รับ-จ่าย ${incomingEntries.length}, หนี้ ${incomingDebts.length})`
          : `✓ ผสานข้อมูลเรียบร้อย (รวมรับ-จ่าย ${state.entries.length}, หนี้ ${state.debts.length})`,
        null,
        3500
      );
    } catch (err) {
      els.modalImport.hidden = true;
      els.backupErrorText.textContent = err.message || 'นำเข้าข้อมูลไม่สำเร็จ';
      els.backupError.hidden = false;
    }
  }

  async function executeResetAll() {
    try {
      await DB.clearAllData();
      state.entries = [];
      state.debts = [];
      clearDraft();
      renderQuickLog();
      renderTodaySummary();
      updateDebtIndicators();
      renderBackupStats();
      showToast('🗑 ล้างข้อมูลทั้งหมดในเครื่องเรียบร้อยแล้ว', null, 3500);
    } catch (err) {
      showToast('⚠️ ล้างข้อมูลไม่สำเร็จ: ' + (err.message || ''), null, 3500);
    }
  }

  /* ==================== Hold-to-Confirm Helper (UX Rule #3) ==================== */

  function bindHoldButton(button, onConfirm) {
    const duration = Number(button.dataset.holdMs) || 1500;
    const progressEl = button.querySelector('.hold-btn__progress');
    let rafId = null;
    let startTime = 0;
    let active = false;
    let completed = false;

    function reset(interrupted) {
      if (rafId) cancelAnimationFrame(rafId);
      rafId = null;
      const elapsed = startTime ? performance.now() - startTime : 0;
      active = false;
      startTime = 0;
      button.classList.remove('is-holding');
      if (progressEl) progressEl.style.width = '0%';

      if (interrupted && !completed && elapsed > 180) {
        showToast('กดค้างไว้จนแถบเต็มเพื่อยืนยัน', null, 2000);
      }
      completed = false;
    }

    function tick(now) {
      if (!active) return;
      const elapsed = now - startTime;
      const ratio = Math.min(1, elapsed / duration);
      if (progressEl) progressEl.style.width = (ratio * 100).toFixed(1) + '%';

      if (ratio >= 1) {
        completed = true;
        haptic([20, 40, 20]);
        reset(false);
        onConfirm();
        return;
      }
      rafId = requestAnimationFrame(tick);
    }

    function start(ev) {
      if (ev.type === 'pointerdown' && ev.button !== 0) return;
      if (active) return;
      active = true;
      completed = false;
      startTime = performance.now();
      button.classList.add('is-holding');
      haptic(10);
      rafId = requestAnimationFrame(tick);
    }

    button.addEventListener('pointerdown', start);
    button.addEventListener('pointerup', () => reset(true));
    button.addEventListener('pointercancel', () => reset(false));
    button.addEventListener('pointerleave', () => {
      if (active) reset(true);
    });

    // Keyboard accessibility (hold Space or Enter)
    button.addEventListener('keydown', (ev) => {
      if ((ev.key === ' ' || ev.key === 'Enter') && !ev.repeat) {
        ev.preventDefault();
        start(ev);
      }
    });
    button.addEventListener('keyup', (ev) => {
      if (ev.key === ' ' || ev.key === 'Enter') {
        reset(true);
      }
    });
  }

  /* ==================== Lightbox ==================== */

  function openLightbox(src, title) {
    if (!src) return;
    haptic(8);
    els.lightboxImg.src = src;
    els.lightboxTitle.textContent = title || 'รูปสลิป';
    els.lightbox.hidden = false;
  }

  function closeLightbox() {
    els.lightbox.hidden = true;
    els.lightboxImg.removeAttribute('src');
  }

  /* ==================== Event Wiring ==================== */

  function bindEvents() {
    // Theme toggle buttons (all views)
    document.querySelectorAll('.theme-toggle').forEach((btn) => {
      btn.addEventListener('click', toggleTheme);
    });

    // Bottom Navigation
    document.querySelectorAll('.nav-btn').forEach((btn) => {
      btn.addEventListener('click', () => switchView(btn.dataset.view));
    });

    // Quick Log Type Toggle
    els.btnTypeExpense.addEventListener('click', () => {
      if (state.type === 'expense') return;
      haptic(10);
      state.type = 'expense';
      state.category = '';
      saveDraft();
      renderQuickLog();
    });

    els.btnTypeIncome.addEventListener('click', () => {
      if (state.type === 'income') return;
      haptic(10);
      state.type = 'income';
      state.category = '';
      saveDraft();
      renderQuickLog();
    });

    // Note input
    els.inputNote.addEventListener('input', () => {
      state.note = els.inputNote.value;
      els.btnClearNote.hidden = !state.note;
      saveDraft();
    });

    els.inputNote.addEventListener('keydown', (ev) => {
      if (ev.key === 'Enter') {
        ev.preventDefault();
        els.inputNote.blur();
      }
    });

    els.btnClearNote.addEventListener('click', () => {
      haptic(8);
      state.note = '';
      els.inputNote.value = '';
      els.btnClearNote.hidden = true;
      saveDraft();
    });

    // Quick Error dismiss
    els.btnCloseQuickError.addEventListener('click', hideQuickError);

    // Slip Upload & Preview
    els.btnAttachSlip.addEventListener('click', () => {
      haptic(10);
      els.inputSlipFile.click();
    });

    els.inputSlipFile.addEventListener('change', () => {
      const file = els.inputSlipFile.files && els.inputSlipFile.files[0];
      handleSlipFilePicked(file);
      els.inputSlipFile.value = '';
    });

    els.btnPreviewSlipFull.addEventListener('click', () => {
      if (state.slip) openLightbox(state.slip.dataUrl, 'พรีวิวสลิปที่กำลังแนบ');
    });

    els.btnRemoveSlip.addEventListener('click', () => {
      haptic(10);
      state.slip = null;
      renderQuickLog();
      showToast('ถอดสลิปออกแล้ว', null, 1800);
    });

    // Clipboard Paste Image Support (Quick paste slip!)
    window.addEventListener('paste', (ev) => {
      if (state.currentView !== 'quick' || !els.modalEdit.hidden || !els.modalImport.hidden) return;
      const items = ev.clipboardData && ev.clipboardData.items;
      if (!items) return;
      for (const item of items) {
        if (item.type && item.type.startsWith('image/')) {
          ev.preventDefault();
          const file = item.getAsFile();
          if (file) handleSlipFilePicked(file);
          break;
        }
      }
    });

    // Custom Numpad (with Hold-to-clear on Backspace)
    let bsHoldTimer = null;
    let bsDidClear = false;

    els.numpad.addEventListener('pointerdown', (ev) => {
      const btn = ev.target.closest('[data-key]');
      if (!btn || btn.dataset.key !== 'backspace') return;
      bsDidClear = false;
      bsHoldTimer = setTimeout(() => {
        bsDidClear = true;
        haptic(18);
        state.amountRaw = '';
        saveDraft();
        renderQuickLog();
      }, 450);
    });

    const cancelBsHold = () => {
      if (bsHoldTimer) {
        clearTimeout(bsHoldTimer);
        bsHoldTimer = null;
      }
    };

    els.numpad.addEventListener('pointerup', cancelBsHold);
    els.numpad.addEventListener('pointercancel', cancelBsHold);
    els.numpad.addEventListener('pointerleave', cancelBsHold);

    els.numpad.addEventListener('click', (ev) => {
      const btn = ev.target.closest('[data-key]');
      if (!btn) return;
      const key = btn.dataset.key;
      if (key === 'backspace' && bsDidClear) {
        bsDidClear = false;
        return;
      }
      handleNumpadKey(key);
    });

    // Physical Keyboard support on Quick Log
    window.addEventListener('keydown', (ev) => {
      if (!els.lightbox.hidden && ev.key === 'Escape') {
        closeLightbox();
        return;
      }
      if (!els.modalEdit.hidden && ev.key === 'Escape') {
        closeEditModal();
        return;
      }
      if (!els.modalImport.hidden && ev.key === 'Escape') {
        els.modalImport.hidden = true;
        return;
      }
      if (!els.modalDebt.hidden && ev.key === 'Escape') {
        closeDebtModal();
        return;
      }
      if (!els.modalDebtPay.hidden && ev.key === 'Escape') {
        closePayDebtModal();
        return;
      }
      if (!els.modalSync.hidden && ev.key === 'Escape') {
        closeSyncModal();
        return;
      }

      if (
        state.currentView !== 'quick' ||
        !els.modalEdit.hidden ||
        !els.modalImport.hidden ||
        !els.modalDebt.hidden ||
        !els.modalDebtPay.hidden ||
        !els.modalSync.hidden
      ) {
        return;
      }
      const tag = document.activeElement && document.activeElement.tagName;
      if (tag === 'INPUT' || tag === 'TEXTAREA') return;

      if (/^[0-9]$/.test(ev.key)) {
        ev.preventDefault();
        flashKeyPress(ev.key);
        handleNumpadKey(ev.key);
      } else if (ev.key === '.') {
        ev.preventDefault();
        flashKeyPress('.');
        handleNumpadKey('.');
      } else if (ev.key === 'Backspace') {
        ev.preventDefault();
        flashKeyPress('backspace');
        handleNumpadKey('backspace');
      } else if (ev.key === 'Escape') {
        ev.preventDefault();
        flashKeyPress('clear');
        handleNumpadKey('clear');
      } else if (ev.key === 'Enter') {
        ev.preventDefault();
        flashKeyPress('submit');
        handleNumpadKey('submit');
      }
    });

    // Toast Undo button
    els.toastUndo.addEventListener('click', () => {
      haptic(12);
      const fn = state.undoCallback;
      hideToast();
      if (fn) fn();
    });

    // History Filters & Empty CTA
    els.historyFilters.addEventListener('click', (ev) => {
      const chip = ev.target.closest('[data-filter]');
      if (!chip) return;
      haptic(8);
      state.historyFilter = chip.dataset.filter;
      renderHistory();
    });

    els.btnEmptyCta.addEventListener('click', () => {
      if (els.btnEmptyCta.dataset.action === 'reset-filter') {
        state.historyFilter = 'all';
        renderHistory();
      } else {
        switchView('quick');
      }
    });

    els.btnRetryHistory.addEventListener('click', loadAllData);

    // Edit Modal wiring
    els.btnCloseEdit.addEventListener('click', closeEditModal);
    els.modalEdit.addEventListener('click', (ev) => {
      if (ev.target === els.modalEdit) closeEditModal();
    });

    els.editTypeSegmented.addEventListener('click', (ev) => {
      const btn = ev.target.closest('[data-edit-type]');
      if (!btn) return;
      haptic(8);
      state.editType = btn.dataset.editType;
      state.editCategory = '';
      renderEditModalDynamic();
    });

    els.btnEditViewSlip.addEventListener('click', () => {
      if (state.editSlip) openLightbox(state.editSlip.dataUrl, 'รูปสลิปของรายการ');
    });

    els.btnEditReplaceSlip.addEventListener('click', () => els.inputEditSlip.click());
    els.btnEditAddSlip.addEventListener('click', () => els.inputEditSlip.click());

    els.inputEditSlip.addEventListener('change', async () => {
      const file = els.inputEditSlip.files && els.inputEditSlip.files[0];
      if (!file) return;
      els.editError.hidden = true;
      try {
        const compressed = await DB.compressSlipImage(file);
        state.editSlip = { dataUrl: compressed.dataUrl, sizeBytes: compressed.sizeBytes };
        renderEditModalDynamic();
      } catch (err) {
        els.editErrorText.textContent = err.message || 'ไม่สามารถอ่านรูปสลิปได้';
        els.editError.hidden = false;
      }
      els.inputEditSlip.value = '';
    });

    els.btnEditRemoveSlip.addEventListener('click', () => {
      haptic(10);
      state.editSlip = null;
      renderEditModalDynamic();
    });

    els.btnEditSave.addEventListener('click', saveEditModal);
    els.btnEditDelete.addEventListener('click', () => {
      const id = state.editingId;
      closeEditModal();
      if (id) deleteEntryWithUndo(id);
    });

    // Backup & Import wiring
    els.btnSyncSend.addEventListener('click', () => {
      haptic(10);
      openSyncSendModal();
    });
    els.btnSyncReceive.addEventListener('click', () => {
      haptic(10);
      openSyncReceiveModal();
    });
    els.btnExportXlsx.addEventListener('click', () => exportExcelReport());
    els.btnExportJson.addEventListener('click', () => exportJsonBackup(false));
    els.btnChangeBackupFile.addEventListener('click', () => exportJsonBackup(true));
    els.btnExportCsv.addEventListener('click', exportCsvBackup);

    // Sync modal wiring
    els.btnCloseSync.addEventListener('click', closeSyncModal);
    els.btnSyncCancel.addEventListener('click', closeSyncModal);
    els.modalSync.addEventListener('click', (ev) => {
      if (ev.target === els.modalSync) closeSyncModal();
    });
    els.btnSyncRegenerate.addEventListener('click', () => {
      haptic(10);
      openSyncSendModal();
    });
    els.btnSyncConnect.addEventListener('click', () => {
      haptic(10);
      startReceiveConnect();
    });
    els.inputSyncCode.addEventListener('input', () => {
      const clean = els.inputSyncCode.value.replace(/\D/g, '').slice(0, 6);
      els.inputSyncCode.value = formatSixDigitCode(clean);
      els.syncError.hidden = true;
    });
    els.inputSyncCode.addEventListener('keydown', (ev) => {
      if (ev.key === 'Enter') {
        ev.preventDefault();
        startReceiveConnect();
      }
    });
    els.btnCopySyncCode.addEventListener('click', async () => {
      if (!state.syncCode) return;
      haptic(10);
      try {
        await navigator.clipboard.writeText(state.syncCode);
        showToast('📋 คัดลอกรหัส ' + formatSixDigitCode(state.syncCode) + ' แล้ว', null, 2000);
      } catch (_) {
        showToast('รหัสคือ: ' + formatSixDigitCode(state.syncCode), null, 2500);
      }
    });
    els.btnImportExportXlsx.addEventListener('click', () => {
      if (!state.pendingImport) return;
      exportExcelReport(state.pendingImport.entries, state.pendingImport.debts);
    });
    els.btnImportJson.addEventListener('click', () => {
      haptic(10);
      els.backupError.hidden = true;
      els.inputImportFile.click();
    });
    els.btnRetryImport.addEventListener('click', () => {
      els.backupError.hidden = true;
      els.inputImportFile.click();
    });

    els.inputImportFile.addEventListener('change', () => {
      const file = els.inputImportFile.files && els.inputImportFile.files[0];
      handleImportFilePicked(file);
    });

    els.btnCloseImport.addEventListener('click', () => {
      els.modalImport.hidden = true;
      state.pendingImport = null;
    });
    els.modalImport.addEventListener('click', (ev) => {
      if (ev.target === els.modalImport) {
        els.modalImport.hidden = true;
        state.pendingImport = null;
      }
    });

    els.btnImportMerge.addEventListener('click', () => executeImport(false));
    bindHoldButton(els.btnImportReplace, () => executeImport(true));
    bindHoldButton(els.btnResetAll, executeResetAll);

    // Debts view & modal wiring
    els.debtsFilters.addEventListener('click', (ev) => {
      const chip = ev.target.closest('[data-debt-filter]');
      if (!chip) return;
      haptic(8);
      state.debtFilter = chip.dataset.debtFilter;
      renderDebts();
    });

    els.btnAddDebt.addEventListener('click', () => {
      haptic(10);
      openDebtModal(null);
    });

    els.btnDebtsEmptyCta.addEventListener('click', () => {
      haptic(10);
      const act = els.btnDebtsEmptyCta.dataset.action;
      if (act === 'show-paid') {
        state.debtFilter = 'paid';
        renderDebts();
      } else if (act === 'show-open') {
        state.debtFilter = 'open';
        renderDebts();
      } else {
        openDebtModal(null);
      }
    });

    els.btnRetryDebts.addEventListener('click', loadAllData);

    els.btnCloseDebt.addEventListener('click', closeDebtModal);
    els.modalDebt.addEventListener('click', (ev) => {
      if (ev.target === els.modalDebt) closeDebtModal();
    });

    els.debtDirectionSegmented.addEventListener('click', (ev) => {
      const btn = ev.target.closest('[data-debt-dir]');
      if (!btn) return;
      haptic(8);
      state.debtDirection = btn.dataset.debtDir;
      renderDebtDirectionButtons();
    });

    els.btnDebtSave.addEventListener('click', saveDebtModal);
    els.btnDebtDelete.addEventListener('click', () => {
      const id = state.editingDebtId;
      closeDebtModal();
      if (id) deleteDebtWithUndo(id);
    });

    // Pay Debt modal wiring
    els.btnClosePay.addEventListener('click', closePayDebtModal);
    els.modalDebtPay.addEventListener('click', (ev) => {
      if (ev.target === els.modalDebtPay) closePayDebtModal();
    });

    els.btnPayFull.addEventListener('click', () => {
      const debt = state.debts.find((d) => d.id === state.payingDebtId);
      if (!debt) return;
      haptic(8);
      els.payAmount.value = String(getDebtRemaining(debt));
    });

    els.btnPayHalf.addEventListener('click', () => {
      const debt = state.debts.find((d) => d.id === state.payingDebtId);
      if (!debt) return;
      haptic(8);
      const half = Math.round((getDebtRemaining(debt) / 2) * 100) / 100;
      els.payAmount.value = String(half);
    });

    els.paySyncLedger.addEventListener('change', () => {
      haptic(8);
      renderPaySlipUI();
    });

    els.btnPayAttachSlip.addEventListener('click', () => {
      haptic(10);
      els.inputPaySlip.click();
    });

    els.inputPaySlip.addEventListener('change', async () => {
      const file = els.inputPaySlip.files && els.inputPaySlip.files[0];
      if (!file) return;
      els.payError.hidden = true;
      try {
        const compressed = await DB.compressSlipImage(file);
        state.paySlip = { dataUrl: compressed.dataUrl, sizeBytes: compressed.sizeBytes };
        haptic(12);
        renderPaySlipUI();
      } catch (err) {
        els.payErrorText.textContent = err.message || 'ไม่สามารถอ่านรูปสลิปได้';
        els.payError.hidden = false;
      }
      els.inputPaySlip.value = '';
    });

    els.btnPayViewSlip.addEventListener('click', () => {
      if (state.paySlip) openLightbox(state.paySlip.dataUrl, 'สลิปการจ่ายหนี้');
    });

    els.btnPayRemoveSlip.addEventListener('click', () => {
      haptic(8);
      state.paySlip = null;
      renderPaySlipUI();
    });

    els.btnPayConfirm.addEventListener('click', confirmDebtPayment);

    // Lightbox wiring
    els.btnCloseLightbox.addEventListener('click', closeLightbox);
    els.lightboxStage.addEventListener('click', (ev) => {
      if (ev.target === els.lightboxStage) closeLightbox();
    });
  }

  /* ==================== Initialization ==================== */

  async function loadAllData() {
    try {
      const [entries, debts] = await Promise.all([DB.getAllEntries(), DB.getAllDebts()]);
      state.entries = entries;
      state.debts = debts;
      els.historyError.hidden = true;
      els.debtsError.hidden = true;
      renderTodaySummary();
      updateDebtIndicators();
      if (state.currentView === 'history') renderHistory();
      if (state.currentView === 'debts') renderDebts();
      if (state.currentView === 'backup') renderBackupStats();
    } catch (err) {
      const msg = err.message || 'ไม่สามารถอ่านฐานข้อมูลในเครื่องได้';
      els.historyErrorText.textContent = msg;
      els.historyError.hidden = false;
      els.historyEmpty.hidden = true;
      els.debtsErrorText.textContent = msg;
      els.debtsError.hidden = false;
      els.debtsEmpty.hidden = true;
    }
  }

  function registerServiceWorker() {
    if (!('serviceWorker' in navigator)) return;
    const isSecure =
      window.location.protocol === 'https:' ||
      window.location.hostname === 'localhost' ||
      window.location.hostname === '127.0.0.1';
    if (!isSecure) return;
    window.addEventListener('load', () => {
      navigator.serviceWorker.register('./sw.js').catch(() => {});
    });
  }

  function init() {
    loadDraft();
    bindEvents();
    renderQuickLog();
    loadAllData();
    registerServiceWorker();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
