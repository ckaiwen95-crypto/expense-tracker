(() => {
  'use strict';

  const STORAGE_KEYS = {
    expenses: 'nt_ledger_v1_expenses',
    queue: 'nt_ledger_v1_pending_queue',
    settings: 'nt_ledger_v1_settings',
  };

  const CATEGORIES = [
    { id: '飲食', label: '飲食', icon: '🍱', color: '#0f766e' },
    { id: '交通', label: '交通', icon: '🚇', color: '#2563eb' },
    { id: '購物', label: '購物', icon: '🛍️', color: '#db2777' },
    { id: '娛樂', label: '娛樂', icon: '🎮', color: '#9333ea' },
    { id: '居住帳單', label: '居住帳單', icon: '🏠', color: '#d97706' },
    { id: '醫療保健', label: '醫療保健', icon: '💊', color: '#16a34a' },
    { id: '其他', label: '其他', icon: '📌', color: '#64748b' },
  ];

  const PAYMENTS = ['現金', '信用卡', 'LINE Pay', '街口支付', '悠遊卡', '銀行轉帳'];

  const DEFAULT_QUICK_ITEMS = [
    { id: 'q1', label: '早餐', category: '飲食', amount: 65 },
    { id: 'q2', label: '午餐', category: '飲食', amount: 120 },
    { id: 'q3', label: '晚餐', category: '飲食', amount: 150 },
    { id: 'q4', label: '咖啡', category: '飲食', amount: 85 },
    { id: 'q5', label: '手搖飲', category: '飲食', amount: 60 },
    { id: 'q6', label: '捷運 / 公車', category: '交通', amount: 30 },
    { id: 'q7', label: '日用品', category: '購物', amount: '' },
  ];

  const DEFAULT_FIXED_TEMPLATES = [
    { id: 'f1', item: '房租', amount: 12000, category: '居住帳單', payment: '銀行轉帳' },
    { id: 'f2', item: '手機月租費', amount: 499, category: '居住帳單', payment: '信用卡' },
    { id: 'f3', item: '串流訂閱', amount: 390, category: '娛樂', payment: '信用卡' },
  ];

  const GAS_CODE_TEMPLATE = `const SHEET_NAME = 'Expenses';
const SECRET_TOKEN = '';

const HEADERS = ['id','date','item','amount','category','payment','note','createdAt','updatedAt'];

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (!verifyToken_(params.token || '')) return jsonResponse_({ ok: false, error: 'Unauthorized: invalid token' });
    const action = params.action || 'list';
    if (action === 'ping') {
      const sheet = getOrCreateSheet_();
      return jsonResponse_({ ok: true, message: 'Connected', sheetName: sheet.getName(), count: Math.max(0, sheet.getLastRow() - 1) });
    }
    if (action === 'list') return jsonResponse_({ ok: true, records: readAllRecords_() });
    return jsonResponse_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!verifyToken_(payload.token || '')) return jsonResponse_({ ok: false, error: 'Unauthorized: invalid token' });
    const action = payload.action || '';
    if (action === 'upsert' && payload.record) { upsertRecords_([payload.record]); return jsonResponse_({ ok: true }); }
    if (action === 'delete' && payload.id) { deleteRecordsByIds_([String(payload.id)]); return jsonResponse_({ ok: true }); }
    if (action === 'batchSync' && Array.isArray(payload.ops)) {
      const upserts = [], deletes = [];
      payload.ops.forEach(function(op) {
        if (op.type === 'upsert' && op.record) upserts.push(op.record);
        else if (op.type === 'delete' && op.id) deletes.push(String(op.id));
      });
      if (upserts.length) upsertRecords_(upserts);
      if (deletes.length) deleteRecordsByIds_(deletes);
      return jsonResponse_({ ok: true, processed: payload.ops.length });
    }
    if (action === 'replaceAll' && Array.isArray(payload.records)) { replaceAllRecords_(payload.records); return jsonResponse_({ ok: true }); }
    return jsonResponse_({ ok: false, error: 'Unsupported action' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function verifyToken_(token) { return !SECRET_TOKEN || String(token) === String(SECRET_TOKEN); }

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
  }
  return sheet;
}

function normalizeDateCell_(val) {
  return val instanceof Date ? Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(val || '').slice(0, 10);
}

function readAllRecords_() {
  const sheet = getOrCreateSheet_(), lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  return sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues()
    .filter(function(r) { return r[0] || r[2]; })
    .map(function(r) {
      return {
        id: String(r[0]), date: normalizeDateCell_(r[1]), item: String(r[2] || ''),
        amount: Number(r[3]) || 0, category: String(r[4] || '其他'), payment: String(r[5] || '現金'),
        note: String(r[6] || ''), createdAt: String(r[7] || ''), updatedAt: String(r[8] || '')
      };
    });
}

function recordToRow_(rec) {
  return [String(rec.id||''), String(rec.date||''), String(rec.item||''), Number(rec.amount)||0, String(rec.category||'其他'), String(rec.payment||'現金'), String(rec.note||''), String(rec.createdAt||''), String(rec.updatedAt||'')];
}

function upsertRecords_(records) {
  const sheet = getOrCreateSheet_(), lastRow = sheet.getLastRow(), idToRow = {};
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, 1).getValues().forEach(function(r, idx) { if (r[0]) idToRow[String(r[0])] = idx + 2; });
  }
  const toAppend = [];
  records.forEach(function(rec) {
    const row = recordToRow_(rec), existing = idToRow[String(rec.id)];
    if (existing) sheet.getRange(existing, 1, 1, HEADERS.length).setValues([row]);
    else toAppend.push(row);
  });
  if (toAppend.length) {
    const start = sheet.getLastRow() + 1;
    sheet.getRange(start, 1, toAppend.length, HEADERS.length).setValues(toAppend);
    sheet.getRange(start, 2, toAppend.length, 1).setNumberFormat('@');
    sheet.getRange(start, 4, toAppend.length, 1).setNumberFormat('#,##0');
  }
}

function deleteRecordsByIds_(ids) {
  const sheet = getOrCreateSheet_(), lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;
  const set = {}; ids.forEach(function(id) { set[String(id)] = true; });
  const vals = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) { if (set[String(vals[i][0] || '')]) sheet.deleteRow(i + 2); }
}

function replaceAllRecords_(records) {
  const sheet = getOrCreateSheet_(), lastRow = sheet.getLastRow();
  if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, HEADERS.length).clearContent();
  if (!records || !records.length) return;
  const rows = records.map(recordToRow_);
  sheet.getRange(2, 1, rows.length, HEADERS.length).setValues(rows);
  sheet.getRange(2, 2, rows.length, 1).setNumberFormat('@');
  sheet.getRange(2, 4, rows.length, 1).setNumberFormat('#,##0');
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}`;

  const BG_PRESETS = [
    { name: '晨霧質感藍（預設）', hex: '#eef4fb' },
    { name: '簡約冷灰', hex: '#f4f6f8' },
    { name: '溫柔奶茶', hex: '#f5efe6' },
    { name: '薄荷淺綠', hex: '#edf7f3' },
    { name: '柔霧櫻粉', hex: '#fdf2f5' },
    { name: '淡雅薰衣草', hex: '#f3f0fb' },
    { name: '深邃夜藍', hex: '#0b1120' },
    { name: '暖炭深灰', hex: '#18181b' },
  ];

  const state = {
    expenses: [],
    pendingQueue: [],
    settings: {
      theme: 'light',
      customBg: '',
      monthlyBudget: 0,
      budgetWarnPct: 80,
      gasUrl: '',
      gasToken: '',
      autoPush: true,
      autoPull: true,
      quickItems: null,
      fixedTemplates: null,
    },
    formCategory: '飲食',
    editCategory: '飲食',
    analyticsMonth: getCurrentYearMonth(),
    deleteTargetId: null,
    syncStatus: 'local', // local | synced | syncing | pending | error
    lastSyncError: '',
    filters: {
      search: '',
      month: 'all',
      category: 'all',
      payment: 'all',
      dateFrom: '',
      dateTo: '',
    },
  };

  // DOM helpers
  const $ = (id) => document.getElementById(id);

  // Date & formatting helpers
  function pad2(n) {
    return String(n).padStart(2, '0');
  }

  function getLocalTodayStr() {
    const d = new Date();
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
  }

  function getCurrentYearMonth() {
    const d = new Date();
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}`;
  }

  function shiftYearMonth(ym, delta) {
    const [y, m] = ym.split('-').map(Number);
    const d = new Date(y, m - 1 + delta, 1);
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}`;
  }

  function formatYearMonthLabel(ym) {
    const [y, m] = ym.split('-');
    return `${y} 年 ${Number(m)} 月`;
  }

  function formatCurrency(num) {
    const val = Math.round(Number(num) || 0);
    return `NT$ ${val.toLocaleString('zh-TW')}`;
  }

  function generateId() {
    if (window.crypto && typeof window.crypto.randomUUID === 'function') {
      return window.crypto.randomUUID();
    }
    return `exp_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function getCategoryMeta(catId) {
    return CATEGORIES.find((c) => c.id === catId) || CATEGORIES[CATEGORIES.length - 1];
  }

  function sortExpenses(list) {
    return [...list].sort((a, b) => {
      const dateCmp = String(b.date).localeCompare(String(a.date));
      if (dateCmp !== 0) return dateCmp;
      return String(b.createdAt || '').localeCompare(String(a.createdAt || ''));
    });
  }

  function formatDateHeading(dateStr) {
    const today = getLocalTodayStr();
    const dToday = new Date();
    const dYesterday = new Date(dToday.getFullYear(), dToday.getMonth(), dToday.getDate() - 1);
    const yesterday = `${dYesterday.getFullYear()}-${pad2(dYesterday.getMonth() + 1)}-${pad2(dYesterday.getDate())}`;

    const [y, m, d] = dateStr.split('-').map(Number);
    const weekNames = ['日', '一', '二', '三', '四', '五', '六'];
    const weekday = weekNames[new Date(y, m - 1, d).getDay()];

    if (dateStr === today) return `今天 · ${dateStr} (週${weekday})`;
    if (dateStr === yesterday) return `昨天 · ${dateStr} (週${weekday})`;
    return `${dateStr} (週${weekday})`;
  }

  // Storage Load & Save
  function loadState() {
    try {
      const rawExp = localStorage.getItem(STORAGE_KEYS.expenses);
      if (rawExp) {
        const parsed = JSON.parse(rawExp);
        if (Array.isArray(parsed)) {
          state.expenses = parsed.map(normalizeRecord);
        }
      }
    } catch (e) {
      console.error('Failed to read expenses from localStorage', e);
    }

    try {
      const rawQueue = localStorage.getItem(STORAGE_KEYS.queue);
      if (rawQueue) {
        const parsed = JSON.parse(rawQueue);
        if (Array.isArray(parsed)) state.pendingQueue = parsed;
      }
    } catch (e) {
      console.error('Failed to read queue from localStorage', e);
    }

    try {
      const rawSettings = localStorage.getItem(STORAGE_KEYS.settings);
      if (rawSettings) {
        const parsed = JSON.parse(rawSettings);
        state.settings = { ...state.settings, ...parsed };
      }
    } catch (e) {
      console.error('Failed to read settings from localStorage', e);
    }

    if (!Array.isArray(state.settings.quickItems)) {
      state.settings.quickItems = [...DEFAULT_QUICK_ITEMS];
    }
    if (!Array.isArray(state.settings.fixedTemplates)) {
      state.settings.fixedTemplates = [...DEFAULT_FIXED_TEMPLATES];
    }

    applyTheme(state.settings.theme);
  }

  function normalizeRecord(rec) {
    return {
      id: String(rec.id || generateId()),
      date: String(rec.date || getLocalTodayStr()).slice(0, 10),
      item: String(rec.item || '').trim(),
      amount: Math.max(0, Number(rec.amount) || 0),
      category: String(rec.category || '其他'),
      payment: String(rec.payment || '現金'),
      note: String(rec.note || ''),
      createdAt: String(rec.createdAt || new Date().toISOString()),
      updatedAt: String(rec.updatedAt || rec.createdAt || new Date().toISOString()),
    };
  }

  function saveExpenses() {
    localStorage.setItem(STORAGE_KEYS.expenses, JSON.stringify(state.expenses));
  }

  function saveQueue() {
    localStorage.setItem(STORAGE_KEYS.queue, JSON.stringify(state.pendingQueue));
  }

  function saveSettings() {
    localStorage.setItem(STORAGE_KEYS.settings, JSON.stringify(state.settings));
  }

  // Theme & Background Color
  function getHexLuminance(hex) {
    const clean = String(hex || '').replace('#', '');
    if (clean.length !== 6) return 1;
    const r = parseInt(clean.slice(0, 2), 16) / 255;
    const g = parseInt(clean.slice(2, 4), 16) / 255;
    const b = parseInt(clean.slice(4, 6), 16) / 255;
    return 0.299 * r + 0.587 * g + 0.114 * b;
  }

  function applyTheme(theme) {
    const resolved = theme === 'dark' ? 'dark' : 'light';
    state.settings.theme = resolved;
    document.documentElement.setAttribute('data-theme', resolved);
    $('themeIconSun').hidden = resolved === 'dark';
    $('themeIconMoon').hidden = resolved === 'light';

    const customBg = (state.settings.customBg || '').trim();
    if (customBg) {
      const isDarkBg = getHexLuminance(customBg) < 0.42;
      const autoTheme = isDarkBg ? 'dark' : 'light';
      state.settings.theme = autoTheme;
      document.documentElement.setAttribute('data-theme', autoTheme);
      $('themeIconSun').hidden = autoTheme === 'dark';
      $('themeIconMoon').hidden = autoTheme === 'light';
      document.documentElement.style.setProperty('--bg', customBg);
    } else {
      document.documentElement.style.removeProperty('--bg');
    }
  }

  function renderBgSwatches() {
    const grid = $('bgSwatchesGrid');
    const activeHex = (
      state.settings.customBg ||
      (state.settings.theme === 'dark' ? '#0b1120' : '#eef4fb')
    ).toLowerCase();

    $('customBgPicker').value = /^#[0-9a-f]{6}$/i.test(activeHex) ? activeHex : '#eef4fb';
    $('customBgHexLabel').textContent = activeHex.toUpperCase();

    grid.innerHTML = '';
    BG_PRESETS.forEach((preset) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `swatch-btn ${activeHex === preset.hex.toLowerCase() ? 'active' : ''}`;
      btn.innerHTML = `<span class="swatch-dot" style="background:${preset.hex}"></span><span>${escapeHtml(preset.name)}</span>`;
      btn.addEventListener('click', () => {
        state.settings.customBg = preset.hex;
        applyTheme(state.settings.theme);
        saveSettings();
        renderBgSwatches();
      });
      grid.appendChild(btn);
    });
  }

  // Toast
  function showToast(msg, variant = 'default') {
    const container = $('toastContainer');
    const el = document.createElement('div');
    el.className = `toast ${variant === 'error' ? 'is-error' : variant === 'success' ? 'is-success' : ''}`;
    el.textContent = msg;
    container.appendChild(el);
    setTimeout(() => {
      el.remove();
    }, 3200);
  }

  // Modal Manager
  function openModal(modalId) {
    $('modalBackdrop').hidden = false;
    document.querySelectorAll('#modalBackdrop .modal').forEach((m) => {
      m.hidden = m.id !== modalId;
    });
  }

  function closeAllModals() {
    $('modalBackdrop').hidden = true;
    document.querySelectorAll('#modalBackdrop .modal').forEach((m) => {
      m.hidden = true;
    });
  }

  // Selectors & Pills Rendering
  function populateStaticControls() {
    // Payment selects
    const paymentTargets = ['expensePayment', 'editExpensePayment', 'newFixedPayment'];
    paymentTargets.forEach((id) => {
      const el = $(id);
      el.innerHTML = PAYMENTS.map((p) => `<option value="${escapeHtml(p)}">${escapeHtml(p)}</option>`).join('');
    });

    // Category selects
    const catTargets = ['newQuickCategory', 'newFixedCategory'];
    catTargets.forEach((id) => {
      const el = $(id);
      el.innerHTML = CATEGORIES.map((c) => `<option value="${escapeHtml(c.id)}">${c.icon} ${escapeHtml(c.label)}</option>`).join('');
    });

    // Filter selects
    $('filterCategory').innerHTML =
      '<option value="all">全部分類</option>' +
      CATEGORIES.map((c) => `<option value="${escapeHtml(c.id)}">${c.icon} ${escapeHtml(c.label)}</option>`).join('');

    $('filterPayment').innerHTML =
      '<option value="all">全部付款方式</option>' +
      PAYMENTS.map((p) => `<option value="${escapeHtml(p)}">${escapeHtml(p)}</option>`).join('');

    renderCategoryPills('formCategoryPills', state.formCategory);
  }

  function renderCategoryPills(containerId, activeCat) {
    const container = $(containerId);
    container.innerHTML = '';
    CATEGORIES.forEach((cat) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `cat-pill ${activeCat === cat.id ? 'active' : ''}`;
      btn.style.setProperty('--cat-color', cat.color);
      btn.setAttribute('role', 'radio');
      btn.setAttribute('aria-checked', String(activeCat === cat.id));
      btn.innerHTML = `<span class="cat-dot"></span><span>${cat.icon} ${escapeHtml(cat.label)}</span>`;
      btn.addEventListener('click', () => {
        if (containerId === 'formCategoryPills') {
          state.formCategory = cat.id;
          renderCategoryPills(containerId, cat.id);
        } else {
          state.editCategory = cat.id;
          renderCategoryPills(containerId, cat.id);
        }
      });
      container.appendChild(btn);
    });
  }

  // Quick Chips & Fixed Templates
  function renderQuickChips() {
    const container = $('quickChipsContainer');
    const items = state.settings.quickItems || [];
    if (items.length === 0) {
      container.innerHTML = '<span class="panel-sub">尚無常用快選，點右上方「管理常用項目」即可新增</span>';
      return;
    }
    container.innerHTML = '';
    items.forEach((q) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'quick-chip';
      const amtLabel = q.amount ? `<span class="quick-chip-amt">$${Number(q.amount)}</span>` : '';
      btn.innerHTML = `<span>${escapeHtml(q.label)}</span>${amtLabel}`;
      btn.addEventListener('click', () => {
        $('expenseItem').value = q.label;
        if (q.amount) $('expenseAmount').value = q.amount;
        if (q.category) {
          state.formCategory = q.category;
          renderCategoryPills('formCategoryPills', state.formCategory);
        }
        $('formErrorMsg').hidden = true;
        if (!q.amount) {
          $('expenseAmount').focus();
        } else {
          $('expenseAmount').select();
        }
      });
      container.appendChild(btn);
    });
  }

  function renderFixedTemplates() {
    const container = $('fixedTemplatesList');
    const templates = state.settings.fixedTemplates || [];
    const currentYM = getCurrentYearMonth();
    const thisMonthItems = new Set(
      state.expenses.filter((e) => e.date.startsWith(currentYM)).map((e) => `${e.item}::${e.category}`)
    );

    if (templates.length === 0) {
      container.innerHTML = '<div class="empty-state">尚未建立固定花費範本，點右上方「新增範本」可加入房租或訂閱費用。</div>';
      return;
    }

    container.innerHTML = '';
    templates.forEach((tpl) => {
      const meta = getCategoryMeta(tpl.category);
      const logged = thisMonthItems.has(`${tpl.item}::${tpl.category}`);
      const row = document.createElement('div');
      row.className = 'fixed-item';
      row.innerHTML = `
        <div class="fixed-info">
          <div class="fixed-title-row">
            <span class="fixed-name">${meta.icon} ${escapeHtml(tpl.item)}</span>
            <span class="badge ${logged ? 'badge-success' : 'badge-warn'}">${logged ? '本月已記' : '本月未記'}</span>
          </div>
          <div class="fixed-sub">${escapeHtml(tpl.category)} · ${escapeHtml(tpl.payment)}</div>
        </div>
        <div class="fixed-right">
          <span class="fixed-amount tabular-nums">${formatCurrency(tpl.amount)}</span>
          <button type="button" class="btn-chip-sm">一鍵記帳</button>
        </div>
      `;
      row.querySelector('button').addEventListener('click', () => {
        addExpenseRecord({
          date: getLocalTodayStr(),
          item: tpl.item,
          amount: Number(tpl.amount),
          category: tpl.category,
          payment: tpl.payment,
          note: '固定花費範本',
        });
        showToast(`已記帳「${tpl.item}」${formatCurrency(tpl.amount)}`, 'success');
      });
      container.appendChild(row);
    });
  }

  // Filtering
  function getFilteredExpenses() {
    const f = state.filters;
    const currentYM = getCurrentYearMonth();
    const searchLower = f.search.trim().toLowerCase();

    return sortExpenses(state.expenses).filter((exp) => {
      if (f.month === 'current' && !exp.date.startsWith(currentYM)) return false;
      if (f.month !== 'all' && f.month !== 'current' && !exp.date.startsWith(f.month)) return false;
      if (f.category !== 'all' && exp.category !== f.category) return false;
      if (f.payment !== 'all' && exp.payment !== f.payment) return false;
      if (f.dateFrom && exp.date < f.dateFrom) return false;
      if (f.dateTo && exp.date > f.dateTo) return false;
      if (searchLower) {
        const haystack = `${exp.item} ${exp.note} ${exp.category} ${exp.payment}`.toLowerCase();
        if (!haystack.includes(searchLower)) return false;
      }
      return true;
    });
  }

  function hasActiveFilters() {
    const f = state.filters;
    return Boolean(
      f.search.trim() ||
      f.month !== 'all' ||
      f.category !== 'all' ||
      f.payment !== 'all' ||
      f.dateFrom ||
      f.dateTo
    );
  }

  function updateMonthFilterOptions() {
    const select = $('filterMonth');
    const prevValue = state.filters.month;
    const currentYM = getCurrentYearMonth();
    const months = Array.from(new Set(state.expenses.map((e) => e.date.slice(0, 7)))).sort((a, b) =>
      b.localeCompare(a)
    );

    let html = '<option value="all">全部月份</option>';
    html += `<option value="current">僅顯示本月 (${currentYM})</option>`;
    months.forEach((ym) => {
      if (ym !== currentYM) {
        html += `<option value="${escapeHtml(ym)}">${escapeHtml(ym)}</option>`;
      }
    });
    select.innerHTML = html;

    if (prevValue === 'all' || prevValue === 'current' || months.includes(prevValue)) {
      select.value = prevValue;
    } else {
      select.value = 'all';
      state.filters.month = 'all';
    }
  }

  // Render KPI Cards
  function renderKPIs(filteredList) {
    const currentYM = getCurrentYearMonth();
    const thisMonthExpenses = state.expenses.filter((e) => e.date.startsWith(currentYM));
    const monthTotal = thisMonthExpenses.reduce((sum, e) => sum + e.amount, 0);
    const dayOfMonth = Math.max(1, new Date().getDate());
    const dailyAvg = Math.round(monthTotal / dayOfMonth);

    $('currentMonthBadge').textContent = formatYearMonthLabel(currentYM);
    $('currentMonthTotal').textContent = formatCurrency(monthTotal);
    $('currentMonthMeta').textContent = `本月共 ${thisMonthExpenses.length} 筆 · 日均 ${formatCurrency(dailyAvg)}`;

    // Budget
    const budget = Number(state.settings.monthlyBudget) || 0;
    const warnPct = Number(state.settings.budgetWarnPct) || 80;
    const fillEl = $('budgetBarFill');
    const metaEl = $('budgetMeta');
    fillEl.classList.remove('is-warn', 'is-danger');
    metaEl.classList.remove('is-warn', 'is-danger');

    if (budget <= 0) {
      $('budgetHeadline').textContent = '尚未設定上限';
      fillEl.style.width = '0%';
      metaEl.textContent = '設定每月預算即可顯示超支提醒';
    } else {
      const pct = Math.round((monthTotal / budget) * 100);
      const clamped = Math.min(100, Math.max(0, (monthTotal / budget) * 100));
      fillEl.style.width = `${clamped}%`;
      const diff = budget - monthTotal;
      $('budgetHeadline').textContent = `${formatCurrency(budget)} (${pct}%)`;

      if (diff < 0) {
        fillEl.classList.add('is-danger');
        metaEl.classList.add('is-danger');
        metaEl.textContent = `已超支 ${formatCurrency(Math.abs(diff))}！請留意開銷`;
      } else if (pct >= warnPct) {
        fillEl.classList.add('is-warn');
        metaEl.classList.add('is-warn');
        metaEl.textContent = `接近預算上限，剩餘 ${formatCurrency(diff)}`;
      } else {
        metaEl.textContent = `預算充足，本月剩餘 ${formatCurrency(diff)}`;
      }
    }

    // Secondary summary card (All records OR Active filter)
    const activeFilter = hasActiveFilters();
    const totalAll = state.expenses.reduce((sum, e) => sum + e.amount, 0);
    if (activeFilter) {
      const filteredSum = filteredList.reduce((sum, e) => sum + e.amount, 0);
      $('secondarySummaryLabel').textContent = '目前篩選小計';
      $('secondarySummaryBadge').textContent = `${filteredList.length} 筆`;
      $('secondarySummaryTotal').textContent = formatCurrency(filteredSum);
      $('secondarySummaryMeta').textContent = `全部紀錄累計 ${formatCurrency(totalAll)}（共 ${state.expenses.length} 筆）`;
    } else {
      $('secondarySummaryLabel').textContent = '全部紀錄總計';
      $('secondarySummaryBadge').textContent = `${state.expenses.length} 筆`;
      $('secondarySummaryTotal').textContent = formatCurrency(totalAll);
      $('secondarySummaryMeta').textContent = '資料已儲存在瀏覽器 localStorage';
    }
  }

  // Render Analytics Donut Chart
  function renderAnalytics() {
    const ym = state.analyticsMonth;
    $('analyticsMonthLabel').textContent = ym;
    $('analyticsSubtitle').textContent = `${formatYearMonthLabel(ym)} 各分類支出分佈`;

    const monthItems = state.expenses.filter((e) => e.date.startsWith(ym));
    const monthTotal = monthItems.reduce((sum, e) => sum + e.amount, 0);
    $('analyticsTotalValue').textContent = formatCurrency(monthTotal);

    const svg = $('categoryDonutChart');
    const legend = $('categoryLegendList');

    if (monthTotal === 0) {
      svg.innerHTML = `<circle cx="90" cy="90" r="66" fill="none" stroke="var(--border)" stroke-width="20"></circle>`;
      legend.innerHTML = `<div class="empty-state">${formatYearMonthLabel(ym)} 尚無花費紀錄</div>`;
      return;
    }

    const totalsByCat = {};
    monthItems.forEach((e) => {
      totalsByCat[e.category] = (totalsByCat[e.category] || 0) + e.amount;
    });

    const sortedCats = Object.entries(totalsByCat)
      .map(([catId, amount]) => ({ ...getCategoryMeta(catId), amount }))
      .sort((a, b) => b.amount - a.amount);

    const r = 66;
    const circumference = 2 * Math.PI * r;
    let offset = 0;

    let circlesHtml = `<circle cx="90" cy="90" r="${r}" fill="none" stroke="var(--surface-muted)" stroke-width="22"></circle>`;
    sortedCats.forEach((cat) => {
      const ratio = cat.amount / monthTotal;
      const segLen = ratio * circumference;
      circlesHtml += `<circle class="donut-segment" cx="90" cy="90" r="${r}" fill="none" stroke="${cat.color}" stroke-width="22" stroke-dasharray="${segLen.toFixed(2)} ${circumference.toFixed(2)}" stroke-dashoffset="${(-offset).toFixed(2)}" data-cat="${escapeHtml(cat.id)}"><title>${escapeHtml(cat.label)}: ${formatCurrency(cat.amount)} (${Math.round(ratio * 100)}%)</title></circle>`;
      offset += segLen;
    });
    svg.innerHTML = circlesHtml;

    legend.innerHTML = '';
    sortedCats.forEach((cat) => {
      const pct = Math.round((cat.amount / monthTotal) * 100);
      const row = document.createElement('div');
      row.className = 'legend-row';
      row.innerHTML = `
        <div class="legend-top">
          <span class="legend-name"><span class="cat-dot" style="--cat-color:${cat.color}"></span>${cat.icon} ${escapeHtml(cat.label)}</span>
          <span class="tabular-nums">${formatCurrency(cat.amount)} (${pct}%)</span>
        </div>
        <div class="legend-bar-bg">
          <div class="legend-bar-fill" style="width:${pct}%; background:${cat.color}"></div>
        </div>
      `;
      legend.appendChild(row);
    });
  }

  // Render Records List
  function renderRecordsList(filteredList) {
    const container = $('recordsList');
    const activeFilter = hasActiveFilters();
    $('resetFiltersBtn').hidden = !activeFilter;
    $('filteredCountBadge').textContent = `共 ${filteredList.length} 筆`;

    const filteredSum = filteredList.reduce((sum, e) => sum + e.amount, 0);
    const sumBadge = $('filteredSumBadge');
    if (activeFilter && filteredList.length > 0) {
      sumBadge.hidden = false;
      sumBadge.textContent = `篩選小計 ${formatCurrency(filteredSum)}`;
    } else {
      sumBadge.hidden = true;
    }

    if (filteredList.length === 0) {
      container.innerHTML = activeFilter
        ? '<div class="empty-state">沒有符合篩選條件的花費紀錄，試著調整關鍵字或清除篩選。</div>'
        : '<div class="empty-state">目前還沒有任何花費紀錄，從左側新增第一筆花費吧！</div>';
      return;
    }

    const pendingUpsertIds = new Set(
      state.pendingQueue.filter((op) => op.type === 'upsert').map((op) => op.id)
    );

    // Group sequentially by date (filteredList is already sorted newest-first)
    const groups = [];
    filteredList.forEach((rec) => {
      const lastGroup = groups[groups.length - 1];
      if (!lastGroup || lastGroup.date !== rec.date) {
        groups.push({ date: rec.date, items: [rec], subtotal: rec.amount });
      } else {
        lastGroup.items.push(rec);
        lastGroup.subtotal += rec.amount;
      }
    });

    container.innerHTML = '';
    groups.forEach((group) => {
      const groupEl = document.createElement('div');
      groupEl.className = 'date-group';

      const headerEl = document.createElement('div');
      headerEl.className = 'date-group-header';
      headerEl.innerHTML = `<span>${escapeHtml(formatDateHeading(group.date))}</span><span class="tabular-nums">當日 ${formatCurrency(group.subtotal)}</span>`;
      groupEl.appendChild(headerEl);

      group.items.forEach((rec) => {
        const meta = getCategoryMeta(rec.category);
        const isPending = pendingUpsertIds.has(rec.id);
        const itemEl = document.createElement('article');
        itemEl.className = 'record-item';
        itemEl.dataset.id = rec.id;
        itemEl.innerHTML = `
          <div class="record-left">
            <div class="record-cat-icon" style="--cat-color:${meta.color}" aria-hidden="true">${meta.icon}</div>
            <div class="record-main">
              <div class="record-title-row">
                <span class="record-title">${escapeHtml(rec.item)}</span>
                ${isPending ? '<span class="meta-tag pending-tag">待同步</span>' : ''}
              </div>
              <div class="record-meta">
                <span>${escapeHtml(rec.date)}</span>
                <span class="meta-tag">${escapeHtml(rec.category)}</span>
                <span class="meta-tag">${escapeHtml(rec.payment)}</span>
                ${rec.note ? `<span>· ${escapeHtml(rec.note)}</span>` : ''}
              </div>
            </div>
          </div>
          <div class="record-right">
            <span class="record-amount tabular-nums">${formatCurrency(rec.amount)}</span>
            <div class="record-actions">
              <button type="button" class="action-icon-btn edit" title="編輯" aria-label="編輯 ${escapeHtml(rec.item)}">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20h9"/><path d="M16.5 3.5a2.12 2.12 0 0 1 3 3L7 19l-4 1 1-4Z"/></svg>
              </button>
              <button type="button" class="action-icon-btn delete" title="刪除" aria-label="刪除 ${escapeHtml(rec.item)}">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 6h18"/><path d="M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6"/><path d="M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2"/></svg>
              </button>
            </div>
          </div>
        `;

        itemEl.querySelector('.edit').addEventListener('click', () => openEditModal(rec.id));
        itemEl.querySelector('.delete').addEventListener('click', () => openDeleteModal(rec.id));
        groupEl.appendChild(itemEl);
      });

      container.appendChild(groupEl);
    });
  }

  function renderSyncStatus() {
    const pill = $('syncStatusBtn');
    const textEl = $('syncStatusText');
    const quickBtn = $('quickSyncBtn');
    const modalText = $('modalSyncStateText');
    const modalMeta = $('modalSyncMetaText');

    const hasGas = Boolean(state.settings.gasUrl && state.settings.gasUrl.trim());
    quickBtn.hidden = !hasGas;

    pill.classList.remove('synced', 'syncing', 'pending', 'error');

    let status = state.syncStatus;
    if (!hasGas) {
      status = 'local';
    } else if (state.pendingQueue.length > 0 && status !== 'syncing') {
      status = 'pending';
    }

    if (status === 'local') {
      textEl.textContent = '僅本機儲存';
      modalText.textContent = '尚未設定 GAS 網址（僅本機 localStorage）';
    } else if (status === 'syncing') {
      pill.classList.add('syncing');
      textEl.textContent = '同步中…';
      modalText.textContent = '正在與 Google 試算表同步…';
    } else if (status === 'pending') {
      pill.classList.add('pending');
      textEl.textContent = `待同步 (${state.pendingQueue.length})`;
      modalText.textContent = `有 ${state.pendingQueue.length} 筆變更尚未傳送到試算表`;
    } else if (status === 'error') {
      pill.classList.add('error');
      textEl.textContent = '同步失敗';
      modalText.textContent = `同步失敗：${state.lastSyncError || '請檢查網址或網路'}`;
    } else {
      pill.classList.add('synced');
      textEl.textContent = '已同步試算表';
      modalText.textContent = '已連線並與 Google 試算表同步';
    }

    modalMeta.textContent = `待同步佇列：${state.pendingQueue.length} 筆 · 本機共 ${state.expenses.length} 筆紀錄`;
  }

  function renderAll() {
    updateMonthFilterOptions();
    const filtered = getFilteredExpenses();
    renderKPIs(filtered);
    renderQuickChips();
    renderFixedTemplates();
    renderAnalytics();
    renderRecordsList(filtered);
    renderSyncStatus();
  }

  // CRUD Operations
  function enqueueOp(op) {
    if (!state.settings.gasUrl) return;
    // Deduplicate queue per record ID so latest action wins
    state.pendingQueue = state.pendingQueue.filter((item) => item.id !== op.id);
    state.pendingQueue.push(op);
    saveQueue();
  }

  function addExpenseRecord({ date, item, amount, category, payment, note }) {
    const now = new Date().toISOString();
    const record = normalizeRecord({
      id: generateId(),
      date,
      item,
      amount,
      category,
      payment,
      note,
      createdAt: now,
      updatedAt: now,
    });
    state.expenses.push(record);
    saveExpenses();
    enqueueOp({ type: 'upsert', id: record.id, record });
    renderAll();

    if (state.settings.gasUrl && state.settings.autoPush) {
      flushPendingQueue({ silent: true });
    }
    return record;
  }

  function updateExpenseRecord(id, patch) {
    const idx = state.expenses.findIndex((e) => e.id === id);
    if (idx === -1) return;
    const updated = normalizeRecord({
      ...state.expenses[idx],
      ...patch,
      updatedAt: new Date().toISOString(),
    });
    state.expenses[idx] = updated;
    saveExpenses();
    enqueueOp({ type: 'upsert', id: updated.id, record: updated });
    renderAll();

    if (state.settings.gasUrl && state.settings.autoPush) {
      flushPendingQueue({ silent: true });
    }
  }

  function deleteExpenseRecord(id) {
    const target = state.expenses.find((e) => e.id === id);
    if (!target) return;
    state.expenses = state.expenses.filter((e) => e.id !== id);
    saveExpenses();
    enqueueOp({ type: 'delete', id });
    renderAll();

    if (state.settings.gasUrl && state.settings.autoPush) {
      flushPendingQueue({ silent: true });
    }
  }

  // Modals Handlers
  function openEditModal(id) {
    const rec = state.expenses.find((e) => e.id === id);
    if (!rec) return;
    $('editExpenseId').value = rec.id;
    $('editExpenseDate').value = rec.date;
    $('editExpenseAmount').value = rec.amount;
    $('editExpenseItem').value = rec.item;
    $('editExpensePayment').value = rec.payment;
    $('editExpenseNote').value = rec.note || '';
    state.editCategory = rec.category;
    renderCategoryPills('editCategoryPills', state.editCategory);
    openModal('editModal');
  }

  function openDeleteModal(id) {
    const rec = state.expenses.find((e) => e.id === id);
    if (!rec) return;
    state.deleteTargetId = id;
    const meta = getCategoryMeta(rec.category);
    $('deletePreviewCard').innerHTML = `
      <div style="display:flex;justify-content:space-between;align-items:center;gap:12px;">
        <div>
          <div style="font-weight:700;">${meta.icon} ${escapeHtml(rec.item)}</div>
          <div class="modal-hint">${escapeHtml(rec.date)} · ${escapeHtml(rec.category)} · ${escapeHtml(rec.payment)}</div>
        </div>
        <strong class="tabular-nums" style="font-size:1.1rem;color:var(--danger);">${formatCurrency(rec.amount)}</strong>
      </div>
    `;
    openModal('deleteModal');
  }

  function openBudgetModal() {
    $('budgetAmountInput').value = state.settings.monthlyBudget || '';
    $('budgetWarnInput').value = state.settings.budgetWarnPct || 80;
    openModal('budgetModal');
  }

  function renderManagePresetsLists() {
    const quickList = $('manageQuickList');
    const quickItems = state.settings.quickItems || [];
    quickList.innerHTML = quickItems.length
      ? ''
      : '<div class="empty-state">尚未設定常用項目</div>';

    quickItems.forEach((q) => {
      const meta = getCategoryMeta(q.category);
      const row = document.createElement('div');
      row.className = 'manage-row';
      row.innerHTML = `
        <span>${meta.icon} <strong>${escapeHtml(q.label)}</strong> · ${escapeHtml(q.category)} ${q.amount ? `· ${formatCurrency(q.amount)}` : ''}</span>
        <button type="button" class="btn-ghost-sm">移除</button>
      `;
      row.querySelector('button').addEventListener('click', () => {
        state.settings.quickItems = state.settings.quickItems.filter((x) => x.id !== q.id);
        saveSettings();
        renderManagePresetsLists();
        renderQuickChips();
      });
      quickList.appendChild(row);
    });

    const fixedList = $('manageFixedList');
    const fixedItems = state.settings.fixedTemplates || [];
    fixedList.innerHTML = fixedItems.length
      ? ''
      : '<div class="empty-state">尚未設定固定花費範本</div>';

    fixedItems.forEach((f) => {
      const meta = getCategoryMeta(f.category);
      const row = document.createElement('div');
      row.className = 'manage-row';
      row.innerHTML = `
        <span>${meta.icon} <strong>${escapeHtml(f.item)}</strong> · ${formatCurrency(f.amount)} · ${escapeHtml(f.payment)}</span>
        <button type="button" class="btn-ghost-sm">移除</button>
      `;
      row.querySelector('button').addEventListener('click', () => {
        state.settings.fixedTemplates = state.settings.fixedTemplates.filter((x) => x.id !== f.id);
        saveSettings();
        renderManagePresetsLists();
        renderFixedTemplates();
      });
      fixedList.appendChild(row);
    });
  }

  function openPresetsModal(tabName = 'quick') {
    document.querySelectorAll('.tab-btn').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.presetTab === tabName);
    });
    $('tabQuickPanel').hidden = tabName !== 'quick';
    $('tabFixedPanel').hidden = tabName !== 'fixed';
    renderManagePresetsLists();
    openModal('presetsModal');
  }

  // Export & Import
  function downloadBlob(filename, content, mimeType) {
    const blob = new Blob([content], { type: mimeType });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  function exportCsv(list, suffix) {
    if (list.length === 0) {
      showToast('沒有可匯出的紀錄', 'error');
      return;
    }
    const headers = ['日期', '項目', '金額', '分類', '付款方式', '備註', '建立時間'];
    const csvEscape = (v) => `"${String(v ?? '').replace(/"/g, '""')}"`;
    const rows = [
      headers.map(csvEscape).join(','),
      ...sortExpenses(list).map((r) =>
        [r.date, r.item, r.amount, r.category, r.payment, r.note, r.createdAt].map(csvEscape).join(',')
      ),
    ];
    // UTF-8 BOM so Excel opens Chinese characters cleanly
    const csvContent = '\uFEFF' + rows.join('\r\n');
    downloadBlob(`expenses_${suffix}_${getLocalTodayStr()}.csv`, csvContent, 'text/csv;charset=utf-8;');
    showToast(`已匯出 ${list.length} 筆 CSV 報表`, 'success');
  }

  function exportJsonBackup() {
    const payload = {
      version: 1,
      exportedAt: new Date().toISOString(),
      expenses: state.expenses,
      settings: {
        monthlyBudget: state.settings.monthlyBudget,
        budgetWarnPct: state.settings.budgetWarnPct,
        quickItems: state.settings.quickItems,
        fixedTemplates: state.settings.fixedTemplates,
      },
    };
    downloadBlob(
      `ledger_backup_${getLocalTodayStr()}.json`,
      JSON.stringify(payload, null, 2),
      'application/json;charset=utf-8;'
    );
    showToast('已下載完整 JSON 備份', 'success');
  }

  function handleImportJson(file) {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const parsed = JSON.parse(String(reader.result));
        const incomingList = Array.isArray(parsed) ? parsed : parsed.expenses;
        if (!Array.isArray(incomingList)) {
          showToast('JSON 格式不正確：找不到紀錄陣列', 'error');
          return;
        }
        const normalized = incomingList.map(normalizeRecord);
        const merge = $('importMergeCheck').checked;

        if (merge) {
          const map = new Map(state.expenses.map((e) => [e.id, e]));
          normalized.forEach((rec) => {
            const existing = map.get(rec.id);
            if (!existing || String(rec.updatedAt) >= String(existing.updatedAt)) {
              map.set(rec.id, rec);
              enqueueOp({ type: 'upsert', id: rec.id, record: rec });
            }
          });
          state.expenses = Array.from(map.values());
        } else {
          state.expenses = normalized;
        }

        if (parsed.settings && !Array.isArray(parsed)) {
          if (typeof parsed.settings.monthlyBudget === 'number') {
            state.settings.monthlyBudget = parsed.settings.monthlyBudget;
          }
          if (Array.isArray(parsed.settings.quickItems)) {
            state.settings.quickItems = parsed.settings.quickItems;
          }
          if (Array.isArray(parsed.settings.fixedTemplates)) {
            state.settings.fixedTemplates = parsed.settings.fixedTemplates;
          }
          saveSettings();
        }

        saveExpenses();
        renderAll();
        closeAllModals();
        showToast(`已還原 ${normalized.length} 筆紀錄`, 'success');
      } catch (err) {
        console.error(err);
        showToast('讀取 JSON 檔案失敗', 'error');
      }
    };
    reader.readAsText(file, 'utf-8');
  }

  // Google Sheets Sync Engine
  async function gasGet(action) {
    const baseUrl = (state.settings.gasUrl || '').trim();
    if (!baseUrl) throw new Error('尚未設定 GAS 網址');
    const url = new URL(baseUrl);
    url.searchParams.set('action', action);
    if (state.settings.gasToken) {
      url.searchParams.set('token', state.settings.gasToken);
    }
    const res = await fetch(url.toString(), { method: 'GET', redirect: 'follow' });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'GAS 回傳錯誤');
    return data;
  }

  async function gasPost(bodyObj) {
    const baseUrl = (state.settings.gasUrl || '').trim();
    if (!baseUrl) throw new Error('尚未設定 GAS 網址');
    const payload = {
      ...bodyObj,
      token: state.settings.gasToken || '',
    };
    // Use text/plain so browsers do not send CORS OPTIONS preflight to Google Apps Script
    const res = await fetch(baseUrl, {
      method: 'POST',
      redirect: 'follow',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload),
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || 'GAS 寫入失敗');
    return data;
  }

  async function flushPendingQueue({ silent = false } = {}) {
    if (!state.settings.gasUrl) return false;
    if (state.pendingQueue.length === 0) {
      state.syncStatus = 'synced';
      renderSyncStatus();
      return true;
    }

    state.syncStatus = 'syncing';
    renderSyncStatus();
    const opsToSend = [...state.pendingQueue];

    try {
      await gasPost({ action: 'batchSync', ops: opsToSend });
      const sentIds = new Set(opsToSend.map((o) => o.id));
      // Keep only ops added while request was in flight if any newer change occurred
      state.pendingQueue = state.pendingQueue.filter((o) => !sentIds.has(o.id));
      saveQueue();
      state.syncStatus = state.pendingQueue.length ? 'pending' : 'synced';
      state.lastSyncError = '';
      renderAll();
      if (!silent) showToast(`已成功同步 ${opsToSend.length} 筆變更至 Google 試算表`, 'success');
      return true;
    } catch (err) {
      console.error('Sync flush failed:', err);
      state.syncStatus = 'error';
      state.lastSyncError = err.message;
      renderSyncStatus();
      if (!silent) showToast(`同步失敗：${err.message}`, 'error');
      return false;
    }
  }

  async function pullFromSheet({ mode = 'merge', silent = false } = {}) {
    if (!state.settings.gasUrl) return;
    state.syncStatus = 'syncing';
    renderSyncStatus();

    try {
      if (state.pendingQueue.length > 0) {
        const flushed = await flushPendingQueue({ silent: true });
        if (!flushed) throw new Error('待同步佇列傳送失敗，已中止拉取以免覆蓋變更');
      }

      const data = await gasGet('list');
      const remoteRecords = Array.isArray(data.records) ? data.records.map(normalizeRecord) : [];

      if (mode === 'overwrite') {
        state.expenses = remoteRecords;
      } else {
        // Merge: keep newer updatedAt per ID, and retain local-only records
        const merged = new Map(state.expenses.map((e) => [e.id, e]));
        remoteRecords.forEach((r) => {
          const local = merged.get(r.id);
          if (!local || String(r.updatedAt) >= String(local.updatedAt)) {
            merged.set(r.id, r);
          }
        });
        state.expenses = Array.from(merged.values());
      }

      saveExpenses();
      state.syncStatus = 'synced';
      state.lastSyncError = '';
      renderAll();
      if (!silent) {
        showToast(
          mode === 'overwrite'
            ? `已從試算表覆蓋載入 ${remoteRecords.length} 筆紀錄`
            : `已從試算表拉取並合併（雲端共 ${remoteRecords.length} 筆）`,
          'success'
        );
      }
    } catch (err) {
      console.error('Pull failed:', err);
      state.syncStatus = 'error';
      state.lastSyncError = err.message;
      renderSyncStatus();
      if (!silent) showToast(`拉取失敗：${err.message}`, 'error');
    }
  }

  async function pushAllToSheet() {
    if (!state.settings.gasUrl) {
      showToast('請先設定 GAS 網址', 'error');
      return;
    }
    state.syncStatus = 'syncing';
    renderSyncStatus();
    try {
      await gasPost({ action: 'replaceAll', records: state.expenses });
      state.pendingQueue = [];
      saveQueue();
      state.syncStatus = 'synced';
      state.lastSyncError = '';
      renderAll();
      showToast(`已將本機全部 ${state.expenses.length} 筆紀錄推送至試算表`, 'success');
    } catch (err) {
      state.syncStatus = 'error';
      state.lastSyncError = err.message;
      renderSyncStatus();
      showToast(`推送失敗：${err.message}`, 'error');
    }
  }

  function openSyncModal() {
    $('gasUrlInput').value = state.settings.gasUrl || '';
    $('gasTokenInput').value = state.settings.gasToken || '';
    $('autoPushToggle').checked = state.settings.autoPush !== false;
    $('autoPullToggle').checked = state.settings.autoPull !== false;
    renderSyncStatus();
    openModal('syncModal');
  }

  // Bind Events
  function bindEvents() {
    // Theme toggle
    $('themeToggleBtn').addEventListener('click', () => {
      state.settings.customBg = '';
      applyTheme(state.settings.theme === 'dark' ? 'light' : 'dark');
      saveSettings();
    });

    // Appearance / Background color picker
    $('openAppearanceBtn').addEventListener('click', () => {
      renderBgSwatches();
      openModal('appearanceModal');
    });

    $('customBgPicker').addEventListener('input', (e) => {
      const hex = e.target.value;
      state.settings.customBg = hex;
      applyTheme(state.settings.theme);
      saveSettings();
      renderBgSwatches();
    });

    $('resetBgColorBtn').addEventListener('click', () => {
      state.settings.customBg = '';
      applyTheme('light');
      saveSettings();
      renderBgSwatches();
      showToast('已恢復預設背景顏色', 'success');
    });

    // Add expense form
    $('expenseForm').addEventListener('submit', (e) => {
      e.preventDefault();
      const date = $('expenseDate').value.trim();
      const item = $('expenseItem').value.trim();
      const amount = Number($('expenseAmount').value);
      const payment = $('expensePayment').value;
      const note = $('expenseNote').value.trim();
      const errEl = $('formErrorMsg');

      if (!date) {
        errEl.textContent = '請選擇日期';
        errEl.hidden = false;
        return;
      }
      if (!item) {
        errEl.textContent = '請輸入花費項目名稱';
        errEl.hidden = false;
        $('expenseItem').focus();
        return;
      }
      if (!Number.isFinite(amount) || amount <= 0) {
        errEl.textContent = '請輸入大於 0 的金額';
        errEl.hidden = false;
        $('expenseAmount').focus();
        return;
      }

      errEl.hidden = true;
      addExpenseRecord({
        date,
        item,
        amount,
        category: state.formCategory,
        payment,
        note,
      });

      $('expenseItem').value = '';
      $('expenseAmount').value = '';
      $('expenseNote').value = '';
      $('expenseItem').focus();
      showToast(`已新增「${item}」${formatCurrency(amount)}`, 'success');
    });

    // Analytics month navigation
    $('prevAnalyticsMonth').addEventListener('click', () => {
      state.analyticsMonth = shiftYearMonth(state.analyticsMonth, -1);
      renderAnalytics();
    });

    $('nextAnalyticsMonth').addEventListener('click', () => {
      state.analyticsMonth = shiftYearMonth(state.analyticsMonth, 1);
      renderAnalytics();
    });

    $('jumpCurrentMonthBtn').addEventListener('click', () => {
      state.analyticsMonth = getCurrentYearMonth();
      renderAnalytics();
    });

    // Filters
    $('filterSearch').addEventListener('input', (e) => {
      state.filters.search = e.target.value;
      renderAll();
    });

    $('filterMonth').addEventListener('change', (e) => {
      state.filters.month = e.target.value;
      renderAll();
    });

    $('filterCategory').addEventListener('change', (e) => {
      state.filters.category = e.target.value;
      renderAll();
    });

    $('filterPayment').addEventListener('change', (e) => {
      state.filters.payment = e.target.value;
      renderAll();
    });

    $('toggleDateRangeBtn').addEventListener('click', () => {
      $('dateRangeRow').hidden = !$('dateRangeRow').hidden;
    });

    $('filterDateFrom').addEventListener('change', (e) => {
      state.filters.dateFrom = e.target.value;
      renderAll();
    });

    $('filterDateTo').addEventListener('change', (e) => {
      state.filters.dateTo = e.target.value;
      renderAll();
    });

    $('resetFiltersBtn').addEventListener('click', () => {
      state.filters = {
        search: '',
        month: 'all',
        category: 'all',
        payment: 'all',
        dateFrom: '',
        dateTo: '',
      };
      $('filterSearch').value = '';
      $('filterDateFrom').value = '';
      $('filterDateTo').value = '';
      renderAll();
    });

    // Modals open/close
    document.querySelectorAll('[data-close-modal]').forEach((btn) => {
      btn.addEventListener('click', closeAllModals);
    });

    $('modalBackdrop').addEventListener('click', (e) => {
      if (e.target === $('modalBackdrop')) closeAllModals();
    });

    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && !$('modalBackdrop').hidden) closeAllModals();
    });

    // Edit form
    $('editExpenseForm').addEventListener('submit', (e) => {
      e.preventDefault();
      const id = $('editExpenseId').value;
      const date = $('editExpenseDate').value;
      const amount = Number($('editExpenseAmount').value);
      const item = $('editExpenseItem').value.trim();
      const payment = $('editExpensePayment').value;
      const note = $('editExpenseNote').value.trim();

      if (!date || !item || !Number.isFinite(amount) || amount <= 0) {
        showToast('請確認日期、項目與大於 0 的金額', 'error');
        return;
      }

      updateExpenseRecord(id, {
        date,
        item,
        amount,
        category: state.editCategory,
        payment,
        note,
      });
      closeAllModals();
      showToast('已更新紀錄', 'success');
    });

    // Delete confirm
    $('confirmDeleteBtn').addEventListener('click', () => {
      if (state.deleteTargetId) {
        deleteExpenseRecord(state.deleteTargetId);
        state.deleteTargetId = null;
        closeAllModals();
        showToast('已刪除該筆花費', 'success');
      }
    });

    // Budget
    $('openBudgetModalBtn').addEventListener('click', openBudgetModal);
    $('budgetForm').addEventListener('submit', (e) => {
      e.preventDefault();
      const amt = Math.max(0, Number($('budgetAmountInput').value) || 0);
      const warn = Math.min(100, Math.max(50, Number($('budgetWarnInput').value) || 80));
      state.settings.monthlyBudget = amt;
      state.settings.budgetWarnPct = warn;
      saveSettings();
      renderAll();
      closeAllModals();
      showToast(amt > 0 ? `已設定本月預算 ${formatCurrency(amt)}` : '已關閉預算上限', 'success');
    });

    // Presets & Fixed modal
    $('managePresetsBtn').addEventListener('click', () => openPresetsModal('quick'));
    $('openFixedModalBtn').addEventListener('click', () => openPresetsModal('fixed'));

    document.querySelectorAll('.tab-btn').forEach((btn) => {
      btn.addEventListener('click', () => openPresetsModal(btn.dataset.presetTab));
    });

    $('addQuickForm').addEventListener('submit', (e) => {
      e.preventDefault();
      const label = $('newQuickLabel').value.trim();
      const category = $('newQuickCategory').value;
      const rawAmt = $('newQuickAmount').value;
      const amount = rawAmt ? Number(rawAmt) : '';
      if (!label) return;
      state.settings.quickItems.push({ id: generateId(), label, category, amount });
      saveSettings();
      $('newQuickLabel').value = '';
      $('newQuickAmount').value = '';
      renderManagePresetsLists();
      renderQuickChips();
    });

    $('addFixedForm').addEventListener('submit', (e) => {
      e.preventDefault();
      const item = $('newFixedItem').value.trim();
      const amount = Number($('newFixedAmount').value);
      const category = $('newFixedCategory').value;
      const payment = $('newFixedPayment').value;
      if (!item || !Number.isFinite(amount) || amount <= 0) return;
      state.settings.fixedTemplates.push({ id: generateId(), item, amount, category, payment });
      saveSettings();
      $('newFixedItem').value = '';
      $('newFixedAmount').value = '';
      renderManagePresetsLists();
      renderFixedTemplates();
    });

    // Backup & Export
    $('openBackupBtn').addEventListener('click', () => openModal('backupModal'));
    $('exportCsvAllBtn').addEventListener('click', () => exportCsv(state.expenses, 'all'));
    $('exportCsvFilteredBtn').addEventListener('click', () => exportCsv(getFilteredExpenses(), 'filtered'));
    $('exportJsonBtn').addEventListener('click', exportJsonBackup);
    $('importJsonInput').addEventListener('change', (e) => {
      handleImportJson(e.target.files[0]);
      e.target.value = '';
    });

    // Sync modal & buttons
    $('openSyncModalBtn').addEventListener('click', openSyncModal);
    $('syncStatusBtn').addEventListener('click', openSyncModal);
    $('quickSyncBtn').addEventListener('click', () => pullFromSheet({ mode: 'merge', silent: false }));

    $('syncSettingsForm').addEventListener('submit', (e) => {
      e.preventDefault();
      state.settings.gasUrl = $('gasUrlInput').value.trim();
      state.settings.gasToken = $('gasTokenInput').value.trim();
      state.settings.autoPush = $('autoPushToggle').checked;
      state.settings.autoPull = $('autoPullToggle').checked;
      saveSettings();
      state.syncStatus = state.settings.gasUrl ? 'pending' : 'local';
      renderSyncStatus();
      showToast('已儲存 Google 試算表設定', 'success');
    });

    $('testConnectionBtn').addEventListener('click', async () => {
      // Read directly from input in case user hasn't clicked save yet
      state.settings.gasUrl = $('gasUrlInput').value.trim();
      state.settings.gasToken = $('gasTokenInput').value.trim();
      saveSettings();
      if (!state.settings.gasUrl) {
        showToast('請先貼上 GAS 網頁應用程式網址', 'error');
        return;
      }
      state.syncStatus = 'syncing';
      renderSyncStatus();
      try {
        const res = await gasGet('ping');
        state.syncStatus = state.pendingQueue.length ? 'pending' : 'synced';
        state.lastSyncError = '';
        renderSyncStatus();
        showToast(`連線成功！試算表「${res.sheetName}」目前有 ${res.count} 筆資料`, 'success');
      } catch (err) {
        state.syncStatus = 'error';
        state.lastSyncError = err.message;
        renderSyncStatus();
        showToast(`連線失敗：${err.message}`, 'error');
      }
    });

    $('syncQueueNowBtn').addEventListener('click', () => flushPendingQueue({ silent: false }));
    $('pullMergeBtn').addEventListener('click', () => pullFromSheet({ mode: 'merge', silent: false }));
    $('pullOverwriteBtn').addEventListener('click', () => {
      if (window.confirm('確定要用 Google 試算表的資料覆蓋目前瀏覽器本機的所有紀錄嗎？')) {
        pullFromSheet({ mode: 'overwrite', silent: false });
      }
    });
    $('pushAllBtn').addEventListener('click', () => {
      if (window.confirm('確定要用目前本機的紀錄覆蓋 Google 試算表上的所有資料嗎？')) {
        pushAllToSheet();
      }
    });

    $('copyGasCodeBtn').addEventListener('click', async () => {
      try {
        await navigator.clipboard.writeText(GAS_CODE_TEMPLATE);
        showToast('已複製 GAS 程式碼 (Code.gs) 到剪貼簿！', 'success');
      } catch {
        showToast('無法自動複製，請查看專案中的 gas/Code.gs 檔案', 'error');
      }
    });

    // Online retry
    window.addEventListener('online', () => {
      if (state.settings.gasUrl && state.pendingQueue.length > 0 && state.settings.autoPush) {
        flushPendingQueue({ silent: true });
      }
    });
  }

  function registerServiceWorker() {
    if ('serviceWorker' in navigator && location.protocol.startsWith('http')) {
      navigator.serviceWorker.register('./sw.js').catch((err) => {
        console.warn('SW registration skipped:', err);
      });
    }
  }

  // Init
  function init() {
    loadState();
    $('expenseDate').value = getLocalTodayStr();
    populateStaticControls();
    bindEvents();
    renderAll();
    registerServiceWorker();

    if (state.settings.gasUrl && state.settings.autoPull) {
      pullFromSheet({ mode: 'merge', silent: true });
    }
  }

  document.addEventListener('DOMContentLoaded', init);
})();
