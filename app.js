/* =====================================================================
 * GST Bill Manager — PWA front-end (vanilla JS, no build step)
 *
 * Talks to the Apps Script Web App (gst-mobile-app/appscript/Code.js):
 *   ping / list_all / bill_customer / get_pdf / list_pdfs / make_pdf …
 * Each bill is created by editing that customer's own Google Doc in place,
 * exporting a PDF and archiving it on Drive (BILLS/<Customer>/). The phone
 * keeps no local copies — PDFs are streamed from Drive, viewable, shareable
 * (WhatsApp via the Android share sheet) and downloadable.
 * ===================================================================== */
'use strict';

/* ------------------------------------------------------------------ state */
var CFG_KEY = 'gst_cfg_v1';
var CACHE_KEY = 'gst_cache_v1';
var state = {
  cfg: null,          // {url, secret}
  data: null,         // list_all response {today, today_iso, customers:[]}
  savedAt: null,
  online: true,
  deferredInstall: null,
  _scope: '',         // customers-tab filter: renewal | pending | expired
  _billType: ''       // customers-tab bill-type filter (see BILL_TYPES)
};

/* ------------------------------------------------------------------ utils */
function $(sel, el) { return (el || document).querySelector(sel); }
function $all(sel, el) { return Array.prototype.slice.call((el || document).querySelectorAll(sel)); }
var ICONS = {
  dashboard: '<rect x="3" y="3" width="7" height="7" rx="1"/><rect x="14" y="3" width="7" height="7" rx="1"/><rect x="3" y="14" width="7" height="7" rx="1"/><rect x="14" y="14" width="7" height="7" rx="1"/>',
  customers: '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2m20 0v-2a4 4 0 0 0-3-3.9M16 3.1a4 4 0 0 1 0 7.8"/><circle cx="9" cy="7" r="4"/>',
  calendar: '<rect x="3" y="5" width="18" height="16" rx="2"/><path d="M16 3v4M8 3v4M3 10h18m-12 6h6"/>',
  trash: '<path d="M3 6h18M9 6V3h6v3m4 0-1 14H6L5 6m5 4v6m4-6v6"/>',
  settings: '<path d="M4 6h16M4 12h16M4 18h16"/><circle cx="8" cy="6" r="2" fill="var(--icon-surface, white)"/><circle cx="15" cy="12" r="2" fill="var(--icon-surface, white)"/><circle cx="10" cy="18" r="2" fill="var(--icon-surface, white)"/>',
  invoice: '<path d="M5 3h14v18l-3.5-2-3.5 2-3.5-2L5 21V3Zm4 5h6m-6 4h6"/>',
  plus: '<path d="M12 5v14M5 12h14"/>',
  refresh: '<path d="M20 7v5h-5m4.4-1A8 8 0 1 0 20 15"/>',
  search: '<circle cx="10.5" cy="10.5" r="6.5"/><path d="m16 16 4 4"/>',
  chevron: '<path d="m9 6 6 6-6 6"/>',
  back: '<path d="m12 5-7 7 7 7M5 12h14"/>',
  renewal: '<path d="M19 8a8 8 0 0 0-13-2L4 8m0-4v4h4m-3 8a8 8 0 0 0 13 2l2-2m0 4v-4h-4"/>',
  clock: '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>',
  alert: '<circle cx="12" cy="12" r="9"/><path d="M12 8v4m0 4h.01"/>',
  wallet: '<rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 10h18M7 15h4"/>',
  trend: '<path d="m3 17 6-6 4 4 7-8m-5 0h5v5"/>',
  check: '<path d="m5 12 4 4L19 6"/>',
  close: '<path d="m6 6 12 12M18 6 6 18"/>',
  minus: '<path d="M6 12h12"/>',
  edit: '<path d="m13 6 5 5M4 20l5-.8L20 8l-4-4L5 15l-1 5Z"/>'
};

function icon_(name) {
  return '<svg aria-hidden="true" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">' +
    ICONS[name] + '</svg>';
}

function brand_() {
  return '<div class="brand"><span class="brand-mark">' + icon_('invoice') + '</span>' +
    '<div><strong>GST Bill Manager</strong><span>Shreeganesh Telecom</span></div></div>';
}

function backButton_() {
  return '<button class="back" id="bk" aria-label="Go back">' + icon_('back') + '</button>';
}
function esc(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function money(n) {
  var v = parseFloat(n);
  if (isNaN(v)) v = 0;
  return '₹' + v.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}
function todayISO() {
  var d = new Date();
  return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate());
}
function pad2(n) { return String(n).padStart(2, '0'); }

/** days from today until expire_iso (negative = already expired) */
function daysLeft(iso) {
  if (!iso) return null;
  var t = todayISO().split('-'), e = iso.split('-');
  var d1 = new Date(+t[0], +t[1] - 1, +t[2]);
  var d2 = new Date(+e[0], +e[1] - 1, +e[2]);
  return Math.round((d2 - d1) / 86400000);
}
function badge_(label, tone, icon) {
  return '<span class="badge badge--' + tone + '">' +
    (icon ? icon_(icon) : '') + '<span>' + esc(label) + '</span></span>';
}
function expiryBadge_(iso) {
  var d = daysLeft(iso);
  if (d === null || !Number.isFinite(d)) return badge_('No expiry', 'neutral', 'minus');
  if (d < 0) return badge_('Expired · ' + (-d) + 'd ago', 'critical', 'alert');
  if (d === 0) return badge_('Due today', 'critical', 'clock');
  return badge_('Due in ' + d + (d === 1 ? ' day' : ' days'), d <= 7 ? 'attention' : 'info', 'calendar');
}
function paymentBadge_(status) {
  var label = String(status || '').trim();
  switch (label.toLowerCase()) {
    case 'paid': return badge_('Paid', 'positive', 'check');
    case 'pending': return badge_('Pending', 'attention', 'clock');
    case 'unpaid': return badge_('Unpaid', 'critical', 'alert');
    case 'partially paid': return badge_('Partially paid', 'attention', 'wallet');
    case 'cancelled':
    case 'canceled': return badge_('Cancelled', 'neutral', 'close');
    default: return badge_(label || 'Status unavailable', 'neutral', 'minus');
  }
}
/** "1 Year" -> 12, "6 Months" -> 6 (mirror of server parseDuration_) */
function parseDurationText(text) {
  var m = String(text || '').match(/(\d+)\s*(year|month)/i);
  if (!m) return 0;
  var n = parseInt(m[1], 10);
  return n && /^year/i.test(m[2]) ? n * 12 : n;
}
/** Advance the start by the selected months, clamp it, then subtract a day. */
function periodEndISO(startISO, months) {
  var p = startISO.split('-');
  var start = new Date(+p[0], +p[1] - 1, +p[2]);
  var nextMonth = new Date(start.getFullYear(), start.getMonth() + months, 1);
  var dim = new Date(nextMonth.getFullYear(), nextMonth.getMonth() + 1, 0).getDate();
  nextMonth.setDate(Math.min(start.getDate(), dim));
  nextMonth.setDate(nextMonth.getDate() - 1);
  return nextMonth.getFullYear() + '-' + pad2(nextMonth.getMonth() + 1) + '-' + pad2(nextMonth.getDate());
}
function isoToDMY(iso) {
  if (!iso) return '—';
  var p = iso.split('-');
  return p[2] + '/' + p[1] + '/' + p[0];
}
function invoiceDateLabel_(value) {
  var text = String(value || '').trim();
  var iso = text.match(/^(\d{4}-\d{2}-\d{2})[T ]\d{2}:\d{2}/);
  if (iso) return isoToDMY(iso[1]);
  // Sheets date cells can arrive as "Mon Nov 30 2026 00:00:00 GMT+0530 (...)".
  var sheet = text.match(/^\w{3} (\w{3}) (\d{1,2}) (\d{4}) \d{2}:\d{2}/);
  return sheet ? Number(sheet[2]) + ' ' + sheet[1] + ' ' + sheet[3] : text;
}
var errorReturnFocus_;
function dismissError_() {
  var notice = $('#error-notice');
  var restoreFocus = notice.contains(document.activeElement) && errorReturnFocus_ && errorReturnFocus_.isConnected;
  notice.hidden = true;
  if (restoreFocus) errorReturnFocus_.focus();
  errorReturnFocus_ = null;
}
function showError_(title, message) {
  var notice = $('#error-notice');
  if (notice.hidden) {
    errorReturnFocus_ = document.activeElement;
    notice.hidden = false;
  }
  $('#error-notice-title').textContent = title;
  var details = $('#error-notice-message');
  details.textContent = message || 'Please try again.';
  details.scrollTop = 0;
  $('#error-notice-copy-status').textContent = '';
  $('#toast').classList.remove('show');
}
function inlineError_(title, message, actions) {
  return '<div class="error-panel inline-error"><div class="error-content" role="alert">' +
    '<span class="error-icon">' + icon_('alert') + '</span><div class="error-text">' +
    '<strong class="error-title">' + esc(title) + '</strong><p class="error-message">' +
    esc(message || 'Please try again.') + '</p></div></div>' +
    (actions ? '<div class="error-actions">' + actions + '</div>' : '') + '</div>';
}
function toast(msg, isErr) {
  if (isErr) { showError_('Check the details', msg); return; }
  dismissError_();
  var t = $('#toast');
  t.textContent = msg;
  t.className = 'toast show';
  clearTimeout(t._t);
  t._t = setTimeout(function () { t.className = 'toast'; }, 3200);
}
function busy(show, text) {
  var b = $('#busy');
  if (!b) return;
  $('.btxt', b).textContent = text || 'Working…';
  b.className = 'busy' + (show ? '' : ' hidden');
}

/* ------------------------------------------------------------- persistence */
function loadCfg() {
  try { state.cfg = JSON.parse(localStorage.getItem(CFG_KEY) || 'null'); } catch (e) { state.cfg = null; }
}
function saveCfg() { localStorage.setItem(CFG_KEY, JSON.stringify(state.cfg)); }
function saveCache() {
  try {
    localStorage.setItem(CACHE_KEY, JSON.stringify({ data: state.data, savedAt: state.savedAt }));
  } catch (e) { /* quota — ignore */ }
}
function loadCache() {
  try {
    var c = JSON.parse(localStorage.getItem(CACHE_KEY) || 'null');
    if (c && c.data) { state.data = c.data; state.savedAt = c.savedAt; }
  } catch (e) { }
}

/* ------------------------------------------------------------------ API */
var pendingActionButton_ = null;

// Capture the clicked button before its handler runs. This works on touch
// browsers where document.activeElement is not always updated for buttons.
document.addEventListener('click', function (event) {
  var target = event.target;
  var button = target && target.closest ? target.closest('button') : null;
  if (!button) return;
  pendingActionButton_ = button;
  setTimeout(function () {
    if (pendingActionButton_ === button) pendingActionButton_ = null;
  }, 0);
}, true);

var API_LOADING_LABELS_ = {
  ping: 'Connecting…',
  list_all: 'Refreshing…',
  update_payment: 'Saving…',
  edit_bill: 'Saving changes…',
  add_customer: 'Creating customer…',
  get_pdf: 'Loading PDF…',
  share_pdf: 'Opening share…',
  delete_customer: 'Moving customer to Bin…',
  list_deleted: 'Loading Bin…',
  restore_customer: 'Restoring customer…',
  purge_deleted_customer: 'Deleting permanently…'
};

function startApiButtonLoading_(action) {
  var button = pendingActionButton_;
  if (!button || !button.isConnected || button.disabled || button.dataset.apiLoading === '1') {
    button = document.activeElement;
  }
  if (!button || !button.isConnected || button.tagName !== 'BUTTON' ||
      button.disabled || button.dataset.apiLoading === '1') return null;

  var state = {
    button: button,
    html: button.innerHTML,
    className: button.className,
    disabled: button.disabled,
    ariaBusy: button.getAttribute('aria-busy'),
    ariaLabel: button.getAttribute('aria-label')
  };
  button.dataset.apiLoading = '1';
  button.disabled = true;
  button.setAttribute('aria-busy', 'true');

  // Icon-only refresh controls already have a rotating SVG; retain that
  // compact presentation but still prevent duplicate taps.
  if (button.classList.contains('iconbtn')) {
    button.classList.add('spin');
  } else {
    var label = API_LOADING_LABELS_[action] || 'Working…';
    button.classList.add('button-loading');
    button.innerHTML = '<span class="mini-spinner" aria-hidden="true"></span>' +
      '<span>' + esc(label) + '</span>';
  }
  if (pendingActionButton_ === button) pendingActionButton_ = null;
  return state;
}

function finishApiButtonLoading_(state) {
  if (!state || !state.button || !state.button.isConnected) return;
  var button = state.button;
  button.innerHTML = state.html;
  button.className = state.className;
  button.disabled = state.disabled;
  if (state.ariaBusy === null) button.removeAttribute('aria-busy');
  else button.setAttribute('aria-busy', state.ariaBusy);
  if (state.ariaLabel === null) button.removeAttribute('aria-label');
  else button.setAttribute('aria-label', state.ariaLabel);
  delete button.dataset.apiLoading;
}

function api(action, payload) {
  if (!state.cfg || !state.cfg.url) return Promise.reject(new Error('not configured'));
  var buttonState = startApiButtonLoading_(action);
  var body = JSON.stringify(Object.assign({ action: action, secret: state.cfg.secret }, payload || {}));
  // Content-Type text/plain => "simple request", no CORS preflight needed.
  // The loading state is scoped to this request and restored on success/failure.
  return fetch(state.cfg.url, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: body
  }).then(function (r) {
    return r.json();
  }).then(function (j) {
    if (!j || j.ok === false) throw new Error((j && j.error) || 'server error');
    return j;
  }).finally(function () {
    finishApiButtonLoading_(buttonState);
  });
}

/* --------------------------------------------------------- PDF utilities */
function b64ToBlob(b64) {
  var bin = atob(b64), arr = new Uint8Array(bin.length);
  for (var i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
  return new Blob([arr], { type: 'application/pdf' });
}
function downloadBlob(blob, name) {
  var a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name || 'bill.pdf';
  document.body.appendChild(a);
  a.click();
  setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
}
function shareBlob(blob, name) {
  if (navigator.canShare && navigator.canShare({ files: [new File([blob], name, { type: 'application/pdf' })] })) {
    var buttonState = startApiButtonLoading_('share_pdf');
    return navigator.share({ files: [new File([blob], name, { type: 'application/pdf' })], title: name })
      .catch(function () { })
      .finally(function () { finishApiButtonLoading_(buttonState); });
  }
  downloadBlob(blob, name);
}

/* ------------------------------------------------------------ navigation */
var stack = [];   // [{fn, params}]

// screens are re-identifiable by id so the stack survives a page reload —
// refreshing mid-task lands back on the SAME page instead of home
var SCREEN_ID = {
  renderTab: 'tab',
  renderCustomerDetail: 'cust',
  renderAddCustomer: 'addcust',
  renderBillForm: 'billform',
  renderBillEdit: 'billedit',
  renderPaymentEdit: 'payedit',
  renderSetup: 'setup'
};
function slimScreen_(fnName, p) {
  if (fnName === 'renderTab') return { tab: p.tab || 'today' };
  if (fnName === 'renderCustomerDetail' || fnName === 'renderBillForm') return { name: p.name };
  if (fnName === 'renderBillEdit' || fnName === 'renderPaymentEdit')
    return { name: p.name || (p.c && p.c.name), invoice_no: p.inv && p.inv.invoice_no };
  return {};
}
function saveStack_() {
  try {
    sessionStorage.setItem('gst_stack', JSON.stringify(stack.map(function (s) {
      return { k: SCREEN_ID[s.fn.name] || '', p: slimScreen_(s.fn.name, s.params || {}) };
    })));
  } catch (e) { }
}
function rebuildScreen_(k, p) {
  if (k === 'tab') return { fn: renderTab, params: { tab: p.tab || 'today' } };
  if (k === 'cust' && p.name) return { fn: renderCustomerDetail, params: { name: p.name } };
  if (k === 'addcust') return { fn: renderAddCustomer, params: {} };
  if (k === 'billform' && p.name) return { fn: renderBillForm, params: { name: p.name } };
  if ((k === 'billedit' || k === 'payedit') && p.name) {
    var c = null;
    if (state.data) c = state.data.customers.filter(function (x) { return x.name === p.name; })[0];
    if (!c) return { fn: renderCustomerDetail, params: { name: p.name } };
    var inv = p.invoice_no ? c.invoices.filter(function (x) { return x.invoice_no === p.invoice_no; })[0] : null;
    if (!inv) return { fn: renderCustomerDetail, params: { name: p.name } };
    return { fn: k === 'billedit' ? renderBillEdit : renderPaymentEdit, params: { c: c, inv: inv } };
  }
  return null;                                   // unknown screen -> home
}
function restoreStack_() {
  try {
    var saved = JSON.parse(sessionStorage.getItem('gst_stack') || 'null');
    if (!saved || !saved.length) return false;
    var rebuilt = [];
    for (var i = 0; i < saved.length; i++) {
      var s = rebuildScreen_(saved[i].k, saved[i].p || {});
      if (!s) return false;
      rebuilt.push(s);
    }
    stack = rebuilt;
    return true;
  } catch (e) { return false; }
}

function go(fn, params) {
  stack.push({ fn: fn, params: params || {} });
  try { history.pushState({ d: stack.length }, ''); } catch (e) { }
  renderTop();
}
function back() {
  if (stack.length > 1) {
    stack.pop();
    renderTop();
    return true;
  }
  return false;
}
window.addEventListener('popstate', function () {
  if (back()) {
    // consumed; push a replacement state so the gesture works again
    try { history.pushState({ d: stack.length }, ''); } catch (e) { }
  }
});
function renderTop() {
  saveStack_();                                  // every navigation is persisted
  var top = stack[stack.length - 1];
  var app = $('#app');
  app.innerHTML = '';
  top.fn(app, top.params);
  window.scrollTo(0, 0);
}

/* ================================================================= SCREENS */

/* ------------------------------------------------------- setup / connect */
function renderSetup(app, retestOnly) {
  app.innerHTML =
    '<div class="setup wrap">' + brand_() +
    '<div class="card"><h1>Connect to your GST sheet</h1>' +
    '<div class="field"><label for="c_url">Apps Script Web App URL (…/exec)</label>' +
    '<input id="c_url" type="url" placeholder="https://script.google.com/macros/s/…/exec" value="' + esc(state.cfg ? state.cfg.url : '') + '"></div>' +
    '<div class="field"><label for="c_secret">Shared secret</label>' +
    '<input id="c_secret" type="password" placeholder="appscript_secret" value="' + esc(state.cfg ? state.cfg.secret : '') + '"></div>' +
    '<button class="btn primary" id="c_save">Connect</button>' +
    '</div>' +
    '<div class="card"><b>Where do I get these?</b><div class="meta-line" style="margin-top:6px">' +
    'Deploy <b>gst-mobile-app\\appscript\\Code.js</b> as a Web App ' +
    '(Extensions → Apps Script in your GST sheet → Deploy → Web app, ' +
    'execute as <b>Me</b>, access <b>Anyone</b>). The URL ends in <b>/exec</b>. ' +
    'The secret is the <b>appscript_secret</b> from your .env file.' +
    '</div></div></div>';
  $('#c_save').onclick = function () {
    var url = $('#c_url').value.trim().replace(/\?.*$/, '');
    var secret = $('#c_secret').value.trim();
    if (!/^https:\/\/script\.google\.com\/.+\/exec$/.test(url)) { toast('URL must end in /exec', true); return; }
    if (!secret) { toast('Enter the shared secret', true); return; }
    state.cfg = { url: url, secret: secret };
    busy(true, 'Testing connection…');
    api('ping').then(function () {
      saveCfg();
      toast('Connected ✓');
      stack = [{ fn: renderTab, params: { tab: 'today' } }];
      renderTop();
      refreshData(true);
    }).catch(function (e) {
      busy(false);
      showError_('Connection failed', e.message);
    });
  };
}

/* --------------------------------------------------------------- tabs */
var TABS = { today: 'Home', customers: 'Customers', expiries: 'Expiries', bin: 'Bin', settings: 'Settings' };

/* ---------------------------------------------------------- bill types ---
 * The dashboard is driven by a registry of bill types. The backend sends an
 * optional `bill_type` with every customer (UPCOMING BILLS "Bill Type"
 * column, default "GST"). To add a future type (e.g. a non-GST Shreeganesh
 * Enterprises bill):
 *   1. put the type's name in the sheet's Bill Type column (or teach
 *      list_all_ in Code.js to read the new source and set bill_type),
 *   2. add an entry below for a nicer label / icon / colour.
 * Unknown types still render with an auto-generated label, so the dashboard
 * never breaks when a new type appears before this list is updated.
 * Types with no customers are hidden automatically.
 * ------------------------------------------------------------------------ */
var BILL_TYPES = [
  { id: 'gst', label: 'GST Bills', icon: 'invoice' }
];
function billTypeKey_(c) {
  var raw = String((c && c.bill_type) || 'GST').trim();
  return raw.toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '') || 'gst';
}
function billTypeMeta_(id) {
  for (var i = 0; i < BILL_TYPES.length; i++) if (BILL_TYPES[i].id === id) return BILL_TYPES[i];
  var label = String(id || 'other').replace(/_/g, ' ')
    .replace(/\b\w/g, function (m) { return m.toUpperCase(); });
  return { id: id || 'other', label: label, icon: 'invoice' };
}
function billTypesPresent_(cs) {
  var seen = {}, order = [];
  cs.forEach(function (c) {
    var id = billTypeKey_(c);
    if (!seen[id]) { seen[id] = true; order.push(id); }
  });
  var reg = BILL_TYPES.map(function (t) { return t.id; });
  order.sort(function (a, b) {
    var ia = reg.indexOf(a), ib = reg.indexOf(b);
    if (ia < 0) ia = 999;
    if (ib < 0) ib = 999;
    return ia - ib || a.localeCompare(b);
  });
  return order.map(billTypeMeta_);
}
function billTypeBadge_(c) {
  var t = billTypeMeta_(billTypeKey_(c));
  return badge_(t.label, 'info', t.icon);
}

/* navigation helpers used by the dashboard tiles / bill-type cards */
function goTab_(tab) {
  stack = [{ fn: renderTab, params: { tab: tab } }];
  renderTop();
}
function goCustomers_(opts) {
  opts = opts || {};
  state._billType = opts.billType || '';
  state._scope = opts.scope || '';
  state._q = '';                     // dashboard-driven navigation starts fresh
  state._custSort = opts.sort || 'default';
  goTab_('customers');
}

function renderTab(app, params) {
  var tab = params.tab;
  app.innerHTML =
    '<div class="workspace"><aside class="sidebar">' + brand_() +
    '<nav class="nav" aria-label="Main navigation">' +
    navBtn('today', 'dashboard', 'Home', tab) +
    navBtn('customers', 'customers', 'Customers', tab) +
    navBtn('expiries', 'calendar', 'Expiries', tab) +
    navBtn('bin', 'trash', 'Bin', tab) +
    navBtn('settings', 'settings', 'Settings', tab) +
    '</nav></aside>' +
    '<main class="main-panel"><header class="hdr"><div class="hdr-row">' +
    '<div><h1>' + (tab === 'today' ? 'Dashboard' : TABS[tab]) + '</h1>' +
    '<div class="sub">' + hdrSub(tab) + '</div></div>' +
    '<div class="header-actions">' +
    '<button class="iconbtn' + (state._refreshing ? ' spin' : '') + '" id="refresh" title="Refresh data" aria-label="Refresh data">' + icon_('refresh') + '</button>' +
    '<button class="btn primary" id="addcust">' + icon_('plus') + '<span>Add customer</span></button>' +
    '</div></div></header>' +
    (state.online ? '' : '<div class="banner" role="status">' + icon_('alert') + 'Offline · showing last saved data</div>') +
    '<div id="tabbody"></div></main></div>';
  $('#refresh').onclick = function () { refreshData(true); };
  $('#addcust').onclick = function () { go(renderAddCustomer, {}); };
  $all('.nav button').forEach(function (b) {
    b.onclick = function () {
      if (b.dataset.tab === tab) {
        // tapping the active Customers tab clears any dashboard-driven filter
        if (tab === 'customers' && (state._scope || state._billType)) {
          state._scope = ''; state._billType = '';
          renderTop();
        }
        return;
      }
      if (b.dataset.tab === 'customers') { state._scope = ''; state._billType = ''; }
      stack = [{ fn: renderTab, params: { tab: b.dataset.tab } }];
      renderTop();
    };
  });
  var body = $('#tabbody');
  if (tab === 'today') renderDashboard(body);
  else if (tab === 'customers') renderCustomersTab(body);
  else if (tab === 'expiries') renderExpiriesTab(body);
  else if (tab === 'bin') renderBinTab(body);
  else renderSettings(body);
}
function navBtn(tab, icon, label, active) {
  return '<button data-tab="' + tab + '"' + (tab === active ? ' class="active" aria-current="page"' : '') + '>' +
    '<span class="ni">' + icon_(icon) + '</span><span>' + label + '</span></button>';
}
function hdrSub(tab) {
  if (tab === 'bin') return 'Deleted customer records';
  if (tab === 'settings') return 'Connection and invoice template';
  if (tab === 'expiries') return 'Renewal schedule';
  if (tab === 'customers' && state.data) return state.data.customers.length + ' customers';
  if (!state.savedAt) return state._refreshing ? 'Loading billing data…' : 'Billing overview';
  var when = new Date(state.savedAt);
  return 'Updated ' + when.toLocaleDateString('en-IN', { day: 'numeric', month: 'short' }) + ' · ' +
    when.toLocaleTimeString('en-IN', { hour: 'numeric', minute: '2-digit' });
}

/* ------------------------------------------------------------ data refresh */
function refreshData(force) {
  if (!state.cfg) { stack = [{ fn: renderSetup }]; renderTop(); return; }
  if (state._refreshing) return;
  state._refreshing = true;
  var btn = $('#refresh');
  if (btn) btn.className = 'iconbtn spin';
  if (!state.data && $('#loadDashboard')) renderDashboard($('#tabbody'));
  api('list_all').then(function (d) {
    state.data = d;
    state.savedAt = Date.now();
    state.online = true;
    saveCache();
    if (force) toast('Data updated');
  }).catch(function (e) {
    state.online = false;
    if (force) showError_('Refresh failed', e.message);
  }).finally(function () {
    state._refreshing = false;
    renderTop();
  });
}

/* ---------------------------------------------------------------- HOME */
function customerCard(c, opts) {
  opts = opts || {};
  var last = c.last_invoice;
  return '<button class="card tap customer-record" data-name="' + esc(c.name) + '">' +
    '<div class="row-flex">' + customerAvatar_(c.name) +
    '<div class="grow">' +
    '<p class="cust-name">' + esc(c.name) + '</p>' +
    '<div class="meta-line">' +
    (last ? esc(last.invoice_no) : 'No invoice yet') +
    '</div>' + (opts.type ? '<div class="badge-row">' + billTypeBadge_(c) + '</div>' : '') + '</div>' +
    '<div class="customer-record-status">' + expiryBadge_(c.expire_iso) +
    (last ? '<div class="amount">' + money(last.total) + '</div>' : '') +
    (last && last.status ? paymentBadge_(last.status) : '') +
    '</div></div></button>';
}
function customerAvatar_(name) {
  var initials = name.trim().split(/\s+/).slice(0, 2).map(function (word) {
    return Array.from(word)[0] || '';
  }).join('').toUpperCase();
  return '<span class="avatar" aria-hidden="true">' + esc(initials) + '</span>';
}
function bindCustomerCards(root) {
  $all('.card.tap[data-name]', root).forEach(function (el) {
    el.onclick = function () { go(renderCustomerDetail, { name: el.dataset.name }); };
  });
}

/* sort for due lists: earliest expire date first; on the same date the
   lower invoice no first (numeric-aware: ST/031 < ST/032 < ST/100) */
function invKey_(s) {
  return String(s || '').toLowerCase().split(/[^a-z0-9]+/).filter(Boolean)
    .map(function (t) { return /^\d+$/.test(t) ? Number(t) : t; });
}
function cmpInvoice_(x, y) {
  var a = invKey_(x), b = invKey_(y), i;
  for (i = 0; i < Math.max(a.length, b.length); i++) {
    if (a[i] === undefined) return -1;
    if (b[i] === undefined) return 1;
    if (a[i] !== b[i]) {
      var bothNum = typeof a[i] === 'number' && typeof b[i] === 'number';
      return (bothNum ? a[i] - b[i] : (String(a[i]) < String(b[i]) ? -1 : 1));
    }
  }
  return 0;
}
function byDue_(a, b) {
  var da = daysLeft(a.expire_iso), db = daysLeft(b.expire_iso);
  if (da !== db) return da - db;
  return cmpInvoice_(a.last_invoice && a.last_invoice.invoice_no,
                     b.last_invoice && b.last_invoice.invoice_no) ||
         a.name.localeCompare(b.name);
}

/* ------------------------------------------------------------- DASHBOARD */
function isCancelled_(c) {
  return String(c.last_invoice && c.last_invoice.status || '').toLowerCase() === 'cancelled';
}
function isRenewal_(c) { return !!c.expire_iso; }
function isActiveRenewal_(c) { return isRenewal_(c) && !isCancelled_(c); }
function isOneTime_(c) { return !c.expire_iso; }
function isPendingCust_(c) {
  return (c.invoices || []).some(function (inv) {
    return String(inv.status || '').toLowerCase() === 'pending';
  });
}
function dateStamp_(s) {
  s = String(s || '').trim();
  if (!s) return 0;
  // The sheet formats dates as dd/mm/yy (fmtShort_), which Date.parse would
  // read as mm/dd/yy. Parse that shape first, but only when the month is valid
  // so genuine mm/dd/yyyy values still fall through to Date.parse.
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
  if (m) {
    var mo = Number(m[2]);
    if (mo >= 1 && mo <= 12) {
      var y = Number(m[3]); if (y < 100) y += 2000;
      return new Date(y, mo - 1, Number(m[1])).getTime();
    }
  }
  var t = Date.parse(s);
  return isNaN(t) ? 0 : t;
}
/** All dashboard numbers in one pass. Cancelled customers and one-time /
 *  doc-only customers (no expiry row) are kept OUT of renewal + expiry
 *  metrics, but still counted in `total`. */
function dashboardStats_(cs) {
  var now = new Date();
  var monthStart = new Date(now.getFullYear(), now.getMonth(), 1).getTime();
  var nextMonth = new Date(now.getFullYear(), now.getMonth() + 1, 1).getTime();
  var s = {
    total: cs.length, renewals: 0, cancelled: 0, oneTime: 0,
    today: 0, week: 0, overdue: 0,
    pendingCustomers: 0, pendingAmount: 0, collectedMonth: 0,
    expired: []
  };
  cs.forEach(function (c) {
    var d = daysLeft(c.expire_iso);
    if (!c.expire_iso) s.oneTime++;
    else if (isCancelled_(c)) s.cancelled++;
    else {
      s.renewals++;
      if (d < 0) { s.overdue++; s.expired.push(c); }
      else if (d === 0) s.today++;
      else if (d <= 7) s.week++;
    }
    if (isPendingCust_(c)) s.pendingCustomers++;
    (c.invoices || []).forEach(function (inv) {
      var st = String(inv.status || '').toLowerCase();
      var total = parseFloat(inv.total) || 0;
      if (st === 'pending') s.pendingAmount += total;
      else if (st === 'paid') {
        var t = dateStamp_(inv.payment_date);
        if (t >= monthStart && t < nextMonth) s.collectedMonth += total;
      }
    });
  });
  // most recently expired first (the list shows at most 3)
  s.expired.sort(function (a, b) { return daysLeft(b.expire_iso) - daysLeft(a.expire_iso); });
  return s;
}
function statTile_(label, value, sub, goTo, icon, tone) {
  return '<button class="stat' + (tone ? ' ' + tone : '') + '" data-go="' + esc(goTo) + '">' +
    '<div class="stat-top"><span class="stat-icon">' + icon_(icon) + '</span>' +
    '<span class="row-chevron">' + icon_('chevron') + '</span></div>' +
    '<div class="lbl">' + esc(label) + '</div>' +
    '<div class="num">' + value + '</div>' +
    '<div class="sub">' + esc(sub) + '</div></button>';
}
function renderDashboard(body) {
  if (!state.data) {
    body.innerHTML = '<div class="wrap">' +
      (state._refreshing ? '<div class="empty" role="status"><div class="loading-spinner"></div>Loading billing data…</div>' :
        '<div class="empty"><div class="empty-icon">' + icon_('invoice') + '</div><strong>No billing data loaded</strong>' +
        '<button class="btn" id="loadDashboard">Load data</button></div>') + '</div>';
    var load = $('#loadDashboard', body);
    if (load) load.onclick = function () { refreshData(true); };
    return;
  }
  var cs = state.data.customers;
  var s = dashboardStats_(cs);
  var types = billTypesPresent_(cs);
  var multiType = types.length > 1;

  var html = '<div class="wrap dashboard">' +
    '<section class="collection" aria-label="Monthly collections"><div class="collection-content">' +
    '<div class="collection-label"><span>' + icon_('trend') + '</span> Collected this month</div>' +
    '<div class="collection-total">' + money(s.collectedMonth) + '</div>' +
    '<div class="collection-caption">Payments recorded in ' +
    new Date().toLocaleDateString('en-IN', { month: 'long', year: 'numeric' }) + '</div></div></section>' +
    '<h2 class="section-title">Billing activity</h2>' +
    '<div class="stat-grid">' +
    statTile_('Customers', s.total, s.oneTime + ' one-time · ' + s.cancelled + ' cancelled', 'all', 'customers') +
    statTile_('Active renewals', s.renewals, '', 'renewal', 'renewal') +
    statTile_('Pending payments', s.pendingCustomers, money(s.pendingAmount) + ' outstanding', 'pending', 'wallet', 'warn') +
    statTile_('Expiring today', s.today, '', 'expiries', 'calendar', s.today ? 'danger' : '') +
    statTile_('Next 7 days', s.week, '', 'expiries', 'clock', s.week ? 'warn' : '') +
    statTile_('Overdue', s.overdue, '', 'expiries', 'alert', s.overdue ? 'danger' : '') +
    '</div><div class="dashboard-bottom"><section>' +
    '<div class="section-row"><h2 class="section-title">Recently expired</h2>' +
    '<button class="linkbtn" id="allExpired">View expiries ' + icon_('chevron') + '</button></div>';

  if (!s.expired.length) {
    html += '<div class="card row-flex"><span class="stat-icon success-icon">' + icon_('check') +
      '</span><span class="meta-line">No expired renewals</span></div>';
  } else {
    html += '<div class="card activity-list">' + s.expired.slice(0, 3).map(function (c) {
      return '<button class="exp-row" data-name="' + esc(c.name) + '">' + customerAvatar_(c.name) +
        '<div class="grow"><p class="cust-name">' + esc(c.name) + '</p>' +
        '<div class="meta-line">' + esc(c.expire || '') +
        (multiType ? ' · ' + esc(billTypeMeta_(billTypeKey_(c)).label) : '') + '</div></div>' +
        '<div class="right badge-aside">' + expiryBadge_(c.expire_iso) + '</div></button>';
    }).join('') + '</div>';
  }
  html += '</section>';

  if (types.length) {
    html += '<section><h2 class="section-title">Bill types</h2>';
    types.forEach(function (t) {
      var ts = dashboardStats_(cs.filter(function (c) { return billTypeKey_(c) === t.id; }));
      html += '<button class="card type-card" data-type="' + esc(t.id) + '">' +
        '<div class="row-flex">' +
        '<div class="type-ico">' + icon_(t.icon) + '</div>' +
        '<div class="grow"><p class="cust-name">' + esc(t.label) + '</p>' +
        '<div class="meta-line">' + ts.total + ' customers · ' + ts.renewals + ' renewals' +
        (ts.overdue ? ' · ' + ts.overdue + ' expired' : '') + '</div></div>' +
        '<span class="row-chevron">' + icon_('chevron') + '</span></div></button>';
    });
    html += '</section>';
  }
  html += '</div></div>';

  body.innerHTML = html;

  $all('.stat[data-go]', body).forEach(function (el) {
    el.onclick = function () {
      var to = el.dataset.go;
      if (to === 'all') goCustomers_({});
      else if (to === 'renewal') goCustomers_({ scope: 'renewal' });
      else if (to === 'pending') goCustomers_({ scope: 'pending', sort: 'pending' });
      else goTab_('expiries');
    };
  });
  $all('.type-card[data-type]', body).forEach(function (el) {
    el.onclick = function () { goCustomers_({ billType: el.dataset.type }); };
  });
  $all('.exp-row[data-name]', body).forEach(function (el) {
    el.onclick = function () { go(renderCustomerDetail, { name: el.dataset.name }); };
  });
  $('#allExpired').onclick = function () { goTab_('expiries'); };
}

/* ------------------------------------------------------------ CUSTOMERS */
function renderCustomersTab(body) {
  var cs = state.data ? state.data.customers : [];
  var types = billTypesPresent_(cs);
  var chips = '';
  if (types.length > 1) {
    chips = '<div class="filter-chips" role="group" aria-label="Filter by bill type">' +
      [{ id: '', label: 'All types' }].concat(types).map(function (t) {
        var selected = (state._billType || '') === t.id;
        return '<button class="filter-chip" aria-pressed="' + selected + '" data-type="' + esc(t.id) + '">' +
          (selected ? icon_('check') : '') + '<span>' + esc(t.label) + '</span></button>';
      }).join('') + '</div>';
  }
  var scope = state._scope
    ? '<button class="filter-chip scope-chip" id="clearScope" aria-label="Clear filter: ' +
      esc(scopeLabel_(state._scope)) + '"><span>' + esc(scopeLabel_(state._scope)) + '</span>' +
      icon_('close') + '</button>'
    : '';
  body.innerHTML = '<div class="wrap">' +
    chips + scope +
    '<div class="list-toolbar"><div class="search"><span class="si">' + icon_('search') + '</span>' +
    '<input id="q" type="search" aria-label="Search customers" placeholder="Search name, user ID or GSTIN" value="' + esc(state._q || '') + '">' +
    '<button type="button" class="search-clear" aria-label="Clear search" title="Clear search" hidden>' + icon_('close') + '</button></div>' +
    '<div class="sort-row"><label class="meta-line" for="csort">Sort by</label>' +
    '<select id="csort" class="sort-sel">' +
    '<option value="default"' + (state._custSort === 'default' || !state._custSort ? ' selected' : '') + '>Default</option>' +
    '<option value="pending"' + (state._custSort === 'pending' ? ' selected' : '') + '>Pending first</option>' +
    '<option value="paid"' + (state._custSort === 'paid' ? ' selected' : '') + '>Paid first</option>' +
    '</select></div></div>' +
    '<div id="clist"></div></div>';
  var q = $('#q', body), sel = $('#csort', body);
  var clearSearch = $('.search-clear', body);
  var list = $('#clist', body);
  function updateQuery() {
    state._q = q.value;
    clearSearch.hidden = !q.value;
    fillCustomerList(list, q.value);
  }
  q.oninput = updateQuery;
  clearSearch.onclick = function () {
    q.value = '';
    updateQuery();
    q.focus();
  };
  sel.onchange = function () { state._custSort = sel.value; fillCustomerList(list, q.value); };
  $all('.filter-chip[data-type]', body).forEach(function (b) {
    b.onclick = function () {
      state._billType = b.dataset.type || '';
      renderCustomersTab(body);
      $('.filter-chip[aria-pressed="true"]', body).focus();
    };
  });
  if ($('#clearScope')) $('#clearScope').onclick = function () {
    state._scope = '';
    renderCustomersTab(body);
    $('#q', body).focus();
  };
  updateQuery();
}
function scopeLabel_(scope) {
  if (scope === 'renewal') return 'Active renewals only';
  if (scope === 'pending') return 'Pending payments only';
  if (scope === 'expired') return 'Expired only';
  return String(scope);
}
function isPaidCust_(c) {
  return !!(c.last_invoice && String(c.last_invoice.status || '').toLowerCase() === 'paid');
}
function payStamp_(c) {
  return dateStamp_(c.last_invoice && c.last_invoice.payment_date);
}
function custRank_(c, paidFirst) {
  var st = String(c.last_invoice && c.last_invoice.status || '').toLowerCase();
  if (st === 'cancelled') return 2;                          // always last
  if (st === 'paid') return paidFirst ? 0 : 1;
  return paidFirst ? 1 : 0;                                  // pending / no invoice
}
function fillCustomerList(root, query) {
  if (!state.data) {
    root.innerHTML = '<div class="empty"><div class="empty-icon">' + icon_('customers') + '</div>No customer data loaded</div>';
    return;
  }
  var q = String(query || '').trim().toLowerCase();
  var cs = state.data.customers.filter(function (c) {
    if (!q) return true;
    return (c.name + ' ' + c.userid + ' ' + c.gstin).toLowerCase().indexOf(q) >= 0;
  });
  if (state._billType) {
    cs = cs.filter(function (c) { return billTypeKey_(c) === state._billType; });
  }
  if (state._scope === 'renewal') cs = cs.filter(isActiveRenewal_);
  else if (state._scope === 'pending') cs = cs.filter(isPendingCust_);
  else if (state._scope === 'expired') cs = cs.filter(function (c) {
    var d = daysLeft(c.expire_iso);
    return d !== null && d < 0 && !isCancelled_(c);
  });
  if (state._custSort === 'pending' || state._custSort === 'paid') {
    var paidFirst = state._custSort === 'paid';
    cs = cs.slice().sort(function (a, b) {
      var ra = custRank_(a, paidFirst), rb = custRank_(b, paidFirst);
      if (ra !== rb) return ra - rb;
      // inside the PAID group: most recent payment date first
      var sa = String(a.last_invoice && a.last_invoice.status || '').toLowerCase();
      var sb = String(b.last_invoice && b.last_invoice.status || '').toLowerCase();
      if (sa === 'paid' && sb === 'paid') {
        var ta = payStamp_(a), tb = payStamp_(b);
        if (ta !== tb) return tb - ta;
      }
      return 0;                          // stable: keep default order otherwise
    });
  }
  var multiType = billTypesPresent_(state.data.customers).length > 1;
  root.innerHTML = cs.length
    ? cs.map(function (c) { return customerCard(c, { type: multiType }); }).join('')
    : '<div class="empty"><div class="empty-icon">' + icon_('search') + '</div>No customers match your search</div>';
  bindCustomerCards(root);
}

/* ------------------------------------------------------------- EXPIRIES */
function renderExpiriesTab(body) {
  if (!state.data) {
    body.innerHTML = '<div class="wrap"><div class="empty"><div class="empty-icon">' + icon_('calendar') + '</div>No expiry data loaded</div></div>';
    return;
  }
  var cs = state.data.customers.filter(function (c) { return c.expire_iso; });
  var groups = [
    ['Expired', function (d) { return d < 0; }, 'critical'],
    ['Expires today', function (d) { return d === 0; }, 'critical'],
    ['Next 7 days', function (d) { return d > 0 && d <= 7; }, 'attention'],
    ['Next 30 days', function (d) { return d > 7 && d <= 30; }, 'info'],
    ['Later', function (d) { return d > 30; }, 'neutral']
  ];
  var html = '<div class="wrap">';
  groups.forEach(function (g) {
    var list = cs.filter(function (c) { var d = daysLeft(c.expire_iso); return d !== null && g[1](d); });
    if (!list.length) return;
    list.sort(byDue_);
    html += '<h2 class="section-title expiry-heading">' + g[0] +
      badge_(list.length, g[2]) + '</h2>';
    html += list.map(function (c) {
      return '<button class="card tap" data-name="' + esc(c.name) + '"><div class="row-flex">' + customerAvatar_(c.name) +
        '<div class="grow"><p class="cust-name">' + esc(c.name) + '</p>' +
        '<div class="meta-line">' + esc(c.expire) + (c.duration ? ' · ' + esc(c.duration) : '') + '</div></div>' +
        '<div class="right badge-aside">' + expiryBadge_(c.expire_iso) + '</div><span class="row-chevron">' +
        icon_('chevron') + '</span></div></button>';
    }).join('');
  });
  if (!cs.length) html += '<div class="empty"><div class="empty-icon">' + icon_('calendar') + '</div>No scheduled renewals</div>';
  body.innerHTML = html + '</div>';
  bindCustomerCards(body);
}

/* ------------------------------------------------------ CUSTOMER DETAIL */
function deleteCustomerFromApp_(customer) {
  var name = String(customer && customer.name || '').trim();
  if (!name) return;
  var invoiceCount = (customer.invoices || []).length;
  var message = 'Move "' + name + '" to Bin?\n\n' +
    'This will remove the customer from the active app and UPCOMING BILLS, ' +
    'and move their Google Docs and archived PDFs into Gst_Bills/BIN.\n\n' +
    invoiceCount + ' invoice record(s) will be saved for restoration.\n\n' +
    'You can restore this customer later from the Bin tab. Nothing will be permanently deleted.';
  if (!confirm(message)) return;

  busy(true, 'Moving customer and files to Bin…');
  api('delete_customer', { customer: name }).then(function (result) {
    busy(false);
    toast('Moved to Bin ✓ ' + name);
    back();
    refreshData(false);
  }).catch(function (err) {
    busy(false);
    showError_('Could not move customer to Bin', err.message);
  });
}

function renderCustomerDetail(app, params) {
  var c = null;
  if (state.data) {
    c = state.data.customers.filter(function (x) { return x.name === params.name; })[0];
  }
  app.innerHTML =
    '<div class="overlay"><div class="ohdr">' +
    backButton_() + '<h2>' + esc(params.name) + '</h2></div>' +
    (c ? detailBody(c) : '<div class="wrap"><div class="empty"><div class="big">❓</div>Customer not found. Refresh data.</div></div>') +
    '</div>';
  $('#bk').onclick = back;
  if (!c) return;
  var bb = $('#billnow');
  if (bb) bb.onclick = function () { go(renderBillForm, { name: c.name }); };
  var deleteButton = $('#deleteCustomer');
  if (deleteButton) deleteButton.onclick = function () { deleteCustomerFromApp_(c); };
  $all('[data-invoice-action]', app).forEach(function (b) {
    b.onclick = function () {
      var action = b.dataset.invoiceAction;
      var invoiceNo = b.dataset.inv;
      if (action === 'pdf') {
        openPdfViewer(invoiceNo);
        return;
      }
      var inv = c.invoices.find(function (x) { return x.invoice_no === invoiceNo; });
      if (inv) go(action === 'payment' ? renderPaymentEdit : renderBillEdit, { c: c, inv: inv });
    };
  });
}
function detailBody(c) {
  var info =
    '<div class="card"><div class="row-flex">' + customerAvatar_(c.name) +
    '<div class="grow"><div class="meta-line">Plan expiry</div>' +
    '<div style="font-weight:800;font-size:17px">' + esc(c.expire || '—') + '</div>' +
    '<div class="badge-row">' + expiryBadge_(c.expire_iso) + '</div></div>' +
    '<div class="right"><div class="meta-line">Duration</div><div style="font-weight:700">' + esc(c.duration || '—') + '</div></div>' +
    '</div>' +
    '<div class="meta-line" style="margin-top:10px">' +
    [c.userid ? 'User id: <b>' + esc(c.userid) + '</b>' : '',
      c.gstin ? 'GSTIN: <b>' + esc(c.gstin) + '</b>' : ''].filter(Boolean).join(' · ') +
    '</div><div class="badge-row">' + billTypeBadge_(c) + '</div>' +
    (c.bill_file ? '<div class="small" style="margin-top:4px">Bill file: ' + esc(c.bill_file) + '</div>' : '') +
    (c.address ? '<div class="small" style="margin-top:4px;white-space:pre-line">' + esc(c.address) + '</div>' : '') +
    (c.expire_iso
      ? '<div class="btn-row"><button class="btn primary" id="billnow">' + icon_('invoice') + 'Create renewal bill</button></div>'
      : '<div class="small" style="margin-top:8px">One-time billing customer</div>') +
    '<div class="btn-row"><button class="btn danger-soft" id="deleteCustomer">' + icon_('trash') + 'Move customer to Bin</button></div>' +
    '</div>';

  var hist = '<section aria-labelledby="invoice-history-title">' +
    '<h2 class="section-title" id="invoice-history-title">Invoice history ' +
    badge_(c.invoices.length, 'neutral') + '</h2>' +
    (c.invoices.length ? c.invoices.map(invoiceCard_).join('') :
      '<div class="empty"><div class="empty-icon">' + icon_('invoice') + '</div>No invoices yet</div>') +
    '</section>';
  return '<div class="wrap">' + info + hist + '</div>';
}

function invoiceCard_(inv) {
  var number = esc(inv.invoice_no);
  var date = invoiceDateLabel_(inv.invoice_date);
  var paymentDate = invoiceDateLabel_(inv.payment_date);
  return '<article class="card inv"><details class="invoice-disclosure" name="invoice-history">' +
    '<summary class="invoice-body"><span class="invoice-header">' +
    '<span class="invoice-identity"><span class="invoice-icon">' + icon_('invoice') + '</span>' +
    '<span class="grow"><strong class="invoice-no">' + number + '</strong>' +
    (date ? '<span class="invoice-meta">' + icon_('calendar') + esc(date) + '</span>' : '') + '</span></span>' +
    '<span class="invoice-totals"><strong class="amount">' + money(inv.total) + '</strong>' +
    paymentBadge_(inv.status) + '</span>' +
    '<span class="invoice-toggle-icon">' + icon_('chevron') + '</span></span>' +
    (inv.desc ? '<span class="invoice-service">' + esc(inv.desc) + '</span>' : '') +
    (paymentDate ? '<span class="invoice-meta invoice-paid">Paid on ' + esc(paymentDate) + '</span>' : '') +
    '</summary><div class="invoice-actions" role="group" aria-label="Actions for invoice ' + number + '">' +
    '<button type="button" class="invoice-action" data-invoice-action="pdf" data-inv="' + number + '">' + icon_('invoice') + 'PDF</button>' +
    '<button type="button" class="invoice-action" data-invoice-action="payment" data-inv="' + number + '">' + icon_('wallet') + 'Payment</button>' +
    '<button type="button" class="invoice-action" data-invoice-action="edit" data-inv="' + number + '">' + icon_('edit') + 'Edit</button>' +
    '</div></details></article>';
}

/* --------------------------------------------------------------- BILLING */
/* ------------------------------------------------- payment status editor */
function renderPaymentEdit(app, params) {
  var c = params.c, inv = params.inv;
  var cur = (inv.status || 'Pending').toLowerCase() === 'paid' ? 'Paid' : 'Pending';
  // prefill: existing payment date if parseable, else today (yyyy-mm-dd)
  var preISO = '';
  if (inv.payment_date) { var d = new Date(inv.payment_date);
    if (!isNaN(d)) preISO = d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()); }
  app.innerHTML =
    '<div class="overlay"><div class="ohdr">' +
    backButton_() + '<h2>Payment · ' + esc(c.name) + '</h2></div>' +
    '<div class="wrap">' +
    '<div class="summary"><div class="line"><span>Invoice</span><b>' + esc(inv.invoice_no) + '</b></div>' +
    '<div class="line"><span>Total</span><b>' + money(inv.total) + '</b></div>' +
    '<div class="line"><span>Current status</span>' + paymentBadge_(inv.status) + '</div>' +
    (inv.payment_date ? '<div class="line"><span>Payment date</span><b>' + esc(invoiceDateLabel_(inv.payment_date)) + '</b></div>' : '') + '</div>' +
    '<div class="card"><h3 class="form-section">Payment details</h3>' +
    '<div class="field"><label for="p_status">Payment status</label><select id="p_status">' +
    '<option value="Paid"' + (cur === 'Paid' ? ' selected' : '') + '>Paid</option>' +
    '<option value="Pending"' + (cur === 'Pending' ? ' selected' : '') + '>Pending</option>' +
    '</select></div>' +
    '<div class="field" id="p_datebox"><label for="p_date">Payment date</label>' +
    '<input id="p_date" type="date" value="' + (preISO || '') + '"></div>' +
    '</div>' +
    '<button class="btn primary" id="doPay">Save payment</button>' +
    '<div style="height:20px"></div></div></div>';

  $('#bk').onclick = back;
  var syncDate = function () {
    $('#p_datebox').style.display = $('#p_status').value === 'Paid' ? 'block' : 'none';
  };
  $('#p_status').onchange = syncDate;
  syncDate();
  if (!preISO) $('#p_date').value = new Date().getFullYear() + '-' + pad2(new Date().getMonth() + 1) + '-' + pad2(new Date().getDate());

  $('#doPay').onclick = function () {
    var st = $('#p_status').value;
    var pd = $('#p_date').value;
    if (st === 'Paid' && !pd) { toast('Pick the payment date', true); return; }
    busy(true, 'Updating sheet…');
    api('update_payment', {
      customer: c.name, invoice_no: inv.invoice_no,
      payment_status: st, payment_date: pd
    }).then(function (res) {
      busy(false);
      toast('Saved ✓ ' + res.invoice_no + ' → ' + res.payment_status +
            (res.payment_date ? ' (' + res.payment_date + ')' : ''));
      back();
      refreshData(false);
    }).catch(function (e) {
      busy(false);
      showError_('Payment update failed', e.message);
    });
  };
}


function monthUnitLike_(months, sample) {
  var unit = months === 1 ? 'month' : 'months';
  if (sample === sample.toUpperCase()) return unit.toUpperCase();
  if (/^[A-Z]/.test(sample)) return 'M' + unit.slice(1);
  return unit;
}

function updateEditDescriptionDuration_(description, months) {
  var text = String(description || '');
  var monthLabel = months + (months === 1 ? ' Month' : ' Months');
  var pattern = /\b\d+(\s*)(months?)\b/i;
  if (pattern.test(text)) {
    return text.replace(pattern, function (_, spacing, unit) {
      return months + spacing + monthUnitLike_(months, unit);
    });
  }
  if (/\bPLAN\b/i.test(text)) return text.replace(/\bPLAN\b/i, monthLabel + ' PLAN');
  return text.replace(/\s+$/, '') + (text.trim() ? '\n' : '') + monthLabel + ' PLAN.';
}

function normalizeEditDescription_(description) {
  return String(description || '')
    .replace(/\r\n?/g, '\n')
    .replace(/(?:\\+r\\+n|\\+n|\/n)/gi, '\n')
    .split('\n')
    .map(function (line) { return line.replace(/[ \t]+/g, ' ').trim(); })
    .filter(Boolean)
    .join('\n');
}

/* --------------------------------------------------------- bill editor --- */
function renderBillEdit(app, params) {
  var c = params.c, inv = params.inv;
  var toISO = function (d) {
    var dt = new Date(d);
    return isNaN(dt) ? '' : dt.getFullYear() + '-' + pad2(dt.getMonth() + 1) + '-' + pad2(dt.getDate());
  };
  app.innerHTML =
    '<div class="overlay"><div class="ohdr">' +
    backButton_() + '<h2>Edit invoice · ' + esc(inv.invoice_no) + '</h2></div>' +
    '<div id="ebbody" class="wrap"><div class="empty"><span class="loading-spinner" aria-hidden="true"></span><div>Loading bill details…</div></div>' +
    '<div style="height:20px"></div></div></div>';
  $('#bk').onclick = back;

  var editBody = $('#ebbody', app);
  api('bill_edit_prefill', { customer: c.name, invoice_no: inv.invoice_no })
    .then(function (pf) {
      if (!editBody.isConnected) return;
      if (!pf || pf.ok === false) throw new Error('no prefill');
      var latestNote = pf.is_latest
        ? '<div class="card notice"><div class="meta-line">Editing the <b>latest invoice</b> updates the customer document, archived PDF and renewal expiry.</div></div>'
        : '<div class="card notice"><div class="meta-line">Editing this <b>older invoice</b> replaces its archived PDF. Use the billing period shown on the current PDF.</div></div>';
      editBody.innerHTML =
        latestNote +
        '<div class="card"><h3 class="form-section">Invoice details</h3>' +
        '<div class="field"><label for="e_inv">Invoice no (fixed)</label><input id="e_inv" value="' + esc(inv.invoice_no) + '" disabled></div>' +
        '<div class="field"><label for="e_name">Buyer name (printed on doc)</label><input id="e_name" value="' + esc(pf.name || c.name) + '"></div>' +
        '<div class="field"><label for="e_addr">Address</label><textarea id="e_addr">' + esc(pf.address || '') + '</textarea></div>' +
        '<div class="card">' +
        '<div style="font-weight:700;margin-bottom:6px">Where should the updated buyer name be saved?</div>' +
        '<label style="display:flex;align-items:flex-start;gap:8px;padding:6px 0"><input id="e_update_gst_name" type="checkbox" style="width:18px;height:18px;margin-top:2px">' +
        '<span><b>Also update GST RECORDS</b><span class="small" style="display:block">Update the Customer Name in title case for this invoice only.</span></span></label>' +
        '<label style="display:flex;align-items:flex-start;gap:8px;padding:6px 0"><input id="e_update_upcoming_name" type="checkbox" style="width:18px;height:18px;margin-top:2px">' +
        '<span><b>Also update UPCOMING BILLS</b><span class="small" style="display:block">Rename the customer in the upcoming-bill list.</span></span></label>' +
        '<div class="small">Both options are off by default. When neither is selected, the name changes only in the Google Doc and the regenerated PDF.</div>' +
        '</div>' +
        '<div class="grid2">' +
        '<div class="field"><label for="e_gstin">GSTIN / UIN (optional)</label><input id="e_gstin" value="' + esc(pf.gstin || '') + '"></div>' +
        '<div class="field"><label for="e_userid">User id</label><input id="e_userid" value="' + esc(pf.userid || '') + '"></div>' +
        '</div>' +
        '<div class="field"><label for="e_date">Invoice date (keep existing unless you want to change it)</label><input id="e_date" type="date" value="' + esc(pf.invoice_date || '') + '">' +
        '<div class="small">Loaded from ' + esc(pf.invoice_date_source || 'the existing invoice record') + '. Leave this date unchanged to preserve the original invoice date; choose another date only when you intend to change it.</div></div>' +
        '<div class="field"><label for="e_months">Duration (months)</label><select id="e_months">' +
        (function () {
          var months = [1, 3, 6, 12];
          var currentMonths = parseInt(pf.months, 10) || parseDurationText(pf.desc || pf.doc_desc || '') || 1;
          if (months.indexOf(currentMonths) < 0) months.push(currentMonths);
          months.sort(function (a, b) { return a - b; });
          return months.map(function (m) {
            return '<option value="' + m + '"' + (m === currentMonths ? ' selected' : '') + '>' + m + '</option>';
          }).join('');
        })() + '</select><div class="small">Changing the duration updates the service description and recalculates the bill period end.</div></div>' +
        '<div class="grid2">' +
        '<div class="field"><label for="e_pstart">Bill period start</label><input id="e_pstart" type="date" value="' + esc(pf.period_start || '') + '"></div>' +
        '<div class="field"><label for="e_pend">Bill period end (automatic)</label><input id="e_pend" type="date" value="' + esc(pf.period_end || '') + '" readonly></div>' +
        '</div>' +
        '<div class="field"><label for="e_desc">Service description (exact PDF text)</label>' +
        '<textarea id="e_desc">' + esc(pf.desc || '') + '</textarea></div>' +
        '<div class="field"><label for="e_amount">Amount ₹ (CGST/SGST/total recompute)</label>' +
        '<input id="e_amount" type="number" inputmode="decimal" step="0.01" min="0" value="' + esc(pf.amount || '') + '"></div>' +
        '</div>' +
        '<button class="btn primary" id="e_save">Save edits &amp; regenerate PDF</button>';

      var editMonthsField = $('#e_months');
      var editStartField = $('#e_pstart');
      var editEndField = $('#e_pend');
      var editDescriptionField = $('#e_desc');

      function recalculateEditPeriodEnd_() {
        var months = parseInt(editMonthsField.value, 10) || 1;
        var start = editStartField.value;
        if (start) editEndField.value = periodEndISO(start, months);
      }

      editMonthsField.onchange = function () {
        var months = parseInt(this.value, 10) || 1;
        editDescriptionField.value = updateEditDescriptionDuration_(editDescriptionField.value, months);
        recalculateEditPeriodEnd_();
      };
      editStartField.oninput = recalculateEditPeriodEnd_;
      editStartField.onchange = recalculateEditPeriodEnd_;
      recalculateEditPeriodEnd_();

      $('#e_save').onclick = function () {
        var body = {
          customer: c.name,
          invoice_no: inv.invoice_no,
          name: $('#e_name').value.trim(),
          update_gst_name: $('#e_update_gst_name').checked,
          update_upcoming_name: $('#e_update_upcoming_name').checked,
          address: $('#e_addr').value.trim(),
          gstin: $('#e_gstin').value.trim(),
          userid: $('#e_userid').value.trim(),
          invoice_date: $('#e_date').value,
          period_start: $('#e_pstart').value,
          period_end: $('#e_pend').value,
          desc: normalizeEditDescription_($('#e_desc').value),
          duration_months: parseInt($('#e_months').value, 10) || 1,
          amount: parseFloat($('#e_amount').value)
        };
        if (!body.address) { toast('Enter the customer address', true); return; }
        if (!(body.amount > 0)) { toast('Enter a valid amount', true); return; }
        if (!body.invoice_date) { toast('Pick the invoice date', true); return; }
        if (!body.period_start || !body.period_end) {
          toast('Bill period (start + end) is required — check the current PDF', true); return;
        }
        var cg = Math.round(body.amount * 9) / 100;
        var tot = Math.round((body.amount + cg + cg) * 100) / 100;
        if (!confirm('Edit bill ' + inv.invoice_no + ' of ' + c.name + '?\n\n' +
            'Invoice date: ' + body.invoice_date + '\n' +
            'Period: ' + body.period_start + ' → ' + body.period_end + '\n' +
            'Amount: ' + money(body.amount) + ' → total ' + money(tot) + '\n' +
            'GST RECORDS name update for this invoice: ' + (body.update_gst_name ? 'Yes' : 'No') + '\n' +
            'UPCOMING BILLS name update: ' + (body.update_upcoming_name ? 'Yes' : 'No') + '\n\n' +
            'The Google Doc and the archived PDF for THIS bill are updated.' +
            (pf.is_latest ? ' Expiry moves to the new period end.' :
              ' The doc is not touched — only this bill\'s PDF is replaced.'))) return;
        busy(true, 'Editing bill… regenerating PDF…');
        api('edit_bill', body).then(function (res) {
          busy(false);
          toast('Bill updated ✓ ' + res.invoice_no +
            (res.gst_name_updated ? ' · GST RECORDS invoice name updated' : '') +
            (res.upcoming_name_updated ? ' · UPCOMING BILLS renamed' : ''));
          back(); back();               // editor + detail screen both refresh
          refreshData(false);
        }).catch(function (e) {
          busy(false);
          showError_('Invoice edit failed', e.message);
        });
      };
    })
    .catch(function (e) {
      if (editBody.isConnected) editBody.innerHTML = inlineError_('Could not load the invoice', e.message);
    });
}

/* ------------------------------------------------------ onboarding (new) */
function onboardingDefaultDocName_(customerName) {
  var firstNamePart = String(customerName || '').trim().split(/\s+/)[0] || '';
  return firstNamePart ? firstNamePart.toUpperCase() + '_BILL' : '';
}

function onboardingDefaultDescription_(months) {
  months = parseInt(months, 10) || 1;
  return ['HIGH SPEED 100 MBPS',
    'TRULY UNLIMITED ' + months + (months === 1 ? ' MONTH' : ' MONTHS') + ' PLAN.'].join('\n');
}

function normalizeOnboardingDescription_(value) {
  return String(value || '')
    .replace(/\r\n?/g, '\n')
    .replace(/(?:\\+r\\+n|\\+n|\/n)/gi, '\n')
    .split('\n')
    .map(function (line) { return line.replace(/[ \t]+/g, ' ').trim(); })
    .filter(Boolean)
    .join('\n');
}

function renderAddCustomer(app) {
  app.innerHTML =
    '<div class="overlay"><div class="ohdr">' +
    backButton_() + '<h2>New customer</h2></div>' +
    '<div class="wrap">' +

    '<div class="summary" id="sumbox"></div>' +

    '<div class="card"><h3 class="form-section">Customer details</h3>' +
    '<div class="field"><label for="a_name">Customer name (used consistently on bill, sheet and Drive) *</label>' +
    '<input id="a_name" placeholder="e.g. Sharma Traders" autocomplete="organization" required></div>' +
    '<div class="field"><label for="a_docname">Google Doc filename *</label>' +
    '<input id="a_docname" placeholder="e.g. RITHIK_BILL" autocomplete="off" required>' +
    '<div class="small">Defaults to the first part of the customer name followed by _BILL. You can edit this filename independently.</div></div>' +
    '<div class="field"><label for="a_address">Address (printed below the name) *</label>' +
    '<textarea id="a_address" placeholder="Street, area, Pune - PIN" required></textarea></div>' +
    '<div class="grid2">' +
    '<div class="field"><label for="a_amount">Plan amount (₹) *</label>' +
    '<input id="a_amount" type="number" inputmode="decimal" step="0.01" min="0.01" placeholder="e.g. 500" required></div>' +
    '<div class="field"><label for="a_months">Duration (months) *</label><select id="a_months">' +
    [1, 3, 6, 12].map(function (m) {
      return '<option value="' + m + '"' + (m === 1 ? ' selected' : '') + '>' + m + '</option>';
    }).join('') + '</select></div>' +
    '</div>' +
    '<div class="field"><label for="a_start">Bill period starts *</label>' +
    '<input id="a_start" type="date" required></div>' +
    '<div class="field"><label for="a_desc">Plan description (each line appears in the Plan column) *</label>' +
    '<textarea id="a_desc" required data-auto="1"></textarea></div>' +
    '<div class="grid2">' +
    '<div class="field"><label for="a_gstin">Customer GSTIN / UIN (optional)</label><input id="a_gstin" placeholder="27ABCDE1234F1Z5"></div>' +
    '<div class="field"><label for="a_userid">User ID *</label><input id="a_userid" placeholder="e.g. SHARMA01" required></div>' +
    '</div>' +
    '<div class="field"><label for="a_mode">Payment mode</label><input id="a_mode" value="Online"></div>' +
    '</div>' +

    '<div class="card"><div class="meta-line"><b>Tax configuration — fixed for all customers</b><br>' +
    'State: Maharashtra (27) · Place of supply: Maharashtra · CGST: 9% · SGST: 9%. ' +
    'The business GSTIN, PAN, support contacts, bank details, stamp and terms are retained from the master invoice template.</div></div>' +

    '<div class="card notice"><div class="meta-line">The first bill uses the master invoice template. The PDF is archived in Drive before the customer and invoice are added to the billing sheets.</div></div>' +

    '<button class="btn primary" id="doAdd">Create customer &amp; first bill</button>' +
    '<div style="height:20px"></div>' +
    '</div></div>';

  $('#bk').onclick = back;
  var docNameField = $('#a_docname');
  docNameField.dataset.auto = '1';
  docNameField.oninput = function () { this.dataset.auto = '0'; };
  $('#a_name').oninput = function () {
    if (docNameField.dataset.auto === '1') {
      docNameField.value = onboardingDefaultDocName_(this.value);
    }
  };
  var todayISO = function () {
    var d = new Date();
    return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate());
  };
  $('#a_start').value = todayISO();
  var recalc = function () {
    var m = parseInt($('#a_months').value, 10) || 1;
    var amt = parseFloat($('#a_amount').value) || 0;
    var startISO = $('#a_start').value || todayISO();
    var sParts = startISO.split('-');
    var p = new Date(+sParts[0], +sParts[1] - 1, +sParts[2]);
    var endISO = periodEndISO(startISO, m);
    var eParts = endISO.split('-');
    var e = new Date(+eParts[0], +eParts[1] - 1, +eParts[2]);
    function dmy(d) { return pad2(d.getDate()) + '/' + pad2(d.getMonth() + 1) + '/' + String(d.getFullYear()).slice(2); }
    var cgst = Math.round(amt * 0.09 * 100) / 100;
    var sgst = cgst;
    var tot = Math.round((amt + cgst + sgst) * 100) / 100;
    $('#sumbox').innerHTML =
      '<div class="line"><span>Bill period</span><b>' + (amt > 0 ? dmy(p) + ' → ' + dmy(e) : '—') + '</b></div>' +
      '<div class="line"><span>Expiry</span><b>' + (amt > 0 ? dmy(e) : '—') + '</b></div>' +
      '<div class="line"><span>Plan amount</span><b>' + money(amt) + '</b></div>' +
      '<div class="line"><span>CGST / SGST (9% each)</span><b>' + money(cgst) + ' / ' + money(sgst) + '</b></div>' +
      '<div class="line summary-total"><span>Invoice total</span><b class="big">' + money(tot) + '</b></div>' +
      '<div class="line"><span>Invoice number</span><b>Automatically assigned</b></div>';
  };
  var descField = $('#a_desc');
  descField.dataset.auto = '1';
  descField.value = onboardingDefaultDescription_(1);
  descField.oninput = function () { this.dataset.auto = '0'; };
  $('#a_months').onchange = function () {
    if (descField.dataset.auto === '1') {
      descField.value = onboardingDefaultDescription_(this.value);
    }
    recalc();
  };
  ['#a_amount', '#a_start'].forEach(function (sel) {
    $(sel).oninput = recalc;
    $(sel).onchange = recalc;
  });
  recalc();

  $('#doAdd').onclick = function () {
    var nm = $('#a_name').value.trim();
    var docName = $('#a_docname').value.trim();
    var amt = parseFloat($('#a_amount').value);
    var m = parseInt($('#a_months').value, 10) || 1;
    var ad = $('#a_address').value.trim();
    var uid = $('#a_userid').value.trim();
    var ds = normalizeOnboardingDescription_($('#a_desc').value);
    var start = $('#a_start').value;
    if (!nm) { toast('Enter the customer name', true); return; }
    if (!docName) { toast('Enter a Google Doc filename', true); return; }
    if (!ad) { toast('Enter the address', true); return; }
    if (!uid) { toast('Enter the User ID', true); return; }
    if (!ds) { toast('Enter the plan description', true); return; }
    if (!(amt > 0) || !isFinite(amt)) { toast('Enter a valid plan amount', true); return; }
    if (!start) { toast('Select the bill period start date', true); return; }
    if (!confirm('Onboard ' + nm + '?\nGoogle Doc filename: ' + docName + '\n\nThe invoice date will be today. The customer name will be identical in the bill, Drive, GST RECORDS and UPCOMING BILLS.\nBasic amount: ' + money(amt) + '\nCGST 9%: ' + money(amt * 0.09) + '\nSGST 9%: ' + money(amt * 0.09) + '\nTotal: ' + money(amt + (Math.round(amt * 0.09 * 100) / 100) * 2) + '\nDuration: ' + m + ' month(s)\nMaharashtra tax configuration: fixed.')) return;

    busy(true, 'Creating customer from master template…');
    api('add_customer', {
      name: nm,
      sheet_name: nm,
      doc_name: docName,
      amount: amt,
      duration_months: m,
      period_start: start,
      description: ds,
      gstin: $('#a_gstin').value.trim(),
      userid: uid,
      address: ad,
      payment_mode: $('#a_mode').value.trim()
    }).then(function (res) {
      busy(false);
      toast('Customer created ✓ ' + res.invoice_no);
      go(renderBillSuccess, { result: res });
      refreshData(false);
    }).catch(function (e) {
      busy(false);
      showError_('Could not create the customer', e.message);
    });
  };
}

function renderBillForm(app, params) {
  var c = state.data.customers.filter(function (x) { return x.name === params.name; })[0];
  if (!c) { toast('Customer not found', true); back(); return; }

  // Read the Service Description from the customer's Google Doc BEFORE the
  // form is drawn. The field therefore opens with the doc text instead of
  // briefly showing the sheet's previous value and then changing.
  var fallbackDesc = c.last_invoice ? c.last_invoice.desc : '';
  var token = 'bill' + Date.now() + Math.random();
  app.innerHTML =
    '<div class="overlay"><div class="ohdr">' +
    backButton_() + '<h2>Renewal bill · ' + esc(c.name) + '</h2></div>' +
    '<div class="wrap"><div class="empty" id="billloading" data-token="' + token + '">' +
    '<span class="loading-spinner" aria-hidden="true"></span><div>Loading bill details…</div></div></div></div>';
  $('#bk').onclick = back;

  api('bill_prefill', { customer: c.name }).then(function (res) {
    return {
      desc: (res && res.desc) || fallbackDesc,
      userid: (res && res.userid) || c.userid || '',
      address: (res && res.address) || c.address || ''
    };
  }).catch(function () {
    return { desc: fallbackDesc, userid: c.userid || '', address: c.address || '' }; // offline / Doc read failed
  }).then(function (prefill) {
    var loading = $('#billloading');
    if (!loading || loading.dataset.token !== token) return;   // navigated away
    drawBillForm_(app, c, prefill.desc, prefill.userid, prefill.address);
  });
}

function updateRenewalDescriptionDuration_(text, months) {
  var duration = /\b\d+[ \t-]*(months?|years?)(?:[ \t]*(?:(?:and|\+)[ \t]*)?\d+[ \t-]*(?:months?|years?))?\b/i;
  var beforePlan = new RegExp(duration.source + '(?=\\s+plan\\b)', 'i');
  var match = beforePlan.exec(text) || duration.exec(text);
  if (!match) return updateEditDescriptionDuration_(text, months);

  return text.slice(0, match.index) + months + ' ' + monthUnitLike_(months, match[1]) +
    text.slice(match.index + match[0].length);
}

function drawBillForm_(app, c, defDesc, defUserId, defAddress) {
  var last = c.last_invoice;
  var defMonths = parseDurationText(c.duration) || 12;
  var defAmount = last && last.amount > 0 ? last.amount : '';
  var defMode = last && last.mode ? last.mode : 'Cash';

  // expiry / invoice-date guard state — computed BEFORE the HTML renders so
  // the override date input gets a real `min` attribute (not "undefined")
  var expParts = (c.expire_iso || '').split('-');
  var expD = expParts.length === 3 ? new Date(+expParts[0], +expParts[1] - 1, +expParts[2]) : null;
  var minISO = '';
  if (expD) {
    var m1 = new Date(expD); m1.setDate(m1.getDate() + 1);
    minISO = m1.getFullYear() + '-' + pad2(m1.getMonth() + 1) + '-' + pad2(m1.getDate());
  }
  var today0 = new Date(); today0.setHours(0, 0, 0, 0);
  var billable = expD && expD.getTime() < today0.getTime();   // expiry strictly before today

  app.innerHTML =
    '<div class="overlay"><div class="ohdr">' +
    backButton_() + '<h2>Renewal bill · ' + esc(c.name) + '</h2></div>' +
    '<div class="wrap">' +

    '<div class="summary" id="sumbox"></div>' +

    '<div class="card"><h3 class="form-section">Renewal details</h3>' +
    '<div class="grid2">' +
    '<div class="field"><label for="f_months">Duration (months)</label><select id="f_months">' +
    [1, 3, 6, 12, 13, 24].map(function (m) {
      return '<option value="' + m + '"' + (m === defMonths ? ' selected' : '') + '>' + m + '</option>';
    }).join('') + '</select></div>' +
    '<div class="field"><label for="f_amount">Amount (₹)</label><input id="f_amount" type="number" inputmode="decimal" step="0.01" min="0" value="' + esc(defAmount) + '"></div>' +
    '</div>' +
    '<div class="field"><label for="f_desc">Service description</label><textarea id="f_desc">' + esc(defDesc) + '</textarea></div>' +
    '<div class="grid2">' +
    '<div class="field"><label for="f_mode">Payment mode</label><input id="f_mode" value="' + esc(defMode) + '"></div>' +
    '<div class="field"><label for="f_userid">User id</label><input id="f_userid" value="' + esc(defUserId || c.userid || '') + '" placeholder="e.g. HINDUSTAN"></div>' +
    '</div>' +
    '<div class="field"><label for="f_address">Buyer address (printed on bill)</label>' +
    '<textarea id="f_address" placeholder="Street, area, Pune - PIN">' + esc(defAddress) + '</textarea></div>' +
    '</div>' +

    '<div class="card"><h3 class="form-section">Invoice date</h3>' +
    '<label style="display:flex;align-items:center;gap:8px;padding:4px 0"><input type="radio" name="ovmode" id="ov_off" checked style="width:18px;height:18px">' +
    '<span>Invoice date = today</span></label>' +
    '<label style="display:flex;align-items:center;gap:8px;padding:4px 0"><input type="radio" name="ovmode" id="ov_on" style="width:18px;height:18px">' +
    '<span>Bill early — override invoice date</span></label>' +
    '<div class="field" id="ov_box" style="display:none;margin-top:6px">' +
    '<label for="f_invdate">Invoice date (must be after expiry)</label>' +
    '<input type="date" id="f_invdate" min="' + minISO + '">' +
    '</div>' +
    '</div>' +

    '<div class="card notice"><div class="meta-line">The PDF is archived in Drive. The new invoice is marked Pending and the customer’s expiry moves to the new period end.</div></div>' +

    '<button class="btn primary" id="doBill">Create bill &amp; advance expiry</button>' +
    '<div style="height:20px"></div>' +
    '</div></div>';

  $('#bk').onclick = back;
  var durationField = $('#f_months');
  var descriptionField = $('#f_desc');
  $('#ov_on').onchange = $('#ov_off').onchange = function () {
    $('#ov_box').style.display = $('#ov_on').checked ? 'block' : 'none';
    recalc();
  };
  var recalc = function () {
    var m = parseInt(durationField.value, 10) || 12;
    var amt = parseFloat($('#f_amount').value) || 0;
    var endISO = minISO ? periodEndISO(minISO, m) : null;
    var cgst = Math.round(amt * 9) / 100, sgst = cgst, tot = Math.round((amt + cgst + sgst) * 100) / 100;
    $('#sumbox').innerHTML =
      '<div class="line"><span>Current expiry</span><b>' + isoToDMY(c.expire_iso) + '</b></div>' +
      '<div class="line"><span>New bill period</span><b>' + (endISO ? isoToDMY(minISO) + ' → ' + isoToDMY(endISO) : '—') + '</b></div>' +
      '<div class="line"><span>New expiry</span><b>' + (endISO ? isoToDMY(endISO) : '—') + '</b></div>' +
      '<div class="line"><span>Plan amount</span><b>' + money(amt) + '</b></div>' +
      '<div class="line"><span>CGST / SGST (9% each)</span><b>' + money(cgst) + ' / ' + money(sgst) + '</b></div>' +
      '<div class="line summary-total"><span>Invoice total</span><b class="big">' + money(tot) + '</b></div>' +
      '<div class="line"><span>Invoice no</span><b>auto (next in FY)</b></div>' +
      '<div class="line"><span>Invoice date</span><b>' + ($('#ov_on') && $('#ov_on').checked && $('#f_invdate').value ? isoToDMY($('#f_invdate').value) + ' (override)' : 'today') + '</b></div>';
  };
  durationField.onchange = function () {
    descriptionField.value = updateRenewalDescriptionDuration_(descriptionField.value, Number(durationField.value));
    recalc();
  };
  ['#f_amount', '#f_invdate'].forEach(function (s) { $(s).oninput = recalc; $(s).onchange = recalc; });
  recalc();

  $('#doBill').onclick = function () {
    var m = parseInt(durationField.value, 10) || 12;
    var amt = parseFloat($('#f_amount').value);
    if (!(amt > 0)) { toast('Enter a valid amount', true); return; }
    // invoice-date guard: normal billing only after expiry; early billing
    // requires the override radio + a date strictly after the expiry
    var invDate = '';
    if ($('#ov_on').checked) {
      invDate = $('#f_invdate').value;
      if (!invDate) { toast('Pick the override invoice date', true); return; }
      var picked = new Date(invDate + 'T00:00:00');
      if (expD && picked <= expD) {
        toast('Invoice date must be AFTER the expiry ' + isoToDMY(c.expire_iso), true); return;
      }
    } else if (!billable) {
      toast(c.name + ' is covered until ' + isoToDMY(c.expire_iso) +
        ' — billable from ' + isoToDMY(minISO) + '. To bill early, use the override.', true);
      return;
    }
    var endISO = minISO ? periodEndISO(minISO, m) : null;
    if (!confirm('Bill ' + c.name + '?\n\nInvoice: next number in FY\nInvoice date: ' + (invDate ? isoToDMY(invDate) : 'today') + '\nAmount: ' + money(amt) + ' (+9% CGST + 9% SGST)\nNew expiry: ' + (endISO ? isoToDMY(endISO) : '?') + '\n\nThis updates the Google Sheet and generates the PDF.')) return;
    // loading button: takes ~10-15s (edit + settle delays + PDF export)
    var btn = $('#doBill');
    btn.disabled = true;
    btn.innerHTML = '<span class="mini-spinner"></span>Generating bill & PDF…';
    busy(true, 'Billing… generating PDF…');
    api('bill_customer', {
      customer: c.name,
      duration_months: m,
      amount: amt,
      description: descriptionField.value.trim(),
      payment_mode: $('#f_mode').value.trim(),
      address: $('#f_address').value.trim(),
      userid: $('#f_userid').value.trim(),
      invoice_date: invDate
    }).then(function (res) {
      busy(false);
      if (res.sheet_updated === false) dismissError_();
      else toast('Billed ✓ ' + res.invoice_no);
      go(renderBillSuccess, { result: res });
      refreshData(false);
    }).catch(function (e) {
      busy(false);
      btn.disabled = false;
      btn.textContent = 'Create bill & advance expiry';
      showError_('Renewal bill failed', e.message);
    });
  };
}

function renderBillSuccess(app, params) {
  var r = params.result;
  var b64 = r.pdf_base64;
  var fname = r.pdf_name || (r.customer.replace(/\s+/g, '_') + '_' + r.invoice_no.replace(/[\\/]/g, '-') + '.pdf');
  app.innerHTML =
    '<div class="overlay"><div class="ohdr">' +
    backButton_() + '<h2>Bill generated</h2></div>' +
    '<div class="wrap">' +
    '<div class="card bill-result">' +
    '<div class="empty-icon">' + icon_('invoice') + '</div>' +
    '<div class="bill-result-number">' + esc(r.invoice_no) + '</div>' +
    '<div class="meta-line">' + esc(r.customer) + ' · ' + esc(r.invoice_date) + '</div>' +
    '<div class="bill-result-total">' + money(r.total) + '</div>' +
    '<div class="small">Basic ' + money(r.amount) + ' · CGST ' + money(r.cgst) + ' · SGST ' + money(r.sgst) + '</div>' +
    '</div>' +
    '<div class="card">' +
    '<div class="line" style="display:flex;justify-content:space-between;padding:4px 0"><span class="meta-line">New bill period</span><b>' + esc(r.period.start) + ' → ' + esc(r.period.end) + '</b></div>' +
    '<div class="line" style="display:flex;justify-content:space-between;padding:4px 0"><span class="meta-line">New expiry</span><b>' + esc(r.new_expire) + '</b></div>' +
    '<div class="line" style="display:flex;justify-content:space-between;padding:4px 0"><span class="meta-line">Duration</span><b>' + r.duration_months + ' months</b></div>' +
    '<div class="line" style="display:flex;justify-content:space-between;padding:4px 0"><span class="meta-line">Sheet update</span><b>' +
    (r.sheet_updated === false ? badge_('Update failed', 'critical', 'alert') : badge_('Updated', 'positive', 'check')) + '</b></div>' +
    (r.pdf_source ? '<div class="line" style="display:flex;justify-content:space-between;padding:4px 0"><span class="meta-line">PDF from</span><b>' +
      (String(r.pdf_source).indexOf('customer-doc') === 0 ? 'your Google Doc ✓' :
       String(r.pdf_source).indexOf('word-template') === 0 ? 'Word template ✓' : esc(r.pdf_source)) + '</b></div>' : '') +
    (r.pdf_settled === false ? '<div class="small" style="color:#b26a00;margin-top:8px">⚠ Google\'s PDF render cache was stale — the archived PDF will be replaced with the correct one within a few minutes automatically. Re-open it after ~3 min.</div>' : '') +
    (r.pdf_file ? '<div class="line" style="display:flex;justify-content:space-between;padding:4px 0"><span class="meta-line">Archived on Drive</span><b style="word-break:break-all;text-align:right">' + esc(r.pdf_file) + '</b></div>' : '') +
    '</div>' +
    (r.sheet_updated === false ? inlineError_('Sheet update failed',
      'The PDF was archived, but the sheet update did not complete. Check GST RECORDS before retrying.' +
      (r.sheet_error ? '\n\n' + r.sheet_error : '')) : '') +
    '<div class="btn-row"><button class="btn" id="viewPdf">View PDF</button>' +
    '<button class="btn" id="sharePdf">Share PDF</button></div>' +
    '<div class="btn-row"><button class="btn primary" id="savePdf">Download PDF</button></div>' +
    '<div style="height:20px"></div></div></div>';
  $('#bk').onclick = back;
  $('#viewPdf').onclick = function () { openPdfViewer(r.invoice_no, b64, fname); };
  $('#savePdf').onclick = function () {
    downloadBlob(b64ToBlob(b64), fname);
    toast('Saved to Downloads ✓');
  };
  $('#sharePdf').onclick = function () { shareBlob(b64ToBlob(b64), fname); };
}

/* ------------------------------------------------------------- PDF VIEWER */
function openPdfViewer(invoiceNo, presetB64, presetName) {
  go(function (app, p) {
    app.innerHTML =
      '<div class="overlay"><div class="ohdr">' +
      backButton_() + '<h2>' + esc(p.invoiceNo) + '</h2></div>' +
      '<div id="pdfarea"><div class="wrap"><div class="empty"><span class="loading-spinner" aria-hidden="true"></span><div>Loading PDF from Drive…</div></div></div></div>' +
      '</div>';
    $('#bk').onclick = back;
    var area = $('#pdfarea', app);

    function show(b64) {
      if (!area.isConnected) return;
      var blob = b64ToBlob(b64);
      var name = p.presetName || (p.invoiceNo.replace(/[\\/]/g, '-') + '.pdf');
      area.innerHTML =
        '<div class="pdf-zoom-toolbar" role="group" aria-label="PDF zoom controls">' +
        '<button class="pdf-zoom-btn" id="pdfZoomOut" type="button" aria-label="Zoom out" title="Zoom out">−</button>' +
        '<span class="pdf-zoom-value" id="pdfZoomValue" aria-live="polite">100%</span>' +
        '<button class="pdf-zoom-btn" id="pdfZoomIn" type="button" aria-label="Zoom in" title="Zoom in">+</button>' +
        '<button class="pdf-zoom-fit" id="pdfZoomFit" type="button">Fit width</button></div>' +
        '<div class="wrap"><div class="pdf-pages" id="pages"></div></div>' +
        '<div class="pdf-actions">' +
        '<button class="btn" id="pshare">Share PDF</button>' +
        '<button class="btn primary" id="pdown">Download PDF</button></div>';

      var zoomLevel = 1;
      var zoomBusy = false;
      var pagesContainer = $('#pages');
      var zoomOut = $('#pdfZoomOut'), zoomIn = $('#pdfZoomIn');
      var zoomValue = $('#pdfZoomValue'), zoomFit = $('#pdfZoomFit');
      function updateZoomControls_() {
        zoomValue.textContent = Math.round(zoomLevel * 100) + '%';
        zoomOut.disabled = zoomBusy || zoomLevel <= 0.75;
        zoomIn.disabled = zoomBusy || zoomLevel >= 2.5;
        zoomFit.disabled = zoomBusy || zoomLevel === 1;
      }
      function renderAtZoom_() {
        if (zoomBusy) return;
        zoomBusy = true;
        updateZoomControls_();
        renderPdfPages_(blob, pagesContainer, zoomLevel).then(function (pdfJsUsed) {
          if (!pdfJsUsed && area.isConnected) {
            // Native browser PDF viewer has its own zoom controls.
            $('.pdf-zoom-toolbar').classList.add('hidden');
          }
        }).catch(function (err) {
          if (area.isConnected) showError_('Could not render the PDF', err.message);
        }).finally(function () {
          zoomBusy = false;
          updateZoomControls_();
        });
      }
      zoomOut.onclick = function () {
        zoomLevel = Math.max(0.75, Math.round((zoomLevel - 0.25) * 100) / 100);
        renderAtZoom_();
      };
      zoomIn.onclick = function () {
        zoomLevel = Math.min(2.5, Math.round((zoomLevel + 0.25) * 100) / 100);
        renderAtZoom_();
      };
      zoomFit.onclick = function () { zoomLevel = 1; renderAtZoom_(); };
      renderAtZoom_();

      $('#pdown').onclick = function () { downloadBlob(blob, name); toast('Saved to Downloads ✓'); };
      $('#pshare').onclick = function () { shareBlob(blob, name); };
    }

    if (p.presetB64) { show(p.presetB64); return; }

    // fetch the archived PDF from Drive (bills are archived on Drive only)
    if (!state.cfg) throw new Error('not connected');
    busy(true, 'Loading PDF from Drive…');
    api('get_pdf', { invoice_no: p.invoiceNo }).then(function (res) {
      busy(false);
      p.presetName = res.pdf_name;
      show(res.pdf_base64);
    }).catch(function (e) {
      busy(false);
      if (!area.isConnected) return;
      area.innerHTML = '<div class="wrap">' + inlineError_('Could not load the PDF', e.message,
        '<button type="button" class="btn small" id="pdf-error-back">Go back</button>') + '</div>';
      $('#pdf-error-back', area).onclick = back;
    });
  }, { invoiceNo: invoiceNo, presetB64: presetB64 || null, presetName: presetName || null });
}

/** Render PDF pages onto canvases (mobile Chrome can't show PDFs in iframes).
 *  Falls back to the old iframe if pdf.js didn't load (e.g. no CDN access). */
function renderPdfPages_(blob, container, zoomFactor) {
  var zoom = Math.max(0.75, Math.min(Number(zoomFactor) || 1, 2.5));
  container.innerHTML = '<div class="pdf-render-loading"><span class="loading-spinner" aria-hidden="true"></span>' +
    '<div>Rendering high-resolution PDF…</div></div>';

  if (!window.pdfjsLib) {
    container.innerHTML = '<iframe class="pdf-frame" src="' + URL.createObjectURL(blob) + '"></iframe>';
    return Promise.resolve(false);
  }

  pdfjsLib.GlobalWorkerOptions.workerSrc =
    'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

  var ab = blob.arrayBuffer ? blob.arrayBuffer() : new Promise(function (res, rej) {
    var fr = new FileReader();
    fr.onload = function () { res(fr.result); };
    fr.onerror = rej;
    fr.readAsArrayBuffer(blob);
  });

  return ab.then(function (buf) {
    return pdfjsLib.getDocument({
      data: buf,
      useSystemFonts: true,
      isEvalSupported: false
    }).promise;
  }).then(function (pdf) {
    container.innerHTML = '';
    var pageCount = Math.min(pdf.numPages, 6);

    function renderPage_(pageNumber) {
      if (pageNumber > pageCount) return Promise.resolve(true);
      return pdf.getPage(pageNumber).then(function (page) {
        var unitViewport = page.getViewport({ scale: 1 });
        var fitScale = (container.clientWidth || 320) / unitViewport.width;
        var cssScale = Math.max(0.3, Math.min(fitScale * zoom, 4));
        var cssViewport = page.getViewport({ scale: cssScale });

        // Supersample beyond the display's physical pixel ratio. The viewer
        // keeps a high-resolution backing canvas and only scales it down for
        // display, which reduces soft text edges and remains clearer when
        // users zoom in. Clamp the factor and total pixels to protect mobile
        // devices from excessive canvas memory use.
        var pixelRatio = window.devicePixelRatio || 1;
        var outputScale = Math.max(1.5, Math.min(pixelRatio * 1.5, 4.5));
        var renderViewport = page.getViewport({ scale: cssScale * outputScale });
        var pixelCount = renderViewport.width * renderViewport.height;
        var maxPixels = 24000000;
        if (pixelCount > maxPixels) {
          outputScale = Math.max(1, outputScale * Math.sqrt(maxPixels / pixelCount));
          renderViewport = page.getViewport({ scale: cssScale * outputScale });
        }

        var canvas = document.createElement('canvas');
        canvas.className = 'pdf-canvas';
        canvas.width = Math.ceil(renderViewport.width);
        canvas.height = Math.ceil(renderViewport.height);
        canvas.style.width = Math.ceil(cssViewport.width) + 'px';
        canvas.style.height = Math.ceil(cssViewport.height) + 'px';
        canvas.style.maxWidth = 'none';
        canvas.style.flex = '0 0 auto';
        container.appendChild(canvas);

        var context = canvas.getContext('2d', { alpha: false });
        if (context) {
          context.imageSmoothingEnabled = true;
          context.imageSmoothingQuality = 'high';
        }
        return page.render({
          canvasContext: context,
          viewport: renderViewport,
          intent: 'display'
        }).promise.then(function () {
          return renderPage_(pageNumber + 1);
        });
      });
    }

    return renderPage_(1).then(function () {
      return true;
    });
  }).catch(function (error) {
    // Keep the PDF accessible even if canvas rendering fails; the browser's
    // native viewer provides its own zoom and text rendering.
    container.innerHTML = '<iframe class="pdf-frame" src="' + URL.createObjectURL(blob) + '"></iframe>';
    return false;
  });
}

/* -------------------------------------------------------------- SETTINGS */
/* ----------------------------------------------------------- recycle Bin */
function renderBinTab(body) {
  body.innerHTML = '<div class="wrap"><div class="empty"><span class="loading-spinner" aria-hidden="true"></span><div>Loading deleted customers…</div></div></div>';
  api('list_deleted').then(function (response) {
    var items = response && response.items ? response.items : [];
    if (!items.length) {
      body.innerHTML = '<div class="wrap"><div class="empty"><div class="empty-icon">' + icon_('trash') +
        '</div><strong>Bin is empty</strong><div class="meta-line">Deleted customers will appear here.</div></div></div>';
      return;
    }

    body.innerHTML = '<div class="wrap">' +
      '<div class="card"><div class="meta-line">Deleted customers are kept in <b>Gst_Bills/BIN</b>. Restore returns their Google Docs, archived PDFs and sheet records. Permanent deletion cannot be undone.</div></div>' +
      items.map(function (item) {
        var deletedAt = item.deleted_at ? new Date(item.deleted_at).toLocaleString() : 'Unknown';
        return '<div class="card">' +
          '<div class="row-flex"><div class="grow"><div class="cust-name">' + esc(item.customer) + '</div>' +
          '<div class="meta-line">Deleted ' + esc(deletedAt) + '</div></div>' +
          badge_('In Bin', 'neutral', 'trash') + '</div>' +
          '<div class="meta-line" style="margin-top:8px">' +
          (Number(item.invoice_count || 0) + ' invoice record(s)') +
          (item.expire_date ? ' · Expiry ' + esc(item.expire_date) : '') +
          (item.upcoming_rows ? ' · ' + item.upcoming_rows + ' Upcoming row(s)' : '') +
          '</div>' +
          '<div class="btn-row" style="margin-top:12px">' +
          '<button class="btn primary" data-restore-id="' + esc(item.id) + '">↩️ Restore</button>' +
          '<button class="btn" data-purge-id="' + esc(item.id) + '" style="border-color:var(--danger);color:var(--danger)">Delete permanently</button>' +
          '</div></div>';
      }).join('') + '</div>';

    $all('[data-restore-id]', body).forEach(function (button) {
      button.onclick = function () {
        var item = items.filter(function (x) { return x.id === button.dataset.restoreId; })[0];
        if (!item) return;
        if (!confirm('Restore "' + item.customer + '"?\n\nThe Google Docs and archived PDFs will return to their original Drive folders. The saved GST RECORDS and UPCOMING BILLS rows, including the expiry date, will be restored.')) return;
        busy(true, 'Restoring customer…');
        api('restore_customer', { deleted_id: item.id }).then(function (result) {
          busy(false);
          toast('Customer restored ✓ ' + result.customer);
          refreshData(false);       // refreshData re-renders the current Bin tab
        }).catch(function (err) {
          busy(false);
          showError_('Could not restore the customer', err.message);
        });
      };
    });

    $all('[data-purge-id]', body).forEach(function (button) {
      button.onclick = function () {
        var item = items.filter(function (x) { return x.id === button.dataset.purgeId; })[0];
        if (!item) return;
        var message = 'Permanently delete "' + item.customer + '"?\n\n' +
          'This permanently deletes the Google Docs, archived PDF folder, PDFs and Bin manifest for this customer from Drive.\n\n' +
          'This action cannot be undone. Continue?';
        if (!confirm(message)) return;
        busy(true, 'Deleting customer permanently…');
        api('purge_deleted_customer', { deleted_id: item.id }).then(function () {
          busy(false);
          toast('Permanently deleted ✓ ' + item.customer);
          renderBinTab(body);
        }).catch(function (err) {
          busy(false);
          showError_('Permanent deletion failed', err.message);
        });
      };
    });
  }).catch(function (err) {
    if (!body.isConnected) return;
    body.innerHTML = '<div class="wrap">' + inlineError_('Could not load the Bin', err.message,
      '<button type="button" class="btn small" id="retryBin">Retry</button>') + '</div>';
    $('#retryBin', body).onclick = function () { renderBinTab(body); };
  });
}

function renderSettings(body) {
  var cs = state.data ? state.data.customers.length : 0;
  body.innerHTML = '<div class="wrap">' +
    '<div class="card"><div class="section-title" style="margin-top:0">Connection</div>' +
    '<div class="meta-line" style="word-break:break-all">' + esc(state.cfg ? state.cfg.url.replace(/\/exec.*$/, '/…') : '—') + '</div>' +
    '<div class="btn-row">' +
    '<button class="btn" id="s_test">Test connection</button>' +
    '<button class="btn" id="s_reconf">Change</button></div></div>' +

    '<div class="card"><div class="section-title" style="margin-top:0">Master invoice template</div>' +
    '<div class="meta-line">Upload <b>MASTER_CUSTOMER_ONBOARDING_TEMPLATE.docx</b> to the same Google Drive account used by Apps Script. Open it with Google Docs and select <b>File → Save as Google Docs</b>. Then paste the new Google Doc URL or document ID below.</div>' +
    '<div class="field" style="margin-top:10px"><label for="s_template_id">Master Google Doc URL or ID</label>' +
    '<input id="s_template_id" type="text" autocomplete="off" placeholder="Paste Google Docs URL or document ID" aria-describedby="s_template_help"></div>' +
    '<div class="small" id="s_template_help">The file must be a native Google Doc, not the original .docx. The master document is copied for each new customer; it is never edited directly.</div>' +
    '<button class="btn primary" id="s_template_save">Save master template</button>' +
    '<div class="small" id="s_template_status" role="status" aria-live="polite"></div>' +
    '</div>' +

    '<div class="card"><div class="section-title" style="margin-top:0">Data</div>' +
    '<div class="meta-line">' + cs + ' customers loaded' + (state.savedAt ? ' · ' + new Date(state.savedAt).toLocaleString() : '') + '</div>' +
    '<div class="btn-row"><button class="btn" id="s_refresh">Refresh now</button></div></div>' +

    '<div class="card"><div class="section-title" style="margin-top:0">Install as app</div>' +
    '<div class="meta-line">Chrome menu (⋮) → <b>Add to Home screen</b>. It then opens fullscreen like a native app and works offline.</div>' +
    '<div class="btn-row"><button class="btn primary hidden" id="s_install">📲 Install</button></div></div>' +

    '<div class="card"><div class="section-title" style="margin-top:0">About</div>' +
    '<div class="meta-line">GST Bill Manager · new customers are created from the master invoice template, then verified before the PDF and sheet records are finalized. Existing customer billing continues to update that customer’s own Google Doc. PDF files are archived on Drive under <b>BILLS/&lt;customer&gt;</b>.</div>' +
    '</div><div style="height:20px"></div></div>';

  $('#s_test').onclick = function () {
    busy(true, 'Testing…');
    api('ping').then(function () { busy(false); toast('Server OK ✓'); })
      .catch(function (e) { busy(false); showError_('Connection test failed', e.message); });
  };
  $('#s_reconf').onclick = function () { stack = [{ fn: renderSetup }]; renderTop(); };
  $('#s_refresh').onclick = function () { refreshData(true); };
  $('#s_template_save').onclick = function () {
    var raw = $('#s_template_id').value.trim();
    if (!raw) { toast('Paste the master Google Doc URL or ID', true); return; }
    var id = raw;
    var match = raw.match(/\/document\/d\/([a-zA-Z0-9_-]+)/);
    if (match) id = match[1];
    if (!/^[a-zA-Z0-9_-]{20,}$/.test(id)) {
      toast('This does not look like a Google Docs document ID', true);
      return;
    }
    busy(true, 'Saving master template…');
    api('set_props', { props: { NEW_CUSTOMER_TEMPLATE_ID: id } })
      .then(function () {
        busy(false);
        $('#s_template_status').textContent = 'Master template saved and verified. The document is accessible and all required placeholders were found.';
        toast('Master template saved and verified ✓');
      })
      .catch(function (e) {
        busy(false);
        showError_('Could not save the template', e.message);
      });
  };
  if (state.deferredInstall) {
    $('#s_install').className = 'btn primary';
    $('#s_install').onclick = function () {
      state.deferredInstall.prompt();
      state.deferredInstall = null;
      $('#s_install').className = 'btn primary hidden';
    };
  }
}

/* ------------------------------------------------------------------ boot */
$('#error-notice-icon').innerHTML = icon_('alert');
$('#error-notice-dismiss').innerHTML = icon_('close');
$('#error-notice-dismiss').onclick = dismissError_;
$('#error-notice').onkeydown = function (event) {
  if (event.key === 'Escape') dismissError_();
};
$('#error-notice-copy').onclick = async function () {
  var feedback = $('#error-notice-copy-status');
  var title = $('#error-notice-title').textContent;
  var message = $('#error-notice-message').textContent;
  var copied = false;
  try {
    await navigator.clipboard.writeText(title + '\n' + message);
    copied = true;
  } catch (err) { /* browser clipboard unavailable */ }
  if (!$('#error-notice').hidden && $('#error-notice-message').textContent === message) {
    feedback.textContent = copied ? 'Copied to clipboard' : 'Select the message to copy it';
  }
};
window.addEventListener('beforeinstallprompt', function (e) {
  e.preventDefault();
  state.deferredInstall = e;
});
loadCfg();
loadCache();
if (!state.cfg) {
  stack = [{ fn: renderSetup }];
  renderTop();
} else {
  if (!restoreStack_()) stack = [{ fn: renderTab, params: { tab: 'today' } }];
  renderTop();
  refreshData(false);
}
// refresh data when the app comes back to the foreground
document.addEventListener('visibilitychange', function () {
  if (!document.hidden && state.cfg && state.data && Date.now() - state.savedAt > 120000) refreshData(false);
});
