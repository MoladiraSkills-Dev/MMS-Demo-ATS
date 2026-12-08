/* MMS Headcount, Attrition & House List — Frontend */

// ---------------------------------------------------------------------------
// Configuration — set your deployed Apps Script Web App URL here.
// ---------------------------------------------------------------------------
const API_URL = 'https://script.google.com/macros/s/AKfycbz6tsRm0LVWae7LjLUY9Kqe_yEqmZmR9KhomPVj-Fehak0U8Lq4JeprPnF2zfh0p7tC_A/exec';

const state = {
  token: sessionStorage.getItem('mms_token') || null,
  meta: null,
  roster: [],
  exits: [],
  attrition: null,
  houseList: null,
  clients: [],
  recruiters: [],
  admins: [],
  view: 'attrition',
  revealPII: false,
  expiryFilter: 'all',
  charts: {},
};

const $ = (sel, root) => (root || document).querySelector(sel);
const $$ = (sel, root) => Array.from((root || document).querySelectorAll(sel));

// ---------------------------------------------------------------------------
// API client — GET with ?payload= query param.
// Apps Script /exec answers POSTs with a 302 redirect; browsers convert the
// follow-up to GET and drop the body, so the JSON payload travels in the URL.
// ---------------------------------------------------------------------------
function apiUrl(body) {
  return API_URL + (API_URL.indexOf('?') === -1 ? '?' : '&') +
    'payload=' + encodeURIComponent(JSON.stringify(body));
}

async function api(action, payload) {
  const body = Object.assign({ action, token: state.token }, payload || {});
  const res = await fetch(apiUrl(body));
  const data = await res.json();
  if (data.code === 401) {
    logout();
    throw new Error('Session expired — please sign in again.');
  }
  if (!data.ok) throw new Error(data.error || 'Request failed');
  return data;
}

async function login(username, password) {
  const res = await fetch(apiUrl({ action: 'login', username, password }));
  const data = await res.json();
  if (!data.ok) throw new Error(data.error || 'Login failed');
  state.token = data.token;
  sessionStorage.setItem('mms_token', data.token);
}

function logout() {
  if (state.token) api('logout').catch(() => {});
  state.token = null;
  sessionStorage.removeItem('mms_token');
  $('#login-screen').classList.remove('hidden');
  $('#app').classList.add('hidden');
}

// ---------------------------------------------------------------------------
// Formatting helpers
// ---------------------------------------------------------------------------
const fmtDate = (iso) => {
  if (!iso) return '—';
  const s = String(iso).slice(0, 10);
  const d = new Date(s + 'T00:00:00Z');
  if (isNaN(d)) return s;
  return d.toLocaleDateString('en-ZA', { day: '2-digit', month: 'short', year: 'numeric', timeZone: 'UTC' });
};
const fmtMoney = (n) => {
  const v = parseFloat(n) || 0;
  return 'R ' + v.toLocaleString('en-ZA', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
};
const esc = (s) => String(s === null || s === undefined ? '' : s)
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const maskID = (id) => {
  if (!id) return '—';
  const s = String(id);
  if (!state.revealPII || s.length <= 4) return s.length <= 4 ? '••••' : '••••••••' + s.slice(-4);
  return s;
};
const togglePIILabel = () => (state.revealPII ? 'Hide IDs' : 'Show IDs');

function toast(msg, isErr) {
  const t = document.createElement('div');
  t.className = 'fixed bottom-4 right-4 z-[100] rounded-lg px-4 py-2 text-sm font-medium shadow-lg ' +
    (isErr ? 'bg-red-700 text-white' : 'bg-emerald-700 text-white');
  t.textContent = msg;
  document.body.appendChild(t);
  setTimeout(() => t.remove(), 3500);
}

// ---------------------------------------------------------------------------
// Table builder
// ---------------------------------------------------------------------------
function renderTable(tableEl, columns, rows, opts) {
  opts = opts || {};
  const thead = '<thead><tr>' + columns.map(c => `<th>${esc(c.label)}</th>`).join('') + '</tr></thead>';
  let body = '<tbody>';
  if (!rows.length) {
    body += `<tr><td colspan="${columns.length}" class="muted py-6 text-center">No records found.</td></tr>`;
  }
  rows.forEach((r, i) => {
    body += '<tr>' + columns.map(c => `<td>${c.render ? c.render(r, i) : esc(r[c.key])}</td>`).join('') + '</tr>';
  });
  body += '</tbody>';
  let foot = '';
  if (opts.footer) {
    foot = '<tfoot><tr>' + columns.map((c, i) =>
      `<td>${opts.footer[i] !== undefined ? opts.footer[i] : ''}</td>`).join('') + '</tr></tfoot>';
  }
  tableEl.innerHTML = thead + body + foot;
}

// ---------------------------------------------------------------------------
// View switching
// ---------------------------------------------------------------------------
function switchView(view) {
  state.view = view;
  $$('.nav-btn').forEach(b => b.classList.toggle('active', b.dataset.view === view));
  $$('.view').forEach(v => v.classList.add('hidden'));
  $('#view-' + view).classList.remove('hidden');
  if (view === 'attrition') renderAttrition();
  if (view === 'roster') renderRoster();
  if (view === 'expiring') renderExpiring();
  if (view === 'exits') renderExits();
  if (view === 'houselist') renderHouseList();
  if (view === 'settings') renderSettings();
}

// ---------------------------------------------------------------------------
// Attrition Tracker view
// ---------------------------------------------------------------------------
function renderAttrition() {
  const a = state.attrition;
  if (!a) return;

  const kpis = [
    ['Opening HC (1 Jan)', a.ytd.openingHeadcount, 'opening'],
    ['New Starts YTD', a.ytd.newStartsYTD],
    ['Exits YTD', a.ytd.exitsYTD],
    ['Headcount Now', a.ytd.headcountNow],
    ['Net Growth YTD', (a.ytd.netGrowthYTD >= 0 ? '+' : '') + a.ytd.netGrowthYTD],
    ['Attrition YTD %', a.ytd.attritionRateYTD + '%'],
    ['Exits % of Starts', a.ytd.exitsPctOfStarts + '%'],
  ];
  $('#kpi-grid').innerHTML = kpis.map(([label, val, kind], i) => `
    <div class="rounded-xl border border-slate-800 bg-slate-900 p-4">
      <div class="text-xs uppercase tracking-wide text-slate-400">${esc(label)}</div>
      <div class="mt-1 text-xl font-bold ${i === 4 && String(val).startsWith('+') ? 'text-emerald-400' : (i === 4 && val !== '0' ? 'text-red-400' : 'text-white')}">
        ${kind === 'opening'
          ? `<input id="opening-hc-input" type="number" min="0" value="${val}" class="attr-input" style="width:7rem;font-size:1.1rem;font-weight:700" />`
          : esc(val)}
      </div>
    </div>`).join('');

  // Monthly movement table with editable New Starts / Comments
  const cols = [
    { key: 'monthLabel', label: 'Month' },
    { key: 'openingHC', label: 'Opening HC' },
    { label: 'New Starts', render: (r) => `<input class="attr-input" data-month="${r.monthKey}" data-field="New_Starts" type="number" min="0" value="${r.newStarts}" />` },
    { key: 'contractEnded', label: 'Contract Ended' },
    { key: 'resignations', label: 'Resignations' },
    { key: 'dismissals', label: 'Dismissals' },
    { key: 'otherExits', label: 'Other Exits' },
    { key: 'totalExits', label: 'Total Exits' },
    { key: 'closingHC', label: 'Closing HC' },
    { key: 'netChange', label: 'Net Change' },
    { key: 'avgHC', label: 'Avg Monthly HC' },
    { key: 'attritionPct', label: 'Attrition %' },
    { key: 'resignationPct', label: 'Resignation %' },
    { key: 'leftWithin90', label: 'Left ≤90d' },
    { label: 'Comments', render: (r) => `<input class="attr-input" style="width:9rem" data-month="${r.monthKey}" data-field="Comments" type="text" value="${esc(r.comments)}" />` },
  ];
  const totals = a.totals;
  const foot = ['', a.openingHeadcount, totals.newStarts, totals.contractEnded, totals.resignations,
    totals.dismissals, totals.otherExits, totals.totalExits, a.ytd.headcountNow,
    totals.newStarts - totals.totalExits, '—', a.ytd.attritionRateYTD + '%', '—', totals.leftWithin90, 'Total 2027'];
  renderTable($('#attrition-table'), cols, a.months, { footer: foot });

  // Charts
  renderMovementChart(a);
  renderExitCategoryChart(a);
}

function renderMovementChart(a) {
  if (state.charts.movement) state.charts.movement.destroy();
  const labels = a.months.map(m => m.monthLabel);
  state.charts.movement = new Chart($('#chart-movement'), {
    type: 'bar',
    data: {
      labels,
      datasets: [
        { label: 'New Starts', data: a.months.map(m => m.newStarts), backgroundColor: '#34d399' },
        { label: 'Total Exits', data: a.months.map(m => m.totalExits), backgroundColor: '#f87171' },
      ],
    },
    options: {
      responsive: true,
      plugins: { legend: { labels: { color: '#cbd5e1' } } },
      scales: {
        x: { ticks: { color: '#94a3b8' }, grid: { color: '#1e293b' } },
        y: { ticks: { color: '#94a3b8' }, grid: { color: '#1e293b' } },
      },
    },
  });
}

function renderExitCategoryChart(a) {
  if (state.charts.exits) state.charts.exits.destroy();
  const t = a.totals;
  state.charts.exits = new Chart($('#chart-exits'), {
    type: 'doughnut',
    data: {
      labels: ['Contract Ended', 'Resignations', 'Dismissals', 'Other Exits'],
      datasets: [{
        data: [t.contractEnded, t.resignations, t.dismissals, t.otherExits],
        backgroundColor: ['#60a5fa', '#f472b6', '#f87171', '#a78bfa'],
      }],
    },
    options: {
      responsive: true,
      plugins: { legend: { position: 'right', labels: { color: '#cbd5e1' } } },
    },
  });
}

async function saveAttrition() {
  const months = state.attrition.months.map(m => {
    const inp = $(`.attr-input[data-month="${m.monthKey}"][data-field="New_Starts"]`);
    const cmt = $(`.attr-input[data-month="${m.monthKey}"][data-field="Comments"]`);
    return {
      Month_Key: m.monthKey,
      New_Starts: inp ? inp.value : m.newStarts,
      Comments: cmt ? cmt.value : m.comments,
    };
  });
  const openingInput = $('#opening-hc-input');
  const opening = openingInput ? openingInput.value : state.attrition.openingHeadcount;
  try {
    const res = await api('saveAttrition', {
      payload: { Opening_Headcount_Jan_1_2027: opening, months },
    });
    state.attrition = res;
    renderAttrition();
    toast('Attrition data saved.');
  } catch (e) { toast(e.message, true); }
}

// ---------------------------------------------------------------------------
// Active Roster view
// ---------------------------------------------------------------------------
function rosterFiltered() {
  const q = ($('#roster-search').value || '').toLowerCase();
  const client = $('#roster-filter-client').value;
  const pay = $('#roster-filter-pay').value;
  const status = $('#roster-filter-status').value;
  const am = $('#roster-filter-am').value;
  return state.roster.filter(r => {
    if (q && ![r.Full_Name, r.ID_Passport, r.Email_Address, r.Tax_Number, r.Gender, r.Race].join(' ').toLowerCase().includes(q)) return false;
    if (client && r.Client !== client) return false;
    if (pay && r.Pay_Type !== pay) return false;
    if (status && r.Status !== status) return false;
    if (am && r.Account_Manager !== am) return false;
    return true;
  });
}

function renderRoster() {
  const rows = rosterFiltered();
  const cols = [
    { key: 'Tax_Number', label: 'Tax No' },
    { key: 'Full_Name', label: 'Name' },
    { key: 'Gender', label: 'Gender' },
    { key: 'Race', label: 'Race' },
    { key: 'ID_Passport', label: 'ID / Passport', render: r => maskID(r.ID_Passport) },
    { key: 'Contact_No', label: 'Contact' },
    { key: 'Email_Address', label: 'Email' },
    { key: 'Client', label: 'Client' },
    { key: 'Position', label: 'Position' },
    { key: 'Account_Manager', label: 'Acct Mgr' },
    { key: 'Ops_Manager', label: 'Ops Mgr' },
    { key: 'Start_Date', label: 'Start', render: r => fmtDate(r.Start_Date) },
    { key: 'End_Date', label: 'End', render: r => fmtDate(r.End_Date) },
    { key: 'Pay_Type', label: 'Pay' },
    { key: 'Hourly_Rate', label: 'Rate/hr', render: r => r.Pay_Type === 'Hourly' ? fmtMoney(r.Hourly_Rate) : '—' },
    { key: 'Monthly_Salary', label: 'Monthly (ZAR)', render: r => fmtMoney(r.Monthly_Salary) },
    { key: 'Status', label: 'Status', render: r => `<span class="badge ${r.Status === 'Active' ? 'badge-green' : 'badge-slate'}">${esc(r.Status)}</span>` },
    {
      label: 'Actions', render: r => `
        <button class="row-btn" onclick="editEmployee('${r.Record_ID}')">Edit</button>
        <button class="row-btn" onclick="extendEmployee('${r.Record_ID}')">Extend</button>
        ${r.Status === 'Active' ? `<button class="row-btn row-btn-danger" onclick="terminateEmployee('${r.Record_ID}')">Log Exit</button>` : ''}
        <button class="row-btn row-btn-danger" onclick="deleteEmployee('${r.Record_ID}')">Del</button>`,
    },
  ];
  renderTable($('#roster-table'), cols, rows);
  // PII toggle button injected next to search
  let piIBtn = $('#pii-toggle');
  if (!piIBtn) {
    piIBtn = document.createElement('button');
    piIBtn.id = 'pii-toggle';
    piIBtn.className = 'rounded-lg border border-slate-700 px-3 py-2 text-sm hover:bg-slate-800';
    piIBtn.onclick = () => { state.revealPII = !state.revealPII; renderRoster(); };
    $('#roster-search').parentElement.appendChild(piIBtn);
  }
  piIBtn.textContent = togglePIILabel();
}

function fillClientSelects() {
  if (!state.meta) return;
  const opts = '<option value="">— Select —</option>' +
    state.meta.clients.map(c => `<option>${esc(c)}</option>`).join('');
  $('#emp-client').innerHTML = opts;
  $('#exit-client').innerHTML = opts;
  $('#exit-category').innerHTML = state.meta.exitCategories.map(c => `<option>${esc(c)}</option>`).join('');
  $('#exit-recruiter').innerHTML = '<option value="">— Select —</option>' +
    state.meta.recruiters.map(r => `<option>${esc(r)}</option>`).join('');
  // Filter dropdowns
  ['roster-filter-client', 'exits-filter-client'].forEach(id => {
    $('#' + id).innerHTML = '<option value="">All Clients</option>' +
      state.meta.clients.map(c => `<option>${esc(c)}</option>`).join('');
  });
  ['roster-filter-am', 'exits-filter-recruiter'].forEach(id => {
    const list = id === 'roster-filter-am' ? state.meta.accountManagers || [] : state.meta.recruiters;
    $('#' + id).innerHTML = (id === 'roster-filter-am' ? '<option value="">All Account Managers</option>' : '<option value="">All Recruiters</option>') +
      list.map(c => `<option>${esc(c)}</option>`).join('');
  });
  $('#exits-filter-category').innerHTML = '<option value="">All Categories</option>' +
    state.meta.exitCategories.map(c => `<option>${esc(c)}</option>`).join('');
}

// Salary live calculator (× 176)
function wireSalaryCalc(formId, payTypeId, hourlyId, monthlyId, hintId) {
  const form = $(formId);
  const pay = $(payTypeId, form);
  const hr = $(hourlyId, form);
  const mo = $(monthlyId, form);
  const hint = hintId ? $(hintId, form) : null;
  function update() {
    const h = parseFloat(hr.value) || 0;
    const m = parseFloat(mo.value) || 0;
    if (pay.value === 'Hourly') {
      mo.value = h > 0 ? (h * 176).toFixed(2) : '';
      if (hint) hint.textContent = h > 0 ? `Hourly × 176 hrs/month = ${fmtMoney(mo.value)} est. monthly` : '';
    } else {
      hr.value = m > 0 ? (m / 176).toFixed(2) : '';
      if (hint) hint.textContent = m > 0 ? `Monthly ÷ 176 hrs = ${fmtMoney(hr.value)}/hr equivalent` : '';
    }
  }
  [hr, mo, pay].forEach(el => el.addEventListener('input', update));
  pay.addEventListener('change', update);
}

function openEmployeeModal(record) {
  const form = $('#employee-form');
  form.reset();
  $('#employee-modal-title').textContent = record ? 'Edit Employee' : 'Add Employee';
  if (record) {
    Object.keys(record).forEach(k => {
      const el = form.elements[k];
      if (el) el.value = record[k] === null || record[k] === undefined ? '' : record[k];
    });
  }
  $('#employee-modal').classList.remove('hidden');
}

async function saveEmployee(ev) {
  ev.preventDefault();
  const form = ev.target;
  const payload = {};
  new FormData(form).forEach((v, k) => payload[k] = v);
  try {
    await api('saveEmployee', { payload });
    $('#employee-modal').classList.add('hidden');
    toast('Employee saved.');
    await refreshRoster();
  } catch (e) { toast(e.message, true); }
}

function editEmployee(id) {
  const r = state.roster.find(x => x.Record_ID === id);
  if (r) openEmployeeModal(r);
}

async function deleteEmployee(id) {
  if (!confirm('Delete this employee record?')) return;
  try {
    await api('deleteEmployee', { recordId: id });
    toast('Employee deleted.');
    await refreshRoster();
  } catch (e) { toast(e.message, true); }
}

async function extendEmployee(id) {
  const r = state.roster.find(x => x.Record_ID === id);
  const val = prompt('New contract end date (YYYY-MM-DD):', r ? String(r.End_Date).slice(0, 10) : '');
  if (!val) return;
  try {
    await api('extendContract', { payload: { Record_ID: id, End_Date: val } });
    toast('Contract extended.');
    await Promise.all([refreshRoster(), refreshExpiring()]);
  } catch (e) { toast(e.message, true); }
}

function terminateEmployee(id) {
  const r = state.roster.find(x => x.Record_ID === id);
  if (!r) return;
  openExitModal(Object.assign({}, r, { Source_Record_ID: id }));
}

async function refreshRoster() {
  const res = await api('getRoster');
  state.roster = res.rows;
  renderRoster();
  renderExpiring();
}

// ---------------------------------------------------------------------------
// Expiring Contracts view
// ---------------------------------------------------------------------------
function expiryTier(days) {
  if (days <= 0) return { label: 'Past Due', cls: 'badge-red' };
  if (days === 1) return { label: '1 Day Left', cls: 'badge-orange' };
  if (days <= 15) return { label: '15 Days Left', cls: 'badge-orange' };
  if (days <= 30) return { label: '30 Days Left', cls: 'badge-amber' };
  return { label: '60 Days Left', cls: 'badge-blue' };
}

function expiringRows() {
  const today = new Date(state.meta.today + 'T00:00:00Z').getTime();
  return state.roster
    .filter(r => r.Status === 'Active' && r.End_Date)
    .map(r => {
      const end = new Date(String(r.End_Date).slice(0, 10) + 'T00:00:00Z').getTime();
      const days = Math.floor((end - today) / 86400000);
      return { ...r, daysRemaining: days, tier: expiryTier(days) };
    })
    .filter(r => r.daysRemaining <= 60)
    .sort((a, b) => a.daysRemaining - b.daysRemaining);
}

function renderExpiring() {
  if (!state.meta) { $('#expiring-table').innerHTML = '<tbody><tr><td class="muted py-6 text-center">Loading…</td></tr></tbody>'; return; }
  const rows = expiringRows();
  const f = state.expiryFilter;
  const filtered = f === 'all' ? rows : rows.filter(r => {
    if (f === 'past') return r.daysRemaining <= 0;
    if (f === '1') return r.daysRemaining === 1;
    if (f === '15') return r.daysRemaining >= 2 && r.daysRemaining <= 15;
    if (f === '30') return r.daysRemaining >= 16 && r.daysRemaining <= 30;
    if (f === '60') return r.daysRemaining >= 31 && r.daysRemaining <= 60;
    return true;
  });

  const pills = [
    ['all', `All Expiring (≤60d) — ${rows.length}`],
    ['past', 'Past Due'], ['1', '1 Day Left'], ['15', '15 Days Left'],
    ['30', '30 Days Left'], ['60', '60 Days Left'],
  ];
  $('#expiry-pills').innerHTML = pills.map(([k, label]) =>
    `<button class="pill ${f === k ? 'active' : ''}" data-tier="${k}">${esc(label)}</button>`).join('');
  $$('#expiry-pills .pill').forEach(b => b.onclick = () => { state.expiryFilter = b.dataset.tier; renderExpiring(); });

  const cols = [
    { key: 'Full_Name', label: 'Name' },
    { key: 'Client', label: 'Client' },
    { key: 'Account_Manager', label: 'Acct Mgr' },
    { key: 'CEO_COO', label: 'CEO / COO' },
    { key: 'End_Date', label: 'End Date', render: r => fmtDate(r.End_Date) },
    { key: 'daysRemaining', label: 'Days Left', render: r => `<b>${r.daysRemaining}</b>` },
    { label: 'Tier', render: r => `<span class="badge ${r.tier.cls}">${r.tier.label}</span>` },
    {
      label: 'Actions', render: r => `
        <button class="row-btn" onclick="extendEmployee('${r.Record_ID}')">Extend</button>
        <button class="row-btn row-btn-danger" onclick="terminateEmployee('${r.Record_ID}')">Log Exit</button>`,
    },
  ];
  renderTable($('#expiring-table'), cols, filtered);
}

async function refreshExpiring() {
  const res = await api('getRoster');
  state.roster = res.rows;
  renderExpiring();
}

// ---------------------------------------------------------------------------
// Exits view
// ---------------------------------------------------------------------------
function exitsFiltered() {
  const q = ($('#exits-search').value || '').toLowerCase();
  const client = $('#exits-filter-client').value;
  const cat = $('#exits-filter-category').value;
  const rec = $('#exits-filter-recruiter').value;
  const reg = $('#exits-filter-regretted').value;
  const w90 = $('#exits-filter-90').value;
  return state.exits.filter(r => {
    if (q && ![r.Full_Name, r.Tax_Number, r.Main_Exit_Reason, r.Notes].join(' ').toLowerCase().includes(q)) return false;
    if (client && r.Client_Site !== client) return false;
    if (cat && r.Exit_Category !== cat) return false;
    if (rec && r.Recruiter !== rec) return false;
    if (reg && r.Regretted_Loss !== reg) return false;
    if (w90 && r.Left_Within_90_Days !== w90) return false;
    return true;
  });
}

function renderExits() {
  const rows = exitsFiltered();
  const cols = [
    { key: 'Full_Name', label: 'Name' },
    { key: 'Client_Site', label: 'Client' },
    { key: 'Position', label: 'Position' },
    { key: 'End_Date', label: 'Exit Date', render: r => fmtDate(r.End_Date) },
    { key: 'Days_Worked', label: 'Days Worked' },
    {
      key: 'Left_Within_90_Days', label: '≤90d', render: r =>
        `<span class="badge ${r.Left_Within_90_Days === 'Yes' ? 'badge-red' : 'badge-slate'}">${esc(r.Left_Within_90_Days)}</span>`,
    },
    { key: 'Exit_Category', label: 'Category' },
    { key: 'Exit_Bucket', label: 'Bucket' },
    { key: 'Recruiter', label: 'Recruiter' },
    {
      key: 'Regretted_Loss', label: 'Regretted', render: r =>
        `<span class="badge ${r.Regretted_Loss === 'Yes' ? 'badge-orange' : 'badge-slate'}">${esc(r.Regretted_Loss)}</span>`,
    },
    {
      key: 'Notes', label: 'Notes', render: r => {
        const n = String(r.Notes || '');
        return n.length > 60 ? `<span title="${esc(n)}">${esc(n.slice(0, 60))}…</span>` : esc(n) || '—';
      },
    },
    {
      label: '', render: r => `<button class="row-btn row-btn-danger" onclick="deleteExit('${r.Exit_ID}')">Del</button>`,
    },
  ];
  renderTable($('#exits-table'), cols, rows);
}

function openExitModal(record) {
  const form = $('#exit-form');
  form.reset();
  $('#exit-modal-title').textContent = record && record.Source_Record_ID ? 'Log Exit — ' + (record.Full_Name || '') : 'Log Standalone Exit';
  if (record) {
    // Map roster/exits fields onto form names
    const map = {
      Source_Record_ID: record.Source_Record_ID || record.Record_ID || '',
      Exit_ID: record.Exit_ID || '',
      Full_Name: record.Full_Name, Tax_Number: record.Tax_Number,
      Gender: record.Gender, Race: record.Race,
      ID_Passport: record.ID_Passport, Contact_No: record.Contact_No,
      Email_Address: record.Email_Address,
      Client_Site: record.Client_Site || record.Client || '',
      Position: record.Position, Supervisor: record.Supervisor,
      Ops_Manager: record.Ops_Manager,
      Start_Date: record.Start_Date,
      End_Date: record.End_Date || (state.meta ? state.meta.today : ''),
      Pay_Type: record.Pay_Type, Hourly_Rate: record.Hourly_Rate,
      Monthly_Salary: record.Monthly_Salary,
      Exit_Category: record.Exit_Category || '',
      Main_Exit_Reason: record.Main_Exit_Reason, Notes: record.Notes,
      Exit_Interview_Done: record.Exit_Interview_Done || 'N/A',
      Redeployment_Offered: record.Redeployment_Offered || 'N/A',
      Regretted_Loss: record.Regretted_Loss || 'N/A',
      Recruiter: record.Recruiter || '',
    };
    Object.keys(map).forEach(k => {
      const el = form.elements[k];
      if (el && map[k] !== undefined && map[k] !== null) el.value = map[k];
    });
  } else {
    form.elements.End_Date.value = state.meta ? state.meta.today : '';
  }
  $('#exit-modal').classList.remove('hidden');
}

async function saveExit(ev) {
  ev.preventDefault();
  const form = ev.target;
  const payload = {};
  new FormData(form).forEach((v, k) => payload[k] = v);
  try {
    await api('logExit', { payload });
    $('#exit-modal').classList.add('hidden');
    toast('Exit logged.');
    await Promise.all([refreshExits(), refreshRoster(), refreshAttrition(), refreshHouseList()]);
  } catch (e) { toast(e.message, true); }
}

async function deleteExit(id) {
  if (!confirm('Delete this exit record?')) return;
  try {
    await api('deleteExit', { exitId: id });
    toast('Exit deleted.');
    await Promise.all([refreshExits(), refreshAttrition(), refreshHouseList()]);
  } catch (e) { toast(e.message, true); }
}

async function refreshExits() {
  const res = await api('getExits');
  state.exits = res.rows;
  renderExits();
}

// ---------------------------------------------------------------------------
// House List view
// ---------------------------------------------------------------------------
function renderHouseList() {
  const hl = state.houseList;
  if (!hl) return;

  // Table A
  const totals = hl.clients.reduce((acc, c) => {
    ['active', 'exp60', 'exp30', 'exp15', 'exp1', 'payroll', 'exits'].forEach(k => acc[k] = (acc[k] || 0) + (c[k] || 0));
    return acc;
  }, {});
  const colsA = [
    { label: 'Client Name', render: c => `<button class="row-btn" onclick="openClientDrill('${esc(c.client)}')">${esc(c.client)}</button>` },
    { key: 'active', label: 'Active Employees' },
    { key: 'exp60', label: 'Expiring 60d' },
    { key: 'exp30', label: 'Expiring 30d' },
    { key: 'exp15', label: 'Expiring 15d' },
    { key: 'exp1', label: '1d / Past Due' },
    { key: 'payroll', label: 'Monthly Payroll (Est. ZAR)', render: c => fmtMoney(c.payroll) },
  ];
  renderTable($('#houselist-a'), colsA, hl.clients, {
    footer: ['Grand Total', totals.active, totals.exp60, totals.exp30, totals.exp15, totals.exp1, fmtMoney(totals.payroll)],
  });

  // Table B
  const colsB = [
    { label: 'Client Name', render: c => `<button class="row-btn" onclick="openClientDrill('${esc(c.client)}')">${esc(c.client)}</button>` },
    { key: 'exits', label: 'Total Exits' },
    { key: 'contractEnded', label: 'Contract Ended' },
    { key: 'resignations', label: 'Resignations' },
    { key: 'dismissals', label: 'Dismissals' },
    { key: 'otherExits', label: 'Other Exits' },
    { key: 'left90', label: 'Left Within 90 Days' },
    { key: 'attritionPct', label: 'Client Attrition %', render: c => c.attritionPct + '%' },
  ];
  renderTable($('#houselist-b'), colsB, hl.clients);
  $('#houselist-b').insertAdjacentHTML('beforebegin',
    '<p class="muted mb-2 text-xs">Attrition % = Total Exits ÷ (Active Employees + Total Exits) × 100</p>');
}

function openClientDrill(clientName) {
  $('#client-modal-title').textContent = 'Active Staff — ' + clientName;
  const staff = state.roster.filter(r => r.Client === clientName && r.Status === 'Active');
  const cols = [
    { key: 'Tax_Number', label: 'Tax No' },
    { key: 'Full_Name', label: 'Name' },
    { key: 'Position', label: 'Position' },
    { key: 'Account_Manager', label: 'Acct Mgr' },
    { key: 'End_Date', label: 'End Date', render: r => fmtDate(r.End_Date) },
    { key: 'Monthly_Salary', label: 'Monthly (ZAR)', render: r => fmtMoney(r.Monthly_Salary) },
  ];
  renderTable($('#client-staff-table'), cols, staff);
  $('#client-modal').classList.remove('hidden');
}

async function refreshHouseList() {
  const res = await api('getHouseList');
  state.houseList = res;
  if (state.view === 'houselist') renderHouseList();
}

// ---------------------------------------------------------------------------
// Settings view
// ---------------------------------------------------------------------------
function renderSettings() {
  // Clients
  renderSettingTable($('#clients-table'), state.clients, 'clients');
  // Recruiters
  renderSettingTable($('#recruiters-table'), state.recruiters, 'recruiters');
  // Admin users
  const cols = [
    { key: 'username', label: 'Username' },
    {
      key: 'active', label: 'Active', render: r =>
        `<span class="badge ${r.active ? 'badge-green' : 'badge-slate'}">${r.active ? 'Yes' : 'No'}</span>`,
    },
    { key: 'createdAt', label: 'Created', render: r => fmtDate(r.createdAt) },
    {
      label: 'Actions', render: r => `
        <button class="row-btn" onclick="resetAdminPassword('${r.id}','${esc(r.username)}')">Reset PW</button>
        <button class="row-btn" onclick="toggleAdmin('${r.id}')">${r.active ? 'Deactivate' : 'Activate'}</button>
        <button class="row-btn row-btn-danger" onclick="deleteAdmin('${r.id}')">Delete</button>`,
    },
  ];
  renderTable($('#admins-table'), cols, state.admins);
}

async function addAdmin() {
  const username = $('#new-admin-user').value.trim();
  const password = $('#new-admin-pass').value;
  if (!username || !password) { toast('Username and password required.', true); return; }
  try {
    await api('saveAdmin', { payload: { Username: username, Password: password } });
    $('#new-admin-user').value = '';
    $('#new-admin-pass').value = '';
    await refreshSettings();
    toast('Admin user added.');
  } catch (e) { toast(e.message, true); }
}

async function resetAdminPassword(id, username) {
  const password = prompt('New password for ' + username + ':');
  if (!password) return;
  try {
    await api('saveAdmin', { payload: { Admin_ID: id, Password: password } });
    toast('Password updated.');
  } catch (e) { toast(e.message, true); }
}

async function toggleAdmin(id) {
  try {
    await api('toggleAdmin', { id });
    await refreshSettings();
  } catch (e) { toast(e.message, true); }
}

async function deleteAdmin(id) {
  if (!confirm('Delete this admin user?')) return;
  try {
    await api('deleteAdmin', { id });
    await refreshSettings();
  } catch (e) { toast(e.message, true); }
}

function renderSettingTable(tableEl, rows, sheet) {
  const cols = [
    { key: 'name', label: 'Name' },
    {
      key: 'active', label: 'Active', render: r =>
        `<span class="badge ${r.active ? 'badge-green' : 'badge-slate'}">${r.active ? 'Yes' : 'No'}</span>`,
    },
    {
      label: 'Actions', render: r => `
        <button class="row-btn" onclick="toggleSetting('${sheet}','${r.id}')">${r.active ? 'Deactivate' : 'Activate'}</button>
        <button class="row-btn row-btn-danger" onclick="deleteSetting('${sheet}','${r.id}')">Delete</button>`,
    },
  ];
  renderTable(tableEl, cols, rows);
}

async function addSetting(sheet, inputId) {
  const name = $(inputId).value.trim();
  if (!name) return;
  try {
    await api(sheet === 'clients' ? 'saveClient' : 'saveRecruiter', { payload: { name } });
    $(inputId).value = '';
    await refreshSettings();
    toast('Saved.');
  } catch (e) { toast(e.message, true); }
}

async function toggleSetting(sheet, id) {
  try {
    await api('toggleSetting', { sheet, id });
    await refreshSettings();
  } catch (e) { toast(e.message, true); }
}

async function deleteSetting(sheet, id) {
  if (!confirm('Delete this entry?')) return;
  try {
    await api('deleteSetting', { sheet, id });
    await refreshSettings();
  } catch (e) { toast(e.message, true); }
}

async function refreshSettings() {
  const [c, r, a] = await Promise.all([api('listClients'), api('listRecruiters'), api('listAdmins')]);
  state.clients = c.rows;
  state.recruiters = r.rows;
  state.admins = a.rows;
  // Update meta lists
  if (state.meta) {
    state.meta.clients = state.clients.filter(x => x.active).map(x => x.name);
    state.meta.recruiters = state.recruiters.filter(x => x.active).map(x => x.name);
  }
  fillClientSelects();
  if (state.view === 'settings') renderSettings();
}

// ---------------------------------------------------------------------------
// CSV export
// ---------------------------------------------------------------------------
function downloadCSV(filename, csv) {
  const blob = new Blob(['﻿' + csv], { type: 'text/csv;charset=utf-8;' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = filename;
  a.click();
  URL.revokeObjectURL(a.href);
}

async function exportCSV(which) {
  try {
    const res = await api('exportData', { which });
    downloadCSV(res.filename, res.csv);
    toast('Export downloaded.');
  } catch (e) { toast(e.message, true); }
}

// ---------------------------------------------------------------------------
// Boot
// ---------------------------------------------------------------------------
async function boot() {
  // Event wiring
  $('#login-btn').onclick = async () => {
    const username = $('#login-username').value.trim() || 'admin';
    const pw = $('#login-password').value;
    const btn = $('#login-btn');
    $('#login-error').classList.add('hidden');
    btn.disabled = true;
    btn.textContent = 'Signing in…';
    try {
      await login(username, pw);
      btn.textContent = 'Loading data…';
      await initApp();
    } catch (e) {
      $('#login-error').textContent = e.message;
      $('#login-error').classList.remove('hidden');
      btn.disabled = false;
      btn.textContent = 'Sign In';
    }
  };
  ['#login-username', '#login-password'].forEach(sel =>
    $(sel).addEventListener('keydown', e => { if (e.key === 'Enter') $('#login-btn').click(); }));
  $('#logout-btn').onclick = logout;
  $$('.nav-btn').forEach(b => b.onclick = () => switchView(b.dataset.view));

  // Employee modal
  wireSalaryCalc('#employee-form', '#emp-paytype', '#emp-hourly', '#emp-monthly', '#emp-salary-hint');
  $('#add-employee').onclick = () => openEmployeeModal(null);
  $('#employee-form').addEventListener('submit', saveEmployee);

  // Exit modal
  wireSalaryCalc('#exit-form', '#exit-paytype', '#exit-hourly', '#exit-monthly', null);
  $('#add-exit').onclick = () => openExitModal(null);
  $('#exit-form').addEventListener('submit', saveExit);

  // Filters
  ['roster-search', 'roster-filter-client', 'roster-filter-pay', 'roster-filter-status', 'roster-filter-am']
    .forEach(id => $('#' + id).addEventListener('input', renderRoster));
  ['exits-search', 'exits-filter-client', 'exits-filter-category', 'exits-filter-recruiter', 'exits-filter-regretted', 'exits-filter-90']
    .forEach(id => $('#' + id).addEventListener('input', renderExits));

  // Attrition save
  $('#save-attrition').onclick = saveAttrition;

  // Settings
  $('#add-client').onclick = () => addSetting('clients', '#new-client');
  $('#add-recruiter').onclick = () => addSetting('recruiters', '#new-recruiter');
  $('#add-admin').onclick = addAdmin;

  // Export
  $$('.export-btn').forEach(b => b.onclick = () => exportCSV(b.dataset.export));

  // Modal close handlers
  $$('.modal-close, .modal-backdrop').forEach(el => {
    el.addEventListener('click', () => el.closest('.modal').classList.add('hidden'));
  });

  // Resume session
  if (state.token) {
    try {
      await initApp();
      return;
    } catch (e) {
      logout();
    }
  }
}

async function initApp() {
  // Show the app shell immediately — Apps Script calls can take 10-60s on cold
  // start, so don't leave the user staring at the login screen.
  $('#login-screen').classList.add('hidden');
  $('#app').classList.remove('hidden');
  switchView(state.view === 'attrition' ? 'attrition' : state.view);
  toast('Loading data…');
  try {
    const [meta] = await Promise.all([
      api('getMeta'),
      refreshRoster(),
      refreshExits(),
      refreshSettings(),
    ]);
    state.meta = meta;
    state.meta.accountManagers = Array.from(new Set(state.roster.map(r => r.Account_Manager).filter(Boolean)));
    fillClientSelects();
    const [attr, hl] = await Promise.all([api('getAttrition'), api('getHouseList')]);
    state.attrition = attr;
    state.houseList = hl;
    switchView(state.view); // re-render now that data is loaded
    toast('Ready.');
  } catch (e) {
    toast(e.message, true);
    // If auth failed, send back to login.
    if (/expired|Unauthorized/i.test(e.message)) logout();
  }
}

document.addEventListener('DOMContentLoaded', boot);
