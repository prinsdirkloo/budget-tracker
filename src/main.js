import { PublicClientApplication } from '@azure/msal-browser';
import './styles.css';

const CLIENT_ID_KEY = 'budget_tracker_client_id';
const CONNECTION_KEY = 'budget_tracker_connection';
const SETTINGS_SHEET = 'AppSettings';
const APP_MARKER = 'BUDGET_TRACKER_APP';
const HEADERS = ['Item', 'Debit/Manual', 'Amount', 'Status', 'Still to Pay', 'NOTES', 'Spent'];
const STOP_WORDS = ['uitgawes', 'inkomstes', 'current balance', 'outstanding', 'actual', 'incoming', 'expected', 'available', 'budget summary', 'total budgeted', 'paid to date', 'potential remaining'];
const currency = new Intl.NumberFormat('en-ZA', { style: 'currency', currency: 'ZAR', minimumFractionDigits: 2, maximumFractionDigits: 2 });
const root = document.querySelector('#app');
let ExcelJS = null;

function microsoftRedirectUri() {
  const base = import.meta.env.PROD ? import.meta.env.BASE_URL : '';
  return `${window.location.origin}${base}`;
}

async function excelLibrary() {
  if (!ExcelJS) ExcelJS = (await import('exceljs')).default;
  return ExcelJS;
}

const state = {
  clientId: localStorage.getItem(CLIENT_ID_KEY) || '',
  msal: null,
  account: null,
  accessToken: null,
  view: 'auth',
  mode: 'onedrive',
  folderId: null,
  folderStack: [],
  files: [],
  pendingImport: null,
  workbook: null,
  months: [],
  monthName: '',
  fileId: null,
  fileName: '',
  eTag: null,
  modal: null,
  filter: 'all',
  search: '',
  saving: false,
  error: '',
  toastTimer: 0,
};

const demoMonths = [
  {
    name: 'DEC 2026', salary: 99566.75, rental: 16650, salaryReceived: true, rentalReceived: false, salaryReceivedAt: new Date(Date.now() - 86400000).toISOString(), rentalReceivedAt: '', currentBalance: 42500, balanceDate: new Date().toISOString(),
    rows: [
      { name: 'Home loan', type: 'Debit', amount: 18847.19, status: 'Paid', spent: 18847.19, notes: '' },
      { name: 'Vehicle finance', type: 'Debit', amount: 6672.95, status: 'Not Paid', spent: 0, notes: '' },
      { name: 'Medical aid', type: 'Debit', amount: 8747.14, status: 'Partial', spent: 4200, notes: 'Waiting for updated statement' },
      { name: 'Prepaid electricity', type: 'Manual', amount: 4500, status: 'Not Paid', spent: 0, notes: '' },
      { name: 'School activities', type: 'Manual', amount: 1620, status: 'Paid', spent: 1620, notes: 'Term activities' },
      { name: 'Water account', type: 'Manual', amount: 1693.57, status: 'Not Paid', spent: 0, notes: 'Final amount TBC' },
    ],
  },
];

function escapeHtml(value = '') {
  return String(value).replace(/[&<>"']/g, (char) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[char]);
}

function money(value) { return currency.format(Number(value) || 0); }
function num(value) { const result = Number(value); return Number.isFinite(result) ? result : 0; }
function currentMonth() { return state.months.find((month) => month.name === state.monthName) || state.months[0]; }
function monthIncome(month) { return num(month?.salary) + num(month?.rental); }
function monthSummary(month) {
  const rows = month?.rows || [];
  const budgeted = rows.reduce((total, row) => total + num(row.amount), 0);
  const paid = rows.reduce((total, row) => total + num(row.spent), 0);
  const outstanding = rows.reduce((total, row) => total + Math.max(0, num(row.amount) - num(row.spent)), 0);
  const income = monthIncome(month);
  const currentBalance = month?.currentBalance == null || month.currentBalance === '' ? null : num(month.currentBalance);
  const balanceDate = month?.balanceDate ? new Date(month.balanceDate).getTime() : NaN;
  const salaryReceivedAt = month?.salaryReceivedAt ? new Date(month.salaryReceivedAt).getTime() : NaN;
  const rentalReceivedAt = month?.rentalReceivedAt ? new Date(month.rentalReceivedAt).getTime() : NaN;
  const receivedSinceBalance = Number.isFinite(balanceDate)
    ? (Number.isFinite(salaryReceivedAt) && salaryReceivedAt > balanceDate ? num(month.salary) : 0)
      + (Number.isFinite(rentalReceivedAt) && rentalReceivedAt > balanceDate ? num(month.rental) : 0)
    : 0;
  const afterBills = currentBalance == null ? null : currentBalance + receivedSinceBalance - outstanding;
  return { budgeted, paid, outstanding, income, remaining: income - budgeted, receivedSinceBalance, currentBalance, afterBills, percent: budgeted ? Math.min(100, Math.round((paid / budgeted) * 100)) : 0 };
}

function moneyOrDash(value) { return value == null ? '—' : money(value); }

function balanceDateLabel(value) {
  if (!value) return 'Enter your balance from your bank app';
  const date = new Date(value);
  return Number.isNaN(date.getTime()) ? 'Balance date unavailable' : `As of ${new Intl.DateTimeFormat('en-ZA', { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' }).format(date)}`;
}

function parseMonthName(name) {
  const match = String(name).match(/(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z\s_-]*(20\d{2})/i);
  if (!match) return null;
  const months = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];
  const month = months.indexOf(match[1].toUpperCase());
  return month < 0 ? null : { year: Number(match[2]), month };
}

function displayMonth(name) {
  const parsed = parseMonthName(name);
  if (!parsed) return name;
  return new Intl.DateTimeFormat('en-ZA', { month: 'long', year: 'numeric' }).format(new Date(parsed.year, parsed.month, 1));
}

function sortMonths(months) {
  return [...months].sort((a, b) => {
    const left = parseMonthName(a.name);
    const right = parseMonthName(b.name);
    if (left && right) return left.year - right.year || left.month - right.month || a.name.localeCompare(b.name);
    if (left) return -1;
    if (right) return 1;
    return a.name.localeCompare(b.name);
  });
}

function expectedIncomeDates(name) {
  const parsed = parseMonthName(name);
  if (!parsed) return { salary: 'around the 25th of the prior month', rental: 'around the 2nd of this month' };
  const salaryDate = new Date(parsed.year, parsed.month - 1, 25);
  const rentalDate = new Date(parsed.year, parsed.month, 2);
  const format = new Intl.DateTimeFormat('en-ZA', { day: 'numeric', month: 'short' });
  return { salary: `around ${format.format(salaryDate)}`, rental: `around ${format.format(rentalDate)}` };
}

function nextMonthName(name) {
  const parsed = parseMonthName(name);
  if (!parsed) return 'JAN 2027';
  const date = new Date(parsed.year, parsed.month + 1, 1);
  return `${new Intl.DateTimeFormat('en', { month: 'short' }).format(date).toUpperCase()} ${date.getFullYear()}`;
}

function newMonthNameFrom(name) {
  const label = nextMonthName(name);
  const existing = new Set(state.months.map((month) => month.name.toUpperCase()));
  if (!existing.has(label.toUpperCase())) return label;
  let suffix = 2;
  while (existing.has(`${label} (${suffix})`.toUpperCase())) suffix += 1;
  return `${label} (${suffix})`;
}

function amountOf(cell) {
  const value = cell?.value;
  if (value && typeof value === 'object') return num(value.result ?? value.text ?? 0);
  return num(value);
}

function textOf(cell) {
  const value = cell?.value;
  if (value && typeof value === 'object') {
    if (value.richText) return value.richText.map((piece) => piece.text).join('').trim();
    if (value.text) return String(value.text).trim();
    if (value.result != null) return String(value.result).trim();
    return '';
  }
  return value == null ? '' : String(value).trim();
}

function reconcileStatus(rawStatus, amount, spent) {
  const raw = String(rawStatus || '').toLowerCase();
  if (num(spent) > 0 && num(amount) > 0 && num(spent) >= num(amount)) return 'Paid';
  if (num(spent) > 0) return 'Partial';
  if (raw.includes('paid') && !raw.includes('not')) return 'Paid';
  return 'Not Paid';
}

function readIncomeFromLegacy(sheet) {
  for (let rowIndex = 1; rowIndex <= sheet.rowCount; rowIndex += 1) {
    const label = textOf(sheet.getRow(rowIndex).getCell(1)).toLowerCase();
    if (!label.includes('inkomstes') && !label.includes('income')) continue;
    const cellValue = sheet.getRow(rowIndex).getCell(3).value;
    const formula = cellValue && typeof cellValue === 'object' ? String(cellValue.formula || '') : '';
    const simpleSplit = formula.match(/^\s*=?\s*(-?\d+(?:\.\d+)?)\s*\+\s*(-?\d+(?:\.\d+)?)\s*$/);
    if (simpleSplit) return { salary: Number(simpleSplit[1]), rental: Number(simpleSplit[2]), needsReview: false };
    const cached = cellValue && typeof cellValue === 'object' ? cellValue.result : cellValue;
    return { salary: num(cached), rental: 0, needsReview: true };
  }
  return { salary: 0, rental: 0, needsReview: true };
}

function readLegacyMonth(sheet) {
  const expected = HEADERS.map((header) => header.toLowerCase());
  let headerRow = 0;
  for (let r = 1; r <= Math.min(sheet.rowCount, 12); r += 1) {
    const values = sheet.getRow(r).values.slice(1, 8).map((value) => String(value ?? '').trim().toLowerCase());
    if (values[0] === expected[0] && values[1] === expected[1] && values[2] === expected[2]) {
      headerRow = r;
      break;
    }
  }
  if (!headerRow) return null;
  const rows = [];
  for (let r = headerRow + 1; r <= sheet.rowCount; r += 1) {
    const values = sheet.getRow(r);
    const name = textOf(values.getCell(1));
    if (!name) continue;
    const lower = name.toLowerCase();
    if (STOP_WORDS.some((word) => lower.includes(word))) break;
    const amount = amountOf(values.getCell(3));
    const statusValue = textOf(values.getCell(4)) || 'Not Paid';
    let spent = amountOf(values.getCell(7));
    let status = statusValue.toLowerCase() === 'partial' ? 'Partial' : statusValue;
    // Older budget tabs often contain Paid statuses but have never populated Spent.
    if (statusValue.toLowerCase().includes('paid') && !statusValue.toLowerCase().includes('not') && spent === 0) spent = amount;
    status = reconcileStatus(status, amount, spent);
    rows.push({ name, type: textOf(values.getCell(2)) || 'Manual', amount, status, spent, notes: textOf(values.getCell(6)) });
  }
  const income = readIncomeFromLegacy(sheet);
  return { name: sheet.name, salary: income.salary, rental: income.rental, salaryReceived: false, rentalReceived: false, salaryReceivedAt: '', rentalReceivedAt: '', currentBalance: null, balanceDate: '', incomeNeedsReview: income.needsReview, rows };
}

async function readWorkbook(buffer) {
  const Excel = await excelLibrary();
  const workbook = new Excel.Workbook();
  await workbook.xlsx.load(buffer);
  const marker = workbook.getWorksheet(SETTINGS_SHEET)?.getCell('A1').value;
  if (marker === APP_MARKER) {
    const months = [];
    workbook.worksheets.forEach((sheet) => {
      if (sheet.name === SETTINGS_SHEET) return;
      const rows = [];
      for (let r = 2; r <= sheet.rowCount; r += 1) {
        const name = textOf(sheet.getRow(r).getCell(1));
        if (!name) continue;
        const lower = name.toLowerCase();
        if (STOP_WORDS.some((word) => lower.includes(word))) break;
        const amount = amountOf(sheet.getRow(r).getCell(3));
        const paidValue = textOf(sheet.getRow(r).getCell(4));
        let spent = amountOf(sheet.getRow(r).getCell(7));
        let status = paidValue.toLowerCase() === 'partial' ? 'Partial' : paidValue;
        if (paidValue.toLowerCase().includes('paid') && !paidValue.toLowerCase().includes('not') && spent === 0) spent = amount;
        status = reconcileStatus(status, amount, spent);
        rows.push({ name, type: textOf(sheet.getRow(r).getCell(2)) || 'Manual', amount, status, spent, notes: textOf(sheet.getRow(r).getCell(6)) });
      }
      const rawBalance = sheet.getCell('J6').value;
      months.push({
        name: sheet.name, rows, salary: amountOf(sheet.getCell('J2')), rental: amountOf(sheet.getCell('J3')),
        currentBalance: rawBalance == null || rawBalance === '' ? null : amountOf(sheet.getCell('J6')),
        balanceDate: textOf(sheet.getCell('J7')),
        salaryReceived: textOf(sheet.getCell('J8')).toLowerCase() === 'received',
        rentalReceived: textOf(sheet.getCell('J9')).toLowerCase() === 'received',
        salaryReceivedAt: textOf(sheet.getCell('J10')),
        rentalReceivedAt: textOf(sheet.getCell('J11')),
        incomeNeedsReview: false,
      });
    });
    return { workbook, months: sortMonths(months), appReady: true };
  }

  const months = workbook.worksheets.map(readLegacyMonth).filter((month) => month && parseMonthName(month.name));
  if (!months.length) throw new Error('I could not find month tabs with the expected Item, Debit/Manual and Amount columns. Choose a compatible budget workbook.');
  return { workbook: null, months: sortMonths(months), appReady: false };
}

function styledCell(cell, options = {}) {
  cell.font = { name: 'Aptos', size: 10, color: { argb: 'FF25271D' }, ...options.font };
  if (options.fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: options.fill } };
  if (options.alignment) cell.alignment = options.alignment;
  if (options.border) cell.border = options.border;
}

function addMonthSheet(workbook, month) {
  const sheetName = month.name.slice(0, 31);
  const sheet = workbook.addWorksheet(sheetName);
  sheet.views = [{ state: 'frozen', ySplit: 1 }];
  sheet.columns = [
    { width: 36 }, { width: 15 }, { width: 14 }, { width: 13 }, { width: 15 }, { width: 37 }, { width: 14 },
    { width: 3 }, { width: 20 }, { width: 17 }, { width: 29 },
  ];
  HEADERS.forEach((title, index) => {
    const cell = sheet.getCell(1, index + 1);
    cell.value = title;
    styledCell(cell, { fill: 'FF23251A', font: { bold: true, color: { argb: 'FF8B8C7C' }, size: 9 }, alignment: { vertical: 'middle' } });
  });
  sheet.getRow(1).height = 32;

  month.rows.forEach((row, index) => {
    const rowNumber = index + 2;
    const outstanding = Math.max(0, num(row.amount) - num(row.spent));
    const values = [row.name, row.type, num(row.amount), row.status, { formula: `MAX(0,C${rowNumber}-G${rowNumber})`, result: outstanding }, row.notes || '', num(row.spent)];
    values.forEach((value, columnIndex) => {
      const cell = sheet.getCell(rowNumber, columnIndex + 1);
      cell.value = value;
      styledCell(cell, { fill: index % 2 ? 'FFF7F8F1' : 'FFFFFFFF', font: { color: { argb: 'FF25271D' } }, alignment: { vertical: 'middle', wrapText: columnIndex === 5 } });
      if ([2, 4, 6].includes(columnIndex)) cell.numFmt = 'R #,##0.00;[Red]-R #,##0.00';
    });
    sheet.getRow(rowNumber).height = 24;
  });

  [['Income', ''], ['Salary', num(month.salary)], ['Rental income', num(month.rental)], ['Total income', { formula: 'SUM(J2:J3)' }]].forEach((row, index) => {
    const rowNumber = index + 1;
    sheet.getCell(rowNumber, 9).value = row[0];
    sheet.getCell(rowNumber, 10).value = row[1];
    styledCell(sheet.getCell(rowNumber, 9), { fill: index === 0 ? 'FFD7FF00' : 'FFF0F2E7', font: { bold: true, color: { argb: 'FF25271D' } } });
    styledCell(sheet.getCell(rowNumber, 10), { fill: index === 0 ? 'FFD7FF00' : 'FFF0F2E7', font: { bold: index === 3, color: { argb: 'FF25271D' } } });
    if (index > 0) sheet.getCell(rowNumber, 10).numFmt = 'R #,##0.00;[Red]-R #,##0.00';
  });
  sheet.getCell('K2').value = 'Around 25th of prior month';
  sheet.getCell('K3').value = 'Around 2nd of budget month';
  ['K2', 'K3'].forEach((address) => styledCell(sheet.getCell(address), { fill: 'FFF0F2E7', font: { color: { argb: 'FF6C6E5F' }, italic: true, size: 9 } }));

  const balanceRows = [
    ['Current bank balance', month.currentBalance == null ? '' : num(month.currentBalance)],
    ['Balance as of', month.balanceDate || ''],
    ['Salary received', month.salaryReceived ? 'Received' : 'Expected'],
    ['Rental received', month.rentalReceived ? 'Received' : 'Expected'],
    ['Salary received at', month.salaryReceivedAt || ''],
    ['Rental received at', month.rentalReceivedAt || ''],
  ];
  balanceRows.forEach(([label, value], index) => {
    const rowNumber = index + 6;
    sheet.getCell(rowNumber, 9).value = label;
    sheet.getCell(rowNumber, 10).value = value;
    styledCell(sheet.getCell(rowNumber, 9), { fill: 'FFF0F2E7', font: { bold: true, color: { argb: 'FF25271D' } } });
    styledCell(sheet.getCell(rowNumber, 10), { fill: 'FFF7F8F1', font: { color: { argb: 'FF25271D' } } });
    if (index === 0) sheet.getCell(rowNumber, 10).numFmt = 'R #,##0.00;[Red]-R #,##0.00';
  });

  const summaryRow = Math.max(5, month.rows.length + 4);
  const lastPaymentRow = Math.max(2, month.rows.length + 1);
  const summary = [
    ['Budget summary', null],
    ['Total budgeted', { formula: `SUM(C2:C${lastPaymentRow})` }],
    ['Paid to date', { formula: `SUM(G2:G${lastPaymentRow})` }],
    ['Still to pay', { formula: `SUM(E2:E${lastPaymentRow})` }],
    ['Potential left', { formula: `J4-C${summaryRow + 1}` }],
  ];
  summary.forEach(([label, value], index) => {
    const rowNumber = summaryRow + index;
    sheet.getCell(rowNumber, 1).value = label;
    sheet.getCell(rowNumber, 3).value = value;
    styledCell(sheet.getCell(rowNumber, 1), { fill: index === 0 ? 'FF23251A' : 'FFF0F2E7', font: { bold: true, color: { argb: index === 0 ? 'FFD7FF00' : 'FF25271D' } } });
    styledCell(sheet.getCell(rowNumber, 3), { fill: 'FFF0F2E7', font: { bold: true, color: { argb: 'FF25271D' } } });
    if (index > 0) sheet.getCell(rowNumber, 3).numFmt = 'R #,##0.00;[Red]-R #,##0.00';
  });
  return sheet;
}

async function buildWorkbook(months) {
  const Excel = await excelLibrary();
  const workbook = new Excel.Workbook();
  workbook.creator = 'Budget Tracker';
  workbook.subject = 'Monthly household budget';
  workbook.properties.date1904 = false;
  workbook.calcProperties.fullCalcOnLoad = true;
  const settings = workbook.addWorksheet(SETTINGS_SHEET, { state: 'veryHidden' });
  settings.getCell('A1').value = APP_MARKER;
  settings.getCell('A2').value = 1;
  sortMonths(months).forEach((month) => addMonthSheet(workbook, month));
  return workbook;
}

function demoState() {
  state.mode = 'demo';
  state.months = JSON.parse(localStorage.getItem('budget_tracker_demo') || 'null') || structuredClone(demoMonths);
  state.monthName = state.months.at(-1)?.name || 'DEC 2026';
  state.fileId = null;
  state.fileName = 'Sample budget';
  state.view = 'app';
  state.error = '';
  render();
}

function authView() {
  root.innerHTML = `
    <main class="auth-shell">
      <section class="auth-card" aria-labelledby="auth-title">
        <div class="auth-brand"><span class="brand-mark">B</span><span>Budget, in view.</span></div>
        <div class="eyebrow">Your monthly plan</div>
        <h1 id="auth-title">A clearer month starts here.</h1>
        <p>Sign in with your personal Microsoft account to open and update your budget workbook in OneDrive. Your workbook stays in your account.</p>
        <label class="field-label" for="clientId">Microsoft app client ID</label>
        <input class="field-control" id="clientId" autocomplete="off" spellcheck="false" placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx" value="${escapeHtml(state.clientId)}" />
        <div class="auth-buttons">
          <button class="action-button primary" data-action="signin">Continue with Microsoft</button>
          <button class="action-button secondary" data-action="demo">Explore a sample budget</button>
        </div>
        <div class="auth-privacy">Personal Microsoft account · Secure sign-in with PKCE · No password stored in this app<br>OneDrive file access is requested only after you choose to connect.</div>
        ${state.error ? `<div class="inline-error" role="alert">${escapeHtml(state.error)}</div>` : ''}
      </section>
    </main>`;
}

function filePickerView() {
  const folder = state.folderStack.at(-1);
  root.innerHTML = `
    <main class="screen-center"><section class="center-card">
      <div class="eyebrow">OneDrive connection</div><h1>Choose your budget workbook</h1>
      <p class="sheet-caption">Select your current spreadsheet. The app will create a separate, app-ready copy so your original remains unchanged.</p>
      <button class="quiet-button" data-action="folder-back" ${state.folderStack.length ? '' : 'disabled'}>← Back to OneDrive</button>
      <div class="file-list" aria-live="polite">
        ${state.files.length ? state.files.map((file) => `<button class="file-row" data-action="select-file" data-id="${escapeHtml(file.id)}" data-name="${escapeHtml(file.name)}" data-kind="${file.folder ? 'folder' : 'file'}"><span class="file-icon">${file.folder ? '▰' : '▤'}</span><span class="file-name">${escapeHtml(file.name)}</span><span class="file-size">${file.folder ? 'Folder' : formatBytes(file.size)}</span></button>`).join('') : '<div class="empty-state">No Excel files or folders in this location.</div>'}
      </div>
      ${state.error ? `<div class="inline-error" role="alert">${escapeHtml(state.error)}</div>` : ''}
      <div class="sheet-actions"><button class="action-button" data-action="signout">Sign out</button><button class="action-button primary" data-action="back-auth">Cancel</button></div>
    </section></main>`;
}

function migrateView() {
  const months = state.pendingImport?.months || [];
  const entries = months.reduce((sum, month) => sum + month.rows.length, 0);
  const needsReview = months.filter((month) => month.incomeNeedsReview).length;
  root.innerHTML = `
    <main class="screen-center"><section class="center-card">
      <div class="eyebrow">Safe workbook setup</div><h1>Make an app-ready copy?</h1>
      <p class="sheet-caption">The original file will stay as it is. I found <strong>${months.length} month tabs</strong> and <strong>${entries} payment rows</strong>. The new workbook keeps the familiar payment columns, adds editable salary and rental income, and includes formulas for amounts still to pay.</p>
      <div class="demo-banner"><span><strong>Income check</strong> ${needsReview ? `${needsReview} tab(s) need an income split review after import.` : 'Income amounts were read as salary + rental.'}</span></div>
      <p class="sheet-caption">Paid rows with a blank Spent amount will be treated as paid in full. Notes and manual/debit labels will be carried over.</p>
      ${state.error ? `<div class="inline-error" role="alert">${escapeHtml(state.error)}</div>` : ''}
      <div class="sheet-actions"><button class="action-button" data-action="back-picker">Choose another</button><button class="action-button primary" data-action="create-copy" ${state.saving ? 'disabled' : ''}>${state.saving ? 'Creating copy…' : 'Create OneDrive copy'}</button></div>
    </section></main>`;
}

function paymentCard(row, index) {
  const status = row.status === 'Paid' ? 'Paid' : row.status === 'Partial' ? 'Partial' : 'Not paid';
  const cardState = row.status === 'Paid' ? 'is-paid' : row.status === 'Partial' ? 'is-partial' : '';
  const toggleState = row.status === 'Paid' ? 'on' : row.status === 'Partial' ? 'partial' : '';
  const remaining = Math.max(0, num(row.amount) - num(row.spent));
  return `<article class="payment-card ${cardState}">
    <div class="payment-main" role="button" tabindex="0" data-action="edit-payment" data-index="${index}" aria-label="Edit ${escapeHtml(row.name)}">
      <div class="payment-name">${escapeHtml(row.name)}</div>
      <div class="payment-meta">
        <span class="type-pill ${row.type === 'Debit' ? 'debit' : 'manual'}">${escapeHtml(row.type === 'Debit' ? 'Auto debit' : 'Manual')}</span>
        <span class="status-pill">${status}</span>
        ${row.notes ? `<span class="payment-note" title="${escapeHtml(row.notes)}">${escapeHtml(row.notes)}</span>` : '<span class="notes-marker">＋ add note</span>'}
      </div>
    </div>
    <div class="payment-money">
      <div class="payment-amounts"><div class="payment-budget">${money(row.amount)}</div><div class="payment-progress">${row.status === 'Paid' ? 'paid in full' : row.status === 'Partial' ? `${money(row.spent)} paid · ${money(remaining)} left` : 'budgeted'}</div></div>
      <button class="paid-toggle ${toggleState}" data-action="toggle-paid" data-index="${index}" aria-label="${row.status === 'Paid' ? 'Mark unpaid' : 'Mark paid'}">${row.status === 'Paid' ? '✓' : row.status === 'Partial' ? '½' : '✓'}</button>
    </div>
  </article>`;
}

function appView() {
  const month = currentMonth();
  if (!month) { root.innerHTML = '<main class="screen-center"><section class="center-card"><h1>No month selected</h1></section></main>'; return; }
  const summary = monthSummary(month);
  const dates = expectedIncomeDates(month.name);
  const filtered = month.rows.map((row, index) => ({ row, index })).filter(({ row }) => {
    const matchesFilter = state.filter === 'all' || (state.filter === 'open' && row.status !== 'Paid') || (state.filter === 'paid' && row.status === 'Paid');
    const matchesSearch = !state.search || `${row.name} ${row.type} ${row.notes}`.toLowerCase().includes(state.search.toLowerCase());
    return matchesFilter && matchesSearch;
  });
  const paidCount = month.rows.filter((row) => row.status === 'Paid').length;
  const openCount = month.rows.filter((row) => row.status !== 'Paid').length;
  const monthOptions = state.months.map((item) => `<option value="${escapeHtml(item.name)}" ${item.name === month.name ? 'selected' : ''}>${escapeHtml(displayMonth(item.name))}${item.name.toUpperCase() !== displayMonth(item.name).toUpperCase() ? ` · ${escapeHtml(item.name.match(/\(\d+\)/)?.[0] || '')}` : ''}</option>`).join('');

  root.innerHTML = `
    <div class="shell">
      <header class="topbar"><div class="topbar-inner">
        <div class="brand-lockup"><div class="brand-mark">B</div><div><div class="brand-name">Budget</div><div class="brand-sub"><span class="sync-dot ${state.saving ? 'busy' : ''}"></span>${escapeHtml(state.mode === 'demo' ? 'Sample budget · local preview' : `${state.fileName} · OneDrive`)}</div></div></div>
        <div class="top-actions"><button class="quiet-button hide-mobile" data-action="sync" aria-label="Sync workbook"><span class="sync-dot ${state.saving ? 'busy' : ''}"></span>${state.saving ? 'Saving' : 'Synced'}</button><button class="icon-button" data-action="sync" title="Sync now" aria-label="Sync now">↻</button><button class="icon-button" data-action="more" title="More options" aria-label="More options">⋯</button></div>
      </div></header>
      <main class="content">
        ${state.mode === 'demo' ? '<div class="demo-banner"><span><strong>Preview</strong> Changes stay in this browser sample.</span><button data-action="reset-demo">Reset</button></div>' : ''}
        ${state.error ? `<div class="demo-banner"><span><strong>${state.error.startsWith('CONFLICT:') ? 'Workbook changed' : 'Sync issue'}</strong> ${escapeHtml(state.error.replace(/^CONFLICT:\s*/, ''))}</span><button data-action="${state.error.startsWith('CONFLICT:') ? 'reload' : 'sync'}">${state.error.startsWith('CONFLICT:') ? 'Reload' : 'Retry'}</button></div>` : ''}
        ${month.incomeNeedsReview ? '<div class="demo-banner"><span><strong>Check income</strong> This tab had a combined or unreadable income formula. Review the salary and rental amounts.</span><button data-action="edit-income">Review</button></div>' : ''}
        <div class="page-head"><div><div class="eyebrow">Monthly plan</div><h1>${escapeHtml(displayMonth(month.name))}</h1></div>
          <div class="month-control"><button class="month-nav" data-action="prev-month" aria-label="Previous month">‹</button><select class="month-select" data-action="choose-month" aria-label="Choose month">${monthOptions}</select><button class="month-nav" data-action="next-month" aria-label="Next month">›</button></div>
        </div>
        <section class="summary-grid" aria-label="Monthly totals">
          <article class="summary-card primary"><div class="summary-label">Total income <button data-action="edit-income">Edit</button></div><strong class="summary-value">${money(summary.income)}</strong><div class="summary-foot">Salary + rental income</div></article>
          <article class="summary-card"><div class="summary-label">Paid so far</div><strong class="summary-value">${money(summary.paid)}</strong><div class="summary-foot">${paidCount} of ${month.rows.length} fully paid</div></article>
          <article class="summary-card"><div class="summary-label">Still to pay</div><strong class="summary-value">${money(summary.outstanding)}</strong><div class="summary-foot">${openCount} payment${openCount === 1 ? '' : 's'} remaining</div></article>
          <article class="summary-card"><div class="summary-label">Bank balance <button data-action="edit-balance">${summary.currentBalance == null ? 'Add' : 'Edit'}</button></div><strong class="summary-value">${moneyOrDash(summary.currentBalance)}</strong><div class="summary-foot">${escapeHtml(balanceDateLabel(month.balanceDate))}</div></article>
          <article class="summary-card primary"><div class="summary-label">Available after bills</div><strong class="summary-value">${moneyOrDash(summary.afterBills)}</strong><div class="summary-foot">Balance + income received since snapshot − still to pay · planned left ${money(summary.remaining)}</div></article>
        </section>
        <section class="income-strip" aria-label="Income sources">
          <div class="income-source"><div class="income-icon">↗</div><div class="income-detail"><div class="income-title">Salary</div><div class="income-amount">${money(month.salary)}</div><div class="income-date">${escapeHtml(dates.salary)}</div><button class="income-received ${month.salaryReceived ? 'done' : ''}" data-action="toggle-income-received" data-source="salary">${month.salaryReceived ? '✓ Received' : 'Mark received'}</button></div></div>
          <div class="income-source"><div class="income-icon">⌂</div><div class="income-detail"><div class="income-title">Rental income</div><div class="income-amount">${money(month.rental)}</div><div class="income-date">${escapeHtml(dates.rental)}</div><button class="income-received ${month.rentalReceived ? 'done' : ''}" data-action="toggle-income-received" data-source="rental">${month.rentalReceived ? '✓ Received' : 'Mark received'}</button></div></div>
          <button class="edit-income" data-action="edit-income">Edit income</button>
        </section>
        <section class="progress-wrap"><div class="progress-heading"><span>Monthly payments</span><strong>${summary.percent}% covered · ${paidCount} paid</strong></div><div class="progress-track"><div class="progress-fill" style="width:${summary.percent}%"></div></div></section>
        <div class="section-head"><div class="section-title">Payments <span class="section-count">${month.rows.length}</span></div><button class="copy-button" data-action="copy-month">＋ Start next month</button></div>
        <div class="toolbar" role="tablist" aria-label="Payment filter">
          <button class="filter-button ${state.filter === 'all' ? 'active' : ''}" data-action="filter" data-value="all">All ${month.rows.length}</button>
          <button class="filter-button ${state.filter === 'open' ? 'active' : ''}" data-action="filter" data-value="open">To pay ${openCount}</button>
          <button class="filter-button ${state.filter === 'paid' ? 'active' : ''}" data-action="filter" data-value="paid">Paid ${paidCount}</button>
          <input class="search-box" type="search" data-action="search" value="${escapeHtml(state.search)}" placeholder="Find a payment…" aria-label="Find a payment" />
        </div>
        <section class="payment-list" aria-label="Payments">${filtered.length ? filtered.map(({ row, index }) => paymentCard(row, index)).join('') : '<div class="empty-state">No payments match this view.<br>Try another filter or add a payment.</div>'}</section>
      </main>
      <div class="bottom-bar"><div class="bottom-bar-inner"><button class="bottom-summary balance-quick" data-action="edit-balance">Update bank balance<strong>${moneyOrDash(summary.afterBills)} after bills</strong></button><button class="quick-add" data-action="add-payment"><span class="plus">+</span> Add payment</button></div></div>
      ${renderModal()}
    </div><div class="message" id="message" role="status"></div>`;
}

function renderModal() {
  if (!state.modal) return '';
  const { type, index, name } = state.modal;
  if (type === 'payment') {
    const existing = index == null ? null : currentMonth().rows[index];
    const row = existing || { name: '', type: 'Manual', amount: '', status: 'Not Paid', spent: '', notes: '' };
    const statusOptions = ['Not Paid', 'Partial', 'Paid'].map((status) => `<option value="${status}" ${row.status === status ? 'selected' : ''}>${status}</option>`).join('');
    return `<div class="overlay open" data-action="overlay-close"><section class="sheet" role="dialog" aria-modal="true" aria-labelledby="modal-title">
      <div class="sheet-handle"></div><div class="sheet-head"><div><div class="sheet-title" id="modal-title">${existing ? 'Edit payment' : 'Add payment'}</div><div class="sheet-caption">Update the amount, payment type, progress and notes.</div></div><button class="close-button" data-action="close-modal" aria-label="Close">×</button></div>
      <form data-form="payment" data-index="${index ?? ''}">
        <label class="field"><span class="field-label">Payment name</span><input class="field-control" name="name" required maxlength="120" value="${escapeHtml(row.name)}" placeholder="e.g. Home loan" /></label>
        <div class="field-grid"><label class="field"><span class="field-label">Budgeted amount (R)</span><input class="field-control" name="amount" type="number" inputmode="decimal" min="0" step="0.01" required value="${row.amount === '' ? '' : escapeHtml(row.amount)}" placeholder="0.00" /></label>
          <label class="field"><span class="field-label">Payment method</span><select class="field-control" name="type"><option value="Debit" ${row.type === 'Debit' ? 'selected' : ''}>Automatic debit</option><option value="Manual" ${row.type === 'Manual' ? 'selected' : ''}>Manual payment</option></select></label></div>
        <div class="field-grid"><label class="field"><span class="field-label">Status</span><select class="field-control" name="status">${statusOptions}</select></label>
          <label class="field"><span class="field-label">Amount paid so far (R)</span><input class="field-control" name="spent" type="number" inputmode="decimal" min="0" step="0.01" value="${row.spent === '' ? '' : escapeHtml(row.spent)}" placeholder="0.00" /></label></div>
        <label class="field"><span class="field-label">Notes</span><textarea class="field-control" name="notes" maxlength="1000" placeholder="Add a note for this payment…">${escapeHtml(row.notes)}</textarea></label>
        <div class="field-help">Marking an item paid sets the amount paid to its full budgeted amount. Partial payments can be entered above.</div>
        <div class="sheet-actions">${existing ? '<button class="action-button danger" type="button" data-action="delete-payment" data-index="' + index + '">Delete</button>' : ''}<button class="action-button" type="button" data-action="close-modal">Cancel</button><button class="action-button primary" type="submit">${existing ? 'Save changes' : 'Add payment'}</button></div>
      </form></section></div>`;
  }
  if (type === 'income') {
    const month = currentMonth(); const dates = expectedIncomeDates(month.name);
    return `<div class="overlay open" data-action="overlay-close"><section class="sheet" role="dialog" aria-modal="true" aria-labelledby="modal-title">
      <div class="sheet-handle"></div><div class="sheet-head"><div><div class="sheet-title" id="modal-title">Edit income</div><div class="sheet-caption">Both sources count toward ${escapeHtml(displayMonth(month.name))} income, even when they arrive on different dates.</div></div><button class="close-button" data-action="close-modal" aria-label="Close">×</button></div>
      <form data-form="income"><label class="field"><span class="field-label">Salary amount (R)</span><input class="field-control" name="salary" type="number" inputmode="decimal" min="0" step="0.01" value="${escapeHtml(month.salary)}" /><span class="field-help">Usually received ${escapeHtml(dates.salary)}; included in this budget month.</span></label>
        <label class="field"><span class="field-label">Rental income (R)</span><input class="field-control" name="rental" type="number" inputmode="decimal" min="0" step="0.01" value="${escapeHtml(month.rental)}" /><span class="field-help">Usually received ${escapeHtml(dates.rental)}; included in this budget month.</span></label>
        <div class="field-help">Use “Mark received” on the month screen when money reaches your account. This keeps the available-after-bills figure from counting it twice.</div>
        <div class="sheet-actions"><button class="action-button" type="button" data-action="close-modal">Cancel</button><button class="action-button primary" type="submit">Save income</button></div>
      </form></section></div>`;
  }
  if (type === 'balance') {
    const month = currentMonth();
    return `<div class="overlay open" data-action="overlay-close"><section class="sheet" role="dialog" aria-modal="true" aria-labelledby="modal-title">
      <div class="sheet-handle"></div><div class="sheet-head"><div><div class="sheet-title" id="modal-title">Update bank balance</div><div class="sheet-caption">Enter the balance shown by your bank now. This captures unbudgeted spending without adding every purchase separately.</div></div><button class="close-button" data-action="close-modal" aria-label="Close">×</button></div>
      <form data-form="balance"><label class="field"><span class="field-label">Current account balance (R)</span><input class="field-control" name="currentBalance" type="number" inputmode="decimal" step="0.01" required value="${month.currentBalance == null ? '' : escapeHtml(month.currentBalance)}" placeholder="0.00" /></label>
        <div class="field-help">Saved with today’s date and time. “Available after bills” adds income marked received after this snapshot, then subtracts unpaid budgeted payments.</div>
        <div class="sheet-actions"><button class="action-button" type="button" data-action="close-modal">Cancel</button><button class="action-button primary" type="submit">Save balance</button></div>
      </form></section></div>`;
  }
  if (type === 'copy') {
    const next = newMonthNameFrom(currentMonth().name);
    return `<div class="overlay open" data-action="overlay-close"><section class="sheet" role="dialog" aria-modal="true" aria-labelledby="modal-title">
      <div class="sheet-handle"></div><div class="sheet-head"><div><div class="sheet-title" id="modal-title">Start ${escapeHtml(displayMonth(next))}?</div><div class="sheet-caption">Copy this month’s payment names, amounts, types and notes. Payments start unpaid. Income carries over; received flags and bank balance start fresh.</div></div><button class="close-button" data-action="close-modal" aria-label="Close">×</button></div>
      <label class="field"><span class="field-label">New month name</span><input class="field-control" id="newMonthName" value="${escapeHtml(next)}" maxlength="31" /></label>
      <div class="sheet-actions"><button class="action-button" data-action="close-modal">Cancel</button><button class="action-button primary" data-action="confirm-copy">Create month</button></div>
    </section></div>`;
  }
  if (type === 'menu') {
    return `<div class="overlay open" data-action="overlay-close"><section class="sheet" role="dialog" aria-modal="true" aria-label="Workbook options"><div class="sheet-handle"></div><div class="sheet-head"><div><div class="sheet-title">Workbook</div><div class="sheet-caption">${escapeHtml(state.fileName || 'Sample budget')}</div></div><button class="close-button" data-action="close-modal">×</button></div>
      <div class="sheet-actions"><button class="action-button" data-action="sync">Sync now</button>${state.mode === 'onedrive' ? '<button class="action-button" data-action="change-file">Change file</button><button class="action-button danger" data-action="signout">Sign out</button>' : '<button class="action-button danger" data-action="back-auth">Exit preview</button>'}</div></section></div>`;
  }
  return '';
}

function render() {
  if (state.view === 'auth') authView();
  else if (state.view === 'picker') filePickerView();
  else if (state.view === 'migrate') migrateView();
  else appView();
}

function formatBytes(size = 0) {
  if (size < 1024) return `${size} B`;
  if (size < 1024 * 1024) return `${Math.round(size / 1024)} KB`;
  return `${(size / 1024 / 1024).toFixed(1)} MB`;
}

function showToast(message, error = false) {
  const target = document.querySelector('#message');
  if (!target) return;
  target.textContent = message;
  target.className = `message show${error ? ' error' : ''}`;
  clearTimeout(state.toastTimer);
  state.toastTimer = setTimeout(() => target.classList.remove('show'), 2600);
}

function openModal(type, index = null) { state.modal = { type, index }; render(); if (type === 'payment') setTimeout(() => document.querySelector('[name="name"]')?.focus(), 40); }
function closeModal() { state.modal = null; render(); }

function updateStatusFromSpent(form) {
  const amount = num(form.elements.amount.value);
  const spent = num(form.elements.spent.value);
  form.elements.status.value = spent <= 0 ? 'Not Paid' : spent >= amount && amount > 0 ? 'Paid' : 'Partial';
}

function normalizePaymentStatus(amount, spent) {
  if (spent <= 0) return 'Not Paid';
  if (amount > 0 && spent >= amount) return 'Paid';
  return 'Partial';
}

function makeMonthCopy(name) {
  const source = currentMonth();
  const label = String(name || '').trim().toUpperCase();
  if (!label || state.months.some((month) => month.name.toUpperCase() === label)) {
    showToast('Choose a unique month name.', true);
    return;
  }
  const month = {
    name: label.slice(0, 31), salary: num(source.salary), rental: num(source.rental), salaryReceived: false, rentalReceived: false, salaryReceivedAt: '', rentalReceivedAt: '', currentBalance: null, balanceDate: '', incomeNeedsReview: false,
    rows: source.rows.map((row) => ({ ...row, status: 'Not Paid', spent: 0 })),
  };
  state.months = sortMonths([...state.months, month]);
  state.monthName = month.name;
  state.filter = 'all'; state.search = ''; state.modal = null;
  persistAndSave('New month created. Payments start unpaid and notes carried over.');
}

function monthSheetName(value, existing) {
  let name = String(value || '').trim().replace(/[\\/?*:[\]]/g, ' ').replace(/\s+/g, ' ').slice(0, 31) || 'Budget month';
  const original = name;
  let suffix = 2;
  while (existing.has(name.toLowerCase())) { name = `${original.slice(0, 26)} (${suffix})`.slice(0, 31); suffix += 1; }
  existing.add(name.toLowerCase());
  return name;
}

function readMonthForm(form) {
  return {
    name: form.elements.name.value.trim(),
    type: form.elements.type.value === 'Debit' ? 'Debit' : 'Manual',
    amount: Math.max(0, num(form.elements.amount.value)),
    status: 'Not Paid',
    spent: Math.max(0, num(form.elements.spent.value)),
    notes: form.elements.notes.value.trim(),
  };
}

function currentSortIndex(name) { return state.months.findIndex((month) => month.name === name); }

async function persistAndSave(successMessage = 'Saved to OneDrive.') {
  if (state.mode === 'demo') {
    localStorage.setItem('budget_tracker_demo', JSON.stringify(state.months));
    render(); showToast('Saved in this browser preview.'); return;
  }
  state.saving = true; render();
  try {
    state.workbook = await buildWorkbook(state.months);
    const bytes = await state.workbook.xlsx.writeBuffer();
    const item = await graphRequest(`/me/drive/items/${encodeURIComponent(state.fileId)}?$select=id,name,eTag`, { method: 'GET' });
    if (state.eTag && item.eTag && state.eTag !== item.eTag) throw new Error('CONFLICT: This workbook changed in OneDrive since it was opened. Reload it before saving to avoid overwriting those changes.');
    const session = await graphRequest(`/me/drive/items/${encodeURIComponent(state.fileId)}/createUploadSession`, {
      method: 'POST', headers: { 'Content-Type': 'application/json', ...(state.eTag ? { 'If-Match': state.eTag } : {}) },
      body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': 'replace' } }),
    });
    const uploadResponse = await fetch(session.uploadUrl, {
      method: 'PUT',
      headers: { 'Content-Range': `bytes 0-${bytes.byteLength - 1}/${bytes.byteLength}` },
      body: bytes,
    });
    if (!uploadResponse.ok) {
      if (uploadResponse.status === 412) throw new Error('CONFLICT: This workbook changed in OneDrive since it was opened. Reload it before saving to avoid overwriting those changes.');
      throw new Error(`OneDrive upload ${uploadResponse.status}: ${await uploadResponse.text()}`);
    }
    const saved = await uploadResponse.json();
    state.eTag = saved.eTag || item.eTag;
    state.fileName = saved.name || state.fileName;
    localStorage.setItem('budget_tracker_file', JSON.stringify({ id: state.fileId, name: state.fileName }));
    state.error = '';
    state.saving = false; render(); showToast(successMessage);
  } catch (error) {
    state.saving = false; state.error = error.message || String(error); render(); showToast(error.message || 'Could not save the workbook.', true);
  }
}

async function signIn() {
  const clientId = document.querySelector('#clientId')?.value.trim() || state.clientId;
  if (!clientId) { state.error = 'Enter the Microsoft app client ID first.'; render(); return; }
  state.clientId = clientId;
  localStorage.setItem(CLIENT_ID_KEY, clientId);
  try {
    state.msal = new PublicClientApplication({ auth: { clientId, authority: 'https://login.microsoftonline.com/consumers', redirectUri: microsoftRedirectUri() }, cache: { cacheLocation: 'localStorage' } });
    await state.msal.initialize();
    const redirectResult = await state.msal.handleRedirectPromise();
    const accounts = state.msal.getAllAccounts();
    if (redirectResult?.account) state.account = redirectResult.account;
    else if (!accounts.length && window.matchMedia('(pointer: coarse)').matches) {
      localStorage.setItem(CONNECTION_KEY, JSON.stringify({ clientId, username: '' }));
      await state.msal.loginRedirect({ scopes: ['Files.ReadWrite'] });
      return;
    } else if (!accounts.length) {
      const result = await state.msal.loginPopup({ scopes: ['Files.ReadWrite'] });
      state.account = result.account;
    }
    state.account ||= state.msal.getAllAccounts()[0];
    await getToken();
    localStorage.setItem(CONNECTION_KEY, JSON.stringify({ clientId, username: state.account.username }));
    state.folderStack = [];
    await openFolder(null);
  } catch (error) { state.error = error.message || 'Microsoft sign-in failed.'; render(); }
}

async function getToken() {
  if (!state.msal) {
    const connection = JSON.parse(localStorage.getItem(CONNECTION_KEY) || 'null');
    if (!connection?.clientId) throw new Error('Sign in to OneDrive to continue.');
    state.msal = new PublicClientApplication({ auth: { clientId: connection.clientId, authority: 'https://login.microsoftonline.com/consumers', redirectUri: microsoftRedirectUri() }, cache: { cacheLocation: 'localStorage' } });
    await state.msal.initialize();
    await state.msal.handleRedirectPromise();
    state.account = state.msal.getAllAccounts().find((account) => account.username === connection.username) || state.msal.getAllAccounts()[0];
  }
  if (!state.account) state.account = state.msal.getAllAccounts()[0];
  if (!state.account) throw new Error('Your Microsoft sign-in has expired. Sign in again.');
  try {
    const result = await state.msal.acquireTokenSilent({ scopes: ['Files.ReadWrite'], account: state.account });
    state.accessToken = result.accessToken;
  } catch {
    const result = await state.msal.acquireTokenPopup({ scopes: ['Files.ReadWrite'], account: state.account });
    state.accessToken = result.accessToken;
  }
  return state.accessToken;
}

async function graphRequest(path, options = {}) {
  const token = await getToken();
  const response = await fetch(path.startsWith('http') ? path : `https://graph.microsoft.com/v1.0${path}`, { ...options, headers: { Authorization: `Bearer ${token}`, ...(options.headers || {}) } });
  if (!response.ok) {
    let detail = '';
    try { detail = (await response.json()).error?.message || ''; } catch { detail = await response.text().catch(() => ''); }
    if (response.status === 412) throw new Error('CONFLICT: This workbook changed in OneDrive since it was opened. Reload it before saving to avoid overwriting those changes.');
    throw new Error(`OneDrive ${response.status}${detail ? `: ${detail}` : ''}`);
  }
  if (response.status === 204) return null;
  if (options.method === 'PUT' && path.endsWith('/content')) return response.json();
  const type = response.headers.get('content-type') || '';
  return type.includes('json') ? response.json() : response.arrayBuffer();
}

async function openFolder(folderId, navigation = 'push') {
  state.view = 'picker'; state.error = '';
  if (navigation === 'push') {
    if (folderId) state.folderStack.push({ id: folderId, name: '' });
    else state.folderStack = [];
  }
  const itemId = state.folderStack.at(-1)?.id;
  render();
  try {
    const path = itemId ? `/me/drive/items/${encodeURIComponent(itemId)}/children?$select=id,name,size,file,folder&$top=200` : '/me/drive/root/children?$select=id,name,size,file,folder&$top=200';
    const result = await graphRequest(path);
    state.files = (result.value || []).filter((item) => item.folder || (item.file && /\.xlsx$/i.test(item.name))).sort((a, b) => (b.folder ? 1 : 0) - (a.folder ? 1 : 0) || a.name.localeCompare(b.name));
    if (itemId) {
      const current = await graphRequest(`/me/drive/items/${encodeURIComponent(itemId)}?$select=id,name`);
      state.folderStack[state.folderStack.length - 1].name = current.name;
    }
  } catch (error) { state.files = []; state.error = error.message; }
  render();
}

async function chooseFile(id, name) {
  state.error = ''; state.view = 'picker'; state.saving = true; render();
  try {
    const meta = await graphRequest(`/me/drive/items/${encodeURIComponent(id)}?$select=id,name,eTag`);
    const content = await graphRequest(`/me/drive/items/${encodeURIComponent(id)}/content`);
    const result = await readWorkbook(content);
    state.pendingImport = { months: result.months, sourceId: id, sourceName: name, sourceTag: meta.eTag };
    if (result.appReady) {
      state.mode = 'onedrive'; state.months = result.months; state.workbook = result.workbook;
      state.fileId = id; state.fileName = name; state.eTag = meta.eTag;
      state.monthName = result.months.at(-1)?.name || '';
      localStorage.setItem('budget_tracker_file', JSON.stringify({ id, name }));
      state.view = 'app'; state.saving = false; state.pendingImport = null; state.filter = 'all';
    } else {
      state.saving = false; state.view = 'migrate';
    }
  } catch (error) { state.saving = false; state.error = error.message || 'Could not read this workbook.'; state.view = 'picker'; }
  render();
}

async function createAppCopy() {
  if (!state.pendingImport) return;
  state.saving = true; state.error = ''; render();
  try {
    const usedNames = new Set([SETTINGS_SHEET.toLowerCase()]);
    const months = state.pendingImport.months.map((month) => ({ ...month, name: monthSheetName(month.name, usedNames) }));
    const workbook = await buildWorkbook(months);
    const bytes = await workbook.xlsx.writeBuffer();
    const stamp = new Date().toISOString().replace(/\D/g, '').slice(0, 17);
    const filename = `Budget Tracker App ${stamp}.xlsx`;
    const uploaded = await graphRequest(`/me/drive/root:/${encodeURIComponent(filename)}:/content`, { method: 'PUT', headers: { 'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }, body: bytes });
    state.workbook = workbook; state.months = sortMonths(months); state.monthName = state.months.at(-1).name;
    state.fileId = uploaded.id; state.fileName = uploaded.name || filename; state.eTag = uploaded.eTag;
    localStorage.setItem('budget_tracker_file', JSON.stringify({ id: state.fileId, name: state.fileName }));
    state.view = 'app'; state.mode = 'onedrive'; state.pendingImport = null; state.saving = false; state.filter = 'all';
    render(); showToast('App-ready copy created. The original is unchanged.');
  } catch (error) { state.saving = false; state.error = error.message || 'Could not create the OneDrive copy.'; render(); }
}

async function reloadWorkbook() {
  if (state.mode === 'demo') { showToast('Sample budget is up to date.'); return; }
  state.saving = true; render();
  try {
    const meta = await graphRequest(`/me/drive/items/${encodeURIComponent(state.fileId)}?$select=id,name,eTag`);
    const content = await graphRequest(`/me/drive/items/${encodeURIComponent(state.fileId)}/content`);
    const result = await readWorkbook(content);
    if (!result.appReady) throw new Error('This file is no longer in the app-ready format.');
    state.months = result.months; state.workbook = result.workbook; state.eTag = meta.eTag; state.fileName = meta.name; state.monthName = result.months.find((month) => month.name === state.monthName)?.name || result.months.at(-1).name;
    state.saving = false; state.error = ''; state.modal = null; render(); showToast('Reloaded the latest workbook.');
  } catch (error) { state.saving = false; state.error = error.message || 'Could not reload the workbook.'; render(); }
}

async function signOut() {
  try { await state.msal?.logoutPopup({ account: state.account }); } catch { /* local sign-out still proceeds */ }
  localStorage.removeItem(CONNECTION_KEY);
  localStorage.removeItem('budget_tracker_file');
  state.msal = null; state.account = null; state.accessToken = null; state.view = 'auth'; state.modal = null; state.error = ''; render();
}

function changeFile() {
  state.fileId = null; state.fileName = ''; state.eTag = null; localStorage.removeItem('budget_tracker_file'); state.folderStack = []; state.pendingImport = null; state.modal = null; openFolder(null);
}

async function handleClick(event) {
  const element = event.target.closest('[data-action]');
  if (!element) return;
  const action = element.dataset.action;
  const index = Number(element.dataset.index);
  if (action === 'signin') await signIn();
  else if (action === 'demo') demoState();
  else if (action === 'back-auth') { state.view = 'auth'; state.error = ''; state.modal = null; render(); }
  else if (action === 'signout') await signOut();
  else if (action === 'back-picker') openFolder(null);
  else if (action === 'folder-back') { if (state.folderStack.length) state.folderStack.pop(); await openFolder(state.folderStack.at(-1)?.id || null, 'stay'); }
  else if (action === 'select-file') {
    if (element.dataset.kind === 'folder') await openFolder(element.dataset.id);
    else await chooseFile(element.dataset.id, element.dataset.name);
  }
  else if (action === 'create-copy') await createAppCopy();
  else if (action === 'sync') { if (state.error?.startsWith('CONFLICT:')) await reloadWorkbook(); else await persistAndSave('Workbook saved to OneDrive.'); }
  else if (action === 'reload') await reloadWorkbook();
  else if (action === 'change-file') changeFile();
  else if (action === 'more') openModal('menu');
  else if (action === 'edit-income') openModal('income');
  else if (action === 'edit-balance') openModal('balance');
  else if (action === 'toggle-income-received') {
    const source = element.dataset.source === 'salary' ? 'salary' : 'rental';
    const month = currentMonth();
    const key = `${source}Received`;
    const receivedAtKey = `${source}ReceivedAt`;
    month[key] = !month[key];
    month[receivedAtKey] = month[key] ? new Date().toISOString() : '';
    await persistAndSave(month[key] ? 'Income marked received.' : 'Income marked not received.');
  }
  else if (action === 'add-payment') openModal('payment');
  else if (action === 'edit-payment') openModal('payment', index);
  else if (action === 'close-modal') closeModal();
  else if (action === 'overlay-close' && event.target === element) closeModal();
  else if (action === 'toggle-paid') {
    const row = currentMonth().rows[index];
    if (!row) return;
    if (row.status === 'Paid') { row.status = 'Not Paid'; row.spent = 0; }
    else { row.status = 'Paid'; row.spent = num(row.amount); }
    persistAndSave(row.status === 'Paid' ? 'Marked as paid.' : 'Marked as unpaid.');
  }
  else if (action === 'filter') { state.filter = element.dataset.value; render(); }
  else if (action === 'choose-month') { /* handled by change event */ }
  else if (action === 'prev-month' || action === 'next-month') {
    const i = currentSortIndex(state.monthName);
    const next = i + (action === 'next-month' ? 1 : -1);
    if (next >= 0 && next < state.months.length) { state.monthName = state.months[next].name; state.filter = 'all'; state.search = ''; render(); }
  }
  else if (action === 'copy-month') openModal('copy');
  else if (action === 'confirm-copy') makeMonthCopy(document.querySelector('#newMonthName')?.value);
  else if (action === 'delete-payment') {
    if (!Number.isInteger(index) || !currentMonth().rows[index]) return;
    currentMonth().rows.splice(index, 1); state.modal = null; persistAndSave('Payment deleted.');
  }
  else if (action === 'reset-demo') { localStorage.removeItem('budget_tracker_demo'); demoState(); }
}

root.addEventListener('click', handleClick);
root.addEventListener('keydown', (event) => {
  const target = event.target.closest('[data-action="edit-payment"]');
  if (target && (event.key === 'Enter' || event.key === ' ')) { event.preventDefault(); openModal('payment', Number(target.dataset.index)); }
});
root.addEventListener('change', async (event) => {
  if (event.target.matches('[data-action="choose-month"]')) { state.monthName = event.target.value; state.filter = 'all'; state.search = ''; render(); }
  const paymentForm = event.target.closest('form[data-form="payment"]');
  if (paymentForm && event.target.name === 'status') {
    if (event.target.value === 'Paid') paymentForm.elements.spent.value = paymentForm.elements.amount.value;
    else if (event.target.value === 'Not Paid') paymentForm.elements.spent.value = '0';
  }
});
root.addEventListener('input', (event) => {
  if (event.target.matches('[data-action="search"]')) { state.search = event.target.value; const cursor = event.target.selectionStart; render(); const input = root.querySelector('[data-action="search"]'); input?.focus(); input?.setSelectionRange(cursor, cursor); }
  const form = event.target.closest('form[data-form="payment"]');
  if (form && (event.target.name === 'spent' || event.target.name === 'amount')) updateStatusFromSpent(form);
});
root.addEventListener('submit', async (event) => {
  const form = event.target.closest('form[data-form]');
  if (!form) return;
  event.preventDefault();
  if (form.dataset.form === 'payment') {
    const row = readMonthForm(form);
    if (!row.name) return;
    row.status = normalizePaymentStatus(row.amount, row.spent);
    const index = form.dataset.index === '' ? null : Number(form.dataset.index);
    if (index == null) currentMonth().rows.push(row);
    else currentMonth().rows[index] = row;
    state.modal = null; await persistAndSave(index == null ? 'Payment added.' : 'Payment saved.');
  }
  if (form.dataset.form === 'income') {
    currentMonth().salary = Math.max(0, num(form.elements.salary.value));
    currentMonth().rental = Math.max(0, num(form.elements.rental.value));
    currentMonth().incomeNeedsReview = false;
    state.modal = null; await persistAndSave('Income saved.');
  }
  if (form.dataset.form === 'balance') {
    const amount = Number(form.elements.currentBalance.value);
    if (!Number.isFinite(amount)) { showToast('Enter a valid bank balance.', true); return; }
    currentMonth().currentBalance = amount;
    currentMonth().balanceDate = new Date().toISOString();
    state.modal = null; await persistAndSave('Bank balance saved.');
  }
});

async function restoreConnection() {
  const connection = JSON.parse(localStorage.getItem(CONNECTION_KEY) || 'null');
  if (!connection?.clientId) return;
  state.clientId = connection.clientId;
  try {
    state.msal = new PublicClientApplication({ auth: { clientId: connection.clientId, authority: 'https://login.microsoftonline.com/consumers', redirectUri: microsoftRedirectUri() }, cache: { cacheLocation: 'localStorage' } });
    await state.msal.initialize();
    await state.msal.handleRedirectPromise();
    state.account = state.msal.getAllAccounts().find((account) => account.username === connection.username) || state.msal.getAllAccounts()[0];
    if (state.account) {
      localStorage.setItem(CONNECTION_KEY, JSON.stringify({ clientId: connection.clientId, username: state.account.username }));
      await getToken();
      const savedFile = JSON.parse(localStorage.getItem('budget_tracker_file') || 'null');
      if (savedFile?.id) await chooseFile(savedFile.id, savedFile.name);
      else await openFolder(null);
    }
  } catch { localStorage.removeItem(CONNECTION_KEY); }
}

render();
restoreConnection();

if ('serviceWorker' in navigator && import.meta.env.PROD) {
  window.addEventListener('load', () => navigator.serviceWorker.register(`${import.meta.env.BASE_URL}sw.js`).catch(() => {}));
}

window.addEventListener('keydown', (event) => { if (event.key === 'Escape' && state.modal) closeModal(); });
