/***** CONFIG *****/
const CONFIG = {
  MODEL: 'gemini-2.5-flash',
  TZ: 'Asia/Ho_Chi_Minh',
  SHEET_ID: '1PC-BA_34gy_9YJw5pwu3sN3JMUkY0Sp-EpCQD4boaBA',
  SHEET_NAME: 'dữ liệu',
  DATA_START_ROW: 3
};

/***** LIST SHEETS + HEADERS *****/
const SHEETS = {
  REF_CATEGORY: 'danh sách',
  REF_USER: 'Users',
  REF_SOURCE: 'nguồn thuchi',
  LOAN: 'vaycho vay'              // sheet vay / cho vay
};

const MAP_HEADER = {
  id: 'id',
  date: 'ngày tháng năm',
  category: 'danh mục',
  type: 'loại',
  amount: 'Số tiền',
  source: 'nguồn',
  user: 'Người nhập.',
  note: 'Ghi chú',
  month: 'tháng',
  year: 'năm'
};

const LOAN_HEADER = [
  'Bên đối tác',
  'loai',
  'Ngày bắt đầu',
  'Nợ gốc',
  'Đã trả',
  'Số tiền còn lại',
  'Ngày đáo hạn'
];

/***** UI MENU *****/
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('ThuChi Agent')
    .addItem('Thiết lập/Đồng bộ', 'setupSheet')
    .addItem('Nén dữ liệu (dồn & đánh lại ID)', 'compactData')
    .addToUi();
}

/***** HELPERS: sheet chính thu/chi *****/
function _ss() {
  return SpreadsheetApp.openById(CONFIG.SHEET_ID);
}

function _norm(s) {
  return String(s || '')
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
}

function _mkHeaderRow_() {
  return [
    MAP_HEADER.id,
    MAP_HEADER.date,
    MAP_HEADER.category,
    MAP_HEADER.type,
    MAP_HEADER.amount,
    MAP_HEADER.source,
    MAP_HEADER.user,
    MAP_HEADER.note,
    MAP_HEADER.month,
    MAP_HEADER.year
  ];
}

function _findDataSheet() {
  const ss = _ss();
  const t = CONFIG.SHEET_NAME;
  const n = _norm(t);
  let sh =
    ss.getSheetByName(t) ||
    ss.getSheets().find(s => _norm(s.getName()) === n) ||
    null;
  if (!sh) sh = ss.insertSheet(t);
  return sh;
}

function _ensureHeader(sh) {
  const need = _mkHeaderRow_();
  const cols = need.length;

  if (sh.getMaxColumns() < cols) {
    sh.insertColumnsAfter(sh.getMaxColumns(), cols - sh.getMaxColumns());
  }

  const cur = sh
    .getRange(1, 1, 1, cols)
    .getValues()[0]
    .map(h => String(h).trim());

  if (cur.join('|') !== need.join('|')) {
    sh.getRange(1, 1, 1, cols).setValues([need]);
    sh.setFrozenRows(1);
  }

  const start = CONFIG.DATA_START_ROW;
  const rows = Math.max(1, sh.getMaxRows() - start + 1);
  sh.getRange(start, 1, rows, 1).setNumberFormat('0');
  sh.getRange(start, 2, rows, 1).setNumberFormat('yyyy-MM-dd');
  sh.getRange(start, 5, rows, 1).setNumberFormat('#,##0');
  return need;
}

function _sheet() {
  const sh = _findDataSheet();
  _ensureHeader(sh);
  return sh;
}

/***** TIMEZONE DATES *****/
function todayLocal() {
  const s = Utilities.formatDate(new Date(), CONFIG.TZ, 'yyyy-MM-dd');
  return new Date(s + 'T00:00:00');
}

function makeLocalDate(isoLike) {
  try {
    const s = String(isoLike).slice(0, 10);
    return new Date(s + 'T00:00:00');
  } catch (_) {
    return todayLocal();
  }
}

function currentMonthYM() {
  return Utilities.formatDate(new Date(), CONFIG.TZ, 'yyyy-MM');
}

function _toIsoDate(d) {
  return Utilities.formatDate(d, CONFIG.TZ, 'yyyy-MM-dd');
}
function _toMonth(d) {
  return Utilities.formatDate(d, CONFIG.TZ, 'yyyy-MM');
}
function _toYear(d) {
  return Utilities.formatDate(d, CONFIG.TZ, 'yyyy');
}
function _dateFromCell(cell) {
  if (cell instanceof Date) {
    const iso = Utilities.formatDate(cell, CONFIG.TZ, 'yyyy-MM-dd');
    return new Date(iso + 'T00:00:00');
  }
  if (typeof cell === 'string') {
    const m = cell.match(/^(\d{4}-\d{2}-\d{2})/);
    if (m) return new Date(m[1] + 'T00:00:00');
    const d = new Date(cell);
    if (!isNaN(d)) {
      return new Date(
        Utilities.formatDate(d, CONFIG.TZ, 'yyyy-MM-dd') + 'T00:00:00'
      );
    }
  }
  return null;
}
function _ymFromDate(d) {
  return Utilities.formatDate(d, CONFIG.TZ, 'yyyy-MM');
}
function _isoFromDate(d) {
  return Utilities.formatDate(d, CONFIG.TZ, 'yyyy-MM-dd');
}

/***** LIST READERS *****/
function _readList(sheetName) {
  const ss = _ss();
  const sh = ss.getSheetByName(sheetName);
  if (!sh) return [];
  const last = sh.getLastRow();
  if (last < 1) return [];

  if (_norm(sheetName) === 'users') {
    const header = sh
      .getRange(1, 1, 1, Math.max(1, sh.getLastColumn()))
      .getDisplayValues()[0];
    const idx = header.findIndex(h => _norm(h) === 'name');
    if (idx < 0) return [];
    const values = sh
      .getRange(2, idx + 1, Math.max(0, last - 1), 1)
      .getDisplayValues()
      .flat()
      .map(v => String(v).trim())
      .filter(Boolean);
    return values;
  } else {
    const vals = sh
      .getRange(1, 1, last, 1)
      .getDisplayValues()
      .flat()
      .map(v => String(v).trim())
      .filter(Boolean);
    return vals[0] && _norm(vals[0]) === _norm(sheetName)
      ? vals.slice(1)
      : vals;
  }
}

function _lists() {
  return {
    categories: _readList(SHEETS.REF_CATEGORY),
    users: _readList(SHEETS.REF_USER),
    sources: _readList(SHEETS.REF_SOURCE),
    types: ['thu', 'chi']
  };
}

function _closestInList(value, list) {
  if (!value) return '';
  const vN = _norm(value);

  for (const x of list) {
    if (_norm(x) === vN) return x;
  }
  for (const x of list) {
    if (_norm(x).includes(vN) || vN.includes(_norm(x))) return x;
  }
  return value;
}

/**
 * Map email / raw string sang "Name" trong sheet Users (nếu tìm thấy).
 * - Nếu raw là Name trùng cột Name -> giữ nguyên.
 * - Nếu raw là Email trùng cột Email -> trả về Name.
 */
function _lookupUserDisplayName(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';

  const ss = _ss();
  const sh = ss.getSheetByName(SHEETS.REF_USER);
  if (!sh) return s;

  const last = sh.getLastRow();
  if (last < 2) return s;

  const header = sh
    .getRange(1, 1, 1, Math.max(1, sh.getLastColumn()))
    .getDisplayValues()[0];

  let emailCol = -1;
  let nameCol = -1;

  header.forEach((h, i) => {
    const hn = _norm(h);
    if (hn === 'email') emailCol = i;
    if (hn === 'name') nameCol = i;
  });

  if (nameCol === -1) return s;

  const maxCol = Math.max(emailCol, nameCol) + 1;
  const data = sh.getRange(2, 1, last - 1, maxCol).getValues();
  const target = _norm(s);

  for (let r = 0; r < data.length; r++) {
    const row = data[r];
    const email = emailCol >= 0 ? String(row[emailCol]).trim() : '';
    const name = String(row[nameCol]).trim();

    if (name && _norm(name) === target) return name;
    if (email && _norm(email) === target) return name || s;
  }
  return s;
}

/***** VALIDATIONS *****/
function setupSheet() {
  const sh = _sheet();
  const need = _mkHeaderRow_();
  const lists = _lists();
  const start = CONFIG.DATA_START_ROW;
  const rows = Math.max(1, sh.getMaxRows() - start + 1);

  sh.getRange(start, 1, rows, need.length).clearDataValidations();

  const ruleType = SpreadsheetApp.newDataValidation()
    .requireValueInList(lists.types, true)
    .setAllowInvalid(true)
    .build();
  sh
    .getRange(start, need.indexOf(MAP_HEADER.type) + 1, rows, 1)
    .setDataValidation(ruleType);

  if (lists.categories.length) {
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(lists.categories, true)
      .setAllowInvalid(true)
      .build();
    sh
      .getRange(start, need.indexOf(MAP_HEADER.category) + 1, rows, 1)
      .setDataValidation(rule);
  }
  if (lists.sources.length) {
    const ruleS = SpreadsheetApp.newDataValidation()
      .requireValueInList(lists.sources, true)
      .setAllowInvalid(true)
      .build();
    sh
      .getRange(start, need.indexOf(MAP_HEADER.source) + 1, rows, 1)
      .setDataValidation(ruleS);
  }
  if (lists.users.length) {
    const ruleU = SpreadsheetApp.newDataValidation()
      .requireValueInList(lists.users, true)
      .setAllowInvalid(true)
      .build();
    sh
      .getRange(start, need.indexOf(MAP_HEADER.user) + 1, rows, 1)
      .setDataValidation(ruleU);
  }
}

/***** MONEY PARSER *****/
function parseVietnamCurrency(v) {
  if (v == null) return 0;
  const s = String(v)
    .toLowerCase()
    .trim()
    .replace(/\./g, '')
    .replace(/,/g, '')
    .replace(/\s/g, '');
  const trk = s.match(/^(\d+)(tr|triệu)?(\d+)?(k)?$/);
  if (trk) {
    let total = trk[2] ? Number(trk[1]) * 1000000 : Number(trk[1]);
    if (trk[3]) total += Number(trk[3]) * 1000;
    if (!trk[2] && trk[4]) total *= 1000;
    return total;
  }
  const kOnly = s.match(/^(\d+(?:\.\d+)?)k$/);
  if (kOnly) return Math.round(Number(kOnly[1]) * 1000);
  const trOnly = s.match(/^(\d+(?:\.\d+)?)tr$/);
  if (trOnly) return Math.round(Number(trOnly[1]) * 1000000);
  const n = Number(s);
  return isNaN(n) ? 0 : n;
}

/***** INTENT HELPERS *****/
function _needForceToday(rawMsg) {
  const m = String(rawMsg || '').toLowerCase();
  return /(h[oô]m\s*nay|today|tu[aâ]n\s*n[aà]y|th[aá]ng\s*n[aà]y)/.test(m);
}
function _hasExplicitDateInText(s) {
  const m = String(s || '').toLowerCase();
  if (/\b20\d{2}[-\/\.](0?[1-9]|1[0-2])[-\/\.](0?[1-9]|[12]\d|3[01])\b/.test(m))
    return true;
  if (
    /\b(0?[1-9]|[12]\d|3[01])[-\/\.](0?[1-9]|1[0-2])(?:[-\/\.](20\d{2}))?\b/.test(m)
  )
    return true;
  if (/\bng[aà]y\s*\d{1,2}\b/.test(m)) return true;
  return false;
}
function _transferNameFromList(list) {
  const hit = (list || []).find(x =>
    /chuyen\s*khoan|chuy[eê]n\s*kho[aả]n/.test(_norm(x))
  );
  return hit || 'Chuyển khoản';
}

/***** LOAN SHEET helpers – vay / cho vay *****/
function _loanSheet() {
  const ss = _ss();
  let sh = ss.getSheetByName(SHEETS.LOAN);
  if (!sh) sh = ss.insertSheet(SHEETS.LOAN);

  if (sh.getLastRow() < 1) {
    sh.getRange(1, 1, 1, LOAN_HEADER.length).setValues([LOAN_HEADER]);
    sh.setFrozenRows(1);
  }
  return sh;
}

/**
 * Nhận diện câu liên quan "vay / cho vay" để đồng thời ghi vào sheet vaycho vay.
 * Chỉ xử lý CASE TẠO KHOẢN VAY MỚI (không xử lý trả nợ phức tạp).
 */
function _detectLoanCreation(message, normalized) {
  const t = _norm(message || '');

  // phải có từ kiểu "vay", "cho vay", "ứng" mới tính
  if (!/(vay|mươn|mượn|cho\s*vay|ứng\b|ung\b)/.test(t)) return null;

  // bỏ qua nếu rõ ràng là trả nợ / thu nợ
  if (/(tr[aả]\s*n[oợ]|thanh\s*to[aá]n\s*n[oợ]|thu\s*n[oợ])/.test(t)) return null;

  let partner = '';

  // "Khách hàng A vay 50tr hôm nay"
  let m1 = message.match(/^(.+?)\s+vay\b/i);
  if (m1) partner = m1[1].trim();

  // "Vay ngân hàng A 50tr"
  if (!partner) {
    let m2 = message.match(/\bvay\s+(.+?)\s+(\d|k|tr|triệu)/i);
    if (m2) partner = m2[1].trim();
  }

  let loanType;
  if (normalized && normalized.type === 'chi') loanType = 'cho vay';
  else loanType = 'vay';

  return {
    partner: partner || '',
    loanType: loanType
  };
}

/**
 * Ghi 1 dòng vào sheet vaycho vay dựa trên bản ghi thu/chi đã chuẩn hóa.
 */
function appendLoanFromTransaction(normalized, loanMeta) {
  const sh = _loanSheet();
  const last = sh.getLastRow();
  const rowIndex = last + 1;

  const principal = Number(normalized.amount || 0);
  const paid = 0;
  const remain = principal;

  const values = [
    [
      loanMeta.partner || normalized.category || '',
      loanMeta.loanType || '',
      normalized.dateObj,
      principal,
      paid,
      remain,
      '' // Ngày đáo hạn để trống
    ]
  ];

  sh.getRange(rowIndex, 1, 1, LOAN_HEADER.length).setValues(values);
  sh.getRange(rowIndex, 3).setNumberFormat('yyyy-MM-dd');
  sh.getRange(rowIndex, 4).setNumberFormat('#,##0');
  sh.getRange(rowIndex, 5).setNumberFormat('#,##0');
  sh.getRange(rowIndex, 6).setNumberFormat('#,##0');

  return {
    sheet: sh.getName(),
    rowIndex: rowIndex,
    principal: principal,
    remain: remain
  };
}

/***** NORMALIZE + WRITE *****/
function normalizeRecord(rec, fallbackUser, rawMessage) {
  const lists = _lists();
  let dateObj = rec && rec.date ? makeLocalDate(rec.date) : todayLocal();
  const T = todayLocal();
  const forceToday = _needForceToday(rawMessage);
  const hasExplicit = _hasExplicitDateInText(rawMessage);
  const badYear =
    isNaN(dateObj.getTime()) ||
    dateObj.getFullYear() < 2000 ||
    dateObj.getFullYear() > 2100;
  const far = Math.abs(dateObj.getTime() - T.getTime()) > 36 * 3600 * 1000;
  if (badYear || (forceToday && far) || (!hasExplicit && far)) dateObj = T;

  const rawType = String((rec && rec.type) || 'chi').toLowerCase();
  const type =
    _lists().types.indexOf(rawType) >= 0
      ? rawType
      : rawType.indexOf('thu') >= 0
      ? 'thu'
      : 'chi';

  const category = _closestInList(
    rec && rec.category ? String(rec.category).trim() : '',
    lists.categories
  );

  const srcRaw = (rec && rec.source ? rec.source : '').trim();
  let source = _closestInList(srcRaw, lists.sources);
  if (!lists.sources.some(x => _norm(x) === _norm(source))) {
    source = _transferNameFromList(lists.sources);
  }

  // user: map email -> name trước rồi mới khớp trong danh sách
  const rawUser = ((rec && rec.user) || fallbackUser || '').trim();
  const mappedUser = _lookupUserDisplayName(rawUser);
  const user = _closestInList(mappedUser, lists.users);

  return {
    dateObj: dateObj,
    date: _toIsoDate(dateObj),
    category: category,
    type: type,
    amount:
      rec && typeof rec.amount === 'number'
        ? rec.amount
        : parseVietnamCurrency(rec && rec.amount),
    source: source,
    user: user,
    note: (rec && rec.note) || '',
    month: _toMonth(dateObj),
    year: _toYear(dateObj)
  };
}

function compactData() {
  const sh = _sheet();
  const header = _mkHeaderRow_();
  const cols = header.length;
  const start = CONFIG.DATA_START_ROW;
  const last = sh.getLastRow();
  if (last < start) return;

  const raw = sh.getRange(start, 1, last - start + 1, cols).getValues();
  const rows = raw.filter(r => r.join('').trim() !== '');
  const idCol = header.indexOf(MAP_HEADER.id);

  rows.forEach((r, i) => (r[idCol] = i + 1));

  if (rows.length) {
    sh.getRange(start, 1, rows.length, cols).setValues(rows);
  }

  const clearFrom = start + rows.length;
  const clearRows = Math.max(0, last - clearFrom + 1);
  if (clearRows) {
    sh.getRange(clearFrom, 1, clearRows, cols).clearContent();
  }
}

function _cloneValidationsForTopRow(sh, start, numCols) {
  if (sh.getLastRow() < start + 1) return;
  const below = sh.getRange(start + 1, 1, 1, numCols).getDataValidations();
  if (below) sh.getRange(start, 1, 1, numCols).setDataValidations(below);
}

function appendTransaction(rowObj) {
  const sh = _sheet();
  const header = _mkHeaderRow_();
  const start = CONFIG.DATA_START_ROW;
  const idColIndex = header.indexOf(MAP_HEADER.id) + 1;

  let maxId = 0;
  if (sh.getLastRow() >= start) {
    const ids = sh
      .getRange(
        start,
        idColIndex,
        Math.max(1, sh.getLastRow() - start + 1),
        1
      )
      .getDisplayValues()
      .flat()
      .map(v => parseInt(String(v).replace(/[^\d]/g, ''), 10))
      .filter(n => !isNaN(n));
    maxId = ids.length ? Math.max.apply(null, ids) : 0;
  }
  const nextId = maxId + 1;

  sh.insertRowsBefore(start, 1);
  const values = [
    nextId,
    rowObj.dateObj,
    rowObj.category || '',
    rowObj.type || 'chi',
    Number(rowObj.amount || 0),
    rowObj.source || '',
    rowObj.user || '',
    rowObj.note || '',
    String(rowObj.month || ''),
    String(rowObj.year || '')
  ];
  sh.getRange(start, 1, 1, values.length).setValues([values]);
  sh.getRange(start, 2).setNumberFormat('yyyy-MM-dd');
  sh.getRange(start, 5).setNumberFormat('#,##0');
  _cloneValidationsForTopRow(sh, start, header.length);
  _ensureHeader(sh);

  return {
    ok: true,
    rowIndex: start,
    id: nextId,
    sheet: sh.getName(),
    url: _ss().getUrl(),
    written: {
      date: rowObj.date,
      category: rowObj.category,
      type: rowObj.type,
      amount: rowObj.amount,
      source: rowObj.source,
      user: rowObj.user,
      note: rowObj.note,
      month: rowObj.month,
      year: rowObj.year
    }
  };
}

/***** API ghi – có thêm phần vay/cho vay *****/
function ingest(message, user) {
  let parsed = null;

  try {
    parsed = callGeminiExtract(message, user); // từ file gemini.gs
  } catch (_) {}

  if (!parsed) {
    const t = _norm(message);
    const isThu = /\bthu\b/.test(t) || /\bnh[aạ]n\b/.test(t);
    const m = t.match(/(\d[\d\.]*\s*(?:k|tr)?)|(\d[\d\.]*)/);
    const amt = m ? parseVietnamCurrency(m[0]) : 0;
    parsed = {
      date: _toIsoDate(todayLocal()),
      type: isThu ? 'thu' : 'chi',
      amount: amt,
      category: '',
      source: '',
      user: user,
      note: message
    };
  }

  const normalized = normalizeRecord(parsed, user, message);

  // 1. Ghi thu/chi bình thường
  const writeResult = appendTransaction(normalized);

  // 2. Nếu liên quan vay / cho vay thì ghi thêm vào sheet vaycho vay
  const loanMeta = _detectLoanCreation(message, normalized);
  if (loanMeta) {
    const loanRes = appendLoanFromTransaction(normalized, loanMeta);
    writeResult.loan = loanRes;
  }

  return writeResult;
}

/***** REPORTS + LISTING *****/
function _rowsAsObjectsFrom(sh, startRow) {
  const header = _mkHeaderRow_();
  const last = sh.getLastRow();
  if (last < startRow) return [];
  const vals = sh
    .getRange(startRow, 1, last - startRow + 1, header.length)
    .getValues();
  return vals
    .filter(r => r.join('').trim() !== '')
    .map(r => Object.fromEntries(header.map((h, i) => [h, r[i]])));
}

function reportMonthFlexible(monthYYYYMM, focus) {
  const sh = _sheet();
  const rows = _rowsAsObjectsFrom(sh, CONFIG.DATA_START_ROW);
  const target = monthYYYYMM || currentMonthYM();
  const dCol = MAP_HEADER.date;
  const tCol = MAP_HEADER.type;
  const aCol = MAP_HEADER.amount;
  let thu = 0;
  let chi = 0;

  rows.forEach(x => {
    const d = _dateFromCell(x[dCol]);
    if (!d) return;
    if (_ymFromDate(d) !== target) return;
    const amt = Number(x[aCol]) || 0;
    const typ = String(x[tCol]).toLowerCase() === 'thu' ? 'thu' : 'chi';
    if (typ === 'thu') thu += amt;
    else chi += amt;
  });

  if (focus === 'thu') return { ok: true, month: target, kind: 'thu', total: thu };
  if (focus === 'chi') return { ok: true, month: target, kind: 'chi', total: chi };
  return { ok: true, month: target, totalThu: thu, totalChi: chi, net: thu - chi };
}

function listMonthEntries(monthYYYYMM, type, limit, mode) {
  const sh = _sheet();
  const rows = _rowsAsObjectsFrom(sh, CONFIG.DATA_START_ROW);
  const tCol = MAP_HEADER.type;
  const aCol = MAP_HEADER.amount;
  const dCol = MAP_HEADER.date;

  const items = [];
  rows.forEach(x => {
    const d = _dateFromCell(x[dCol]);
    if (!d) return;
    const ym = _ymFromDate(d);
    if (ym !== monthYYYYMM) return;
    const typ = String(x[tCol] || '').toLowerCase() === 'thu' ? 'thu' : 'chi';
    if (type && typ !== type) return;
    items.push({
      id: x[MAP_HEADER.id],
      date: _isoFromDate(d),
      category: x[MAP_HEADER.category] || '',
      type: typ,
      amount: Number(x[aCol]) || 0,
      source: x[MAP_HEADER.source] || '',
      user: x[MAP_HEADER.user] || '',
      note: x[MAP_HEADER.note] || ''
    });
  });

  if (mode === 'top') {
    items.sort((p, q) => (q.amount || 0) - (p.amount || 0));
  } else {
    items.sort((p, q) => (q.date > p.date ? 1 : q.date < p.date ? -1 : 0));
  }

  const lim = Math.max(1, Number(limit || 0)) || (mode === 'top' ? 5 : 50);
  const out = items.slice(0, lim);
  return {
    ok: true,
    month: monthYYYYMM,
    kind: type || 'all',
    mode: mode,
    limit: lim,
    count: out.length,
    totalFound: items.length,
    items: out
  };
}

function _isListIntent(textNorm) {
  if (/top\s*\d+/.test(textNorm)) return { mode: 'top' };
  if (/li[eê]t\s*k[eê]|danh\s*s[aá]ch|chi\s*ti[eê]t|list/.test(textNorm))
    return { mode: 'list' };
  return null;
}

function parseMonthVN(text) {
  const T = todayLocal();
  const n = _norm(text || '');
  let m = n.match(/(20\d{2})[\-\/\.\s]*(1[0-2]|0?[1-9])/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2);

  m = n.match(/(?:thang|thg|t)\s*(1[0-2]|0?[1-9])(?:\s*n[aă]m\s*(20\d{2}))?/);
  if (m) {
    const y = m[2] || String(T.getFullYear());
    const MM = ('0' + m[1]).slice(-2);
    return y + '-' + MM;
  }

  m = n.match(/\b(1[0-2]|0?[1-9])\b/);
  if (m) return T.getFullYear() + '-' + ('0' + m[1]).slice(-2);

  return currentMonthYM();
}

function reportByText(text) {
  const t = _norm(text || '');
  const ym = parseMonthVN(text);
  const listWant = _isListIntent(t);

  if (listWant) {
    let type = null;
    if (t.indexOf('thu') >= 0 && t.indexOf('chi') < 0) type = 'thu';
    if (t.indexOf('chi') >= 0 && t.indexOf('thu') < 0) type = 'chi';
    let n = null;
    const m = t.match(/top\s*(\d+)/);
    if (m) n = parseInt(m[1], 10);
    return listMonthEntries(ym, type, n, listWant.mode);
  }

  if (t.indexOf('thu') >= 0 && t.indexOf('chi') < 0)
    return reportMonthFlexible(ym, 'thu');
  if (t.indexOf('chi') >= 0 && t.indexOf('thu') < 0)
    return reportMonthFlexible(ym, 'chi');
  return reportMonthFlexible(ym, 'all');
}

/***** FIND / UPDATE / DELETE *****/
function _findRowById(id) {
  const sh = _sheet();
  const start = CONFIG.DATA_START_ROW;
  const idCol = 1;
  const last = sh.getLastRow();
  if (last < start) return -1;

  const vals = sh
    .getRange(start, idCol, Math.max(1, last - start + 1), 1)
    .getDisplayValues()
    .map(r => String(r[0]).trim());

  for (let i = 0; i < vals.length; i++) {
    const v = parseInt(vals[i].replace(/[^\d]/g, ''), 10);
    if (v === id) return start + i;
  }
  return -1;
}

function _parseKVUpdate(tail) {
  const map = {};
  const pairs = tail.split(/\s+(?=\w+ *=)/g);

  pairs.forEach(p => {
    const m = p.match(/^([a-zA-Z\u00C0-\u024F\u1E00-\u1EFF\. ]+)\s*=\s*(.+)$/);
    if (!m) return;
    const key = _norm(m[1]).replace(/\s+/g, '');
    const val = m[2].trim();

    if (/(loai|type)/.test(key))
      map.type = _norm(val).indexOf('thu') >= 0 ? 'thu' : 'chi';
    else if (/(danhmuc|category)/.test(key)) map.category = val;
    else if (/(tien|sotien|amount)/.test(key)) map.amount = parseVietnamCurrency(val);
    else if (/(nguon|source)/.test(key)) map.source = val;
    else if (/(nguoinhap|nguoi|user)/.test(key)) map.user = val;
    else if (/(ghichu|note)/.test(key)) map.note = val;
    else if (/(ngay|date)/.test(key)) {
      const d = makeLocalDate(val);
      map.dateObj = d;
      map.date = _toIsoDate(d);
      map.month = _toMonth(d);
      map.year = _toYear(d);
    }
  });

  return map;
}

function updateByText(id, tail, fallbackUser) {
  const sh = _sheet();
  const header = _mkHeaderRow_();
  const row = _findRowById(id);
  if (row < 0) throw new Error('Không tìm thấy ID: ' + id);

  const cur = sh.getRange(row, 1, 1, header.length).getValues()[0];
  const obj = Object.fromEntries(header.map((h, i) => [h, cur[i]]));

  const kv = _parseKVUpdate(tail);
  let ai = {};
  try {
    ai = callGeminiExtract(tail, fallbackUser);
  } catch (_) {}

  const lists = _lists();

  let dateObj =
    kv.dateObj ||
    (ai.date
      ? makeLocalDate(ai.date)
      : _dateFromCell(obj[MAP_HEADER.date]) || todayLocal());

  const type =
    kv.type ||
    (ai.type
      ? String(ai.type).toLowerCase().indexOf('thu') >= 0
        ? 'thu'
        : 'chi'
      : String(obj[MAP_HEADER.type] || 'chi').toLowerCase());

  const category = _closestInList(
    kv.category || ai.category || obj[MAP_HEADER.category] || '',
    lists.categories
  );

  // user: map email -> name luôn khi sửa
  const userRaw =
    kv.user || ai.user || obj[MAP_HEADER.user] || fallbackUser || '';
  const userMapped = _lookupUserDisplayName(userRaw);
  const user = _closestInList(userMapped, lists.users);

  const sourceRaw = kv.source || ai.source || obj[MAP_HEADER.source] || '';
  let source = _closestInList(sourceRaw, lists.sources);
  if (!lists.sources.some(x => _norm(x) === _norm(source))) {
    source = _transferNameFromList(lists.sources);
  }

  const amount =
    typeof kv.amount === 'number'
      ? kv.amount
      : typeof ai.amount === 'number'
      ? ai.amount
      : Number(obj[MAP_HEADER.amount]) || 0;

  const note =
    kv.note != null
      ? kv.note
      : ai.note != null
      ? ai.note
      : obj[MAP_HEADER.note] || '' ;

  const values = [
    obj[MAP_HEADER.id],
    dateObj,
    category,
    type,
    Number(amount || 0),
    source,
    user,
    note,
    _toMonth(dateObj),
    _toYear(dateObj)
  ];

  sh.getRange(row, 1, 1, values.length).setValues([values]);
  sh.getRange(row, 2).setNumberFormat('yyyy-MM-dd');
  sh.getRange(row, 5).setNumberFormat('#,##0');

  return {
    ok: true,
    id: id,
    updated: {
      date: _toIsoDate(dateObj),
      category: category,
      type: type,
      amount: Number(amount || 0),
      source: source,
      user: user,
      note: note,
      month: _toMonth(dateObj),
      year: _toYear(dateObj)
    },
    rowIndex: row
  };
}

function deleteById(id) {
  const sh = _sheet();
  const row = _findRowById(id);
  if (row < 0) throw new Error('Không tìm thấy ID: ' + id);
  sh.deleteRow(row);
  return { ok: true, deletedId: id, rowIndex: row };
}

/***** SMART ROUTER *****/
function smartHandle(message, user) {
  const textNorm = _norm(message || '');

  // xoá
  let m = textNorm.match(/xo[aá]\s*#?(\d+)/);
  if (m) return deleteById(Number(m[1]));

  // sửa
  m = textNorm.match(/s[ưu]a\s*#?(\d+)\s*(.*)$/);
  if (m) {
    const id = Number(m[1]);
    const tail = message.slice(m[0].indexOf(m[2])).trim();
    return updateByText(id, tail, user);
  }

  // báo cáo
  if (
    /(t[ôo]ng|thong|th[ôo]ng\s*k[êe]|b[áa]o\s*c[áa]o|top\s*\d+|li[eê]t\s*k[eê]|danh\s*s[aá]ch|chi\s*ti[eê]t|thu\/chi|thu chi)/.test(
      textNorm
    )
  ) {
    return reportByText(message);
  }

  // còn lại là ghi thu/chi
  return ingest(message, user);
}

/***** GET (UI / health) *****/
function doGet(e) {
  if (e && String(e.parameter.health || '') === '1') {
    return ContentService.createTextOutput('ok');
  }
  return HtmlService.createHtmlOutputFromFile('auth').setXFrameOptionsMode(
    HtmlService.XFrameOptionsMode.ALLOWALL
  );
}

/***** TOOL: clear validations *****/
function clearAllValidations() {
  const ss = _ss();
  const sh = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sh)
    throw new Error('Không tìm thấy sheet dữ liệu: ' + CONFIG.SHEET_NAME);
  const header = _mkHeaderRow_();
  const startRow = CONFIG.DATA_START_ROW || 3;
  const cols = header.length;
  const total = Math.max(1, sh.getMaxRows() - startRow + 1);
  sh.getRange(startRow, 1, total, cols).clearDataValidations();
}

/***** Sau đăng nhập: client gọi để lấy HTML index *****/
function renderApp() {
  return HtmlService.createHtmlOutputFromFile('index').getContent();
}
