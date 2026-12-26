const SHEET_TX = 'Transactions';
const SHEET_SETTINGS = 'Settings';
const SHEET_RULES = 'Rules';
const SHEET_RECURRING = 'Recurring';
const SECRET_TOKEN = '';
const PROP_SECRET_HASH = 'LEDGER_SECRET_HASH';
const PROP_SECRET_SALT = 'LEDGER_SECRET_SALT';
const PROP_SECRET_PLAIN = 'LEDGER_SECRET';
const AUTH_MAX_FAILS = 5;
const AUTH_LOCK_SECONDS = 300;
const AUTH_FAIL_CACHE_KEY = 'nyang_auth_fail_count';

function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let tx = ss.getSheetByName(SHEET_TX);
  if (!tx) {
    tx = ss.insertSheet(SHEET_TX);
    tx.appendRow(['id', 'date', 'time', 'type', 'amount', 'merchant', 'category', 'method', 'source', 'memo']);
    tx.setFrozenRows(1);
  }
  let st = ss.getSheetByName(SHEET_SETTINGS);
  if (!st) {
    st = ss.insertSheet(SHEET_SETTINGS);
    st.appendRow(['key', 'value']);
    st.appendRow(['budget', '1500000']);
    st.setFrozenRows(1);
  }
  let rl = ss.getSheetByName(SHEET_RULES);
  if (!rl) {
    rl = ss.insertSheet(SHEET_RULES);
    rl.appendRow(['merchantKeyword', 'category', 'updatedAt']);
    rl.setFrozenRows(1);
  }
  let rec = ss.getSheetByName(SHEET_RECURRING);
  if (!rec) {
    rec = ss.insertSheet(SHEET_RECURRING);
    rec.appendRow(['id', 'dayOfMonth', 'type', 'amount', 'merchant', 'category', 'method', 'memo', 'active', 'lastApplied']);
    rec.setFrozenRows(1);
  }
  return '초기화 완료!';
}

function sha256Hex_(input) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(input),
    Utilities.Charset.UTF_8
  );
  return bytes.map(b => ('0' + ((b < 0 ? b + 256 : b).toString(16))).slice(-2)).join('');
}

function safeEqual_(a, b) {
  const sa = String(a || '');
  const sb = String(b || '');
  let diff = sa.length ^ sb.length;
  const maxLen = Math.max(sa.length, sb.length);
  for (let i = 0; i < maxLen; i++) {
    diff |= (sa.charCodeAt(i) || 0) ^ (sb.charCodeAt(i) || 0);
  }
  return diff === 0;
}

function getScriptProps_() {
  return PropertiesService.getScriptProperties();
}

function isSecretConfigured_() {
  if (SECRET_TOKEN) return true;
  const props = getScriptProps_();
  const hash = String(props.getProperty(PROP_SECRET_HASH) || '').trim();
  const salt = String(props.getProperty(PROP_SECRET_SALT) || '').trim();
  if (hash && salt) return true;
  const plain = String(props.getProperty(PROP_SECRET_PLAIN) || '').trim();
  return Boolean(plain);
}

function verifySecret_(candidate) {
  const clean = String(candidate || '').trim();
  if (!clean) return false;
  const props = getScriptProps_();
  const hash = String(props.getProperty(PROP_SECRET_HASH) || '').trim();
  const salt = String(props.getProperty(PROP_SECRET_SALT) || '').trim();
  if (hash && salt) {
    return safeEqual_(sha256Hex_(salt + ':' + clean), hash);
  }
  const plain = String(props.getProperty(PROP_SECRET_PLAIN) || '').trim();
  if (plain) return safeEqual_(clean, plain);
  if (SECRET_TOKEN) return safeEqual_(clean, SECRET_TOKEN);
  return false;
}

function saveHashedSecret_(newSecret) {
  const clean = String(newSecret || '').trim();
  const salt = Utilities.getUuid();
  const hash = sha256Hex_(salt + ':' + clean);
  const props = getScriptProps_();
  props.setProperties({
    [PROP_SECRET_SALT]: salt,
    [PROP_SECRET_HASH]: hash
  });
  props.deleteProperty(PROP_SECRET_PLAIN);
}

function getAuthFailCount_() {
  try {
    const cache = CacheService.getScriptCache();
    return Number(cache.get(AUTH_FAIL_CACHE_KEY) || 0) || 0;
  } catch (e) {
    return 0;
  }
}

function recordAuthFailure_() {
  const next = getAuthFailCount_() + 1;
  try {
    CacheService.getScriptCache().put(AUTH_FAIL_CACHE_KEY, String(next), AUTH_LOCK_SECONDS);
  } catch (e) {}
  return next;
}

function clearAuthFailure_() {
  try {
    CacheService.getScriptCache().remove(AUTH_FAIL_CACHE_KEY);
  } catch (e) {}
}

function doGet(e) {
  const params = (e && e.parameter) || {};
  if (params.action === 'list') {
    return jsonResponse_({
      ok: false,
      locked: true,
      needsSetup: !isSecretConfigured_(),
      message: '비밀번호 인증(POST)이 필요합니다.'
    });
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('냥냥 가계부')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function apiCall(payload) {
  return handleApiRequest_(payload || {});
}

function doPost(e) {
  try {
    const body = e && e.postData && e.postData.contents
      ? JSON.parse(e.postData.contents)
      : {};
    return jsonResponse_(handleApiRequest_(body));
  } catch (err) {
    return jsonResponse_({ ok: false, message: String(err) });
  }
}

function handleApiRequest_(body) {
  try {
    const req = body || {};
    const action = req.action || 'ingest';

    if (action === 'authStatus') {
      return { ok: true, isSet: isSecretConfigured_() };
    }

    if (action === 'setupSecret') {
      if (isSecretConfigured_()) {
        return { ok: false, locked: true, message: '이미 비밀번호가 설정되어 있습니다.' };
      }
      const pw = String(req.newSecret || '').trim();
      if (pw.length < 4) {
        return { ok: false, locked: true, needsSetup: true, message: '비밀번호는 4자 이상 입력해 주세요.' };
      }
      saveHashedSecret_(pw);
      clearAuthFailure_();
      return getAllData_();
    }

    if (!isSecretConfigured_()) {
      return { ok: false, locked: true, needsSetup: true, message: '비밀번호를 먼저 설정해 주세요.' };
    }

    const fails = getAuthFailCount_();
    if (fails >= AUTH_MAX_FAILS) {
      return {
        ok: false,
        locked: true,
        rateLimited: true,
        message: '비밀번호를 5회 틀려 5분간 잠겼습니다. 잠시 후 다시 시도해 주세요.'
      };
    }

    if (!verifySecret_(req.secret)) {
      const nextFails = recordAuthFailure_();
      const rem = Math.max(0, AUTH_MAX_FAILS - nextFails);
      return {
        ok: false,
        locked: true,
        remainingAttempts: rem,
        rateLimited: rem === 0,
        message: rem > 0
          ? `비밀번호가 일치하지 않습니다. (남은 기회 ${rem}회)`
          : '비밀번호를 5회 틀려 5분간 잠겼습니다. 잠시 후 다시 시도해 주세요.'
      };
    }

    clearAuthFailure_();

    if (action === 'list') {
      return getAllData_();
    }

    if (action === 'changeSecret') {
      const newPw = String(req.newSecret || '').trim();
      if (newPw.length < 4) {
        return { ok: false, message: '새 비밀번호는 4자 이상 입력해 주세요.' };
      }
      saveHashedSecret_(newPw);
      return { ok: true, message: '비밀번호를 변경했어요.' };
    }

    if (action === 'ingest') {
      const rawText = String(req.rawText || '').trim();
      const source = req.source || detectSource(rawText);
      if (!rawText) {
        return { ok: false, message: '수신된 텍스트가 없습니다.' };
      }
      if (isAdText(rawText)) {
        return { ok: true, skipped: true, message: '광고/안내 문구라 건너뛰었어요.' };
      }
      const parsed = parsePaymentTextServer_(rawText, source);
      if (!parsed.amount || parsed.amount <= 0) {
        return { ok: false, message: '금액을 찾지 못했어요.', parsed };
      }
      const dup = isDuplicateTx_(parsed);
      if (dup && !req.allowDuplicate) {
        return {
          ok: true,
          skipped: true,
          message: `중복 건너뜀: ${parsed.merchant} ${parsed.amount.toLocaleString()}원`,
          tx: parsed
        };
      }
      const saved = appendTx_(parsed);
      return {
        ok: true,
        skipped: false,
        message: `기록 완료: ${saved.merchant} ${saved.amount.toLocaleString()}원 (${saved.category})`,
        tx: saved
      };
    }

    if (action === 'add') {
      const saved = appendTx_(req.tx || {});
      return { ok: true, tx: saved };
    }

    if (action === 'update') {
      const ok = updateTx_(req.tx || {});
      return { ok };
    }

    if (action === 'delete') {
      const ok = deleteTx_(req.id);
      return { ok };
    }

    if (action === 'setBudget') {
      setBudget_(Number(req.budget) || 0);
      return { ok: true, budget: Number(req.budget) || 0 };
    }

    if (action === 'setPaymentMethods') {
      const saved = setPaymentMethods_(req.paymentMethods);
      return { ok: true, paymentMethods: saved };
    }

    if (action === 'import') {
      const list = Array.isArray(req.transactions) ? req.transactions : [];
      const skipDuplicates = req.skipDuplicates !== false;
      return importTxs_(list, skipDuplicates, Boolean(req.skipReturnData), Boolean(req.updateExisting));
    }

    if (action === 'saveRecurring') {
      return saveRecurringItem_(req.item || {}, Boolean(req.applyNow));
    }

    if (action === 'deleteRecurring') {
      return deleteRecurringAndList_(req.id);
    }

    if (action === 'applyRecurring') {
      return applyRecurringAndList_(req.year, req.month, req.forceAll !== false);
    }

    return { ok: false, message: '알 수 없는 action입니다.' };
  } catch (err) {
    return { ok: false, message: String(err) };
  }
}

function getAllData_(skipAutoRecurring) {
  ensureSheets_();
  if (!skipAutoRecurring) {
    const now = new Date();
    const y = Number(Utilities.formatDate(now, 'Asia/Seoul', 'yyyy'));
    const m = Number(Utilities.formatDate(now, 'Asia/Seoul', 'MM'));
    try {
      applyRecurringForMonth_(y, m, false);
    } catch (e) {}
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const txSheet = ss.getSheetByName(SHEET_TX);
  const rows = txSheet.getDataRange().getValues();
  const transactions = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const hasContent = Boolean(r[0] || r[1] || r[4] || r[5]);
    if (!hasContent) continue;
    let id = String(r[0] || '').trim();
    if (!id) {
      id = 'tx_sheet_' + Date.now() + '_' + i;
      try {
        txSheet.getRange(i + 1, 1).setValue(id);
      } catch (e) {}
    }
    transactions.push({
      id,
      date: formatDateValue(r[1]),
      time: formatTimeValue(r[2]),
      type: String(r[3] || 'expense'),
      amount: Number(r[4]) || 0,
      merchant: String(r[5] || ''),
      category: String(r[6] || '기타'),
      method: String(r[7] || ''),
      source: String(r[8] || 'manual'),
      memo: String(r[9] || '')
    });
  }
  transactions.sort((a, b) => (b.date + b.time).localeCompare(a.date + a.time));
  const sheetUrl = typeof ss.getUrl === 'function' ? ss.getUrl() : '';
  return {
    ok: true,
    budget: getBudget_(),
    sheetUrl,
    transactions,
    recurring: getRecurringList_(),
    paymentMethods: getPaymentMethods_()
  };
}

function getRecurringList_() {
  ensureSheets_();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_RECURRING);
  const rows = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0]) continue;
    const rawActive = r[8];
    const active = rawActive === true || String(rawActive).toLowerCase() === 'true' || rawActive === 1 || rawActive === '';
    list.push({
      id: String(r[0]),
      dayOfMonth: Math.max(1, Math.min(31, Number(r[1]) || 1)),
      type: r[2] === 'income' ? 'income' : 'expense',
      amount: Number(r[3]) || 0,
      merchant: String(r[4] || ''),
      category: String(r[5] || '기타'),
      method: String(r[6] || '자동이체'),
      memo: String(r[7] || ''),
      active,
      lastApplied: String(r[9] || '').trim()
    });
  }
  list.sort((a, b) => a.dayOfMonth - b.dayOfMonth);
  return list;
}

function saveRecurringItem_(item, applyNow) {
  ensureSheets_();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_RECURRING);
  const rows = sheet.getDataRange().getValues();
  const id = String(item.id || ('rec_' + Date.now())).trim();
  const dayOfMonth = Math.max(1, Math.min(31, Math.round(Number(item.dayOfMonth) || 1)));
  const type = item.type === 'income' ? 'income' : 'expense';
  const amount = Math.round(Number(item.amount) || 0);
  const merchant = String(item.merchant || '').trim();
  const category = String(item.category || (type === 'income' ? '급여·수입' : '기타')).trim();
  const method = String(item.method || '자동이체').trim();
  const memo = String(item.memo || '').trim();
  const active = item.active !== false;

  let existingLastApplied = String(item.lastApplied || '').trim();
  let updatedRowIdx = -1;
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === id) {
      if (!existingLastApplied) existingLastApplied = String(rows[i][9] || '').trim();
      updatedRowIdx = i + 1;
      break;
    }
  }

  const rowValues = [id, dayOfMonth, type, amount, merchant, category, method, memo, active, existingLastApplied];
  if (updatedRowIdx > 0) {
    sheet.getRange(updatedRowIdx, 1, 1, 10).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }

  let added = 0;
  if (applyNow && active && amount > 0 && merchant) {
    const now = new Date();
    const y = Number(Utilities.formatDate(now, 'Asia/Seoul', 'yyyy'));
    const m = Number(Utilities.formatDate(now, 'Asia/Seoul', 'MM'));
    added = applyRecurringForMonth_(y, m, true, id);
  }

  const latest = getAllData_(true);
  return { ok: true, added, ...latest };
}

function deleteRecurringItem_(id) {
  if (!id) return false;
  ensureSheets_();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_RECURRING);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return true;
    }
  }
  return false;
}

function deleteRecurringAndList_(id) {
  const ok = deleteRecurringItem_(id);
  return { ok, recurring: getRecurringList_() };
}

function applyRecurringAndList_(year, month, forceAll) {
  const now = new Date();
  const y = Number(year) || Number(Utilities.formatDate(now, 'Asia/Seoul', 'yyyy'));
  const m = Number(month) || Number(Utilities.formatDate(now, 'Asia/Seoul', 'MM'));
  const added = applyRecurringForMonth_(y, m, forceAll !== false);
  const latest = getAllData_(true);
  return { ok: true, added, ...latest };
}

function applyRecurringForMonth_(year, month, forceAll, onlyRuleId) {
  ensureSheets_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const recSheet = ss.getSheetByName(SHEET_RECURRING);
  const txSheet = ss.getSheetByName(SHEET_TX);
  const recRows = recSheet.getDataRange().getValues();
  if (recRows.length <= 1) return 0;

  const ym = `${year}-${String(month).padStart(2, '0')}`;
  const daysInMonth = new Date(year, month, 0).getDate();
  const now = new Date();
  const nowYm = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM');
  const nowDay = Number(Utilities.formatDate(now, 'Asia/Seoul', 'dd'));

  const txRows = txSheet.getDataRange().getValues();
  const existingIds = new Set();
  for (let i = 1; i < txRows.length; i++) {
    if (txRows[i][0]) existingIds.add(String(txRows[i][0]));
  }

  const rowsToWrite = [];
  const appliedRecRowNums = [];

  for (let i = 1; i < recRows.length; i++) {
    const r = recRows[i];
    const id = String(r[0] || '').trim();
    if (!id) continue;
    if (onlyRuleId && id !== String(onlyRuleId)) continue;
    const rawActive = r[8];
    const active = rawActive === true || String(rawActive).toLowerCase() === 'true' || rawActive === 1 || rawActive === '';
    if (!active) continue;

    const amount = Math.round(Number(r[3]) || 0);
    const merchant = String(r[4] || '').trim();
    if (amount <= 0 || !merchant) continue;

    const lastApplied = String(r[9] || '').trim();
    if (lastApplied === ym) continue;
    if (!forceAll && lastApplied >= ym) continue;

    const dayOfMonth = Math.max(1, Math.min(31, Number(r[1]) || 1));
    const clampedDay = Math.min(dayOfMonth, daysInMonth);

    if (!forceAll && ym === nowYm && nowDay < clampedDay) continue;
    if (!forceAll && ym > nowYm) continue;

    const txId = `tx_rec_${id}_${ym}`;
    if (existingIds.has(txId)) {
      if (!lastApplied || ym > lastApplied) appliedRecRowNums.push(i + 1);
      continue;
    }

    const type = r[2] === 'income' ? 'income' : 'expense';
    const category = String(r[5] || (type === 'income' ? '급여·수입' : '기타')).trim();
    const method = String(r[6] || '자동이체').trim();
    const memo = String(r[7] || '').trim();
    const dateStr = `${ym}-${String(clampedDay).padStart(2, '0')}`;

    rowsToWrite.push([txId, dateStr, '09:00', type, amount, merchant, category, method, 'recurring', memo]);
    if (!lastApplied || ym > lastApplied) appliedRecRowNums.push(i + 1);
  }

  if (rowsToWrite.length > 0) {
    const startRow = txSheet.getLastRow() + 1;
    txSheet.getRange(startRow, 1, rowsToWrite.length, 10).setValues(rowsToWrite);
  }
  for (let j = 0; j < appliedRecRowNums.length; j++) {
    recSheet.getRange(appliedRecRowNums[j], 10).setValue(ym);
  }
  return rowsToWrite.length;
}

function importTxs_(list, skipDuplicates, skipReturnData, updateExisting) {
  ensureSheets_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_TX);
  const rulesSheet = ss.getSheetByName(SHEET_RULES);

  const rules = [];
  if (rulesSheet) {
    const rRows = rulesSheet.getDataRange().getValues();
    for (let i = 1; i < rRows.length; i++) {
      const kw = String(rRows[i][0] || '').trim().toLowerCase();
      const cat = String(rRows[i][1] || '').trim();
      if (kw && cat) rules.push({ kw, cat });
    }
  }
  const matchRule = (merchant) => {
    const target = String(merchant || '').trim().toLowerCase();
    if (!target || !rules.length) return '';
    for (let i = 0; i < rules.length; i++) {
      if (target.includes(rules[i].kw) || rules[i].kw.includes(target)) return rules[i].cat;
    }
    return '';
  };

  const txRows = (skipDuplicates || updateExisting) ? sheet.getDataRange().getValues() : [];
  const seenKeys = new Set();
  const exactQueue = new Map();
  const looseImportQueue = new Map();
  const usedRowIdx = new Set();

  if (skipDuplicates || updateExisting) {
    for (let i = 1; i < txRows.length; i++) {
      const r = txRows[i];
      if (!r[0] && !r[1] && !r[4] && !r[5]) continue;
      const d = formatDateValue(r[1]);
      const tp = String(r[3] || 'expense');
      const amt = Math.round(Number(r[4]) || 0);
      const pref = String(r[5] || '').trim().slice(0, 3);
      const exactKey = `${d}|${amt}|${tp}|${pref}`;
      seenKeys.add(exactKey);
      if (updateExisting) {
        if (!exactQueue.has(exactKey)) exactQueue.set(exactKey, []);
        exactQueue.get(exactKey).push(i);
        const src = String(r[8] || '').trim();
        if (src === 'import' || src === '') {
          const looseKey = `${d}|${amt}`;
          if (!looseImportQueue.has(looseKey)) looseImportQueue.set(looseKey, []);
          looseImportQueue.get(looseKey).push(i);
        }
      }
    }
  }

  const popUnused = (map, key) => {
    const arr = map.get(key);
    if (!arr) return -1;
    while (arr.length > 0) {
      const idx = arr.shift();
      if (!usedRowIdx.has(idx)) return idx;
    }
    return -1;
  };

  const now = new Date();
  const baseTs = now.getTime();
  const todayDate = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd');
  const rowsToWrite = [];
  let skipped = 0;
  let updated = 0;
  let dirtyExisting = false;

  for (let i = 0; i < list.length; i++) {
    const raw = list[i] || {};
    const amount = Math.round(Number(raw.amount) || 0);
    if (amount <= 0) {
      skipped++;
      continue;
    }
    const date = String(raw.date || todayDate).trim() || todayDate;
    const time = formatTimeValue(raw.time || '') || '00:00';
    const merchant = String(raw.merchant || '결제 내역').trim().slice(0, 40) || '결제 내역';
    let category = String(raw.category || '').trim();
    let type = ['expense', 'income', 'refund'].includes(raw.type) ? raw.type : 'expense';
    if (category === '급여·수입' || /^(월급|급여)$/.test(merchant)) {
      type = 'income';
      category = '급여·수입';
    }
    if (!category || category === '기타') {
      const ruleCat = matchRule(merchant);
      if (ruleCat) category = ruleCat;
    }
    if (!category) category = '기타';
    const method = String(raw.method || '카드결제').trim() || '카드결제';
    const source = String(raw.source || 'import').trim() || 'import';
    const memo = String(raw.memo || '').trim();

    const dedupKey = `${date}|${amount}|${type}|${merchant.slice(0, 3)}`;

    if (updateExisting) {
      let matchIdx = popUnused(exactQueue, dedupKey);
      if (matchIdx < 0) {
        matchIdx = popUnused(looseImportQueue, `${date}|${amount}`);
      }
      if (matchIdx >= 1) {
        usedRowIdx.add(matchIdx);
        const existingRow = txRows[matchIdx];
        const keepId = String(existingRow[0] || '').trim() || ('tx_imp_' + baseTs + '_' + i);
        const keepTime = formatTimeValue(existingRow[2]) || time;
        const keepMemo = memo || String(existingRow[9] || '').trim();
        txRows[matchIdx] = [keepId, date, keepTime, type, amount, merchant, category, method, source, keepMemo];
        dirtyExisting = true;
        updated++;
        continue;
      }
    } else if (skipDuplicates && seenKeys.has(dedupKey)) {
      skipped++;
      continue;
    }
    seenKeys.add(dedupKey);

    const id = raw.id || ('tx_imp_' + baseTs + '_' + i);
    rowsToWrite.push([id, date, time, type, amount, merchant, category, method, source, memo]);
  }

  if (dirtyExisting && txRows.length > 1) {
    sheet.getRange(2, 1, txRows.length - 1, 10).setValues(txRows.slice(1));
  }

  if (rowsToWrite.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, rowsToWrite.length, 10).setValues(rowsToWrite);
  }

  if (skipReturnData) {
    return {
      ok: true,
      added: rowsToWrite.length,
      updated,
      skipped
    };
  }

  const latest = getAllData_(true);
  return {
    ok: true,
    added: rowsToWrite.length,
    updated,
    skipped,
    budget: latest.budget,
    sheetUrl: latest.sheetUrl,
    transactions: latest.transactions,
    recurring: latest.recurring,
    paymentMethods: latest.paymentMethods
  };
}

function appendTx_(tx) {
  ensureSheets_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_TX);
  const now = new Date();
  const item = {
    id: tx.id || ('tx_' + now.getTime()),
    date: tx.date || Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd'),
    time: tx.time || Utilities.formatDate(now, 'Asia/Seoul', 'HH:mm'),
    type: tx.type || 'expense',
    amount: Number(tx.amount) || 0,
    merchant: String(tx.merchant || '결제 내역'),
    category: String(tx.category || '기타'),
    method: String(tx.method || '카드결제'),
    source: String(tx.source || 'ocr'),
    memo: String(tx.memo || '')
  };
  sheet.appendRow([item.id, item.date, item.time, item.type, item.amount, item.merchant, item.category, item.method, item.source, item.memo]);
  return item;
}

function updateTx_(tx) {
  if (!tx.id) return false;
  ensureSheets_();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_TX);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(tx.id)) {
      const merchant = String(tx.merchant || '').trim();
      const category = String(tx.category || '기타').trim();
      sheet.getRange(i + 1, 1, 1, 10).setValues([[
        tx.id, tx.date || rows[i][1], tx.time || rows[i][2], tx.type || rows[i][3],
        Number(tx.amount) || 0, merchant, category,
        tx.method || '', tx.source || rows[i][8], tx.memo || ''
      ]]);
      if (merchant && merchant !== '결제 내역' && category && category !== '기타') {
        saveRule_(merchant, category);
      }
      return true;
    }
  }
  return false;
}

function deleteTx_(id) {
  if (!id) return false;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_TX);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return true;
    }
  }
  return false;
}

function getBudget_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === 'budget') return Number(rows[i][1]) || 1500000;
  }
  return 1500000;
}

function setBudget_(val) {
  ensureSheets_();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === 'budget') {
      sheet.getRange(i + 1, 2).setValue(val);
      return true;
    }
  }
  sheet.appendRow(['budget', val]);
  return true;
}

const DEFAULT_PAYMENT_METHODS_ = ['신한카드', '국민카드', '롯데카드', '현금', '행복페이', '새마을금고', '체크카드', '자동이체'];

function getPaymentMethods_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  if (!sheet) return DEFAULT_PAYMENT_METHODS_.slice();
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === 'paymentMethods') {
      try {
        const parsed = JSON.parse(String(rows[i][1] || '[]'));
        if (Array.isArray(parsed) && parsed.length > 0) {
          return parsed.map(v => String(v || '').trim()).filter(Boolean);
        }
      } catch (e) {}
    }
  }
  return DEFAULT_PAYMENT_METHODS_.slice();
}

function setPaymentMethods_(list) {
  ensureSheets_();
  const clean = [];
  const seen = new Set();
  const arr = Array.isArray(list) ? list : [];
  for (let i = 0; i < arr.length; i++) {
    const item = String(arr[i] || '').trim().slice(0, 24);
    if (item && !seen.has(item)) {
      seen.add(item);
      clean.push(item);
      if (clean.length >= 30) break;
    }
  }
  const finalList = clean.length > 0 ? clean : DEFAULT_PAYMENT_METHODS_.slice();
  const serialized = JSON.stringify(finalList);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === 'paymentMethods') {
      sheet.getRange(i + 1, 2).setValue(serialized);
      return finalList;
    }
  }
  sheet.appendRow(['paymentMethods', serialized]);
  return finalList;
}

function saveRule_(merchant, category) {
  ensureSheets_();
  const key = String(merchant || '').trim().toLowerCase();
  if (!key || key.length < 2) return;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_RULES);
  const rows = sheet.getDataRange().getValues();
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim().toLowerCase() === key) {
      sheet.getRange(i + 1, 2, 1, 2).setValues([[category, nowStr]]);
      return;
    }
  }
  sheet.appendRow([merchant.trim(), category, nowStr]);
}

function findRuleCategory_(merchant) {
  ensureSheets_();
  const target = String(merchant || '').trim().toLowerCase();
  if (!target) return '';
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_RULES);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const kw = String(rows[i][0] || '').trim().toLowerCase();
    const cat = String(rows[i][1] || '').trim();
    if (kw && cat && (target.includes(kw) || kw.includes(target))) {
      return cat;
    }
  }
  return '';
}

function isAdText(text) {
  const s = String(text || '');
  if (/\(광고\)|\[광고\]|무료거부|무료수신거부|수신거부|이벤트\s*안내|혜택\s*안내|쿠폰\s*도착/.test(s)) {
    if (!/승인|결제|출금|입금|취소/.test(s)) return true;
  }
  return false;
}

function isDuplicateTx_(parsed) {
  const data = getAllData_(true).transactions;
  const prefix = (parsed.merchant || '').slice(0, 3);
  return data.some(t =>
    t.date === parsed.date &&
    Number(t.amount) === Number(parsed.amount) &&
    t.type === parsed.type &&
    (prefix ? (t.merchant || '').includes(prefix) : true)
  );
}

function detectSource(text) {
  if (/apple\s*pay/i.test(text)) return 'applepay';
  if (text.includes('[Web발신]') || text.includes('발신')) return 'sms';
  return 'ocr';
}

function parsePaymentTextServer_(raw, forcedSource) {
  const text = String(raw || '').trim();
  const now = new Date();
  const source = forcedSource || detectSource(text);

  let type = 'expense';
  if (/취소|환불|승인취소|결제취소/.test(text)) type = 'refund';
  else if (/입금|급여|송금받음/.test(text)) type = 'income';

  const lines = text.split(/\n+/).map(s => s.trim()).filter(Boolean);

  let amount = 0;
  let amountLineIdx = -1;
  for (let i = 0; i < lines.length; i++) {
    if (/누적|잔액|총\s*금액|한도/.test(lines[i])) continue;
    const m = lines[i].match(/([0-9][0-9,]{0,11})\s*원/);
    if (m) {
      amount = Number(m[1].replace(/,/g, '')) || 0;
      amountLineIdx = i;
      break;
    }
  }
  if (!amount) {
    for (let i = 0; i < lines.length; i++) {
      if (/누적|잔액|총\s*금액|한도/.test(lines[i])) continue;
      const m = lines[i].match(/(?:출금|입금|결제|승인)\s*([0-9][0-9,]{2,11})/);
      if (m) {
        amount = Number(m[1].replace(/,/g, '')) || 0;
        amountLineIdx = i;
        break;
      }
    }
  }
  if (!amount) {
    const amtMatch = text.match(/([0-9][0-9,]{0,11})\s*원/);
    if (amtMatch) amount = Number(amtMatch[1].replace(/,/g, '')) || 0;
  }

  let method = '카드결제';
  const cardMatch =
    text.match(/(신한카드|현대카드|삼성카드|국민카드|KB국민|하나카드|우리카드|롯데카드|NH농협|카카오페이|네이버페이|토스페이|애플페이|Apple\s*Pay)/i) ||
    text.match(/(iM뱅크|아이엠뱅크|대구은행|카카오뱅크|토스뱅크|케이뱅크|신한은행|국민은행|우리은행|하나은행|농협은행|기업은행|IBK기업)/i);
  if (cardMatch) method = cardMatch[1];

  let date = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd');
  const fullDate = text.match(/(20\d{2})[.\-\/](\d{1,2})[.\-\/](\d{1,2})/);
  const korDate = text.match(/(\d{1,2})월\s*(\d{1,2})일/);
  const shortDate = text.match(/(\d{1,2})[\/.](\d{1,2})/);
  if (fullDate) {
    date = `${fullDate[1]}-${String(fullDate[2]).padStart(2, '0')}-${String(fullDate[3]).padStart(2, '0')}`;
  } else if (korDate) {
    date = `${now.getFullYear()}-${String(korDate[1]).padStart(2, '0')}-${String(korDate[2]).padStart(2, '0')}`;
  } else if (shortDate) {
    const mm = Number(shortDate[1]), dd = Number(shortDate[2]);
    if (mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31) {
      date = `${now.getFullYear()}-${String(mm).padStart(2, '0')}-${String(dd).padStart(2, '0')}`;
    }
  }

  let time = Utilities.formatDate(now, 'Asia/Seoul', 'HH:mm');
  const tm = text.match(/(\d{1,2}:\d{2})/);
  if (tm) time = tm[1].padStart(5, '0');

  const isNoise = (s) => {
    if (!s || s.length < 2) return true;
    if (/^[-•·*]?\s*(승인금액|결제금액|이용금액|거래금액|출금금액|입금금액|승인일시|결제일시|이용일시|거래일시|승인번호|카드번호|누적금액|이용카드|결제수단|할부|일시불)\s*[:：]?$/.test(s)) return true;
    if (/^(SKT|KT|LG\s*U\+|LGU\+|LTE|5G|3G|Wi-?Fi|지금|방금|\d+분\s*전|없음|끔|켬|알림|오늘|어제|iM\s*Bank)$/i.test(s)) return true;
    if (/^(SKT|KT|LG\s*U\+|LGU\+)\b/i.test(s) && /(LTE|5G|3G|\d{1,3}%?$)/i.test(s)) return true;
    if (/^(LTE|5G|3G|Wi-?Fi)\s+\d{1,3}%?$/i.test(s)) return true;
    if (/^[-+]?\d+(\s+[-+]?\d+)*$/.test(s)) return true;
    if (/^\d+%$/.test(s)) return true;
    if (/^\d{1,2}월\s*\d{1,2}일(\s*\([월화수목금토일]\))?$/.test(s)) return true;
    if (/^\d{1,2}:\d{2}(:\d{2})?$/.test(s)) return true;
    if (/^\d{1,2}[\/.\-]\d{1,2}(\s+\d{1,2}:\d{2}(:\d{2})?)?$/.test(s)) return true;
    if (/^\d{4}[.\-\/]\d{1,2}[.\-\/]\d{1,2}/.test(s)) return true;
    if (/^\d+[*]+\d+$/.test(s)) return true;
    if (/^(출금|입금|승인|결제|취소|환불|일시불|할부|상세내역|타임라인|전체|소식|영수증|결제정보|승인상태|승인번호|누적금액|이용횟수|총\s*금액|알림센터|결제완료|결제\s*완료|병원\s*\/?\s*약국|병원\s*\/|약국|[0-9,]+원|[<>Q]+)$/.test(s)) return true;
    if (/^(iM뱅크|아이엠뱅크|대구은행|카카오뱅크|토스뱅크|케이뱅크|신한은행|국민은행|우리은행|하나은행|농협은행|기업은행|신한카드|현대카드|삼성카드|국민카드|하나카드|우리카드|롯데카드|카카오페이|네이버페이|토스페이|토스|신한\s*SOL페이|KB\s*Pay)$/i.test(s)) return true;
    if (/잔액|누적금액|페이팡팡|알아보세요|이용현황|자주\s*쓰세요|추가\s*혜택|본인\s*\d|The\s*More|\d{4,}\*+\d+/.test(s)) return true;
    if (/^(iM뱅크|신한은행|신한카드|국민은행|국민카드|우리은행|하나은행|농협은행|카카오뱅크|토스뱅크|현대카드|삼성카드|롯데카드)\b/.test(s) && /(\d{1,2}[\/.]\d{1,2}|\d{1,2}:\d{2}|\*+)/.test(s)) return true;
    if (/^\[?Web발신\]?$/i.test(s)) return true;
    if (/^(iM뱅크|아이엠뱅크|대구은행|신한은행|신한카드|국민은행|국민카드|KB국민|우리은행|우리카드|하나은행|하나카드|농협은행|NH농협|카카오뱅크|토스뱅크|케이뱅크|기업은행|IBK기업|현대카드|삼성카드|롯데카드|카카오페이|네이버페이|토스페이)(?:\(\d+\))?\s*(?:승인|승인취소|결제|결제완료|결제취소|출금|입금|취소|체크|신용|알림)/.test(s)) return true;
    if (/^(출금|입금|결제|승인)\s*[0-9,]+/.test(s)) return true;
    return false;
  };

  let merchant = '';
  const labelMatch = text.match(/(?:이용\s*가맹점|가맹점명?|사용처|거래처|결제처|상호명?|받는\s*분|보낸\s*분|적요)\s*[:：]\s*([^\n]+)/);
  if (labelMatch && labelMatch[1].trim() && !isNoise(labelMatch[1].trim())) {
    merchant = labelMatch[1].trim();
  }
  if (!merchant) {
    for (let i = 0; i < lines.length - 1; i++) {
      if (/^[-•·*]?\s*(이용\s*가맹점|가맹점명?|사용처|거래처|결제처|상호명?|받는\s*분|보낸\s*분)\s*[:：]?$/.test(lines[i])) {
        if (!isNoise(lines[i + 1])) {
          merchant = lines[i + 1];
          break;
        }
      }
    }
  }
  if (!merchant && amountLineIdx >= 0) {
    const beforeAmt = lines[amountLineIdx]
      .replace(/([0-9][0-9,]{0,11})\s*원.*$/, '')
      .replace(/^[-•·*]?\s*(출금|입금|결제|승인)\s*/, '')
      .trim();
    if (beforeAmt && !isNoise(beforeAmt)) merchant = beforeAmt;
  }
  if (!merchant && amountLineIdx >= 0) {
    for (let i = amountLineIdx - 1; i >= Math.max(0, amountLineIdx - 2); i--) {
      if (!isNoise(lines[i])) {
        merchant = lines[i];
        break;
      }
    }
  }
  if (!merchant && amountLineIdx >= 0) {
    for (let i = amountLineIdx + 1; i <= Math.min(lines.length - 1, amountLineIdx + 6); i++) {
      if (!isNoise(lines[i])) {
        merchant = lines[i];
        break;
      }
    }
  }
  if (!merchant) {
    const cand = lines.find(l => !isNoise(l));
    if (cand) merchant = cand;
  }
  if (!merchant) merchant = '결제 내역';
  merchant = merchant.replace(/(\.{2,}|…)+$/g, '').trim().slice(0, 30) || '결제 내역';

  let category = findRuleCategory_(merchant);
  if (!category) {
    if (type === 'income') category = '급여·수입';
    else if (/병원|약국|의원|치과|내과|이비인후과|소아과|한의원|피부과|안과|정형외과/.test(merchant)) category = '병원·의료';
    else if (/스타벅스|투썸|메가커피|컴포즈|카페|이디야|폴바셋|빽다방|할리스|공차|커피|베이커리|빵집|디저트/.test(merchant)) category = '카페';
    else if (/배달의민족|요기요|쿠팡이츠|식당|김밥|국밥|치킨|피자|온기정|횟집|분식|버거|맥도날드|롯데리아|버거킹|서브웨이|고기|삼겹|초밥|라멘|짜장|짬뽕|한식|중식|일식|양식/.test(merchant)) category = '식비';
    else if (/GS25|CU|세븐일레븐|이마트|홈플러스|롯데마트|마트|편의점/.test(merchant)) category = '편의점·마트';
    else if (/교통|지하철|버스|택시|카카오T|KTX|코레일|주유소|주차장|하이패스/.test(merchant)) category = '교통';
    else if (/미용|헤어|네일|피부관리|바버샵|이발|살롱/.test(merchant)) category = '미용';
    else if (/메가박스|CGV|롯데시네마|영화|공연|전시|티켓|인터파크|볼링|노래방|오락|헬스|필라테스/.test(merchant)) category = '문화생활';
    else if (/다이소|생활용품|세제|생필품|고양이간식|펫샵|반려/.test(merchant)) category = '생필품';
    else if (/축의금|부의금|경조사|선물|꽃집|플라워/.test(merchant)) category = '선물·경조사';
    else if (/전기요금|수도요금|가스요금|관리비|공과금|주민세|재산세|자동차세|국세|지방세|보험/.test(merchant)) category = '공과금';
    else if (/학원|강의|서점|교보문고|알라딘|예스24|교육|수강/.test(merchant)) category = '교육';
    else if (/쿠팡|무신사|올리브영|네이버쇼핑|유니클로|자라|백화점/.test(merchant)) category = '쇼핑';
    else if (/넷플릭스|유튜브|SKT|KT|LG U\+|통신|멜론|스포티파이|구독|제미나이|우주패스/.test(merchant)) category = '구독·통신';
    else category = '기타';
  }

  return {
    id: 'tx_' + now.getTime(),
    date, time, type, amount, merchant, category, method, source,
    memo: ''
  };
}

function formatDateValue(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd');
  return String(v || '');
}

function formatTimeValue(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'HH:mm');
  const s = String(v || '').trim();
  const m = s.match(/(\d{1,2}:\d{2})/);
  return m ? m[1].padStart(5, '0') : s;
}

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (
    !ss.getSheetByName(SHEET_TX) ||
    !ss.getSheetByName(SHEET_SETTINGS) ||
    !ss.getSheetByName(SHEET_RULES) ||
    !ss.getSheetByName(SHEET_RECURRING)
  ) {
    setupSheet();
  }
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
