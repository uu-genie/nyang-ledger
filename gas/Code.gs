const SHEET_TX = 'Transactions';
const SHEET_SETTINGS = 'Settings';
const SHEET_RULES = 'Rules';
const SHEET_RECURRING = 'Recurring';
const SECRET_TOKEN = '';
const PROP_SECRET_HASH = 'LEDGER_SECRET_HASH';
const PROP_SECRET_SALT = 'LEDGER_SECRET_SALT';
const PROP_SECRET_PLAIN = 'LEDGER_SECRET';
const PROP_NAVER_CLIENT_ID = 'NAVER_CLIENT_ID';
const PROP_NAVER_CLIENT_SECRET = 'NAVER_CLIENT_SECRET';
const PROP_KAKAO_REST_KEY = 'KAKAO_REST_KEY';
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

function authorizeExternalApi() {
  UrlFetchApp.fetch('https://dapi.kakao.com/v2/local/search/keyword.json?query=test', {
    method: 'get',
    muteHttpExceptions: true
  });
  return '외부 연결 권한 허용 완료!';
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
      const parsedList = parsePaymentTextsServer_(rawText, source);
      if (!parsedList.length) {
        const fallback = parsePaymentTextServer_(rawText, source);
        return { ok: false, message: '금액을 찾지 못했어요.', parsed: fallback };
      }

      const existingList = getAllData_(true).transactions.slice();
      const savedList = [];
      const skippedList = [];
      const baseTs = Date.now();

      for (let i = 0; i < parsedList.length; i++) {
        const item = parsedList[i];
        if (!item || !item.amount || item.amount <= 0) continue;
        const dup = isDuplicateTx_(item, existingList);
        if (dup && !req.allowDuplicate) {
          skippedList.push(item);
          continue;
        }
        const toSave = Object.assign({}, item, {
          id: parsedList.length > 1 ? ('tx_' + baseTs + '_' + i) : item.id
        });
        delete toSave._hasExplicitTime;
        delete toSave._categorySource;
        const saved = appendTx_(toSave);
        savedList.push(saved);
        existingList.push(saved);
      }

      if (savedList.length === 0 && skippedList.length > 0) {
        const first = skippedList[0];
        return {
          ok: true,
          skipped: true,
          addedCount: 0,
          skippedCount: skippedList.length,
          message: skippedList.length === 1
            ? `중복 건너뜀: ${first.merchant} ${first.amount.toLocaleString()}원`
            : `모두 중복이라 건너뛰었어요 (${skippedList.length}건)`,
          tx: first,
          transactions: []
        };
      }

      if (savedList.length === 1 && skippedList.length === 0) {
        const saved = savedList[0];
        const firstSrc = parsedList.find(p => p && p.merchant === saved.merchant && p.amount === saved.amount);
        let catTag = saved.category;
        if (firstSrc && firstSrc._categorySource === 'kakao') catTag = `${saved.category} · 카카오맵`;
        else if (firstSrc && firstSrc._categorySource === 'naver') catTag = `${saved.category} · 네이버지도`;
        return {
          ok: true,
          skipped: false,
          addedCount: 1,
          skippedCount: 0,
          message: `기록 완료: ${saved.merchant} ${saved.amount.toLocaleString()}원 (${catTag})`,
          tx: saved,
          transactions: savedList
        };
      }

      const preview = savedList
        .slice(0, 3)
        .map(s => `${s.merchant} ${s.amount.toLocaleString()}원`)
        .join(', ');
      const extra = savedList.length > 3 ? ` 외 ${savedList.length - 3}건` : '';
      const skipNote = skippedList.length > 0 ? ` (중복 ${skippedList.length}건 제외)` : '';
      return {
        ok: true,
        skipped: false,
        addedCount: savedList.length,
        skippedCount: skippedList.length,
        message: `${savedList.length}건 기록 완료${skipNote}: ${preview}${extra}`,
        tx: savedList[0],
        transactions: savedList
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

    if (action === 'setCardTargets') {
      const saved = setCardTargets_(req.cardTargets);
      return { ok: true, cardTargets: saved };
    }

    if (action === 'setFixedExcluded') {
      const saved = setFixedExcluded_(req.fixedExcludedIds);
      return { ok: true, fixedExcludedIds: saved };
    }

    if (action === 'setFixedIncluded') {
      const saved = setFixedIncluded_(req.fixedIncludedIds);
      return { ok: true, fixedIncludedIds: saved };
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

    if (action === 'syncRules') {
      return syncRulesFromTxs_(Number(req.minVisits) || 2, req.includeDefaults !== false);
    }

    if (action === 'saveRule') {
      const kw = String(req.keyword || '').trim();
      const cat = String(req.category || '').trim();
      if (kw.length < 2 || !cat) {
        return { ok: false, message: '키워드(2자 이상)와 카테고리를 입력해 주세요.' };
      }
      saveRule_(kw, cat);
      return { ok: true, rules: getRulesList_() };
    }

    if (action === 'deleteRule') {
      const ok = deleteRule_(req.keyword);
      return { ok, rules: getRulesList_() };
    }

    if (action === 'setNaverApiConfig') {
      return setNaverConfig_(req.clientId, req.clientSecret, Boolean(req.clear));
    }

    if (action === 'testNaverLookup') {
      const query = String(req.query || '').trim();
      if (!query) {
        return { ok: false, message: '테스트할 상호명을 입력해 주세요.' };
      }
      const hasOverride = Boolean(String(req.clientId || '').trim() && String(req.clientSecret || '').trim());
      const override = hasOverride
        ? { clientId: String(req.clientId).trim(), clientSecret: String(req.clientSecret).trim() }
        : null;
      return lookupNaverLocalCategory_(query, override);
    }

    if (action === 'setKakaoApiConfig') {
      return setKakaoConfig_(req.restApiKey, Boolean(req.clear));
    }

    if (action === 'testKakaoLookup') {
      const query = String(req.query || '').trim();
      if (!query) {
        return { ok: false, message: '테스트할 상호명을 입력해 주세요.' };
      }
      const overrideKey = String(req.restApiKey || '').trim();
      return lookupKakaoLocalCategory_(query, overrideKey || null);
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
  const naverCfg = getNaverConfig_();
  const kakaoCfg = getKakaoConfig_();
  return {
    ok: true,
    budget: getBudget_(),
    sheetUrl,
    transactions,
    recurring: getRecurringList_(),
    paymentMethods: getPaymentMethods_(),
    cardTargets: getCardTargets_(),
    fixedExcludedIds: getFixedExcluded_(),
    fixedIncludedIds: getFixedIncluded_(),
    rules: getRulesList_(),
    naverApiConfigured: naverCfg.configured,
    naverClientIdMask: naverCfg.maskedClientId,
    kakaoApiConfigured: kakaoCfg.configured,
    kakaoKeyMask: kakaoCfg.maskedKey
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
  const existingCounts = new Map();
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
      const normMerch = String(r[5] || '').trim().toLowerCase();
      const exactKey = `${d}|${amt}|${tp}|${normMerch}`;
      existingCounts.set(exactKey, (existingCounts.get(exactKey) || 0) + 1);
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

    const dedupKey = `${date}|${amount}|${type}|${merchant.toLowerCase()}`;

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
    } else if (skipDuplicates) {
      const rem = existingCounts.get(dedupKey) || 0;
      if (rem > 0) {
        existingCounts.set(dedupKey, rem - 1);
        skipped++;
        continue;
      }
    }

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

function getCardTargets_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  if (!sheet) return {};
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === 'cardTargets') {
      try {
        const parsed = JSON.parse(String(rows[i][1] || '{}'));
        if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
          const clean = {};
          Object.keys(parsed).forEach(k => {
            const name = String(k || '').trim().slice(0, 24);
            const val = Math.round(Number(parsed[k]) || 0);
            if (name && val > 0) clean[name] = val;
          });
          return clean;
        }
      } catch (e) {}
    }
  }
  return {};
}

function setCardTargets_(rawMap) {
  ensureSheets_();
  const clean = {};
  if (rawMap && typeof rawMap === 'object' && !Array.isArray(rawMap)) {
    const keys = Object.keys(rawMap);
    for (let i = 0; i < keys.length && Object.keys(clean).length < 30; i++) {
      const name = String(keys[i] || '').trim().slice(0, 24);
      const val = Math.round(Number(rawMap[keys[i]]) || 0);
      if (name && val > 0) clean[name] = val;
    }
  }
  const serialized = JSON.stringify(clean);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === 'cardTargets') {
      sheet.getRange(i + 1, 2).setValue(serialized);
      return clean;
    }
  }
  sheet.appendRow(['cardTargets', serialized]);
  return clean;
}

function getFixedExcluded_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === 'fixedExcludedIds') {
      try {
        const parsed = JSON.parse(String(rows[i][1] || '[]'));
        if (Array.isArray(parsed)) {
          return parsed.map(v => String(v || '').trim()).filter(Boolean);
        }
      } catch (e) {}
    }
  }
  return [];
}

function setFixedExcluded_(list) {
  ensureSheets_();
  const clean = [];
  const seen = new Set();
  const arr = Array.isArray(list) ? list : [];
  for (let i = 0; i < arr.length; i++) {
    const id = String(arr[i] || '').trim().slice(0, 80);
    if (id && !seen.has(id)) {
      seen.add(id);
      clean.push(id);
      if (clean.length >= 500) break;
    }
  }
  const serialized = JSON.stringify(clean);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === 'fixedExcludedIds') {
      sheet.getRange(i + 1, 2).setValue(serialized);
      return clean;
    }
  }
  sheet.appendRow(['fixedExcludedIds', serialized]);
  return clean;
}

function getFixedIncluded_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === 'fixedIncludedIds') {
      try {
        const parsed = JSON.parse(String(rows[i][1] || '[]'));
        if (Array.isArray(parsed)) {
          return parsed.map(v => String(v || '').trim()).filter(Boolean);
        }
      } catch (e) {}
    }
  }
  return [];
}

function setFixedIncluded_(list) {
  ensureSheets_();
  const clean = [];
  const seen = new Set();
  const arr = Array.isArray(list) ? list : [];
  for (let i = 0; i < arr.length; i++) {
    const id = String(arr[i] || '').trim().slice(0, 80);
    if (id && !seen.has(id)) {
      seen.add(id);
      clean.push(id);
      if (clean.length >= 500) break;
    }
  }
  const serialized = JSON.stringify(clean);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === 'fixedIncludedIds') {
      sheet.getRange(i + 1, 2).setValue(serialized);
      return clean;
    }
  }
  sheet.appendRow(['fixedIncludedIds', serialized]);
  return clean;
}

function getRulesList_() {
  ensureSheets_();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_RULES);
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < rows.length; i++) {
    const keyword = String(rows[i][0] || '').trim();
    const category = String(rows[i][1] || '').trim();
    if (!keyword || !category) continue;
    list.push({
      keyword,
      category,
      updatedAt: String(rows[i][2] || '').trim()
    });
  }
  return list;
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

function deleteRule_(keyword) {
  ensureSheets_();
  const key = String(keyword || '').trim().toLowerCase();
  if (!key) return false;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_RULES);
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0] || '').trim().toLowerCase() === key) {
      sheet.deleteRow(i + 1);
      return true;
    }
  }
  return false;
}

function findRuleCategory_(merchant) {
  ensureSheets_();
  const target = String(merchant || '').trim().toLowerCase();
  if (!target) return '';
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_RULES);
  const rows = sheet.getDataRange().getValues();
  let bestCat = '';
  let bestLen = 0;
  for (let i = 1; i < rows.length; i++) {
    const kw = String(rows[i][0] || '').trim().toLowerCase();
    const cat = String(rows[i][1] || '').trim();
    if (!kw || !cat || kw.length < 2) continue;
    if (target === kw) return cat;
    if (target.includes(kw) && kw.length > bestLen) {
      bestLen = kw.length;
      bestCat = cat;
    }
  }
  return bestCat;
}

const DEFAULT_BASE_RULES_ = [
  ['투썸플레이스', '카페'],
  ['스타벅스', '카페'],
  ['메가커피', '카페'],
  ['컴포즈', '카페'],
  ['이디야', '카페'],
  ['폴바셋', '카페'],
  ['빽다방', '카페'],
  ['할리스', '카페'],
  ['공차', '카페'],
  ['배달의민족', '식비'],
  ['요기요', '식비'],
  ['쿠팡이츠', '식비'],
  ['맥도날드', '식비'],
  ['버거킹', '식비'],
  ['롯데리아', '식비'],
  ['서브웨이', '식비'],
  ['CU', '편의점·마트'],
  ['GS25', '편의점·마트'],
  ['세븐일레븐', '편의점·마트'],
  ['이마트', '편의점·마트'],
  ['홈플러스', '편의점·마트'],
  ['롯데마트', '편의점·마트'],
  ['다이소', '생필품'],
  ['올리브영', '쇼핑'],
  ['무신사', '쇼핑'],
  ['유니클로', '쇼핑'],
  ['자라', '쇼핑'],
  ['카카오T', '교통'],
  ['코레일', '교통'],
  ['KTX', '교통'],
  ['CGV', '문화생활'],
  ['메가박스', '문화생활'],
  ['롯데시네마', '문화생활'],
  ['교보문고', '교육'],
  ['알라딘', '교육'],
  ['예스24', '교육'],
  ['넷플릭스', '구독·통신'],
  ['유튜브', '구독·통신'],
  ['멜론', '구독·통신'],
  ['스포티파이', '구독·통신']
];

const RULE_ALIAS_MAP_ = {
  '투썸': '투썸플레이스',
  '스벅': '스타벅스',
  '사운즈': '사운즈커피',
  '프랭크': '프랭크버거',
  '미즈': '미즈컨테이너',
  '엔젤': '엔제리너스',
  '엔젤리너스': '엔제리너스',
  '할리스커피': '할리스',
  '한솥': '한솥도시락',
  '엽떡': '엽기떡볶이',
  '교촌': '교촌치킨',
  '이춘봉치킨': '이춘봉',
  'bhc치킨': 'bhc',
  'bbq치킨': 'bbq',
  '방천가족': '방천가족족발',
  '21세기': '21세기내과',
  '경대믿음': '경대믿음정형외과',
  '앤티앤스프레즐': '앤티앤스',
  '배민': '배달의민족',
  '우리동네': '동네커피',
  '파스쿠치': '파스쿠찌',
  '완뚝순부두': '완뚝순두부',
  '매트로안과': '메트로안과',
  '씨유': 'CU'
};

const RULE_SKIP_SET_ = new Set([
  // 모임명 · 지인 · 가족
  '에이스', '수산시장', '구조연합', '다빈치',
  '상욱', '혜림', '상욱혜림', '재훈', '태용', '태형', '정석', '문준',
  '진민', '동민', '종규', '재억', '령경', '도형이형', '성준이형',
  '엄마', '아빠', '오빠', '언니', '동생', '친구', '회사', '집', '본인',
  // 물품명 · 일반어 · 장소어
  '파스', '과자', '음료', '바지', '팬티', '마스크', '로션', '면도기',
  '딸기', '약과', '습진약', '카포드세재', '카포드캡슐세재', '사이다', '펩시제로',
  '아이스크림', '샐러드', '간식', '선물', '커피', '점심', '저녁', '아침',
  '닭꼬치', '족발', '츄러스', '골프', '축구', '피부과', '정형외과', '안과',
  '편의점', '마트', '시내', '지하', '포항', '동대구역', '무인가게', '중앙시장',
  '공홈', '2some', '그립',
  // 오픈마켓 · 종합몰 · 결제수단 (카테고리가 매번 달라짐)
  '쿠팡', '네이버', '11번가', 'g마켓', '지마켓', '위메프', '롯데온',
  '티몬', '옥션', '오늘의집', '당근', 'ssg', '알리', '신세계', '신세계백화점',
  '신한올댓', '칠성몰', '카카오', '카카오톡', '카카오선물', '토스', '토스쇼핑',
  '현금', '이체', '인터넷', '온라인', '마켓컬리', '컬리', '중고나라',
  'gs샵', '인터파크', 'w컨셉', '이마트24', '나이스마트', '코스트코'
]);

function normalizeRuleToken_(rawToken, category) {
  const trimmed = String(rawToken || '').trim();
  if (trimmed.length < 2) return '';
  const low = trimmed.toLowerCase();
  if (low === '투쌈') {
    return category === '카페' ? '투썸플레이스' : '';
  }
  if (RULE_SKIP_SET_.has(low)) return '';
  if (RULE_ALIAS_MAP_[low]) return RULE_ALIAS_MAP_[low];
  return trimmed;
}

function syncRulesFromTxs_(minVisits, includeDefaults) {
  ensureSheets_();
  const threshold = Math.max(1, Number(minVisits) || 2);
  const withDefaults = includeDefaults !== false;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const txSheet = ss.getSheetByName(SHEET_TX);
  const rulesSheet = ss.getSheetByName(SHEET_RULES);

  // 1) 기존 Rules 시트 읽기 (대소문자 무시, 기존 규칙은 덮어쓰지 않고 보존)
  const existingRows = rulesSheet.getDataRange().getValues();
  const existingByKey = {};
  const existingEntries = [];
  for (let i = 1; i < existingRows.length; i++) {
    const kw = String(existingRows[i][0] || '').trim();
    const cat = String(existingRows[i][1] || '').trim();
    if (!kw || !cat) continue;
    const low = kw.toLowerCase();
    existingByKey[low] = cat;
    existingEntries.push({ low, cat });
  }

  // 2) Transactions에서 괄호(...) 안의 단골 상호 추출 및 통계 집계
  const txRows = txSheet.getDataRange().getValues();
  const countsByKey = {};
  const origDisplayByKey = {};
  for (let i = 1; i < txRows.length; i++) {
    const type = String(txRows[i][3] || 'expense').trim();
    if (type !== 'expense') continue;
    const merchant = String(txRows[i][5] || '').trim();
    const category = String(txRows[i][6] || '').trim();
    if (!merchant || !category || category === '기타') continue;

    const parenMatches = merchant.match(/\(([^()]+)\)/g);
    if (!parenMatches || parenMatches.length !== 1) continue;
    const inner = parenMatches[0].slice(1, -1);
    const parts = inner.split(/[_/,]+/);
    for (let j = 0; j < parts.length; j++) {
      const normalized = normalizeRuleToken_(parts[j], category);
      if (!normalized || normalized.length < 2) continue;
      if (/^\d+$/.test(normalized)) continue; // 순수 숫자 제외 (단, 4910 등 쇼핑몰은 예외 없이 숫자면 제외하거나 확인)
      const low = normalized.toLowerCase();
      if (!countsByKey[low]) {
        countsByKey[low] = { total: 0, cats: {} };
        origDisplayByKey[low] = {};
      }
      countsByKey[low].total += 1;
      countsByKey[low].cats[category] = (countsByKey[low].cats[category] || 0) + 1;
      origDisplayByKey[low][normalized] = (origDisplayByKey[low][normalized] || 0) + 1;
    }
  }

  // 3) 기본 분류 규칙 먼저 준비 (중복되지 않는 항목만)
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
  const activeEntries = existingEntries.slice();
  const activeByKey = Object.assign({}, existingByKey);
  const rowsToAdd = [];
  let addedDefaults = 0;
  let addedExtracted = 0;
  let skippedDuplicates = 0;

  if (withDefaults) {
    for (let i = 0; i < DEFAULT_BASE_RULES_.length; i++) {
      const kw = DEFAULT_BASE_RULES_[i][0];
      const cat = DEFAULT_BASE_RULES_[i][1];
      const low = kw.toLowerCase();
      if (activeByKey[low]) {
        skippedDuplicates += 1;
        continue;
      }
      activeByKey[low] = cat;
      activeEntries.push({ low, cat });
      rowsToAdd.push([kw, cat, nowStr]);
      addedDefaults += 1;
    }
  }

  // 4) 추출된 상호 중 조건(방문 >= threshold && 주 카테고리 비중 >= 75%) 통과 후보 수집
  const candidates = [];
  Object.keys(countsByKey).forEach(low => {
    const info = countsByKey[low];
    if (info.total < threshold) return;
    let topCat = '';
    let topCount = 0;
    Object.keys(info.cats).forEach(c => {
      if (info.cats[c] > topCount) {
        topCount = info.cats[c];
        topCat = c;
      }
    });
    if (!topCat || topCount / info.total < 0.75) return;

    // 가장 많이 등장한 표기 선택 (예: BHC vs bhc)
    let bestDisplay = low;
    let bestDispCount = 0;
    Object.keys(origDisplayByKey[low]).forEach(d => {
      if (origDisplayByKey[low][d] > bestDispCount) {
        bestDispCount = origDisplayByKey[low][d];
        bestDisplay = d;
      }
    });
    candidates.push({ low, display: bestDisplay, cat: topCat, total: info.total });
  });

  // 짧은 키워드 우선 정렬 → 이미 같은 카테고리의 더 짧은 키워드가 포함(커버)하면 긴 중복 키워드 건너뜀
  candidates.sort((a, b) => a.low.length - b.low.length || b.total - a.total);
  const selectedExtracted = [];
  for (let i = 0; i < candidates.length; i++) {
    const cand = candidates[i];
    if (activeByKey[cand.low]) {
      skippedDuplicates += 1;
      continue;
    }
    const coveredByShorter = activeEntries.some(
      e => e.cat === cand.cat && e.low.length >= 2 && cand.low.includes(e.low)
    );
    if (coveredByShorter) {
      skippedDuplicates += 1;
      continue;
    }
    activeByKey[cand.low] = cand.cat;
    activeEntries.push({ low: cand.low, cat: cand.cat });
    selectedExtracted.push(cand);
  }

  // 추출된 단골 가게들은 방문 횟수 내림차순으로 정렬해서 시트에 보기 좋게 추가
  selectedExtracted.sort((a, b) => b.total - a.total);
  selectedExtracted.forEach(c => {
    rowsToAdd.push([c.display, c.cat, nowStr]);
    addedExtracted += 1;
  });

  if (rowsToAdd.length > 0) {
    const startRow = rulesSheet.getLastRow() + 1;
    rulesSheet.getRange(startRow, 1, rowsToAdd.length, 3).setValues(rowsToAdd);
  }

  return {
    ok: true,
    added: rowsToAdd.length,
    addedDefaults,
    addedExtracted,
    skippedDuplicates,
    totalRules: existingEntries.length + rowsToAdd.length,
    rules: getRulesList_()
  };
}

function isAdText(text) {
  const s = String(text || '');
  if (/\(광고\)|\[광고\]|무료거부|무료수신거부|수신거부|이벤트\s*안내|혜택\s*안내|쿠폰\s*도착/.test(s)) {
    if (!/승인|결제|출금|입금|취소/.test(s)) return true;
  }
  return false;
}

function timeToMinutes_(hhmm) {
  const m = String(hhmm || '').trim().match(/^(\d{1,2}):(\d{2})$/);
  if (!m) return -1;
  const h = Number(m[1]), min = Number(m[2]);
  if (h < 0 || h > 23 || min < 0 || min > 59) return -1;
  return h * 60 + min;
}

function isDuplicateTx_(parsed, existingList) {
  const data = Array.isArray(existingList) ? existingList : getAllData_(true).transactions;
  const pMerch = String(parsed.merchant || '').trim().toLowerCase();
  const pPref = pMerch.slice(0, 3);
  const pMin = parsed._hasExplicitTime ? timeToMinutes_(parsed.time) : -1;

  return data.some(t => {
    if (t.date !== parsed.date) return false;
    if (Number(t.amount) !== Number(parsed.amount)) return false;
    if (t.type !== parsed.type) return false;

    const tMerch = String(t.merchant || '').trim().toLowerCase();
    const tPref = tMerch.slice(0, 3);
    const merchMatch = !pPref || !tPref || tMerch === pMerch || tMerch.includes(pPref) || pMerch.includes(tPref);
    if (!merchMatch) return false;

    // 둘 다 실제 결제 시각(00:00 제외)이 있고 5분 이상 차이 나면 같은 날 재결제로 구분
    if (pMin >= 0 && t.time && t.time !== '00:00') {
      const tMin = timeToMinutes_(t.time);
      if (tMin >= 0 && Math.abs(tMin - pMin) >= 5) {
        return false;
      }
    }
    return true;
  });
}

function detectSource(text) {
  if (/apple\s*pay/i.test(text)) return 'applepay';
  if (text.includes('[Web발신]') || text.includes('발신')) return 'sms';
  return 'ocr';
}

function normalizeMethodName_(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  if (/디지로카|롯데카드/i.test(s)) return '롯데카드';
  if (/신한\s*SOL페이|신한카드/i.test(s)) return '신한카드';
  if (/KB\s*Pay|KB국민|국민카드/i.test(s)) return '국민카드';
  return s;
}

function extractLinePaymentAmount_(line) {
  const s = String(line || '').trim();
  if (!s) return 0;
  // "출금 20,000 | 잔액 28,545" 같이 같은 줄에 잔액/누적이 뒤따르는 경우 앞부분만 검사
  const head = s.replace(/[|·/]\s*(?:누적|잔액|총\s*금액|한도).*$/, '').trim();
  if (!head || /누적|잔액|총\s*금액|총\s*이용금액|월\s*합계|결제예정금액|한도/.test(head)) return 0;
  let m = head.match(/([0-9][0-9,]{0,11})\s*원/);
  if (m) return Number(m[1].replace(/,/g, '')) || 0;
  m = head.match(/(?:출금|입금|결제|승인)\s*([0-9][0-9,]{2,11})/);
  if (m) return Number(m[1].replace(/,/g, '')) || 0;
  return 0;
}

const BLOCK_HEADER_CARD_RE_ = /^(?:신한카드|신한\s*SOL페이|신한은행|롯데카드|디지로카|국민카드|KB국민|KB\s*Pay|현대카드|삼성카드|하나카드|우리카드|NH농협|카카오페이|네이버페이|토스페이|토스|iM뱅크|아이엠뱅크|대구은행|카카오뱅크|토스뱅크|케이뱅크|기업은행|IBK기업|농협은행|우리은행|하나은행|국민은행|애플페이|Apple\s*Pay|지갑)(?:\s+(?:지금|방금|\d+[분시간일]+\s*전|어제|오늘|그제|(?:오전|오후)\s*\d{1,2}:\d{2}|\d{1,2}:\d{2}))?$/i;

const BLOCK_HEADER_SMS_RE_ = /^(?:\[?Web발신\]?|(?:iM뱅크|아이엠뱅크|대구은행|신한은행|신한카드|신한\s*SOL페이|국민은행|국민카드|KB국민|KB\s*Pay|우리은행|우리카드|하나은행|하나카드|농협은행|NH농협|카카오뱅크|토스뱅크|케이뱅크|기업은행|IBK기업|현대카드|삼성카드|롯데카드|디지로카|카카오페이|네이버페이|토스페이)(?:\(\d+\))?\s*(?:승인|승인취소|결제|결제완료|결제취소|출금|입금|취소|체크|신용|알림|\d{1,2}[\/.]\d{1,2}))/i;

const DATE_TIME_BOUNDARY_RE_ = /^(?:20\d{2}[.\-\/]\d{1,2}[.\-\/]\d{1,2}|\d{1,2}[\/.]\d{1,2}|\d{1,2}월\s*\d{1,2}일|어제|오늘|그제|지금|방금|\d+[분시간일]+\s*전|(?:오전|오후)\s*\d{1,2}:\d{2}|\d{1,2}:\d{2})\b/;

function splitByAmountBoundaries_(lines, inheritedMethod, inheritedDate) {
  const amtIdxs = [];
  for (let i = 0; i < lines.length; i++) {
    if (extractLinePaymentAmount_(lines[i]) > 0) amtIdxs.push(i);
  }
  if (amtIdxs.length <= 1) {
    return [{ text: lines.join('\n'), inheritedMethod, inheritedDate }];
  }

  const cutPoints = [0];
  for (let k = 0; k < amtIdxs.length - 1; k++) {
    const a = amtIdxs[k];
    const b = amtIdxs[k + 1];
    if (b === a + 1) {
      cutPoints.push(b);
      continue;
    }
    let cut = -1;
    // 두 금액 줄 사이에 날짜/시간 줄이 있으면 그 줄을 다음 건의 시작으로 분리
    for (let j = a + 1; j < b; j++) {
      if (DATE_TIME_BOUNDARY_RE_.test(lines[j])) {
        cut = j;
        break;
      }
    }
    if (cut < 0) {
      // 바로 앞 금액 줄이 "출금 12,500원"처럼 가맹점이 뒤에 오는 형태이고 중간 줄이 2개 이상이면
      // 첫 줄은 이전 건 가맹점으로 남기고 그 다음부터 새 건으로 분리
      const aHasInlineMerchant = Boolean(
        lines[a]
          .replace(/([0-9][0-9,]{0,11})\s*원.*$/, '')
          .replace(/^[-•·*]?\s*(출금|입금|결제|승인|일시불|할부)\s*/, '')
          .trim()
      );
      if (!aHasInlineMerchant && b - a >= 3) {
        cut = a + 2;
      } else {
        cut = b - 1;
      }
    }
    cutPoints.push(cut);
  }
  cutPoints.push(lines.length);

  const blocks = [];
  for (let i = 0; i < cutPoints.length - 1; i++) {
    const slice = lines.slice(cutPoints[i], cutPoints[i + 1]);
    if (slice.some(l => extractLinePaymentAmount_(l) > 0)) {
      blocks.push({ text: slice.join('\n'), inheritedMethod, inheritedDate });
    }
  }
  return blocks;
}

function splitPaymentBlocks_(rawText) {
  const lines = String(rawText || '').split(/\n+/).map(s => s.trim()).filter(Boolean);
  const amtCount = lines.filter(l => extractLinePaymentAmount_(l) > 0).length;
  if (amtCount <= 1) {
    return [{ text: lines.join('\n'), inheritedMethod: '', inheritedDate: '' }];
  }

  // 상단 상태바/공통 헤더에서 카드사/날짜 힌트 추출 (카드앱 이용내역 화면 대응)
  let sharedMethod = '';
  let sharedDate = '';
  const firstAmtIdx = lines.findIndex(l => extractLinePaymentAmount_(l) > 0);
  const preamble = lines.slice(0, Math.max(0, firstAmtIdx));
  const preambleCards = preamble
    .map(l => {
      const m = l.match(/(신한카드|신한\s*SOL페이|롯데카드|디지로카|국민카드|KB국민|KB\s*Pay|현대카드|삼성카드|하나카드|우리카드|NH농협|카카오페이|네이버페이|토스페이|애플페이|Apple\s*Pay|iM뱅크|아이엠뱅크|대구은행|카카오뱅크|토스뱅크|신한은행|국민은행|우리은행|하나은행|농협은행|기업은행)/i);
      return m ? normalizeMethodName_(m[1]) : '';
    })
    .filter(Boolean);
  if (preambleCards.length === 1) {
    sharedMethod = preambleCards[0];
  }
  for (let i = 0; i < preamble.length; i++) {
    const fd = preamble[i].match(/(20\d{2})[.\-\/](\d{1,2})[.\-\/](\d{1,2})/);
    if (fd) {
      sharedDate = `${fd[1]}-${String(fd[2]).padStart(2, '0')}-${String(fd[3]).padStart(2, '0')}`;
      break;
    }
  }

  // 1단계: 카드/은행 푸시 알림 헤더 또는 [Web발신] 기준으로 덩어리 분리
  const rawChunks = [];
  let current = [];
  let currentHasAmount = false;
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const isHeader = BLOCK_HEADER_CARD_RE_.test(line) || BLOCK_HEADER_SMS_RE_.test(line);
    if (isHeader && currentHasAmount) {
      rawChunks.push(current);
      current = [line];
      currentHasAmount = extractLinePaymentAmount_(line) > 0;
      continue;
    }
    current.push(line);
    if (extractLinePaymentAmount_(line) > 0) currentHasAmount = true;
  }
  if (current.length) rawChunks.push(current);

  // 2단계: 한 덩어리 안에 아직 금액이 2개 이상 남아있으면(카드앱 내역 리스트 등) 금액 경계로 추가 분리
  const finalBlocks = [];
  for (let i = 0; i < rawChunks.length; i++) {
    const chunk = rawChunks[i];
    const chunkAmtCount = chunk.filter(l => extractLinePaymentAmount_(l) > 0).length;
    if (chunkAmtCount === 0) continue;
    if (chunkAmtCount === 1) {
      finalBlocks.push({
        text: chunk.join('\n'),
        inheritedMethod: sharedMethod,
        inheritedDate: sharedDate
      });
    } else {
      const sub = splitByAmountBoundaries_(chunk, sharedMethod, sharedDate);
      for (let j = 0; j < sub.length; j++) finalBlocks.push(sub[j]);
    }
  }

  return finalBlocks.length
    ? finalBlocks
    : [{ text: lines.join('\n'), inheritedMethod: '', inheritedDate: '' }];
}

function parsePaymentTextsServer_(raw, forcedSource) {
  const text = String(raw || '').trim();
  if (!text) return [];
  const baseSource = forcedSource || detectSource(text);
  const blocks = splitPaymentBlocks_(text);
  const results = [];
  for (let i = 0; i < blocks.length; i++) {
    const b = blocks[i];
    if (!b.text || isAdText(b.text)) continue;
    const parsed = parsePaymentTextServer_(b.text, baseSource, {
      inheritedMethod: b.inheritedMethod,
      inheritedDate: b.inheritedDate
    });
    if (parsed && parsed.amount > 0) {
      results.push(parsed);
    }
  }
  return results;
}

function parsePaymentTextServer_(raw, forcedSource, opts) {
  const text = String(raw || '').trim();
  const options = opts || {};
  const now = new Date();
  const source = forcedSource || detectSource(text);

  let type = 'expense';
  if (/취소|환불|승인취소|결제취소/.test(text)) type = 'refund';
  else if (/입금|급여|송금받음/.test(text)) type = 'income';

  const lines = text.split(/\n+/).map(s => s.trim()).filter(Boolean);

  let amount = 0;
  let amountLineIdx = -1;
  for (let i = 0; i < lines.length; i++) {
    const val = extractLinePaymentAmount_(lines[i]);
    if (val > 0) {
      amount = val;
      amountLineIdx = i;
      break;
    }
  }
  if (!amount) {
    const amtMatch = text.match(/([0-9][0-9,]{0,11})\s*원/);
    if (amtMatch) amount = Number(amtMatch[1].replace(/,/g, '')) || 0;
  }

  let method = options.inheritedMethod || '카드결제';
  const cardMatch =
    text.match(/(신한카드|신한\s*SOL페이|현대카드|삼성카드|국민카드|KB국민|KB\s*Pay|하나카드|우리카드|롯데카드|디지로카|NH농협|카카오페이|네이버페이|토스페이|애플페이|Apple\s*Pay)/i) ||
    text.match(/(iM뱅크|아이엠뱅크|대구은행|카카오뱅크|토스뱅크|케이뱅크|신한은행|국민은행|우리은행|하나은행|농협은행|기업은행|IBK기업)/i);
  if (cardMatch) method = normalizeMethodName_(cardMatch[1]);

  let date = options.inheritedDate || Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd');
  const fullDate = text.match(/(20\d{2})[.\-\/](\d{1,2})[.\-\/](\d{1,2})/);
  const korDate = text.match(/(\d{1,2})월\s*(\d{1,2})일/);
  const shortDate = text.match(/(\d{1,2})[\/.](\d{1,2})/);
  const hoursAgo = text.match(/(\d{1,2})\s*시간\s*전/);
  const daysAgo = text.match(/(\d{1,2})\s*일\s*전/);

  if (fullDate) {
    date = `${fullDate[1]}-${String(fullDate[2]).padStart(2, '0')}-${String(fullDate[3]).padStart(2, '0')}`;
  } else if (korDate) {
    date = `${now.getFullYear()}-${String(korDate[1]).padStart(2, '0')}-${String(korDate[2]).padStart(2, '0')}`;
  } else if (shortDate) {
    const mm = Number(shortDate[1]), dd = Number(shortDate[2]);
    if (mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31) {
      date = `${now.getFullYear()}-${String(mm).padStart(2, '0')}-${String(dd).padStart(2, '0')}`;
    }
  } else if (/(?:^|\s)어제(?:\s|$)/.test(text)) {
    date = Utilities.formatDate(new Date(now.getTime() - 24 * 60 * 60 * 1000), 'Asia/Seoul', 'yyyy-MM-dd');
  } else if (/(?:^|\s)그제(?:\s|$)/.test(text)) {
    date = Utilities.formatDate(new Date(now.getTime() - 48 * 60 * 60 * 1000), 'Asia/Seoul', 'yyyy-MM-dd');
  } else if (daysAgo) {
    const dOff = Number(daysAgo[1]) || 0;
    if (dOff > 0 && dOff <= 31) {
      date = Utilities.formatDate(new Date(now.getTime() - dOff * 24 * 60 * 60 * 1000), 'Asia/Seoul', 'yyyy-MM-dd');
    }
  } else if (hoursAgo) {
    const hOff = Number(hoursAgo[1]) || 0;
    if (hOff > 0 && hOff <= 48) {
      date = Utilities.formatDate(new Date(now.getTime() - hOff * 60 * 60 * 1000), 'Asia/Seoul', 'yyyy-MM-dd');
    }
  }

  let time = Utilities.formatDate(now, 'Asia/Seoul', 'HH:mm');
  let hasExplicitTime = false;
  const korTm = text.match(/(오전|오후)\s*(\d{1,2}):(\d{2})/);
  const tm = text.match(/(\d{1,2}:\d{2})/);
  if (korTm) {
    let hh = Number(korTm[2]);
    if (korTm[1] === '오후' && hh < 12) hh += 12;
    if (korTm[1] === '오전' && hh === 12) hh = 0;
    time = `${String(hh).padStart(2, '0')}:${korTm[3]}`;
    hasExplicitTime = true;
  } else if (tm) {
    time = tm[1].padStart(5, '0');
    hasExplicitTime = true;
  } else if (hoursAgo) {
    const hOff = Number(hoursAgo[1]) || 0;
    if (hOff > 0 && hOff <= 48) {
      time = Utilities.formatDate(new Date(now.getTime() - hOff * 60 * 60 * 1000), 'Asia/Seoul', 'HH:mm');
    }
  }

  const isNoise = (s) => {
    if (!s || s.length < 2) return true;
    if (/^[-•·*]?\s*(승인금액|결제금액|이용금액|거래금액|출금금액|입금금액|승인일시|결제일시|이용일시|거래일시|승인번호|카드번호|누적금액|이용카드|결제수단|할부|일시불)\s*[:：]?$/.test(s)) return true;
    if (/^(SKT|KT|LG\s*U\+|LGU\+|LTE|5G|3G|Wi-?Fi|지금|방금|\d+[분시간일]+\s*전|없음|끔|켬|알림|오늘|어제|그제|iM\s*Bank)$/i.test(s)) return true;
    if (/^(SKT|KT|LG\s*U\+|LGU\+)\b/i.test(s) && /(LTE|5G|3G|\d{1,3}%?$)/i.test(s)) return true;
    if (/^(LTE|5G|3G|Wi-?Fi)\s+\d{1,3}%?$/i.test(s)) return true;
    if (/^[-+]?\d+(\s+[-+]?\d+)*$/.test(s)) return true;
    if (/^\d+%$/.test(s)) return true;
    if (/^\d{1,2}월\s*\d{1,2}일(\s*\([월화수목금토일]\))?$/.test(s)) return true;
    if (/^(?:오전|오후)?\s*\d{1,2}:\d{2}(:\d{2})?$/.test(s)) return true;
    if (/^\d{1,2}[\/.\-]\d{1,2}(\s+(?:오전|오후)?\s*\d{1,2}:\d{2}(:\d{2})?)?$/.test(s)) return true;
    if (/^\d{4}[.\-\/]\d{1,2}[.\-\/]\d{1,2}(\s+\d{1,2}:\d{2}(:\d{2})?)?$/.test(s)) return true;
    if (/^\d+[*]+\d+$/.test(s)) return true;
    if (/^(출금|입금|승인|결제|취소|환불|일시불|할부|\d+개월|상세내역|이용내역|타임라인|전체|소식|영수증|결제정보|승인상태|승인번호|누적금액|이용횟수|총\s*금액|알림센터|결제완료|결제\s*완료|병원\s*\/?\s*약국|병원\s*\/|약국|[0-9,]+원|[<>Q]+)$/.test(s)) return true;
    if (/^(iM뱅크|아이엠뱅크|대구은행|카카오뱅크|토스뱅크|케이뱅크|신한은행|국민은행|우리은행|하나은행|농협은행|기업은행|신한카드|현대카드|삼성카드|국민카드|하나카드|우리카드|롯데카드|디지로카|카카오페이|네이버페이|토스페이|토스|신한\s*SOL페이|KB\s*Pay|지갑)(\s+(지금|방금|\d+[분시간일]+\s*전|어제|오늘))?$/i.test(s)) return true;
    if (/잔액|누적금액|페이팡팡|알아보세요|이용현황|자주\s*쓰세요|추가\s*혜택|본인\s*\d|The\s*More|\d{4,}\*+\d+/.test(s)) return true;
    if (/^(iM뱅크|신한은행|신한카드|국민은행|국민카드|우리은행|하나은행|농협은행|카카오뱅크|토스뱅크|현대카드|삼성카드|롯데카드|디지로카)\b/.test(s) && /(\d{1,2}[\/.]\d{1,2}|\d{1,2}:\d{2}|\*+)/.test(s)) return true;
    if (/^\[?Web발신\]?$/i.test(s)) return true;
    if (/^(iM뱅크|아이엠뱅크|대구은행|신한은행|신한카드|신한\s*SOL페이|국민은행|국민카드|KB국민|KB\s*Pay|우리은행|우리카드|하나은행|하나카드|농협은행|NH농협|카카오뱅크|토스뱅크|케이뱅크|기업은행|IBK기업|현대카드|삼성카드|롯데카드|디지로카|카카오페이|네이버페이|토스페이)(?:\(\d+\))?\s*(?:승인|승인취소|결제|결제완료|결제취소|출금|입금|취소|체크|신용|알림)/.test(s)) return true;
    if (/^(출금|입금|결제|승인)\s*[0-9,]+/.test(s)) return true;
    return false;
  };

  const cleanMerchantCandidate = (rawLine) => {
    let s = String(rawLine || '').trim();
    if (!s || isNoise(s)) return '';
    // 줄 앞의 날짜/시간/할부 접두어 제거 (예: "12/27 14:22 투썸플레이스 대구점" -> "투썸플레이스 대구점")
    s = s
      .replace(/^(?:20\d{2}[.\-\/])?\d{1,2}[.\-\/]\d{1,2}(?:\s+(?:오전|오후)?\s*\d{1,2}:\d{2}(?::\d{2})?)?\s+/, '')
      .replace(/^(?:오전|오후)?\s*\d{1,2}:\d{2}(?::\d{2})?\s+/, '')
      .replace(/^(?:\(?일시불\)?|할부|\d+개월)\s+/, '')
      .trim();
    if (!s || isNoise(s)) return '';
    return s;
  };

  let merchant = '';
  const labelMatch = text.match(/(?:이용\s*가맹점|가맹점명?|사용처|거래처|결제처|상호명?|받는\s*분|보낸\s*분|적요)\s*[:：]\s*([^\n]+)/);
  if (labelMatch) {
    const c = cleanMerchantCandidate(labelMatch[1]);
    if (c) merchant = c;
  }
  if (!merchant) {
    for (let i = 0; i < lines.length - 1; i++) {
      if (/^[-•·*]?\s*(이용\s*가맹점|가맹점명?|사용처|거래처|결제처|상호명?|받는\s*분|보낸\s*분)\s*[:：]?$/.test(lines[i])) {
        const c = cleanMerchantCandidate(lines[i + 1]);
        if (c) {
          merchant = c;
          break;
        }
      }
    }
  }
  if (!merchant && amountLineIdx >= 0) {
    const beforeAmt = lines[amountLineIdx]
      .replace(/([0-9][0-9,]{0,11})\s*원.*$/, '')
      .replace(/^[-•·*]?\s*(출금|입금|결제|승인|일시불|할부)\s*/, '')
      .trim();
    const c = cleanMerchantCandidate(beforeAmt);
    if (c) merchant = c;
  }
  if (!merchant && amountLineIdx >= 0) {
    // 한 줄짜리 문자/알림에서 금액 뒤에 가맹점이 붙은 경우 (예: "8,500원(일시불) 12/27 12:10 동네짬뽕")
    const afterMatch = lines[amountLineIdx].match(/[0-9][0-9,]{0,11}\s*원(.*)$/);
    if (afterMatch && afterMatch[1]) {
      const cleanedAfter = afterMatch[1]
        .replace(/\(?(?:일시불|할부|\d+개월)\)?/g, ' ')
        .replace(/(?:누적|잔액).*$/g, '')
        .replace(/(?:20\d{2}[.\-\/])?\d{1,2}[.\-\/]\d{1,2}/g, ' ')
        .replace(/(?:오전|오후)\s*\d{1,2}:\d{2}(?::\d{2})?/g, ' ')
        .replace(/\d{1,2}:\d{2}(?::\d{2})?/g, ' ')
        .replace(/(?:^|\s)(?:오늘|어제|그제|\d+[분시간일]+\s*전)(?=\s|$)/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();
      const c = cleanMerchantCandidate(cleanedAfter);
      if (c) merchant = c;
    }
  }
  if (!merchant && amountLineIdx >= 0) {
    for (let i = amountLineIdx - 1; i >= Math.max(0, amountLineIdx - 2); i--) {
      const c = cleanMerchantCandidate(lines[i]);
      if (c) {
        merchant = c;
        break;
      }
    }
  }
  if (!merchant && amountLineIdx >= 0) {
    for (let i = amountLineIdx + 1; i <= Math.min(lines.length - 1, amountLineIdx + 6); i++) {
      const c = cleanMerchantCandidate(lines[i]);
      if (c) {
        merchant = c;
        break;
      }
    }
  }
  if (!merchant) {
    for (let i = 0; i < lines.length; i++) {
      const c = cleanMerchantCandidate(lines[i]);
      if (c) {
        merchant = c;
        break;
      }
    }
  }
  if (!merchant) merchant = '결제 내역';
  merchant = merchant.replace(/(\.{2,}|…)+$/g, '').trim().slice(0, 30) || '결제 내역';

  let category = findRuleCategory_(merchant);
  let categorySource = '';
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

  if (amount > 0 && category === '기타' && type === 'expense') {
    if (isKakaoConfigured_()) {
      const kakaoRes = lookupKakaoLocalCategory_(merchant);
      if (kakaoRes && kakaoRes.ok && kakaoRes.category) {
        category = kakaoRes.category;
        categorySource = 'kakao';
        try {
          saveRule_(merchant, category);
        } catch (e) {}
      }
    }
    if (category === '기타' && isNaverConfigured_()) {
      const naverRes = lookupNaverLocalCategory_(merchant);
      if (naverRes && naverRes.ok && naverRes.category) {
        category = naverRes.category;
        categorySource = 'naver';
        try {
          saveRule_(merchant, category);
        } catch (e) {}
      }
    }
  }

  return {
    id: 'tx_' + now.getTime(),
    date, time, type, amount, merchant, category, method, source,
    memo: '',
    _hasExplicitTime: hasExplicitTime,
    _categorySource: categorySource
  };
}

function getNaverConfig_() {
  const props = PropertiesService.getScriptProperties();
  const clientId = String(props.getProperty(PROP_NAVER_CLIENT_ID) || '').trim();
  const clientSecret = String(props.getProperty(PROP_NAVER_CLIENT_SECRET) || '').trim();
  const configured = Boolean(clientId && clientSecret);
  let maskedClientId = '';
  if (clientId) {
    maskedClientId = clientId.length > 4 ? (clientId.slice(0, 4) + '••••') : '••••';
  }
  return { clientId, clientSecret, configured, maskedClientId };
}

function isNaverConfigured_() {
  return getNaverConfig_().configured;
}

function setNaverConfig_(clientId, clientSecret, clear) {
  const props = PropertiesService.getScriptProperties();
  const id = String(clientId || '').trim();
  const secret = String(clientSecret || '').trim();
  if (clear || (!id && !secret)) {
    props.deleteProperty(PROP_NAVER_CLIENT_ID);
    props.deleteProperty(PROP_NAVER_CLIENT_SECRET);
    return { ok: true, naverApiConfigured: false, naverClientIdMask: '' };
  }
  const existing = getNaverConfig_();
  const finalId = id || existing.clientId;
  const finalSecret = secret || existing.clientSecret;
  if (!finalId || !finalSecret) {
    return { ok: false, message: 'Client ID와 Client Secret을 모두 입력해 주세요.' };
  }
  props.setProperty(PROP_NAVER_CLIENT_ID, finalId);
  props.setProperty(PROP_NAVER_CLIENT_SECRET, finalSecret);
  const updated = getNaverConfig_();
  return {
    ok: true,
    naverApiConfigured: updated.configured,
    naverClientIdMask: updated.maskedClientId
  };
}

function stripHtmlTags_(str) {
  return String(str || '')
    .replace(/<[^>]*>/g, '')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .trim();
}

function cleanNaverQuery_(merchant) {
  const cleaned = String(merchant || '')
    .replace(/(?:\(주\)|주식회사|㈜|\(유\)|유한회사|\(합\)|\(사\)|\(재\))/g, ' ')
    .replace(/[()[\]{}·•*]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!cleaned || cleaned.length < 2) return '';
  if (/^\d+$/.test(cleaned)) return '';
  if (/^(?:결제\s*내역|계좌\s*이체|이체|현금|출금|입금|ATM|카카오페이|네이버페이|토스페이|삼성페이|애플페이|페이코|제로페이)$/i.test(cleaned)) {
    return '';
  }
  return cleaned.slice(0, 30);
}

function mapNaverCategory_(naverCat) {
  const c = String(naverCat || '').trim();
  if (!c) return '';
  // 세부 충돌 방지: 스터디카페->교육, 스포츠/골프용품->쇼핑, 동물병원/펫->생필품
  if (/스터디카페|독서실|서점|도서|학원|교습소|학교|유치원|어린이집|교육|강의|어학|음악학원|미술학원|태권도/.test(c)) {
    return '교육';
  }
  if (/스포츠용품|골프용품|아웃도어|의류|패션|신발|가방|액세서리|안경|시계|귀금속|백화점|아울렛|쇼핑몰|가전|전자|휴대폰|컴퓨터/.test(c)) {
    return '쇼핑';
  }
  if (/동물병원|반려동물|애견|펫샵|생활용품|다이소|인테리어|가구|철물|문구|잡화|세탁|빨래|수선|열쇠/.test(c)) {
    return '생필품';
  }
  if (/병원|의원|치과|내과|안과|피부과|정형외과|한의원|약국|건강검진|산부인과|소아과|이비인후과|외과|클리닉|보건소|의료/.test(c)) {
    return '병원·의료';
  }
  if (/보드게임|만화방|만화카페|방탈출|키즈카페|골프|스크린골프|볼링|당구|노래방|영화관|극장|공연|전시|미술관|박물관|헬스|피트니스|필라테스|요가|수영|스포츠|체육|테니스|축구|풋살|캠핑|숙박|호텔|모텔|펜션|리조트|여행|놀이공원|오락|PC방|레저|낚시|등산|취미/i.test(c)) {
    return '문화생활';
  }
  if (/카페|디저트|커피|베이커리|빵|도넛|아이스크림|빙수|찻집|와플|마카롱|주스/.test(c)) {
    return '카페';
  }
  if (/편의점|슈퍼마켓|대형마트|마트|할인점|하이퍼마켓/.test(c)) {
    return '편의점·마트';
  }
  if (/음식점|한식|중식|일식|양식|분식|패스트푸드|치킨|피자|고기|족발|보쌈|회|해물|국밥|국수|우동|라멘|초밥|돈가스|돈까스|버거|도시락|술집|호프|주점|이자카야|포장마차|뷔페|샤브샤브|찌개|찜|탕|구이|반찬|정육|수산|농산물|식료품|떡집/.test(c)) {
    return '식비';
  }
  if (/미용실|헤어|네일|피부관리|에스테틱|왁싱|속눈썹|바버샵|이발|이용원|뷰티|화장품|메이크업|마사지|스파|사우나|목욕/.test(c)) {
    return '미용';
  }
  if (/주유소|충전소|주차장|세차|정비|카센터|타이어|자동차|렌터카|교통|철도|버스|터미널|지하철|항공|택시|대리운전/.test(c)) {
    return '교통';
  }
  if (/꽃집|화원|플라워|선물|예식장|웨딩|장례식장/.test(c)) {
    return '선물·경조사';
  }
  if (/통신|대리점|인터넷|방송|미디어/.test(c)) {
    return '구독·통신';
  }
  if (/보험|은행|금융|세무|관공서|행정|부동산|관리사무소/.test(c)) {
    return '공과금';
  }
  return '';
}

function naverTitleMatchesQuery_(query, title) {
  const nq = String(query || '').toLowerCase().replace(/\s+/g, '');
  const nt = String(title || '').toLowerCase().replace(/\s+/g, '');
  if (!nq || !nt) return false;
  if (nt.includes(nq) || nq.includes(nt)) return true;
  const tokens = String(query || '').toLowerCase().split(/\s+/).filter(t => t.length >= 2);
  for (let i = 0; i < tokens.length; i++) {
    if (nt.includes(tokens[i])) return true;
  }
  if (nq.length >= 3) {
    let hits = 0;
    const total = nq.length - 1;
    for (let i = 0; i < total; i++) {
      if (nt.includes(nq.slice(i, i + 2))) hits++;
    }
    if (hits >= 2 || (hits >= 1 && total <= 2)) return true;
  }
  return false;
}

function lookupNaverLocalCategory_(merchant, overrideCreds) {
  const cfg = overrideCreds && overrideCreds.clientId && overrideCreds.clientSecret
    ? { clientId: overrideCreds.clientId, clientSecret: overrideCreds.clientSecret, configured: true }
    : getNaverConfig_();
  if (!cfg.configured) {
    return { ok: false, configured: false, category: '', message: '네이버 API 키가 설정되지 않았어요.' };
  }
  const query = cleanNaverQuery_(merchant);
  if (!query) {
    return { ok: false, configured: true, skipped: true, category: '', message: '검색할 수 없는 상호명이에요.' };
  }
  if (typeof UrlFetchApp === 'undefined') {
    return { ok: false, configured: true, category: '', message: 'UrlFetchApp을 사용할 수 없는 환경이에요.' };
  }
  try {
    const url = 'https://openapi.naver.com/v1/search/local.json?query='
      + encodeURIComponent(query) + '&display=5&sort=random';
    const res = UrlFetchApp.fetch(url, {
      method: 'get',
      headers: {
        'X-Naver-Client-Id': cfg.clientId,
        'X-Naver-Client-Secret': cfg.clientSecret
      },
      muteHttpExceptions: true
    });
    const status = res.getResponseCode();
    if (status === 401 || status === 403) {
      return {
        ok: false,
        configured: true,
        status,
        category: '',
        message: '네이버 API 인증에 실패했어요. Client ID/Secret과 "검색" API 사용 설정을 확인해 주세요.'
      };
    }
    if (status === 429) {
      return { ok: false, configured: true, status, category: '', message: '오늘 네이버 API 호출 한도를 초과했어요.' };
    }
    if (status < 200 || status >= 300) {
      return { ok: false, configured: true, status, category: '', message: `네이버 API 오류 (HTTP ${status})` };
    }
    const data = JSON.parse(res.getContentText() || '{}');
    const items = Array.isArray(data.items) ? data.items : [];
    if (!items.length) {
      return { ok: false, configured: true, query, category: '', message: `"${query}" 검색 결과가 없어요.` };
    }

    let picked = null;
    for (let i = 0; i < items.length; i++) {
      const title = stripHtmlTags_(items[i].title);
      const naverCategory = String(items[i].category || '').trim();
      const mapped = mapNaverCategory_(naverCategory);
      if (mapped && naverTitleMatchesQuery_(query, title)) {
        picked = {
          title,
          naverCategory,
          address: String(items[i].roadAddress || items[i].address || '').trim(),
          category: mapped
        };
        break;
      }
    }
    if (!picked) {
      for (let i = 0; i < items.length; i++) {
        const title = stripHtmlTags_(items[i].title);
        const naverCategory = String(items[i].category || '').trim();
        const mapped = mapNaverCategory_(naverCategory);
        if (mapped) {
          picked = {
            title,
            naverCategory,
            address: String(items[i].roadAddress || items[i].address || '').trim(),
            category: mapped
          };
          break;
        }
      }
    }
    if (!picked) {
      const firstTitle = stripHtmlTags_(items[0].title);
      const firstCat = String(items[0].category || '').trim();
      return {
        ok: false,
        configured: true,
        query,
        matchedTitle: firstTitle,
        naverCategory: firstCat,
        category: '',
        message: `"${firstTitle}"(${firstCat || '업종 미상'})는 매핑할 카테고리가 없어요.`
      };
    }
    return {
      ok: true,
      configured: true,
      query,
      matchedTitle: picked.title,
      naverCategory: picked.naverCategory,
      address: picked.address,
      category: picked.category
    };
  } catch (err) {
    const errStr = String(err || '');
    if (/script\.external_request|권한|permission/i.test(errStr)) {
      return {
        ok: false,
        configured: true,
        category: '',
        message: 'Apps Script 외부 연결 권한이 필요해요. Apps Script 편집기에서 authorizeExternalApi를 한 번 실행해 권한을 허용해 주세요.'
      };
    }
    return { ok: false, configured: true, category: '', message: '네이버 지도 조회 중 오류: ' + errStr };
  }
}

function getKakaoConfig_() {
  const props = PropertiesService.getScriptProperties();
  const restApiKey = String(props.getProperty(PROP_KAKAO_REST_KEY) || '').trim();
  const configured = Boolean(restApiKey);
  let maskedKey = '';
  if (restApiKey) {
    maskedKey = restApiKey.length > 4 ? (restApiKey.slice(0, 4) + '••••') : '••••';
  }
  return { restApiKey, configured, maskedKey };
}

function isKakaoConfigured_() {
  return getKakaoConfig_().configured;
}

function setKakaoConfig_(rawKey, clear) {
  const props = PropertiesService.getScriptProperties();
  const key = String(rawKey || '').replace(/^KakaoAK\s+/i, '').trim();
  if (clear || !key) {
    props.deleteProperty(PROP_KAKAO_REST_KEY);
    return { ok: true, kakaoApiConfigured: false, kakaoKeyMask: '' };
  }
  if (key.length < 10) {
    return { ok: false, message: '올바른 카카오 REST API 키를 입력해 주세요.' };
  }
  props.setProperty(PROP_KAKAO_REST_KEY, key);
  const updated = getKakaoConfig_();
  return {
    ok: true,
    kakaoApiConfigured: updated.configured,
    kakaoKeyMask: updated.maskedKey
  };
}

function mapKakaoCategory_(groupCode, categoryName) {
  const code = String(groupCode || '').trim().toUpperCase();
  const name = String(categoryName || '').trim();

  // 세부 업종 예외 우선 처리 (스터디카페, 보드게임/키즈카페, 동물병원, 스포츠/골프용품 등)
  if (/스터디카페|독서실/.test(name)) return '교육';
  if (/보드게임|만화방|만화카페|방탈출|키즈카페/.test(name)) return '문화생활';
  if (/동물병원|반려동물|애견|펫샵/.test(name)) return '생필품';
  if (/스포츠용품|골프용품|아웃도어/.test(name)) return '쇼핑';

  // 카카오 공식 카테고리 그룹 코드
  const codeMap = {
    CE7: '카페',
    FD6: '식비',
    CS2: '편의점·마트',
    MT1: '편의점·마트',
    HP8: '병원·의료',
    PM9: '병원·의료',
    OL7: '교통',
    PK6: '교통',
    SW8: '교통',
    CT1: '문화생활',
    AT4: '문화생활',
    AD5: '문화생활',
    AC5: '교육',
    SC4: '교육',
    PS3: '교육',
    BK9: '공과금',
    PO3: '공과금',
    AG2: '공과금'
  };
  if (code && codeMap[code]) {
    // 음식점(FD6) 안에 베이커리/디저트/카페가 섞인 경우 카페로 세분화
    if (code === 'FD6' && /카페|커피|디저트|베이커리|제과|빵|도넛|아이스크림|빙수|와플|마카롱/.test(name)) {
      return '카페';
    }
    return codeMap[code];
  }

  // 그룹 코드가 비어있는 미용실·스크린골프·꽃집·의류·다이소 등은 상세 업종 문자열로 매핑
  return mapNaverCategory_(name);
}

function lookupKakaoLocalCategory_(merchant, overrideKey) {
  const cleanOverride = String(overrideKey || '').replace(/^KakaoAK\s+/i, '').trim();
  const cfg = cleanOverride
    ? { restApiKey: cleanOverride, configured: true }
    : getKakaoConfig_();
  if (!cfg.configured) {
    return { ok: false, configured: false, category: '', message: '카카오 REST API 키가 설정되지 않았어요.' };
  }
  const query = cleanNaverQuery_(merchant);
  if (!query) {
    return { ok: false, configured: true, skipped: true, category: '', message: '검색할 수 없는 상호명이에요.' };
  }
  if (typeof UrlFetchApp === 'undefined') {
    return { ok: false, configured: true, category: '', message: 'UrlFetchApp을 사용할 수 없는 환경이에요.' };
  }
  try {
    const url = 'https://dapi.kakao.com/v2/local/search/keyword.json?query='
      + encodeURIComponent(query) + '&size=5';
    const res = UrlFetchApp.fetch(url, {
      method: 'get',
      headers: {
        Authorization: 'KakaoAK ' + cfg.restApiKey
      },
      muteHttpExceptions: true
    });
    const status = res.getResponseCode();
    const rawBody = res.getContentText() || '{}';
    let data = {};
    try { data = JSON.parse(rawBody); } catch (e) {}

    if (status === 401) {
      return {
        ok: false,
        configured: true,
        status,
        category: '',
        message: '카카오 REST API 키가 올바르지 않아요. [앱] > [플랫폼 키] > [REST API 키]를 확인해 주세요.'
      };
    }
    if (status === 403) {
      return {
        ok: false,
        configured: true,
        status,
        category: '',
        message: '카카오맵 API가 꺼져 있어요. 카카오디벨로퍼스 앱 관리의 [카카오맵] > [사용 설정] 상태를 ON으로 켜 주세요.'
      };
    }
    if (status === 400 && data && data.code === -10) {
      return { ok: false, configured: true, status, category: '', message: '카카오맵 무료 쿼터를 모두 사용했어요.' };
    }
    if (status < 200 || status >= 300) {
      const errMsg = (data && data.message) ? ` (${data.message})` : '';
      return { ok: false, configured: true, status, category: '', message: `카카오맵 API 오류 HTTP ${status}${errMsg}` };
    }

    const docs = Array.isArray(data.documents) ? data.documents : [];
    if (!docs.length) {
      return { ok: false, configured: true, query, category: '', message: `"${query}" 검색 결과가 없어요.` };
    }

    let picked = null;
    for (let i = 0; i < docs.length; i++) {
      const title = String(docs[i].place_name || '').trim();
      const catName = String(docs[i].category_name || '').trim();
      const grpCode = String(docs[i].category_group_code || '').trim();
      const mapped = mapKakaoCategory_(grpCode, catName);
      if (mapped && naverTitleMatchesQuery_(query, title)) {
        picked = {
          title,
          kakaoCategory: catName || String(docs[i].category_group_name || '').trim(),
          address: String(docs[i].road_address_name || docs[i].address_name || '').trim(),
          category: mapped
        };
        break;
      }
    }
    if (!picked) {
      for (let i = 0; i < docs.length; i++) {
        const title = String(docs[i].place_name || '').trim();
        const catName = String(docs[i].category_name || '').trim();
        const grpCode = String(docs[i].category_group_code || '').trim();
        const mapped = mapKakaoCategory_(grpCode, catName);
        if (mapped) {
          picked = {
            title,
            kakaoCategory: catName || String(docs[i].category_group_name || '').trim(),
            address: String(docs[i].road_address_name || docs[i].address_name || '').trim(),
            category: mapped
          };
          break;
        }
      }
    }
    if (!picked) {
      const firstTitle = String(docs[0].place_name || '').trim();
      const firstCat = String(docs[0].category_name || '').trim();
      return {
        ok: false,
        configured: true,
        query,
        matchedTitle: firstTitle,
        kakaoCategory: firstCat,
        category: '',
        message: `"${firstTitle}"(${firstCat || '업종 미상'})는 매핑할 카테고리가 없어요.`
      };
    }
    return {
      ok: true,
      configured: true,
      query,
      matchedTitle: picked.title,
      kakaoCategory: picked.kakaoCategory,
      address: picked.address,
      category: picked.category
    };
  } catch (err) {
    const errStr = String(err || '');
    if (/script\.external_request|권한|permission/i.test(errStr)) {
      return {
        ok: false,
        configured: true,
        category: '',
        message: 'Apps Script 외부 연결 권한이 필요해요. Apps Script 편집기에서 authorizeExternalApi를 한 번 실행해 권한을 허용해 주세요.'
      };
    }
    return { ok: false, configured: true, category: '', message: '카카오맵 조회 중 오류: ' + errStr };
  }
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
