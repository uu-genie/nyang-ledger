const SHEET_TX = 'Transactions';
const SHEET_SETTINGS = 'Settings';
const SHEET_RULES = 'Rules';
const SECRET_TOKEN = '';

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
  return '초기화 완료!';
}

function doGet(e) {
  const params = (e && e.parameter) || {};
  if (params.action === 'list') {
    return jsonResponse(getAllData());
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('냥냥 가계부')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    const body = e && e.postData && e.postData.contents
      ? JSON.parse(e.postData.contents)
      : {};

    if (SECRET_TOKEN && body.secret !== SECRET_TOKEN) {
      return jsonResponse({ ok: false, message: '인증 토큰이 일치하지 않습니다.' });
    }

    const action = body.action || 'ingest';

    if (action === 'ingest') {
      const rawText = String(body.rawText || '').trim();
      const source = body.source || detectSource(rawText);
      if (!rawText) {
        return jsonResponse({ ok: false, message: '수신된 텍스트가 없습니다.' });
      }
      if (isAdText(rawText)) {
        return jsonResponse({ ok: true, skipped: true, message: '광고/안내 문구라 건너뛰었어요.' });
      }
      const parsed = parsePaymentTextServer(rawText, source);
      if (!parsed.amount || parsed.amount <= 0) {
        return jsonResponse({ ok: false, message: '금액을 찾지 못했어요.', parsed });
      }
      const dup = isDuplicateTx(parsed);
      if (dup && !body.allowDuplicate) {
        return jsonResponse({
          ok: true,
          skipped: true,
          message: `중복 건너뜀: ${parsed.merchant} ${parsed.amount.toLocaleString()}원`,
          tx: parsed
        });
      }
      const saved = appendTx(parsed);
      return jsonResponse({
        ok: true,
        skipped: false,
        message: `기록 완료: ${saved.merchant} ${saved.amount.toLocaleString()}원 (${saved.category})`,
        tx: saved
      });
    }

    if (action === 'add') {
      const saved = appendTx(body.tx || {});
      return jsonResponse({ ok: true, tx: saved });
    }

    if (action === 'update') {
      const ok = updateTx(body.tx || {});
      return jsonResponse({ ok });
    }

    if (action === 'delete') {
      const ok = deleteTx(body.id);
      return jsonResponse({ ok });
    }

    if (action === 'setBudget') {
      setBudget(Number(body.budget) || 0);
      return jsonResponse({ ok: true, budget: Number(body.budget) || 0 });
    }

    if (action === 'import') {
      const list = Array.isArray(body.transactions) ? body.transactions : [];
      const skipDuplicates = body.skipDuplicates !== false;
      const result = importTxs(list, skipDuplicates);
      return jsonResponse(result);
    }

    return jsonResponse({ ok: false, message: '알 수 없는 action입니다.' });
  } catch (err) {
    return jsonResponse({ ok: false, message: String(err) });
  }
}

function getAllData() {
  ensureSheets();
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
  return { ok: true, budget: getBudget(), sheetUrl, transactions };
}

function importTxs(list, skipDuplicates) {
  ensureSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_TX);
  const existing = getAllData().transactions;
  const seen = existing.slice();
  const now = new Date();
  const baseTs = now.getTime();
  const todayDate = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd');
  const rowsToWrite = [];
  let skipped = 0;

  for (let i = 0; i < list.length; i++) {
    const raw = list[i] || {};
    const amount = Math.round(Number(raw.amount) || 0);
    if (amount <= 0) {
      skipped++;
      continue;
    }
    const type = ['expense', 'income', 'refund'].includes(raw.type) ? raw.type : 'expense';
    const date = String(raw.date || todayDate).trim() || todayDate;
    const time = formatTimeValue(raw.time || '') || '00:00';
    const merchant = String(raw.merchant || '결제 내역').trim().slice(0, 40) || '결제 내역';
    let category = String(raw.category || '').trim();
    if (!category || category === '기타') {
      const ruleCat = findRuleCategory(merchant);
      if (ruleCat) category = ruleCat;
    }
    if (!category) category = '기타';
    const method = String(raw.method || '카드결제').trim() || '카드결제';
    const source = String(raw.source || 'import').trim() || 'import';
    const memo = String(raw.memo || '').trim();

    const prefix = merchant.slice(0, 3);
    const isDup = skipDuplicates && seen.some(t =>
      t.date === date &&
      Number(t.amount) === amount &&
      t.type === type &&
      (prefix ? (t.merchant || '').includes(prefix) : true)
    );
    if (isDup) {
      skipped++;
      continue;
    }

    const item = {
      id: raw.id || ('tx_imp_' + baseTs + '_' + i),
      date, time, type, amount, merchant, category, method, source, memo
    };
    seen.push(item);
    rowsToWrite.push([item.id, item.date, item.time, item.type, item.amount, item.merchant, item.category, item.method, item.source, item.memo]);
  }

  if (rowsToWrite.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, rowsToWrite.length, 10).setValues(rowsToWrite);
  }

  const latest = getAllData();
  return {
    ok: true,
    added: rowsToWrite.length,
    skipped,
    budget: latest.budget,
    sheetUrl: latest.sheetUrl,
    transactions: latest.transactions
  };
}

function appendTx(tx) {
  ensureSheets();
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

function updateTx(tx) {
  if (!tx.id) return false;
  ensureSheets();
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
        saveRule(merchant, category);
      }
      return true;
    }
  }
  return false;
}

function deleteTx(id) {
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

function getBudget() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === 'budget') return Number(rows[i][1]) || 1500000;
  }
  return 1500000;
}

function setBudget(val) {
  ensureSheets();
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

function saveRule(merchant, category) {
  ensureSheets();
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

function findRuleCategory(merchant) {
  ensureSheets();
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

function isDuplicateTx(parsed) {
  const data = getAllData().transactions;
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

function parsePaymentTextServer(raw, forcedSource) {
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

  let category = findRuleCategory(merchant);
  if (!category) {
    if (type === 'income') category = '급여·수입';
    else if (/병원|약국|의원|치과|내과|이비인후과|소아과|한의원|피부과|안과|정형외과/.test(merchant)) category = '병원·의료';
    else if (/스타벅스|투썸|메가커피|컴포즈|카페|이디야|폴바셋|빽다방|할리스|공차|커피|베이커리|빵집/.test(merchant)) category = '카페';
    else if (/배달의민족|요기요|쿠팡이츠|식당|김밥|국밥|치킨|피자|온기정|횟집|분식|버거|맥도날드|롯데리아|버거킹|서브웨이|고기|삼겹|초밥|라멘|짜장|짬뽕|한식|중식|일식|양식/.test(merchant)) category = '식비';
    else if (/GS25|CU|세븐일레븐|이마트|홈플러스|롯데마트|마트|편의점/.test(merchant)) category = '편의점·마트';
    else if (/교통|지하철|버스|택시|카카오T|KTX|코레일|주유소|주차장|하이패스/.test(merchant)) category = '교통';
    else if (/쿠팡|무신사|올리브영|네이버쇼핑|다이소|유니클로|자라|백화점/.test(merchant)) category = '쇼핑';
    else if (/넷플릭스|유튜브|SKT|KT|LG U\+|통신|멜론|스포티파이|구독/.test(merchant)) category = '구독·통신';
    else category = '기타';
  }

  return {
    id: 'tx_' + now.getTime(),
    date, time, type, amount, merchant, category, method, source,
    memo: '단축어 자동 기록 (v4)'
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

function ensureSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(SHEET_TX) || !ss.getSheetByName(SHEET_SETTINGS) || !ss.getSheetByName(SHEET_RULES)) {
    setupSheet();
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
