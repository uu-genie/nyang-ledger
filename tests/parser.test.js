const test = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

function loadGasRuntime(rulesRows = []) {
  const codePath = path.join(__dirname, '..', 'gas', 'Code.gs');
  const source = fs.readFileSync(codePath, 'utf8');

  const sheets = {
    Transactions: [['id', 'date', 'time', 'type', 'amount', 'merchant', 'category', 'method', 'source', 'memo']],
    Settings: [['key', 'value'], ['budget', '1500000']],
    Rules: [['merchantKeyword', 'category', 'updatedAt'], ...rulesRows],
    Recurring: [['id', 'dayOfMonth', 'type', 'amount', 'merchant', 'category', 'method', 'memo', 'active', 'lastApplied']]
  };
  const propsStore = {};
  const cacheStore = {};

  const makeSheet = (name) => ({
    getDataRange: () => ({
      getValues: () => sheets[name] || []
    }),
    getLastRow: () => (sheets[name] ? sheets[name].length : 0),
    getRange: (row, col, numRows = 1) => ({
      setValue: (val) => {
        if (!sheets[name][row - 1]) sheets[name][row - 1] = [];
        sheets[name][row - 1][col - 1] = val;
      },
      setValues: (vals) => {
        for (let r = 0; r < numRows; r++) {
          sheets[name][row - 1 + r] = vals[r];
        }
      }
    }),
    appendRow: (row) => {
      sheets[name].push(row);
    },
    deleteRow: (rowNum) => {
      sheets[name].splice(rowNum - 1, 1);
    },
    setFrozenRows: () => {}
  });

  const sandbox = {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getUrl: () => 'https://docs.google.com/spreadsheets/d/mock-sheet-id/edit',
        getSheetByName: (name) => (sheets[name] ? makeSheet(name) : null),
        insertSheet: (name) => {
          sheets[name] = [];
          return makeSheet(name);
        }
      })
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => (Object.prototype.hasOwnProperty.call(propsStore, k) ? propsStore[k] : null),
        setProperty: (k, v) => { propsStore[k] = String(v); },
        setProperties: (obj) => { Object.keys(obj).forEach(k => { propsStore[k] = String(obj[k]); }); },
        deleteProperty: (k) => { delete propsStore[k]; }
      })
    },
    CacheService: {
      getScriptCache: () => ({
        get: (k) => (Object.prototype.hasOwnProperty.call(cacheStore, k) ? cacheStore[k] : null),
        put: (k, v) => { cacheStore[k] = String(v); },
        remove: (k) => { delete cacheStore[k]; }
      })
    },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'SHA_256' },
      Charset: { UTF_8: 'UTF_8' },
      getUuid: () => crypto.randomUUID(),
      computeDigest: (_alg, str) => {
        const buf = crypto.createHash('sha256').update(String(str), 'utf8').digest();
        return Array.from(buf).map(b => (b > 127 ? b - 256 : b));
      },
      formatDate: (date, _tz, fmt) => {
        const d = new Date(date);
        const yyyy = String(d.getFullYear());
        const MM = String(d.getMonth() + 1).padStart(2, '0');
        const dd = String(d.getDate()).padStart(2, '0');
        const HH = String(d.getHours()).padStart(2, '0');
        const mm = String(d.getMinutes()).padStart(2, '0');
        return fmt
          .replace('yyyy', yyyy)
          .replace('MM', MM)
          .replace('dd', dd)
          .replace('HH', HH)
          .replace('mm', mm);
      }
    },
    ContentService: {
      MimeType: { JSON: 'JSON' },
      createTextOutput: (text) => ({
        text,
        setMimeType() { return this; }
      })
    },
    HtmlService: {
      XFrameOptionsMode: { ALLOWALL: 'ALLOWALL' }
    },
    __propsStore: propsStore
  };

  vm.createContext(sandbox);
  vm.runInContext(source, sandbox, { filename: 'Code.gs' });
  return sandbox;
}

test('광고/안내 문자는 isAdText에서 걸러진다', () => {
  const gas = loadGasRuntime();
  assert.equal(gas.isAdText('(광고) 신한카드 봄맞이 이벤트 안내 무료거부 080-123-4567'), true);
  assert.equal(gas.isAdText('[광고] 쿠폰 도착! 지금 확인하세요'), true);
  assert.equal(gas.isAdText('[Web발신] 신한카드 승인 12,000원 스타벅스 (광고 아님)'), false);
});

test('신한카드 문자 승인 내역 파싱 (식비)', () => {
  const gas = loadGasRuntime();
  const raw = `[Web발신]
신한카드(1234) 승인 홍길동
11,000원 일시불
12/25 12:34
부산돼지국밥
누적금액 450,000원`;
  const parsed = gas.parsePaymentTextServer_(raw, 'sms');
  assert.equal(parsed.type, 'expense');
  assert.equal(parsed.amount, 11000);
  assert.equal(parsed.merchant, '부산돼지국밥');
  assert.equal(parsed.category, '식비');
  assert.equal(parsed.method, '신한카드');
  assert.equal(parsed.time, '12:34');
});

test('신한카드 상세 화면 OCR 파싱 (병원/약국 라벨 + 누적 제외)', () => {
  const gas = loadGasRuntime();
  const raw = `SKT LTE
14:22
상세내역
이용가맹점 : 밝은내과의원
결제금액
28,500원
결제일시
2026.12.25 14:20
신한카드
누적금액 1,230,000원`;
  const parsed = gas.parsePaymentTextServer_(raw, 'ocr');
  assert.equal(parsed.type, 'expense');
  assert.equal(parsed.amount, 28500);
  assert.equal(parsed.merchant, '밝은내과의원');
  assert.equal(parsed.category, '병원·의료');
  assert.equal(parsed.date, '2026-12-25');
  assert.equal(parsed.time, '14:22');
});

test('iM뱅크 잠금화면 출금/입금 OCR 파싱', () => {
  const gas = loadGasRuntime();
  const raw = `SKT 5G
12월 25일 (금)
iM뱅크
출금 6,800원
스타벅스 센텀점
잔액 1,245,000원`;
  const parsed = gas.parsePaymentTextServer_(raw, 'ocr');
  assert.equal(parsed.type, 'expense');
  assert.equal(parsed.amount, 6800);
  assert.equal(parsed.merchant, '스타벅스 센텀점');
  assert.equal(parsed.category, '카페');
  assert.equal(parsed.method, 'iM뱅크');
});

test('결제 취소(환불) 문구 파싱', () => {
  const gas = loadGasRuntime();
  const raw = `삼성카드 승인취소
15,000원
12/16 13:10
쿠팡`;
  const parsed = gas.parsePaymentTextServer_(raw, 'sms');
  assert.equal(parsed.type, 'refund');
  assert.equal(parsed.amount, 15000);
  assert.equal(parsed.merchant, '쿠팡');
  assert.equal(parsed.category, '쇼핑');
});

test('Rules 시트 단골 가맹점 카테고리가 우선 적용된다', () => {
  const gas = loadGasRuntime([
    ['우리동네반찬', '식비', '2026-12-20 10:00']
  ]);
  const raw = `현대카드 승인
18,000원
12/25 18:10
우리동네반찬`;
  const parsed = gas.parsePaymentTextServer_(raw, 'sms');
  assert.equal(parsed.merchant, '우리동네반찬');
  assert.equal(parsed.category, '식비');
});

test('신한온누리 잠금화면 OCR에서 가맹점 끝 말줄임표(...)를 제거한다', () => {
  const gas = loadGasRuntime();
  const raw = `SKT
LTE 70
12월 26일 (토)
11:45
디지털온누리
지금
[디지털온누리상품권]
유유진님, 동네짬뽕에서 20,500원이 결제되었습니다.
신한카드
지금
[신한온누리(2097)승인] 유*진
- 승인금액: 20,500원
- 승인일자: 12/26 11:45
- 가맹점명: 동네짬뽕...`;
  const parsed = gas.parsePaymentTextServer_(raw, 'ocr');
  assert.equal(parsed.type, 'expense');
  assert.equal(parsed.amount, 20500);
  assert.equal(parsed.merchant, '동네짬뽕');
  assert.equal(parsed.category, '식비');
  assert.equal(parsed.method, '신한카드');
});

test('iM뱅크 잠금화면 출금 OCR에서 LTE 74를 건너뛰고 토스 유유진을 인식한다', () => {
  const gas = loadGasRuntime();
  const raw = `SKT
LTE 74
12월 26일 (토)
11:13
-6
-8 -3
없음
끔
출금 20,000원
지금
iM Bank
iM뱅크 12/26 11:13 | 24613**9814
출금 20,000 | 잔액 28,545
토스 유유진`;
  const parsed = gas.parsePaymentTextServer_(raw, 'ocr');
  assert.equal(parsed.type, 'expense');
  assert.equal(parsed.amount, 20000);
  assert.equal(parsed.merchant, '토스 유유진');
  assert.equal(parsed.method, 'iM뱅크');
  assert.equal(parsed.time, '11:13');
});

test('구글 시트 시간 Date 객체(1899-12-30)를 HH:mm으로 포맷한다', () => {
  const gas = loadGasRuntime();
  assert.equal(gas.formatTimeValue(new Date(1899, 11, 30, 14, 20, 0)), '14:20');
  assert.equal(gas.formatTimeValue('Sat Dec 30 1899 09:05:00 GMT+0827'), '09:05');
  assert.equal(gas.formatTimeValue('11:45'), '11:45');
  assert.equal(gas.formatTimeValue(''), '');
});

test('getAllData_는 sheetUrl을 반환하고 id가 빈 수기 행에도 ID를 자동 부여한다', () => {
  const gas = loadGasRuntime();
  const sheet = gas.SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Transactions');
  sheet.appendRow(['', '2026-12-26', '13:10', 'expense', 9500, '김밥천국', '식비', '신한카드', 'manual', '']);
  const data = gas.getAllData_();
  assert.equal(data.sheetUrl, 'https://docs.google.com/spreadsheets/d/mock-sheet-id/edit');
  assert.equal(data.transactions.length, 1);
  assert.ok(data.transactions[0].id.startsWith('tx_sheet_'));
  assert.equal(data.transactions[0].merchant, '김밥천국');
});

test('importTxs_는 여러 내역을 일괄 저장하고 중복을 건너뛴다', () => {
  const gas = loadGasRuntime([['우리동네반찬', '식비', '2026-12-20 10:00']]);
  const res1 = gas.importTxs_([
    { date: '2026-12-26', time: '12:00', type: 'expense', amount: 12000, merchant: '우리동네반찬', category: '기타', method: '신한카드' },
    { date: '2026-12-26', time: '12:00', type: 'expense', amount: 12000, merchant: '우리동네반찬', category: '기타', method: '신한카드' },
    { date: '2026-12-26', time: '15:00', type: 'income', amount: 50000, merchant: '용돈', category: '급여·수입', method: '토스뱅크' }
  ], true);
  assert.equal(res1.ok, true);
  assert.equal(res1.added, 2);
  assert.equal(res1.skipped, 1);
  const banchan = res1.transactions.find(t => t.merchant === '우리동네반찬');
  assert.equal(banchan.category, '식비');
});

test('매달 반복 지출/수입 저장, 말일 보정(2월 31일→28일), 중복 방지 및 삭제가 정상 동작한다', () => {
  const gas = loadGasRuntime();
  const saved = gas.saveRecurringItem_({
    id: 'rec_rent',
    dayOfMonth: 31,
    type: 'expense',
    amount: 550000,
    merchant: '월세',
    category: '기타',
    method: '자동이체',
    memo: '매달 말일 이체',
    active: true
  }, false);
  assert.equal(saved.ok, true);
  assert.equal(saved.recurring.length, 1);

  const addedFeb = gas.applyRecurringForMonth_(2026, 2, true);
  assert.equal(addedFeb, 1);
  // 같은 달 중복 실행 시 0건
  assert.equal(gas.applyRecurringForMonth_(2026, 2, true), 0);

  const data = gas.getAllData_(true);
  const rentTx = data.transactions.find(t => t.merchant === '월세');
  assert.equal(rentTx.date, '2026-02-28');
  assert.equal(rentTx.memo, '매달 말일 이체');

  assert.equal(gas.deleteRecurringItem_('rec_rent'), true);
  assert.equal(gas.getRecurringList_().length, 0);
});

test('비인증 GET/POST 차단, 초기 비밀번호 해시 저장, 변경 및 재설정 차단이 동작한다', () => {
  const gas = loadGasRuntime();
  // 비인증 GET 차단
  const getRes = JSON.parse(gas.doGet({ parameter: { action: 'list' } }).text);
  assert.equal(getRes.ok, false);
  assert.equal(getRes.locked, true);
  assert.equal(getRes.transactions, undefined);

  // 비밀번호 미설정 상태에서는 list 차단 + needsSetup
  assert.equal(gas.apiCall({ action: 'authStatus' }).isSet, false);
  const preList = gas.apiCall({ action: 'list' });
  assert.equal(preList.ok, false);
  assert.equal(preList.needsSetup, true);

  // 초기 비밀번호 설정 (해시 저장, 평문 미보관)
  const setupRes = gas.apiCall({ action: 'setupSecret', newSecret: 'nyang1234' });
  assert.equal(setupRes.ok, true);
  assert.ok(Array.isArray(setupRes.transactions));
  assert.equal(gas.__propsStore.LEDGER_SECRET, undefined);
  assert.ok(gas.__propsStore.LEDGER_SECRET_HASH && gas.__propsStore.LEDGER_SECRET_HASH !== 'nyang1234');

  // 이미 설정된 후 setupSecret 재호출 차단
  const setupAgain = gas.apiCall({ action: 'setupSecret', newSecret: 'hack9999' });
  assert.equal(setupAgain.ok, false);
  assert.equal(setupAgain.locked, true);

  // 비밀번호 변경 후 기존 비번 차단, 새 비번 허용
  const chg = gas.apiCall({ action: 'changeSecret', secret: 'nyang1234', newSecret: 'newpw5678' });
  assert.equal(chg.ok, true);
  assert.equal(gas.apiCall({ action: 'list', secret: 'nyang1234' }).ok, false);
  assert.equal(gas.apiCall({ action: 'list', secret: 'newpw5678' }).ok, true);
});

test('비밀번호 5회 오입력 시 브루트포스 방어 잠금이 작동한다', () => {
  const gas = loadGasRuntime();
  gas.apiCall({ action: 'setupSecret', newSecret: 'mysecret99' });
  for (let i = 1; i <= 5; i++) {
    const r = gas.apiCall({ action: 'list', secret: 'wrong' + i });
    assert.equal(r.ok, false);
    assert.equal(r.locked, true);
    assert.equal(r.remainingAttempts, 5 - i);
  }
  // 5회 실패 후에는 맞는 비밀번호도 5분간 잠금
  const blocked = gas.apiCall({ action: 'list', secret: 'mysecret99' });
  assert.equal(blocked.ok, false);
  assert.equal(blocked.rateLimited, true);
});

test('importTxs_ 덮어쓰기 모드(updateExisting)가 기존 잘못 들어간 월급 지출을 수입으로 일괄 수정한다', () => {
  const gas = loadGasRuntime();
  const sheet = gas.SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Transactions');
  // 예전 v6 가져오기에서 잘못 들어간 월급(지출/가져온 내역/기타) 및 문화생활(기타) 행 시뮬레이션
  sheet.appendRow(['tx_imp_old_1', '2026-12-01', '00:00', 'expense', 3000000, '가져온 내역', '기타', '현금', 'import', '']);
  sheet.appendRow(['tx_imp_old_2', '2026-12-19', '00:00', 'expense', 50000, '모임(수산시장)', '기타', '현금', 'import', '']);

  const res = gas.importTxs_([
    { date: '2026-12-01', time: '00:00', type: 'income', amount: 3000000, merchant: '월급', category: '급여·수입', method: '현금', source: 'import', memo: '' },
    { date: '2026-12-19', time: '00:00', type: 'expense', amount: 50000, merchant: '모임(수산시장)', category: '문화생활', method: '현금', source: 'import', memo: '' }
  ], false, false, true);

  assert.equal(res.ok, true);
  assert.equal(res.updated, 2);
  assert.equal(res.added, 0);
  assert.equal(res.transactions.length, 2);
  const salary = res.transactions.find(t => t.date === '2026-12-01');
  assert.equal(salary.type, 'income');
  assert.equal(salary.merchant, '월급');
  assert.equal(salary.category, '급여·수입');
  const culture = res.transactions.find(t => t.date === '2026-12-19');
  assert.equal(culture.category, '문화생활');
});

test('결제수단 목록 저장 및 조회(setPaymentMethods)가 정상 동작한다', () => {
  const gas = loadGasRuntime();
  gas.apiCall({ action: 'setupSecret', newSecret: 'pw1234' });
  const saved = gas.apiCall({
    action: 'setPaymentMethods',
    secret: 'pw1234',
    paymentMethods: ['신한카드', '국민카드', '롯데카드', '현금', '신한카드']
  });
  assert.equal(saved.ok, true);
  assert.deepEqual(Array.from(saved.paymentMethods), ['신한카드', '국민카드', '롯데카드', '현금']);
  const listRes = gas.apiCall({ action: 'list', secret: 'pw1234' });
  assert.deepEqual(Array.from(listRes.paymentMethods), ['신한카드', '국민카드', '롯데카드', '현금']);
});
