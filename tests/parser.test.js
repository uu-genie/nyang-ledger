const test = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

function loadGasRuntime(rulesRows = [], urlFetchHandler = null) {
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
  const fetchCalls = [];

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
          if (!sheets[name][row - 1 + r]) sheets[name][row - 1 + r] = [];
          for (let c = 0; c < vals[r].length; c++) {
            sheets[name][row - 1 + r][col - 1 + c] = vals[r][c];
          }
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
    UrlFetchApp: {
      fetch: (url, opts) => {
        fetchCalls.push({ url, opts });
        const result = typeof urlFetchHandler === 'function'
          ? urlFetchHandler(url, opts)
          : { status: 200, body: { items: [] } };
        const status = result.status || 200;
        const text = typeof result.body === 'string' ? result.body : JSON.stringify(result.body || {});
        return {
          getResponseCode: () => status,
          getContentText: () => text
        };
      }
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
    __propsStore: propsStore,
    __fetchCalls: fetchCalls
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

test('importTxs_는 여러 내역을 일괄 저장하고 재가져오기 중복만 정확히 건너뛴다', () => {
  const gas = loadGasRuntime([['우리동네반찬', '식비', '2026-12-20 10:00']]);
  const batch = [
    { date: '2026-12-26', time: '00:00', type: 'expense', amount: 12000, merchant: '우리동네반찬', category: '기타', method: '신한카드' },
    { date: '2026-12-26', time: '00:00', type: 'expense', amount: 12000, merchant: '우리동네반찬', category: '기타', method: '신한카드' },
    { date: '2026-12-26', time: '00:00', type: 'expense', amount: 6000, merchant: '커피(폴바셋)', category: '카페', method: '신한카드' },
    { date: '2026-12-26', time: '00:00', type: 'expense', amount: 6000, merchant: '커피(사운즈커피)', category: '카페', method: '신한카드' },
    { date: '2026-12-26', time: '15:00', type: 'income', amount: 50000, merchant: '용돈', category: '급여·수입', method: '토스뱅크' }
  ];
  const res1 = gas.importTxs_(batch, true);
  assert.equal(res1.ok, true);
  assert.equal(res1.added, 5);
  assert.equal(res1.skipped, 0);
  const banchan = res1.transactions.find(t => t.merchant === '우리동네반찬');
  assert.equal(banchan.category, '식비');

  // 같은 파일 재가져오기 시 5건 모두 중복 건너뜀
  const res2 = gas.importTxs_(batch, true);
  assert.equal(res2.ok, true);
  assert.equal(res2.added, 0);
  assert.equal(res2.skipped, 5);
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

test('syncRules가 기본 분류 + 괄호 단골 상호를 통합·중복제거해 Rules 시트에 등록한다', () => {
  const gas = loadGasRuntime();
  gas.apiCall({ action: 'setupSecret', newSecret: 'pw1234' });
  const txSheet = gas.SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Transactions');
  const sampleTxs = [
    ['t1', '2026-12-01', '10:00', 'expense', 5000, '커피(투썸)', '카페', '신한카드', 'import', ''],
    ['t2', '2026-12-02', '10:00', 'expense', 5000, '커피(투쌈)', '카페', '신한카드', 'import', ''],
    ['t3', '2026-12-03', '20:00', 'expense', 60000, '숙박(투쌈_꿀스테이)', '문화생활', '신한카드', 'import', ''],
    ['t4', '2026-12-04', '11:00', 'expense', 4500, '커피(우리동네)', '카페', '신한카드', 'import', ''],
    ['t5', '2026-12-05', '11:00', 'expense', 4500, '커피(동네커피)', '카페', '신한카드', 'import', ''],
    ['t6', '2026-12-06', '12:00', 'expense', 12000, '점심(완뚝순부두)', '식비', '신한카드', 'import', ''],
    ['t7', '2026-12-07', '12:00', 'expense', 12000, '점심(완뚝순두부)', '식비', '신한카드', 'import', ''],
    ['t8', '2026-12-08', '13:00', 'expense', 6000, '커피(파스쿠치)', '카페', '신한카드', 'import', ''],
    ['t9', '2026-12-09', '13:00', 'expense', 6000, '커피(파스쿠찌)', '카페', '신한카드', 'import', ''],
    ['t10', '2026-12-10', '14:00', 'expense', 15000, '점심(미즈)', '식비', '신한카드', 'import', ''],
    ['t11', '2026-12-11', '14:00', 'expense', 15000, '점심(미즈컨테이너)', '식비', '신한카드', 'import', ''],
    ['t12', '2026-12-12', '15:00', 'expense', 30000, '미용(임희진헤어)', '미용', '신한카드', 'import', ''],
    ['t13', '2026-12-13', '15:00', 'expense', 30000, '미용(임희진헤어)', '미용', '신한카드', 'import', ''],
    ['t14', '2026-12-14', '09:00', 'expense', 20000, '조기축구(에이스)', '문화생활', '신한카드', 'import', ''],
    ['t15', '2026-12-15', '09:00', 'expense', 20000, '조기축구(에이스)', '문화생활', '신한카드', 'import', ''],
    ['t16', '2026-12-16', '18:00', 'expense', 40000, '모임(수산시장)', '문화생활', '신한카드', 'import', ''],
    ['t17', '2026-12-17', '18:00', 'expense', 40000, '모임(수산시장)', '문화생활', '신한카드', 'import', ''],
    ['t18', '2026-12-18', '16:00', 'expense', 5000, '약국(파스)', '병원·의료', '신한카드', 'import', ''],
    ['t19', '2026-12-19', '16:00', 'expense', 5000, '약국(파스)', '병원·의료', '신한카드', 'import', ''],
    ['t20', '2026-12-20', '17:00', 'expense', 5500, '커피(엔젤)', '카페', '신한카드', 'import', ''],
    ['t21', '2026-12-21', '17:00', 'expense', 5500, '커피(엔젤리너스)', '카페', '신한카드', 'import', ''],
    ['t22', '2026-12-22', '19:00', 'expense', 20000, '저녁(bhc)', '식비', '신한카드', 'import', ''],
    ['t23', '2026-12-23', '19:00', 'expense', 20000, '저녁(bhc치킨)', '식비', '신한카드', 'import', '']
  ];
  sampleTxs.forEach(r => txSheet.appendRow(r));

  const res = gas.apiCall({ action: 'syncRules', secret: 'pw1234', minVisits: 2, includeDefaults: true });
  assert.equal(res.ok, true);
  assert.ok(res.addedDefaults >= 30);
  assert.ok(res.addedExtracted >= 6);

  const rulesSheet = gas.SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Rules');
  const ruleRows = rulesSheet.getDataRange().getValues().slice(1);
  const byKw = new Map(ruleRows.map(r => [String(r[0]).toLowerCase(), String(r[1])]));

  // 통합 확인
  assert.equal(byKw.get('투썸플레이스'), '카페');
  assert.equal(byKw.has('투썸'), false);
  assert.equal(byKw.has('투쌈'), false);
  assert.equal(byKw.get('동네커피'), '카페');
  assert.equal(byKw.has('우리동네'), false);
  assert.equal(byKw.get('완뚝순두부'), '식비');
  assert.equal(byKw.has('완뚝순부두'), false);
  assert.equal(byKw.get('파스쿠찌'), '카페');
  assert.equal(byKw.has('파스쿠치'), false);
  assert.equal(byKw.get('미즈컨테이너'), '식비');
  assert.equal(byKw.has('미즈'), false);
  assert.equal(byKw.get('엔제리너스'), '카페');
  assert.equal(byKw.has('엔젤'), false);
  assert.equal(byKw.get('임희진헤어'), '미용');
  assert.equal(byKw.get('bhc'), '식비');
  assert.equal(byKw.has('bhc치킨'), false);

  // 모임/물품/숙박 제외 확인
  assert.equal(byKw.has('에이스'), false);
  assert.equal(byKw.has('수산시장'), false);
  assert.equal(byKw.has('파스'), false);

  // 중복 실행 시 0건 추가(멱등성)
  const res2 = gas.apiCall({ action: 'syncRules', secret: 'pw1234', minVisits: 2, includeDefaults: true });
  assert.equal(res2.ok, true);
  assert.equal(res2.added, 0);

  // 실제 카드 알림 분류 검증 (미즈컨테이너는 식비, 미즈노는 오분류 안 됨)
  assert.equal(gas.findRuleCategory_('투썸플레이스 대구범어점'), '카페');
  assert.equal(gas.findRuleCategory_('파스쿠찌 수성못점'), '카페');
  assert.equal(gas.findRuleCategory_('임희진헤어'), '미용');
  assert.equal(gas.findRuleCategory_('미즈컨테이너 대구점'), '식비');
  assert.equal(gas.findRuleCategory_('미즈노코리아'), '');
  assert.equal(gas.findRuleCategory_('파스'), '');
});

test('한 화면에 롯데카드·신한카드·iM뱅크 알림이 여러 건 섞여 있을 때 전부 분리 등록하고 기존 중복건은 제외한다', () => {
  const gas = loadGasRuntime([['동네커피', '카페', '2026-12-26 10:00']]);
  gas.apiCall({ action: 'setupSecret', newSecret: 'pw1234' });
  const txSheet = gas.SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Transactions');
  const yr = new Date().getFullYear();
  // 신한카드 동네커피 건은 이미 시트에 등록되어 있다고 가정
  txSheet.appendRow(['tx_prev_1', `${yr}-12-27`, '14:14', 'expense', 5500, '동네커피', '카페', '신한카드', 'ocr', '']);

  const raw = `SKT 5G
알림센터
디지로카
2분 전
롯데카드(1234) 승인 홍*동 12,500원 일시불
12/27 14:22 투썸플레이스 대구점

신한 SOL페이
10분 전
신한카드 승인 5,500원(일시불) 12/27 14:14
동네커피

iM뱅크
12/27 11:13 | 24613**9814
출금 20,000 | 잔액 28,545
토스 유유진`;

  const res = gas.apiCall({ action: 'ingest', secret: 'pw1234', rawText: raw, source: 'ocr' });
  assert.equal(res.ok, true);
  assert.equal(res.skipped, false);
  assert.equal(res.addedCount, 2);
  assert.equal(res.skippedCount, 1);
  assert.equal(res.transactions.length, 2);

  const lotte = res.transactions.find(t => t.method === '롯데카드');
  assert.ok(lotte);
  assert.equal(lotte.amount, 12500);
  assert.equal(lotte.merchant, '투썸플레이스 대구점');
  assert.equal(lotte.category, '카페');
  assert.equal(lotte.time, '14:22');

  const im = res.transactions.find(t => t.method === 'iM뱅크');
  assert.ok(im);
  assert.equal(im.amount, 20000);
  assert.equal(im.merchant, '토스 유유진');

  // 같은 화면을 한 번 더 캡처하면 3건 모두 중복 제외
  const res2 = gas.apiCall({ action: 'ingest', secret: 'pw1234', rawText: raw, source: 'ocr' });
  assert.equal(res2.ok, true);
  assert.equal(res2.skipped, true);
  assert.equal(res2.addedCount, 0);
  assert.equal(res2.skippedCount, 3);
});

test('카드앱 이용내역 리스트(여러 건)와 같은 날 시간만 다른 동일 금액 결제를 정확히 구분한다', () => {
  const gas = loadGasRuntime();
  gas.apiCall({ action: 'setupSecret', newSecret: 'pw1234' });

  const raw = `신한카드
이용내역
12.27 09:15
투썸플레이스 대구점
일시불 5,500원
12.27 14:30
투썸플레이스 대구점
일시불 5,500원
12.27 12:05
동네짬뽕
일시불 11,000원`;

  const res = gas.apiCall({ action: 'ingest', secret: 'pw1234', rawText: raw, source: 'ocr' });
  assert.equal(res.ok, true);
  assert.equal(res.addedCount, 3);
  assert.equal(res.skippedCount, 0);
  assert.equal(res.transactions.every(t => t.method === '신한카드'), true);
  assert.equal(res.transactions[0].time, '09:15');
  assert.equal(res.transactions[1].time, '14:30');
  assert.equal(res.transactions[2].merchant, '동네짬뽕');
  assert.equal(res.transactions[2].amount, 11000);
});

test('어제·오후 시간 표기 및 한 줄짜리 다중 문자([Web발신]) 파싱이 정상 동작한다', () => {
  const gas = loadGasRuntime();
  gas.apiCall({ action: 'setupSecret', newSecret: 'pw1234' });

  const raw = `[Web발신]
신한카드(5291)승인 홍*동 8,500원(일시불) 12/27 12:10 동네짬뽕
[Web발신]
롯데카드 승인 15,000원 어제 오후 2:15 파스쿠찌`;

  const res = gas.apiCall({ action: 'ingest', secret: 'pw1234', rawText: raw, source: 'sms' });
  assert.equal(res.ok, true);
  assert.equal(res.addedCount, 2);
  const first = res.transactions[0];
  const second = res.transactions[1];
  assert.equal(first.method, '신한카드');
  assert.equal(first.merchant, '동네짬뽕');
  assert.equal(first.amount, 8500);
  assert.equal(second.method, '롯데카드');
  assert.equal(second.merchant, '파스쿠찌');
  assert.equal(second.amount, 15000);
  assert.equal(second.time, '14:15');
  const yesterday = new Date(Date.now() - 24 * 60 * 60 * 1000);
  const yStr = `${yesterday.getFullYear()}-${String(yesterday.getMonth() + 1).padStart(2, '0')}-${String(yesterday.getDate()).padStart(2, '0')}`;
  assert.equal(second.date, yStr);
});

test('카드별 월 목표 실적 저장 및 조회(setCardTargets)가 정상 동작한다', () => {
  const gas = loadGasRuntime();
  gas.apiCall({ action: 'setupSecret', newSecret: 'pw1234' });
  const saved = gas.apiCall({
    action: 'setCardTargets',
    secret: 'pw1234',
    cardTargets: { '신한카드': 300000, '롯데카드': 500000, '현금': 0, '무효': -100 }
  });
  assert.equal(saved.ok, true);
  assert.deepEqual(Object.assign({}, saved.cardTargets), { '신한카드': 300000, '롯데카드': 500000 });
  const listRes = gas.apiCall({ action: 'list', secret: 'pw1234' });
  assert.deepEqual(Object.assign({}, listRes.cardTargets), { '신한카드': 300000, '롯데카드': 500000 });
});

test('고정비 개별 제외 내역 ID 저장 및 조회(setFixedExcluded)가 정상 동작한다', () => {
  const gas = loadGasRuntime();
  gas.apiCall({ action: 'setupSecret', newSecret: 'pw1234' });
  const saved = gas.apiCall({
    action: 'setFixedExcluded',
    secret: 'pw1234',
    fixedExcludedIds: ['tx_1', 'tx_2', 'tx_1', '']
  });
  assert.equal(saved.ok, true);
  assert.deepEqual(Array.from(saved.fixedExcludedIds), ['tx_1', 'tx_2']);
  const listRes = gas.apiCall({ action: 'list', secret: 'pw1234' });
  assert.deepEqual(Array.from(listRes.fixedExcludedIds), ['tx_1', 'tx_2']);
});

test('고정비 수동 포함(setFixedIncluded) 및 Rules 직접 추가·수정·삭제가 정상 동작한다', () => {
  const gas = loadGasRuntime();
  gas.apiCall({ action: 'setupSecret', newSecret: 'pw1234' });

  const inc = gas.apiCall({
    action: 'setFixedIncluded',
    secret: 'pw1234',
    fixedIncludedIds: ['tx_golf_lesson', 'tx_golf_lesson', 'tx_gym']
  });
  assert.equal(inc.ok, true);
  assert.deepEqual(Array.from(inc.fixedIncludedIds), ['tx_golf_lesson', 'tx_gym']);

  const added = gas.apiCall({ action: 'saveRule', secret: 'pw1234', keyword: '고바슨', category: '카페' });
  assert.equal(added.ok, true);
  assert.equal(added.rules.length, 1);
  assert.equal(added.rules[0].keyword, '고바슨');
  assert.equal(added.rules[0].category, '카페');

  // 같은 키워드 카테고리 수정 시 중복 없이 업데이트
  const updated = gas.apiCall({ action: 'saveRule', secret: 'pw1234', keyword: '고바슨', category: '식비' });
  assert.equal(updated.ok, true);
  assert.equal(updated.rules.length, 1);
  assert.equal(updated.rules[0].category, '식비');

  const listRes = gas.apiCall({ action: 'list', secret: 'pw1234' });
  assert.deepEqual(Array.from(listRes.fixedIncludedIds), ['tx_golf_lesson', 'tx_gym']);
  assert.equal(listRes.rules.length, 1);

  const deleted = gas.apiCall({ action: 'deleteRule', secret: 'pw1234', keyword: '고바슨' });
  assert.equal(deleted.ok, true);
  assert.equal(deleted.rules.length, 0);
});

test('네이버 지도 업종 문자열이 냥냥 가계부 카테고리로 정확히 매핑된다', () => {
  const gas = loadGasRuntime();
  assert.equal(gas.mapNaverCategory_('카페,디저트>카페'), '카페');
  assert.equal(gas.mapNaverCategory_('음식점>중식당'), '식비');
  assert.equal(gas.mapNaverCategory_('스포츠,오락>스크린골프장'), '문화생활');
  assert.equal(gas.mapNaverCategory_('쇼핑,유통>골프용품'), '쇼핑');
  assert.equal(gas.mapNaverCategory_('교육,학문>스터디카페'), '교육');
  assert.equal(gas.mapNaverCategory_('병원,의원>내과'), '병원·의료');
  assert.equal(gas.mapNaverCategory_('생활,편의>동물병원'), '생필품');
  assert.equal(gas.mapNaverCategory_('뷰티>미용실'), '미용');
  assert.equal(gas.mapNaverCategory_('생활,편의>편의점'), '편의점·마트');
  assert.equal(gas.mapNaverCategory_('교통,수송>주유소'), '교통');
  assert.equal(gas.mapNaverCategory_('쇼핑,유통>꽃집,꽃배달'), '선물·경조사');
});

test('네이버 지도 API 설정·테스트 및 미등록 상호 자동 분류 + Rules 자동 학습이 정상 동작한다', () => {
  const gas = loadGasRuntime([], (url, opts) => {
    assert.equal(opts.headers['X-Naver-Client-Id'], 'naver_id_12345');
    assert.equal(opts.headers['X-Naver-Client-Secret'], 'naver_secret_xyz');
    const q = decodeURIComponent(new URL(url).searchParams.get('query') || '');
    if (q === '잔걸음') {
      return {
        status: 200,
        body: {
          items: [
            { title: '<b>잔걸음</b>', category: '카페,디저트>카페', roadAddress: '대구광역시 중구 동성로 12' }
          ]
        }
      };
    }
    if (q === '비산루카스') {
      return {
        status: 200,
        body: {
          items: [
            { title: '<b>루카스</b>커피 비산점', category: '카페,디저트>커피전문점', roadAddress: '대구광역시 서구 비산동 1' }
          ]
        }
      };
    }
    return { status: 200, body: { items: [] } };
  });

  gas.apiCall({ action: 'setupSecret', newSecret: 'pw1234' });

  // 초기 상태: 미설정
  const initList = gas.apiCall({ action: 'list', secret: 'pw1234' });
  assert.equal(initList.naverApiConfigured, false);
  assert.equal(initList.naverClientIdMask, '');

  // 저장 전 임시 키로 테스트 가능
  const preTest = gas.apiCall({
    action: 'testNaverLookup',
    secret: 'pw1234',
    query: '비산루카스',
    clientId: 'naver_id_12345',
    clientSecret: 'naver_secret_xyz'
  });
  assert.equal(preTest.ok, true);
  assert.equal(preTest.category, '카페');
  assert.equal(preTest.matchedTitle, '루카스커피 비산점');

  // API 키 저장 — 응답/목록에 평문 Secret이나 전체 Client ID가 절대 노출되지 않아야 함
  const saved = gas.apiCall({
    action: 'setNaverApiConfig',
    secret: 'pw1234',
    clientId: 'naver_id_12345',
    clientSecret: 'naver_secret_xyz'
  });
  assert.equal(saved.ok, true);
  assert.equal(saved.naverApiConfigured, true);
  assert.equal(saved.naverClientIdMask, 'nave••••');
  assert.equal(JSON.stringify(saved).includes('naver_secret_xyz'), false);
  assert.equal(JSON.stringify(saved).includes('naver_id_12345'), false);

  const listAfterSave = gas.apiCall({ action: 'list', secret: 'pw1234' });
  assert.equal(listAfterSave.naverApiConfigured, true);
  assert.equal(listAfterSave.naverClientIdMask, 'nave••••');
  assert.equal(JSON.stringify(listAfterSave).includes('naver_secret_xyz'), false);

  // 1차 결제(미등록 상호 '잔걸음'): 네이버 지도 API로 '카페' 분류 + Rules 자동 학습
  const callsBefore = gas.__fetchCalls.length;
  const ingest1 = gas.apiCall({
    action: 'ingest',
    secret: 'pw1234',
    source: 'sms',
    rawText: '[Web발신]\n신한카드(1234) 승인 5,500원 12/27 10:15 잔걸음'
  });
  assert.equal(ingest1.ok, true);
  assert.equal(ingest1.tx.merchant, '잔걸음');
  assert.equal(ingest1.tx.category, '카페');
  assert.ok(ingest1.message.includes('네이버지도'));
  assert.equal(gas.__fetchCalls.length, callsBefore + 1);

  // Rules에 자동 학습되었는지 확인
  const listWithRule = gas.apiCall({ action: 'list', secret: 'pw1234' });
  assert.ok(listWithRule.rules.some(r => r.keyword === '잔걸음' && r.category === '카페'));

  // 2차 결제('잔걸음' 재방문): Rules에서 즉시 매칭되므로 네이버 API 호출 0회!
  const callsBefore2 = gas.__fetchCalls.length;
  const ingest2 = gas.apiCall({
    action: 'ingest',
    secret: 'pw1234',
    source: 'sms',
    rawText: '[Web발신]\n신한카드(1234) 승인 6,000원 12/27 15:20 잔걸음'
  });
  assert.equal(ingest2.ok, true);
  assert.equal(ingest2.tx.category, '카페');
  assert.equal(gas.__fetchCalls.length, callsBefore2);

  // 연결 해제 시 상태 초기화
  const cleared = gas.apiCall({ action: 'setNaverApiConfig', secret: 'pw1234', clear: true });
  assert.equal(cleared.ok, true);
  assert.equal(cleared.naverApiConfigured, false);
  assert.equal(cleared.naverClientIdMask, '');
});

test('카카오맵 카테고리 그룹코드 및 업종 문자열이 정확히 매핑된다', () => {
  const gas = loadGasRuntime();
  assert.equal(gas.mapKakaoCategory_('CE7', '음식점 > 카페 > 커피전문점'), '카페');
  assert.equal(gas.mapKakaoCategory_('FD6', '음식점 > 중식 > 중화요리'), '식비');
  assert.equal(gas.mapKakaoCategory_('FD6', '음식점 > 간식 > 제과,베이커리'), '카페');
  assert.equal(gas.mapKakaoCategory_('CE7', '가정,생활 > 스터디카페'), '교육');
  assert.equal(gas.mapKakaoCategory_('CS2', '가정,생활 > 편의점'), '편의점·마트');
  assert.equal(gas.mapKakaoCategory_('HP8', '의료,건강 > 병원 > 내과'), '병원·의료');
  assert.equal(gas.mapKakaoCategory_('PM9', '의료,건강 > 약국'), '병원·의료');
  assert.equal(gas.mapKakaoCategory_('OL7', '교통,수송 > 주유소'), '교통');
  assert.equal(gas.mapKakaoCategory_('', '스포츠,레저 > 골프 > 스크린골프'), '문화생활');
  assert.equal(gas.mapKakaoCategory_('', '가정,생활 > 미용 > 미용실'), '미용');
  assert.equal(gas.mapKakaoCategory_('', '의료,건강 > 동물병원'), '생필품');
});

test('카카오맵 API 키 저장·테스트·자동 분류 및 Rules 자동 학습이 정상 동작한다', () => {
  const gas = loadGasRuntime([], (url, opts) => {
    assert.equal(opts.headers.Authorization, 'KakaoAK kakao_rest_key_987654321');
    const q = decodeURIComponent(new URL(url).searchParams.get('query') || '');
    if (q === '잔걸음') {
      return {
        status: 200,
        body: {
          documents: [
            {
              place_name: '잔걸음',
              category_group_code: 'CE7',
              category_group_name: '카페',
              category_name: '음식점 > 카페 > 커피전문점',
              road_address_name: '대구 중구 동성로 12'
            }
          ]
        }
      };
    }
    if (q === '비산루카스') {
      return {
        status: 200,
        body: {
          documents: [
            {
              place_name: '루카스커피 비산점',
              category_group_code: 'CE7',
              category_group_name: '카페',
              category_name: '음식점 > 카페',
              road_address_name: '대구 서구 비산동 1'
            }
          ]
        }
      };
    }
    return { status: 200, body: { documents: [] } };
  });

  gas.apiCall({ action: 'setupSecret', newSecret: 'pw1234' });

  // 저장 전 임시 키("KakaoAK " 접두어 포함 입력도 자동 정리)로 테스트
  const preTest = gas.apiCall({
    action: 'testKakaoLookup',
    secret: 'pw1234',
    query: '비산루카스',
    restApiKey: 'KakaoAK kakao_rest_key_987654321'
  });
  assert.equal(preTest.ok, true);
  assert.equal(preTest.category, '카페');
  assert.equal(preTest.matchedTitle, '루카스커피 비산점');

  // 저장 — 원문 키 절대 노출 금지
  const saved = gas.apiCall({
    action: 'setKakaoApiConfig',
    secret: 'pw1234',
    restApiKey: 'KakaoAK kakao_rest_key_987654321'
  });
  assert.equal(saved.ok, true);
  assert.equal(saved.kakaoApiConfigured, true);
  assert.equal(saved.kakaoKeyMask, 'kaka••••');
  assert.equal(JSON.stringify(saved).includes('kakao_rest_key_987654321'), false);

  const listAfter = gas.apiCall({ action: 'list', secret: 'pw1234' });
  assert.equal(listAfter.kakaoApiConfigured, true);
  assert.equal(listAfter.kakaoKeyMask, 'kaka••••');
  assert.equal(JSON.stringify(listAfter).includes('kakao_rest_key_987654321'), false);

  // 1차 결제: 카카오맵으로 '카페' 분류 + Rules 학습
  const c1 = gas.__fetchCalls.length;
  const r1 = gas.apiCall({
    action: 'ingest',
    secret: 'pw1234',
    source: 'sms',
    rawText: '[Web발신]\n신한카드(1234) 승인 5,500원 12/27 10:15 잔걸음'
  });
  assert.equal(r1.ok, true);
  assert.equal(r1.tx.category, '카페');
  assert.ok(r1.message.includes('카카오맵'));
  assert.equal(gas.__fetchCalls.length, c1 + 1);

  // 2차 결제: Rules 적중 → API 호출 0회
  const c2 = gas.__fetchCalls.length;
  const r2 = gas.apiCall({
    action: 'ingest',
    secret: 'pw1234',
    source: 'sms',
    rawText: '[Web발신]\n신한카드(1234) 승인 6,000원 12/27 15:20 잔걸음'
  });
  assert.equal(r2.ok, true);
  assert.equal(r2.tx.category, '카페');
  assert.equal(gas.__fetchCalls.length, c2);

  // 연결 해제
  const cleared = gas.apiCall({ action: 'setKakaoApiConfig', secret: 'pw1234', clear: true });
  assert.equal(cleared.ok, true);
  assert.equal(cleared.kakaoApiConfigured, false);
  assert.equal(cleared.kakaoKeyMask, '');
});







