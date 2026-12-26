const test = require('node:test');
const assert = require('node:assert/strict');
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
    Utilities: {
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
    }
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
  const parsed = gas.parsePaymentTextServer(raw, 'sms');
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
  const parsed = gas.parsePaymentTextServer(raw, 'ocr');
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
  const parsed = gas.parsePaymentTextServer(raw, 'ocr');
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
  const parsed = gas.parsePaymentTextServer(raw, 'sms');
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
  const parsed = gas.parsePaymentTextServer(raw, 'sms');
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
  const parsed = gas.parsePaymentTextServer(raw, 'ocr');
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
  const parsed = gas.parsePaymentTextServer(raw, 'ocr');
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

test('getAllData는 sheetUrl을 반환하고 id가 빈 수기 행에도 ID를 자동 부여한다', () => {
  const gas = loadGasRuntime();
  const sheet = gas.SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Transactions');
  sheet.appendRow(['', '2026-12-26', '13:10', 'expense', 9500, '김밥천국', '식비', '신한카드', 'manual', '']);
  const data = gas.getAllData();
  assert.equal(data.sheetUrl, 'https://docs.google.com/spreadsheets/d/mock-sheet-id/edit');
  assert.equal(data.transactions.length, 1);
  assert.ok(data.transactions[0].id.startsWith('tx_sheet_'));
  assert.equal(data.transactions[0].merchant, '김밥천국');
});

test('importTxs는 여러 내역을 일괄 저장하고 중복을 건너뛴다', () => {
  const gas = loadGasRuntime([['우리동네반찬', '식비', '2026-12-20 10:00']]);
  const res1 = gas.importTxs([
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
  const saved = gas.saveRecurringItem({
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

  const addedFeb = gas.applyRecurringForMonth(2026, 2, true);
  assert.equal(addedFeb, 1);
  // 같은 달 중복 실행 시 0건
  assert.equal(gas.applyRecurringForMonth(2026, 2, true), 0);

  const data = gas.getAllData(true);
  const rentTx = data.transactions.find(t => t.merchant === '월세');
  assert.equal(rentTx.date, '2026-02-28');
  assert.equal(rentTx.memo, '매달 말일 이체');

  assert.equal(gas.deleteRecurringItem('rec_rent'), true);
  assert.equal(gas.getRecurringList().length, 0);
});
