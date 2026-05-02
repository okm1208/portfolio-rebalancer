/**
 * 자산 리밸런싱 시트 - Apps Script
 *
 * 설치 (한 번만):
 *   1. 빈 구글 시트의 [확장 프로그램 → Apps Script] 클릭
 *   2. 기본 코드 다 지우고 이 파일 전체를 붙여넣기
 *   3. 💾 저장 (Ctrl+S 또는 Cmd+S)
 *   4. 상단 함수 드롭다운에서 `initSheet` 선택 → ▶ 실행
 *   5. 권한 요청 → "고급" → "안전하지 않음(이동)" → 허용 (본인 시트라 안전)
 *   6. 시트 탭으로 돌아오면 모든 탭/수식 자동 셋업 완료
 *   7. `자산` 탭의 (예시) 행들을 본인 자산으로 수정/추가
 *
 * 일상 사용:
 *   - 매수/매도 시 `자산` 탭의 수량/단가만 수정
 *   - `대시보드` 탭에서 차이금액·매수/매도 액션 확인
 *   - 환율·시세는 자동 갱신 (~15-20분 지연)
 */

// === KRX 금시장 종목코드 ===
const ISUCD_GOLD_1KG = 'KRD040200001'; // 금 99.99_1Kg (디폴트)
const ISUCD_GOLD_1G  = 'KRD040200002'; // 금 99.99_1g

const CACHE_TTL_SEC = 60 * 30; // KRX 호출 30분 캐시

// =============================================================
// 1. 시트 초기 셋업
// =============================================================

/**
 * 시트 전체를 자동 셋업. 한 번만 실행.
 */
function initSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  setupSettings_(ss);
  setupAssets_(ss);
  setupDashboard_(ss);
  setupSnapshot_(ss);
  cleanupDefaultSheet_(ss);
  ensureDailySnapshotTrigger_();

  // 대시보드를 첫 탭으로
  const dash = ss.getSheetByName('대시보드');
  ss.setActiveSheet(dash);
  ss.moveActiveSheet(1);

  ss.toast('셋업 완료. 매일 새벽 1시 자동 스냅샷 등록됨.', '🎉 완료', 7);
}

/**
 * 매일 자동 실행되는 saveSnapshot 트리거를 등록 (이미 있으면 스킵)
 * 한국시간 새벽 1시 (이때 미국장 마감 후 GOOGLEFINANCE 가격이 가장 안정)
 */
function ensureDailySnapshotTrigger_() {
  const triggers = ScriptApp.getProjectTriggers();
  for (const t of triggers) {
    if (t.getHandlerFunction() === 'saveSnapshot') return; // 이미 등록됨
  }
  ScriptApp.newTrigger('saveSnapshot')
    .timeBased()
    .everyDays(1)
    .atHour(1)
    .create();
}

function setupSettings_(ss) {
  const sh = getOrCreateSheet_(ss, '설정');
  sh.clear();
  sh.getRange('A1').setValue('USD/KRW (현재환율)').setFontWeight('bold');
  sh.getRange('B1').setFormula('=GOOGLEFINANCE("CURRENCY:USDKRW")').setNumberFormat('#,##0.00');
  sh.getRange('A3').setValue('목표비중 (%)').setFontWeight('bold');
  sh.getRange(4, 1, 5, 2).setValues([
    ['주식', 60],
    ['채권', 15],
    ['금', 5],
    ['현금', 20],
    ['부동산', 0],
  ]);
  sh.getRange('A9').setValue('합계').setFontWeight('bold');
  sh.getRange('B9').setFormula('=SUM(B4:B8)');
  sh.setColumnWidth(1, 200);
  sh.setColumnWidth(2, 120);
}

function setupAssets_(ss) {
  const sh = getOrCreateSheet_(ss, '자산');
  sh.clear();

  const headers = ['자산군', '이름', '코드', '수량', '통화', '단가(수동)', '현재가', '평가(원본)', '평가(KRW)', '비중%'];
  sh.getRange(1, 1, 1, headers.length)
    .setValues([headers])
    .setFontWeight('bold')
    .setBackground('#f0f0f0');

  // 예시 데이터 (자산 입력 패턴 보여주기 — 본인 자산으로 수정/삭제)
  const exampleRows = [
    // === 주식 (한국 ETF) ===
    ['주식',   'TIGER 미국S&P 500 (예시)',   'KRX:360750',    100,  'KRW', ''],
    ['주식',   'TIGER 200 (예시)',           'KRX:102110',    50,   'KRW', ''],
    // === 주식 (한국 개별) ===
    ['주식',   '삼성전자 (예시)',            'KRX:005930',    20,   'KRW', ''],
    // === 주식 (미국) ===
    ['주식',   'Apple (예시)',               'NASDAQ:AAPL',   10,   'USD', ''],
    ['주식',   'VOO (예시)',                 'NYSEARCA:VOO',  20,   'USD', ''],
    // === 채권 (직접 입력) ===
    ['채권',   '국고채 (예시)',              '',              1,    'KRW', 10000000],
    ['채권',   '미국 국채 (예시)',           '',              1,    'USD', 5000],
    // === 금 ===
    ['금',     'ACE KRX 금현물 (예시)',      'KRX:411060',    100,  'KRW', ''],
    // 1kg 금현물 종목은 보유 시작하면 행 추가:
    // ['금',  'KRX 금시장 1kg',            'KRX_GOLD',      1000, 'KRW', ''],
    // === 현금 ===
    ['현금',   '원화 예치 (예시)',           '',              1,    'KRW', 5000000],
    ['현금',   '달러 예치 (예시)',           '',              1,    'USD', 1000],
    // === 부동산 ===
    ['부동산', '자가 (예시)',                '',              1,    'KRW', 500000000],
  ];
  exampleRows.forEach((row, i) => {
    const r = i + 2;
    sh.getRange(r, 1, 1, 6).setValues([row]);
    // G열: 자동조회 실패 + 수동단가 없음 → "조회실패" 표시
    sh.getRange(r, 7).setFormula(
      `=IF(C${r}="", F${r}, ` +
      `IF(C${r}="KRX_GOLD", IFERROR(KRXGOLD(), "조회실패"), ` +
      `IFERROR(GOOGLEFINANCE(C${r}), IF(F${r}="", "조회실패", F${r}))))`
    );
    // H~J: G가 "조회실패"(텍스트)일 때 #VALUE! 방지 위해 IFERROR로 감쌈 (실패 시 0 처리 → 합계 영향 없음)
    sh.getRange(r, 8).setFormula(`=IF(A${r}="", "", IFERROR(D${r}*G${r}, 0))`);
    sh.getRange(r, 9).setFormula(
      `=IF(A${r}="", "", IFERROR(IF(E${r}="USD", H${r}*설정!$B$1, H${r}), 0))`
    );
    sh.getRange(r, 10).setFormula(`=IF(A${r}="", "", IFERROR(I${r}/SUM($I$2:$I$200), 0))`);
  });

  // 빈 행에도 G~J 수식 미리 채움 — 사용자가 새 자산 추가 시 자동 적용
  const lastDataRow = exampleRows.length + 1;
  const fillUntilRow = 200;
  if (fillUntilRow > lastDataRow) {
    const fG = [], fH = [], fI = [], fJ = [];
    for (let r = lastDataRow + 1; r <= fillUntilRow; r++) {
      fG.push([
        `=IF(C${r}="", F${r}, ` +
        `IF(C${r}="KRX_GOLD", IFERROR(KRXGOLD(), "조회실패"), ` +
        `IFERROR(GOOGLEFINANCE(C${r}), IF(F${r}="", "조회실패", F${r}))))`,
      ]);
      fH.push([`=IF(A${r}="", "", IFERROR(D${r}*G${r}, 0))`]);
      fI.push([`=IF(A${r}="", "", IFERROR(IF(E${r}="USD", H${r}*설정!$B$1, H${r}), 0))`]);
      fJ.push([`=IF(A${r}="", "", IFERROR(I${r}/SUM($I$2:$I$200), 0))`]);
    }
    const start = lastDataRow + 1;
    sh.getRange(start, 7, fG.length, 1).setFormulas(fG);
    sh.getRange(start, 8, fH.length, 1).setFormulas(fH);
    sh.getRange(start, 9, fI.length, 1).setFormulas(fI);
    sh.getRange(start, 10, fJ.length, 1).setFormulas(fJ);
  }

  sh.getRange('G:I').setNumberFormat('#,##0');
  sh.getRange('J:J').setNumberFormat('0.0%');
  sh.setColumnWidth(2, 230);
  sh.setColumnWidth(3, 130);
  sh.setFrozenRows(1);

  // 자산군 드롭다운 (A열 2~500행)
  const groupValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(['주식', '채권', '금', '현금', '부동산'], true)
    .setAllowInvalid(false)
    .setHelpText('주식 / 채권 / 금 / 현금 / 부동산 중 선택')
    .build();
  sh.getRange('A2:A500').setDataValidation(groupValidation);

  // 통화 드롭다운 (E열 2~500행)
  const currencyValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(['KRW', 'USD'], true)
    .setAllowInvalid(false)
    .setHelpText('KRW 또는 USD')
    .build();
  sh.getRange('E2:E500').setDataValidation(currencyValidation);

  // 조건부 서식: G열이 "조회실패"이면 행 전체 빨간 배경 + 빨간 글씨
  const errorRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$G2="조회실패"')
    .setBackground('#fce5e5')
    .setFontColor('#cc0000')
    .setBold(true)
    .setRanges([sh.getRange('A2:J500')])
    .build();
  // 평가금액(I)이 0이고 자산군이 채워진 행 (수량 0 또는 입력 누락)
  const zeroValueRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($A2<>"", $I2=0, $G2<>"조회실패")')
    .setBackground('#ffe0b2')
    .setRanges([sh.getRange('A2:J500')])
    .build();
  // 자산군별 옅은 배경색 (시각적 분리)
  const groupColors = [
    ['주식',   '#e3f2fd'], // 옅은 파랑
    ['채권',   '#f3e5f5'], // 옅은 라일락
    ['금',     '#fff9c4'], // 옅은 노랑
    ['현금',   '#e8f5e9'], // 옅은 민트
    ['부동산', '#efebe9'], // 옅은 베이지
  ];
  const groupRules = groupColors.map(([name, color]) =>
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(`=$A2="${name}"`)
      .setBackground(color)
      .setRanges([sh.getRange('A2:J500')])
      .build()
  );
  // 우선순위: errorRule(빨강) > zeroValueRule(주황) > 자산군 색상
  sh.setConditionalFormatRules([errorRule, zeroValueRule, ...groupRules]);
}

/**
 * 자산 탭의 조건부 서식 + G~J 수식 + 드롭다운을 다시 적용
 * 사용자 입력 데이터(A~F)는 보존됨.
 *
 * 사용 시나리오:
 *   - 이전 버전으로 셋업해서 자산군 색상이 안 보임
 *   - 새 자산 행 추가했는데 G~J 수식이나 색상이 안 적용됨
 *   - 코드 업그레이드 후 새 서식 규칙 반영하고 싶음
 *
 * 실행: Apps Script 에디터 → 함수 드롭다운 `refreshAssetFormatting` → ▶ 실행
 */
function refreshAssetFormatting() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('자산');
  if (!sh) {
    ss.toast('자산 탭이 없습니다. 먼저 initSheet() 실행하세요.', '⚠️ 실패', 5);
    return;
  }

  // 1) 2~200행 G~J 수식 일괄 적용 (A~F는 사용자 데이터라 안 건드림)
  const fromRow = 2, toRow = 200;
  const fG = [], fH = [], fI = [], fJ = [];
  for (let r = fromRow; r <= toRow; r++) {
    fG.push([
      `=IF(C${r}="", F${r}, ` +
      `IF(C${r}="KRX_GOLD", IFERROR(KRXGOLD(), "조회실패"), ` +
      `IFERROR(GOOGLEFINANCE(C${r}), IF(F${r}="", "조회실패", F${r}))))`,
    ]);
    fH.push([`=IF(A${r}="", "", IFERROR(D${r}*G${r}, 0))`]);
    fI.push([`=IF(A${r}="", "", IFERROR(IF(E${r}="USD", H${r}*설정!$B$1, H${r}), 0))`]);
    fJ.push([`=IF(A${r}="", "", IFERROR(I${r}/SUM($I$2:$I$200), 0))`]);
  }
  sh.getRange(fromRow, 7, fG.length, 1).setFormulas(fG);
  sh.getRange(fromRow, 8, fH.length, 1).setFormulas(fH);
  sh.getRange(fromRow, 9, fI.length, 1).setFormulas(fI);
  sh.getRange(fromRow, 10, fJ.length, 1).setFormulas(fJ);

  // 2) 드롭다운 재등록
  sh.getRange('A2:A500').setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(['주식', '채권', '금', '현금', '부동산'], true)
      .setAllowInvalid(false).build()
  );
  sh.getRange('E2:E500').setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(['KRW', 'USD'], true)
      .setAllowInvalid(false).build()
  );

  // 3) 조건부 서식 재등록 (자산군 색상 포함)
  const errorRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$G2="조회실패"')
    .setBackground('#fce5e5').setFontColor('#cc0000').setBold(true)
    .setRanges([sh.getRange('A2:J500')]).build();
  const zeroValueRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($A2<>"", $I2=0, $G2<>"조회실패")')
    .setBackground('#ffe0b2')
    .setRanges([sh.getRange('A2:J500')]).build();
  const groupColors = [
    ['주식',   '#e3f2fd'],
    ['채권',   '#f3e5f5'],
    ['금',     '#fff9c4'],
    ['현금',   '#e8f5e9'],
    ['부동산', '#efebe9'],
  ];
  const groupRules = groupColors.map(([name, color]) =>
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(`=$A2="${name}"`)
      .setBackground(color)
      .setRanges([sh.getRange('A2:J500')])
      .build()
  );
  sh.setConditionalFormatRules([errorRule, zeroValueRule, ...groupRules]);

  // 숫자 형식
  sh.getRange('G:I').setNumberFormat('#,##0');
  sh.getRange('J:J').setNumberFormat('0.0%');

  ss.toast('자산 탭 서식·수식 갱신 완료. 자산군별 색상이 적용됩니다.', '✅ 갱신 완료', 5);
}

function setupDashboard_(ss) {
  const sh = getOrCreateSheet_(ss, '대시보드');
  sh.clear();
  // 기존 조건부 서식 제거 (이전 버전 잔재 방지)
  sh.setConditionalFormatRules([]);

  // === 상단: 환율 + 총자산 강조 ===
  sh.getRange('A1').setValue('현재 환율 (USD/KRW)').setFontWeight('bold');
  sh.getRange('B1').setFormula('=설정!B1').setNumberFormat('#,##0.00');

  sh.getRange('A2').setValue('총자산 (KRW)').setFontWeight('bold').setFontSize(12);
  sh.getRange('B2')
    .setFormula('=SUM(자산!I:I)')
    .setNumberFormat('#,##0" 원"')
    .setFontWeight('bold')
    .setFontSize(14)
    .setFontColor('#0f5132')
    .setBackground('#d1e7dd');

  sh.getRange('A3').setValue('총자산 (USD 환산)').setFontWeight('bold');
  sh.getRange('B3')
    .setFormula('=IFERROR(B2/B1, 0)')
    .setNumberFormat('"$"#,##0')
    .setFontColor('#555555');

  // === 자산군별 합계 표 (헤더 5행, 데이터 6~10, 합계 11) ===
  const dashHeaders = ['자산군', '종목 수', '평가금액(KRW)', '현재%', '목표%', '차이금액(KRW)', '액션'];
  sh.getRange(5, 1, 1, dashHeaders.length)
    .setValues([dashHeaders])
    .setFontWeight('bold')
    .setBackground('#f0f0f0');

  const groups = ['주식', '채권', '금', '현금', '부동산'];
  groups.forEach((name, i) => {
    const r = i + 6; // 6~10
    const targetRow = i + 4; // 설정 탭의 해당 행
    sh.getRange(r, 1).setValue(name);
    sh.getRange(r, 2).setFormula(`=COUNTIFS(자산!A:A, A${r}, 자산!I:I, ">0")`);
    sh.getRange(r, 3).setFormula(`=SUMIFS(자산!I:I, 자산!A:A, A${r})`);
    sh.getRange(r, 4).setFormula(`=IFERROR(C${r}/$B$2, 0)`);
    sh.getRange(r, 5).setFormula(`=설정!B${targetRow}/100`);
    sh.getRange(r, 6).setFormula(`=(E${r}-D${r})*$B$2`);
    sh.getRange(r, 7).setFormula(
      `=IF(F${r}>500000, "🟢 매수 "&TEXT(F${r},"#,##0")&"원", ` +
      `IF(F${r}<-500000, "🔴 매도 "&TEXT(-F${r},"#,##0")&"원", "─ 유지"))`
    );
  });

  // 합계 행 (11행)
  sh.getRange('A11').setValue('합계').setFontWeight('bold');
  sh.getRange('B11').setFormula('=SUM(B6:B10)').setFontWeight('bold');
  sh.getRange('C11').setFormula('=SUM(C6:C10)').setFontWeight('bold');
  sh.getRange('D11').setFormula('=IFERROR(C11/$B$2, 0)').setFontWeight('bold');
  sh.getRange('E11').setFormula('=SUM(E6:E10)').setFontWeight('bold');
  sh.getRange('A11:G11').setBackground('#e3f2fd');

  // 형식
  sh.getRange('B6:B11').setNumberFormat('0"개"');
  sh.getRange('C:C').setNumberFormat('#,##0');
  sh.getRange('D:E').setNumberFormat('0.0%');
  sh.getRange('F:F').setNumberFormat('+#,##0;-#,##0;0');

  // 컬럼 너비
  sh.setColumnWidth(1, 100);
  sh.setColumnWidth(2, 80);
  sh.setColumnWidth(3, 170);
  sh.setColumnWidth(4, 80);
  sh.setColumnWidth(5, 80);
  sh.setColumnWidth(6, 170);
  sh.setColumnWidth(7, 240);

  sh.setFrozenRows(5);
}

/**
 * 대시보드 탭만 새로 그림 (자산 탭 데이터는 보존)
 * 대시보드 구조 변경(컬럼 추가 등) 후 사용
 */
function refreshDashboard() {
  setupDashboard_(SpreadsheetApp.getActiveSpreadsheet());
  SpreadsheetApp.getActiveSpreadsheet().toast('대시보드 갱신 완료', '✅', 5);
}

function setupSnapshot_(ss) {
  const sh = getOrCreateSheet_(ss, '스냅샷');
  if (sh.getLastRow() === 0) {
    sh.appendRow(['날짜', '총자산(KRW)', '주식', '채권', '금', '현금', '부동산', 'USD/KRW']);
    sh.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#f0f0f0');
    sh.setFrozenRows(1);
  }
}

function cleanupDefaultSheet_(ss) {
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('시트1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

// =============================================================
// 2. KRX 금시장 시세 (시트 셀에서 =KRXGOLD() 호출)
// =============================================================

/**
 * KRX 금시장 시세 (원/g)
 *   =KRXGOLD()       → 1kg 종목 (디폴트, 사용자가 매매하는 종목)
 *   =KRXGOLD("1g")   → 1g 종목
 *
 * 두 종목 모두 g당 가격으로 표시되며, 시세는 거의 같음 (체결가 미세 차이).
 */
function KRXGOLD(unit) {
  const u = (unit || '1kg').toString().toLowerCase();
  const isuCd = u === '1g' ? ISUCD_GOLD_1G : ISUCD_GOLD_1KG;
  const cacheKey = 'krx_gold_' + isuCd;

  const cache = CacheService.getScriptCache();
  const cached = cache.get(cacheKey);
  if (cached) return Number(cached);

  const sources = [
    () => fetchFromKRX_(isuCd),
    () => fetchFromKoreaGoldX_(),
    () => fetchFromNaver_(),
  ];
  let lastError;
  for (const fn of sources) {
    try {
      const price = fn();
      if (price && price > 0) {
        cache.put(cacheKey, String(price), CACHE_TTL_SEC);
        return price;
      }
    } catch (e) {
      lastError = e;
    }
  }
  throw new Error('KRX 금 시세 조회 실패: ' + (lastError && lastError.message));
}

function fetchFromKRX_(isuCd) {
  const today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd');
  const twoWeeksAgo = Utilities.formatDate(
    new Date(Date.now() - 14 * 24 * 60 * 60 * 1000),
    'Asia/Seoul',
    'yyyyMMdd'
  );

  const response = UrlFetchApp.fetch(
    'http://data.krx.co.kr/comm/bldAttendant/getJsonData.cmd',
    {
      method: 'post',
      payload: {
        bld: 'dbms/MDC/STAT/standard/MDCSTAT05201',
        isuCd: isuCd,
        strtDd: twoWeeksAgo,
        endDd: today,
        money: '1',
        csvxls_isNo: 'false',
      },
      headers: {
        Referer: 'http://data.krx.co.kr/contents/MDC/MDI/mdiLoader/index.cmd?menuId=MDC0307',
        'User-Agent': 'Mozilla/5.0',
      },
      muteHttpExceptions: true,
    }
  );

  const data = JSON.parse(response.getContentText());
  const rows = data.OutBlock_1 || data.output || [];
  if (rows.length === 0) throw new Error('KRX no data');

  const latest = rows[0];
  const closeStr = latest.TDD_CLSPRC || latest.tdd_clsprc || latest.CLSPRC;
  if (!closeStr) throw new Error('KRX no close field');

  return parseFloat(String(closeStr).replace(/,/g, ''));
}

function fetchFromKoreaGoldX_() {
  const response = UrlFetchApp.fetch('https://www.koreagoldx.co.kr', {
    headers: { 'User-Agent': 'Mozilla/5.0' },
    muteHttpExceptions: true,
  });
  const html = response.getContentText('UTF-8');
  const m = html.match(/(?:1\s*g|1그램)[\s\S]{0,200}?([\d]{2,3}(?:,\d{3})+)/);
  if (m) return parseInt(m[1].replace(/,/g, ''), 10);
  throw new Error('koreagoldx parse failed');
}

function fetchFromNaver_() {
  const response = UrlFetchApp.fetch(
    'https://finance.naver.com/marketindex/?tabSel=gold',
    { headers: { 'User-Agent': 'Mozilla/5.0' }, muteHttpExceptions: true }
  );
  const html = response.getContentText('EUC-KR');
  const m = html.match(/국내[\s\S]*?<span[^>]*class="value"[^>]*>([\d,\.]+)<\/span>/);
  if (m) return parseFloat(m[1].replace(/,/g, ''));
  throw new Error('naver gold parse failed');
}

// =============================================================
// 3. (옵션) 매일 스냅샷 자동 저장
// =============================================================

/**
 * 매일 새벽 1시 자동 실행 → `스냅샷` 탭에 자산군별 잔액 한 줄 추가
 * (initSheet 실행 시 트리거 자동 등록)
 */
function saveSnapshot() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheetByName('대시보드');
  const snap = ss.getSheetByName('스냅샷');
  if (!dash || !snap) return;

  const date = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  const usdkrw = dash.getRange('B1').getValue();
  const total = dash.getRange('B2').getValue();
  const byAsset = dash.getRange('C6:C10').getValues().map((r) => r[0]); // 자산군별 평가금액

  snap.appendRow([date, total, ...byAsset, usdkrw]);
}

/**
 * 연간/반기 포트폴리오 리밸런싱 일정을 구글 캘린더에 자동 등록
 *
 * 사용법:
 *   - scheduleRebalanceReminder()         → 연 1회 (매년 1월 첫째주 토요일)
 *   - scheduleRebalanceReminder("semi")    → 반기 (1월·7월 첫째주 토요일)
 *   - scheduleRebalanceReminder("quarter") → 분기 (1·4·7·10월 첫째주 토요일)
 *
 * 첫 실행 시 캘린더 접근 권한 요청 — 허용 필요.
 *
 * @param {string} mode - "annual" (기본) | "semi" | "quarter"
 */
function scheduleRebalanceReminder(mode) {
  const m = (mode || 'annual').toLowerCase();
  const calendar = CalendarApp.getDefaultCalendar();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetUrl = ss.getUrl();

  const months = m === 'quarter' ? [0, 3, 6, 9] : m === 'semi' ? [0, 6] : [0];
  const labelMap = { annual: '연간', semi: '반기', quarter: '분기' };
  const label = labelMap[m] || '연간';

  const description =
    `포트폴리오 ${label} 리밸런싱 점검\n\n` +
    `1. 시트 열기: ${sheetUrl}\n` +
    `2. [대시보드] 탭에서 자산군별 차이금액·매수/매도 액션 확인\n` +
    `3. 목표 비중 대비 ±5%p 이상 벗어난 자산군 매수/매도 실행\n` +
    `4. 거래 후 [자산] 탭에 수량 반영\n\n` +
    `※ ±5%p 미만 차이는 거래비용·세금 고려해서 다음 회차로 미루기\n` +
    `※ 환율 급변 시기엔 환전 분할 실행 권장`;

  const now = new Date();
  const baseYear = now.getFullYear();
  const createdEvents = [];

  for (const month of months) {
    let firstSat = firstSaturdayOf_(baseYear, month);
    if (firstSat <= now) firstSat = firstSaturdayOf_(baseYear + 1, month);
    firstSat.setHours(10, 0, 0, 0);
    const end = new Date(firstSat);
    end.setHours(11, 0, 0, 0);

    const event = calendar.createEventSeries(
      `📊 포트폴리오 ${label} 리밸런싱`,
      firstSat,
      end,
      CalendarApp.newRecurrence().addYearlyRule(),
      { description: description }
    );
    createdEvents.push(`${firstSat.getMonth() + 1}/${firstSat.getDate()}`);
  }

  ss.toast(
    `매년 ${createdEvents.join(', ')} 10시에 캘린더 알림 등록 완료 (${createdEvents.length}건)`,
    '📅 등록 완료',
    8
  );
}

function firstSaturdayOf_(year, month) {
  const d = new Date(year, month, 1);
  const offset = (6 - d.getDay() + 7) % 7;
  d.setDate(1 + offset);
  return d;
}

/**
 * 스냅샷 정리 — 12개월 이상 된 데이터를 월별 1행(월말 기준)으로 압축
 * 압축 전 원본은 `스냅샷_백업` 탭에 자동 백업 (안전망)
 *
 * 사용법:
 *   1. Apps Script 에디터에서 함수 `compactSnapshots` 선택 → ▶ 실행
 *   2. 또는 인자 변경: compactSnapshots(6) → 6개월 이상 된 것만 월별로 압축
 *
 * @param {number} monthsToKeepDaily - 일별로 유지할 최근 개월 수 (기본 12)
 */
function compactSnapshots(monthsToKeepDaily) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const snap = ss.getSheetByName('스냅샷');
  if (!snap || snap.getLastRow() < 2) {
    ss.toast('스냅샷에 데이터가 없습니다.', '정리 스킵', 3);
    return;
  }

  const months = monthsToKeepDaily || 12;
  const cutoff = new Date();
  cutoff.setMonth(cutoff.getMonth() - months);
  cutoff.setHours(0, 0, 0, 0);

  const lastCol = snap.getLastColumn();
  const lastRow = snap.getLastRow();

  // === 1. 백업 ===
  const backup = getOrCreateSheet_(ss, '스냅샷_백업');
  backup.clear();
  const fullData = snap.getRange(1, 1, lastRow, lastCol).getValues();
  backup.getRange(1, 1, fullData.length, fullData[0].length).setValues(fullData);
  backup.getRange(1, 1, 1, lastCol).setFontWeight('bold').setBackground('#f0f0f0');
  backup.setFrozenRows(1);

  // === 2. 분류 (cutoff 이전 = 압축 대상, 이후 = 일별 유지) ===
  const dataRows = fullData.slice(1); // 헤더 제외
  const oldRows = [];
  const recentRows = [];
  for (const row of dataRows) {
    const d = row[0] instanceof Date ? row[0] : new Date(row[0]);
    if (isNaN(d.getTime())) continue;
    if (d < cutoff) oldRows.push(row);
    else recentRows.push(row);
  }

  // === 3. oldRows를 (연-월) 기준 그룹화, 각 월의 마지막 날짜 행만 남김 ===
  const monthlyMap = {};
  for (const row of oldRows) {
    const d = row[0] instanceof Date ? row[0] : new Date(row[0]);
    const key = d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
    const cur = monthlyMap[key];
    const curDate = cur ? (cur[0] instanceof Date ? cur[0] : new Date(cur[0])) : null;
    if (!cur || d > curDate) monthlyMap[key] = row;
  }
  const monthlyRows = Object.keys(monthlyMap).sort().map((k) => monthlyMap[k]);

  // === 4. 시트 재작성 ===
  const newData = [...monthlyRows, ...recentRows];
  snap.getRange(2, 1, snap.getMaxRows() - 1, lastCol).clearContent();
  if (newData.length > 0) {
    snap.getRange(2, 1, newData.length, newData[0].length).setValues(newData);
  }

  const before = dataRows.length;
  const after = newData.length;
  ss.toast(
    `${before}행 → ${after}행 (월별 압축 ${monthlyRows.length} + 최근 일별 ${recentRows.length}). 원본은 [스냅샷_백업] 탭.`,
    '✅ 정리 완료',
    10
  );
}

// =============================================================
// 4. (디버깅용) 금 시세 함수 동작 확인
// =============================================================

/**
 * Apps Script 에디터에서 직접 실행 → 보기 → 로그
 * 어느 소스가 가격을 가져오는지 확인 가능
 */
function testKRXGold() {
  try { Logger.log('KRX 1kg:    ' + fetchFromKRX_(ISUCD_GOLD_1KG)); }
  catch (e) { Logger.log('KRX 1kg failed: ' + e.message); }
  try { Logger.log('KRX 1g:     ' + fetchFromKRX_(ISUCD_GOLD_1G)); }
  catch (e) { Logger.log('KRX 1g failed: ' + e.message); }
  try { Logger.log('KoreaGoldX: ' + fetchFromKoreaGoldX_()); }
  catch (e) { Logger.log('KoreaGoldX failed: ' + e.message); }
  try { Logger.log('Naver:      ' + fetchFromNaver_()); }
  catch (e) { Logger.log('Naver failed: ' + e.message); }
  Logger.log('KRXGOLD():    ' + KRXGOLD());
  Logger.log('KRXGOLD(1g):  ' + KRXGOLD('1g'));
}
