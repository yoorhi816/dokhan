// ============================================================
//  Code.gs 전체 — 컬럼 구조 수정본
//  실제 시트: A=연도 B=월 C=순번 D=표지 E=책제목 F=저자
//             G=분야 H=평점 I=읽은사람 J=책정보URL
//             K=한줄감상평 L=가장마음에남는문장
// ============================================================

const YES24_API_BASE = 'https://apis.yes24.com/v1';
function getYes24ApiKey() { return PropertiesService.getScriptProperties().getProperty('YES24_API_KEY') || ''; }

/** 대시보드용 YES24 도서 검색 */
function searchYes24Books(query) {
  const keyword = String(query || '').trim();
  if (keyword.length < 2) return { ok:false, error:'두 글자 이상 입력해주세요.', items:[] };
  const apiKey = getYes24ApiKey();
  if (!apiKey) return { ok:false, error:'YES24_API_KEY가 설정되지 않았습니다.', items:[] };
  try {
    const apiUrl = YES24_API_BASE + '/goods/itemList?query=' + encodeURIComponent(keyword) + '&category=BOOK&sort=RELATION&page=1&pageSize=8&detail=N';
    const res = UrlFetchApp.fetch(apiUrl, { method:'get', headers:{'X-Api-Key':apiKey}, muteHttpExceptions:true });
    const status = res.getResponseCode();
    const body = res.getContentText('UTF-8');
    const json = JSON.parse(body || '{}');
    if (status !== 200 || !json.success || !json.data) {
      return { ok:false, error:(json && json.message) || ('YES24 검색 오류 (' + status + ')'), items:[] };
    }
    const items = (json.data.items || []).slice(0,8).map(function(book) {
      return {
        itemId: String(book.itemId || ''),
        title: book.title || '',
        author: cleanAuthor(book.author || ''),
        publisher: book.publisher || '',
        cover: book.cover || '',
        url: book.link || ('https://www.yes24.com/product/goods/' + book.itemId)
      };
    });
    return { ok:true, items:items, total:Number(json.data.totalCount || items.length) };
  } catch (e) {
    Logger.log('searchYes24Books 오류: ' + e.message);
    return { ok:false, error:'YES24 검색 중 오류가 발생했습니다.', items:[] };
  }
}


const COL = {
  YEAR   : 1,   // A
  MONTH  : 2,   // B
  NUM    : 3,   // C 순번
  COVER  : 4,   // D 표지
  TITLE  : 5,   // E 책제목
  AUTHOR : 6,   // F 저자
  GENRE  : 7,   // G 분야
  RATING : 8,   // H 평점
  USER   : 9,   // I 읽은사람
  URL    : 10,  // J 책정보URL
  MEMO   : 11,  // K 한줄감상평
  QUOTE  : 12,  // L 가장마음에남는문장
};

// ── 메뉴 ──
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📚 독서일지')
    .addItem('선택 행 책 정보 가져오기', 'fillSelectedRows')
    .addSeparator()
    .addItem('대시보드 열기', 'openDashboard')
    .addSeparator()
    .addItem('API 키 확인', 'checkApiKey')
    .addItem('데이터 진단', 'debugData')
    .addItem('직원 사진 진단', 'debugStaffPhoto')
    .addItem('읽고싶은책 매칭 진단', 'debugWishToRead')
    .addItem('로그인 계정 매칭 진단', 'debugCurrentUser')
    .addSeparator()
    .addItem('중복 읽고싶은책 일괄 정리', 'cleanupDuplicateWishRows')
    .addToUi();
}

// ── 웹앱 진입점 ──
function doGet(e) {
  const params = (e && e.parameter) || {};
  const callback = String(params.callback || '');
  const safeCallback = /^[A-Za-z_$][0-9A-Za-z_$\.]*$/.test(callback) ? callback : '';

  // GitHub Pages 등 정적 호스팅에서도 동일한 스프레드시트/YES24 데이터를 사용하도록 JSONP 제공
  if (safeCallback && params.action === 'books') {
    const cache = CacheService.getScriptCache();
    let payload = cache.get('publicBookDataV1');
    if (!payload) {
      payload = JSON.stringify({ ok:true, items:getBookData() });
      cache.put('publicBookDataV1', payload, 300);
    }
    return ContentService
      .createTextOutput(safeCallback + '(' + payload + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  if (safeCallback && params.action === 'yes24') {
    return ContentService
      .createTextOutput(safeCallback + '(' + JSON.stringify(searchYes24Books(params.query || '')) + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  return HtmlService
    .createHtmlOutputFromFile('index')
    .setTitle('📚 독서 대시보드')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function openDashboard() {
  const url  = ScriptApp.getService().getUrl();
  const html = HtmlService.createHtmlOutput(
    `<script>window.open('${url}');google.script.host.close();</script>`
  );
  SpreadsheetApp.getUi().showModalDialog(html, '대시보드 열기...');
}

// ============================================================
//  핵심 수정: getBookData
//  - 헤더 행(1행) 스킵
//  - title이 숫자(순번)인 행 제외
//  - 실제 책 제목(E열) 기준으로 파싱
// ============================================================
// ============================================================
//  직원정보 시트 컬럼 구조
//  A=순번  B=스마트칩  C=이름  D=소속  E=직급  F=캠퍼스  G=역할  H=사진
// ============================================================
const STAFF_COL = {
  NAME : 3,  // C
  DEPT : 4,  // D
  RANK : 5,  // E
  CAMPUS: 6, // F
  ROLE : 7,  // G
  PHOTO: 8,  // H
  EMAIL: 9,  // I (새로 추가: hong@hanyang.ac.kr 형태로 입력)
};

// 직원정보 시트 전체를 "이름 → {dept, rank}" 맵으로 한 번에 로드 (조회 성능용)
function loadStaffMap() {
  const map = {};
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const staffSheet = ss.getSheetByName(STAFF_SHEET_NAME);
    if (!staffSheet) return map;
    const data = staffSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const name = String(data[i][STAFF_COL.NAME - 1] || '').trim();
      if (!name) continue;
      map[name] = {
        dept: String(data[i][STAFF_COL.DEPT - 1] || ''),
        rank: String(data[i][STAFF_COL.RANK - 1] || ''),
      };
    }
  } catch (e) {
    Logger.log('loadStaffMap 오류: ' + e.message);
  }
  return map;
}

function getBookData() {
  const sheet = findSheet();
  if (!sheet) return [];

  const data = sheet.getDataRange().getValues();
  // ★ 추가: 수식 읽기 (=IMAGE("url") 파싱용)
  const formulas  = sheet.getDataRange().getFormulas();

  if (data.length < 2) return [];

  const staffMap = loadStaffMap(); // ★ 부서이동 대응: 항상 최신 직원정보 기준으로 조회
  const result = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const fmlRow  = formulas[i];  // ★ 같은 행의 수식 배열

    // ★ D열(COL.COVER = 4) 수식에서 URL 추출
    const coverFormula = fmlRow ? String(fmlRow[COL.COVER - 1] || '') : '';
    const coverMatch   = coverFormula.match(/=IMAGE\("([^"]+)"/i);
    const coverUrl     = coverMatch ? coverMatch[1] : '';

    const year    = row[COL.YEAR   - 1];
    const month   = row[COL.MONTH  - 1];
    const title   = String(row[COL.TITLE  - 1] || '').trim();
    const author  = String(row[COL.AUTHOR - 1] || '').trim();
    const genre   = String(row[COL.GENRE  - 1] || '').trim();
    const ratingR = String(row[COL.RATING - 1] || '0');
    const userRaw = String(row[COL.USER   - 1] || '');
    const url     = String(row[COL.URL    - 1] || '').trim();
    const memo    = String(row[COL.MEMO   - 1] || '').trim();
    const quote   = String(row[COL.QUOTE  - 1] || '').trim();

    if (!title) continue;
    if (/^\d+$/.test(title)) continue;
    if (title.startsWith('⏳')) continue;
    if (title.startsWith('❌')) continue;
    if (title.startsWith('⚠️')) continue;

    const rating = parseFloat(ratingR.replace(/[^0-9.]/g, '')) || 0;

    // 읽은사람 파싱
    // 케이스 A) 과거 데이터: "홍길동 | 부서 | 직급 | 소속" 형태 그대로 표시
    // 케이스 B) 신규 데이터: "홍길동" 이름만 → 직원정보 시트에서 현재 부서/직급 실시간 조회
    let userName, userDept, userRank;
    if (userRaw.includes('|')) {
      const parts = userRaw.split('|').map(s => s.trim()).filter(Boolean);
      userName = parts[0] || '미입력';
      userDept = parts[1] || '';
      userRank = parts[2] || '';
    } else {
      userName = userRaw.trim() || '미입력';
      const staffInfo = staffMap[userName];
      userDept = staffInfo ? staffInfo.dept : '';
      userRank = staffInfo ? staffInfo.rank : '';
    }

    const keywords = genre
      ? genre.split(/[,\/·\s]+/).map(k => k.trim()).filter(Boolean)
      : [];

    const yrStr = year  ? String(year)  : '';
    const moStr = month ? String(month) : '';

    let status = '읽기 후보';
    if (rating > 0)          status = '완독';
    else if (memo || url)    status = '읽는 중';

    result.push({
      title    : title,
      author   : author,
      cover    : coverUrl,  // ← 수식에서 추출한 URL
      keywords : keywords,
      status   : status,
      startDate: (yrStr && moStr) ? `${yrStr}-${moStr.padStart(2,'0')}` : '',
      endDate  : (yrStr && moStr) ? `${yrStr}-${moStr.padStart(2,'0')}` : '',
      rating   : rating,
      memo     : memo,
      quote    : quote,
      user     : userName,
      dept     : userDept,   // ★ 항상 현재 직원정보 기준 (부서이동 자동 반영)
      rank     : userRank,
      url      : url,
      year     : yrStr,
      month    : moStr,
      rowNum   : i + 1,      // ★ 수정/삭제를 위한 실제 시트 행 번호(1-based)
    });
  }

  return result;
}

// ============================================================
//  onEdit — J열 URL 입력 시 자동 책 정보 가져오기 *Code.gs에서 함수명을 onEdit → onEditInstalled로 변경
// ============================================================


function onEditInstalled(e) {
  try {
    const sheet=e.range.getSheet(), col=e.range.getColumn(), row=e.range.getRow();
    if (sheet.getName() !== '월별 독서일지' || col !== COL.URL || row <= 1) return;
    const url=String(e.range.getValue()||'').trim();
    if (!url || !/yes24\.com/i.test(url)) return;
    if (!getYes24ApiKey()) { sheet.getRange(row,COL.TITLE).setValue('⚠️ YES24 API 키 필요'); e.range.setNote('프로젝트 설정 > 스크립트 속성에 YES24_API_KEY를 등록해주세요.'); return; }
    sheet.getRange(row,COL.TITLE).setValue('⏳ 불러오는 중...'); SpreadsheetApp.flush();
    const lookup=extractIsbn(url);
    if (!lookup) { sheet.getRange(row,COL.TITLE).setValue('❌ YES24 상품번호/ISBN 추출 실패'); return; }
    const info=fetchBookInfo(lookup);
    if (!info) { sheet.getRange(row,COL.TITLE).setValue('❌ YES24 책 정보 없음'); return; }
    applyBookInfo(sheet,row,info); if(info.url) sheet.getRange(row,COL.URL).setValue(info.url);
  } catch(err) { Logger.log('onEdit 오류: '+err.message); }
}

// ============================================================

//  수동 일괄 처리
// ============================================================
function fillSelectedRows() {
  const sheet=SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== '월별 독서일지') { SpreadsheetApp.getUi().alert('월별 독서일지 탭에서 실행해주세요.'); return; }
  if (!getYes24ApiKey()) { SpreadsheetApp.getUi().alert('⚠️ YES24_API_KEY가 없습니다.\n프로젝트 설정 > 스크립트 속성에 등록하세요.'); return; }
  const range=sheet.getActiveRange(); let count=0;
  for(let row=range.getRow(); row<range.getRow()+range.getNumRows(); row++) {
    if(row<=1) continue; const url=String(sheet.getRange(row,COL.URL).getValue()||'').trim();
    if(!/yes24\.com/i.test(url)) continue; const lookup=extractIsbn(url); if(!lookup) continue;
    const info=fetchBookInfo(lookup); if(!info) continue; applyBookInfo(sheet,row,info); if(info.url) sheet.getRange(row,COL.URL).setValue(info.url); count++; Utilities.sleep(250);
  }
  SpreadsheetApp.getUi().alert('✅ '+count+'권 처리 완료');
}

// ============================================================

//  유틸
// ============================================================
function findSheet() { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName('월별 독서일지'); }
function resolveUrl(url) { return url; }
function extractIsbn(url) {
  const value=String(url||'').trim();
  const isbn=value.match(/(?:[?&](?:ISBN|isbn)=|\b)(97[89]\d{10})(?:\b|&|$)/); if(isbn) return isbn[1];
  const item=value.match(/yes24\.com\/product\/goods\/(\d+)/i); return item ? 'ITEMID:'+item[1] : null;
}
function fetchIsbnByItemId(itemId) { return 'ITEMID:'+itemId; }
function fetchBookInfo(lookup) {
  try {
    const apiKey=getYes24ApiKey(); if(!apiKey) throw new Error('YES24_API_KEY가 설정되지 않았습니다.');
    const isItem=String(lookup).indexOf('ITEMID:')===0, searchType=isItem?'ItemId':'ISBN13', query=isItem?String(lookup).replace('ITEMID:',''):String(lookup);
    const apiUrl=YES24_API_BASE+'/goods/itemDetail?searchType='+searchType+'&query='+encodeURIComponent(query)+'&detail=N';
    const res=UrlFetchApp.fetch(apiUrl,{method:'get',headers:{'X-Api-Key':apiKey},muteHttpExceptions:true});
    const status=res.getResponseCode(), body=res.getContentText('UTF-8'), json=JSON.parse(body||'{}');
    if(status!==200||!json.success||!json.data||!json.data.items||!json.data.items[0]) { Logger.log('YES24 오류 '+status+': '+body.slice(0,500)); return null; }
    const book=json.data.items[0];
    return {title:book.title||'',author:cleanAuthor(book.author||''),cover:book.cover||'',genre:book.goodsSortNm||book.goodsType||'',url:book.link||('https://www.yes24.com/product/goods/'+book.itemId)};
  } catch(e) { Logger.log('fetchBookInfo YES24 오류: '+e.message); return null; }
}
function applyBookInfo(sheet,row,info) {
  sheet.getRange(row,COL.TITLE).setValue(info.title); sheet.getRange(row,COL.AUTHOR).setValue(info.author); sheet.getRange(row,COL.GENRE).setValue(info.genre);
  if(info.cover) { sheet.getRange(row,COL.COVER).setFormula('=IMAGE("'+info.cover+'",4,80,55)'); sheet.setRowHeight(row,90); }
  SpreadsheetApp.flush();
}
function cleanAuthor(str) { return String(str||'').replace(/\s{2,}/g,' ').trim(); }
function extractGenre(cat) { return String(cat||'').trim(); }
function checkApiKey() {
  if(!getYes24ApiKey()) { SpreadsheetApp.getUi().alert('⚠️ YES24_API_KEY가 없습니다.\n프로젝트 설정 > 스크립트 속성에 등록하세요.'); return; }
  const info=fetchBookInfo('9788966260959'); SpreadsheetApp.getUi().alert(info?'✅ YES24 API 정상!\n제목: '+info.title+'\n저자: '+info.author:'❌ YES24 API 호출 실패. 키와 실행 로그를 확인해주세요.');
}

// ── 진단 ──
function debugData() {
  const sheet = findSheet();
  const data  = sheet.getDataRange().getValues();
  Logger.log('시트: ' + sheet.getName() + ' / 행수: ' + data.length);
  Logger.log('2행: ' + JSON.stringify(data[1]));
  const books = getBookData();
  Logger.log('파싱된 책 수: ' + books.length);
  Logger.log('첫 번째 책: ' + JSON.stringify(books[0]));
}

// 직원정보 시트 H열(사진)이 어떤 형태로 들어있는지 진단
// 메뉴 > 데이터 진단 실행 후 "실행 기록(보기 > 실행 기록)"에서 결과 확인
// ============================================================
//  읽고싶은책 -> 읽은책 매칭이 왜 안 되는지 진단
//  실행 후 "실행 기록"에서 시트의 실제 행 데이터를 확인합니다.
// ============================================================
function debugWishToRead() {
  const sheet = findSheet();
  const data  = sheet.getDataRange().getValues();

  Logger.log('=== 시트 전체 행 점검 (이름 / 제목 / URL / 평점 / 평점타입) ===');
  for (let i = 1; i < data.length; i++) {
    const title   = String(data[i][COL.TITLE  - 1] || '').trim();
    if (!title) continue;
    const userRaw = String(data[i][COL.USER   - 1] || '');
    const userName= userRaw.split('|')[0].trim();
    const url     = String(data[i][COL.URL    - 1] || '').trim();
    const ratingRaw = data[i][COL.RATING - 1];
    const ratingParsed = parseFloat(String(ratingRaw || '0').replace(/[^0-9.]/g,'')) || 0;

    Logger.log(
      (i+1) + '행 | 이름="' + userName + '" | 제목="' + title + '" | URL="' + url +
      '" | 평점원본=' + JSON.stringify(ratingRaw) + '(타입:' + (typeof ratingRaw) + ') | 평점파싱=' + ratingParsed
    );
  }

  Logger.log('=== 진단 안내 ===');
  Logger.log('1) 같은 책이 두 줄 이상 보이는데 이름이 같다면: 이름 표기가 미묘하게 다른지 확인하세요 (공백, 띠어쓰기 등)');
  Logger.log('2) 읽고싶은책 등록 시점 행의 평점이 0이 아니라 다른 값이면: submitWishlist 쪽 문제');
  Logger.log('3) URL이 두 행에서 다르게 보이면(단축링크 vs 전체링크 등): URL 매칭이 실패하는 원인');
}

// ============================================================
//  기존에 이미 쌓여있는 중복 행 일괄 정리
//  - 같은 사람 + 같은 제목으로 "평점 0인 행"과 "평점 있는 행"이 둘 다 있으면
//    평점 0인 행(읽고싶은책)을 비워서 사라지게 만듭니다.
//  - 메뉴에서 실행하세요. 실행 후 "실행 기록"에서 몇 건 정리됐는지 확인 가능합니다.
// ============================================================
function cleanupDuplicateWishRows() {
  const sheet = findSheet();
  const data  = sheet.getDataRange().getValues();

  function normTitle(t) {
    return String(t || '').replace(/\s+/g,'').toLowerCase();
  }

  // 1) 평점 있는(읽은책) 행들의 "이름|제목" 키 목록 만들기
  const readKeys = new Set();
  for (let i = 1; i < data.length; i++) {
    const title  = String(data[i][COL.TITLE  - 1] || '').trim();
    if (!title) continue;
    const userName = String(data[i][COL.USER - 1] || '').split('|')[0].trim();
    const rating = parseFloat(String(data[i][COL.RATING - 1] || '0').replace(/[^0-9.]/g,'')) || 0;
    if (rating > 0) {
      readKeys.add(userName + '||' + normTitle(title));
    }
  }

  // 2) 평점 0인(읽고싶은책) 행 중에서, 같은 키가 readKeys에 있으면 비우기
  let cleanedCount = 0;
  const cleanedRows = [];
  for (let i = 1; i < data.length; i++) {
    const title  = String(data[i][COL.TITLE  - 1] || '').trim();
    if (!title) continue;
    const userName = String(data[i][COL.USER - 1] || '').split('|')[0].trim();
    const rating = parseFloat(String(data[i][COL.RATING - 1] || '0').replace(/[^0-9.]/g,'')) || 0;
    if (rating > 0) continue; // 읽은책 행은 건드리지 않음

    const key = userName + '||' + normTitle(title);
    if (readKeys.has(key)) {
      const row = i + 1;
      sheet.getRange(row, COL.TITLE).setValue('');
      sheet.getRange(row, COL.USER).setValue('');
      cleanedCount++;
      cleanedRows.push(row + '행(' + userName + ' / ' + title + ')');
    }
  }

  Logger.log('정리된 중복 행 수: ' + cleanedCount);
  if (cleanedRows.length) Logger.log('정리된 행 목록: ' + cleanedRows.join(', '));

  SpreadsheetApp.getUi().alert(
    cleanedCount > 0
      ? '✅ 중복된 읽고싶은책 ' + cleanedCount + '건을 정리했습니다.\n대시보드를 새로고침해주세요.'
      : '정리할 중복 행이 없습니다. (이미 깨끗합니다)'
  );
}

// ============================================================
//  현재 로그인 계정과 직원정보 매칭 진단
//  실행 후 "실행 기록"에서 본인 이메일이 잡히는지, 매칭되는지 확인
// ============================================================
function debugCurrentUser() {
  const info = getCurrentUserInfo();
  Logger.log('현재 로그인 이메일: ' + (info.email || '(빈값 - Session.getActiveUser 권한 문제일 수 있음)'));
  Logger.log('직원정보 매칭 결과: ' + JSON.stringify(info));

  if (!info.email) {
    Logger.log('--- 안내 ---');
    Logger.log('이메일이 비어있다면, 배포 설정에서 "실행 계정"이 "나"로 되어있는지 확인하세요.');
    Logger.log('"액세스하는 사용자"로 설정해야 로그인한 직원의 이메일을 정확히 가져올 수 있습니다.');
    return;
  }
  if (!info.found) {
    Logger.log('--- 안내 ---');
    Logger.log('이메일은 확인됐지만 직원정보 시트에서 일치하는 행을 못 찾았습니다.');
    Logger.log('직원정보 시트 I열에 정확히 "' + info.email + '" 형태로 입력되어 있는지 확인하세요.');
  }
}

function debugStaffPhoto() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const staffSheet = ss.getSheetByName(STAFF_SHEET_NAME);
  if (!staffSheet) { Logger.log('직원정보 시트를 찾을 수 없습니다.'); return; }

  const data     = staffSheet.getDataRange().getValues();
  const formulas = staffSheet.getDataRange().getFormulas();

  for (let i = 1; i < Math.min(data.length, 6); i++) {
    const name      = data[i][STAFF_COL.NAME - 1];
    const photoVal  = data[i][STAFF_COL.PHOTO - 1];
    const photoFml  = formulas[i][STAFF_COL.PHOTO - 1];
    Logger.log(
      (i+1) + '행 [' + name + '] H열 값="' + photoVal + '" / H열 수식="' + photoFml + '" / 값타입=' + (typeof photoVal)
    );
  }

  Logger.log('--- getAllStaff() 최종 결과(실제 화면에 전달되는 photo 값) ---');
  const staff = getAllStaff();
  staff.forEach(function(s) {
    Logger.log(s.name + ' -> photo="' + s.photo + '"' + (s.photo ? '' : ' (사진 없음/인식 실패)'));
  });

  Logger.log('--- 진단 안내 ---');
  Logger.log('1) H열 값이 비어있거나 "#VALUE!"이면: 셀에 이미지를 직접 삽입(드래그/메뉴)한 경우입니다. 이 경우 Apps Script로 가져올 수 없습니다.');
  Logger.log('2) H열 수식에 =IMAGE(...)가 있는데 위 photo 값이 비어있다면: 정규식 매칭 실패이니 캡처해서 문의해주세요.');
  Logger.log('3) photo 값에 URL은 있는데 화면에 안 뜬다면: 그 URL을 새 브라우저 탭에 직접 붙여넣어 이미지가 바로 보이는지 확인해주세요. (구글 드라이브 "보기" 페이지 링크는 직접 안 뜸 - uc?export=view 형식이어야 합니다)');
}

// ============================================================
//  👤 직원 정보 시트 — 이메일로 이름/부서/직급 조회
//
//  "직원정보" 시트를 만들어 아래처럼 구성하세요:
//  A=이메일               B=이름   C=부서        D=직급
//  hong@hanyang.ac.kr     홍길동   학생지원팀     과장
// ============================================================
const STAFF_SHEET_NAME = '직원정보';

function getCurrentUserInfo() {
  try {
    const email = Session.getActiveUser().getEmail() || '';
    if (!email) return { email: '', found: false };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const staffSheet = ss.getSheetByName(STAFF_SHEET_NAME);
    if (!staffSheet) return { email: email, found: false };

    const data = staffSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const rowEmail = String(data[i][STAFF_COL.EMAIL - 1] || '').trim().toLowerCase();
      if (rowEmail && rowEmail === email.toLowerCase()) {
        return {
          email: email,
          found: true,
          name : String(data[i][STAFF_COL.NAME - 1] || ''),
          dept : String(data[i][STAFF_COL.DEPT - 1] || ''),
          rank : String(data[i][STAFF_COL.RANK - 1] || ''),
        };
      }
    }
    return { email: email, found: false };
  } catch (err) {
    Logger.log('getCurrentUserInfo 오류: ' + err.message);
    return { email: '', found: false };
  }
}

// ============================================================
//  홈화면용: 전체 직원 목록 조회 (역할이 있으면 운영진, 없으면 일반)
//  직원정보 시트 컬럼: A=순번 B=스마트칩 C=이름 D=소속 E=직급 F=캠퍼스 G=역할 H=사진
//  사진(H열)은 셀에 삽입된 이미지 또는 이미지 URL 모두 지원합니다.
// ============================================================
// ============================================================
//  사진 URL 정규화
//  - 구글 드라이브 공유링크(.../file/d/FILEID/view) -> 직접 표시용 URL로 변환
//  - 그 외(일반 이미지 URL, https://lh3.googleusercontent.com 등)는 그대로 반환
// ============================================================
function normalizePhotoUrl(url) {
  if (!url) return '';
  const m = url.match(/drive\.google\.com\/file\/d\/([^/]+)/);
  if (m) {
    // Apps Script 웹앱(iframe) 안에서는 uc?export=view보다
    // lh3 썸네일 CDN 방식이 referrer 정책에 더 안정적으로 동작합니다.
    return 'https://lh3.googleusercontent.com/d/' + m[1] + '=s400';
  }
  const m2 = url.match(/[?&]id=([^&]+)/);
  if (url.indexOf('drive.google.com') !== -1 && m2) {
    return 'https://lh3.googleusercontent.com/d/' + m2[1] + '=s400';
  }
  return url;
}

function getAllStaff() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const staffSheet = ss.getSheetByName(STAFF_SHEET_NAME);
    if (!staffSheet) return [];

    const data     = staffSheet.getDataRange().getValues();
    const formulas = staffSheet.getDataRange().getFormulas();

    // 역할(role) 우선순위: 회장이 맨 앞, 총무가 그 다음, 나머지는 등록 순서
    const ROLE_PRIORITY = { '회장': 0, '총무': 1 };

    const staffList = [];
    for (let i = 1; i < data.length; i++) {
      const name = String(data[i][STAFF_COL.NAME - 1] || '').trim();
      if (!name) continue;

      // 사진 우선순위: 1) =IMAGE("url") 수식  2) 셀 값이 http(s) URL 텍스트
      // ※ "삽입 > 이미지 > 셀에 이미지 삽입"으로 넣은 사진은 Apps Script 기본 API로 읽을 수 없습니다.
      //   사진을 표시하려면 H열에 =IMAGE("이미지주소") 수식을 쓰거나, 이미지 URL을 텍스트로 직접 입력하세요.
      const photoFormula = formulas[i] ? String(formulas[i][STAFF_COL.PHOTO - 1] || '') : '';
      const photoMatch   = photoFormula.match(/=IMAGE\(\s*"([^"]+)"/i);
      const photoCellVal = String(data[i][STAFF_COL.PHOTO - 1] || '').trim();
      let photoUrl = photoMatch ? photoMatch[1]
                    : (/^https?:\/\//i.test(photoCellVal) ? photoCellVal : '');
      photoUrl = normalizePhotoUrl(photoUrl);

      const role = String(data[i][STAFF_COL.ROLE - 1] || '').trim();

      staffList.push({
        name  : name,
        dept  : String(data[i][STAFF_COL.DEPT   - 1] || ''),
        rank  : String(data[i][STAFF_COL.RANK   - 1] || ''),
        campus: String(data[i][STAFF_COL.CAMPUS - 1] || ''),
        role  : role,
        photo : photoUrl,
        _order: i,
        _priority: role in ROLE_PRIORITY ? ROLE_PRIORITY[role] : (role ? 2 : 99),
      });
    }

    // 회장 -> 총무 -> 기타 역할 -> 역할 없음(등록순) 순으로 정렬
    staffList.sort(function(a, b) {
      if (a._priority !== b._priority) return a._priority - b._priority;
      return a._order - b._order;
    });

    return staffList.map(function(s) {
      return { name: s.name, dept: s.dept, rank: s.rank, campus: s.campus, role: s.role, photo: s.photo };
    });
  } catch (err) {
    Logger.log('getAllStaff 오류: ' + err.message);
    return [];
  }
}

// 운영진(역할이 있는 사람)만 — 홈 화면 상단 카드용
function getOfficers() {
  return getAllStaff().filter(function(s) { return s.role; });
}

// ============================================================
//  수정/삭제 권한 체크
//  - 본인이 작성한 행이면 허용
//  - 로그인한 사람이 "회장" 또는 "총무" 역할이면 모든 행 허용
// ============================================================
function checkEditPermission(rowNum) {
  try {
    const sheet = findSheet();
    if (rowNum < 2 || rowNum > sheet.getLastRow()) {
      return { allowed: false, reason: '존재하지 않는 행입니다.' };
    }

    const rowUserRaw = String(sheet.getRange(rowNum, COL.USER).getValue() || '');
    const rowUserName = rowUserRaw.split('|')[0].trim();

    const me = getCurrentUserInfo();

    // 1) 본인 글인지 확인 (이름으로 비교 — 동명이인 가능성은 낮다고 가정)
    if (me.found && me.name === rowUserName) {
      return { allowed: true, reason: 'owner', myName: me.name };
    }

    // 2) 회장/총무인지 확인
    if (me.found) {
      const allStaff = getAllStaff();
      const myInfo = allStaff.find(function(s) { return s.name === me.name; });
      if (myInfo && (myInfo.role === '회장' || myInfo.role === '총무')) {
        return { allowed: true, reason: 'admin', myName: me.name };
      }
    }

    return { allowed: false, reason: '본인이 작성한 글 또는 회장/총무만 수정·삭제할 수 있습니다.' };
  } catch (err) {
    Logger.log('checkEditPermission 오류: ' + err.message);
    return { allowed: false, reason: '권한 확인 중 오류가 발생했습니다.' };
  }
}

// 현재 로그인한 사람이 이 행을 수정/삭제할 권한이 있는지 + 그 행의 현재 데이터를 함께 반환
// (수정 모달을 열 때 기존 값을 채워주기 위해 사용)
function getRowForEdit(rowNum) {
  const perm = checkEditPermission(rowNum);
  if (!perm.allowed) return { allowed: false, reason: perm.reason };

  const sheet = findSheet();
  const row = sheet.getRange(rowNum, 1, 1, COL.QUOTE).getValues()[0];
  const userRaw = String(row[COL.USER - 1] || '');
  const userName = userRaw.split('|')[0].trim();

  return {
    allowed : true,
    rowNum  : rowNum,
    title   : String(row[COL.TITLE  - 1] || ''),
    author  : String(row[COL.AUTHOR - 1] || ''),
    genre   : String(row[COL.GENRE  - 1] || ''),
    rating  : parseFloat(String(row[COL.RATING - 1] || '0').replace(/[^0-9.]/g,'')) || 0,
    url     : String(row[COL.URL    - 1] || ''),
    memo    : String(row[COL.MEMO   - 1] || ''),
    quote   : String(row[COL.QUOTE  - 1] || ''),
    userName: userName,
  };
}

// 행 수정 — 평점/감상평/인상문장/제목/저자/분야/URL을 갱신
function updateBookRow(rowNum, payload) {
  const perm = checkEditPermission(rowNum);
  if (!perm.allowed) {
    return { success: false, error: perm.reason };
  }

  try {
    const sheet = findSheet();

    if (payload.title  !== undefined) sheet.getRange(rowNum, COL.TITLE ).setValue(payload.title);
    if (payload.author !== undefined) sheet.getRange(rowNum, COL.AUTHOR).setValue(payload.author);
    if (payload.genre  !== undefined) sheet.getRange(rowNum, COL.GENRE ).setValue(payload.genre);
    if (payload.rating !== undefined) sheet.getRange(rowNum, COL.RATING).setValue(payload.rating);
    if (payload.url    !== undefined) sheet.getRange(rowNum, COL.URL   ).setValue(payload.url);
    if (payload.memo   !== undefined) sheet.getRange(rowNum, COL.MEMO  ).setValue(payload.memo);
    if (payload.quote  !== undefined) sheet.getRange(rowNum, COL.QUOTE ).setValue(payload.quote);

    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    Logger.log('updateBookRow 오류: ' + err.message);
    return { success: false, error: err.message };
  }
}

// 행 삭제 — 해당 행의 내용을 비워서(클리어) 목록에서 사라지게 함
// (시트 자체 행 삭제는 다른 행 번호가 밀려서 위험하므로 내용만 비우는 방식 사용)
function deleteBookRow(rowNum) {
  const perm = checkEditPermission(rowNum);
  if (!perm.allowed) {
    return { success: false, error: perm.reason };
  }

  try {
    const sheet = findSheet();
    sheet.getRange(rowNum, COL.TITLE ).setValue('');
    sheet.getRange(rowNum, COL.AUTHOR).setValue('');
    sheet.getRange(rowNum, COL.GENRE ).setValue('');
    sheet.getRange(rowNum, COL.RATING).setValue('');
    sheet.getRange(rowNum, COL.USER  ).setValue('');
    sheet.getRange(rowNum, COL.URL   ).setValue('');
    sheet.getRange(rowNum, COL.MEMO  ).setValue('');
    sheet.getRange(rowNum, COL.QUOTE ).setValue('');
    sheet.getRange(rowNum, COL.COVER ).clearContent();

    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    Logger.log('deleteBookRow 오류: ' + err.message);
    return { success: false, error: err.message };
  }
}

// ============================================================
//  이름으로 직원정보 조회 (입력 폼에서 이름 타이핑 시 실시간 호출)
// ============================================================
function getStaffInfoByName(name) {
  try {
    const trimmed = String(name || '').trim();
    if (!trimmed) return { found: false };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const staffSheet = ss.getSheetByName(STAFF_SHEET_NAME);
    if (!staffSheet) return { found: false };

    const data = staffSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const rowName = String(data[i][STAFF_COL.NAME - 1] || '').trim();
      if (rowName === trimmed) {
        return {
          found: true,
          name : rowName,
          dept : String(data[i][STAFF_COL.DEPT - 1] || ''),
          rank : String(data[i][STAFF_COL.RANK - 1] || ''),
        };
      }
    }
    return { found: false };
  } catch (err) {
    Logger.log('getStaffInfoByName 오류: ' + err.message);
    return { found: false };
  }
}

// ============================================================
//  📝 "읽은 책 평점 남기기" 팝업 제출 처리
//  ★ I열(읽은사람)에는 "이름"만 저장 — 부서/직급은 직원정보 시트에서 항상 실시간 조회
//  ★ YES24 자동완성 시 제목/저자/분야/URL 모두 기재
// ============================================================
function submitBookReview(payload) {
  const result = { success: false, error: '', row: -1, bookInfoApplied: false, upgraded: false };

  try {
    const sheet = findSheet();
    const data  = sheet.getDataRange().getValues();

    const userStr = (payload.userName || '').trim();
    const titleInput = (payload.title || '').trim();
    const itemIdInput = String(payload.itemId || '').trim();
    const urlInput = String(payload.url || (itemIdInput ? 'https://www.yes24.com/product/goods/' + itemIdInput : '')).trim();

    // URL에서 ItemId나 ISBN만 추출해서 비교 (파라미터 순서/단축URL 차이 무시)
    function urlKey(u) {
      if (!u) return '';
      const isbn = extractIsbn(u);
      return isbn || u.trim();
    }
    const urlInputKey = urlKey(urlInput);

    function normTitle(t) {
      return String(t || '').replace(/\s+/g,'').toLowerCase();
    }

    // ★ 같은 사용자가 이미 등록해둔 "읽고 싶은 책"(평점 0)이 있는지 탐색
    //   - URL의 ISBN/ItemId가 같거나, 제목이 같으면 같은 책으로 판단해 그 행을 업그레이드
    function findWishRow(titleToMatch) {
      for (let i = 1; i < data.length; i++) {
        const rowUser   = String(data[i][COL.USER   - 1] || '').split('|')[0].trim();
        const rowTitle  = String(data[i][COL.TITLE  - 1] || '').trim();
        const rowUrl    = String(data[i][COL.URL    - 1] || '').trim();
        const rowRating = parseFloat(String(data[i][COL.RATING - 1] || '0').replace(/[^0-9.]/g,'')) || 0;

        if (rowUser !== userStr) continue;
        if (rowRating > 0) continue; // 이미 평점이 있는(=읽은 책) 행은 건너뜀

        const sameByUrl   = urlInputKey && rowUrl && urlKey(rowUrl) === urlInputKey;
        const sameByTitle = titleToMatch && rowTitle && normTitle(rowTitle) === normTitle(titleToMatch);

        if (sameByUrl || sameByTitle) return i + 1;
      }
      return -1;
    }

    let targetRow = userStr ? findWishRow(titleInput) : -1;
    if (targetRow !== -1) result.upgraded = true;

    // 기존 행이 없으면 → 빈 행 탐색, 없으면 맨 아래 새 행
    if (targetRow === -1) {
      for (let i = 1; i < data.length; i++) {
        const title = String(data[i][COL.TITLE - 1] || '').trim();
        if (!title) { targetRow = i + 1; break; }
      }
    }
    if (targetRow === -1) targetRow = sheet.getLastRow() + 1;

    const now   = new Date();
    const year  = payload.year  || now.getFullYear();
    const month = payload.month || (now.getMonth() + 1);

    // ── 1단계: 기본 정보 (항상 성공해야 함) ──
    sheet.getRange(targetRow, COL.YEAR ).setValue(year);
    sheet.getRange(targetRow, COL.MONTH).setValue(month);
    sheet.getRange(targetRow, COL.USER ).setValue(userStr);
    sheet.getRange(targetRow, COL.URL  ).setValue(urlInput);
    sheet.getRange(targetRow, COL.RATING).setValue(payload.rating || 0);
    sheet.getRange(targetRow, COL.MEMO  ).setValue(payload.memo  || '');
    if (payload.quote) sheet.getRange(targetRow, COL.QUOTE).setValue(payload.quote);

    // fallback: YES24 자동완성 실패 시 사용할 사용자 직접입력 값
    sheet.getRange(targetRow, COL.TITLE ).setValue(payload.title  || '(제목 확인 필요)');
    if (payload.author) sheet.getRange(targetRow, COL.AUTHOR).setValue(payload.author);
    if (payload.genre)  sheet.getRange(targetRow, COL.GENRE ).setValue(payload.genre);

    // 검색 결과에서 받은 표지는 API 재조회 성공 여부와 관계없이 즉시 저장
    const directCover = String(payload.cover || '').trim();
    if (directCover) {
      const safeCover = directCover.replace(/"/g, '""');
      sheet.getRange(targetRow, COL.COVER).setFormula('=IMAGE("' + safeCover + '",4,80,55)');
      sheet.setRowHeight(targetRow, 90);
      result.bookInfoApplied = true;
    }

    SpreadsheetApp.flush();
    result.success = true;
    result.row = targetRow;

    // ── 2단계: YES24 자동완성 (제목/저자/분야/표지 + URL은 이미 1단계에서 저장됨) ──
    const url = urlInput;
    let confirmedTitle = payload.title || '';
    if (url && /yes24\.com/i.test(url)) {
      try {
        if (!getYes24ApiKey()) {
          result.error = 'API_KEY_MISSING'; // 키 없음을 프론트에 알림 (저장은 이미 성공)
        } else {
          const realUrl = resolveUrl(url);
          const isbn    = extractIsbn(realUrl);
          if (!isbn) {
            result.error = 'ISBN_NOT_FOUND';
          } else {
            const bookInfo = fetchBookInfo(isbn);
            if (bookInfo && bookInfo.title) {
              applyBookInfo(sheet, targetRow, bookInfo); // 제목/저자/분야/표지 한번에 기재
              result.bookInfoApplied = true;
              confirmedTitle = bookInfo.title;
            } else {
              result.error = 'BOOK_INFO_NOT_FOUND';
            }
          }
        }
      } catch (innerErr) {
        Logger.log('YES24 자동완성 실패(무시): ' + innerErr.message);
        result.error = 'YES24_FETCH_ERROR';
      }
    }

    // ── 3단계: 안전망 — YES24으로 확정된 제목 기준으로 다시 매칭해서
    //   targetRow와는 별개로 남아있는 "읽고싶은책" 중복 행이 있으면 비워서 합쳐줌
    //   (URL/제목이 등록 시점과 미묘하게 달라 1단계 매칭에서 못 잡은 경우의 보완)
    if (!result.upgraded && confirmedTitle && userStr) {
      const freshData = sheet.getDataRange().getValues();
      for (let i = 1; i < freshData.length; i++) {
        const r = i + 1;
        if (r === targetRow) continue;
        const rowUser   = String(freshData[i][COL.USER   - 1] || '').split('|')[0].trim();
        const rowTitle  = String(freshData[i][COL.TITLE  - 1] || '').trim();
        const rowRating = parseFloat(String(freshData[i][COL.RATING - 1] || '0').replace(/[^0-9.]/g,'')) || 0;
        if (rowUser !== userStr) continue;
        if (rowRating > 0) continue;
        if (normTitle(rowTitle) === normTitle(confirmedTitle)) {
          // 중복된 읽고싶은책 행을 비워서 더 이상 표시되지 않게 함
          sheet.getRange(r, COL.TITLE).setValue('');
          sheet.getRange(r, COL.USER).setValue('');
          result.upgraded = true;
          break;
        }
      }
    }

    SpreadsheetApp.flush();
    return result;

  } catch (err) {
    Logger.log('submitBookReview 치명적 오류: ' + err.message);
    result.success = false;
    result.error = err.message;
    return result;
  }
}

function installTrigger() {
  // 기존 onEdit 트리거 모두 삭제
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'onEditInstalled') {
      ScriptApp.deleteTrigger(t);
    }
  });
  
  // 설치형 트리거 새로 등록
  ScriptApp.newTrigger('onEditInstalled')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();
    
  Logger.log('✅ 트리거 설치 완료');
}
