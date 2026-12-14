/**
 * ============================================================
 * 오륜 미네랄 주문 시스템 v3.1
 * ============================================================
 * 
 * 변경사항: searchOrders에 txid, dmaxWallet 반환 추가
 *          (고객이 주문조회 시 자신의 TxID/지갑주소 확인 가능)
 * 
 * ★ 기존 코드를 전부 지우고 이 코드를 통째로 붙여넣으세요 ★
 * 
 * 적용 순서:
 * 1. 기존 코드 전부 지우고 이 코드 붙여넣기 → 저장
 * 2. 배포 > 배포 관리 > 연필 > 새 버전 > 배포
 * ============================================================
 */

// ============================================================
// 🎁 미네랄 프로모션 설정  (500 USDT 단위당 보너스 +5병, "5+5")
// ------------------------------------------------------------
//  • 평소:    100 USDT 스테이킹 당 1병  (500불 → 5병)
//  • 프로모션: 500불 단위마다 2배        (500불 → 5+5 = 10병)
//             500·1000·1500 … → 10·20·30 …  /  5000불 → 50+50 = 100병
//  • 500불 미만 잔액에는 보너스 없음 (예: 700불 → 7 + 5 = 12병, 400불 → 4병)
//
//  ★ 프로모션 대상 판정 ★  2배는 아래 2개를 "모두" 만족할 때만.
//     (1) C열(최초등록일 = 첫 주문일)이 비었거나 10/17 이상  → 주문이력상 신규
//     (2) '프로모션제외' 시트 명단에 없음                      → 수동 제외 아님
//     즉, 다음은 제외(옛기준 10개 유지):
//       - 10/17 이전에 주문한 적 있는 지갑 (C열<10/17 → 자동 제외)
//       - '프로모션제외' 시트에 등록된 지갑 (10/17 이전 스테이커 등 수동 등록)
//
//  ★ 제외 명단 만드는 법 ★
//     '📦 주문관리' 메뉴 > '프로모션 제외명단 갱신' 실행
//       → 10/17 이전 "주문 이력" 지갑이 '프로모션제외' 시트에 자동 수집됨
//       → 10/17 이전 "스테이킹만" 한 지갑은 DMAX 목록에서 이 시트 A열에 직접 붙여넣기
//     (명단 수정 후에는 '지갑 상태 재계산'을 한 번 돌려 색/수량 갱신)
//
//  [프로모션 종료하는 법]
//    1) 아래 PROMO_ACTIVE 값을 false 로 변경 → 저장
//    2) 배포 > 배포 관리 > 연필 > 새 버전 > 배포
//    3) 스프레드시트 상단 '📦 주문관리' 메뉴 > '지갑 상태 재계산' 1회 실행
//       (기존 지갑들의 주문가능수량 수식을 평소 기준으로 되돌림)
// ------------------------------------------------------------
var PROMO_ACTIVE = true;                      // ← 프로모션 기간이면 true, 끝나면 false
var PROMO_START  = { y: 2026, m: 10, d: 17 }; // ← 프로모션 적용 시작일(주문일 기준)
var PROMO_EXCLUDE_SHEET = '프로모션제외';      // ← 프로모션에서 제외할 지갑주소 명단 시트

// 프로모션 시작일 — 스프레드시트 DATE() 리터럴
function promoStartDateLiteral() {
  return 'DATE(' + PROMO_START.y + ',' + PROMO_START.m + ',' + PROMO_START.d + ')';
}
// 프로모션 시작일 — JS Date
function promoStartDate() {
  return new Date(PROMO_START.y, PROMO_START.m - 1, PROMO_START.d);
}

// H열(주문가능수량) 셀 수식 — PROMO_ACTIVE + 최초등록일(C열) + 제외명단 기준 자동 분기
function allowedQtyFormula(r) {
  if (PROMO_ACTIVE) {
    var ds = promoStartDateLiteral();
    // 제외명단에 없음 (시트 없으면 IFERROR로 0=제외아님 처리)
    var notExcluded = "IFERROR(COUNTIF('" + PROMO_EXCLUDE_SHEET + "'!$A:$A,$A" + r + "),0)=0";
    // 평소분 FLOOR(G/100) + (신규 지갑 AND 제외명단에 없을 때만) 500단위 보너스(+5)
    return '=IF(G' + r + '=0,0,FLOOR(G' + r + '/100)+IF(AND(' + notExcluded + ',OR(C' + r + '="",C' + r + '>=' + ds + ')),FLOOR(G' + r + '/500)*5,0))';
  }
  return '=IF(G' + r + '=0,0,FLOOR(G' + r + '/100))';
}

// 숫자로 직접 계산할 때 (수식이 없을 때의 폴백). firstOrderDate = C열(최초등록일) 값(Date/문자열/빈값)
function allowedQtyCalc(staking, firstOrderDate) {
  var base = Math.floor(staking / 100);
  if (!PROMO_ACTIVE) return base;
  var eligible = true;                         // 주문이 없으면(=신규) 프로모션 대상
  if (firstOrderDate) {
    var d = (firstOrderDate instanceof Date) ? firstOrderDate : new Date(firstOrderDate);
    if (!isNaN(d.getTime())) eligible = (d >= promoStartDate());  // 첫 주문이 10/17 이상일 때만
  }
  var bonus = eligible ? Math.floor(staking / 500) * 5 : 0;
  return base + bonus;
}
// ============================================================

function doGet(e) {
  var result;
  try {
    var action = e.parameter.action || '';
    if (action === 'order') {
      result = saveOrder(e.parameter);
    } else if (action === 'search') {
      result = searchOrders(e.parameter.name, e.parameter.phone);
    } else if (action === 'shipping') {
      result = getShippingData();
    } else if (action === 'txcheck') {
      result = checkDuplicateTx(e.parameter.txid);
    } else if (action === 'notify') {
      result = handleNotification(e.parameter);
    } else if (action === 'ping') {
      result = { success: true, server: 'main', timestamp: new Date().toISOString() };
    } else if (action === 'staking') {
      // ★ 지갑주소로 스테이킹/주문가능 수량 조회
      var sinfo = getStakingInfo(e.parameter.wallet);
      if (sinfo && sinfo.found) {
        result = { success: true, staking: sinfo };
      } else {
        result = { success: true, staking: null };
      }
    } else {
      result = { success: true, message: 'API OK' };
    }
  } catch (error) {
    result = { success: false, error: error.toString() };
  }
  
  var callback = e.parameter.callback;
  // JSONP 깨짐 방지: 줄 구분자(U+2028/U+2029)를 escape하지 않으면 그 주문자만 조회 실패(서버 응답 없음).
  var _LS = String.fromCharCode(0x2028), _PS = String.fromCharCode(0x2029), _BS = String.fromCharCode(92);
  var json = JSON.stringify(result).split(_LS).join(_BS + 'u2028').split(_PS).join(_BS + 'u2029');
  var output = callback ? callback + '(' + json + ')' : json;

  return ContentService
    .createTextOutput(output)
    .setMimeType(callback ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
}

// ──────────────────────────────────────
// 📧 관리자 알림 처리 (서버 한쪽 실패 시)
// ──────────────────────────────────────
function handleNotification(params) {
  var type = params.type || '';
  var msg = params.message || '';
  
  if (type === 'server_failure') {
    sendAdminAlert('🚨 백업 서버 문제 발생', 
      '한쪽 서버에서 주문 처리가 실패했습니다.\n\n' +
      '상세 내용:\n' + msg + '\n\n' +
      '✅ 주문은 정상 접수되었습니다 (다른 서버에서 처리).\n' +
      '⚠️ 빠르게 양쪽 서버 상태를 확인해주세요.\n\n' +
      '시간: ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss')
    );
  }
  
  return { success: true };
}

function sendAdminAlert(subject, body) {
  try {
    var props = PropertiesService.getScriptProperties();
    var adminEmail = props.getProperty('ADMIN_EMAIL');
    
    if (!adminEmail) {
      adminEmail = Session.getEffectiveUser().getEmail();
    }
    
    var cacheKey = 'alert_' + subject;
    var cache = CacheService.getScriptCache();
    if (cache.get(cacheKey)) {
      Logger.log('알림 중복 - 스킵: ' + subject);
      return;
    }
    cache.put(cacheKey, '1', 300);
    
    MailApp.sendEmail({
      to: adminEmail,
      subject: subject,
      body: body
    });
    Logger.log('✉️ 관리자 알림 발송: ' + adminEmail);
  } catch(e) {
    Logger.log('알림 발송 실패: ' + e.toString());
  }
}

function setAdminEmail() {
  var email = 'YOUR_EMAIL@gmail.com';
  
  if (email === 'YOUR_EMAIL@gmail.com') {
    Logger.log('❌ 실제 이메일로 변경 후 실행하세요');
    return;
  }
  
  PropertiesService.getScriptProperties().setProperty('ADMIN_EMAIL', email);
  Logger.log('✅ 관리자 이메일 설정 완료: ' + email);
}

// ──────────────────────────────────────
// ★ 핵심: 시트 구조 자동 감지 ★
// ──────────────────────────────────────
function detectColumns(sheet) {
  var lastCol = sheet.getLastColumn();
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  
  if (lastCol >= 18 && String(headers[4] || '').trim() === '주문수량') {
    // 추천인(이벤트) 열: 19번째(S열)에 '추천인' 헤더가 있을 때만 인식 → 기존 18열 시트 호환
    var hasRef = (lastCol >= 19 && String(headers[18] || '').trim() === '추천인');
    // 오류사유 열: 헤더 위치를 '오류사유'로 탐색 (보통 20번째 T열). 추천인과 자리 겹침 방지
    var errIdx = -1;
    for (var hc = 18; hc < lastCol; hc++) {
      if (String(headers[hc] || '').trim() === '오류사유') { errIdx = hc; break; }
    }
    return {
      version: 18,
      orderQty: 4, payAmount: 5, payProof: 6, dmaxWallet: 7,
      ordererName: 8, ordererPhone: 9,
      receiverName: 10, receiverPhone: 11,
      postcode: 12, address: 13, deliveryNote: 14,
      courier: 15, tracking: 16, shippingDate: 17,
      referrer: hasRef ? 18 : -1,
      errorReason: errIdx,
      totalCols: Math.max(lastCol, 18)
    };
  }

  return {
    version: 17,
    orderQty: -1, payAmount: 4, payProof: 5, dmaxWallet: 6,
    ordererName: 7, ordererPhone: 8,
    receiverName: 9, receiverPhone: 10,
    postcode: 11, address: 12, deliveryNote: 13,
    courier: 14, tracking: 15, shippingDate: 16,
    referrer: -1,
    errorReason: -1,
    totalCols: 17
  };
}

// ──────────────────────────────────────
// 주문 저장 — 10병 단위로 분할 저장
// ──────────────────────────────────────
function saveOrder(p) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('신규주문');
  
  if (!sheet) {
    sheet = ss.insertSheet('신규주문');
    sheet.appendRow(getHeaders());
    sheet.setFrozenRows(1);
    setupCourierDropdown(sheet);
  }
  
  var col = detectColumns(sheet);

  var baseOrderNum = 'ORN' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyMMddHHmmss') + Math.floor(Math.random() * 900 + 100);  // 랜덤 3자리로 같은 초 주문번호 겹침 방지
  var timestamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');

  var postcode = (p.postcode || '').trim();
  var address = '';
  if (p.addr) address += p.addr;
  if (p.addrDetail) address += ' ' + p.addrDetail;
  address = address.trim();

  var payProof = (p.payProof || '').trim();
  var dmaxWallet = (p.dmaxWallet || '').trim();

  // ★★ 서버 측 입력 검증 (주문서를 거치지 않은 직접 호출·탐침·스팸 차단) ★★
  //   주문서 HTML의 필수항목 검사를 서버에서도 동일하게 적용한다.
  //   하나라도 어긋나면 시트에 아무것도 쓰지 않고 거절.
  var vName = (p.ordererName || '').trim();
  var vPhone = (p.ordererPhone || '').trim();
  var vRecv = (p.receiverName || '').trim();
  var phoneOK = /^010-?\d{4}-?\d{4}$/.test(vPhone);      // 실제 휴대폰 형식
  var walletOK = /^0x[0-9a-fA-F]{40}$/.test(dmaxWallet); // 지갑주소 42자
  var txOK = (payProof.indexOf('0x') === 0 && payProof.length >= 60); // TxID 60자 이상
  var addrOK = address.length >= 5;                      // 주소 존재
  if (!vName || !vRecv || !phoneOK || !addrOK || !walletOK || !txOK) {
    return { success: false, error: 'INVALID_INPUT', message: '필수 입력값이 올바르지 않습니다.' };
  }

  // ★ 서버 측 TxID 중복 검사 (클라이언트 우회 방지) ★
  if (payProof) {
    var dupResult = checkDuplicateTx(payProof);
    if (dupResult.duplicate) {
      return { success: false, error: 'DUPLICATE_TX', message: '이미 사용된 TxID입니다.' };
    }
  }
  
  var totalQty = parseInt(p.orderQty) || 1;
  var totalAmount = parseFloat(p.payAmount) || 0;
  
  var chunks = [];
  var remaining = totalQty;
  while (remaining > 0) {
    var chunkQty = Math.min(remaining, 10);
    chunks.push(chunkQty);
    remaining -= chunkQty;
  }
  
  var numChunks = chunks.length;
  
  for (var c = 0; c < numChunks; c++) {
    var orderNum = (numChunks === 1) ? baseOrderNum : baseOrderNum + '-' + (c + 1);
    var chunkQty = chunks[c];
    
    var rowAmount = (c === 0) ? totalAmount : '';
    var rowPayProof = (c === 0) ? payProof : '';
    
    var rowData;
    
    if (col.version === 18) {
      rowData = [
        orderNum, timestamp, '주문접수', p.payDate || '',
        chunkQty,
        rowAmount,
        rowPayProof, dmaxWallet,
        p.ordererName || '', p.ordererPhone || '',
        p.receiverName || '', p.receiverPhone || '',
        postcode, address, p.deliveryNote || '',
        '', '', ''
      ];
    } else {
      rowData = [
        orderNum, timestamp, '주문접수', p.payDate || '',
        rowAmount,
        rowPayProof, dmaxWallet,
        p.ordererName || '', p.ordererPhone || '',
        p.receiverName || '', p.receiverPhone || '',
        postcode, address, p.deliveryNote || '',
        '', '', ''
      ];
    }

    // ★ 확장 열(추천인/오류사유)을 시트 구조(totalCols)에 맞춰 채움
    //   · 추천인: 첫 분할행에만 이름 기록  · 오류사유: 신규 주문은 항상 공란(관리자 수기 입력용)
    while (rowData.length < col.totalCols) rowData.push('');
    if (col.referrer >= 0) rowData[col.referrer] = (c === 0) ? (p.referrer || '') : '';

    sheet.appendRow(rowData);
    
    var lastRow = sheet.getLastRow();
    
    if (c === 0) {
      var proofCol = col.payProof + 1;
      if (payProof && (payProof.indexOf('0x') === 0 || payProof.length >= 60)) {
        var richText1 = SpreadsheetApp.newRichTextValue()
          .setText(payProof)
          .setLinkUrl('https://bscscan.com/tx/' + payProof)
          .build();
        sheet.getRange(lastRow, proofCol).setRichTextValue(richText1);
      }
    }
    
    var walletCol = col.dmaxWallet + 1;
    if (dmaxWallet && dmaxWallet.indexOf('0x') === 0) {
      var richText2 = SpreadsheetApp.newRichTextValue()
        .setText(dmaxWallet)
        .setLinkUrl('https://bscscan.com/address/' + dmaxWallet)
        .build();
      sheet.getRange(lastRow, walletCol).setRichTextValue(richText2);
    }
  }
  
  if (dmaxWallet && dmaxWallet.indexOf('0x') === 0) {
    try {
      updateWalletTracking(dmaxWallet, p.ordererName || '', totalQty, totalAmount, timestamp, payProof);
    } catch(e) {
      Logger.log('지갑 추적 오류: ' + e.toString());
    }
  }

  // 🎁 추천인 이벤트: 추천인 정보가 있으면 '추천인배송' 시트에 보상 줄 생성 (주문 저장과 독립)
  try {
    appendReferralReward(p, baseOrderNum, timestamp);
  } catch(e) {
    Logger.log('추천인배송 기록 오류: ' + e.toString());
  }

  return {
    success: true,
    orderNumber: baseOrderNum,
    totalQty: totalQty,
    chunks: numChunks
  };
}

// ──────────────────────────────────────
// TxID 중복 검사
// ──────────────────────────────────────
function checkDuplicateTx(txid) {
  if (!txid) return { success: true, duplicate: false };
  
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var searchTx = stripTxPrefix(txid.trim()).toLowerCase();
  if (!searchTx) return { success: true, duplicate: false };
  
  var sheetNames = ['신규주문', '완료'];
  for (var s = 0; s < sheetNames.length; s++) {
    var sheet = ss.getSheetByName(sheetNames[s]);
    if (!sheet || sheet.getLastRow() <= 1) continue;
    
    var col = detectColumns(sheet);
    var data = sheet.getDataRange().getDisplayValues();
    
    for (var i = 1; i < data.length; i++) {
      var rowTx = stripTxPrefix(String(data[i][col.payProof] || '').trim()).toLowerCase();
      if (rowTx && rowTx === searchTx) {
        return { success: true, duplicate: true };
      }
    }
  }
  
  return { success: true, duplicate: false };
}

function stripTxPrefix(val) {
  var prefixes = ['https://bscscan.com/tx/', 'http://bscscan.com/tx/', 'https://www.bscscan.com/tx/'];
  for (var i = 0; i < prefixes.length; i++) {
    if (val.indexOf(prefixes[i]) === 0) {
      return val.substring(prefixes[i].length);
    }
  }
  return val;
}

// ──────────────────────────────────────
// 주문 조회 (★ txid, dmaxWallet 반환 추가 ★)
// ──────────────────────────────────────
function searchOrders(name, phone) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var orders = [];
  var searchName = (name || '').trim();
  var searchPhone = (phone || '').replace(/[^0-9]/g, '');
  
  var sheetNames = ['신규주문', '완료'];
  for (var s = 0; s < sheetNames.length; s++) {
    var sheet = ss.getSheetByName(sheetNames[s]);
    if (!sheet || sheet.getLastRow() <= 1) continue;
    
    var col = detectColumns(sheet);
    var data = sheet.getDataRange().getValues();
    // ★ 입금내역/지갑은 링크가 걸려있으므로 표시텍스트를 별도로 가져옴
    var displayData = sheet.getDataRange().getDisplayValues();
    
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var rowName = String(row[col.ordererName] || '').trim();
      var rowPhone = String(row[col.ordererPhone] || '').replace(/[^0-9]/g, '');
      
      if (rowName === searchName && rowPhone === searchPhone) {
        var tn = row[col.tracking];
        if (tn instanceof Date) {
          try { tn = sheet.getRange(i + 1, col.tracking + 1).getDisplayValue(); } catch(e2) { tn = ''; }
        }
        tn = String(tn || '').trim();
        if (tn === 'Invalid Date') tn = '';
        
        var orderNum = String(row[0] || '');
        var parentOrder = orderNum;
        var subIndex = 0;
        var dashMatch = orderNum.match(/^(.+)-(\d+)$/);
        if (dashMatch) {
          parentOrder = dashMatch[1];
          subIndex = parseInt(dashMatch[2]);
        }
        
        var shipDateRaw = row[col.shippingDate];
        var shipDateStr = '';
        if (shipDateRaw) {
          if (shipDateRaw instanceof Date) {
            shipDateStr = Utilities.formatDate(shipDateRaw, 'Asia/Seoul', 'yyyy-MM-dd');
          } else {
            shipDateStr = String(shipDateRaw).trim();
          }
        }
        
        orders.push({
          orderNumber: orderNum,
          parentOrder: parentOrder,
          subIndex: subIndex,
          timestamp: row[1] || '',
          status: row[2] || (s === 0 ? '주문접수' : '배송중'),
          quantity: col.orderQty >= 0 ? (row[col.orderQty] || '') : '',
          amount: row[col.payAmount] || '',
          address: ((row[col.postcode] || '') + ' ' + (row[col.address] || '')).trim(),
          courier: row[col.courier] || '',
          trackingNumber: tn,
          shippingDate: shipDateStr,
          txid: String(displayData[i][col.payProof] || '').trim(),        // ★ 추가
          dmaxWallet: String(displayData[i][col.dmaxWallet] || '').trim() // ★ 추가
        });
      }
    }
  }
  
  orders.sort(function(a, b) {
    return new Date(b.timestamp) - new Date(a.timestamp);
  });
  
  // ★ '오주문' 시트는 항상 검색 (정상주문 유무와 무관)
  var errorOrders = [];
  var errSheet = ss.getSheetByName('오주문');
  if (errSheet && errSheet.getLastRow() > 1) {
    var ecol = detectColumns(errSheet);
    var edata = errSheet.getDataRange().getValues();
    var edisplay = errSheet.getDataRange().getDisplayValues();
    // 사유 열: '오류사유' 헤더가 있으면 그 열(보통 T열=20), 없으면 옛 S열(인덱스 18)
    var reasonIdx = (ecol.errorReason >= 0) ? ecol.errorReason : 18;
    
    for (var ei = 1; ei < edata.length; ei++) {
      var erow = edata[ei];
      var eName = String(erow[ecol.ordererName] || '').trim();
      var ePhone = String(erow[ecol.ordererPhone] || '').replace(/[^0-9]/g, '');
      
      if (eName === searchName && ePhone === searchPhone) {
        var eOrderNum = String(erow[0] || '');
        var eShipDate = erow[ecol.shippingDate];
        var eShipStr = '';
        if (eShipDate) {
          eShipStr = (eShipDate instanceof Date)
            ? Utilities.formatDate(eShipDate, 'Asia/Seoul', 'yyyy-MM-dd')
            : String(eShipDate).trim();
        }
        var reason = String(edisplay[ei][reasonIdx] || '').trim();
        
        errorOrders.push({
          orderNumber: eOrderNum,
          parentOrder: eOrderNum.replace(/-\d+$/, ''),
          subIndex: 0,
          timestamp: erow[1] || '',
          status: '주문오류',
          quantity: ecol.orderQty >= 0 ? (erow[ecol.orderQty] || '') : '',
          amount: erow[ecol.payAmount] || '',
          address: ((erow[ecol.postcode] || '') + ' ' + (erow[ecol.address] || '')).trim(),
          courier: '',
          trackingNumber: '',
          shippingDate: eShipStr,
          txid: String(edisplay[ei][ecol.payProof] || '').trim(),
          dmaxWallet: String(edisplay[ei][ecol.dmaxWallet] || '').trim(),
          isError: true,
          errorReason: reason || '관리자에게 문의해주세요'
        });
      }
    }
    // 오류끼리는 최신순 정렬
    errorOrders.sort(function(a, b) {
      return new Date(b.timestamp) - new Date(a.timestamp);
    });
  }
  
  // ★ 주문오류를 최상단에, 그 아래 정상주문
  var allOrders = errorOrders.concat(orders);

  // ★ 스테이킹 현황: 조회된 주문들의 지갑주소별로 조회 (중복 제거)
  var stakingList = [];
  var seenWallet = {};
  for (var si = 0; si < allOrders.length; si++) {
    var wa = String(allOrders[si].dmaxWallet || '').trim();
    if (!wa || wa.indexOf('0x') !== 0) continue;
    var waKey = wa.toLowerCase();
    if (seenWallet[waKey]) continue;
    seenWallet[waKey] = true;
    try {
      var info = getStakingInfo(wa);
      if (info && info.found) stakingList.push(info);
    } catch(e) {}
  }

  return { success: true, orders: allOrders, staking: stakingList };
}

// ──────────────────────────────────────
// 배송용 데이터 조회
// ──────────────────────────────────────
// ──────────────────────────────────────
// 배송비 계산 (주문서 index.html의 getShippingCost와 동일 규칙)
// ──────────────────────────────────────
function calcShippingCost(qty) {
  if (qty <= 0) return 0;
  var fullSections = Math.floor((qty - 1) / 10);
  var remainder = qty - fullSections * 10;
  var prevCost = fullSections * 5;
  var curCost = (remainder === 1) ? 2 : 5;
  return prevCost + curCost;
}

// ──────────────────────────────────────
// 착불/선불 판정
//  - 배송비를 포함해서 보냈으면 '선불'
//  - 상품값만 보냈으면(배송비 미포함) '착불'
//  UNIT_PRICE: 병당 상품가 (현재 11 USDT)
// ──────────────────────────────────────
var UNIT_PRICE = 19;

function decidePayType(quantity, paidAmount) {
  var qty = parseInt(quantity) || 0;
  var paid = parseFloat(paidAmount) || 0;
  if (qty <= 0 || paid <= 0) return '선불'; // 정보 부족 시 기본 선불(오배송 방지)
  var productOnly = qty * UNIT_PRICE;          // 상품값만
  var shipping = calcShippingCost(qty);        // 배송비
  var fullTotal = productOnly + shipping;      // 배송비 포함 총액
  // 상품값과 정상총액의 중간값을 기준으로 판정 (경계 오차 흡수)
  var threshold = productOnly + shipping / 2;
  return (paid >= threshold) ? '선불' : '착불';
}

function getShippingData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('신규주문');
  var orders = [];
  
  if (!sheet || sheet.getLastRow() <= 1) {
    return { success: true, orders: [] };
  }
  
  var col = detectColumns(sheet);
  var data = sheet.getDataRange().getValues();
  
  var parentAmounts = {};
  for (var p = 1; p < data.length; p++) {
    var pOrderNum = String(data[p][0] || '');
    if (!pOrderNum) continue;
    var pParent = pOrderNum.replace(/-\d+$/, '');
    var pAmt = parseFloat(data[p][col.payAmount]) || 0;
    if (pAmt > 0 && !parentAmounts[pParent]) {
      parentAmounts[pParent] = pAmt;
    }
  }
  
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (!row[0]) continue;
    
    var orderNum = String(row[0] || '');
    var parentKey = orderNum.replace(/-\d+$/, '');
    
    var refAmount = parentAmounts[parentKey] || parseFloat(row[col.payAmount]) || 0;
    var quantity = (col.orderQty >= 0) ? (parseInt(row[col.orderQty]) || 0) : 0;
    
    if (quantity === 0 && refAmount > 0) {
      quantity = Math.floor(refAmount / UNIT_PRICE);
    }
    
    var payType = decidePayType(quantity, refAmount);
    
    orders.push({
      orderNumber: row[0] || '',
      timestamp: row[1] || '',
      status: row[2] || '',
      orderQty: quantity,
      payAmount: row[col.payAmount] || '',
      ordererName: row[col.ordererName] || '',
      ordererPhone: row[col.ordererPhone] || '',
      receiverName: row[col.receiverName] || '',
      receiverPhone: row[col.receiverPhone] || '',
      postcode: String(row[col.postcode] || ''),
      address: String(row[col.address] || ''),
      deliveryNote: row[col.deliveryNote] || '',
      courier: row[col.courier] || '',
      trackingNumber: row[col.tracking] || '',
      shippingDate: row[col.shippingDate] || '',
      payType: payType,
      quantity: quantity
    });
  }
  
  return { success: true, orders: orders };
}

// ──────────────────────────────────────
// 운송장번호 입력 → 완료 시트 이동
// ──────────────────────────────────────
function onEdit(e) {
  // ★ 자동 이동 사용 안 함: 송장번호를 입력해도 자동으로 넘어가지 않습니다.
  //   완료 이동은 오직 '📦 주문관리 > 🚚 송장번호 즉시 완료처리' 버튼을 눌렀을 때만 실행됩니다.
  //   (버튼을 누르면 그 시점에 송장번호가 들어있는 모든 행이 한 번에 완료로 이동)
  return;
}

// ──────────────────────────────────────
// 지정한 행 범위만 완료로 이동 (onEdit 전용 — 편집한 행만)
//   startRow~endRow 안에서 '송장번호가 있는' 행만 이동. 다른 행은 손대지 않음.
// ──────────────────────────────────────
function moveTrackingRows(sheet, startRow, endRow) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return 0;
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sourceSheet = sheet || ss.getSheetByName('신규주문');
    var targetSheet = ss.getSheetByName('완료');
    if (!targetSheet) {
      targetSheet = ss.insertSheet('완료');
      targetSheet.appendRow(getHeaders());
      targetSheet.setFrozenRows(1);
    }

    var col = detectColumns(sourceSheet);
    var last = sourceSheet.getLastRow();
    if (startRow < 2) startRow = 2;          // 헤더 보호
    if (endRow > last) endRow = last;
    if (endRow < startRow) return 0;

    // 완료 주문번호 1회만 읽기 (중복 방지)
    var completedData = targetSheet.getDataRange().getValues();
    var completedOrders = {};
    for (var c = 1; c < completedData.length; c++) completedOrders[completedData[c][0]] = true;

    var n = endRow - startRow + 1;
    var data = sourceSheet.getRange(startRow, 1, n, col.totalCols).getValues();
    var disp = sourceSheet.getRange(startRow, 1, n, col.totalCols).getDisplayValues();

    var rowsToDelete = [];
    var moved = 0;
    for (var i = n - 1; i >= 0; i--) {
      var row = data[i];
      var orderNumber = row[0];
      var trackText = String(disp[i][col.tracking] || '').trim() || String(row[col.tracking] || '').trim();

      if (!orderNumber || String(orderNumber).trim() === '') continue;  // 빈 행은 건드리지 않음
      if (!trackText) continue;                                          // 송장번호 없으면 이동 안 함
      // ★ 유실 방지: '완료에 같은 번호 있으면 삭제' 로직 제거.
      //   초 단위 주문번호가 겹칠 때 멀쩡한 주문이 옮겨지지 않고 삭제되던 원인.
      //   이제 송장번호가 있으면 무조건 완료로 "옮긴 뒤에만" 신규주문에서 지운다.

      row[col.tracking] = trackText.replace(/\.0$/, '');
      row[2] = '배송중';
      row[col.shippingDate] = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
      targetSheet.appendRow(row);
      targetSheet.getRange(targetSheet.getLastRow(), col.tracking + 1)
        .setNumberFormat('@').setValue(row[col.tracking]);
      completedOrders[orderNumber] = true;
      rowsToDelete.push(startRow + i);
      moved++;
    }

    rowsToDelete.sort(function(a, b) { return b - a; });
    for (var d = 0; d < rowsToDelete.length; d++) sourceSheet.deleteRow(rowsToDelete[d]);
    return moved;
  } finally {
    lock.releaseLock();
  }
}

// ──────────────────────────────────────
// 밀린 주문 일괄 이동
// ──────────────────────────────────────
function moveStuckOrders() {
  // ★ 락: onEdit·1분타이머·새로고침이 동시에 돌아도 충돌하지 않게
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return 0;   // 다른 처리 중이면 이번엔 건너뜀 (다음 실행이 처리)
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sourceSheet = ss.getSheetByName('신규주문');
    var targetSheet = ss.getSheetByName('완료');

    if (!sourceSheet) { return 0; }
    if (!targetSheet) {
      targetSheet = ss.insertSheet('완료');
      targetSheet.appendRow(getHeaders());
      targetSheet.setFrozenRows(1);
    }

    var lastRow = sourceSheet.getLastRow();
    if (lastRow <= 1) { return 0; }

    var col = detectColumns(sourceSheet);
    var data = sourceSheet.getRange(2, 1, lastRow - 1, col.totalCols).getValues();
    var disp = sourceSheet.getRange(2, 1, lastRow - 1, col.totalCols).getDisplayValues();  // 송장번호 원본 문자열 보존
    var completedData = targetSheet.getDataRange().getValues();

    var completedOrders = {};
    for (var c = 1; c < completedData.length; c++) {
      completedOrders[completedData[c][0]] = true;
    }

    var rowsToDelete = [];
    var movedCount = 0;

    for (var i = data.length - 1; i >= 0; i--) {
      var row = data[i];
      var orderNumber = row[0];
      // 송장번호는 표시값(문자열) 우선 — 긴 숫자 송장이 숫자로 변환돼 누락되는 것 방지
      var trackText = String(disp[i][col.tracking] || '').trim() || String(row[col.tracking] || '').trim();

      if (!orderNumber || String(orderNumber).trim() === '') {
        var isEmpty = true;
        for (var k = 0; k < row.length; k++) {
          if (row[k] !== '' && row[k] !== null && row[k] !== undefined) { isEmpty = false; break; }
        }
        if (isEmpty) rowsToDelete.push(i + 2);
        continue;
      }

      if (!trackText) continue;
      // ★ 유실 방지: '완료에 같은 번호 있으면 삭제' 로직 제거 (초단위 번호 충돌로 유실되던 원인)

      row[col.tracking] = trackText.replace(/\.0$/, '');
      row[2] = '배송중';
      row[col.shippingDate] = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');

      targetSheet.appendRow(row);
      // 송장번호 텍스트 서식 보존 (숫자 변환 방지)
      targetSheet.getRange(targetSheet.getLastRow(), col.tracking + 1)
        .setNumberFormat('@').setValue(row[col.tracking]);
      completedOrders[orderNumber] = true;
      rowsToDelete.push(i + 2);
      movedCount++;
    }

    rowsToDelete.sort(function(a, b) { return b - a; });
    for (var d = 0; d < rowsToDelete.length; d++) {
      sourceSheet.deleteRow(rowsToDelete[d]);
    }

    Logger.log('=== ' + movedCount + '건 이동, ' + rowsToDelete.length + '행 정리 ===');
    return movedCount;
  } finally {
    lock.releaseLock();
  }
}

// ──────────────────────────────────────
// 🚚 송장번호 자동 완료처리 (안전망)
//   onEdit이 가끔 못 넘기는 경우를 대비:
//   ① 1분마다 자동 이동  ② 시트 새로고침(열기) 시 자동 이동  ③ 메뉴 즉시 버튼
//   한 번만 '자동 완료처리 켜기'를 실행하면 끝 (송장 재입력 불필요)
// ──────────────────────────────────────

// 메뉴용: 지금 즉시 완료처리
function sweepTrackingNow() {
  var n = moveStuckOrders();
  SpreadsheetApp.getUi().alert('송장번호 완료처리\n\n' + n + '건을 완료 시트로 이동했습니다.');
}

// 설치형 onOpen 트리거용: 시트 열릴 때 자동 이동
function onOpenSweep() {
  try { moveStuckOrders(); } catch (e) { Logger.log('onOpenSweep: ' + e); }
}

// 자동 완료처리 켜기 (1분 타이머 + 열기 자동)
function installAutoCompleteTriggers() {
  var fns = ['moveStuckOrders', 'onOpenSweep'];
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (fns.indexOf(triggers[i].getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('moveStuckOrders').timeBased().everyMinutes(1).create();
  ScriptApp.newTrigger('onOpenSweep').forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet()).onOpen().create();
  SpreadsheetApp.getUi().alert(
    '자동 완료처리 켜짐 ✅\n\n' +
    '· 1분마다 송장 입력건을 자동으로 완료 이동\n' +
    '· 시트를 새로고침(다시 열기)해도 자동 이동\n\n' +
    '이제 송장번호가 한 번에 안 넘어가도\n최대 1분 안에 자동으로 넘어갑니다. (재입력 불필요)'
  );
}

// 자동 완료처리 끄기
function removeAutoCompleteTriggers() {
  var fns = ['moveStuckOrders', 'onOpenSweep'];
  var triggers = ScriptApp.getProjectTriggers();
  var n = 0;
  for (var i = 0; i < triggers.length; i++) {
    if (fns.indexOf(triggers[i].getHandlerFunction()) >= 0) { ScriptApp.deleteTrigger(triggers[i]); n++; }
  }
  SpreadsheetApp.getUi().alert('자동 완료처리 끔\n\n삭제된 자동 트리거: ' + n + '개');
}

// ──────────────────────────────────────
// 빈 행 정리
// ──────────────────────────────────────
function cleanEmptyRows() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('신규주문');
  if (!sheet) return;
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;
  var col = detectColumns(sheet);
  var data = sheet.getRange(2, 1, lastRow - 1, col.totalCols).getValues();
  var deleteCount = 0;
  for (var i = data.length - 1; i >= 0; i--) {
    if (!data[i][0] || String(data[i][0]).trim() === '') {
      sheet.deleteRow(i + 2);
      deleteCount++;
    }
  }
  Logger.log('빈 행 ' + deleteCount + '개 삭제');
}

// ──────────────────────────────────────
// 유틸리티
// ──────────────────────────────────────
function getHeaders() {
  return [
    '주문번호','접수시간','주문상태','송금일시','주문수량','송금금액',
    '입금내역','DMAX지갑','주문자이름','주문자전화',
    '수령인이름','수령인전화','우편번호','주소',
    '배송요청','택배사','운송장번호','발송날짜','추천인','오류사유'
  ];
}

function setupCourierDropdown(sheet) {
  var col = detectColumns(sheet);
  var courierList = ['CJ대한통운', '롯데택배', '한진택배', '우체국', '로젠택배', '직접전달'];
  var rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(courierList, true)
    .setAllowInvalid(false)
    .build();
  var colLetter = col.version === 18 ? 'P' : 'O';
  sheet.getRange(colLetter + '2:' + colLetter + '1000').setDataValidation(rule);
}

function setupSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('신규주문');
  if (!sheet) {
    sheet = ss.insertSheet('신규주문');
    sheet.appendRow(getHeaders());
    sheet.setFrozenRows(1);
  }
  setupCourierDropdown(sheet);
  Logger.log('설정 완료');
}

function createTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'onEdit') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('onEdit')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();
  Logger.log('트리거 생성 완료');
}

// ──────────────────────────────────────
// ★ 밀린 행 복구 ★
// ──────────────────────────────────────
function fixMisalignedRows() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('신규주문');
  if (!sheet) return;
  
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;
  
  var data = sheet.getRange(2, 1, lastRow - 1, 18).getValues();
  var fixedCount = 0;
  
  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    if (!row[0]) continue;
    
    var val5 = String(row[5] || '').trim();
    var val8 = String(row[8] || '').trim();
    
    var isMisaligned = false;
    if (val5.indexOf('0x') === 0) isMisaligned = true;
    if (val8.match(/^010-\d{4}-\d{4}$/)) isMisaligned = true;
    
    if (!isMisaligned) continue;
    
    var fixedRow = [];
    fixedRow.push(row[0]);
    fixedRow.push(row[1]);
    fixedRow.push(row[2]);
    fixedRow.push(row[3]);
    
    var payAmount = parseFloat(row[4]) || 0;
    var qty = Math.floor(payAmount / 10);
    fixedRow.push(qty);
    
    for (var c = 4; c <= 16; c++) {
      fixedRow.push(row[c] !== undefined ? row[c] : '');
    }
    
    sheet.getRange(i + 2, 1, 1, 18).setValues([fixedRow]);
    fixedCount++;
    Logger.log('행 ' + (i + 2) + ' 복구: ' + row[0] + ', 수량=' + qty);
  }
  
  Logger.log('=== 총 ' + fixedCount + '건 복구 완료 ===');
}

// ──────────────────────────────────────
// ★ 완료 시트 운송장번호 복구 ★
// ──────────────────────────────────────
function fixTrackingNumbers() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('완료');
  if (!sheet || sheet.getLastRow() <= 1) { Logger.log('완료 시트 없음'); return; }
  
  var col = detectColumns(sheet);
  var trackCol1 = col.tracking + 1;
  var lastRow = sheet.getLastRow();
  var fixedCount = 0;
  
  for (var r = 2; r <= lastRow; r++) {
    var cell = sheet.getRange(r, trackCol1);
    var val = cell.getValue();
    var display = cell.getDisplayValue();
    
    if (val instanceof Date || String(val) === 'Invalid Date' || display === 'Invalid Date') {
      Logger.log('행 ' + r + ': 운송장 깨짐 (val=' + val + ', display=' + display + ')');
      cell.setNumberFormat('@');
      if (display && display !== 'Invalid Date') {
        cell.setValue(display);
      }
      fixedCount++;
    } else if (val && typeof val === 'number') {
      cell.setNumberFormat('@').setValue(String(val).replace(/\.0$/, ''));
      fixedCount++;
    }
  }
  
  sheet.getRange(2, trackCol1, lastRow - 1, 1).setNumberFormat('@');
  
  Logger.log('=== ' + fixedCount + '건 운송장번호 복구 완료 ===');
}

// ──────────────────────────────────────
// 진단용
// ──────────────────────────────────────
function diagnosRows() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('신규주문');
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  
  Logger.log('=== 헤더 ===');
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  for (var h = 0; h < headers.length; h++) {
    Logger.log('  [' + h + '] ' + headers[h]);
  }
  
  var startRow = Math.max(2, lastRow - 4);
  Logger.log('');
  Logger.log('=== 행 ' + startRow + '~' + lastRow + ' ===');
  
  for (var r = startRow; r <= lastRow; r++) {
    var row = sheet.getRange(r, 1, 1, lastCol).getValues()[0];
    Logger.log('--- 행 ' + r + ' ---');
    Logger.log('  [0] 주문번호: ' + row[0]);
    Logger.log('  [3] 송금일시: ' + row[3]);
    Logger.log('  [4] 주문수량: ' + row[4]);
    Logger.log('  [5] 송금금액: ' + row[5]);
    Logger.log('  [6] 입금내역: ' + String(row[6]).substring(0, 30));
    Logger.log('  [8] 주문자이름: ' + row[8]);
    Logger.log('  [15] 택배사: ' + row[15]);
    Logger.log('  [16] 운송장번호: ' + row[16]);
  }
}

function checkSheet() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('신규주문');
  var lastCol = sheet.getLastColumn();
  var lastRow = sheet.getLastRow();
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  Logger.log('열 수: ' + lastCol);
  Logger.log('행 수: ' + lastRow);
  Logger.log('헤더: ' + headers.join(' | '));
  Logger.log('감지 버전: ' + detectColumns(sheet).version + '열 구조');
}

// ──────────────────────────────────────
// 택배사별 출력 시트
// ──────────────────────────────────────
function generateCourierSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var srcSheet = ss.getSheetByName('완료');
  
  if (!srcSheet || srcSheet.getLastRow() <= 1) {
    SpreadsheetApp.getUi().alert('완료 시트에 데이터가 없습니다.');
    return;
  }
  
  var col = detectColumns(srcSheet);
  var data = srcSheet.getDataRange().getValues();
  var grouped = {};
  
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (!row[0]) continue;
    
    var courier = String(row[col.courier] || '').trim();
    var trackingRaw = row[col.tracking];
    
    if (!courier && String(trackingRaw).trim() === '공장배송') courier = '공장배송';
    if (!courier) courier = '기타';
    
    var rawPostcode = String(row[col.postcode] || '').trim();
    var rawAddr = String(row[col.address] || '').trim();
    var postcode = '', address = '';
    
    var m = rawPostcode.match(/^(\d{5})\s+(.+)$/);
    if (m) { postcode = m[1]; address = m[2]; }
    else if (rawPostcode.match(/^\d{4,5}(\.0)?$/)) {
      postcode = rawPostcode.replace(/\.0$/, '');
      while (postcode.length < 5) postcode = '0' + postcode;
      address = rawAddr;
    } else { postcode = rawPostcode.replace(/\.0$/, ''); address = rawAddr; }
    
    var tracking = '';
    if (trackingRaw && String(trackingRaw).trim() !== '공장배송') {
      tracking = String(trackingRaw).replace(/\.0$/, '').trim();
      if (tracking.indexOf('E') !== -1 || tracking.indexOf('e') !== -1)
        tracking = String(Number(trackingRaw).toFixed(0));
    }
    
    var quantity = (col.orderQty >= 0) ? (parseInt(row[col.orderQty]) || 0) : 0;
    var amount = parseFloat(row[col.payAmount]) || 0;
    if (quantity === 0 && amount > 0) quantity = Math.floor(amount / UNIT_PRICE);
    
    var payType = decidePayType(quantity, amount);
    
    if (!grouped[courier]) grouped[courier] = [];
    grouped[courier].push({
      orderNumber: row[0],
      receiverName: String(row[col.receiverName] || '').trim(),
      receiverPhone: String(row[col.receiverPhone] || '').trim(),
      postcode: postcode, address: address,
      deliveryNote: String(row[col.deliveryNote] || '').trim(),
      tracking: tracking, quantity: quantity, payType: payType,
      amount: amount, shippingDate: row[col.shippingDate] || ''
    });
  }
  
  var outSheet = ss.getSheetByName('택배출력');
  if (outSheet) outSheet.clear();
  else outSheet = ss.insertSheet('택배출력');
  
  var currentRow = 1;
  var courierOrder = ['한진택배','CJ대한통운','롯데택배','우체국','로젠택배','공장배송','직접전달','기타'];
  var sortedKeys = [];
  for (var k = 0; k < courierOrder.length; k++) {
    if (grouped[courierOrder[k]]) sortedKeys.push(courierOrder[k]);
  }
  for (var key in grouped) {
    if (sortedKeys.indexOf(key) === -1) sortedKeys.push(key);
  }
  
  for (var s = 0; s < sortedKeys.length; s++) {
    var cn = sortedKeys[s];
    var ords = grouped[cn];
    if (cn === '공장배송' || cn === '직접전달')
      currentRow = writeFactorySection(outSheet, currentRow, cn, ords);
    else
      currentRow = writeCourierSection(outSheet, currentRow, cn, ords);
    currentRow += 1;
  }
  
  outSheet.setColumnWidth(1,140); outSheet.setColumnWidth(2,80);
  outSheet.setColumnWidth(3,120); outSheet.setColumnWidth(4,70);
  outSheet.setColumnWidth(5,300); outSheet.setColumnWidth(6,50);
  outSheet.setColumnWidth(7,60);  outSheet.setColumnWidth(8,180);
  outSheet.setColumnWidth(9,90);
  ss.setActiveSheet(outSheet);
  SpreadsheetApp.getUi().alert('택배출력 시트 생성 완료\n' + sortedKeys.join(', '));
}

function writeCourierSection(sheet, startRow, courierName, orders) {
  var row = startRow;
  sheet.getRange(row,1).setValue('📦 '+courierName+' ('+orders.length+'건)');
  sheet.getRange(row,1,1,9).merge();
  sheet.getRange(row,1).setFontWeight('bold').setFontSize(12).setBackground('#e8f5e9').setFontColor('#2e7d32');
  row++;
  var h = ['운송장번호','받는분','전화번호','우편번호','주소','수량','운임','배송메모','발송일'];
  sheet.getRange(row,1,1,h.length).setValues([h]);
  sheet.getRange(row,1,1,h.length).setFontWeight('bold').setBackground('#c8e6c9').setHorizontalAlignment('center').setBorder(true,true,true,true,true,true);
  row++;
  for (var i=0;i<orders.length;i++) {
    var o=orders[i]; var ds='';
    if(o.shippingDate){try{ds=Utilities.formatDate(new Date(o.shippingDate),'Asia/Seoul','yyyy-MM-dd');}catch(e){ds=String(o.shippingDate);}}
    sheet.getRange(row,1,1,9).setValues([[o.tracking,o.receiverName,o.receiverPhone,o.postcode,o.address,o.quantity,o.payType,o.deliveryNote,ds]]);
    sheet.getRange(row,1).setNumberFormat('@'); sheet.getRange(row,4).setNumberFormat('@');
    row++;
  }
  if(orders.length>0) sheet.getRange(startRow+2,1,orders.length,9).setBorder(true,true,true,true,true,true,'#bdbdbd',SpreadsheetApp.BorderStyle.SOLID);
  return row;
}

function writeFactorySection(sheet, startRow, courierName, orders) {
  var row = startRow;
  var emoji = courierName==='공장배송'?'🏭':'🤝';
  sheet.getRange(row,1).setValue(emoji+' '+courierName+' ('+orders.length+'건)');
  sheet.getRange(row,1,1,8).merge();
  sheet.getRange(row,1).setFontWeight('bold').setFontSize(12).setBackground('#fff3e0').setFontColor('#e65100');
  row++;
  var h=['받는분','전화번호','우편번호','주소','수량','운임','배송메모','발송일'];
  sheet.getRange(row,1,1,h.length).setValues([h]);
  sheet.getRange(row,1,1,h.length).setFontWeight('bold').setBackground('#ffe0b2').setHorizontalAlignment('center').setBorder(true,true,true,true,true,true);
  row++;
  for(var i=0;i<orders.length;i++){
    var o=orders[i]; var ds='';
    if(o.shippingDate){try{ds=Utilities.formatDate(new Date(o.shippingDate),'Asia/Seoul','yyyy-MM-dd');}catch(e){ds=String(o.shippingDate);}}
    sheet.getRange(row,1,1,8).setValues([[o.receiverName,o.receiverPhone,o.postcode,o.address,o.quantity,o.payType,o.deliveryNote,ds]]);
    sheet.getRange(row,3).setNumberFormat('@'); row++;
  }
  if(orders.length>0) sheet.getRange(startRow+2,1,orders.length,8).setBorder(true,true,true,true,true,true,'#bdbdbd',SpreadsheetApp.BorderStyle.SOLID);
  return row;
}

// ──────────────────────────────────────
// ★ 스테이킹 조회 (지갑추적 시트에서 지갑주소로 조회) ★
//   100 USDT 스테이킹 당 미네랄 1개 주문 가능
//   반환: staking(스테이킹금액), allowedQty(주문가능), orderedQty(주문완료), remainingQty(추가주문가능)
// ──────────────────────────────────────
var _ZGT_CACHE = null;  // 지갑추적 시트 요청당 1회 읽기 캐시 (실행마다 초기화됨)
function getStakingInfo(walletAddr) {
  var wallet = String(walletAddr || '').trim().toLowerCase();
  if (!wallet || wallet.indexOf('0x') !== 0) return null;

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  // ★ 성능: 지갑추적 시트를 요청당 '한 번만' 읽어 캐시.
  //   (주문 많은 조회자가 여러 지갑을 조회해도 시트를 반복해서 읽지 않아 타임아웃 방지)
  // 지갑추적 열: A지갑주소 B주문자이름 C최초등록일 D총주문횟수 E총주문수량
  //             F총송금금액 G스테이킹금액 H주문가능수량 I잔여수량 J상태 K최근주문일
  if (!_ZGT_CACHE) {
    var zs = ss.getSheetByName('지갑추적');
    if (!zs || zs.getLastRow() <= 1) _ZGT_CACHE = { data: [], disp: [] };
    else _ZGT_CACHE = { data: zs.getDataRange().getValues(), disp: zs.getDataRange().getDisplayValues() };
  }
  var data = _ZGT_CACHE.data;
  var disp = _ZGT_CACHE.disp;
  if (data.length <= 1) return { found: false };

  for (var i = 1; i < data.length; i++) {
    var rowWallet = String(disp[i][0] || '').trim().toLowerCase();
    if (rowWallet !== wallet) continue;

    var staking = parseFloat(String(data[i][6]).replace(/[^0-9.]/g, '')) || 0;    // G: 스테이킹금액
    var orderedQty = parseInt(data[i][4]) || 0;                                   // E: 총주문수량
    var allowedQty = parseInt(data[i][7]);                                        // H: 주문가능수량
    if (isNaN(allowedQty)) allowedQty = allowedQtyCalc(staking, data[i][2]);      // (없으면 프로모션+최초등록일 반영 계산)
    var remainingQty = parseInt(data[i][8]);                                      // I: 잔여수량
    if (isNaN(remainingQty)) remainingQty = allowedQty - orderedQty;              // (없으면 계산)

    // K열(인덱스 10): 최근주문일 (Date/문자열 모두 대응)
    var lastRaw = data[i][10];
    var lastOrderDate = '';
    if (lastRaw instanceof Date) {
      lastOrderDate = Utilities.formatDate(lastRaw, 'Asia/Seoul', 'yyyy-MM-dd');
    } else if (lastRaw) {
      lastOrderDate = String(disp[i][10] || '').trim();
    }

    return {
      found: true,
      wallet: String(disp[i][0] || '').trim(),
      ordererName: String(data[i][1] || '').trim(),   // B: 주문자이름
      staking: staking,
      allowedQty: allowedQty,
      orderedQty: orderedQty,
      remainingQty: remainingQty,
      lastOrderDate: lastOrderDate
    };
  }
  return { found: false };
}

// ──────────────────────────────────────
// ★ 지갑 주소 추적 시트 ★
// ──────────────────────────────────────
function getWalletHeaders() {
  return ['지갑주소', '주문자이름', '최초등록일', '총주문횟수', '총주문수량', '총송금금액', '스테이킹금액', '주문가능수량', '잔여수량', '상태', '최근주문일'];
}

function getWalletDetailHeaders() {
  return ['지갑주소', '주문번호', '주문일시', '주문자이름', '주문수량', '송금금액', 'TxID'];
}

function updateWalletTracking(walletAddr, ordererName, qty, amount, timestamp, payProof) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  var summarySheet = ss.getSheetByName('지갑추적');
  if (!summarySheet) {
    summarySheet = ss.insertSheet('지갑추적');
    summarySheet.appendRow(getWalletHeaders());
    summarySheet.setFrozenRows(1);
    summarySheet.getRange(1, 1, 1, 11).setFontWeight('bold').setBackground('#e8f5e9');
    setWalletColumnWidths(summarySheet);
  }
  
  var wallet = walletAddr.trim().toLowerCase();
  
  var summaryData = summarySheet.getDataRange().getDisplayValues();
  var foundRow = -1;
  for (var i = 1; i < summaryData.length; i++) {
    if (String(summaryData[i][0] || '').trim().toLowerCase() === wallet) {
      foundRow = i + 1;
      break;
    }
  }
  
  if (foundRow > 0) {
    var prevCount = parseInt(summarySheet.getRange(foundRow, 4).getValue()) || 0;
    var prevQty = parseInt(summarySheet.getRange(foundRow, 5).getValue()) || 0;
    var prevAmount = parseFloat(summarySheet.getRange(foundRow, 6).getValue()) || 0;
    
    var newQty = prevQty + qty;
    
    summarySheet.getRange(foundRow, 2).setValue(ordererName);
    summarySheet.getRange(foundRow, 4).setValue(prevCount + 1);
    summarySheet.getRange(foundRow, 5).setValue(newQty);
    summarySheet.getRange(foundRow, 6).setValue(prevAmount + amount);
    summarySheet.getRange(foundRow, 11).setValue(timestamp);
  } else {
    var newRowNum = summarySheet.getLastRow() + 1;
    summarySheet.getRange(newRowNum, 1, 1, 7).setValues([[
      walletAddr, ordererName, timestamp, 1, qty, amount, 0
    ]]);
    summarySheet.getRange(newRowNum, 8).setFormula(allowedQtyFormula(newRowNum));
    summarySheet.getRange(newRowNum, 9).setFormula('=H' + newRowNum + '-E' + newRowNum);
    summarySheet.getRange(newRowNum, 10).setFormula('=IF(G' + newRowNum + '=0,"미설정",IF(E' + newRowNum + '>H' + newRowNum + ',"초과","정상"))');
    summarySheet.getRange(newRowNum, 11).setValue(timestamp);
    summarySheet.getRange(newRowNum, 7).setNumberFormat('#,##0');
    
    var richText = SpreadsheetApp.newRichTextValue()
      .setText(walletAddr)
      .setLinkUrl('https://bscscan.com/address/' + walletAddr)
      .build();
    summarySheet.getRange(newRowNum, 1).setRichTextValue(richText);
  }
  
  var detailSheet = ss.getSheetByName('지갑주문내역');
  if (!detailSheet) {
    detailSheet = ss.insertSheet('지갑주문내역');
    detailSheet.appendRow(getWalletDetailHeaders());
    detailSheet.setFrozenRows(1);
    detailSheet.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#e3f2fd');
    detailSheet.setColumnWidth(1, 380);
    detailSheet.setColumnWidth(2, 160);
    detailSheet.setColumnWidth(3, 150);
    detailSheet.setColumnWidth(4, 100);
    detailSheet.setColumnWidth(5, 80);
    detailSheet.setColumnWidth(6, 100);
    detailSheet.setColumnWidth(7, 380);
  }
  
  var orderNum = 'ORN' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyMMddHHmmss') + Math.floor(Math.random() * 900 + 100);
  
  detailSheet.appendRow([
    walletAddr,
    orderNum,
    timestamp,
    ordererName,
    qty,
    amount,
    payProof || ''
  ]);
}

function buildWalletTracking() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  var existingStaking = {};
  var oldSheet = ss.getSheetByName('지갑추적');
  if (oldSheet && oldSheet.getLastRow() > 1) {
    var oldData = oldSheet.getDataRange().getValues();
    for (var o = 1; o < oldData.length; o++) {
      var addr = String(oldData[o][0] || '').trim().toLowerCase();
      var staking = parseFloat(oldData[o][6]) || 0;
      if (addr && staking > 0) {
        existingStaking[addr] = staking;
      }
    }
  }
  
  var summarySheet = oldSheet;
  if (summarySheet) {
    summarySheet.clear();
    summarySheet.clearConditionalFormatRules();
  }
  else summarySheet = ss.insertSheet('지갑추적');
  summarySheet.appendRow(getWalletHeaders());
  summarySheet.setFrozenRows(1);
  summarySheet.getRange(1, 1, 1, 11).setFontWeight('bold').setBackground('#e8f5e9');
  
  var detailSheet = ss.getSheetByName('지갑주문내역');
  if (detailSheet) detailSheet.clear();
  else detailSheet = ss.insertSheet('지갑주문내역');
  detailSheet.appendRow(getWalletDetailHeaders());
  detailSheet.setFrozenRows(1);
  detailSheet.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#e3f2fd');
  
  var wallets = {};
  var sheetNames = ['신규주문', '완료'];
  for (var s = 0; s < sheetNames.length; s++) {
    var sheet = ss.getSheetByName(sheetNames[s]);
    if (!sheet || sheet.getLastRow() <= 1) continue;
    var col = detectColumns(sheet);
    var data = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (!row[0]) continue;
      var walletAddr = String(row[col.dmaxWallet] || '').trim();
      if (!walletAddr || walletAddr.indexOf('0x') !== 0) continue;
      var walletKey = walletAddr.toLowerCase();
      var orderNum = row[0];
      var orderTime = row[1];
      var ordererName = row[col.ordererName] || '';
      var qty = parseInt(row[col.orderQty >= 0 ? col.orderQty : col.payAmount]) || 0;
      var amount = parseFloat(row[col.payAmount]) || 0;
      var txid = row[col.payProof] || '';
      var parentOrder = orderNum.replace(/-\d+$/, '');
      if (!wallets[walletKey]) {
        wallets[walletKey] = {
          address: walletAddr, name: ordererName,
          firstDate: orderTime, lastDate: orderTime,
          orders: {}, totalQty: 0, totalAmount: 0, details: []
        };
      }
      var w = wallets[walletKey];
      if (ordererName) w.name = ordererName;
      if (orderTime && orderTime < w.firstDate) w.firstDate = orderTime;
      if (orderTime && orderTime > w.lastDate) w.lastDate = orderTime;
      w.totalQty += qty;
      if (!w.orders[parentOrder]) { w.orders[parentOrder] = true; w.totalAmount += amount; }
      w.details.push([walletAddr, orderNum, orderTime, ordererName, qty, amount, txid]);
    }
  }
  
  var walletKeys = Object.keys(wallets);
  var detailRows = [];
  
  for (var k = 0; k < walletKeys.length; k++) {
    var w = wallets[walletKeys[k]];
    var orderCount = Object.keys(w.orders).length;
    var staking = existingStaking[walletKeys[k]] || 0;
    var rowNum = k + 2;
    
    summarySheet.getRange(rowNum, 1, 1, 7).setValues([[
      w.address, w.name, w.firstDate, orderCount, w.totalQty, w.totalAmount, staking
    ]]);
    
    summarySheet.getRange(rowNum, 8).setFormula(allowedQtyFormula(rowNum));
    summarySheet.getRange(rowNum, 9).setFormula('=H' + rowNum + '-E' + rowNum);
    summarySheet.getRange(rowNum, 10).setFormula('=IF(G' + rowNum + '=0,"미설정",IF(E' + rowNum + '>H' + rowNum + ',"초과","정상"))');
    summarySheet.getRange(rowNum, 11).setValue(w.lastDate);
    
    if (w.address.indexOf('0x') === 0) {
      var rt = SpreadsheetApp.newRichTextValue()
        .setText(w.address)
        .setLinkUrl('https://bscscan.com/address/' + w.address)
        .build();
      summarySheet.getRange(rowNum, 1).setRichTextValue(rt);
    }
    
    for (var d = 0; d < w.details.length; d++) {
      detailRows.push(w.details[d]);
    }
  }
  
  if (walletKeys.length > 0) {
    summarySheet.getRange(2, 7, walletKeys.length, 1).setNumberFormat('#,##0');
  }
  
  if (detailRows.length > 0) {
    detailSheet.getRange(2, 1, detailRows.length, 7).setValues(detailRows);
  }
  
  applyWalletConditionalFormatting(summarySheet);
  
  setWalletColumnWidths(summarySheet);
  detailSheet.setColumnWidth(1, 380); detailSheet.setColumnWidth(2, 160);
  detailSheet.setColumnWidth(3, 150); detailSheet.setColumnWidth(4, 100);
  detailSheet.setColumnWidth(5, 80);  detailSheet.setColumnWidth(6, 100);
  detailSheet.setColumnWidth(7, 380);
  
  Logger.log('=== 지갑추적 완료: ' + walletKeys.length + '개 지갑, ' + detailRows.length + '건 주문 ===');
}

function applyWalletConditionalFormatting(sheet) {
  var rules = [];

  // ★ 범위를 데이터 전체 행에 맞춤 (시트가 1000행을 넘어도 색이 빠지지 않도록)
  var endRow = Math.max(sheet.getMaxRows(), sheet.getLastRow() + 100);
  var rowRange = 'A2:K' + endRow;   // 행 전체(초과·미설정 색)
  var walletRange = 'A2:A' + endRow; // 지갑주소 열(프로모션 보라색)

  var overRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$J2="초과"')
    .setBackground('#ffcdd2')
    .setFontColor('#b71c1c')
    .setRanges([sheet.getRange(rowRange)])
    .build();
  rules.push(overRule);

  var unsetRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$J2="미설정"')
    .setBackground('#fff8e1')
    .setFontColor('#e65100')
    .setRanges([sheet.getRange(rowRange)])
    .build();
  rules.push(unsetRule);

  // 🎁 프로모션 "적용" 지갑 → 지갑주소 보라색 강조
  //   ★ 조건부서식은 다른 시트를 참조할 수 없으므로, 제외명단/날짜 판정이 모두 녹아있는
  //     H열(주문가능수량)을 이용: "H가 옛기준(FLOOR(G/100))보다 크다 = 실제로 2배 보너스가 붙었다"
  //   조건: 스테이킹 1,000 USDT 이상 AND H열 > FLOOR(G/100) (= 보너스 적용된 지갑)
  //   → 제외명단·10/17 이전 지갑은 H에 보너스가 없어 자동으로 색이 안 들어감
  //   → 초과 지갑은 위의 빨강 규칙이 먼저 적용되어 빨강 유지
  if (PROMO_ACTIVE) {
    var promoRule = SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($G2>=1000,$H2>FLOOR($G2/100))')
      .setBackground('#e1bee7')
      .setFontColor('#4a148c')
      .setBold(true)
      .setRanges([sheet.getRange(walletRange)])
      .build();
    rules.push(promoRule);
  }

  sheet.setConditionalFormatRules(rules);
}

// ============================================================
// 🎁 프로모션 제외 명단 자동 수집
//   10/17 이전에 "주문 이력"이 있는 지갑주소를 '프로모션제외' 시트에 모음.
//   (10/17 이전 "스테이킹만" 한 지갑은 DMAX 목록에서 A열에 직접 추가하세요)
//   기존에 수동으로 넣어둔 주소는 지우지 않고 유지(새 주소만 추가).
// ============================================================
function buildPromoExclusionList() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var start = promoStartDate();
  var found = {};  // key: 소문자 주소, value: {addr, name, firstDate}

  var sheetNames = ['신규주문', '완료'];
  for (var s = 0; s < sheetNames.length; s++) {
    var sheet = ss.getSheetByName(sheetNames[s]);
    if (!sheet || sheet.getLastRow() <= 1) continue;
    var col = detectColumns(sheet);
    var data = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (!row[0]) continue;
      var addr = String(row[col.dmaxWallet] || '').trim();
      if (!addr || addr.indexOf('0x') !== 0) continue;
      var t = row[1] ? new Date(row[1]) : null;
      if (!t || isNaN(t.getTime())) continue;
      if (t < start) {                       // 10/17 이전 주문
        var key = addr.toLowerCase();
        if (!found[key] || t < found[key].firstDate) {
          found[key] = { addr: addr, name: String(row[col.ordererName] || '').trim(), firstDate: t };
        }
      }
    }
  }

  // '프로모션제외' 시트 준비 (없으면 생성)
  var ex = ss.getSheetByName(PROMO_EXCLUDE_SHEET);
  if (!ex) {
    ex = ss.insertSheet(PROMO_EXCLUDE_SHEET);
    ex.appendRow(['지갑주소', '주문자이름', '제외사유', '첫주문일(참고)']);
    ex.setFrozenRows(1);
    ex.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#ede7f6');
    ex.setColumnWidth(1, 380);
    ex.setColumnWidth(3, 150);
    ex.setColumnWidth(4, 150);
  }

  // 이미 명단에 있는 주소(수동 포함) 수집 → 중복 추가 방지
  var existing = {};
  if (ex.getLastRow() > 1) {
    var cur = ex.getRange(2, 1, ex.getLastRow() - 1, 1).getValues();
    for (var r = 0; r < cur.length; r++) {
      var a = String(cur[r][0] || '').trim().toLowerCase();
      if (a) existing[a] = true;
    }
  }

  // 새로 발견된 (10/17 이전 주문) 지갑만 추가
  var added = 0;
  var keys = Object.keys(found);
  for (var k = 0; k < keys.length; k++) {
    if (existing[keys[k]]) continue;
    var f = found[keys[k]];
    var ds = Utilities.formatDate(f.firstDate, 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
    ex.appendRow([f.addr, f.name, '10/17 이전 주문', ds]);
    added++;
  }

  try {
    SpreadsheetApp.getUi().alert(
      '프로모션 제외명단 갱신 완료\n\n' +
      '새로 추가된(10/17 이전 주문) 지갑: ' + added + '개\n' +
      '전체 제외명단: ' + (ex.getLastRow() - 1) + '개\n\n' +
      '※ 10/17 이전 "스테이킹만" 한 지갑은\n   DMAX 목록에서 이 시트 A열에 직접 붙여넣으세요.\n' +
      '※ 명단 수정 후 "지갑 상태 재계산"을 한 번 돌리면\n   색/주문가능수량에 반영됩니다.'
    );
  } catch (e) { /* 메뉴 UI 없이 실행된 경우 무시 */ }

  Logger.log('=== 프로모션 제외명단: 신규 ' + added + '개 추가, 전체 ' + (ex.getLastRow() - 1) + '개 ===');
}

function setWalletColumnWidths(sheet) {
  sheet.setColumnWidth(1, 380);
  sheet.setColumnWidth(2, 100);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 90);
  sheet.setColumnWidth(5, 90);
  sheet.setColumnWidth(6, 100);
  sheet.setColumnWidth(7, 120);
  sheet.setColumnWidth(8, 100);
  sheet.setColumnWidth(9, 90);
  sheet.setColumnWidth(10, 80);
  sheet.setColumnWidth(11, 130);
}

function recalcWalletStatus() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('지갑추적');
  if (!sheet || sheet.getLastRow() <= 1) return;
  
  var lastRow = sheet.getLastRow();
  var updated = 0;
  
  for (var r = 2; r <= lastRow; r++) {
    sheet.getRange(r, 7).setNumberFormat('#,##0');
    sheet.getRange(r, 8).setFormula(allowedQtyFormula(r));
    sheet.getRange(r, 9).setFormula('=H' + r + '-E' + r);
    sheet.getRange(r, 10).setFormula('=IF(G' + r + '=0,"미설정",IF(E' + r + '>H' + r + ',"초과","정상"))');
    updated++;
  }
  
  applyWalletConditionalFormatting(sheet);
  
  Logger.log('=== ' + updated + '건 수식/서식 재적용 완료 ===');
}

// ──────────────────────────────────────
// 메뉴
// ──────────────────────────────────────
// ============================================================
// 🛟 유실 주문 복구 — 백업 시트와 TxID로 대조
//   백업에는 있는데 메인(신규주문·완료·오주문·수기주문·기타발송)에 없는 주문을 찾아
//   '복구확인' 시트에 모음. (직접 신규주문에 넣지 않고 검토 후 옮기도록 안전 처리)
//
//   [사용 전 1회 설정] 아래 BACKUP_SHEET_ID 에 '백업 스프레드시트' ID 입력
//     백업 스프레드시트를 열면 주소창이
//       https://docs.google.com/spreadsheets/d/①여기긴문자열①/edit
//     ①~① 부분을 복사해 붙여넣으세요.
// ============================================================
var BACKUP_SHEET_ID = '1ItYC87P53zGswnFoAiVMdxhmmoxWj6cIUcy7Ohpwct4';

// TxID 정규화 (bscscan URL 접두어 제거 + 소문자)
function _normTx(v) {
  var t = String(v || '').trim();
  var m = t.match(/\/tx\/([0-9a-fA-Fx]+)/);
  if (m) t = m[1];
  return t.toLowerCase();
}

function recoverLostOrders() {
  var ui = SpreadsheetApp.getUi();
  if (!BACKUP_SHEET_ID || BACKUP_SHEET_ID.indexOf('여기에') === 0) {
    ui.alert('먼저 코드 상단의 BACKUP_SHEET_ID 에\n백업 스프레드시트 ID를 넣어주세요.\n\n(백업 시트 주소창 /d/ 와 /edit 사이의 긴 문자열)');
    return;
  }

  var mainSS = SpreadsheetApp.getActiveSpreadsheet();

  // 1) 백업 읽기 → TxID별로 주문 1건(부모주문) 대표행 수집
  var bSS;
  try { bSS = SpreadsheetApp.openById(BACKUP_SHEET_ID); }
  catch (e) { ui.alert('백업 스프레드시트를 열 수 없습니다.\nID를 확인해주세요.\n\n' + e); return; }
  var bSheet = bSS.getSheetByName('신규주문');
  if (!bSheet || bSheet.getLastRow() <= 1) { ui.alert('백업 \'신규주문\' 시트에 데이터가 없습니다.'); return; }

  // 백업 열(17컬럼): 0주문번호 1주문일시 2상태 3송금일자 4결제금액 5TxID 6DMAX지갑
  //   7주문자 8주문자전화 9받는분 10받는분전화 11우편번호 12주소 13배송메모 14택배사 15운송장 16발송날짜
  var B = { orderNum:0, timestamp:1, status:2, payDate:3, payAmount:4, payProof:5, dmaxWallet:6,
            ordererName:7, ordererPhone:8, receiverName:9, receiverPhone:10,
            postcode:11, address:12, deliveryNote:13 };
  var bData = bSheet.getRange(2, 1, bSheet.getLastRow() - 1, 17).getValues();

  var bOrders = [];          // {tx, parent, row}
  var seenParent = {};
  var txSet = {};
  for (var j = 0; j < bData.length; j++) {
    var r = bData[j];
    var tx = _normTx(r[B.payProof]);
    var name = String(r[B.ordererName] || '').trim();
    // 정상 주문만: 0x + 60자 이상 TxID, 주문자 존재
    if (tx.indexOf('0x') !== 0 || tx.length < 60 || !name) continue;
    var onum = String(r[B.orderNum] || '').trim();
    var parent = onum.replace(/-\d+$/, '') || tx;
    if (seenParent[parent]) continue;
    seenParent[parent] = true;
    bOrders.push({ tx: tx, parent: parent, row: r });
    txSet[tx] = true;
  }

  // 2) 메인의 '처리 시트'들을 전수 스캔 → 등장하는 TxID를 '존재함'으로 표시
  //    (지갑주문내역/지갑추적/택배출력은 제외 — 로그/파생 시트라서)
  var present = {};
  var mainSheetNames = ['신규주문', '완료', '오주문', '수기주문', '기타발송'];
  for (var s = 0; s < mainSheetNames.length; s++) {
    var sh = mainSS.getSheetByName(mainSheetNames[s]);
    if (!sh || sh.getLastRow() <= 1) continue;
    var vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
    for (var a = 0; a < vals.length; a++) {
      for (var b = 0; b < vals[a].length; b++) {
        var cell = vals[a][b];
        if (!cell) continue;
        var ctx = _normTx(cell);
        if (ctx.length >= 60 && txSet[ctx]) present[ctx] = true;
      }
    }
  }

  // 3) 백업엔 있는데 메인엔 없는 주문 = 유실 후보
  var missing = [];
  for (var m2 = 0; m2 < bOrders.length; m2++) {
    if (!present[bOrders[m2].tx]) missing.push(bOrders[m2]);
  }

  // 3-b) 수량 조회용: 지갑주문내역(TxID→총수량). 주문당 1회 기록되어 총수량이 들어있음.
  //   지갑주문내역 열: 0지갑 1주문번호 2주문일시 3주문자 4수량 5금액 6TxID
  var qtyByTx = {};
  var detail = mainSS.getSheetByName('지갑주문내역');
  if (detail && detail.getLastRow() > 1) {
    var dv = detail.getRange(2, 1, detail.getLastRow() - 1, detail.getLastColumn()).getValues();
    for (var q = 0; q < dv.length; q++) {
      var qtx = _normTx(dv[q][6]);
      var qq = parseInt(dv[q][4]) || 0;
      if (qtx && qq > 0) qtyByTx[qtx] = Math.max(qtyByTx[qtx] || 0, qq);
    }
  }

  // 4) '복구확인' 시트에 메인 18컬럼 형식으로 기록 — ★신규주문처럼 10병 단위 분할★
  var out = mainSS.getSheetByName('복구확인');
  if (out) out.clear();
  else out = mainSS.insertSheet('복구확인');
  out.appendRow(getHeaders());
  out.setFrozenRows(1);
  out.getRange(1, 1, 1, getHeaders().length).setFontWeight('bold').setBackground('#ffe0b2');

  var rows = [];
  for (var k = 0; k < missing.length; k++) {
    var b2 = missing[k].row;
    var parent = missing[k].parent;
    var tx = missing[k].tx;
    var amount = parseFloat(b2[B.payAmount]) || 0;

    // 총수량: 지갑주문내역 우선, 없으면 금액으로 추정(상품 $11/병)
    var totalQty = qtyByTx[tx] || 0;
    if (totalQty <= 0) totalQty = Math.max(1, Math.floor(amount / UNIT_PRICE));

    // 10병 단위 분할 (신규주문과 동일: 금액·TxID는 첫 줄에만)
    var chunks = [];
    var rem = totalQty;
    while (rem > 0) { var cq = Math.min(rem, 10); chunks.push(cq); rem -= cq; }

    for (var c = 0; c < chunks.length; c++) {
      var onum = (chunks.length === 1) ? parent : (parent + '-' + (c + 1));
      rows.push([
        onum, b2[B.timestamp], '복구', b2[B.payDate],
        chunks[c],                                   // 주문수량 (박스별)
        (c === 0) ? amount : '',                     // 송금금액 첫 줄만
        (c === 0) ? b2[B.payProof] : '',             // 입금내역(TxID) 첫 줄만
        b2[B.dmaxWallet], b2[B.ordererName], b2[B.ordererPhone],
        b2[B.receiverName], b2[B.receiverPhone], b2[B.postcode], b2[B.address],
        b2[B.deliveryNote], '', '', ''
      ]);
    }
  }

  if (rows.length) {
    out.getRange(2, 1, rows.length, getHeaders().length).setValues(rows);
    out.getRange(2, 7, rows.length, 1).setNumberFormat('@');   // 입금내역(TxID) 텍스트
    out.getRange(2, 13, rows.length, 1).setNumberFormat('@');  // 우편번호 텍스트
    setupCourierDropdown(out);                                  // 택배사 드롭다운 (신규주문과 동일)
  }

  mainSS.setActiveSheet(out);
  ui.alert(
    '유실주문 복구 검사 완료\n\n' +
    '백업에만 있고 메인에 없는 주문: ' + missing.length + '건\n\n' +
    '→ \'복구확인\' 시트에 정리했습니다.\n' +
    '내용을 확인하신 뒤, 실제 유실 주문이면\n신규주문 시트로 옮겨서 처리하세요.\n\n' +
    '※ 10병 단위로 분할되어 들어갑니다(박스당 한 줄).\n   수량은 지갑주문내역 기준이며, 없으면 금액으로 추정하니 확인하세요.\n※ 각 줄에 송장번호를 입력하면 신규주문처럼 완료로 넘어갑니다.'
  );
}

// 🎁 추천인(이벤트) 열을 신규주문·완료 시트의 19번째(S열)에 추가 (1회 실행)
function addReferrerColumn() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var done = [];
  ['신규주문', '완료'].forEach(function(nm) {
    var sh = ss.getSheetByName(nm);
    if (!sh) return;
    var lastCol = sh.getLastColumn();
    var headers = sh.getRange(1, 1, 1, Math.max(lastCol, 1)).getValues()[0];
    for (var i = 0; i < headers.length; i++) {
      if (String(headers[i] || '').trim() === '추천인') return; // 이미 있으면 skip
    }
    if (sh.getMaxColumns() < 19) sh.insertColumnsAfter(sh.getMaxColumns(), 19 - sh.getMaxColumns());
    // ★ S열에 이미 다른 열(예: 오류사유)이 있으면 덮어쓰지 않고 새 열을 끼워 넣음 → 기존 데이터 보존
    if (String(sh.getRange(1, 19).getValue() || '').trim() !== '') sh.insertColumnBefore(19);
    sh.getRange(1, 19).setValue('추천인').setFontWeight('bold').setBackground('#e8f5e9');
    done.push(nm);
  });
  SpreadsheetApp.getUi().alert('추천인 열 추가 완료\n\n적용 시트: ' + (done.length ? done.join(', ') : '없음(이미 있음)') +
    '\n위치: S열(19번째). 이제 신규 주문부터 추천인 이름이 저장됩니다.');
}

// 🛠 오류사유 열을 신규주문·완료·오주문 시트의 20번째(T열)에 추가 (1회 실행)
//   · 추천인(S열)과 자리가 겹치지 않도록 '오류사유'를 T열에 별도 확보
//   · 오주문 시트는 기존 S열(옛 사유)을 T열로 이관 (옛 데이터 보존)
function addErrorReasonColumn() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var done = [];
  var migrated = 0;
  ['신규주문', '완료', '오주문'].forEach(function(nm) {
    var sh = ss.getSheetByName(nm);
    if (!sh) return;
    var lastCol = sh.getLastColumn();
    var headers = sh.getRange(1, 1, 1, Math.max(lastCol, 1)).getValues()[0];
    for (var i = 0; i < headers.length; i++) {
      if (String(headers[i] || '').trim() === '오류사유') return; // 이미 있으면 skip
    }
    if (sh.getMaxColumns() < 20) sh.insertColumnsAfter(sh.getMaxColumns(), 20 - sh.getMaxColumns());
    sh.getRange(1, 20).setValue('오류사유').setFontWeight('bold').setBackground('#ffebee');

    // 오주문: 기존 S열(19번째) 사유 → T열(20번째)로 이관 (T가 비어있는 행만)
    if (nm === '오주문') {
      var lr = sh.getLastRow();
      if (lr > 1) {
        var sVals = sh.getRange(2, 19, lr - 1, 1).getValues();
        var tVals = sh.getRange(2, 20, lr - 1, 1).getValues();
        var out = [];
        for (var r = 0; r < sVals.length; r++) {
          var sv = String(sVals[r][0] || '').trim();
          var tv = String(tVals[r][0] || '').trim();
          if (!tv && sv) { out.push([sVals[r][0]]); migrated++; }
          else out.push([tVals[r][0]]);
        }
        sh.getRange(2, 20, out.length, 1).setValues(out);
      }
    }
    done.push(nm);
  });
  SpreadsheetApp.getUi().alert('오류사유 열 추가 완료\n\n' +
    '적용 시트: ' + (done.length ? done.join(', ') : '없음(이미 있음)') + '\n' +
    '위치: T열(20번째) = 오류사유\n\n' +
    (migrated ? ('· 오주문 기존 사유 ' + migrated + '건을 S열 → T열로 옮겼습니다.\n  (최근 신규주문에서 옮겨온 건은 S열에 추천인 이름이 있을 수 있으니, 오주문 시트의 최근 행만 한 번 확인해 주세요)\n\n') : '') +
    '· 이제 주문오류 사유는 T열(오류사유)에 적으면 고객 조회화면에 표시됩니다.\n' +
    '· 추천인은 S열 그대로 유지됩니다.');
}

// ══════════════════════════════════════════════════════════════
// 🎁 추천인배송 (이벤트) — 별도 시트로 독립 관리
//   · 신규주문은 평소대로 신규주문 → 완료 로 흐른다.
//   · 추천인 보상 배송은 '추천인배송' 시트에서 자기만의 송장·완료 흐름을 가진다.
//   · 완료 이동(moveStuckOrders)은 신규주문→완료만 건드리므로 이 시트는 절대 같이 안 넘어감.
//   · E/H열: 신규·기존 지갑 자동판정, J열: 스테이킹 자동조회, K열: 보상병수 자동계산(1,000불당 2병)
// ══════════════════════════════════════════════════════════════
var REFERRAL_SHEET = '추천인배송';

function getReferralHeaders_() {
  return [
    '접수시간', '연결주문번호', '신규주문자이름', '신규지갑주소', '신규여부',
    '추천인이름', '추천인지갑주소', '기주문자확인', '추천인총주문수량',
    '신규스테이킹금액', '보상병수',
    '추천인우편번호', '추천인받을주소', '추천인상세주소', '추천인연락처',
    '상태', '송장번호', '발송날짜', '비고'
  ];
}

function createReferralSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(REFERRAL_SHEET);
  if (!sh) sh = ss.insertSheet(REFERRAL_SHEET);
  var headers = getReferralHeaders_();
  sh.getRange(1, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setBackground('#fff3e0');
  sh.setFrozenRows(1);
  // 상태 드롭다운 (P열 = 16번째)
  var rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['보상대기', '스테이킹확인', '발송준비', '배송중', '완료', '보류'], true)
    .setAllowInvalid(true).build();
  sh.getRange(2, 16, Math.max(sh.getMaxRows() - 1, 1), 1).setDataValidation(rule);
  try {
    sh.setColumnWidth(4, 300);   // 신규지갑
    sh.setColumnWidth(7, 300);   // 추천인지갑
    sh.setColumnWidth(13, 240);  // 받을주소
  } catch (e) {}
  return sh;
}

// 메뉴용: 추천인배송 시트 생성/정비
function createReferralSheetMenu_() {
  var sh = createReferralSheet_();
  SpreadsheetApp.getUi().alert('추천인배송 시트 준비 완료\n\n' +
    '시트명: ' + REFERRAL_SHEET + '\n\n' +
    '· 주문서에서 추천인을 입력한 주문부터 이 시트에 한 줄씩 쌓입니다.\n' +
    '· E열(신규여부)·H열(기주문자확인): 지갑주소로 자동 판정\n' +
    '· J열(신규스테이킹금액): 지갑추적 시트에서 자동 조회 (스테이킹 확인 후 채워짐)\n' +
    '· K열(보상병수): 1,000불당 2병 자동계산\n' +
    '· 이 시트는 완료 이동과 무관 → 추천인 배송은 여기서 따로 처리하세요.');
}

// 특정 행에 자동판정/자동계산 수식 설정
function setReferralFormulas_(sh, r) {
  var zt = "'지갑추적'";
  sh.getRange(r, 5).setFormula(
    '=IF($D' + r + '="","",IFERROR(IF(VLOOKUP($D' + r + ',' + zt + '!$A:$D,4,FALSE)<=1,"✅신규","⚠️기존 "&VLOOKUP($D' + r + ',' + zt + '!$A:$D,4,FALSE)&"회"),"✅신규(미등록)"))'
  );
  sh.getRange(r, 8).setFormula(
    '=IF($G' + r + '="","",IFERROR("✅기존 "&VLOOKUP($G' + r + ',' + zt + '!$A:$D,4,FALSE)&"회","❌기록없음(기주문 아님)"))'
  );
  sh.getRange(r, 9).setFormula(
    '=IF($G' + r + '="","",IFERROR(VLOOKUP($G' + r + ',' + zt + '!$A:$E,5,FALSE),0))'
  );
  sh.getRange(r, 10).setFormula(
    '=IF($D' + r + '="","",IFERROR(VLOOKUP($D' + r + ',' + zt + '!$A:$G,7,FALSE),""))'
  );
  sh.getRange(r, 11).setFormula(
    '=IF($J' + r + '="","",FLOOR($J' + r + '/1000)*2)'
  );
}

// 주문 저장 시 호출: 추천인 정보가 있으면 추천인배송 시트에 보상 줄 1건 생성
function appendReferralReward(p, baseOrderNum, timestamp) {
  var refName = (p.referrer || '').trim();
  var refWallet = (p.referrerWallet || '').trim();
  // 추천인 정보가 사실상 없으면 생성하지 않음
  if (!refName && !refWallet) return;

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(REFERRAL_SHEET);
  if (!sh) sh = createReferralSheet_();

  var refPhone = (p.referrerPhone || '').trim();
  var refPost  = (p.referrerPostcode || '').trim();
  var refAddr  = (p.referrerAddr || '').trim();
  var refAddrD = (p.referrerAddrDetail || '').trim();

  var newWallet = (p.dmaxWallet || '').trim();
  var newName   = (p.ordererName || '').trim();

  var row = [
    timestamp, baseOrderNum, newName, newWallet, '',
    refName, refWallet, '', '',
    '', '',
    refPost, refAddr, refAddrD, refPhone,
    '보상대기', '', '', ''
  ];
  sh.appendRow(row);
  var r = sh.getLastRow();
  setReferralFormulas_(sh, r);

  // 지갑주소 bscscan 하이퍼링크
  try {
    if (newWallet.indexOf('0x') === 0) {
      sh.getRange(r, 4).setRichTextValue(
        SpreadsheetApp.newRichTextValue().setText(newWallet)
          .setLinkUrl('https://bscscan.com/address/' + newWallet).build());
    }
    if (refWallet.indexOf('0x') === 0) {
      sh.getRange(r, 7).setRichTextValue(
        SpreadsheetApp.newRichTextValue().setText(refWallet)
          .setLinkUrl('https://bscscan.com/address/' + refWallet).build());
    }
  } catch (e) {}
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('📦 주문관리')
    .addItem('🚚 송장번호 즉시 완료처리', 'sweepTrackingNow')
    .addItem('⚙️ 자동 이동 타이머 제거(1회)', 'removeAutoCompleteTriggers')
    .addItem('🎁 추천인 열 추가(1회)', 'addReferrerColumn')
    .addItem('🎁 추천인배송 시트 생성(1회)', 'createReferralSheetMenu_')
    .addItem('🛠 오류사유 열 추가(1회)', 'addErrorReasonColumn')
    .addSeparator()
    .addItem('🛟 유실주문 복구 검사 (백업 대조)', 'recoverLostOrders')
    .addSeparator()
    .addItem('택배출력 시트 생성/갱신', 'generateCourierSheet')
    .addItem('밀린 주문 일괄 이동', 'moveStuckOrders')
    .addItem('빈 행 정리', 'cleanEmptyRows')
    .addSeparator()
    .addItem('지갑추적 시트 생성/갱신', 'buildWalletTracking')
    .addItem('지갑 상태 재계산', 'recalcWalletStatus')
    .addItem('프로모션 제외명단 갱신', 'buildPromoExclusionList')
    .addSeparator()
    .addItem('밀린 행 복구 (fixMisalignedRows)', 'fixMisalignedRows')
    .addItem('운송장번호 복구 (fixTrackingNumbers)', 'fixTrackingNumbers')
    .addItem('시트 진단 (diagnosRows)', 'diagnosRows')
    .addSeparator()
    .addItem('트리거 재설정', 'createTrigger')
    .addItem('시트 초기설정', 'setupSheet')
    .addToUi();
}

function testWallet2() {
  Logger.log('테스트 시작');
  try {
    updateWalletTracking('0xTestWallet999', '테스트유저', 1, 12, '2026-05-13 20:00:00', '0xTestTxId123');
    Logger.log('성공!');
  } catch(e) {
    Logger.log('오류: ' + e.toString());
  }
}

// ──────────────────────────────────────
// 🔐 권한 점검 (문제 생기면 편집기에서 실행 → 실행 로그에 전부 ✅인지 확인)
// ──────────────────────────────────────
function checkPermissions() {
  var r = [];
  try { SpreadsheetApp.getActiveSpreadsheet().getName(); r.push('✅ 원본 시트 읽기'); }
  catch (e) { r.push('❌ 원본 시트: ' + e.message); }
  try { SpreadsheetApp.openById(BACKUP_SHEET_ID).getName(); r.push('✅ 백업 시트 열기'); }
  catch (e) { r.push('❌ 백업 시트: ' + e.message); }
  try { MailApp.getRemainingDailyQuota(); r.push('✅ 메일 발송'); }
  catch (e) { r.push('❌ 메일: ' + e.message); }
  try { ScriptApp.getProjectTriggers(); r.push('✅ 트리거'); }
  catch (e) { r.push('❌ 트리거: ' + e.message); }
  Logger.log('\n' + r.join('\n'));
}
