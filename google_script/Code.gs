/* ── 토론 기록 앱 — Google Apps Script 백엔드 ──────────────── */

// 단계별 시트 정의: name=시트명, headers=열 제목
var STAGE_SHEETS = {
  '개요서 작성': {
    name:    '개요서',
    headers: ['제출시각','이름','입장','주장','근거1','근거2','예상반론'],
    widths:  [160, 100, 80, 280, 280, 280, 280]
  },
  '질의응답 준비': {
    name:    '질의응답',
    headers: ['제출시각','이름','질문','예상질문&답변'],
    widths:  [160, 100, 320, 400]
  },
  '주장다지기': {
    name:    '주장다지기',
    headers: ['제출시각','이름','최종주장','소감'],
    widths:  [160, 100, 400, 320]
  }
};

/* ── 웹앱 진입점 ────────────────────────────────────────── */
function doGet(e) {
  return HtmlService
    .createHtmlOutputFromFile('student')
    .setTitle('토론 기록 앱')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ── 시트 가져오기 (없으면 생성) ──────────────────────────── */
function getSheet(stageDef) {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(stageDef.name);
  if (!sheet) {
    sheet = ss.insertSheet(stageDef.name);
    sheet.setFrozenRows(1);
    for (var c = 0; c < stageDef.widths.length; c++) {
      sheet.setColumnWidth(c + 1, stageDef.widths[c]);
    }
  }
  // 항상 헤더 동기화
  sheet.getRange(1, 1, 1, stageDef.headers.length).setValues([stageDef.headers]);
  sheet.getRange(1, 1, 1, stageDef.headers.length)
    .setBackground('#4a86e8').setFontColor('#ffffff').setFontWeight('bold');
  return sheet;
}

/* ── 기록 저장 ───────────────────────────────────────────── */
function saveRecord(name, stage, fields) {
  if (!name || !stage || !fields) return { ok: false, msg: '입력 오류' };

  var stageDef = STAGE_SHEETS[stage];
  if (!stageDef) return { ok: false, msg: '알 수 없는 단계: ' + stage };

  var sheet = getSheet(stageDef);
  // 헤더 제외 데이터 열 수 = headers.length - 2 (제출시각, 이름 제외)
  var dataColCount = stageDef.headers.length - 2;
  var row = [new Date(), String(name)];
  for (var i = 0; i < dataColCount; i++) {
    row.push(fields[i] !== undefined ? String(fields[i]) : '');
  }
  sheet.appendRow(row);
  return { ok: true };
}

/* ── 내 기록 가져오기 ────────────────────────────────────── */
// 세 시트 모두 조회 후 최신순 합산 반환
function getMyRecords(name) {
  if (!name) return [];

  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var nameStr = String(name);
  var result  = [];

  for (var stageKey in STAGE_SHEETS) {
    var stageDef = STAGE_SHEETS[stageKey];
    var sheet    = ss.getSheetByName(stageDef.name);
    if (!sheet) continue;

    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (String(row[1]) !== nameStr) continue;

      var fields = [];
      for (var c = 2; c < stageDef.headers.length; c++) {
        fields.push(row[c] !== undefined ? row[c] : '');
      }
      result.push({
        time:    row[0] ? Utilities.formatDate(new Date(row[0]), Session.getScriptTimeZone(), 'MM/dd HH:mm') : '',
        rawTime: row[0] ? new Date(row[0]).getTime() : 0,
        name:    String(row[1]),
        stage:   stageKey,
        labels:  stageDef.headers.slice(2),  // 데이터 열 제목만
        fields:  fields
      });
    }
  }

  // 최신순 정렬
  result.sort(function(a, b) { return b.rawTime - a.rawTime; });
  return result;
}
