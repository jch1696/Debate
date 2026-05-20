/* ── 토론 기록 앱 — Google Apps Script 백엔드 ──────────────── */

// 단계별 시트 정의: name=시트명, headers=열 제목
var STAGE_SHEETS = {
  '주장 펼치기': {
    name:    '개요서',
    headers: ['제출시각','이름','입장','주장','이유 및 근거','예상반론'],
    widths:  [160, 100, 80, 280, 400, 280]
  },
  '반론하기': {
    name:    '반론하기',
    headers: ['제출시각','이름','질문','예상반론 및 답변'],
    widths:  [160, 100, 320, 400]
  },
  '주장다지기': {
    name:    '주장다지기',
    headers: ['제출시각','이름','최종주장'],
    widths:  [160, 100, 500]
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
  syncSheetSchema(sheet, stageDef);
  return sheet;
}

/* ── 시트 구조 동기화/마이그레이션 ───────────────────────── */
function syncSheetSchema(sheet, stageDef) {
  var headers = stageDef.headers;
  var maxCols = sheet.getMaxColumns();

  if (maxCols < headers.length) {
    sheet.insertColumnsAfter(maxCols, headers.length - maxCols);
  }

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setBackground('#4a86e8').setFontColor('#ffffff').setFontWeight('bold');

  for (var c = 0; c < stageDef.widths.length; c++) {
    sheet.setColumnWidth(c + 1, stageDef.widths[c]);
  }

  var extra = sheet.getMaxColumns() - headers.length;
  if (extra > 0) {
    sheet.deleteColumns(headers.length + 1, extra);
  }
}

function mergeTextParts(parts) {
  var out = [];
  for (var i = 0; i < parts.length; i++) {
    var v = parts[i];
    if (v !== null && v !== undefined && String(v).trim() !== '') out.push(String(v));
  }
  return out.join('\n');
}

function migrateOutlineSheet(ss) {
  var sheet = ss.getSheetByName('개요서');
  if (!sheet) return '개요서 시트 없음';

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  var data = lastRow > 0 ? sheet.getRange(1, 1, lastRow, lastCol).getValues() : [];
  var newRows = [STAGE_SHEETS['주장 펼치기'].headers];

  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    newRows.push([
      row[0] || '',
      row[1] || '',
      row[2] || '',
      row[3] || '',
      mergeTextParts([row[4], row[5]]),
      row[6] || ''
    ]);
  }

  sheet.clear();
  if (newRows.length) sheet.getRange(1, 1, newRows.length, newRows[0].length).setValues(newRows);
  syncSheetSchema(sheet, STAGE_SHEETS['주장 펼치기']);
  return '개요서 ' + Math.max(0, newRows.length - 1) + '행 마이그레이션';
}

function migrateQASheet(ss) {
  var oldSheet = ss.getSheetByName('질의응답') || ss.getSheetByName('반론 및 질의응답');
  var newSheet = ss.getSheetByName('반론하기');
  if (oldSheet && !newSheet) {
    oldSheet.setName('반론하기');
    newSheet = oldSheet;
  }
  if (!newSheet) newSheet = ss.insertSheet('반론하기');
  syncSheetSchema(newSheet, STAGE_SHEETS['반론하기']);
  return '반론하기 시트 동기화';
}

function migrateFinalSheet(ss) {
  var sheet = ss.getSheetByName('주장다지기');
  if (!sheet) return '주장다지기 시트 없음';

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  var data = lastRow > 0 ? sheet.getRange(1, 1, lastRow, lastCol).getValues() : [];
  var newRows = [STAGE_SHEETS['주장다지기'].headers];

  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    newRows.push([row[0] || '', row[1] || '', row[2] || '']);
  }

  sheet.clear();
  if (newRows.length) sheet.getRange(1, 1, newRows.length, newRows[0].length).setValues(newRows);
  syncSheetSchema(sheet, STAGE_SHEETS['주장다지기']);
  return '주장다지기 ' + Math.max(0, newRows.length - 1) + '행 마이그레이션';
}

function migrateSheetsToCurrentSchema() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return [
    migrateOutlineSheet(ss),
    migrateQASheet(ss),
    migrateFinalSheet(ss)
  ].join('\n');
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
