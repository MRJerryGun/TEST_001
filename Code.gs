/**
 * 피클 오픈 대화방 - Google Apps Script 백엔드 (Code.gs)
 *
 * 사용 방법
 * 1. "피클 오픈채팅방 DB" 스프레드시트를 엽니다.
 * 2. 메뉴: 확장 프로그램 > Apps Script
 * 3. 기본 코드를 지우고 이 파일 내용을 그대로 붙여넣고 저장합니다.
 * 4. 배포 > 새 배포 > 유형 선택: 웹 앱
 *    - 다음 사용자로 실행: 나
 *    - 액세스 권한: 모든 사용자
 * 5. 배포 후 나오는 웹 앱 URL을 복사해 index.html 의 API_URL 에 붙여넣고
 *    GitHub Pages로 다시 배포합니다. (테스트는 ?api=웹앱URL 로도 가능)
 *
 * 시트 구조 (첫 번째 시트 "Sheet1")
 *   A: id | B: time | C: author | D: message
 *   1행은 헤더, 2행부터 메시지가 한 줄씩 쌓입니다.
 */

function doGet(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  var sheetTz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  var lastRow = sheet.getLastRow();
  var messages = [];

  if (lastRow > 1) {
    var values = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
    for (var i = 0; i < values.length; i++) {
      var row = values[i];
      var message = String(row[3] == null ? "" : row[3]).trim();
      if (!message) continue; // 빈 행은 건너뜀

      var timeVal = row[1];
      if (Object.prototype.toString.call(timeVal) === "[object Date]") {
        try {
          timeVal = Utilities.formatDate(timeVal, sheetTz, "yyyy-MM-dd HH:mm:ss");
        } catch (tzErr) {
          timeVal = Utilities.formatDate(timeVal, "GMT", "yyyy-MM-dd HH:mm:ss");
        }
      } else {
        timeVal = String(timeVal == null ? "" : timeVal);
      }

      messages.push({
        id: String(row[0] == null ? "" : row[0]),
        time: timeVal,
        author: String(row[2] == null ? "" : row[2]) || "익명",
        message: message
      });
    }
  }

  return jsonResponse({ ok: true, messages: messages });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (err) {
    return jsonResponse({ ok: false, error: "잠시 후 다시 시도해 주세요." });
  }

  try {
    var data = {};
    if (e && e.postData && e.postData.contents) {
      data = JSON.parse(e.postData.contents);
    }

    // author: 최대 30자, 비면 "익명"
    var author = String(data.author == null ? "" : data.author).trim();
    if (author.length > 30) author = author.substring(0, 30);
    if (!author) author = "익명";

    // message: 최대 1000자, 비면 에러 반환
    var message = String(data.message == null ? "" : data.message).trim();
    if (!message) {
      return jsonResponse({ ok: false, error: "메시지를 입력해 주세요." });
    }
    if (message.length > 1000) message = message.substring(0, 1000);

    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];

    // 다음 id 계산 (기존 id 최대값 + 1)
    var nextId = 1;
    var lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      var maxId = 0;
      for (var i = 0; i < ids.length; i++) {
        var n = parseInt(ids[i][0], 10);
        if (!isNaN(n) && n > maxId) maxId = n;
      }
      nextId = maxId + 1;
    }

    var time = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd HH:mm:ss");
    // 시간이 날짜로 자동 변환되지 않도록 텍스트 형식으로 저장
    sheet.getRange(sheet.getLastRow() + 1, 2).setNumberFormat("@");
    sheet.appendRow([String(nextId), time, author, message]);

    return jsonResponse({ ok: true });
  } catch (err) {
    return jsonResponse({ ok: false, error: "저장 중 오류가 발생했어요." });
  } finally {
    try {
      lock.releaseLock();
    } catch (ignore) {}
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
