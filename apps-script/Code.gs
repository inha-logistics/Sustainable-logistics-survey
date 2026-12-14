/**
 * 지속가능물류 교육 효과 설문 — 응답 저장용 Google Apps Script
 * 스프레드시트에서 [확장 프로그램 → Apps Script]를 열고 이 코드를 붙여 넣은 뒤
 * [배포 → 새 배포 → 웹 앱] (실행 계정 나, 액세스 권한 모든 사용자)로 배포한다.
 */

// 사전·사후 응답을 각각 다른 시트에 저장
const SHEET_BY_WAVE = { "사전": "사전응답", "사후": "사후응답" };

// 문항 구성
const ITEMS = []
  .concat(seq("B", 8)).concat(seq("C", 7)).concat(seq("D", 10))
  .concat(seq("E", 6)).concat(seq("F", 10)).concat(seq("G", 10)).concat(seq("H", 3));

// Part F 정답 (선택지 번호, 5는 '모르겠다')
const F_KEY = { F1: 2, F2: 3, F3: 1, F4: 3, F5: 2, F6: 2, F7: 3, F8: 2, F9: 4, F10: 2 };

function seq(k, n) { const a = []; for (let i = 1; i <= n; i++) a.push(k + i); return a; }

function headers() {
  return ["제출시각", "시작시각", "응답ID", "식별코드"]
    .concat(ITEMS)
    .concat(["F정답수", "F모르겠다수", "기기정보"]);
}

function getSheet(wave) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const name = SHEET_BY_WAVE[wave] || "응답";
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers());
    sh.setFrozenRows(1);
    // 식별코드가 숫자로 바뀌어 앞자리 0이 사라지지 않도록 텍스트 서식
    sh.getRange("D:D").setNumberFormat("@");
  }
  return sh;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const sh = getSheet(d.wave);

    // 같은 응답ID가 이미 있으면 다시 저장하지 않음
    const last = sh.getLastRow();
    if (last > 1) {
      const ids = sh.getRange(2, 3, last - 1, 1).getValues().flat();
      if (ids.indexOf(d.sid) >= 0) return out({ ok: true, dup: true });
    }

    const a = d.answers || {};
    let correct = 0, dk = 0;
    Object.keys(F_KEY).forEach(function (k) {
      if (Number(a[k]) === F_KEY[k]) correct++;
      if (Number(a[k]) === 5) dk++;
    });

    const row = [new Date(d.submittedAt || Date.now()), new Date(d.startedAt || Date.now()), d.sid, String(d.code || "")]
      .concat(ITEMS.map(function (k) { return a[k] == null ? "" : a[k]; }))
      .concat([correct, dk, d.userAgent || ""]);
    sh.appendRow(row);
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return out({ ok: true, msg: "설문 수집 서버가 동작 중입니다" }); }

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
