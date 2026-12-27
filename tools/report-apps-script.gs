/**
 * 경영학길드맵 제보 받기 — 구글 시트용 Apps Script
 *
 * 설치 방법
 *  1) 구글 시트를 새로 만들고, 메뉴 [확장 프로그램] → [Apps Script] 를 엽니다.
 *  2) 원래 있던 코드를 다 지우고 이 파일 내용을 전부 붙여넣은 뒤 저장합니다.
 *  3) 오른쪽 위 [배포] → [새 배포] → 톱니바퀴에서 [웹 앱] 선택
 *       - 다음 사용자 인증 정보로 실행: 나
 *       - 액세스 권한이 있는 사용자: 모든 사용자
 *     → [배포] 를 누르고 구글 계정 권한을 허용합니다.
 *  4) 나오는 "웹 앱 URL"(https://script.google.com/macros/s/.../exec)을 복사해서
 *     index.html 의 REPORT_URL 에 넣으면 끝.
 *
 * 제보가 올 때마다 시트 첫 번째 탭에 한 줄씩 쌓입니다.
 * 확인한 제보는 '처리' 칸을 "반영함" 등으로 바꿔 두면 됩니다.
 */
const COLUMNS = ["받은 시간", "가게 이름", "카테고리", "가까운 곳", "주소/위치", "대표 메뉴", "가격", "영업시간", "한마디", "언어", "처리"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(COLUMNS);
      sheet.setFrozenRows(1);
    }
    const d = JSON.parse(e.postData.contents || "{}");
    /* 길이 제한 + 수식(=, +, -, @ 로 시작)으로 해석되지 않게 막기 */
    const clip = (v, n) => String(v == null ? "" : v).slice(0, n).replace(/^[=+\-@]/, "'$&");
    if (!clip(d.name, 30).trim()) return ContentService.createTextOutput("empty");
    sheet.appendRow([
      new Date(),
      clip(d.name, 30), clip(d.category, 10), clip(d.area, 10), clip(d.address, 60),
      clip(d.menu, 20), Number(d.price) || "", clip(d.hours, 30), clip(d.note, 200),
      clip(d.lang, 5), "검토 대기"
    ]);
    return ContentService.createTextOutput("ok");
  } finally {
    lock.releaseLock();
  }
}
