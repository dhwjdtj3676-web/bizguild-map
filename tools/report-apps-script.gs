/**
 * 경영학길드맵 — 제보 받기 + AI 메뉴 추천 (구글 시트에 붙은 Apps Script)
 *
 * - 제보: 사이트 제보 탭에서 보낸 내용이 시트 첫 번째 탭에 한 줄씩 쌓임
 * - AI 추천: 사이트 AI 추천 탭의 질문을 Gemini 에 보내 가게 목록 안에서 골라 돌려줌
 *   [프로젝트 설정 → 스크립트 속성] 에 GEMINI_API_KEY 를 넣어야 동작
 *   (키는 https://aistudio.google.com/apikey 에서 무료로 발급)
 */
const COLUMNS = ["받은 시간", "가게 이름", "카테고리", "가까운 곳", "주소/위치", "대표 메뉴", "가격", "영업시간", "한마디", "언어", "처리"];
const AI_LIMIT_PER_HOUR = 300;   /* 한 시간에 AI 추천 최대 횟수 (무료 한도 보호) */

function doPost(e) {
  const d = JSON.parse((e && e.postData && e.postData.contents) || "{}");
  if (d.type === "recommend") return recommend_(d);
  return saveReport_(d);
}

function saveReport_(d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sheet.getLastRow() === 0) { sheet.appendRow(COLUMNS); sheet.setFrozenRows(1); }
    /* 길이 제한 + 수식으로 해석되지 않게 막기 */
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

function recommend_(d) {
  const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty("GEMINI_API_KEY");
  if (!key) return out({ error: "nokey" });

  const cache = CacheService.getScriptCache();
  const hk = "ai" + Math.floor(Date.now() / 3600000);
  const n = Number(cache.get(hk) || 0);
  if (n >= AI_LIMIT_PER_HOUR) return out({ error: "busy" });
  cache.put(hk, String(n + 1), 3700);

  const q = String(d.q || "").slice(0, 150);
  const catalog = String(d.catalog || "").slice(0, 40000);
  const langName = { ko: "한국어", en: "English", zh: "中文", ja: "日本語" }[d.lang] || "한국어";
  const prompt = [
    "너는 서울 강동구 성덕고 학생들을 위한 맛집 추천 도우미야.",
    "반드시 아래 가게 목록 안에서만 골라. 목록에 없는 가게, 메뉴, 가격은 절대 지어내지 마.",
    "학생 예산을 넘는 메뉴는 고르지 말고, 가능하면 지금 영업 중인 곳을 먼저 골라.",
    "맛집·메뉴 추천과 상관없는 요청이면 reply 에 맛집 추천만 도와줄 수 있다고 짧게 말하고 picks 는 빈 배열로 둬.",
    "지금: " + String(d.now || "").slice(0, 20) + " / 학생이 보고 있는 지역: " + String(d.zone || "").slice(0, 5),
    "가게 목록 (id | 이름 | 지역 | 지금 상태 | 휴무 | 브레이크타임 | 메뉴 가격):",
    catalog,
    "학생 요청: " + q,
    "답은 " + langName + " 로, JSON 으로만:",
    '{"reply":"한두 문장, 친구처럼 친근하게","picks":[{"id":"가게 id","menu":"메뉴 이름","price":숫자,"why":"추천 이유 한 문장"}]}',
    "picks 는 1~3개."
  ].join("\n");

  const model = props.getProperty("GEMINI_MODEL") || "gemini-flash-latest";
  const res = UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models/" + model + ":generateContent", {
    method: "post",
    contentType: "application/json",
    headers: { "x-goog-api-key": key },
    muteHttpExceptions: true,
    payload: JSON.stringify({
      contents: [{ role: "user", parts: [{ text: prompt }] }],
      generationConfig: { responseMimeType: "application/json", temperature: 0.7 }
    })
  });
  if (res.getResponseCode() !== 200) return out({ error: "api", code: res.getResponseCode() });
  const j = JSON.parse(res.getContentText());
  const parts = (((j.candidates || [])[0] || {}).content || {}).parts || [];
  const text = parts.map(p => p.text || "").join("") || "{}";
  let r;
  try { r = JSON.parse(text); } catch (err) { r = { reply: text, picks: [] }; }
  return out({ reply: String(r.reply || "").slice(0, 300), picks: (r.picks || []).slice(0, 3) });
}

/* 편집기에서 한 번 실행 → 시트·외부 요청 권한 허용 */
function setup() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sheet.getLastRow() === 0) { sheet.appendRow(COLUMNS); sheet.setFrozenRows(1); }
  UrlFetchApp.fetch("https://www.google.com", { muteHttpExceptions: true });
}
