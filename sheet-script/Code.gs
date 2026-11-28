/**
 * 담장 환불 기록 — 구글 시트 저장용 웹 앱
 *
 * 쓰는 법
 *   1. 환불 기록을 모을 구글 시트에서 [확장 프로그램 → Apps Script] 를 연다.
 *   2. 이 파일 내용을 통째로 붙여넣고, 바로 아래 PASSCODE 한 줄만 바꾼다.
 *   3. [배포 → 새 배포 → 웹 앱] 에서 실행 계정 "나", 액세스 권한 "모든 사용자" 로 배포한다.
 *   4. 나온 웹 앱 URL 을 환불 계산기 페이지에 연결한다.
 *
 * 이 웹 앱은 기록을 "추가"만 한다. 조회·수정·삭제는 시트에서 직접 한다.
 * 비밀번호는 이 스크립트 안에서만 확인한다. 페이지 소스에는 들어가지 않는다.
 */
var PASSCODE = "여기에-직원-비밀번호";   // ← 이 줄만 바꾸세요

var PLACEHOLDER = "여기에-직원-비밀번호";
var SHEET_NAME = "환불기록";
var TZ = "Asia/Seoul";
var HEADERS = ["ID", "저장일시", "지점", "이름", "연락처", "회원권", "결제구분", "결제금액",
               "만료일", "잔여", "환불금액", "재결제금액", "메모", "기준초과"];
var COL = {};
HEADERS.forEach(function (h, i) { COL[h] = i; });

var BRANCHES = { euljiro: "을지로점", sinchon: "신촌점" };
var PLAN_BASE = { "1개월권": 30, "3개월권": 90, "5회 횟수권": 5, "10회 횟수권": 10 };
var PLAN_UNIT = { "1개월권": "일", "3개월권": "일", "5회 횟수권": "회", "10회 횟수권": "회" };
var PAY_LABELS = ["정가", "할인가", "직접 입력"];

function doGet() {
  return json_({ ok: true, service: "damjang-refund" });
}

function doPost(e) {
  var out;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    out = handle_(req);
  } catch (err) {
    out = { ok: false, error: "server", message: String((err && err.message) || err) };
  }
  return json_(out);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(req) {
  if (!PASSCODE || PASSCODE === PLACEHOLDER) return { ok: false, error: "setup" };
  if (String(req.pass || "") !== PASSCODE) {
    Utilities.sleep(600);               // 비밀번호를 마구 넣어 보는 시도를 늦춘다
    return { ok: false, error: "auth" };
  }
  switch (req.action) {
    case "ping":   return { ok: true };
    case "add":    return add_(req.record || {});
    default:       return { ok: false, error: "action" };
  }
}

/* ---------- 시트 ---------- */
function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight("bold");
    sh.setFrozenRows(1);
    // 연락처·만료일이 숫자나 날짜로 바뀌지 않도록 글자 칸은 텍스트 서식으로 둔다
    sh.getRange(1, 1, sh.getMaxRows(), HEADERS.length).setNumberFormat("@");
    ["결제금액", "환불금액", "재결제금액"].forEach(function (h) {
      sh.getRange(2, COL[h] + 1, sh.getMaxRows() - 1, 1).setNumberFormat("#,##0");
    });
  }
  return sh;
}

// 수식으로 해석될 수 있는 첫 글자를 막는다
function text_(v, max) {
  var s = String(v === undefined || v === null ? "" : v).replace(/[\r\n\t]+/g, " ").trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function now_() {
  return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HH:mm:ss");
}

/* ---------- 저장 ---------- */
function add_(r) {
  var base = PLAN_BASE[r.planName];
  if (!BRANCHES[r.branch]) return bad_("지점");
  if (!base) return bad_("회원권");
  if (PAY_LABELS.indexOf(r.payLabel) < 0) return bad_("결제구분");
  var name = text_(r.name, 20), phone = String(r.phone || "").trim();
  if (!name) return bad_("이름");
  if (!/^[0-9-]{9,13}$/.test(phone)) return bad_("연락처");
  var paid = Number(r.paid), units = Number(r.units);
  if (!(paid > 0 && paid <= 9999999 && Math.floor(paid) === paid)) return bad_("결제금액");
  if (!(units > 0 && units <= base && Math.floor(units) === units)) return bad_("잔여");
  if (r.unit !== PLAN_UNIT[r.planName]) return bad_("잔여 단위");
  var expiry = String(r.expiry || "");
  if (expiry && !/^\d{4}-\d{2}-\d{2}$/.test(expiry)) return bad_("만료일");

  // 금액은 페이지가 보낸 값을 믿지 않고 같은 식으로 다시 계산해 맞는지 본다
  var refund = Math.round(paid * units / base), recharge = paid - refund;
  if (Number(r.refund) !== refund || Number(r.recharge) !== recharge) return { ok: false, error: "mismatch" };

  var rec = {
    id: Utilities.getUuid(), at: now_(), branch: r.branch, name: name, phone: phone,
    planName: r.planName, payLabel: r.payLabel, paid: paid, expiry: expiry,
    remain: units + r.unit, refund: refund, recharge: recharge,
    memo: text_(r.memo, 80), capped: !!r.capped
  };
  var row = [];
  row[COL["ID"]] = rec.id;            row[COL["저장일시"]] = rec.at;
  row[COL["지점"]] = BRANCHES[rec.branch]; row[COL["이름"]] = rec.name;
  row[COL["연락처"]] = rec.phone;      row[COL["회원권"]] = rec.planName;
  row[COL["결제구분"]] = rec.payLabel; row[COL["결제금액"]] = rec.paid;
  row[COL["만료일"]] = rec.expiry;     row[COL["잔여"]] = rec.remain;
  row[COL["환불금액"]] = rec.refund;   row[COL["재결제금액"]] = rec.recharge;
  row[COL["메모"]] = rec.memo;         row[COL["기준초과"]] = rec.capped ? "초과" : "";

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { sheet_().appendRow(row); } finally { lock.releaseLock(); }
  return { ok: true, record: rec };
}

function bad_(field) {
  return { ok: false, error: "invalid", field: field };
}
