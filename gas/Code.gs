/**
 * 運転代行サイト：会員登録・予約を Google スプレッドシートに保存し、オーナーにメール通知する
 *
 * 【設置手順】
 * 1. 新しい Google スプレッドシートを作る（名前は例：「代行 顧客リスト」）
 * 2. メニュー「拡張機能」→「Apps Script」を開き、このファイルの中身を貼り付けて保存
 * 3. 下の OWNER_EMAIL をオーナーのメールアドレスに変える
 * 4. 右上「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *      次のユーザーとして実行：自分 ／ アクセスできるユーザー：全員
 * 5. 表示された「ウェブアプリのURL」を、サイトの index.html の SITE.GAS_URL に貼る
 *
 * シート「会員」と「予約」は自動で作られます。
 */
const OWNER_EMAIL = "";   // 例："owner@example.com"（空ならメール通知なし）

const MEMBER_HEADERS = ["登録日時", "更新日時", "お名前", "フリガナ", "電話番号", "住所", "車種", "車の色", "よく使う駐車場", "メール", "予約回数", "メモ（オーナー用）"];
const RESERVE_HEADERS = ["受付日時", "会員", "お名前", "電話番号", "ご利用日", "お迎え時間", "お迎え場所", "行き先", "お車", "人数", "ご要望", "対応状況"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.type === "member") saveMember_(d);
    else if (d.type === "reservation") saveReservation_(d);
    return ContentService.createTextOutput("ok");
  } catch (err) {
    console.error(err);
    return ContentService.createTextOutput("error");
  } finally {
    lock.releaseLock();
  }
}

function sheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#dbe3f3");
  }
  return sh;
}

// 電話番号は数字だけにそろえて比較
const normTel_ = (t) => String(t || "").replace(/[^0-9]/g, "");
// 数式として実行されないよう、先頭が = + - @ の値には ' をつける
const safe_ = (v) => { v = String(v == null ? "" : v).slice(0, 500); return /^[=+\-@]/.test(v) ? "'" + v : v; };

function findMemberRow_(sh, tel) {
  const n = sh.getLastRow();
  if (n < 2) return -1;
  const tels = sh.getRange(2, 5, n - 1, 1).getValues();
  for (let i = 0; i < tels.length; i++) if (normTel_(tels[i][0]) === normTel_(tel)) return i + 2;
  return -1;
}

function saveMember_(d) {
  const sh = sheet_("会員", MEMBER_HEADERS);
  const now = new Date();
  const row = findMemberRow_(sh, d.tel);
  const vals = [d.name, d.kana, "'" + normTel_(d.tel), d.address, d.car, d.carColor, d.parking, d.email].map((v, i) => i === 2 ? v : safe_(v));
  if (row > 0) {
    // 同じ電話番号なら上書き更新（登録日時・予約回数・メモはそのまま）
    sh.getRange(row, 2).setValue(now);
    sh.getRange(row, 3, 1, vals.length).setValues([vals]);
  } else {
    sh.appendRow([now, now, ...vals, 0, ""]);
  }
  notify_("【会員登録】" + d.name + " 様", [
    "お名前：" + d.name, "電話：" + d.tel, "住所：" + d.address,
    "お車：" + [d.carColor, d.car].filter(String).join(" "), "駐車場：" + (d.parking || ""), row > 0 ? "（既存会員の情報更新）" : "（新規会員）",
  ]);
}

function saveReservation_(d) {
  const msh = sheet_("会員", MEMBER_HEADERS);
  const row = findMemberRow_(msh, d.tel);
  if (row > 0) {
    const c = msh.getRange(row, 11);
    c.setValue((Number(c.getValue()) || 0) + 1);
  }
  const sh = sheet_("予約", RESERVE_HEADERS);
  sh.appendRow([new Date(), row > 0 ? "会員" : "",
    ...[d.name, null, d.date, d.time, d.from, d.to, d.car, d.people, d.note].map((v, i) => i === 1 ? "'" + normTel_(d.tel) : safe_(v)),
    "未対応"]);
  notify_("【ネット予約】" + d.date + " " + d.time + " " + d.name + " 様" + (row > 0 ? "（会員）" : ""), [
    "お名前：" + d.name, "電話：" + d.tel, "日時：" + d.date + " " + d.time,
    "お迎え：" + d.from, "行き先：" + d.to, "お車：" + d.car, "人数：" + d.people, "ご要望：" + (d.note || "なし"),
    "", "※折り返しのお電話で予約を確定してください。",
  ]);
}

function notify_(subject, lines) {
  if (!OWNER_EMAIL) return;
  MailApp.sendEmail(OWNER_EMAIL, subject, lines.join("\n"));
}
