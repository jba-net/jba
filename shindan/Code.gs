/**
 * Webサイト無料セキュリティ診断 受付用 Google Apps Script
 * スプレッドシートの「拡張機能 > Apps Script」に貼り付けて使います。
 */

// 新着の申込をメールで知らせたい場合はアドレスを入れる（空なら通知しない）
const NOTIFY_EMAIL = "";
const SHEET_NAME = "申込一覧";
// 書き込み先のスプレッドシート（URLの /d/ と /edit の間の文字列）
const SPREADSHEET_ID = "192z1POh0GK-KGVWnH-KJ4YEY_kf5FJf7Kpr1dxfjmTQ";
const HEADERS = ["受付日時", "受付番号", "対応状況", "診断URL", "会社名", "ご担当者名", "メール", "電話", "ご相談内容", "判定", "診断シート送付日", "メモ", "送信元ページ", "ブラウザ"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || "{}");
    if (d.website2) return out({ ok: true }); // スパム対策

    const url = clean(d.url, 500);
    const company = clean(d.company, 200);
    const name = clean(d.name, 100);
    const email = clean(d.email, 200);
    if (!/^https?:\/\//i.test(url) || !company || !name || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return out({ ok: false, error: "invalid" });
    }

    const sh = sheet();
    sh.appendRow([
      new Date(), clean(d.id, 40), "未対応", url, company, name, email,
      clean(d.phone, 40), clean(d.memo, 2000), "", "", "", clean(d.page, 300), clean(d.ua, 300)
    ]);

    if (NOTIFY_EMAIL) {
      MailApp.sendEmail(NOTIFY_EMAIL, "【無料診断】新しい申込：" + company,
        "受付番号：" + d.id + "\n会社名：" + company + "\nご担当者：" + name +
        "\nURL：" + url + "\nメール：" + email + "\n電話：" + clean(d.phone, 40) +
        "\n\nご相談内容：\n" + clean(d.memo, 2000) +
        "\n\n一覧：" + SpreadsheetApp.openById(SPREADSHEET_ID).getUrl());
    }
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  // ブラウザでURLを開くと動作確認できる（シート名が出れば書き込み先に届いている）
  try {
    return out({ ok: true, service: "jba-shindan", sheet: sheet().getName(), rows: sheet().getLastRow() - 1 });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  }
}

// エディタで実行するとテスト行を1件追加する（承認と書き込み先の確認用）
function testWrite() {
  sheet().appendRow([new Date(), "TEST", "未対応", "https://example.com/", "テスト", "テスト", "test@example.com", "", "動作確認", "", "", "削除してOK", "", ""]);
}

function sheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#1f3a68").setFontColor("#ffffff");
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(["未対応", "診断中", "送付済", "商談中", "完了"]).build();
    sh.getRange(2, 3, 1000, 1).setDataValidation(rule);
    const lv = SpreadsheetApp.newDataValidation().requireValueInList(["要緊急対応", "要計画対応", "予防・維持", "安全・良好", "対象外", "判定不能", "アクセス不可"]).build();
    sh.getRange(2, 10, 1000, 1).setDataValidation(lv);
  }
  return sh;
}

// 数式として解釈されないよう先頭の = + - @ を無害化
function clean(v, max) {
  let s = String(v == null ? "" : v).trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
