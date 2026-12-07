/**
 * Webサイト無料セキュリティ診断 受付＋自動判定 Google Apps Script
 *
 * - フォームからの申込を「申込一覧」シートに記録
 * - 記録した直後に、対象サイトを外部から確認して自動判定（松竹梅）し、理由を記入
 * - スプレッドシートのメニュー「無料診断」から、選択行の再診断・未判定の一括診断もできる
 *
 * 確認するのは公開ページ（トップページ、http→https転送、WordPressのRSS）だけ。
 * ログインや負荷のかかるアクセスはしない。
 */

// ===== 設定 =====
const NOTIFY_EMAIL = "";                 // 新着をメールで知らせる場合のアドレス（空なら通知しない）
const SHEET_NAME = "申込一覧";
const SPREADSHEET_ID = "192z1POh0GK-KGVWnH-KJ4YEY_kf5FJf7Kpr1dxfjmTQ"; // 書き込み先（URLの /d/ と /edit の間）

// 判定基準（判定表に合わせる。新しい版が出たらここを直す）
// PHP: この版「以下」ならそのレベル
const PHP_RULES = [
  { upTo: [8, 1], level: 1, note: "サポート終了" },
  { upTo: [8, 2], level: 2, note: "サポート終了間近" },
  { upTo: [8, 3], level: 3, note: "セキュリティ修正のみ" },
];                                         // それより新しい（8.4 / 8.5）は安全
// WordPress: この版「未満」ならそのレベル
// サポート終了日は「セキュリティ修正が終わった日」を起点にする。
// 公式サポートは最新版だけで、4.7以降の古い版には今もセキュリティ修正が出ている（2026年12月時点）。
const WP_RULES = [
  { below: [4, 1], level: 1, note: "サポート終了（2022/12/01にセキュリティ修正終了）" },
  { below: [4, 7], level: 1, note: "サポート終了（2025/07/31にセキュリティ修正終了）" },
  { below: [6, 0], level: 2, note: "公式サポート外・セキュリティ修正のみ（古い系統）" },
  { below: [7, 1], level: 3, note: "公式サポート外・セキュリティ修正のみ" },
];                                         // 7.1以降は安全（7.2のリリース後は [7, 2] に直す）

const LEVELS = { 1: "要緊急対応（松）", 2: "要計画対応（竹）", 3: "予防・維持（梅）", 4: "安全・良好" };
const OTHER = { SAAS: "対象外（SaaS）", UNKNOWN: "判定不能", CHECK: "要確認", NOACCESS: "アクセス不可" };

const HEADERS = ["受付日時", "受付番号", "対応状況", "診断URL", "会社名", "ご担当者名", "メール", "電話", "ご相談内容",
  "判定", "判定理由", "検出情報", "自動診断日時", "診断シート送付日", "メモ", "送信元ページ", "ブラウザ"];

const UA = "Mozilla/5.0 (compatible; JBA-SecurityCheck/1.0; +https://jba-net.github.io/jba/shindan/)";

// ===== 受付 =====
function doPost(e) {
  let row = 0;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || "{}");
    if (d.website2) return out({ ok: true });

    const url = clean(d.url, 500);
    const company = clean(d.company, 200);
    const name = clean(d.name, 100);
    const email = clean(d.email, 200);
    if (!/^https?:\/\//i.test(url) || !company || !name || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return out({ ok: false, error: "invalid" });
    }
    row = appendByHeader({
      "受付日時": new Date(), "受付番号": clean(d.id, 40), "対応状況": "未対応", "診断URL": url,
      "会社名": company, "ご担当者名": name, "メール": email, "電話": clean(d.phone, 40),
      "ご相談内容": clean(d.memo, 2000), "送信元ページ": clean(d.page, 300), "ブラウザ": clean(d.ua, 300),
    });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }

  // 記録が終わってから診断（失敗しても申込は残る）
  let judge = "";
  try { judge = diagnoseRow(row); } catch (err) { setCells(row, { "判定理由": "自動診断でエラー：" + err }); }

  if (NOTIFY_EMAIL) {
    try {
      const v = getRowObject(row);
      MailApp.sendEmail(NOTIFY_EMAIL, "【無料診断】新しい申込：" + v["会社名"] + "（" + (judge || "未判定") + "）",
        "受付番号：" + v["受付番号"] + "\n会社名：" + v["会社名"] + "\nご担当者：" + v["ご担当者名"] +
        "\nURL：" + v["診断URL"] + "\nメール：" + v["メール"] + "\n電話：" + v["電話"] +
        "\n\n自動判定：" + (judge || "未判定") + "\n" + v["判定理由"] +
        "\n\nご相談内容：\n" + v["ご相談内容"] + "\n\n一覧：" + ss().getUrl());
    } catch (err) { /* 通知失敗は無視 */ }
  }
  return out({ ok: true });
}

function doGet() {
  try {
    return out({ ok: true, service: "jba-shindan", sheet: sheet().getName(), rows: sheet().getLastRow() - 1 });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  }
}

// ===== メニュー（スプレッドシートから作ったGASのときに表示） =====
function onOpen() {
  SpreadsheetApp.getUi().createMenu("無料診断")
    .addItem("選択した行を診断する", "diagnoseSelected")
    .addItem("未判定の行をまとめて診断する", "diagnoseAllPending")
    .addSeparator()
    .addItem("テスト診断（URLを入力）", "diagnosePrompt")
    .addToUi();
}

function diagnoseSelected() {
  const sh = sheet();
  const r = sh.getActiveRange();
  if (!r || r.getSheet().getName() !== SHEET_NAME) { SpreadsheetApp.getUi().alert("「" + SHEET_NAME + "」の行を選んでください"); return; }
  for (let i = r.getRow(); i < r.getRow() + r.getNumRows(); i++) if (i > 1) diagnoseRow(i);
}

function diagnoseAllPending() {
  const sh = sheet();
  const map = headerMap();
  const last = sh.getLastRow();
  if (last < 2) return;
  const vals = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
  const started = Date.now();
  vals.forEach((v, i) => {
    if (Date.now() - started > 5 * 60 * 1000) return; // GASの実行時間上限の手前で止める
    if (v[map["診断URL"] - 1] && !v[map["判定"] - 1]) diagnoseRow(i + 2);
  });
}

function diagnosePrompt() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt("診断するURLを入力してください（シートには書き込みません）");
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const r = diagnoseUrl(res.getResponseText().trim());
  ui.alert(r.judge + "\n\n" + r.reason + "\n\n" + r.detail);
}

// エディタから実行できる動作確認
function testDiagnose() {
  const r = diagnoseUrl("https://wordpress.org/");
  Logger.log(JSON.stringify(r, null, 2));
}

// ===== 診断本体 =====
function diagnoseRow(row) {
  const v = getRowObject(row);
  if (!v["診断URL"]) return "";
  const r = diagnoseUrl(String(v["診断URL"]));
  setCells(row, { "判定": r.judge, "判定理由": r.reason, "検出情報": r.detail, "自動診断日時": new Date() });
  return r.judge;
}

function diagnoseUrl(input) {
  let u;
  try { u = parseUrl(input); } catch (e) { return result(OTHER.NOACCESS, ["URLの形が正しくありません：" + input], []); }

  const factors = [];   // {level, text}
  const notes = [];     // 判定に使わない参考情報
  const detail = [];

  // 1) https で開けるか
  let https = fetchFollow("https://" + u.host + u.path, true);
  let certError = false;
  if (!https.ok && https.error) {
    const loose = fetchFollow("https://" + u.host + u.path, false);
    if (loose.ok) { certError = true; https = loose; }
  }
  // 2) http から https へ転送されるか
  const http = fetchFollow("http://" + u.host + u.path, true);

  const main = https.ok ? https : (http.ok ? http : null);
  if (!main) {
    const why = (https.error || ("https: " + https.status)) + " / " + (http.error || ("http: " + http.status));
    return result(OTHER.NOACCESS, ["指定URLへ正常にアクセスできませんでした（" + why + "）"], [why]);
  }
  detail.push("最終URL：" + main.finalUrl + "（" + main.status + "）");

  if (certError) factors.push({ level: 1, text: "SSL証明書にエラーがあります（期限切れ・名前不一致など）" });
  else if (!https.ok) factors.push({ level: 1, text: "httpsで開けません（SSL未対応）" });
  else if (http.ok && !/^https:/i.test(http.finalUrl)) factors.push({ level: 3, text: "http で開いたとき https に自動転送されません" });
  else detail.push("SSL：https対応・http→https転送あり");

  const h = main.headers;
  const html = main.body || "";

  // 3) SaaS（事業者が管理するサービス）なら対象外
  const saas = detectSaas(h, html, main.finalUrl);
  if (saas) return result(OTHER.SAAS, [saas + "で作られたサイトです。事業者側で自動管理されるため、本件の対象外です。"], detail.concat(["サービス：" + saas]));

  // 4) サーバー・PHP
  const server = h["server"] || "";
  const powered = [].concat(h["x-powered-by"] || []).join(", ");
  if (server) detail.push("Server：" + server);
  if (powered) detail.push("X-Powered-By：" + powered);
  const phpM = (powered + " " + server).match(/PHP\/(\d+)\.(\d+)(?:\.(\d+))?/i);
  let phpVer = null;
  if (phpM) {
    phpVer = [+phpM[1], +phpM[2]];
    const rule = PHP_RULES.find(r => cmp(phpVer, r.upTo) <= 0);
    const ver = phpM[1] + "." + phpM[2] + (phpM[3] ? "." + phpM[3] : "");
    factors.push(rule ? { level: rule.level, text: "PHP " + ver + "（" + rule.note + "）" } : { level: 4, text: "PHP " + ver + "（最新系）" });
    factors.push({ level: 2, text: "PHPのバージョンが外部に表示されています（攻撃の手がかりになります）" });
  } else if (/PHPSESSID/i.test([].concat(h["set-cookie"] || []).join(";")) || /\.php["'?#]/i.test(html) || /php/i.test(powered)) {
    notes.push("PHPで動いているようですが、バージョンは外部から見えません");
  }
  if (/\/\d+\.\d+/.test(server)) notes.push("サーバーソフトのバージョンが外部に表示されています（" + server + "）");

  // 5) WordPress
  const isWp = /wp-content\/|wp-includes\//i.test(html) || /api\.w\.org/i.test([].concat(h["link"] || []).join(" "));
  let wpVer = null, wpSrc = "";
  if (isWp) {
    let m = html.match(/<meta[^>]*name=["']generator["'][^>]*content=["']WordPress\s+([\d.]+)/i) ||
            html.match(/<meta[^>]*content=["']WordPress\s+([\d.]+)["'][^>]*name=["']generator["']/i);
    if (m) { wpVer = m[1]; wpSrc = "ページのgeneratorタグ"; }
    if (!wpVer) {
      const feed = fetchFollow(main.finalUrl.replace(/(https?:\/\/[^\/]+).*/, "$1") + "/feed/", !certError);
      const fm = feed.ok && (feed.body || "").match(/<generator>https?:\/\/wordpress\.org\/\?v=([\d.]+)<\/generator>/i);
      if (fm) { wpVer = fm[1]; wpSrc = "RSSフィード"; }
    }
    if (!wpVer) {
      const vers = {};
      (html.match(/wp-includes\/[^"'\s]+\?ver=(\d+\.\d+(?:\.\d+)?)/gi) || []).forEach(s => {
        const x = s.match(/ver=([\d.]+)/i)[1]; vers[x] = (vers[x] || 0) + 1;
      });
      const best = Object.keys(vers).sort((a, b) => vers[b] - vers[a])[0];
      if (best) { wpVer = best; wpSrc = "標準ファイルの版数（推定）"; }
    }
    if (wpVer) {
      const p = wpVer.split(".").map(Number);
      const rule = WP_RULES.find(r => cmp(p, r.below) < 0);
      factors.push(rule ? { level: rule.level, text: "WordPress " + wpVer + "（" + rule.note + "）" } : { level: 4, text: "WordPress " + wpVer + "（最新系）" });
      detail.push("WordPress：" + wpVer + "（" + wpSrc + "から検出）");
    } else {
      notes.push("WordPressで動いていますが、バージョンは外部から見えません");
      detail.push("WordPress：使用（版数は非公開）");
    }
  }

  // 6) その他のPHP製CMS
  const gen = (html.match(/<meta[^>]*name=["']generator["'][^>]*content=["']([^"']+)["']/i) || [])[1] || "";
  if (gen && !/WordPress/i.test(gen)) detail.push("generator：" + gen);
  if (/Drupal|Joomla|EC-CUBE|concrete5|Concrete CMS|MODX|TYPO3|baserCMS|a-blog cms|MovableType|Movable Type/i.test(gen + " " + html.slice(0, 20000))) {
    notes.push("PHP等で動くCMSが使われています（" + (gen || "種類を推定") + "）。版数の確認には追加調査が必要です");
  }

  // 7) 総合判定：いちばん悪い要因に合わせる
  const versionKnown = !!(phpVer || wpVer);
  const worst = factors.length ? Math.min.apply(null, factors.map(f => f.level)) : 4;
  let judge;
  // WordPress・PHPの両方を使っていて、どちらもバージョン非表示なら「要確認」
  // （SSLエラーなど、より重い要因があればそちらを優先）
  const bothHidden = isWp && !wpVer && !phpVer;
  if (worst <= 2) judge = LEVELS[worst];
  else if (bothHidden) judge = OTHER.CHECK;
  else if (!versionKnown) judge = OTHER.UNKNOWN;
  else judge = LEVELS[worst];

  const lines = factors.sort((a, b) => a.level - b.level).map(f => "・" + f.text + " → " + LEVELS[f.level].replace(/（.+）/, ""));
  if (judge === OTHER.UNKNOWN) lines.push("・PHP・CMSのバージョンが外部から確認できないため、判定には追加調査が必要です");
  if (judge === OTHER.CHECK) lines.push("・WordPress・PHPを使用していますが、どちらもバージョンが外部から確認できません。お客様への確認（管理画面・サーバー設定）が必要です");
  notes.forEach(n => lines.push("（参考）" + n));
  return result(judge, lines, detail);
}

function result(judge, lines, detail) {
  return { judge: judge, reason: lines.join("\n"), detail: detail.join("\n") };
}

function detectSaas(h, html, finalUrl) {
  const hs = JSON.stringify(h).toLowerCase();
  const s = html.slice(0, 60000);
  const list = [
    ["Wix", /x-wix-|wixstatic\.com|wix\.com website builder/i],
    ["Shopify", /x-shopid|cdn\.shopify\.com|shopify\.theme/i],
    ["Jimdo", /jimdo/i],
    ["STUDIO", /studio\.design|storage\.googleapis\.com\/studio-/i],
    ["Ameba Ownd", /amebaownd|ownd\.jp/i],
    ["ペライチ", /peraichi/i],
    ["Squarespace", /squarespace/i],
    ["Webflow", /webflow/i],
    ["WordPress.com", /s0\.wp\.com|wordpress\.com/i],
    ["BASE", /thebase\.in|base-ec/i],
    ["STORES", /stores\.jp/i],
    ["note", /note\.com\/_nuxt|assets\.st-note\.com/i],
  ];
  for (const [name, re] of list) if (re.test(hs) || re.test(s) || re.test(finalUrl)) return name;
  return "";
}

// ===== 通信 =====
function fetchFollow(url, validate) {
  let cur = url, status = 0, headers = {}, body = "", hops = 0;
  try {
    while (hops < 6) {
      const res = UrlFetchApp.fetch(cur, {
        muteHttpExceptions: true, followRedirects: false, validateHttpsCertificates: validate,
        headers: { "User-Agent": UA, "Accept-Language": "ja,en;q=0.8" },
      });
      status = res.getResponseCode();
      const raw = res.getAllHeaders();
      Object.keys(raw).forEach(k => { headers[k.toLowerCase()] = raw[k]; });
      const loc = headers["location"];
      if (status >= 300 && status < 400 && loc) {
        cur = resolveUrl(cur, Array.isArray(loc) ? loc[0] : loc);
        delete headers["location"];
        hops++;
        continue;
      }
      body = res.getContentText().slice(0, 300000);
      break;
    }
    return { ok: status >= 200 && status < 400, status: status, finalUrl: cur, headers: headers, body: body };
  } catch (err) {
    return { ok: false, status: status, finalUrl: cur, headers: headers, body: "", error: String(err).replace(/^Exception:\s*/, "").slice(0, 120) };
  }
}

function parseUrl(s) {
  const m = String(s).trim().match(/^(https?:\/\/)?([^\/?#\s]+)([^\s#]*)/i);
  if (!m || !/\./.test(m[2])) throw new Error("bad url");
  return { host: m[2].toLowerCase(), path: m[3] || "/" };
}
function resolveUrl(base, loc) {
  if (/^https?:\/\//i.test(loc)) return loc;
  const o = base.match(/^(https?:\/\/[^\/]+)/i)[1];
  if (loc.startsWith("//")) return base.split(":")[0] + ":" + loc;
  if (loc.startsWith("/")) return o + loc;
  return base.replace(/[^\/]*$/, "") + loc;
}
function cmp(a, b) { for (let i = 0; i < 2; i++) { const x = a[i] || 0, y = b[i] || 0; if (x !== y) return x < y ? -1 : 1; } return 0; }

// ===== シート操作（見出しの名前で列を探すので、列を並べ替えても動く） =====
function ss() { return SpreadsheetApp.openById(SPREADSHEET_ID); }

function sheet() {
  const book = ss();
  let sh = book.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = book.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  // 足りない見出しを右端に追加（旧版のシートにも対応）
  const have = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
  const missing = HEADERS.filter(x => have.indexOf(x) < 0);
  if (missing.length) sh.getRange(1, have.filter(String).length + 1, 1, missing.length).setValues([missing]);
  const n = sh.getLastColumn();
  sh.getRange(1, 1, 1, n).setFontWeight("bold").setBackground("#1f3a68").setFontColor("#ffffff");
  const map = headerMapOf(sh);
  setList(sh, map["対応状況"], ["未対応", "診断中", "送付済", "商談中", "完了"]);
  setList(sh, map["判定"], Object.values(LEVELS).concat(Object.values(OTHER)));
  sh.getRange(2, map["判定理由"], 1000, 1).setWrap(true);
  sh.getRange(2, map["検出情報"], 1000, 1).setWrap(true);
  return sh;
}

function setList(sh, col, items) {
  if (!col) return;
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(items).setAllowInvalid(true).build();
  sh.getRange(2, col, 1000, 1).setDataValidation(rule);
}

function headerMapOf(sh) {
  const m = {};
  sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].forEach((v, i) => { if (v) m[String(v)] = i + 1; });
  return m;
}
function headerMap() { return headerMapOf(sheet()); }

function appendByHeader(obj) {
  const sh = sheet();
  const map = headerMapOf(sh);
  const rowArr = new Array(sh.getLastColumn()).fill("");
  Object.keys(obj).forEach(k => { if (map[k]) rowArr[map[k] - 1] = obj[k]; });
  sh.appendRow(rowArr);
  return sh.getLastRow();
}

function setCells(row, obj) {
  const sh = sheet();
  const map = headerMapOf(sh);
  Object.keys(obj).forEach(k => { if (map[k]) sh.getRange(row, map[k]).setValue(typeof obj[k] === "string" ? clean(obj[k], 5000) : obj[k]); });
}

function getRowObject(row) {
  const sh = sheet();
  const map = headerMapOf(sh);
  const vals = sh.getRange(row, 1, 1, sh.getLastColumn()).getValues()[0];
  const o = {};
  Object.keys(map).forEach(k => { o[k] = vals[map[k] - 1]; });
  return o;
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
