/**
 * NT卓 シナリオ候補用の窓口（Google Apps Script）
 *
 * 使い方
 * 1. Googleスプレッドシートを新規作成し、「拡張機能」→「Apps Script」を開く
 * 2. このファイルの中身を Code.gs に丸ごと貼り付けて保存
 * 3. 関数一覧から setup を選んで一度だけ実行（シート作成）
 * 4. 「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *    実行ユーザー：自分 ／ アクセスできるユーザー：全員
 * 5. 発行された …/exec のURLを board.html の API に貼る
 *
 * 削除はスプレッドシートを直接編集する。状況の「済」⇔「候補」、各項目の編集はボードからもできる。
 * 「やりたい」「見たい」（H・I列）はボードの投票ボタンで増減する匿名の数。
 * ボードの「URLから取得」は、BOOTH・pixivのページ情報からシナリオ名・種類・形式を推測して返す（保存はしない）。
 * 「種類」列は TRPG／マダミス／2人用／2人用マダミス／メモ のいずれか（2人用＝2人で遊べるTRPG）。それ以外の値は「未分類」の候補として表示される。
 * 総合ページの「調整さんの候補日」は、このスクリプトが調整さんの出欠表CSVを読んで人数だけを返している。
 * アンケート（survey.html）の回答は、SURVEY_BOOK の別スプレッドシート（KP用・非公開）に書く。
 *   ボードの一覧（doGet）には一切出さない。同じPL名で送り直すと、その行を上書きする。
 *   SURVEY_BOOK を追加したあとは、エディタで testSurveyBook を一度実行して、別ファイルへのアクセスを承認する。
 *   コードを貼り替えたら「デプロイ」→「デプロイを管理」→ 鉛筆 → バージョン「新バージョン」→「デプロイ」（URLは変わらない）。
 */

var SHEET = "投稿";
var HEAD = ["日時", "種類", "シナリオ名", "URL", "形式・人数など", "メモ", "状況", "やりたい", "見たい"];
var MEMO = "メモ";
var GENRES = ["TRPG", "マダミス", "2人用", "2人用マダミス"];
var MAX_LIST = 300;

// ---- アンケート ----
// 回答を書くスプレッドシート（NT卓 アンケート回答（KP用・非公開））
var SURVEY_BOOK = "1RTL5kLXkWsXXYZBzQS2mniu0E61sygjV2g716X7Wv50";
// アンケートの種類。id ごとにシートを分け、列は fields の順に並ぶ
var SURVEYS = {
  "ggg-meet": {
    sheet: "グググラ 会いたい人",
    fields: [["meet", "会いたい人の有無"], ["who", "会いたい人"], ["relation", "関係"], ["speech", "呼び方・話し方"],
      ["memory", "使ってほしい思い出"], ["ng", "触れないでほしいこと"], ["note", "その他"]]
  }
};

// 改行は残して長さだけ切る（アンケートの自由記述用）
function text_(v, n) {
  return String(v == null ? "" : v).replace(/\r\n?/g, "\n").replace(/\t/g, " ").trim().slice(0, n);
}

function survey_(b) {
  var def = SURVEYS[String(b.id || "")];
  if (!def) return json_({ ok: false, error: "アンケートが見つかりません" });
  var pl = clip_(b.pl, 30), pc = clip_(b.pc, 40), a = b.answers || {};
  if (!pl) return json_({ ok: false, error: "PL名を入れてください" });
  var book = SpreadsheetApp.openById(SURVEY_BOOK);
  var head = ["日時", "PL", "探索者"].concat(def.fields.map(function (f) { return f[1]; }));
  var sh = book.getSheetByName(def.sheet);
  if (!sh) {
    sh = book.insertSheet(def.sheet);
    sh.appendRow(head);
    sh.setFrozenRows(1);
  }
  var row = [new Date(), safe_(pl), safe_(pc)].concat(def.fields.map(function (f) { return safe_(text_(a[f[0]], 1000)); }));
  var n = sh.getLastRow() - 1, at = 0;
  if (n > 0) {
    var names = sh.getRange(2, 2, n, 1).getValues();
    for (var i = 0; i < names.length; i++) if (String(names[i][0]).replace(/^'/, "") === pl) { at = i + 2; break; }
  }
  if (at) sh.getRange(at, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  return json_({ ok: true, data: { saved: true, updated: !!at } });
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function clip_(v, n) {
  return String(v == null ? "" : v).replace(/[\r\n\t]+/g, " ").trim().slice(0, n);
}

// 先頭が = + - @ の値は数式として解釈されないよう ' を付ける
function safe_(v) {
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function list_() {
  var sh = sheet_();
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var start = Math.max(2, sh.getLastRow() - MAX_LIST + 1);
  var rows = sh.getRange(start, 1, sh.getLastRow() - start + 1, HEAD.length).getValues();
  return rows.filter(function (r) { return r[1]; }).map(function (r) {
    return {
      at: r[0] instanceof Date ? r[0].getTime() : 0,
      kind: r[1] === MEMO ? "memo" : "scenario",
      genre: GENRES.indexOf(String(r[1])) >= 0 ? String(r[1]) : "",
      title: String(r[2]), url: String(r[3]), format: String(r[4]),
      memo: String(r[5]), status: String(r[6]),
      want: Number(r[7]) || 0, watch: Number(r[8]) || 0
    };
  }).reverse();
}

// 調整さん：出欠表のCSVを読み、日程ごとの ◯・△・× の人数だけを返す（参加者名とコメントは返さない）
// 総合ページ（index.html）が ?chosei=イベントのID で呼ぶ。結果は10分間キャッシュする。
function chosei_(h) {
  if (!/^[0-9a-f]{32}$/.test(h)) return json_({ ok: false, error: "IDが正しくありません" });
  var cache = CacheService.getScriptCache(), key = "chosei_" + h, hit = cache.get(key);
  if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
  var r = UrlFetchApp.fetch("https://chouseisan.com/schedule/List/createCsv?h=" + h, { muteHttpExceptions: true, followRedirects: true });
  if (r.getResponseCode() !== 200) return json_({ ok: false, error: "調整さんを読み込めませんでした" });
  var blob = r.getBlob(), text = blob.getDataAsString("UTF-8");
  if (text.indexOf("日程") < 0) text = blob.getDataAsString("Shift_JIS");
  var rows = Utilities.parseCsv(text.replace(/^\uFEFF/, ""));
  var head = -1;
  for (var i = 0; i < rows.length; i++) if (String(rows[i][0]).trim() === "日程") { head = i; break; }
  if (head < 0) return json_({ ok: false, error: "出欠表の形が想定と違います" });
  var people = rows[head].slice(1).filter(function (v) { return String(v).trim(); }).length;
  var dates = [];
  for (var j = head + 1; j < rows.length; j++) {
    var label = String(rows[j][0] || "").trim();
    if (!label || label === "コメント") break;
    var ok = 0, maybe = 0, ng = 0;
    rows[j].slice(1, people + 1).forEach(function (v) {
      v = String(v).trim();
      if (v === "◯" || v === "○" || v === "〇") ok++;
      else if (v === "△") maybe++;
      else if (v === "×") ng++;
    });
    dates.push({ label: label, ok: ok, maybe: maybe, ng: ng });
  }
  var body = JSON.stringify({ ok: true, data: { people: people, dates: dates } });
  cache.put(key, body, 600);
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.chosei) return chosei_(String(e.parameter.chosei));
    return json_({ ok: true, data: { items: list_() } });
  } catch (err) {
    return json_({ ok: false, error: "読み込みに失敗しました" });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var b = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (b.action === "lookup") return lookup_(b);
    if (b.action === "status") return setStatus_(b);
    if (b.action === "edit") return edit_(b);
    if (b.action === "vote") return vote_(b);
    if (b.action === "survey") return survey_(b);
    if (b.action !== "add") return json_({ ok: false, error: "不明な操作です" });

    var kind = b.kind === "memo" ? "memo" : "scenario";
    var genre = GENRES.indexOf(b.genre) >= 0 ? b.genre : "TRPG";
    var title = clip_(b.title, 80);
    var url = clip_(b.url, 300);
    var format = clip_(b.format, 60);
    var memo = clip_(b.memo, 300);

    if (url && !/^https?:\/\/\S+$/.test(url)) return json_({ ok: false, error: "URLは http から始まる形で入れてください" });
    if (kind === "scenario" && !title && !url) return json_({ ok: false, error: "シナリオ名かURLのどちらかを入れてください" });
    if (kind === "memo" && !memo) return json_({ ok: false, error: "メモを入れてください" });

    sheet_().appendRow([new Date(), kind === "memo" ? MEMO : genre, safe_(title || (kind === "scenario" ? "名称未確認" : "")),
      url, safe_(format), safe_(memo), kind === "scenario" ? "候補" : ""]);
    return json_({ ok: true, data: { items: list_() } });
  } catch (err) {
    return json_({ ok: false, error: "保存に失敗しました。少し待ってから試してください" });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

// シナリオの行を日時（A列）とシナリオ名（C列）で探し、行番号を返す（見つからなければ 0）
function findRow_(sh, at, title) {
  var n = sh.getLastRow() - 1;
  at = Number(at);
  if (n < 1 || !at) return 0;
  var rows = sh.getRange(2, 1, n, 3).getValues();
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (r[1] === MEMO) continue;
    if (r[0] instanceof Date && r[0].getTime() === at && String(r[2]) === String(title || "")) return i + 2;
  }
  return 0;
}

var NOT_FOUND = "対象が見つかりませんでした。再読み込みしてから試してください";

// 状況を「済」⇔「候補」に切り替える
function setStatus_(b) {
  var sh = sheet_();
  var row = findRow_(sh, b.at, b.title);
  if (!row) return json_({ ok: false, error: NOT_FOUND });
  sh.getRange(row, 7).setValue(b.status === "済" ? "済" : "候補");
  return json_({ ok: true, data: { items: list_() } });
}

// 種類・シナリオ名・URL・形式・メモを書き換える。状況は送られてきたときだけ書き換える
function edit_(b) {
  var f = b.fields || {};
  var genre = GENRES.indexOf(f.genre) >= 0 ? f.genre : "TRPG";
  var title = clip_(f.title, 80);
  var url = clip_(f.url, 300);
  var format = clip_(f.format, 60);
  var memo = clip_(f.memo, 300);
  if (url && !/^https?:\/\/\S+$/.test(url)) return json_({ ok: false, error: "URLは http から始まる形で入れてください" });
  if (!title && !url) return json_({ ok: false, error: "シナリオ名かURLのどちらかを入れてください" });
  var sh = sheet_();
  var row = findRow_(sh, b.at, b.title);
  if (!row) return json_({ ok: false, error: NOT_FOUND });
  sh.getRange(row, 2, 1, 5).setValues([[genre, safe_(title || "名称未確認"), url, safe_(format), safe_(memo)]]);
  if (f.status != null) sh.getRange(row, 7).setValue(safe_(clip_(f.status, 20) || "候補"));
  return json_({ ok: true, data: { items: list_() } });
}

// 「やりたい」「見たい」を1増やす／減らす（0未満にはしない）。見出しが無ければ足す
function vote_(b) {
  var col = b.type === "watch" ? 9 : b.type === "want" ? 8 : 0;
  if (!col) return json_({ ok: false, error: "不明な操作です" });
  var sh = sheet_();
  if (!sh.getRange(1, 8).getValue()) sh.getRange(1, 8, 1, 2).setValues([["やりたい", "見たい"]]);
  var row = findRow_(sh, b.at, b.title);
  if (!row) return json_({ ok: false, error: NOT_FOUND });
  var cell = sh.getRange(row, col);
  cell.setValue(Math.max(0, (Number(cell.getValue()) || 0) + (Number(b.delta) < 0 ? -1 : 1)));
  return json_({ ok: true, data: { items: list_() } });
}

// ---- URLから取得 ----

function lookup_(b) {
  var url = String(b.url || "");
  var info = null, m, why = "";
  try {
    if ((m = url.match(/booth\.pm\/(?:[a-z]{2}\/)?items\/(\d+)/))) {
      var r = UrlFetchApp.fetch("https://booth.pm/ja/items/" + m[1] + ".json",
        { muteHttpExceptions: true, headers: { "User-Agent": "Mozilla/5.0" } });
      why = "BOOTH " + r.getResponseCode();
      if (r.getResponseCode() === 200) {
        var j = JSON.parse(r.getContentText());
        info = guess_(j.name || "", (j.tags || []).map(function (t) { return t.name; }), j.description || "");
      }
    } else if ((m = url.match(/pixiv\.net\/novel\/show\.php\?(?:[^#]*&)?id=(\d+)/))) {
      var r2 = UrlFetchApp.fetch("https://www.pixiv.net/ajax/novel/" + m[1],
        { muteHttpExceptions: true, headers: { "User-Agent": "Mozilla/5.0", "Referer": "https://www.pixiv.net/" } });
      why = "pixiv " + r2.getResponseCode();
      if (r2.getResponseCode() === 200) {
        info = pixivInfo_((JSON.parse(r2.getContentText()) || {}).body || {});
      }
    } else {
      return json_({ ok: false, error: "自動取得できるのはBOOTHとpixiv小説のURLです" });
    }
  } catch (err) {
    info = null;
    why = String(err && err.message || err).slice(0, 120);
  }
  if (!info) return json_({ ok: false, error: "ページの情報を取得できませんでした。手で入力してください（" + why + "）" });
  return json_({ ok: true, data: info });
}

// pixiv小説：作品説明に加えて、本文の1ページ目（事前情報が書かれていることが多い）も推測に使う。
// 2ページ目以降はKP向けのネタバレが多いので読まない。本文はメモには入れない。
function pixivInfo_(body) {
  var tags = ((body.tags || {}).tags || []).map(function (t) { return t.tag; });
  var first = String(body.content || "").split("[newpage]")[0].replace(/\[chapter:[^\]]*\]/g, "\n").slice(0, 3000);
  return guess_(body.title || "", tags, htmlText_(body.description || "") + "\n" + first);
}

function htmlText_(h) {
  return String(h).replace(/<br\s*\/?>/gi, "\n").replace(/<[^>]+>/g, " ")
    .replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, "&");
}

function guess_(name, tags, desc) {
  var fields = fields_(desc);
  return { title: cleanTitle_(name), genre: genre_(tags, desc, fields.people), format: format_(name, tags, desc, fields) };
}

// 「【CoCシナリオ】」「SPLL:E…」などの飾りを外してシナリオ名だけにする
function cleanTitle_(t0) {
  var t = String(t0).replace(/[（(]?\s*SPLL\s*[:：]?\s*E?\d+\s*[）)]?/gi, "").trim();
  var q = t.match(/『([^』]+)』/) || t.match(/「([^」]+)」/);
  if (q) return q[1].trim();
  var KW = /CoC|シナリオ|TRPG|クトゥルフ|タイマン|[0-9０-９]+版|6th|7th/i;
  t = t.replace(/【([^】]*)】/g, function (all, inner) { return KW.test(inner) ? " " : all; });
  t = t.replace(/^\s*(CoC|新?クトゥルフ神話TRPG)\s*(第?[0-9]+(版|th))?\s*(タイマン)?\s*(シナリオ)?\s*[:：\/／|｜]?/i, "");
  t = t.trim().replace(/[（(][^（()）]*[）)]\s*$/, "").trim();
  var only = t.match(/^【([^】]+)】$/);
  if (only) t = only[1];
  return clip_(t.trim() || t0, 80);
}

// 説明文の「人数：」「プレイ時間：」などを抜き出す
function fields_(desc) {
  var d = String(desc).replace(/\r/g, "");
  function pick(re, cut) {
    var m = d.match(re);
    if (!m) return "";
    var v = m[1].split(/[\n【■　]/)[0].trim();
    if (v.length > 14) v = (cut === "paren" ? v.split(/[（(]/)[0] : v.split(/[、。]/)[0]).trim();
    return v.slice(0, 20);
  }
  return {
    people: pick(/(?:PL人数|プレイ人数|推奨人数|対象人数|PL数|人数)\s*[】:：]\s*([^\n]+)/, "paren"),
    time: pick(/(?:プレイ時間|所要時間|想定時間|時間)\s*[】:：]\s*([^\n]+)/, "comma")
  };
}

function genre_(tags, desc, people) {
  var all = tags.join(" ") + "\n" + desc;
  if (/マーダーミステリー|マダミス/.test(all)) return /[2２二]\s*(人|名|PL)\s*(用|限定|専用)?(?![0-9０-９〜～~-])/.test(people) ? "2人用マダミス" : "マダミス";
  if (tags.some(function (t) { return /タイマン|2PL|２PL|KPレス/.test(t); })) return "2人用";
  if (/^(KP\s*[1１]\s*名?\s*[、,／/]?\s*)?(PL\s*)?([12１２]\s*(人|名|PL)|ひとり|一人|二人|ふたり|タイマン)/.test(people)) return "2人用";
  if (/[2２二]\s*人\s*(限定|用)|[2２]\s*PC|KPPC|KPC\s*[+＋]\s*[1１]?\s*PC|PL\s*[1１一]\s*人|タイマン(?!改変)/.test(desc)) return "2人用";
  return "TRPG";
}

function format_(name, tags, desc, fields) {
  var parts = [];
  var all = name + " " + tags.join(" ") + " " + desc;
  // 「新クトゥルフ」は権利表記にも出てくるので、タイトルとタグだけで判定する
  if (/7版|第7版|7th/i.test(all) || /新クトゥルフ/.test(name + " " + tags.join(" "))) parts.push("7版"); else if (/6版|第6版|6th/i.test(all)) parts.push("6版");
  if (tags.some(function (t) { return /KPレス/.test(t); })) parts.push("KPレス");
  if (fields.people) parts.push(fields.people);
  else if (tags.some(function (t) { return /タイマン/.test(t); })) parts.push("タイマン");
  if (fields.time) parts.push(fields.time);
  if (tags.some(function (t) { return /クローズド/.test(t); })) parts.push("クローズド");
  else if (tags.some(function (t) { return /シティ/.test(t); })) parts.push("シティ");
  return clip_(parts.join("／"), 60);
}

/** 「URLから取得」の確認用：エディタで一度実行すると、外部サイトへの接続の承認画面が出る */
function testLookup() {
  Logger.log(lookup_({ url: "https://booth.pm/ja/items/2274429" }).getContent());
  Logger.log(lookup_({ url: "https://www.pixiv.net/novel/show.php?id=8886254" }).getContent());
}

/** アンケート用：エディタで一度実行すると、回答用スプレッドシートへのアクセスの承認画面が出る */
function testSurveyBook() {
  Logger.log(SpreadsheetApp.openById(SURVEY_BOOK).getName());
}

/** 初回だけ手動で実行：見出し付きの「投稿」シートを作る */
function setup() {
  sheet_();
}
