/**
 * ディベートすごろく 投票・コメント・補足の保存（Google Apps Script）
 *
 * 「ディベートすごろく｜投票・コメント」スプレッドシートの「拡張機能」→「Apps Script」に貼って使う。
 * デプロイ：種類「ウェブアプリ」／実行ユーザー「自分」／アクセスできるユーザー「全員」
 * 発行された …/exec のURLを sugoroku.html の TALK に入れる。
 *
 * 触れるのは、このスクリプトが付いているスプレッドシートだけ。ほかのファイルは読み書きできない。
 * @OnlyCurrentDoc
 *
 * 書き込みは1行ずつ追記するだけで、上書きはしない（直す前の文もシートに残る）。
 * 消したいものは、シートの行を直接削除する。
 * 種別：say＝本人の一言 ／ why＝本人の補足 ／ vote＝投票（空は取り消し） ／ talk＝コメント ／ del＝コメントの取り消し
 */
var SHEET = "記録";
var HEAD = ["日時", "ゲーム", "番", "種別", "名前", "端末", "内容", "ID"];
var VOTES = ["一理ある", "異議あり", "その発想はなかった", "自分は逆です", "おめでとうございます", "次は負けません", "いい展開", "やられました"];
var MAX_ROWS = 20000;
var MAX_LIST = 20;

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
    sh.getRange("B:H").setNumberFormat("@");
  }
  return sh;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function text_(v, n) {
  return String(v == null ? "" : v).replace(/\r\n?/g, "\n").replace(/[\t\u0000-\u0009\u000b-\u001f]/g, " ").replace(/\n{3,}/g, "\n\n").trim().slice(0, n);
}

// 先頭が = + - @ の値は数式として解釈されないよう ' を付け、読むときに外す
function safe_(v) { return /^[=+\-@']/.test(v) ? "'" + v : v; }
function raw_(v) { v = String(v == null ? "" : v); return /^'[=+\-@']/.test(v) ? v.slice(1) : v; }

function rows_(game) {
  var cache = CacheService.getScriptCache(), hit = cache.get("g_" + game);
  if (hit) return JSON.parse(hit);
  var sh = sheet_(), n = sh.getLastRow() - 1, out = [];
  if (n > 0) sh.getRange(2, 1, n, HEAD.length).getValues().forEach(function (r) {
    if (String(r[1]) !== game) return;
    out.push([r[0] instanceof Date ? r[0].getTime() : 0, String(r[2]), String(r[3]), raw_(r[4]), String(r[5]), raw_(r[6]), String(r[7])]);
  });
  var body = JSON.stringify(out);
  if (body.length < 30000) cache.put("g_" + game, body, 300);
  return out;
}

// 追記された行を上から読み、いまの状態にまとめる。端末の目印は返さない
function state_(game, dev) {
  var turns = {}, votes = {};
  rows_(game).forEach(function (r) {
    var at = r[0], id = r[1], kind = r[2], who = r[3], d = r[4], text = r[5], key = r[6];
    var t = turns[id] || (turns[id] = { at: at, say: null, why: "", votes: {}, my: "", talk: [] });
    if (kind === "say") { try { t.say = JSON.parse(text); } catch (e) {} }
    else if (kind === "why") t.why = text;
    else if (kind === "vote") (votes[id] || (votes[id] = {}))[d] = text;
    else if (kind === "talk") t.talk.push({ id: key, who: who, text: text, at: at, d: d });
    else if (kind === "del") t.talk = t.talk.filter(function (c) { return !(c.id === text && c.d === d); });
  });
  Object.keys(turns).forEach(function (id) {
    var t = turns[id], v = votes[id] || {};
    Object.keys(v).forEach(function (d) { if (v[d]) t.votes[v[d]] = (t.votes[v[d]] || 0) + 1; });
    t.my = v[dev] || "";
    t.talk = t.talk.map(function (c) { return { id: c.id, who: c.who, text: c.text, at: c.at, mine: c.d === dev }; });
  });
  return { ok: true, turns: turns };
}

// トップページ用：これまでのすごろくを新しい順にまとめる。端末の目印は返さない
function list_() {
  var cache = CacheService.getScriptCache(), hit = cache.get("list");
  if (hit) return JSON.parse(hit);
  var sh = sheet_(), n = sh.getLastRow() - 1, games = {};
  if (n > 0) sh.getRange(2, 1, n, HEAD.length).getValues().forEach(function (r) {
    var at = r[0] instanceof Date ? r[0].getTime() : 0, k = String(r[1]), g = games[k] || (games[k] = { game: k, at: at, last: at, h: "", c: -1 });
    if (String(r[3]) !== "say") return;
    g.last = at;
    try { var s = JSON.parse(raw_(r[6])); if (s.h && s.c >= g.c) { g.h = s.h; g.c = s.c; } } catch (e) {}
  });
  var out = Object.keys(games).map(function (k) { return games[k]; }).sort(function (a, b) { return b.last - a.last; }).slice(0, MAX_LIST).map(function (g) {
    var t = state_(g.game, "").turns;
    return { at: g.at, h: g.h, turns: Object.keys(t).map(function (id) {
      var x = t[id], s = x.say;
      return s && { at: x.at, who: s.who, tile: s.tile, topic: s.topic, side: s.side, text: s.text, why: x.why, votes: x.votes, talk: x.talk.map(function (c) { return { who: c.who, text: c.text }; }) };
    }).filter(Boolean).sort(function (a, b) { return a.at - b.at; }) };
  }).filter(function (g) { return g.turns.length; });
  var o = { ok: true, games: out }, body = JSON.stringify(o);
  if (body.length < 30000) cache.put("list", body, 300);
  return o;
}

function doGet() {
  return json_({ ok: true });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var b = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    var game = String(b.game || ""), dev = String(b.dev || ""), turn = String(b.turn || ""), kind = String(b.kind || "");
    if (!/^[\w-]{3,40}$/.test(game) || !/^[\w-]{8,40}$/.test(dev)) return json_({ ok: false, error: "リンクを読み取れませんでした" });
    if (kind === "list") return json_(list_());
    if (kind === "get") return json_(state_(game, dev));
    if (!/^[\d.]{5,40}$/.test(turn)) return json_({ ok: false, error: "リンクを読み取れませんでした" });
    var who = text_(b.who, 20).replace(/\n/g, " "), text = "", key = "";
    if (kind === "vote") {
      text = String(b.text || "");
      if (text && VOTES.indexOf(text) < 0) return json_({ ok: false, error: "不明な操作です" });
    } else if (kind === "talk") {
      text = text_(b.text, 200);
      if (!text || !who) return json_({ ok: false, error: "名前とコメントを入れてください" });
      key = Utilities.getUuid().slice(0, 8);
    } else if (kind === "why") text = text_(b.text, 400);
    else if (kind === "del") text = text_(b.text, 12);
    else if (kind === "say") {
      var s = b.say || {};
      text = JSON.stringify({ who: text_(s.who, 20), tile: text_(s.tile, 30), topic: text_(s.topic, 120), side: s.side === "賛成" || s.side === "反対" ? s.side : "", text: text_(s.text, 340),
        h: /^[\w.~-]{5,1500}$/.test(String(s.h || "")) ? String(s.h) : "", c: Math.max(0, Math.min(1023, Math.floor(Number(s.c)) || 0)) });
    } else return json_({ ok: false, error: "不明な操作です" });
    lock.waitLock(10000);
    var cache = CacheService.getScriptCache(), rk = "r_" + dev, cnt = Number(cache.get(rk)) || 0;
    if (cnt > 40) return json_({ ok: false, error: "書き込みが続いています。1分ほど待ってください" });
    cache.put(rk, String(cnt + 1), 60);
    var sh = sheet_();
    if (sh.getLastRow() > MAX_ROWS) return json_({ ok: false, error: "保存先がいっぱいです" });
    sh.appendRow([new Date(), game, turn, kind, safe_(who), dev, safe_(text), key]);
    SpreadsheetApp.flush();
    cache.remove("g_" + game);
    cache.remove("list");
    return json_(state_(game, dev));
  } catch (err) {
    return json_({ ok: false, error: "保存できませんでした。少し待ってから試してください" });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

/** 初回だけ手動で実行：見出し付きのシートを作る（アクセスの許可画面が出る） */
function setup() {
  sheet_();
}
