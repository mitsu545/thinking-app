// ══════════════════════════════════════════════════════
//  思考10分 — GAS Web App（v1：FBなし）
//  GET            : 今日のお題・連続日数・今日の回答を返す
//  POST submit    : 回答を「思考_ログ」に保存 → お題を使用済に → 統合の思考_1or0 = 1
// ══════════════════════════════════════════════════════
//  セットアップは README.md の手順を見る
//  スクリプト プロパティ：SPREADSHEET_ID（生活ログのスプシのID）
// ══════════════════════════════════════════════════════

var TZ = 'Asia/Tokyo';
var T_TOPIC = '思考_お題';
var T_LOG = '思考_ログ';
var T_ALL = '統合';
var COL_ALL = '思考_1or0';

// 最初に1回だけ手で実行：タブを作り、お題100個を入れる（すでにあるタブは触らない）
function setup() {
  var ss = ss_();
  if (!ss.getSheetByName(T_TOPIC)) {
    var t = ss.insertSheet(T_TOPIC);
    t.getRange('E:E').setNumberFormat('@'); // 日付を文字のまま保存
    t.appendRow(['番号', 'お題', '種類', '状態', '使用日']);
    var rows = TOPICS.map(function (x, i) { return [i + 1, x[1], x[0], '未使用', '']; });
    t.getRange(2, 1, rows.length, 5).setValues(rows);
  }
  if (!ss.getSheetByName(T_LOG)) {
    var l = ss.insertSheet(T_LOG);
    l.getRange('A:B').setNumberFormat('@');
    l.getRange('G:G').setNumberFormat('@');
    l.appendRow(['日付', '提出時刻', 'お題番号', 'お題', '回答', 'FB', 'FB作成時刻', 'FB状態']);
  }
  Logger.log('OK：' + T_TOPIC + ' と ' + T_LOG + ' を確認しました');
}

function doGet() {
  try { return json_(withLock_(state_)); }
  catch (err) { return json_({ success: false, error: err.message }); }
}

function doPost(e) {
  try {
    var b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (b.action !== 'submit') throw new Error('不明な操作です');
    return json_(withLock_(function () { return submit_(b); }));
  } catch (err) {
    return json_({ success: false, error: err.message });
  }
}

// ── 提出：記録を先に守る（ログ → お題 → 統合 の順）──
function submit_(b) {
  var answer = String(b.answer || '').trim();
  if (!answer) throw new Error('回答が空です');
  var ss = ss_(), d = today_();
  var topic = findTopic_(ss, Number(b.topicNo));
  if (!topic) throw new Error('お題が見つかりません（番号 ' + b.topicNo + '）');

  var log = ss.getSheetByName(T_LOG);
  var time = Utilities.formatDate(new Date(), TZ, 'HH:mm:ss');
  var row = [d, time, topic.no, topic.text, answer];
  var r = logRows_(ss).filter(function (x) { return x.date === d; })[0];
  if (r) log.getRange(r.row, 1, 1, 5).setValues([row]); // 同じ日は上書き
  else log.appendRow(row.concat(['', '', '']));

  var t = ss.getSheetByName(T_TOPIC);
  t.getRange(topic.row, 4, 1, 2).setValues([['使用済', d]]);

  var s = state_();
  try { s.integrated = markIntegrated_(ss, d); }
  catch (err) { s.integrated = false; } // 統合に書けなくても、ログは保存済み
  return s;
}

// ── 画面に返す状態 ──
function state_() {
  var ss = ss_(), d = today_();
  var logs = logRows_(ss);
  var mine = logs.filter(function (x) { return x.date === d; })[0];
  var topic = mine ? { no: mine.no, text: mine.topic, kind: (findTopic_(ss, mine.no) || {}).kind || '' }
                   : currentTopic_(ss);
  return {
    success: true,
    date: d,
    topic: { no: topic.no, text: topic.text, kind: topic.kind },
    done: !!mine,
    answer: mine ? mine.answer : '',
    streak: streak_(logs.map(function (x) { return x.date; }), d)
  };
}

// 状態が「今日」のお題。なければ次の「未使用」を「今日」にする
// （答えなかった日は「今日」のまま残る＝同じお題が翌日も出る）
function currentTopic_(ss) {
  var list = topics_(ss);
  var now = list.filter(function (x) { return x.state === '今日'; })[0];
  if (now) return now;
  var next = list.filter(function (x) { return x.state === '未使用'; })[0];
  if (!next) throw new Error('未使用のお題がありません。「' + T_TOPIC + '」に追加してください');
  ss.getSheetByName(T_TOPIC).getRange(next.row, 4).setValue('今日');
  return next;
}

function topics_(ss) {
  var t = ss.getSheetByName(T_TOPIC);
  if (!t) throw new Error('「' + T_TOPIC + '」タブがありません。setup を実行してください');
  var n = t.getLastRow();
  if (n < 2) return [];
  return t.getRange(2, 1, n - 1, 4).getValues().map(function (v, i) {
    return { row: i + 2, no: Number(v[0]), text: String(v[1]), kind: String(v[2]), state: String(v[3]) };
  });
}

function findTopic_(ss, no) {
  return topics_(ss).filter(function (x) { return x.no === no; })[0] || null;
}

function logRows_(ss) {
  var l = ss.getSheetByName(T_LOG);
  if (!l) throw new Error('「' + T_LOG + '」タブがありません。setup を実行してください');
  var n = l.getLastRow();
  if (n < 2) return [];
  return l.getRange(2, 1, n - 1, 5).getValues().map(function (v, i) {
    return { row: i + 2, date: ymd_(v[0]), no: Number(v[2]), topic: String(v[3]), answer: String(v[4]) };
  });
}

// 統合タブの「思考_1or0」列に 1 を書く。列か今日の行がなければ何もしない（false）
function markIntegrated_(ss, d) {
  var s = ss.getSheetByName(T_ALL);
  if (!s || s.getLastRow() < 2) return false;
  var head = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String);
  var c = head.indexOf(COL_ALL), cd = head.indexOf('日付');
  if (c < 0 || cd < 0) return false;
  var dates = s.getRange(2, cd + 1, s.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < dates.length; i++) {
    if (ymd_(dates[i][0]) === d) { s.getRange(i + 2, c + 1).setValue(1); return true; }
  }
  return false;
}

// 連続日数：今日（まだなら昨日）からさかのぼって、途切れるまで数える（neoread の calcStreak を元にした）
function streak_(dates, d) {
  var has = {};
  dates.forEach(function (x) { has[x] = true; });
  var cur = has[d] ? d : prevDay_(d);
  var n = 0;
  while (has[cur]) { n++; cur = prevDay_(cur); }
  return n;
}

function prevDay_(s) {
  var t = new Date(s + 'T12:00:00Z');
  t.setUTCDate(t.getUTCDate() - 1);
  return t.toISOString().slice(0, 10);
}

// ── 共通 ──
function ss_() {
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('SPREADSHEET_ID が未設定です（スクリプト プロパティ）');
  return SpreadsheetApp.openById(id);
}
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function ymd_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v); }
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000); // 2回押しなどで同時に書かないように
  try { return fn(); } finally { lock.releaseLock(); }
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
