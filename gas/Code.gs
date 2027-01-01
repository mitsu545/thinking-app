// ══════════════════════════════════════════════════════
//  思考シネマ — GAS Web App
//  GET            : 今日のお題・連続日数・今日の回答・AIのFBを返す
//  POST submit    : 回答を「思考_ログ」に保存 → お題を使用済に → 統合の思考_1or0 = 1 → AIのFB
// ══════════════════════════════════════════════════════
//  セットアップは README.md の手順を見る
//  スクリプト プロパティ：
//    SPREADSHEET_ID（必須）思考DB（思考_お題・思考_ログ）のスプシのID
//    LIFELOG_ID（任意）生活ログのスプシのID。統合タブの思考_1or0 に 1 を書く。なければ思考DBの中の統合を探す
//    GEMINI_API_KEY / GEMINI_MODEL（任意）両方あるときだけ FB を作る。なければ FB なしで動く
// ══════════════════════════════════════════════════════

var TZ = 'Asia/Tokyo';
var T_TOPIC = '思考_お題';
var T_LOG = '思考_ログ';
var T_ALL = '統合';
var COL_ALL = '思考_1or0';
var T_REV = '思考_AI評'; // Gemini のルーティンが1日1行書く（日付・お題・よかった点・改善点・次の問い）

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
  if (!ss.getSheetByName(T_REV)) {
    var r = ss.insertSheet(T_REV);
    r.getRange('A:A').setNumberFormat('@');
    r.appendRow(['日付', 'お題', 'よかった点', '改善点', '次の問い']);
  }
  Logger.log('OK：' + T_TOPIC + '・' + T_LOG + '・' + T_REV + ' を確認しました');
}

function doGet() {
  try {
    var s = withLock_(state_);
    if (s.done && s.fbState !== '済' && fbReady_()) { fbToday_(); s = withLock_(state_); } // 失敗していたら、開いたときに頼み直す
    return json_(s);
  } catch (err) { return json_({ success: false, error: err.message }); }
}

function doPost(e) {
  try {
    var b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (b.action !== 'submit') throw new Error('不明な操作です');
    var s = withLock_(function () { return submit_(b); });
    if (fbReady_()) { fbToday_(); s = withLock_(state_); } // 記録を保存してから FB（失敗しても記録は残る）
    return json_(s);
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
  var row = [d, time, topic.no, topic.text, answer, '', '', '']; // FB は書き直しのたびに作り直す
  var r = logRows_(ss).filter(function (x) { return x.date === d; })[0];
  if (r) log.getRange(r.row, 1, 1, 8).setValues([row]); // 同じ日は上書き
  else log.appendRow(row);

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
  var reviews = reviews_(ss);
  var rev = reviews.filter(function (x) { return x.date === d; })[0];
  return {
    success: true,
    date: d,
    topic: { no: topic.no, text: topic.text, kind: topic.kind },
    done: !!mine,
    answer: mine ? mine.answer : '',
    fb: rev ? rev.fb : mine ? mine.fb : '',
    // 済／失敗／''（まだ）／待ち（Gemini のルーティンが書くのを待つ）
    fbState: !mine ? '' : rev ? '済' : fbReady_() ? mine.fbState : '待ち',
    reviews: reviews.slice(0, 30),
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
  return l.getRange(2, 1, n - 1, 8).getValues().map(function (v, i) {
    return { row: i + 2, date: ymd_(v[0]), no: Number(v[2]), topic: String(v[3]), answer: String(v[4]),
             fb: String(v[5]), fbState: String(v[7]) };
  });
}

// 「思考_AI評」を新しい順に。タブがなければ空
function reviews_(ss) {
  var r = ss.getSheetByName(T_REV);
  if (!r || r.getLastRow() < 2) return [];
  return r.getRange(2, 1, r.getLastRow() - 1, 5).getValues()
    .filter(function (v) { return v[0] && (v[2] || v[3] || v[4]); })
    .map(function (v) { return { date: ymd_(v[0]), topic: String(v[1]), fb: revFb_(v) }; })
    .reverse();
}

// C〜E 列を「よかった点［…］：…」の3行にする（見出しが抜けていたら足す）
function revFb_(v) {
  return ['よかった点', '改善点', '次の問い'].map(function (k, i) {
    var t = String(v[i + 2]).trim();
    return !t ? '' : t.indexOf(k) === 0 ? t : k + t;
  }).filter(Boolean).join('\n');
}

// 統合タブの「思考_1or0」列に 1 を書く。列か今日の行がなければ何もしない（false）
function markIntegrated_(ss, d) {
  var id = PropertiesService.getScriptProperties().getProperty('LIFELOG_ID');
  var s = (id ? SpreadsheetApp.openById(id) : ss).getSheetByName(T_ALL);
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

// ── AIのFB（Gemini）──
// 6つのものさしで 3行（よかった点／改善点／次の問い）。正解は書かない
var RULERS = [
  '① はっきり：結論を一文で言えているか',
  '② すじ道：理由から結論まで、話が飛んでいないか',
  '③ 深さ：表面で止まらず「なぜ」を2回以上重ねたか',
  '④ 広さ：反対の立場や、ほかの人の目線を考えたか',
  '⑤ 前提：当たり前だと思っていることを疑ったか',
  '⑥ 具体：自分の体験・数字・たとえがあるか'
];

function fbReady_() {
  var p = PropertiesService.getScriptProperties();
  return !!(p.getProperty('GEMINI_API_KEY') && p.getProperty('GEMINI_MODEL'));
}

// 今日の行に FB を書く。失敗したら FB状態=失敗（次に開いたときに頼み直す）
function fbToday_() {
  var ss = ss_(), d = today_(), logs = logRows_(ss);
  var r = logs.filter(function (x) { return x.date === d; })[0];
  if (!r) return;
  var past = logs.filter(function (x) { return x.date < d && x.fbState === '済'; }).slice(-3)
                 .map(function (x) { return x.fb; });
  var now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
  var range = ss.getSheetByName(T_LOG).getRange(r.row, 6, 1, 3);
  try { range.setValues([[gemini_(fbPrompt_(r, past)), now, '済']]); }
  catch (err) { Logger.log('FB失敗：' + err.message); range.setValues([['', now, '失敗']]); }
}

function fbPrompt_(r, past) {
  return [
    'あなたは思考力を鍛えるコーチです。次の「お題」と「回答」にフィードバックを書いてください。',
    '回答は紙のメモを音声入力したもので、誤字や話し言葉が混じります。言葉づかいではなく、考えの中身だけを見てください。',
    '', '【6つのものさし】'].concat(RULERS).concat([
    '', '【ルール】',
    '- ちょうど3行。各行60字以内。前置き・見出し・記号の飾りは書かない',
    '- 1行目「よかった点［ものさし］：…」できていたものさしを1つ名指しする',
    '- 2行目「改善点［ものさし］：…」1つだけ。どうすればよいかを一言で',
    '- 3行目「次の問い［ものさし］：…」2行目のものさしを鍛える問いを1つ',
    '- ［ものさし］には「③深さ」のように番号と名前を入れる',
    '- 正解や模範解答は書かない。回答を書き直さない。褒めすぎず率直に',
    '- 直近のFBと同じものさしの改善点が続いているなら、2行目の最後に「（くせ）」と付ける',
    '', '【直近のFB】', past.length ? past.join('\n---\n') : 'なし',
    '', '【お題】', r.topic, '', '【回答】', r.answer
  ]).join('\n');
}

function gemini_(prompt) {
  var p = PropertiesService.getScriptProperties();
  var url = 'https://generativelanguage.googleapis.com/v1beta/models/' +
            encodeURIComponent(p.getProperty('GEMINI_MODEL')) + ':generateContent';
  var res = UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-goog-api-key': p.getProperty('GEMINI_API_KEY') }, // 鍵はプロパティだけ。URL に入れない
    payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }] })
  });
  var code = res.getResponseCode();
  if (code !== 200) throw new Error('Gemini が ' + code + ' を返しました');
  var j = JSON.parse(res.getContentText());
  var text = (((((j.candidates || [])[0] || {}).content || {}).parts || [])[0] || {}).text;
  if (!text) throw new Error('Gemini の答えが空です');
  return String(text).trim();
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
