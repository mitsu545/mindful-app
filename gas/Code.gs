// マインドフルネス継続アプリ：記録をスプレッドシートに保存するGAS Web App
//
// 列の並び（1行目に見出しを作っておくこと）：
// timestamp | type | score | session_id | duration_min | label_kangae | label_fuan | label_keikaku | memo

var SHEET_NAME = "記録";

// 日記は「日記」タブに保存する（記録タブとは別）。1回の保存＝1行。1日1行にまとめるのは統合係（-sleep-app）
// 列：timestamp | diary_date | condition | input_method | text
var DIARY_SHEET_NAME = "日記";
var DIARY_HEADERS = ["timestamp", "diary_date", "condition", "input_method", "text"];

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);

    var secret = PropertiesService.getScriptProperties().getProperty("SECRET");
    if (!secret || data.secret !== secret) {
      return jsonResponse({ ok: false, error: "合言葉が違います" });
    }

    if (data.diary) {
      appendDiaryRow(getDiarySheet(), data.diary);
      return jsonResponse({ ok: true });
    }

    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) {
      return jsonResponse({ ok: false, error: "シート「" + SHEET_NAME + "」が見つかりません" });
    }

    if (data.quick) {
      appendRow(sheet, {
        timestamp: data.quick.timestamp,
        type: "quick",
        score: data.quick.score
      });
    }

    if (data.pre) {
      appendRow(sheet, {
        timestamp: data.pre.timestamp,
        type: "pre",
        score: data.pre.score,
        session_id: data.session_id,
        duration_min: data.duration_min
      });
    }

    if (data.post) {
      appendRow(sheet, {
        timestamp: data.post.timestamp,
        type: "post",
        score: data.post.score,
        session_id: data.session_id,
        duration_min: data.duration_min,
        label_kangae: data.label_kangae,
        label_fuan: data.label_fuan,
        label_keikaku: data.label_keikaku
      });
    }

    return jsonResponse({ ok: true });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

// ホーム画面の「今日の記録件数」と、継続タブの「連続日数」用
function doGet(e) {
  try {
    var secret = PropertiesService.getScriptProperties().getProperty("SECRET");
    if (!secret || e.parameter.secret !== secret) {
      return jsonResponse({ ok: false, error: "合言葉が違います" });
    }

    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) {
      return jsonResponse({ ok: false, error: "シート「" + SHEET_NAME + "」が見つかりません" });
    }

    return jsonResponse({
      ok: true,
      todayCount: countTodayRows(sheet),
      streak: { meditation: streakDays(meditationDates(sheet)), diary: streakDays(diaryDates()) },
      diary: recentDiary()
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

// 瞑想した日（pre か post の記録がある日。日本時間）の一覧 { "2026-11-29": true, ... }
function meditationDates(sheet) {
  var values = sheet.getDataRange().getValues();
  var tz = Session.getScriptTimeZone();
  var days = {};
  for (var i = 1; i < values.length; i++) {
    var type = String(values[i][1]).trim();
    if (type !== "pre" && type !== "post") continue;
    var raw = values[i][0];
    var d = raw instanceof Date ? raw : new Date(raw);
    if (!raw || isNaN(d.getTime())) continue;
    days[Utilities.formatDate(d, tz, "yyyy-MM-dd")] = true;
  }
  return days;
}

// 日記の本文を書いた日（diary_date）の一覧。体調だけの行は数えない。日記タブがまだ無ければ空
function diaryDates() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DIARY_SHEET_NAME);
  var days = {};
  if (!sheet || sheet.getLastRow() < 2) return days;
  var tz = Session.getScriptTimeZone();
  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][4]).trim() === "") continue; // E列 text
    var raw = values[i][1]; // B列 diary_date（文字。日付に変わっていても読む）
    var key = raw instanceof Date ? Utilities.formatDate(raw, tz, "yyyy-MM-dd") : String(raw).trim().slice(0, 10);
    if (/^\d{4}-\d{2}-\d{2}$/.test(key)) days[key] = true;
  }
  return days;
}

// 日記画面の「記録済み ✓」用。直近4日分（夜中0〜4時の前の日も入るよう1日多め）
// { "2026-12-12": { condition: 3, text: true }, ... }  condition は空欄を飛ばした最後の値
function recentDiary() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DIARY_SHEET_NAME);
  var out = {};
  if (!sheet || sheet.getLastRow() < 2) return out;
  var tz = Session.getScriptTimeZone();
  var from = Utilities.formatDate(new Date(new Date().getTime() - 3 * 24 * 60 * 60 * 1000), tz, "yyyy-MM-dd");
  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    var raw = values[i][1]; // B列 diary_date
    var key = raw instanceof Date ? Utilities.formatDate(raw, tz, "yyyy-MM-dd") : String(raw).trim().slice(0, 10);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(key) || key < from) continue;
    var day = out[key] || (out[key] = { condition: "", text: false });
    if (String(values[i][2]).trim() !== "") day.condition = Number(values[i][2]); // C列 condition
    if (String(values[i][4]).trim() !== "") day.text = true;                    // E列 text
  }
  return out;
}

// 何日続いているか。今日まだでも昨日まで続いていれば、その日数（今日やると +1）
function streakDays(days) {
  var tz = Session.getScriptTimeZone();
  var DAY = 24 * 60 * 60 * 1000;
  var t = new Date().getTime();
  if (!days[Utilities.formatDate(new Date(t), tz, "yyyy-MM-dd")]) t -= DAY;
  var n = 0;
  while (days[Utilities.formatDate(new Date(t), tz, "yyyy-MM-dd")]) {
    n++;
    t -= DAY;
  }
  return n;
}

function countTodayRows(sheet) {
  var values = sheet.getDataRange().getValues();
  var tz = Session.getScriptTimeZone();
  var todayStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  var count = 0;
  for (var i = 1; i < values.length; i++) {
    var raw = values[i][0];
    if (!raw) continue;
    var d = raw instanceof Date ? raw : new Date(raw);
    if (isNaN(d.getTime())) continue;
    if (Utilities.formatDate(d, tz, "yyyy-MM-dd") === todayStr) count++;
  }
  return count;
}

function appendRow(sheet, row) {
  sheet.appendRow([
    row.timestamp || "",
    row.type || "",
    row.score === undefined || row.score === null ? "" : row.score,
    row.session_id || "",
    row.duration_min === undefined ? "" : row.duration_min,
    row.label_kangae === undefined ? "" : row.label_kangae,
    row.label_fuan === undefined ? "" : row.label_fuan,
    row.label_keikaku === undefined ? "" : row.label_keikaku,
    ""
  ]);
}

// 日記タブがなければ見出しつきで作る。diary_date と text は文字のまま保存する（日付に変わらないように）
function getDiarySheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(DIARY_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(DIARY_SHEET_NAME);
    sheet.appendRow(DIARY_HEADERS);
    sheet.getRange("B:B").setNumberFormat("@");
    sheet.getRange("E:E").setNumberFormat("@");
  }
  return sheet;
}

function appendDiaryRow(sheet, d) {
  var text = d.text || "";
  // 「=」などで始まる文章が数式として動かないよう、先頭に ' を付ける（スプシ上では表示されない）
  if (/^[=+\-@]/.test(text)) text = "'" + text;
  sheet.appendRow([
    d.timestamp || "",
    d.diary_date || "",
    d.condition === undefined || d.condition === null ? "" : d.condition,
    d.input_method || "",
    text
  ]);
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// 毎晩21時のトリガーから呼ぶ関数（Apps Scriptの「トリガー」画面で手動設定する）
function checkDailyRecord() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) return;
  if (countTodayRows(sheet) === 0) {
    notifyNoRecordToday();
  }
}

// 通知を送る部分だけを切り出した関数。将来LINE等に差し替える場合はここだけ直せばよい
function notifyNoRecordToday() {
  sendReminderEmail(
    "【マインドフルネス】今日の記録がまだありません",
    "今日はまだ気分の記録がありません。\n1回だけでも「気分を記録」してみましょう。"
  );
}

// 毎時のトリガーから呼ぶ関数（8〜21時の間だけ、ランダムな確率で気分記録を促すメールを送る）
// 1時間ごとに呼ばれる前提。13時間(8〜20時台)×MOOD_PROMPT_PROBABILITYが1日あたりの平均送信回数
// 回数を増減したいときはこの数値だけ変えればよい（0.2なら平均2〜3回/日）
var MOOD_PROMPT_PROBABILITY = 0.2;

function maybeSendMoodPrompt() {
  var hour = new Date().getHours();
  if (hour < 8 || hour >= 21) return;
  if (Math.random() > MOOD_PROMPT_PROBABILITY) return;

  sendReminderEmail(
    "【マインドフルネス】今の気分はいかがですか？",
    "少し手を止めて、今の気分を記録してみましょう。"
  );
}

// メール送信そのものを切り出した関数。将来LINE等に差し替える場合はここだけ直せばよい
function sendReminderEmail(subject, body) {
  var to = Session.getEffectiveUser().getEmail();
  MailApp.sendEmail(to, subject, body);
}
