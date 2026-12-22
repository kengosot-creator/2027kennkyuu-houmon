/**
 * 姿勢研究アプリ：回答・記録の受け口（匿名化・Google Apps Script）
 *
 * 設定
 *  1. Googleスプレッドシートを新規作成 →［拡張機能］→［Apps Script］にこのコードを貼る
 *  2. ［プロジェクトの設定］→［スクリプト プロパティ］に KEY（合言葉）を追加
 *  3. ［デプロイ］→［新しいデプロイ］→ 種類「ウェブアプリ」
 *       実行ユーザー：自分 ／ アクセスできるユーザー：全員
 *  4. 表示されたウェブアプリのURLと合言葉を、アプリの「アンケートの送信先」に入力
 *
 * シートは3枚（初回の送信で自動作成）
 *  アンケート ：1週目・8週目の姿勢イラストの回答
 *  週ごと記録 ：1〜8週の姿勢の角度・ずれ（その週の平均）、痛みのNRS、本人の言葉
 *  身体機能   ：1週目・8週目のFRT・TUG・壁−後頭部距離
 * 受け取るのは整理番号・週・数値・本人の言葉だけ。名前・写真・座標は受け取らない。
 * 同じ（整理番号, 週）の再送は上書きする。
 */
var TABLES = {
  survey: {
    sheet: "アンケート",
    head: ["受信日時", "整理番号", "週", "入力方法", "問1_横の姿(A-D/X/?)", "問2_正面の傾き(0/T-R/T-L/B-R/B-L/X/?)", "問3_意識(1-5)", "回答日時", "所要秒", "アプリ版"],
    row: function (r) { return [r.id, r.week, r.method, r.q1, r.q2, r.q3, r.qTime, r.qSec, r.ver]; }
  },
  weekly: {
    sheet: "週ごと記録",
    head: ["受信日時", "整理番号", "週", "撮影枚数", "頭の前への出かた(°)", "上半身の前への傾き(°)", "上半身の左右の傾き(°,右+)", "肩の傾き(°)", "骨盤の傾き(°)", "上半身の左右のずれ(%)", "頭の左右のずれ(%)", "痛みNRS(0-10/na)", "本人の言葉", "アプリ版"],
    row: function (r) { return [r.id, r.week, r.shots, r.headFwd, r.trunkFwd, r.trunkLean, r.shoulder, r.pelvis, r.trunkLat, r.headLat, r.nrs, r.words, r.ver]; }
  },
  physical: {
    sheet: "身体機能",
    head: ["受信日時", "整理番号", "週", "FRT(cm)", "TUG(秒)", "壁-後頭部距離(cm)", "アプリ版"],
    row: function (r) { return [r.id, r.week, r.frt, r.tug, r.wall, r.ver]; }
  }
};

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var body = JSON.parse(e.postData.contents);
    var key = PropertiesService.getScriptProperties().getProperty("KEY");
    if (!key || body.key !== key) return out_({ok: false, error: "合言葉が違います"});
    var r = body.rec || {};
    if (r.test) return out_({ok: true, test: true});
    var t = TABLES[r.type || "survey"];
    if (!t) return out_({ok: false, error: "種類が不正です"});
    if (!/^[A-Za-z0-9_-]{1,20}$/.test(String(r.id || ""))) return out_({ok: false, error: "整理番号の形式が不正です"});
    var sh = sheet_(t);
    var row = [new Date()].concat(t.row(r)).map(function (v) { return v === undefined ? "" : v; });
    var n = sh.getLastRow(), hit = 0;
    if (n > 1) {
      var vals = sh.getRange(2, 2, n - 1, 2).getValues();
      for (var i = 0; i < vals.length; i++) if (String(vals[i][0]) === String(r.id) && String(vals[i][1]) === String(r.week)) { hit = i + 2; break; }
    }
    if (hit) sh.getRange(hit, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
    return out_({ok: true});
  } catch (err) {
    return out_({ok: false, error: String(err)});
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function doGet() { return out_({ok: true, msg: "posture research endpoint"}); }

function sheet_(t) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(t.sheet) || ss.insertSheet(t.sheet);
  if (sh.getLastRow() === 0) { sh.appendRow(t.head); sh.setFrozenRows(1); }
  return sh;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
