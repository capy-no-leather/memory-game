/**
 * Capy-no カピバラペア探し ゲーム
 * 「お気に入りカピバラ」集計用 Google Apps Script
 *
 * 使い方:
 * 1. Google スプレッドシートを新規作成する（名前は自由。例:「Capy-noゲーム集計」）
 * 2. メニューから「拡張機能」→「Apps Script」を開く
 * 3. デフォルトのコードをすべて削除し、このファイルの内容を貼り付ける
 * 4. 保存する（プロジェクト名は自由）
 * 5. 右上の「デプロイ」→「新しいデプロイ」をクリック
 *    - 種類の選択（歯車マーク）で「ウェブアプリ」を選ぶ
 *    - 「次のユーザーとして実行」→「自分」
 *    - 「アクセスできるユーザー」→「全員」
 *    - 「デプロイ」をクリック
 * 6. 初回は Google の警告画面が出るので、
 *    「詳細」→「（プロジェクト名）に移動（安全ではありません）」→「許可」と進む
 *    （これは自作のスクリプトだから出る一般的な確認画面で、危険なものではありません）
 * 7. 発行された「ウェブアプリの URL」（.../exec で終わるもの）をコピーする
 * 8. ゲームの HTML ファイル内、以下の行を書き換える
 *      const RESULTS_API_URL = "PASTE_YOUR_APPS_SCRIPT_WEB_APP_URL_HERE";
 *    ↓
 *      const RESULTS_API_URL = "コピーしたURL";
 *
 * これで、ゲームで選ばれた「お気に入りカピバラ」がこのスプレッドシートに
 * 自動的に記録され、20件を超えた時点でランキング表示が
 * 実際の集計データに自動的に切り替わります。
 *
 * 投票のたびに「ランキング(全件)」というシートが自動作成・更新され、
 * 全デザインの票数ランキング（TOP10すべて）を確認できます。
 */

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Responses");
  if (!sheet) {
    sheet = ss.insertSheet("Responses");
    sheet.appendRow(["Timestamp", "Design"]);
  }
  return sheet;
}

// Responses シートから集計結果（デザインごとの票数・合計）を計算する
function getCounts_() {
  var sheet = getSheet_();
  var values = sheet.getDataRange().getValues();
  var counts = {};
  var total = 0;

  for (var i = 1; i < values.length; i++) {
    var design = values[i][1];
    if (design) {
      counts[design] = (counts[design] || 0) + 1;
      total++;
    }
  }

  return { total: total, counts: counts };
}

// 「ランキング(全件)」シートに、票数順で全デザインのランキングを書き出す
function updateRankingSheet_(counts, total) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("ランキング(全件)");
  if (!sheet) {
    sheet = ss.insertSheet("ランキング(全件)");
  }
  sheet.clear();
  sheet.appendRow(["順位", "カピバラ", "票数", "割合"]);

  var sorted = Object.keys(counts).sort(function (a, b) {
    return counts[b] - counts[a];
  });

  sorted.forEach(function (design, i) {
    var count = counts[design];
    var ratio = total > 0 ? Math.round((count / total) * 1000) / 10 + "%" : "0%";
    sheet.appendRow([i + 1, design, count, ratio]);
  });

  sheet.getRange(sheet.getLastRow() + 2, 1).setValue(
    "更新日時: " + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy/MM/dd HH:mm")
  );
}

// お気に入りが選ばれた時に呼ばれる（ゲーム側から自動で送信される）
function doPost(e) {
  var sheet = getSheet_();
  var data = JSON.parse(e.postData.contents);
  sheet.appendRow([new Date(), data.design]);

  var result = getCounts_();
  updateRankingSheet_(result.counts, result.total);

  return ContentService
    .createTextOutput(JSON.stringify({ status: "ok" }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ランキング画面が開かれた時に呼ばれる（集計結果を返す）
function doGet(e) {
  var result = getCounts_();
  return ContentService
    .createTextOutput(JSON.stringify({ total: result.total, counts: result.counts }))
    .setMimeType(ContentService.MimeType.JSON);
}
