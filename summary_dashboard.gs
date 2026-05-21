/**
 * summary_dashboard.gs
 * 売上データを月次集計し、サマリーシートへ書き込み＋棒グラフを生成する
 */

// シート名の定数
var SHEET_DATA    = '売上データ';
var SHEET_SUMMARY = '月次サマリー';

// -------------------------------------------------------
// メイン処理：集計＋サマリー書き込み＋グラフ更新
// -------------------------------------------------------
function runSummaryDashboard() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var dataSheet    = ss.getSheetByName(SHEET_DATA);
  var summarySheet = ss.getSheetByName(SHEET_SUMMARY);

  // 「月次サマリー」シートが存在しない場合は新規作成
  if (!summarySheet) {
    summarySheet = ss.insertSheet(SHEET_SUMMARY);
  }

  // 売上データを全件取得（1行目はヘッダーなので2行目から）
  var lastRow = dataSheet.getLastRow();
  if (lastRow < 2) {
    Logger.log('売上データが存在しません。処理を終了します。');
    return;
  }
  var dataRange = dataSheet.getRange(2, 1, lastRow - 1, 4);
  var values    = dataRange.getValues();

  // 月ごとに合計売上・件数を集計する
  // key: "2026年1月" 形式の文字列, value: { total: 数値, count: 件数 }
  var monthMap = {};
  // 月の並び順を保持するための配列
  var monthOrder = [];

  values.forEach(function(row) {
    var dateVal = row[0]; // A列：日付
    var amount  = row[3]; // D列：金額

    // 日付・金額が空の行はスキップ
    if (!dateVal || amount === '' || amount === null) return;

    // Date オブジェクトでない場合は変換
    var date = (dateVal instanceof Date) ? dateVal : new Date(dateVal);
    if (isNaN(date.getTime())) return;

    var year  = date.getFullYear();
    var month = date.getMonth() + 1; // 0始まりなので +1
    var key   = year + '年' + month + '月';

    if (!monthMap[key]) {
      monthMap[key]  = { total: 0, count: 0 };
      monthOrder.push(key);
    }
    monthMap[key].total += Number(amount);
    monthMap[key].count += 1;
  });

  // 月を昇順に並べ替える（"2026年1月" → Date に変換して比較）
  monthOrder.sort(function(a, b) {
    return parseMonthKey(a) - parseMonthKey(b);
  });

  // -------------------------------------------------------
  // 「月次サマリー」シートをクリアして書き直す
  // -------------------------------------------------------
  summarySheet.clearContents();

  // ヘッダー行を書き込む
  summarySheet.getRange(1, 1, 1, 3).setValues([['月', '合計売上', '件数']]);

  // 集計結果を書き込む
  var outputRows = monthOrder.map(function(key) {
    return [key, monthMap[key].total, monthMap[key].count];
  });

  if (outputRows.length > 0) {
    summarySheet.getRange(2, 1, outputRows.length, 3).setValues(outputRows);
  }

  // ヘッダー行を太字・背景色で装飾する
  var headerRange = summarySheet.getRange(1, 1, 1, 3);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#4A86E8');
  headerRange.setFontColor('#FFFFFF');

  // B列（合計売上）を通貨形式にする
  if (outputRows.length > 0) {
    summarySheet.getRange(2, 2, outputRows.length, 1)
      .setNumberFormat('¥#,##0');
  }

  Logger.log('月次サマリーの書き込みが完了しました。月数：' + outputRows.length);

  // -------------------------------------------------------
  // 棒グラフを作成・更新する
  // -------------------------------------------------------
  updateBarChart(ss, summarySheet, outputRows.length);

  Logger.log('summary_dashboard の処理がすべて完了しました。');
}

// -------------------------------------------------------
// 棒グラフを作成または既存グラフを更新する
// -------------------------------------------------------
function updateBarChart(ss, summarySheet, dataRowCount) {
  // データが1件もない場合はグラフを削除して終了
  if (dataRowCount === 0) {
    removeExistingCharts(summarySheet);
    return;
  }

  // グラフ用データ範囲（ヘッダー含む）
  var chartRange = summarySheet.getRange(1, 1, dataRowCount + 1, 2);

  // 既存のグラフをすべて削除してから新規作成する
  removeExistingCharts(summarySheet);

  // 棒グラフを構築する
  var chartBuilder = summarySheet.newChart()
    .setChartType(Charts.ChartType.COLUMN)          // 縦棒グラフ
    .addRange(chartRange)
    .setPosition(5, 5, 0, 0)                         // 5行目・E列あたりに配置
    .setNumHeaders(1)                                // 1行目をヘッダーとして扱う
    .setOption('title', '月次売上推移')
    .setOption('hAxis.title', '月')
    .setOption('vAxis.title', '売上金額（円）')
    .setOption('legend.position', 'none')
    .setOption('width', 600)
    .setOption('height', 350)
    .setOption('colors', ['#4A86E8']);

  summarySheet.insertChart(chartBuilder.build());
  Logger.log('棒グラフを作成しました。');
}

// -------------------------------------------------------
// シート上の既存グラフをすべて削除する
// -------------------------------------------------------
function removeExistingCharts(sheet) {
  var charts = sheet.getCharts();
  charts.forEach(function(chart) {
    sheet.removeChart(chart);
  });
}

// -------------------------------------------------------
// "2026年1月" 形式の文字列を Date（ミリ秒）に変換して並べ替えに使う
// -------------------------------------------------------
function parseMonthKey(key) {
  // "2026年1月" → year=2026, month=1
  var match = key.match(/^(\d{4})年(\d{1,2})月$/);
  if (!match) return 0;
  return new Date(Number(match[1]), Number(match[2]) - 1, 1).getTime();
}

// -------------------------------------------------------
// 毎朝9時に runSummaryDashboard を自動実行するトリガーを登録する
// ※ GASエディタでこの関数を一度だけ手動実行してください。
//   以降は毎朝9時に自動で集計処理が走ります。
// -------------------------------------------------------
function setDailyTrigger() {
  // 同名のトリガーが重複しないよう、既存トリガーを先に削除する
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'runSummaryDashboard') {
      ScriptApp.deleteTrigger(trigger);
      Logger.log('既存トリガーを削除しました。');
    }
  });

  // 毎朝9時のタイムベーストリガーを新規登録する
  ScriptApp.newTrigger('runSummaryDashboard')
    .timeBased()
    .everyDays(1)      // 1日ごとに実行
    .atHour(9)         // 9時台（9:00〜9:59 の間）に実行
    .create();

  Logger.log('毎朝9時のトリガーを登録しました。');
}
