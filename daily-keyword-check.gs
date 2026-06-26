/**
 * ============================================================================
 * 【更新】新規キーワードのみ処理（メニュー＆スケジュール共通）＋ 毎朝自動実行
 * ----------------------------------------------------------------------------
 * 変更点:
 *  - 既存メニュー「キーワード一覧から一括生成」(generateFromKeywordList) を、
 *    新規キーワードのみ処理する仕様に修正（全件再処理＝重複を解消）。
 *  - メニュー実行・スケジュール実行の両方が共通コア runKeywordGeneration_ を使用。
 *
 * 仕組み:
 *  - キーワードシートの B列「処理済み」を使う（無ければ自動で見出しを付与）。
 *  - A列にKWがあり B列が空の行 ＝「新規キーワード」だけを処理。
 *  - 処理が終わった行の B列に実行日時を記入 → 以後は再処理しない。
 *  - 新規が無ければ何もしない。
 *  - APIエラーの行は「処理済み」にせず、次回リトライする。
 *  - 重複判定は place_id（リストM列）優先＋店名+住所の二段。
 *    ※ searchPlaces の X-Goog-FieldMask に 'places.id' を含めること
 *      （'places.id,places.displayName,places.websiteUri,places.formattedAddress,places.nationalPhoneNumber'）。
 *
 * セットアップ（1回だけ）:
 *  1) 既存の generateFromKeywordList を下記に差し替え、
 *     runKeywordGeneration_ / dailyKeywordCheck / setupDailyKeywordTrigger を追加。
 *  2) 関数 setupDailyKeywordTrigger を一度だけ実行（承認ダイアログで許可）。
 *     → 毎朝6時台に dailyKeywordCheck が自動実行されます。
 * ============================================================================
 */

/**
 * メニュー「キーワード一覧から一括生成」用（対話実行）。
 * ※既存の同名関数を、これで置き換える。
 */
function generateFromKeywordList() {
  const ui = SpreadsheetApp.getUi();

  if (!API_KEY || API_KEY === 'ここにAPIキーを入力') {
    ui.alert('APIキーが設定されていません。コード先頭の API_KEY を設定してください。');
    return;
  }

  const result = runKeywordGeneration_();

  if (result.error) {
    ui.alert(result.error);
    return;
  }
  if (result.noNew) {
    ui.alert('新規キーワードはありません。（「キーワード」シートのB列「処理済み」が空の行のみ処理します）');
    return;
  }
  ui.alert('生成が完了しました。 処理キーワード数: ' + result.processedKw + ' 件 / 追記: ' + result.appended + ' 件 / 重複スキップ: ' + (result.skipped || 0) + ' 件');
}

/**
 * 新規キーワード（B列が空）だけを処理する共通コア。
 * 戻り値: { error } / { noNew:true } / { processedKw, appended }
 */
function runKeywordGeneration_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const kwSheet = ss.getSheetByName(KEYWORD_SHEET_NAME);
  if (!kwSheet) return { error: 'シート「' + KEYWORD_SHEET_NAME + '」が見つかりません。' };
  const listSheet = ss.getSheetByName(SHEET_NAME);
  if (!listSheet) return { error: 'シート「' + SHEET_NAME + '」が見つかりません。' };

  // B1 見出しが無ければ付与
  if (kwSheet.getRange(1, 2).getValue() === '') {
    kwSheet.getRange(1, 2).setValue('処理済み');
  }

  const lastKwRow = kwSheet.getLastRow();
  if (lastKwRow < 2) return { error: '「' + KEYWORD_SHEET_NAME + '」シートのA2以降にキーワードを入力してください。' };

  // A列(KW)・B列(処理済み)をまとめて取得
  const data = kwSheet.getRange(2, 1, lastKwRow - 1, 2).getValues();

  // 未処理（A有り・B空）だけ抽出。row は実シート行番号。
  const targets = [];
  for (let i = 0; i < data.length; i++) {
    const kw = (data[i][0] || '').toString().trim();
    const done = (data[i][1] || '').toString().trim();
    if (kw !== '' && done === '') targets.push({ row: i + 2, keyword: kw });
  }

  if (targets.length === 0) return { noNew: true, processedKw: 0, appended: 0, skipped: 0 };

  ensureHeader(listSheet);

  // place_id 列（M=13）の見出し
  if (listSheet.getRange(1, 13).getValue() === '') {
    listSheet.getRange(1, 13).setValue('place_id');
  }

  // 既存リストの重複判定キーを収集（place_id と 店名+住所 の両方）
  const seenId = {};
  const seen = {};
  const lastListRow = listSheet.getLastRow();
  if (lastListRow >= 2) {
    const exist = listSheet.getRange(2, 1, lastListRow - 1, 13).getValues(); // A〜M
    for (let i = 0; i < exist.length; i++) {
      const pid = (exist[i][12] || '').toString().trim(); // M place_id
      if (pid !== '') seenId[pid] = true;
      const key = (exist[i][1] || '').toString().trim() + '|' + (exist[i][4] || '').toString().trim(); // B店名|E住所
      if (key !== '|') seen[key] = true;
    }
  }

  const now = new Date();
  let totalAppended = 0;
  let skipped = 0;

  for (let t = 0; t < targets.length; t++) {
    const keyword = targets[t].keyword;
    ss.toast('キーワード ' + (t + 1) + '/' + targets.length + '：' + keyword, '処理中', 5);

    let places;
    try {
      places = searchPlaces(keyword);
    } catch (e) {
      // APIエラーは処理済みにせず、次回リトライ
      Logger.log('APIエラー（リトライ対象）: ' + keyword + ' / ' + e.message);
      continue;
    }

    if (!places || places.length === 0) {
      listSheet.appendRow([keyword, '検索結果0件', '', '', '', '', '', '', '']);
      kwSheet.getRange(targets[t].row, 2).setValue(now); // 0件は正常結果として処理済み
      continue;
    }

    const rows = [];
    const ids = [];
    for (let i = 0; i < places.length; i++) {
      const row = buildRowForPlace(keyword, places[i]);
      const pid = (places[i].id || '').toString().trim();
      const key = (row[1] || '').toString().trim() + '|' + (row[4] || '').toString().trim();
      if (pid && seenId[pid]) { skipped++; continue; }       // place_id が既出
      if (key === '|' || seen[key]) { skipped++; continue; } // 店名+住所 が既出
      if (pid) seenId[pid] = true;
      seen[key] = true;
      rows.push(row);
      ids.push([pid]);
    }
    if (rows.length > 0) {
      const startRow = listSheet.getLastRow() + 1;
      appendRows(listSheet, rows);
      listSheet.getRange(startRow, 13, ids.length, 1).setValues(ids); // M列に place_id
      totalAppended += rows.length;
    }

    kwSheet.getRange(targets[t].row, 2).setValue(now); // この行を処理済みに
  }

  ss.toast('完了！ ' + totalAppended + ' 件追記 / ' + skipped + ' 件は重複スキップ。', '完了', 5);
  return { processedKw: targets.length, appended: totalAppended, skipped: skipped };
}

/**
 * 【手動用】リストの重複行（店名+住所が同一）を削除し、最初の1件だけ残す。
 * 一度だけ手動実行して既存の重複を掃除する用途。
 */
function removeListDuplicates() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) return;
  const last = sheet.getLastRow();
  if (last < 3) { ss.toast('対象データがありません。', '完了', 5); return; }
  const lastCol = sheet.getLastColumn();
  const values = sheet.getRange(2, 1, last - 1, lastCol).getValues();

  const seen = {};
  const dupRows = [];
  for (let i = 0; i < values.length; i++) {
    const name = (values[i][1] || '').toString().trim(); // B 店名
    const addr = (values[i][4] || '').toString().trim(); // E 住所
    if (name === '' || name === '検索結果0件' || name === 'APIエラー') continue;
    const key = name + '|' + addr;
    if (seen[key]) dupRows.push(i + 2);
    else seen[key] = true;
  }

  for (let j = dupRows.length - 1; j >= 0; j--) {
    sheet.deleteRow(dupRows[j]);
  }
  ss.toast(dupRows.length + ' 件の重複行を削除しました。', '完了', 5);
  Logger.log('重複削除: ' + dupRows.length + ' 行');
}

/**
 * スケジュール実行の本体（毎朝6時台）。新規が無ければ何もしない。
 */
function dailyKeywordCheck() {
  if (!API_KEY || API_KEY === 'ここにAPIキーを入力') { Logger.log('APIキー未設定のため中止'); return; }

  const result = runKeywordGeneration_();
  if (result.error) { Logger.log(result.error); return; }
  if (result.noNew) { Logger.log('新規キーワードなし。終了。'); return; }
  Logger.log('新規 ' + result.processedKw + ' KW処理 / ' + result.appended + ' 件追記');
}

/**
 * 毎朝6時台に dailyKeywordCheck を実行するトリガーを登録（1回だけ実行）。
 * 二重登録を防ぐため、同名の既存トリガーは削除してから作り直す。
 */
function setupDailyKeywordTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (tr) {
    if (tr.getHandlerFunction() === 'dailyKeywordCheck') {
      ScriptApp.deleteTrigger(tr);
    }
  });
  ScriptApp.newTrigger('dailyKeywordCheck')
    .timeBased()
    .everyDays(1)
    .atHour(6)
    .create();
  Logger.log('登録完了: 毎朝6時台に dailyKeywordCheck を実行します');
}
