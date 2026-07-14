// スプレッドシートの「拡張機能 > Apps Script」に貼り付けて使う
// (このスクリプトはスプレッドシートに紐づけてデプロイすること)
//
// index.htmlの「確定」ボタンから { entries: [{price, qty, amount}, ...] } が届くたびに
// 1. 収支DBタブの末尾(次の未使用行)に、価格ごとに1行ずつ追記
// 2. 在庫管理タブの「在庫変動」ログに、合計個数分を1行追記
// を行う。ID列はどちらのタブも既存の採番の仕組みに任せて触らない。
// 「在庫個数管理(残個数)」はスプレッドシート側の数式で自動集計されるため触らない。

const ITEM_NAME = 'ロゴステッカー2026'; // 商品名(在庫アイテム名と収支の内容に使う)
const CATEGORY = 'グッズ';          // 在庫管理タブのカテゴリ
const SALES_CATEGORY = 'グッズ売上'; // 収支_DBタブのカテゴリ
const BASE_PRICE = 200; // アイテムマスターに登録済みの元値(この価格の時は単価列を空欄にする)

const SALES_SHEET_NAME = '収支_DB';
const SALES_START_ROW = 2;  // データが始まる行
const SALES_CHECK_COL = 2;  // B:日付(この列が空の行を書き込み先とする)
const SALES_DATE_COL = 2;   // B:日付
const SALES_CATEGORY_COL = 3; // C:カテゴリ
const SALES_CONTENT_COL = 4;  // D:内容
const SALES_AMOUNT_COL = 5;   // E:金額
const SALES_NOTE_COL = 8;     // H:備考
const SALES_ITEM_NAME_COL = 9; // I:アイテム名
const SALES_PRICE_COL = 10;   // J:単価
const SALES_QTY_COL = 11;     // K:個数
const SALES_TIMESTAMP_COL = 12; // L:タイムスタンプ

const INVENTORY_SHEET_NAME = '在庫管理';
const INV_START_ROW = 4;    // データが始まる行(1行目「構築中」・2行目ラベル・3行目見出しのため4行目から)
const INV_CHECK_COL = 4;    // D:アイテム名(この列が空の行を書き込み先とする)
const INV_DATE_COL = 3;     // C:日付
const INV_NAME_COL = 4;     // D:アイテム名
const INV_CATEGORY_COL = 5; // E:カテゴリ
const INV_DELTA_COL = 6;    // F:個数変動
const INV_REASON_COL = 7;   // G:変動理由
const INV_NOTE_COL = 8;     // H:備考

function doPost(e) {
  const data = JSON.parse(e.postData.contents); // { entries: [{ price, qty, amount }, ...], password }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const now = new Date();
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());

  const expectedPassword = Utilities.formatDate(now, ss.getSpreadsheetTimeZone(), 'yyyyMMdd');
  if (data.password !== expectedPassword) {
    return ContentService.createTextOutput(JSON.stringify({ result: 'error', message: 'invalid password' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  data.entries.forEach(entry => {
    appendSalesRow_(ss, today, now, entry);
  });
  sortSalesSheetByTimestamp_(ss);

  const totalQty = data.entries.reduce((sum, entry) => sum + entry.qty, 0);
  appendInventoryChangeRow_(ss, today, totalQty, data.memo);

  return ContentService.createTextOutput(JSON.stringify({ result: 'ok' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function appendSalesRow_(ss, today, now, entry) {
  const sheet = ss.getSheetByName(SALES_SHEET_NAME);
  const row = findNextEmptyRow_(sheet, SALES_CHECK_COL, SALES_START_ROW);
  const priceOverride = entry.price === BASE_PRICE ? '' : entry.price;

  sheet.getRange(row, SALES_DATE_COL).setValue(today);
  sheet.getRange(row, SALES_CATEGORY_COL).setValue(SALES_CATEGORY);
  sheet.getRange(row, SALES_CONTENT_COL).setValue(ITEM_NAME);
  sheet.getRange(row, SALES_AMOUNT_COL).setValue(entry.amount);
  sheet.getRange(row, SALES_NOTE_COL).setValue('Webより自動入力');
  sheet.getRange(row, SALES_ITEM_NAME_COL).setValue(ITEM_NAME);
  sheet.getRange(row, SALES_PRICE_COL).setValue(priceOverride);
  sheet.getRange(row, SALES_QTY_COL).setValue(-entry.qty);
  sheet.getRange(row, SALES_TIMESTAMP_COL).setValue(now);
}

function appendInventoryChangeRow_(ss, today, totalQty, memo) {
  const sheet = ss.getSheetByName(INVENTORY_SHEET_NAME);
  const row = findNextEmptyRow_(sheet, INV_CHECK_COL, INV_START_ROW);
  const reason = memo ? `販売(${memo})` : '販売';

  sheet.getRange(row, INV_DATE_COL).setValue(today);
  sheet.getRange(row, INV_NAME_COL).setValue(ITEM_NAME);
  sheet.getRange(row, INV_CATEGORY_COL).setValue(CATEGORY);
  sheet.getRange(row, INV_DELTA_COL).setValue(-totalQty);
  sheet.getRange(row, INV_REASON_COL).setValue(reason);
  sheet.getRange(row, INV_NOTE_COL).setValue('Webより自動入力');
}

// 収支_DBのデータ行(SALES_START_ROW〜実際にデータが入っている最終行)をタイムスタンプ昇順に並べ替える
// (フォーム経由・Web経由など書き込み元が複数あっても、登録順の見た目を保つため)
function sortSalesSheetByTimestamp_(ss) {
  const sheet = ss.getSheetByName(SALES_SHEET_NAME);
  const maxRow = sheet.getMaxRows();
  const values = sheet.getRange(SALES_START_ROW, SALES_CHECK_COL, maxRow - SALES_START_ROW + 1, 1).getValues();

  let lastUsedRow = SALES_START_ROW - 1;
  for (let i = 0; i < values.length; i++) {
    if (values[i][0] !== '' && values[i][0] !== null) {
      lastUsedRow = SALES_START_ROW + i;
    }
  }
  if (lastUsedRow < SALES_START_ROW) return;

  const range = sheet.getRange(SALES_START_ROW, 1, lastUsedRow - SALES_START_ROW + 1, sheet.getLastColumn());
  range.sort({ column: SALES_TIMESTAMP_COL, ascending: true });
}

// startRow以降でcheckColの値が空になっている最初の行番号を返す(既存のID採番済み空行があればそこを使う)
function findNextEmptyRow_(sheet, checkCol, startRow) {
  const lastRow = sheet.getMaxRows();
  const values = sheet.getRange(startRow, checkCol, lastRow - startRow + 1, 1).getValues();
  for (let i = 0; i < values.length; i++) {
    if (values[i][0] === '' || values[i][0] === null) {
      return i + startRow;
    }
  }
  return lastRow + 1;
}

// エディタから直接動作確認するためのテスト関数(実行時にこちらを選んで実行する)
function testDoPost() {
  const password = Utilities.formatDate(new Date(), SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyyMMdd');
  const fakeEvent = {
    postData: {
      contents: JSON.stringify({
        entries: [
          { price: 200, qty: 3, amount: 600 },
          { price: 100, qty: 2, amount: 200 }
        ],
        password: password,
        memo: 'テスト'
      })
    }
  };

  const result = doPost(fakeEvent);
  Logger.log(result.getContent());
}
