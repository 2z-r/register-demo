/**
 * レジアプリからのPOSTを受け取り、スプレッドシートに書き込む。
 * 商品が増減しても、送られてきた productNames に合わせて
 * 列（◯◯_個数・◯◯_売上）を自動で作り直す。
 *
 * 【設置手順】
 * 1. 書き込み先にしたいGoogleスプレッドシートを開く
 * 2. 拡張機能 → Apps Script を開く
 * 3. 既存のコードを全て削除し、このファイルの内容を貼り付けて保存
 * 4. 右上の「デプロイ」→「新しいデプロイ」
 *    - 種類: ウェブアプリ
 *    - 実行するユーザー: 自分
 *    - アクセスできるユーザー: 全員
 * 5. 発行されたURLを、レジアプリの「集計」タブの
 *    スプレッドシート連携URL欄に貼り付けて保存
 * 6. 商品を追加・変更した場合もこのスクリプトの修正は不要
 *    （次回送信時に自動で列が追加されます）
 */

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const rows = data.rows || [];
    const productNames = data.productNames || [];
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const renames = data.renames || [];
    applyRenames(sheet, renames);   // 商品名の変更をシートの見出しに反映（ensureHeaders より前） 
    applyDeletes(sheet, data.deletes || []);   // 取消した取引の行を削除（上書き処理より前）
    // 想定する列構成：取引ID・日付・時刻・(商品名_個数・商品名_売上)×N・合計・預り金・おつり
    const headers = ['取引ID', '日付', '時刻'];
    productNames.forEach(name => {
      headers.push(name + '_個数');
      headers.push(name + '_売上');
    });
    headers.push('合計', '預り金', 'おつり');

    ensureHeaders(sheet, headers);

    // 書き込みは「今のシートの1行目の見出し」に合わせて列ごとに行う。
    // （商品の追加・削除・名前変更・並び替えがあっても、値が別の列にずれない）
    const sheetHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

       // 取引IDが既にシートの何行目にあるかを調べる（同じIDなら上書きするため）
    const idCol = sheetHeaders.indexOf('取引ID') + 1;   // 取引ID列の位置（1始まり）
    const idRowMap = {};
    const lastRow = sheet.getLastRow();
    if (idCol > 0 && lastRow >= 2) {
      const ids = sheet.getRange(2, idCol, lastRow - 1, 1).getValues();
      ids.forEach((r, i) => {
        const key = String(r[0]);
        if (key !== '' && !(key in idRowMap)) idRowMap[key] = i + 2;
      });
    }

    let added = 0, updated = 0;
    rows.forEach(row => {
      const line = sheetHeaders.map(h => {
        if (h === '取引ID') return row.id;
        if (h === '日付') return row.date;
        if (h === '時刻') return row.time;
        if (h === '合計') return row.total;
        if (h === '預り金') return row.received;
        if (h === 'おつり') return row.change;
        if (String(h).endsWith('_個数')) return row[String(h).slice(0, -3) + '_qty'] || 0;
        if (String(h).endsWith('_売上')) return row[String(h).slice(0, -3) + '_amount'] || 0;
        return '';
      });

      const key = String(row.id);
      if (key in idRowMap) {
        // 同じ取引IDの行がある → その行を上書き
        sheet.getRange(idRowMap[key], 1, 1, line.length).setValues([line]);
        updated++;
      } else {
        // 無ければ末尾に追加
        sheet.appendRow(line);
        idRowMap[key] = sheet.getLastRow();
        added++;
      }
    });

    // 書き込みのあと、日付→時刻→取引IDの順（古い順）に並べ替える
    sortByDateTime(sheet);

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok', count: rows.length, added: added, updated: updated }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * 1行目のヘッダーが最新の商品構成と一致しているか確認し、
 * 足りない列があれば追加する（既存データ列はそのまま保持）。
 */
function ensureHeaders(sheet, headers) {
  const lastCol = sheet.getLastColumn();
  const currentHeaders = lastCol > 0
    ? sheet.getRange(1, 1, 1, lastCol).getValues()[0]
    : [];

  if (currentHeaders.length === 0) {
    // 初回：ヘッダーをそのまま書き込む
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    return;
  }

  // 既存ヘッダーに無い列だけ末尾（合計/預り金/おつりの手前）に追加する
  const tailLabels = ['合計', '預り金', 'おつり'];
  const existingSet = new Set(currentHeaders);
  const newProductCols = headers.filter(h => !existingSet.has(h) && !tailLabels.includes(h));

  if (newProductCols.length > 0) {
    // 末尾の集計列（合計/預り金/おつり）が既にあれば、その手前に挿入
    let insertAt = currentHeaders.length + 1;
    const firstTailIdx = currentHeaders.findIndex(h => tailLabels.includes(h));
    if (firstTailIdx !== -1) insertAt = firstTailIdx + 1;

    sheet.insertColumnsBefore(insertAt, newProductCols.length);
    sheet.getRange(1, insertAt, 1, newProductCols.length).setValues([newProductCols]);
  }

  // 合計/預り金/おつり列が無ければ末尾に追加
  const refreshedHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const missingTail = tailLabels.filter(h => !refreshedHeaders.includes(h));
  if (missingTail.length > 0) {
    const startCol = sheet.getLastColumn() + 1;
    sheet.getRange(1, startCol, 1, missingTail.length).setValues([missingTail]);
  }
}

/**
 * 商品名が変わったとき、シートの見出し（◯◯_個数・◯◯_売上）を新しい名前に書き換える。
 * 新しい名前の列が既にある場合は、何もしない。
 */
function applyRenames(sheet, renames) {
  const lastCol = sheet.getLastColumn();
  if (!renames.length || lastCol === 0) return;
  const range = sheet.getRange(1, 1, 1, lastCol);
  const headers = range.getValues()[0];
  renames.forEach(r => {
    ['_個数', '_売上'].forEach(suffix => {
      const from = r.from + suffix;
      const to = r.to + suffix;
      const i = headers.indexOf(from);
      if (i === -1) return;
      if (headers.indexOf(to) !== -1) return;
      headers[i] = to;
    });
  });
  range.setValues([headers]);
}

/**
 * 取消した取引（取引IDの一覧）の行を、シートから削除する。
 * 同じ取引IDの行が複数あれば、すべて削除する。見つからないIDは無視する。
 */
function applyDeletes(sheet, deletes) {
  const lastCol = sheet.getLastColumn();
  const lastRow = sheet.getLastRow();
  if (!deletes.length || lastCol === 0 || lastRow < 2) return;
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const idCol = headers.indexOf('取引ID') + 1;
  if (idCol === 0) return;
  const targets = new Set(deletes.map(String));
  const ids = sheet.getRange(2, idCol, lastRow - 1, 1).getValues();
  const rowsToDelete = [];
  ids.forEach((r, i) => {
    if (targets.has(String(r[0]))) rowsToDelete.push(i + 2);
  });
  // 下の行から消す（上から消すと、行の番号がずれるため）
  rowsToDelete.reverse().forEach(rowNum => sheet.deleteRow(rowNum));
}

function testPost() {
  const e = { postData: { contents: JSON.stringify({
    rows: [{ id: 'test1', date: '2026/10/20', time: '12:00', total: 500, received: 500, change: 0,
             '焼きそば１_qty': 1, '焼きそば１_amount': 500 }],
    productNames: ['焼きそば１'],
    renames: []
  }) } };
  Logger.log(doPost(e).getContent());
}

/**
 * データ行を、日付→時刻→取引IDの昇順（古い順）に並べ替える。
 * 見出し（1行目）は動かさない。
 * 注意：表の右隣や下に、手で書いた合計や計算式を置いていると、行が混ざることがある。
 */
function sortByDateTime(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 3 || lastCol === 0) return;
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const dateCol = headers.indexOf('日付') + 1;
  const timeCol = headers.indexOf('時刻') + 1;
  const idCol = headers.indexOf('取引ID') + 1;
  if (dateCol === 0 || timeCol === 0) return;
  const keys = [{ column: dateCol, ascending: true }, { column: timeCol, ascending: true }];
  if (idCol > 0) keys.push({ column: idCol, ascending: true });
  sheet.getRange(2, 1, lastRow - 1, lastCol).sort(keys);
}
