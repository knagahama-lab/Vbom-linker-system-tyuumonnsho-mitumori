// ==========================================
// ファイル: main.gs
// 受注紐付けシステム (Standalone BOM Linker - Pro)
// ==========================================

const APP_CONFIG = {
  SHEET_QUOTE: '見積書', // 検索対象となる過去の見積が保存されているシート名
  SHEET_TARGET: '受注紐付けシート' // 確定データの保存先シート名
};

/**
 * アプリの初期表示
 */
function doGet(e) {
  var template = HtmlService.createTemplateFromFile('index');
  return template.evaluate()
    .setTitle('Professional BOM Linker')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * 【API】見積書データの非同期取得
 */
function apiGetQuoteLinesForBom() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(APP_CONFIG.SHEET_QUOTE);
    // フォールバック
    if (!sheet) sheet = ss.getSheetByName('見積管理');
    if (!sheet) sheet = ss.getSheetByName('見積一覧');
    if (!sheet) sheet = ss.getSheetByName('見積書体系');
    
    if (!sheet) return { success: false, error: '見積書のシートが見つかりません。設定を確認してください。', items: [] };

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: true, items: [] };

    var data = sheet.getDataRange().getValues();
    var headers = data[0];
    var items = [];
    
    for (var i = 1; i < data.length; i++) {
        var row = data[i];
        var obj = {};
        headers.forEach(function(h, idx) { obj[h] = row[idx]; });
        
        // 品名またはコードで紐付けるので、必ずどちらかは拾う
        var quoteNo = obj['見積号'] || obj['見積書番号'] || obj['見積番号'] || row[1] || '';
        var itemName = obj['品名'] || row[6] || '';
        
        if (!quoteNo && !itemName) continue;

        items.push({
            quoteNo: String(quoteNo),
            itemName: String(itemName),
            spec: String(obj['仕様'] || row[7] || ''),
            unitPrice: Number(obj['単価'] || row[10]) || 0
            // 必要に応じて製品画像URLや仕入先も入れられる拡張構造
        });
    }

    return { success: true, items: items };
  } catch (e) {
    Logger.log('[API ERROR] apiGetQuoteLinesForBom: ' + e.message);
    return { success: false, error: e.message, items: [] };
  }
}

/**
 * 【API】紐付けデータの一括保存処理 (Bulk Insert)
 */
function apiSaveBomLinkBulk(payload) {
  try {
    if (!payload || !payload.rows || payload.rows.length === 0) {
      return { success: false, error: '保存するデータがありません' };
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(APP_CONFIG.SHEET_TARGET);
    
    // シートが無ければ自動生成
    if (!sheet) {
      sheet = ss.insertSheet(APP_CONFIG.SHEET_TARGET);
      var headers = ['注文書番号', '品目コード', '品名', '単価', '紐付け見積No.', '登録日時'];
      var hRange = sheet.getRange(1, 1, 1, headers.length);
      hRange.setValues([headers]);
      hRange.setBackground('#f3f4f6').setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
    
    var orderNo = payload.orderNo || '';
    var timestamp = new Date();
    var newRows = [];

    payload.rows.forEach(function(r) {
      if (!r.itemCode && !r.itemName) return; // 空行スキップ
      newRows.push([
        orderNo,
        r.itemCode || '',
        r.itemName || '',
        Number(r.unitPrice) || 0,
        r.quoteNo || '',
        timestamp
      ]);
    });

    if (newRows.length > 0) {
      var lastRow = sheet.getLastRow();
      sheet.getRange(lastRow + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
    }
    
    return { success: true, message: newRows.length + '行の保存が完了しました' };
  } catch (e) {
    Logger.log('[API ERROR] apiSaveBomLinkBulk: ' + e.message);
    return { success: false, error: e.message };
  }
}

/**
 * 【API】CSVエクスポート用に全てのBOM紐付けデータを取得する
 */
function apiGetAllBomLinks() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(APP_CONFIG.SHEET_TARGET);
    
    if (!sheet) return { success: true, data: [] }; // まだ未作成なら空

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: true, data: [] };

    var data = sheet.getDataRange().getValues();
    // ヘッダーごとフロントに返却する
    return { success: true, data: data };

  } catch (e) {
    return { success: false, error: e.message };
  }
}
