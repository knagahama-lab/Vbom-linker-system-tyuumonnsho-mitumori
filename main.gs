// ==========================================
// ファイル: main.gs
// 受注紐付けシステム (Standalone BOM Linker)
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
    .setTitle('受注・見積紐付けシステム')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * 外部HTMLファイルを読み込むための関数
 */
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
    // フォールバック（色々な呼び方に対応）
    if (!sheet) sheet = ss.getSheetByName('見積管理');
    if (!sheet) sheet = ss.getSheetByName('見積一覧');
    
    if (!sheet) return { success: false, error: '見積書のシートが見つかりません。設定を確認してください。', items: [] };

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: true, items: [] };

    // 環境に依存しにくくするため、データ範囲全体を取得して動的に解釈する
    var data = sheet.getDataRange().getValues();
    var headers = data[0];
    var items = [];
    
    for (var i = 1; i < data.length; i++) {
        var row = data[i];
        var obj = {};
        headers.forEach(function(h, idx) { obj[h] = row[idx]; });
        
        var quoteNo = obj['見積号'] || obj['見積書番号'] || obj['見積番号'] || row[1] || '';
        var itemName = obj['品名'] || row[6] || '';
        
        if (!quoteNo && !itemName) continue;

        items.push({
            quoteNo: String(quoteNo),
            itemName: String(itemName),
            spec: String(obj['仕様'] || row[7] || ''),
            unitPrice: Number(obj['単価'] || row[10]) || 0
        });
    }

    return { success: true, items: items };
  } catch (e) {
    Logger.log('[API ERROR] apiGetQuoteLinesForBom: ' + e.message);
    return { success: false, error: e.message, items: [] };
  }
}

/**
 * 【API】紐付けデータの非同期保存処理
 */
function apiSaveBomLink(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(APP_CONFIG.SHEET_TARGET);
    
    // ノーコード環境用に、シートが無ければ自動生成
    if (!sheet) {
      sheet = ss.insertSheet(APP_CONFIG.SHEET_TARGET);
      var headers = ['注文書番号', '品目コード', '品名', '単価', '紐付け見積No.', '登録日時'];
      var hRange = sheet.getRange(1, 1, 1, headers.length);
      hRange.setValues([headers]);
      hRange.setBackground('#f3f4f6').setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
    
    var rowData = [
      payload.orderNo || '',
      payload.itemCode || '',
      payload.itemName || '',
      payload.unitPrice || 0,
      payload.quoteNo || '',
      new Date() 
    ];
    
    sheet.appendRow(rowData);
    
    return { success: true, message: '保存が完了しました' };
  } catch (e) {
    Logger.log('[API ERROR] apiSaveBomLink: ' + e.message);
    return { success: false, error: e.message };
  }
}
