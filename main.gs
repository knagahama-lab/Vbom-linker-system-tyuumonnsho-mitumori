// ==========================================
// ファイル: main.gs
// 受注紐付けシステム (Standalone BOM Linker - Pro)
// エクセル完全互換（CRUD編集）対応版
// ==========================================

const APP_CONFIG = {
  SHEET_QUOTE: '見積書', 
  SHEET_TARGET: '受注紐付けシート' 
};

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
 * 【API】注文番号での既存データ読み込み
 */
function apiGetBomLinkByOrderNo(orderNo) {
  try {
    if (!orderNo) return { success: false, error: '注文書番号が指定されていません' };
    
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(APP_CONFIG.SHEET_TARGET);
    if (!sheet) return { success: true, items: [] }; // まだ未作成

    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return { success: true, items: [] };

    // ヘッダーが '注文書番号'(0), '品目コード'(1), '品名'(2), '単価'(3), '紐付け見積No.'(4), 'ステータス'(5), '日時'(6)
    var items = [];
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(orderNo).trim()) {
        items.push({
          itemCode: String(data[i][1] || ''),
          itemName: String(data[i][2] || ''),
          unitPrice: Number(data[i][3]) || 0,
          quoteNo: String(data[i][4] || ''),
          rowStatus: String(data[i][5] || '未紐付け')
        });
      }
    }

    return { success: true, items: items };
  } catch (e) {
    Logger.log('[API ERROR] apiGetBomLinkByOrderNo: ' + e.message);
    return { success: false, error: e.message };
  }
}

/**
 * 【API】紐付けデータの同期（既存削除→一括保存）処理
 */
function apiSaveBomLinkBulk(payload) {
  try {
    if (!payload || !payload.orderNo) return { success: false, error: '注文書番号が必要です' };
    
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(APP_CONFIG.SHEET_TARGET);
    
    // シートが無ければ自動生成
    if (!sheet) {
      sheet = ss.insertSheet(APP_CONFIG.SHEET_TARGET);
      var headers = ['注文書番号', '品目コード', '品名', '単価', '紐付け見積No.', 'ステータス', '最終更新日時'];
      var hRange = sheet.getRange(1, 1, 1, headers.length);
      hRange.setValues([headers]);
      hRange.setBackground('#f3f4f6').setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
    
    // 既存データの削除ロジック（後方から削除して行ズレを防ぐ）
    var data = sheet.getDataRange().getValues();
    var orderNoToFind = String(payload.orderNo).trim();
    for (var i = data.length - 1; i >= 1; i--) {
      // data[i][0] が 注文書番号
      if (String(data[i][0]).trim() === orderNoToFind) {
        sheet.deleteRow(i + 1); // deleteRowは1-indexed
      }
    }
    
    // 新しい最新の行情報をインサート
    if (payload.rows && payload.rows.length > 0) {
      var timestamp = new Date();
      var newRows = [];

      payload.rows.forEach(function(r) {
        if (!r.itemCode && !r.itemName) return; // 空行スキップ
        newRows.push([
          orderNoToFind,
          r.itemCode || '',
          r.itemName || '',
          Number(r.unitPrice) || 0,
          r.quoteNo || '',
          r.rowStatus || '未手配', // デフォルト設定
          timestamp
        ]);
      });

      if (newRows.length > 0) {
        var lastRow = sheet.getLastRow();
        // 万が一ステータス列を追加していない古いシートなら、列幅を合わせるための確保
        if (sheet.getMaxColumns() < 7) {
          sheet.insertColumnsAfter(sheet.getMaxColumns(), 7 - sheet.getMaxColumns());
        }
        sheet.getRange(lastRow + 1, 1, newRows.length, 7).setValues(newRows);
      }
      return { success: true, message: 'データを最新状態に同期（上書き）しました' };
    }
    
    return { success: true, message: 'すべての明細行が削除・クリアされました' };
  } catch (e) {
    Logger.log('[API ERROR] apiSaveBomLinkBulk: ' + e.message);
    return { success: false, error: e.message };
  }
}

/**
 * 【API】CSVエクスポート用に全件取得
 */
function apiGetAllBomLinks() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(APP_CONFIG.SHEET_TARGET);
    if (!sheet) return { success: true, data: [] }; 
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: true, data: [] };
    var data = sheet.getDataRange().getValues();
    return { success: true, data: data };
  } catch (e) {
    return { success: false, error: e.message };
  }
}
