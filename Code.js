/**
 * 製造ラベル発行Webアプリ（A-one 62295）サーバー側処理
 * 参照先スプレッドシートIDは「アプリ設定」シートから取得（開発版→運用版への切替を容易化）
 */

// 設定シートを持つスプレッドシートID（コンテナバウンドなら空文字 '' でOK）
const CONFIG_SPREADSHEET_ID = '';
const CONFIG_SHEET_NAME = 'アプリ設定';
const CONFIG_KEY_SHARED_SS_ID = '差分チェッカー共有シートID';

const SHEET_NAMES_ = {
  ALL_MASTER: '全商品マスタ',
  PRODUCT_LIST: '商品リスト',
  ADD_REQUESTS: '商品追加申請',
  PRINT_HISTORY: '印刷履歴'
};

function doGet(e) {
  return HtmlService.createTemplateFromFile('LabelPrinter')
    .evaluate()
    .setTitle('A-one 62295 ラベルシール発行システム')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getConfigSpreadsheet_() {
  if (CONFIG_SPREADSHEET_ID && String(CONFIG_SPREADSHEET_ID).trim() !== '') {
    return SpreadsheetApp.openById(String(CONFIG_SPREADSHEET_ID).trim());
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error('設定用スプレッドシートが見つかりません。CONFIG_SPREADSHEET_ID を設定してください。');
  }
  return active;
}

function getConfiguredSharedSpreadsheetId_() {
  const cache = CacheService.getScriptCache();
  const cachedId = cache.get('SHARED_SS_ID_V1');
  if (cachedId) {
    return cachedId;
  }

  const cfgSs = getConfigSpreadsheet_();
  let cfgSh = cfgSs.getSheetByName(CONFIG_SHEET_NAME);
  if (!cfgSh) {
    cfgSh = cfgSs.insertSheet(CONFIG_SHEET_NAME);
    cfgSh.getRange(1, 1, 2, 2).setValues([
      ['設定項目', '値'],
      [CONFIG_KEY_SHARED_SS_ID, '']
    ]);
    throw new Error('「' + CONFIG_SHEET_NAME + '」シートを作成しました。B2セルに差分チェッカー共有シートIDを入力してください。');
  }

  const lastRow = cfgSh.getLastRow();
  let targetId = '';
  if (lastRow >= 2) {
    const rows = cfgSh.getRange(2, 1, lastRow - 1, 2).getValues();
    for (let i = 0; i < rows.length; i++) {
      const k = String(rows[i][0] || '').trim();
      const v = String(rows[i][1] || '').trim();
      if (k === CONFIG_KEY_SHARED_SS_ID && v) {
        targetId = v;
        break;
      }
    }
  }

  if (!targetId) {
    throw new Error('「' + CONFIG_SHEET_NAME + '」シートの「' + CONFIG_KEY_SHARED_SS_ID + '」にIDが入力されていません。');
  }

  cache.put('SHARED_SS_ID_V1', targetId, 300); // 5分キャッシュ
  return targetId;
}

/**
 * 設定シートのIDを変更したあと、即時反映したい場合に実行するヘルパー
 */
function clearSharedSpreadsheetCache() {
  CacheService.getScriptCache().remove('SHARED_SS_ID_V1');
  return getConfiguredSharedSpreadsheetId_();
}

function getSharedSpreadsheet_() {
  const ssId = getConfiguredSharedSpreadsheetId_();
  return SpreadsheetApp.openById(ssId);
}

function getOrCreateSheet_(ss, sheetName, headers) {
  let sh = ss.getSheetByName(sheetName);
  if (!sh) {
    sh = ss.insertSheet(sheetName);
  }
  if (sh.getLastRow() === 0 && Array.isArray(headers) && headers.length > 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sh;
}

function normalizeCode_(val) {
  return String(val || '')
    .replace(/[Ａ-Ｚａ-ｚ０-９]/g, function(s) {
      return String.fromCharCode(s.charCodeAt(0) - 0xFEE0);
    })
    .trim();
}

function getProductMasterList() {
  const ss = getSharedSpreadsheet_();
  const sh = getOrCreateSheet_(ss, SHEET_NAMES_.PRODUCT_LIST, [
    'レコード番号',
    '商品名',
    '現在発行済みの最大連番'
  ]);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];

  const values = sh.getRange(2, 1, lastRow - 1, 3).getValues();
  const list = [];
  for (let i = 0; i < values.length; i++) {
    const recNo = normalizeCode_(values[i][0]);
    const prodName = String(values[i][1] || '').trim();
    if (!recNo && !prodName) continue;
    list.push({
      recordNo: recNo,
      productName: prodName,
      maxSerial: String(values[i][2] || '000').trim()
    });
  }
  return list;
}

function getAllProductMaster() {
  SpreadsheetApp.flush();
  const ss = getSharedSpreadsheet_();
  const sh = getOrCreateSheet_(ss, SHEET_NAMES_.ALL_MASTER, [
    'レコード番号',
    'レシピ名-------------------------------'
  ]);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];

  const values = sh.getRange(2, 1, lastRow - 1, 2).getValues();
  const list = [];
  for (let i = 0; i < values.length; i++) {
    const recNo = normalizeCode_(values[i][0]);
    const prodName = String(values[i][1] || '').trim();
    if (!recNo && !prodName) continue;
    list.push({
      recordNo: recNo,
      productName: prodName
    });
  }
  return list;
}

function requestProductAddition(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const recNo = normalizeCode_(payload && payload.recordNo);
    const prodName = String((payload && payload.productName) || '').trim();
    if (!prodName) {
      return { success: false, message: '商品名が空です。' };
    }

    const ss = getSharedSpreadsheet_();
    const sh = getOrCreateSheet_(ss, SHEET_NAMES_.ADD_REQUESTS, [
      '申請日時',
      'レコード番号',
      '商品名',
      '状態'
    ]);

    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
    sh.appendRow([nowStr, recNo, prodName, '未承認']);
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function getPendingProductRequests() {
  const ss = getSharedSpreadsheet_();
  const sh = getOrCreateSheet_(ss, SHEET_NAMES_.ADD_REQUESTS, [
    '申請日時',
    'レコード番号',
    '商品名',
    '状態'
  ]);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];

  const values = sh.getRange(2, 1, lastRow - 1, 4).getValues();
  const pending = [];
  for (let i = 0; i < values.length; i++) {
    const status = String(values[i][3] || '').trim();
    if (status === '未承認') {
      const rawDate = values[i][0];
      const dateStr = (rawDate instanceof Date)
        ? Utilities.formatDate(rawDate, Session.getScriptTimeZone() || 'Asia/Tokyo', 'yyyy/MM/dd HH:mm')
        : String(rawDate || '');
      pending.push({
        rowIndex: i + 2,
        date: dateStr,
        recordNo: normalizeCode_(values[i][1]),
        productName: String(values[i][2] || '').trim(),
        status: status
      });
    }
  }
  return pending;
}

function approveProductRequest(rowIndex, recordNo, productName) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const cleanNo = normalizeCode_(recordNo);
    const cleanName = String(productName || '').trim();
    const targetRow = Number(rowIndex);

    const ss = getSharedSpreadsheet_();
    const reqSh = getOrCreateSheet_(ss, SHEET_NAMES_.ADD_REQUESTS, [
      '申請日時',
      'レコード番号',
      '商品名',
      '状態'
    ]);
    const listSh = getOrCreateSheet_(ss, SHEET_NAMES_.PRODUCT_LIST, [
      'レコード番号',
      '商品名',
      '現在発行済みの最大連番'
    ]);

    if (targetRow >= 2 && targetRow <= reqSh.getLastRow()) {
      reqSh.getRange(targetRow, 4).setValue('承認済');
    }

    const existingLastRow = listSh.getLastRow();
    let alreadyExists = false;
    if (existingLastRow >= 2) {
      const existingVals = listSh.getRange(2, 1, existingLastRow - 1, 2).getValues();
      for (let i = 0; i < existingVals.length; i++) {
        if (normalizeCode_(existingVals[i][0]) === cleanNo) {
          alreadyExists = true;
          break;
        }
      }
    }

    if (!alreadyExists && cleanNo) {
      listSh.appendRow([cleanNo, cleanName, '000']);
    }

    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function debugLabelDataSource() {
  CacheService.getScriptCache().remove('SHARED_SS_ID_V1');
  const sharedSs = getSharedSpreadsheet_();
  const sheets = sharedSs.getSheets();
  Logger.log('シート一覧: ' + sheets.map(function(s) { return s.getName(); }).join(', '));

  sheets.forEach(function(sh) {
    const name = sh.getName();
    if (name.indexOf('マスタ') !== -1 || name.indexOf('商品') !== -1) {
      const lastRow = sh.getLastRow();
      if (lastRow >= 2) {
        const vals = sh.getRange(2, 1, lastRow - 1, 2).getValues();
        for (let i = 0; i < vals.length; i++) {
          if (normalizeCode_(vals[i][0]) === '6273') {
            Logger.log('発見 -> シート名: [' + name + '] / ' + (i + 2) + '行目 / B列: [' + vals[i][1] + ']');
          }
        }
      }
    }
  });
}

function debugGetAllProductMaster() {
  const ss = getSharedSpreadsheet_();
  const sh = getOrCreateSheet_(ss, SHEET_NAMES_.ALL_MASTER, [
    'レコード番号',
    'レシピ名-------------------------------'
  ]);
  Logger.log('参照シート名: ' + sh.getName() + ' / 最終行: ' + sh.getLastRow());
  const topRows = sh.getRange(2, 1, Math.min(5, sh.getLastRow() - 1), 2).getValues();
  Logger.log('2〜6行目(A:B): ' + JSON.stringify(topRows));

  const list = getAllProductMaster();
  Logger.log('getAllProductMaster 件数: ' + list.length);
  Logger.log('6273 検索結果: ' + JSON.stringify(list.find(function(x) { return x.recordNo === '6273'; })));
  Logger.log('先頭3件: ' + JSON.stringify(list.slice(0, 3)));
}

/**
 * 印刷ボタン押下時に「印刷履歴」へ追記し、「商品リスト」D列の最終印刷日を上書きする
 */
function recordPrintHistory(items) {
  if (!Array.isArray(items) || items.length === 0) {
    return { success: false, message: '記録対象がありません。' };
  }

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    const ss = getSharedSpreadsheet_();
    const tz = Session.getScriptTimeZone() || 'Asia/Tokyo';
    const now = new Date();
    const nowDateTimeStr = Utilities.formatDate(now, tz, 'yyyy/MM/dd HH:mm:ss');
    const todayStr = Utilities.formatDate(now, tz, 'yyyy/MM/dd');

    // 1. 「印刷履歴」シートへ一括追記
    const histSh = getOrCreateSheet_(ss, SHEET_NAMES_.PRINT_HISTORY, [
      '印刷日時',
      'レコード番号',
      '商品名',
      '賞味期限',
      '印刷枚数'
    ]);

    const histRows = [];
    const printedCodeSet = {};

    for (let i = 0; i < items.length; i++) {
      const it = items[i] || {};
      const qty = Number(it.qty) || 0;
      if (qty <= 0) continue;

      const recNo = normalizeCode_(it.recordNo);
      const prodName = String(it.productName || '').trim();
      const expText = it.isBlank ? '空欄' : String(it.expiryDate || '').trim();

      histRows.push([nowDateTimeStr, recNo, prodName, expText, qty]);
      if (recNo) {
        printedCodeSet[recNo] = true;
      }
    }

    if (histRows.length > 0) {
      histSh.getRange(histSh.getLastRow() + 1, 1, histRows.length, 5).setValues(histRows);
    }

    // 2. 「商品リスト」シートのD列（最終印刷日）を上書き
    const listSh = ss.getSheetByName(SHEET_NAMES_.PRODUCT_LIST);
    if (listSh && listSh.getLastRow() >= 2 && Object.keys(printedCodeSet).length > 0) {
      // D1に見出しがなければセット
      if (!String(listSh.getRange(1, 4).getValue() || '').trim()) {
        listSh.getRange(1, 4).setValue('最終印刷日');
      }

      const lastRow = listSh.getLastRow();
      const codes = listSh.getRange(2, 1, lastRow - 1, 1).getValues();
      const colD = listSh.getRange(2, 4, lastRow - 1, 1).getValues();

      let updated = false;
      for (let r = 0; r < codes.length; r++) {
        const recNo = normalizeCode_(codes[r][0]);
        if (printedCodeSet[recNo]) {
          colD[r][0] = todayStr;
          updated = true;
        }
      }

      if (updated) {
        listSh.getRange(2, 4, lastRow - 1, 1).setValues(colD);
      }
    }

    SpreadsheetApp.flush();
    return { success: true, count: histRows.length };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}