/**
 * xcx-google-sheets 用 Google Apps Script (Web アプリ)
 *
 * スクリプトプロパティ（任意・プロジェクトの設定 > スクリプト プロパティ）:
 * - API_TOKEN: 書き込み時に必須とするトークン（公開 .sb3 では設定を強く推奨）
 * - ALLOWED_SHEETS: 書き込みを許可するシート名をカンマ区切りで指定（例: シート1,ログ）
 * - SPREADSHEET_ID: 対象スプレッドシートID（未指定時はこのスクリプトが紐付いたスプレッドシート）
 */

const MAX_ROW = 10000;
const MAX_COL = 100;
const MAX_APPEND_COLUMNS = 50;
const MAX_TEXT_LENGTH = 50000;
const LOCK_TIMEOUT_MS = 10000;

const CELL_REF_PATTERN = /^([A-Z]{1,3})([1-9]\d*)$/;
const PLAIN_TEXT_GUARD_PATTERN = /^(?:[=+\-@\t\r]|0\d+)/;

function doGet() {
  return jsonResponse_({
    ok: true,
    message: 'xcx-google-sheets GAS Web App is running'
  });
}

function doPost(e) {
  if (!e || !e.postData || typeof e.postData.contents !== 'string') {
    return jsonResponse_({ ok: false, error: 'リクエスト本文が空です' });
  }

  let payload;
  try {
    payload = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonResponse_({ ok: false, error: 'JSONの解析に失敗しました' });
  }

  if (!payload || typeof payload !== 'object' || Array.isArray(payload)) {
    return jsonResponse_({ ok: false, error: 'リクエスト形式が不正です' });
  }

  const props = PropertiesService.getScriptProperties();

  const expectedToken = (props.getProperty('API_TOKEN') || '').trim();
  if (expectedToken) {
    const receivedToken = String(payload.token || '').trim();
    if (!constantTimeEqual_(receivedToken, expectedToken)) {
      return jsonResponse_({ ok: false, error: 'トークンが一致しません' });
    }
  }

  const sheetName = String(payload.sheet || '').trim();
  if (!sheetName) {
    return jsonResponse_({ ok: false, error: 'シート名が指定されていません' });
  }

  const allowedSheetsRaw = (props.getProperty('ALLOWED_SHEETS') || '').trim();
  if (allowedSheetsRaw) {
    const allowedSheets = allowedSheetsRaw
      .split(',')
      .map(function (name) {
        return name.trim();
      })
      .filter(function (name) {
        return name.length > 0;
      });
    if (allowedSheets.indexOf(sheetName) === -1) {
      return jsonResponse_({
        ok: false,
        error: 'このシートへの書き込みは許可されていません: ' + sheetName
      });
    }
  }

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(LOCK_TIMEOUT_MS);

    const spreadsheet = getTargetSpreadsheet_(props);
    if (!spreadsheet) {
      return jsonResponse_({
        ok: false,
        error: 'スプレッドシートを取得できません。SPREADSHEET_ID を確認してください'
      });
    }

    const sheet = spreadsheet.getSheetByName(sheetName);
    if (!sheet) {
      return jsonResponse_({
        ok: false,
        error: 'シートが見つかりません: ' + sheetName
      });
    }

    if (payload.action === 'setCell') {
      return handleSetCell_(sheet, sheetName, payload);
    }

    if (payload.action === 'appendRow') {
      return handleAppendRow_(sheet, sheetName, payload);
    }

    return jsonResponse_({
      ok: false,
      error: '未対応の action です: ' + String(payload.action || '')
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  } finally {
    try {
      lock.releaseLock();
    } catch (ignore) {
      // ロック未取得時の解放エラーを無視
    }
  }
}

function handleSetCell_(sheet, sheetName, payload) {
  const cellRef = String(payload.cell || '').trim().toUpperCase();
  const parsedCell = parseCellRef_(cellRef);
  if (!parsedCell) {
    return jsonResponse_({ ok: false, error: 'セル指定が不正です（例: A1）: ' + cellRef });
  }
  if (parsedCell.row > MAX_ROW || parsedCell.col > MAX_COL) {
    return jsonResponse_({
      ok: false,
      error: 'セル範囲が上限を超えています（最大 ' + MAX_ROW + '行 x ' + MAX_COL + '列）'
    });
  }

  const prepared = prepareCellValue_(payload.value, payload.valueType || 'auto');
  if (!prepared.ok) {
    return jsonResponse_({ ok: false, error: prepared.error });
  }

  const range = sheet.getRange(parsedCell.row, parsedCell.col);
  const currentFormat = range.getNumberFormat();
  if (prepared.forcePlainText) {
    if (currentFormat !== '@') {
      range.setNumberFormat('@');
    }
  } else if (currentFormat === '@') {
    range.setNumberFormat('General');
  }

  range.setValue(prepared.value);

  return jsonResponse_({
    ok: true,
    action: 'setCell',
    sheet: sheetName,
    cell: cellRef,
    message: 'OK: ' + sheetName + '!' + cellRef + ' に保存しました'
  });
}

function handleAppendRow_(sheet, sheetName, payload) {
  if (!Array.isArray(payload.values) || payload.values.length === 0) {
    return jsonResponse_({ ok: false, error: 'values が空または配列ではありません' });
  }
  if (payload.values.length > MAX_APPEND_COLUMNS) {
    return jsonResponse_({
      ok: false,
      error: '列数が上限を超えています（最大 ' + MAX_APPEND_COLUMNS + '列）'
    });
  }

  const valueTypes = Array.isArray(payload.valueTypes) ? payload.valueTypes : [];
  const preparedItems = [];
  for (let i = 0; i < payload.values.length; i++) {
    const item = prepareCellValue_(payload.values[i], valueTypes[i] || 'auto');
    if (!item.ok) {
      return jsonResponse_({ ok: false, error: (i + 1) + '列目: ' + item.error });
    }
    preparedItems.push(item);
  }

  const targetRow = sheet.getLastRow() + 1;
  if (targetRow > MAX_ROW) {
    return jsonResponse_({
      ok: false,
      error: '行数が上限を超えています（最大 ' + MAX_ROW + '行）'
    });
  }

  const range = sheet.getRange(targetRow, 1, 1, preparedItems.length);
  const currentFormats = range.getNumberFormats()[0];
  let formatChanged = false;
  const nextFormats = [];
  const rowValues = [];

  for (let i = 0; i < preparedItems.length; i++) {
    const item = preparedItems[i];
    const current = currentFormats[i];
    let next = current;
    if (item.forcePlainText && current !== '@') {
      next = '@';
      formatChanged = true;
    } else if (!item.forcePlainText && current === '@') {
      next = 'General';
      formatChanged = true;
    }
    nextFormats.push(next);
    rowValues.push(item.value);
  }

  if (formatChanged) {
    range.setNumberFormats([nextFormats]);
  }
  range.setValues([rowValues]);

  return jsonResponse_({
    ok: true,
    action: 'appendRow',
    sheet: sheetName,
    row: targetRow,
    message: 'OK: ' + sheetName + ' の ' + targetRow + ' 行目に追加しました'
  });
}

function prepareCellValue_(rawValue, rawType) {
  const valueType = String(rawType || 'auto').trim().toLowerCase();

  if (valueType === 'string') {
    const str = rawValue === null || rawValue === undefined ? '' : String(rawValue);
    if (str.length > MAX_TEXT_LENGTH) {
      return { ok: false, error: '文字列が長すぎます（最大 ' + MAX_TEXT_LENGTH + '文字）' };
    }
    return { ok: true, value: str, forcePlainText: true };
  }

  if (valueType === 'number') {
    if (typeof rawValue !== 'number' || !isFinite(rawValue)) {
      return { ok: false, error: '有効な数値ではありません' };
    }
    return { ok: true, value: rawValue, forcePlainText: false };
  }

  if (valueType === 'boolean') {
    if (typeof rawValue !== 'boolean') {
      return { ok: false, error: '有効な真偽値ではありません' };
    }
    return { ok: true, value: rawValue, forcePlainText: false };
  }

  if (valueType !== 'auto') {
    return { ok: false, error: '未対応の valueType です: ' + valueType };
  }

  if (typeof rawValue === 'boolean') {
    return { ok: true, value: rawValue, forcePlainText: false };
  }
  if (typeof rawValue === 'number' && isFinite(rawValue)) {
    return { ok: true, value: rawValue, forcePlainText: false };
  }

  const str = rawValue === null || rawValue === undefined ? '' : String(rawValue);
  if (str.length > MAX_TEXT_LENGTH) {
    return { ok: false, error: '文字列が長すぎます（最大 ' + MAX_TEXT_LENGTH + '文字）' };
  }
  // 数式インジェクションや先頭ゼロ欠落（例: 00123）を防ぐためプレーンテキスト扱い
  const forcePlainText = PLAIN_TEXT_GUARD_PATTERN.test(str);
  return { ok: true, value: str, forcePlainText: forcePlainText };
}

function parseCellRef_(cellRef) {
  const match = CELL_REF_PATTERN.exec(cellRef);
  if (!match) {
    return null;
  }
  const letters = match[1];
  const row = Number(match[2]);
  if (!isFinite(row) || row < 1) {
    return null;
  }
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  return { row: row, col: col };
}

function getTargetSpreadsheet_(props) {
  const spreadsheetId = (props.getProperty('SPREADSHEET_ID') || '').trim();
  if (spreadsheetId) {
    return SpreadsheetApp.openById(spreadsheetId);
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function constantTimeEqual_(a, b) {
  const strA = String(a);
  const strB = String(b);
  const len = Math.max(strA.length, strB.length);
  let diff = strA.length ^ strB.length;
  for (let i = 0; i < len; i++) {
    const codeA = i < strA.length ? strA.charCodeAt(i) : 0;
    const codeB = i < strB.length ? strB.charCodeAt(i) : 0;
    diff |= codeA ^ codeB;
  }
  return diff === 0;
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}
