/**
 * xcx-google-sheets 用 Google Apps Script (Web アプリ)
 *
 * スクリプトプロパティ（任意・プロジェクトの設定 > スクリプト プロパティ）:
 * - ALLOWED_SHEETS: アクセスを許可するシート名をカンマ区切りで指定（例: シート1,ログ）
 * - SPREADSHEET_ID: 対象スプレッドシートID（未指定時はこのスクリプトが紐付いたスプレッドシート）
 */

const MAX_ROW = 10000;
const MAX_COL = 100;
const MAX_APPEND_COLUMNS = 50;
const MAX_TEXT_LENGTH = 50000;
const LOCK_TIMEOUT_MS = 10000;

const CELL_REF_PATTERN = /^([A-Z]{1,3})([1-9]\d*)$/;
const CELL_RANGE_PATTERN = /^([A-Z]{1,3}[1-9]\d*):([A-Z]{1,3}[1-9]\d*)$/;
const COLUMN_REF_PATTERN = /^([A-Z]{1,3})列?$/;
const ROW_REF_PATTERN = /^([1-9]\d*)行?$/;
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
        error: 'このシートへのアクセスは許可されていません: ' + sheetName
      });
    }
  }

  const action = String(payload.action || '');
  const isReadAction = action === 'getCell' || action === 'findCell';
  const isWriteAction =
    action === 'setCell' ||
    action === 'appendRow' ||
    action === 'deleteCellShiftLeft' ||
    action === 'insertCellShiftRight';
  if (!isReadAction && !isWriteAction) {
    return jsonResponse_({
      ok: false,
      error: '未対応の action です: ' + action
    });
  }

  // 読み取り系（getCell / findCell）はロック不要にして40人同時の待ち行列を防ぐ
  if (isReadAction) {
    try {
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

      if (action === 'getCell') {
        return handleGetCell_(sheet, sheetName, payload);
      }
      return handleFindCell_(sheet, sheetName, payload);
    } catch (err) {
      return jsonResponse_({
        ok: false,
        error: err && err.message ? err.message : String(err)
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

    if (action === 'setCell') {
      return handleSetCell_(sheet, sheetName, payload);
    }

    if (action === 'deleteCellShiftLeft') {
      return handleDeleteCellShiftLeft_(sheet, sheetName, payload);
    }

    if (action === 'insertCellShiftRight') {
      return handleInsertCellShiftRight_(sheet, sheetName, payload);
    }

    return handleAppendRow_(sheet, sheetName, payload);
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

function handleGetCell_(sheet, sheetName, payload) {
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

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (parsedCell.row > lastRow || parsedCell.col > lastCol) {
    return jsonResponse_({
      ok: true,
      action: 'getCell',
      sheet: sheetName,
      cell: cellRef,
      value: '',
      message: 'OK: ' + sheetName + '!' + cellRef + ' は空です'
    });
  }

  const range = sheet.getRange(parsedCell.row, parsedCell.col);
  const rawValue = range.getValue();
  const value =
    Object.prototype.toString.call(rawValue) === '[object Date]'
      ? range.getDisplayValue()
      : rawValue;

  return jsonResponse_({
    ok: true,
    action: 'getCell',
    sheet: sheetName,
    cell: cellRef,
    value: value,
    message: 'OK: ' + sheetName + '!' + cellRef + ' を読み込みました'
  });
}

function handleFindCell_(sheet, sheetName, payload) {
  const query = payload.query === null || payload.query === undefined ? '' : String(payload.query).trim();
  if (!query) {
    return jsonResponse_({ ok: false, error: '探す値が空です' });
  }
  if (query.length > MAX_TEXT_LENGTH) {
    return jsonResponse_({
      ok: false,
      error: '探す値が長すぎます（最大 ' + MAX_TEXT_LENGTH + '文字）'
    });
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const parsedRange = parseSearchRange_(payload.range, lastRow, lastCol);
  if (!parsedRange.ok) {
    return jsonResponse_({ ok: false, error: parsedRange.error });
  }

  if (parsedRange.empty) {
    return jsonResponse_({
      ok: true,
      action: 'findCell',
      sheet: sheetName,
      found: false,
      cell: '',
      row: 0,
      col: '',
      count: 0,
      message: 'OK: ' + query + ' は見つかりませんでした'
    });
  }

  const numRows = parsedRange.endRow - parsedRange.startRow + 1;
  const numCols = parsedRange.endCol - parsedRange.startCol + 1;
  const values = sheet.getRange(parsedRange.startRow, parsedRange.startCol, numRows, numCols).getDisplayValues();

  let firstRow = 0;
  let firstCol = 0;
  let count = 0;

  for (let r = 0; r < values.length; r++) {
    const rowArr = values[r];
    for (let c = 0; c < rowArr.length; c++) {
      if (String(rowArr[c]).trim() === query) {
        if (count === 0) {
          firstRow = parsedRange.startRow + r;
          firstCol = parsedRange.startCol + c;
        }
        count++;
      }
    }
  }

  if (count === 0) {
    return jsonResponse_({
      ok: true,
      action: 'findCell',
      sheet: sheetName,
      found: false,
      cell: '',
      row: 0,
      col: '',
      count: 0,
      message: 'OK: ' + query + ' は見つかりませんでした'
    });
  }

  const colLetter = colToLetter_(firstCol);
  const cellRef = colLetter + firstRow;

  return jsonResponse_({
    ok: true,
    action: 'findCell',
    sheet: sheetName,
    found: true,
    cell: cellRef,
    row: firstRow,
    col: colLetter,
    count: count,
    message: 'OK: ' + sheetName + '!' + cellRef + ' で見つかりました（' + count + '件）'
  });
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

function handleDeleteCellShiftLeft_(sheet, sheetName, payload) {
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

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (parsedCell.row > lastRow || parsedCell.col > lastCol) {
    return jsonResponse_({
      ok: true,
      action: 'deleteCellShiftLeft',
      sheet: sheetName,
      cell: cellRef,
      shiftedCount: 0,
      message: 'OK: ' + sheetName + '!' + cellRef + ' は空でした'
    });
  }

  const readEndCol = Math.min(lastCol, MAX_COL);
  const readCount = readEndCol - parsedCell.col + 1;
  const rowRange = sheet.getRange(parsedCell.row, parsedCell.col, 1, readCount);
  const values = rowRange.getValues()[0];
  const formulas = rowRange.getFormulas()[0];
  const formats = rowRange.getNumberFormats()[0];
  const lastNonEmptyIdx = findLastNonEmptyIndex_(values, formulas);

  if (lastNonEmptyIdx === -1) {
    return jsonResponse_({
      ok: true,
      action: 'deleteCellShiftLeft',
      sheet: sheetName,
      cell: cellRef,
      shiftedCount: 0,
      message: 'OK: ' + sheetName + '!' + cellRef + ' は空でした'
    });
  }

  const nextValues = [];
  const nextFormats = [];
  for (let i = 0; i < lastNonEmptyIdx; i++) {
    nextValues.push(formulas[i + 1] ? formulas[i + 1] : values[i + 1]);
    nextFormats.push(formats[i + 1]);
  }
  nextValues.push('');
  nextFormats.push(formats[lastNonEmptyIdx] === '@' ? 'General' : formats[lastNonEmptyIdx]);

  const writeRange = sheet.getRange(parsedCell.row, parsedCell.col, 1, lastNonEmptyIdx + 1);
  writeRange.setNumberFormats([nextFormats]);
  writeRange.setValues([nextValues]);

  return jsonResponse_({
    ok: true,
    action: 'deleteCellShiftLeft',
    sheet: sheetName,
    cell: cellRef,
    shiftedCount: lastNonEmptyIdx,
    message:
      lastNonEmptyIdx > 0
        ? 'OK: ' + sheetName + '!' + cellRef + ' を削除して ' + lastNonEmptyIdx + ' セル左に詰めました'
        : 'OK: ' + sheetName + '!' + cellRef + ' を削除しました'
  });
}

function handleInsertCellShiftRight_(sheet, sheetName, payload) {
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

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (parsedCell.row > lastRow || parsedCell.col > lastCol) {
    const emptyRange = sheet.getRange(parsedCell.row, parsedCell.col);
    const currentFormat = emptyRange.getNumberFormat();
    if (prepared.forcePlainText) {
      if (currentFormat !== '@') {
        emptyRange.setNumberFormat('@');
      }
    } else if (currentFormat === '@') {
      emptyRange.setNumberFormat('General');
    }
    emptyRange.setValue(prepared.value);

    return jsonResponse_({
      ok: true,
      action: 'insertCellShiftRight',
      sheet: sheetName,
      cell: cellRef,
      shiftedCount: 0,
      message: 'OK: ' + sheetName + '!' + cellRef + ' に保存しました（右への移動なし）'
    });
  }

  const readEndCol = Math.min(lastCol, MAX_COL);
  const readCount = readEndCol - parsedCell.col + 1;
  const rowRange = sheet.getRange(parsedCell.row, parsedCell.col, 1, readCount);
  const values = rowRange.getValues()[0];
  const formulas = rowRange.getFormulas()[0];
  const formats = rowRange.getNumberFormats()[0];
  const lastNonEmptyIdx = findLastNonEmptyIndex_(values, formulas);

  const insertedFormat = prepared.forcePlainText
    ? '@'
    : formats[0] === '@'
      ? 'General'
      : formats[0];

  if (lastNonEmptyIdx === -1) {
    const singleRange = sheet.getRange(parsedCell.row, parsedCell.col);
    if (insertedFormat !== formats[0]) {
      singleRange.setNumberFormat(insertedFormat);
    }
    singleRange.setValue(prepared.value);

    return jsonResponse_({
      ok: true,
      action: 'insertCellShiftRight',
      sheet: sheetName,
      cell: cellRef,
      shiftedCount: 0,
      message: 'OK: ' + sheetName + '!' + cellRef + ' に保存しました（右への移動なし）'
    });
  }

  const rightmostCol = parsedCell.col + lastNonEmptyIdx;
  if (rightmostCol + 1 > MAX_COL) {
    return jsonResponse_({
      ok: false,
      error: '右にずらすと列数の上限（最大 ' + MAX_COL + '列）を超えます'
    });
  }

  const nextValues = [prepared.value];
  const nextFormats = [insertedFormat];
  for (let i = 0; i <= lastNonEmptyIdx; i++) {
    nextValues.push(formulas[i] ? formulas[i] : values[i]);
    nextFormats.push(formats[i]);
  }

  const writeRange = sheet.getRange(parsedCell.row, parsedCell.col, 1, lastNonEmptyIdx + 2);
  writeRange.setNumberFormats([nextFormats]);
  writeRange.setValues([nextValues]);

  return jsonResponse_({
    ok: true,
    action: 'insertCellShiftRight',
    sheet: sheetName,
    cell: cellRef,
    shiftedCount: lastNonEmptyIdx + 1,
    message:
      'OK: ' + sheetName + '!' + cellRef + ' の右 ' + (lastNonEmptyIdx + 1) + ' セルをずらして挿入しました'
  });
}

function findLastNonEmptyIndex_(values, formulas) {
  for (let i = values.length - 1; i >= 0; i--) {
    const hasFormula = formulas[i] !== '' && formulas[i] !== null && formulas[i] !== undefined;
    const hasValue = values[i] !== '' && values[i] !== null && values[i] !== undefined;
    if (hasFormula || hasValue) {
      return i;
    }
  }
  return -1;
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

function parseSearchRange_(rawRange, lastRow, lastCol) {
  const str = String(rawRange || '').trim();
  if (!str) {
    return { ok: false, error: '検索範囲が指定されていません' };
  }

  const lower = str.toLowerCase();
  if (lower === 'all' || str === '全体' || str === 'シート全体') {
    if (lastRow === 0 || lastCol === 0) {
      return { ok: true, empty: true };
    }
    return {
      ok: true,
      empty: false,
      startRow: 1,
      startCol: 1,
      endRow: Math.min(lastRow, MAX_ROW),
      endCol: Math.min(lastCol, MAX_COL)
    };
  }

  const upper = str.toUpperCase();
  const rangeMatch = CELL_RANGE_PATTERN.exec(upper);
  if (rangeMatch) {
    const start = parseCellRef_(rangeMatch[1]);
    const end = parseCellRef_(rangeMatch[2]);
    if (!start || !end) {
      return { ok: false, error: '検索範囲が不正です: ' + str };
    }
    if (start.row > end.row || start.col > end.col) {
      return { ok: false, error: '検索範囲の開始と終了が逆です: ' + str };
    }
    if (end.row > MAX_ROW || end.col > MAX_COL) {
      return {
        ok: false,
        error: '検索範囲が上限を超えています（最大 ' + MAX_ROW + '行 x ' + MAX_COL + '列）'
      };
    }
    const clampedEndRow = Math.min(end.row, lastRow);
    const clampedEndCol = Math.min(end.col, lastCol);
    if (lastRow === 0 || lastCol === 0 || clampedEndRow < start.row || clampedEndCol < start.col) {
      return { ok: true, empty: true };
    }
    return {
      ok: true,
      empty: false,
      startRow: start.row,
      startCol: start.col,
      endRow: clampedEndRow,
      endCol: clampedEndCol
    };
  }

  const colMatch = COLUMN_REF_PATTERN.exec(upper);
  if (colMatch) {
    const col = colLettersToNumber_(colMatch[1]);
    if (col < 1 || col > MAX_COL) {
      return { ok: false, error: '列指定が上限を超えています（最大 ' + MAX_COL + '列）: ' + str };
    }
    if (lastRow === 0 || col > lastCol) {
      return { ok: true, empty: true };
    }
    return {
      ok: true,
      empty: false,
      startRow: 1,
      startCol: col,
      endRow: Math.min(lastRow, MAX_ROW),
      endCol: col
    };
  }

  const rowMatch = ROW_REF_PATTERN.exec(str);
  if (rowMatch) {
    const row = Number(rowMatch[1]);
    if (!isFinite(row) || row < 1 || row > MAX_ROW) {
      return { ok: false, error: '行指定が上限を超えています（最大 ' + MAX_ROW + '行）: ' + str };
    }
    if (lastCol === 0 || row > lastRow) {
      return { ok: true, empty: true };
    }
    return {
      ok: true,
      empty: false,
      startRow: row,
      startCol: 1,
      endRow: row,
      endCol: Math.min(lastCol, MAX_COL)
    };
  }

  return { ok: false, error: '検索範囲が不正です（例: 全体 / A列 / 1行 / A1:C50）: ' + str };
}

function parseCellRef_(cellRef) {
  const match = CELL_REF_PATTERN.exec(cellRef);
  if (!match) {
    return null;
  }
  const row = Number(match[2]);
  if (!isFinite(row) || row < 1) {
    return null;
  }
  return { row: row, col: colLettersToNumber_(match[1]) };
}

function colLettersToNumber_(letters) {
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  return col;
}

function colToLetter_(col) {
  let n = col;
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

function getTargetSpreadsheet_(props) {
  const spreadsheetId = (props.getProperty('SPREADSHEET_ID') || '').trim();
  if (spreadsheetId) {
    return SpreadsheetApp.openById(spreadsheetId);
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}
