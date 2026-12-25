const EXTENSION_ID = 'xcxGoogleSheets';
const EXTENSION_NAME = 'スプレッドシート連携';
const BLOCK_COLOR1 = '#0F9D58';
const BLOCK_COLOR2 = '#0B8043';
const BLOCK_COLOR3 = '#086133';
const REQUEST_TIMEOUT_MS = 15000;

const ICON_SVG = [
  '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 600 372">',
  '<rect width="600" height="372" fill="#E8F5E9"/>',
  '<rect x="190" y="48" width="220" height="276" rx="22" fill="#0F9D58"/>',
  '<path d="M350 48h38a22 22 0 0 1 22 22v38z" fill="#0B8043"/>',
  '<rect x="228" y="138" width="144" height="138" rx="10" fill="none" stroke="#FFFFFF" stroke-width="14"/>',
  '<line x1="228" y1="184" x2="372" y2="184" stroke="#FFFFFF" stroke-width="12"/>',
  '<line x1="228" y1="230" x2="372" y2="230" stroke="#FFFFFF" stroke-width="12"/>',
  '<line x1="292" y1="138" x2="292" y2="276" stroke="#FFFFFF" stroke-width="12"/>',
  '</svg>'
].join('');

const INSET_ICON_SVG = [
  '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 40 40">',
  '<rect x="6" y="7" width="28" height="26" rx="4" fill="none" stroke="#FFFFFF" stroke-width="3"/>',
  '<line x1="6" y1="16" x2="34" y2="16" stroke="#FFFFFF" stroke-width="2.5"/>',
  '<line x1="6" y1="24" x2="34" y2="24" stroke="#FFFFFF" stroke-width="2.5"/>',
  '<line x1="17" y1="7" x2="17" y2="33" stroke="#FFFFFF" stroke-width="2.5"/>',
  '</svg>'
].join('');

const ICON_URL = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(ICON_SVG)}`;
const INSET_ICON_URL = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(INSET_ICON_SVG)}`;

const CELL_REF_PATTERN = /^[A-Za-z]{1,3}[1-9]\d*$/;
const CELL_RANGE_PATTERN = /^([A-Za-z]{1,3}[1-9]\d*):([A-Za-z]{1,3}[1-9]\d*)$/;
const COLUMN_REF_PATTERN = /^([A-Za-z]{1,3})列?$/;
const ROW_REF_PATTERN = /^([1-9]\d*)行?$/;
const NUMBER_PATTERN = /^-?(?:0|[1-9]\d*)(?:\.\d+)?$/;

const VALUE_TYPE_MAP = {
  auto: 'auto',
  '自動': 'auto',
  string: 'string',
  '文字列': 'string',
  number: 'number',
  '数値': 'number',
  boolean: 'boolean',
  '真偽値': 'boolean'
};

function normalizeValueType(rawType) {
  const key = String(rawType ?? 'auto').trim();
  return VALUE_TYPE_MAP[key] || VALUE_TYPE_MAP[key.toLowerCase()] || null;
}

function convertValue(rawValue, valueType) {
  if (valueType === 'string') {
    return { ok: true, value: String(rawValue ?? ''), type: 'string' };
  }

  if (valueType === 'number') {
    if (typeof rawValue === 'number') {
      return Number.isFinite(rawValue)
        ? { ok: true, value: rawValue, type: 'number' }
        : { ok: false, error: '有効な数値ではありません' };
    }
    const trimmed = String(rawValue ?? '').trim();
    if (trimmed === '') {
      return { ok: false, error: '数値が空です' };
    }
    const num = Number(trimmed);
    return Number.isFinite(num)
      ? { ok: true, value: num, type: 'number' }
      : { ok: false, error: `数値に変換できません: ${trimmed}` };
  }

  if (valueType === 'boolean') {
    if (typeof rawValue === 'boolean') {
      return { ok: true, value: rawValue, type: 'boolean' };
    }
    if (rawValue === 1 || rawValue === 0) {
      return { ok: true, value: rawValue === 1, type: 'boolean' };
    }
    const normalized = String(rawValue ?? '').trim().toLowerCase();
    if (normalized === 'true' || normalized === '1') {
      return { ok: true, value: true, type: 'boolean' };
    }
    if (normalized === 'false' || normalized === '0') {
      return { ok: true, value: false, type: 'boolean' };
    }
    return { ok: false, error: `真偽値に変換できません: ${rawValue}` };
  }

  // auto
  if (typeof rawValue === 'boolean') {
    return { ok: true, value: rawValue, type: 'boolean' };
  }
  if (typeof rawValue === 'number') {
    return Number.isFinite(rawValue)
      ? { ok: true, value: rawValue, type: 'number' }
      : { ok: true, value: String(rawValue), type: 'string' };
  }
  const str = String(rawValue ?? '');
  if (NUMBER_PATTERN.test(str)) {
    const num = Number(str);
    const isIntegerString = !str.includes('.');
    if (Number.isFinite(num) && (!isIntegerString || Number.isSafeInteger(num))) {
      return { ok: true, value: num, type: 'number' };
    }
  }
  return { ok: true, value: str, type: 'string' };
}

function validateGasUrl(rawUrl) {
  const url = String(rawUrl ?? '').trim();
  if (!url) {
    return { ok: false, error: 'URLが空です' };
  }
  let parsed;
  try {
    parsed = new URL(url);
  } catch {
    return { ok: false, error: '有効なURL形式ではありません' };
  }
  const isLocalHttp =
    parsed.protocol === 'http:' &&
    (parsed.hostname === 'localhost' || parsed.hostname === '127.0.0.1');
  if (parsed.protocol !== 'https:' && !isLocalHttp) {
    return { ok: false, error: 'https:// で始まるURLを指定してください' };
  }
  const isDevEndpoint =
    parsed.hostname === 'script.google.com' && parsed.pathname.endsWith('/dev');
  return { ok: true, url: parsed.toString(), isDevEndpoint };
}

function normalizeSearchRange(rawRange) {
  const str = String(rawRange ?? '').trim();
  if (!str) {
    return { ok: false, error: '検索範囲が空です（例: 全体 / A列 / 1行 / A1:C50）' };
  }
  const lower = str.toLowerCase();
  if (lower === 'all' || str === '全体' || str === 'シート全体') {
    return { ok: true, range: 'all' };
  }
  const rangeMatch = CELL_RANGE_PATTERN.exec(str);
  if (rangeMatch) {
    return {
      ok: true,
      range: `${rangeMatch[1].toUpperCase()}:${rangeMatch[2].toUpperCase()}`
    };
  }
  const colMatch = COLUMN_REF_PATTERN.exec(str);
  if (colMatch) {
    return { ok: true, range: colMatch[1].toUpperCase() };
  }
  const rowMatch = ROW_REF_PATTERN.exec(str);
  if (rowMatch) {
    return { ok: true, range: rowMatch[1] };
  }
  return {
    ok: false,
    error: `検索範囲が不正です（例: 全体 / A列 / 1行 / A1:C50）: ${str}`
  };
}

class GoogleSheetsBlocks {
  constructor(runtime) {
    this.runtime = runtime;
    this.gasUrl = '';
    this.lastStatus = '未実行';
    this.lastSucceeded = false;
    this.lastValue = '';
    this.lastFound = 0;
    this.lastFoundCell = '';
    this.lastFoundRow = 0;
    this.lastFoundColumn = '';
    this.lastFoundCount = 0;
  }

  getInfo() {
    return {
      id: EXTENSION_ID,
      name: EXTENSION_NAME,
      color1: BLOCK_COLOR1,
      color2: BLOCK_COLOR2,
      color3: BLOCK_COLOR3,
      menuIconURI: INSET_ICON_URL,
      blockIconURI: INSET_ICON_URL,
      blocks: [
        {
          opcode: 'setGasUrl',
          blockType: 'command',
          text: 'GASのURLを [URL] に設定する',
          arguments: {
            URL: {
              type: 'string',
              defaultValue: 'ここにGASの /exec URLを貼り付け'
            }
          }
        },
        '---',
        {
          opcode: 'setCell',
          blockType: 'command',
          text: 'シート [SHEET] のセル [CELL] に [VALUE] を [TYPE] として保存する',
          arguments: {
            SHEET: {
              type: 'string',
              defaultValue: 'シート1'
            },
            CELL: {
              type: 'string',
              defaultValue: 'A1'
            },
            VALUE: {
              type: 'string',
              defaultValue: 'こんにちは'
            },
            TYPE: {
              type: 'string',
              menu: 'valueTypes',
              defaultValue: 'auto'
            }
          }
        },
        {
          opcode: 'appendRow',
          blockType: 'command',
          text: 'シート [SHEET] の末尾に [DATA1] と [DATA2] を追加する',
          arguments: {
            SHEET: {
              type: 'string',
              defaultValue: 'シート1'
            },
            DATA1: {
              type: 'string',
              defaultValue: 'なまえ'
            },
            DATA2: {
              type: 'string',
              defaultValue: '100'
            }
          }
        },
        {
          opcode: 'deleteCellShiftLeft',
          blockType: 'command',
          text: 'シート [SHEET] のセル [CELL] を削除して左に詰める',
          arguments: {
            SHEET: {
              type: 'string',
              defaultValue: 'シート1'
            },
            CELL: {
              type: 'string',
              defaultValue: 'A1'
            }
          }
        },
        {
          opcode: 'insertCellShiftRight',
          blockType: 'command',
          text: 'シート [SHEET] のセル [CELL] を右にずらして [VALUE] を [TYPE] として入れる',
          arguments: {
            SHEET: {
              type: 'string',
              defaultValue: 'シート1'
            },
            CELL: {
              type: 'string',
              defaultValue: 'A1'
            },
            VALUE: {
              type: 'string',
              defaultValue: 'こんにちは'
            },
            TYPE: {
              type: 'string',
              menu: 'valueTypes',
              defaultValue: 'auto'
            }
          }
        },
        '---',
        {
          opcode: 'getCell',
          blockType: 'command',
          text: 'シート [SHEET] のセル [CELL] を読み込む',
          arguments: {
            SHEET: {
              type: 'string',
              defaultValue: 'シート1'
            },
            CELL: {
              type: 'string',
              defaultValue: 'A1'
            }
          }
        },
        {
          opcode: 'getLoadedValue',
          blockType: 'reporter',
          text: '読み込んだ値'
        },
        '---',
        {
          opcode: 'findCell',
          blockType: 'command',
          text: 'シート [SHEET] の [RANGE] から [QUERY] を探す',
          arguments: {
            SHEET: {
              type: 'string',
              defaultValue: 'シート1'
            },
            RANGE: {
              type: 'string',
              menu: 'searchRanges',
              defaultValue: 'all'
            },
            QUERY: {
              type: 'string',
              defaultValue: 'U001'
            }
          }
        },
        {
          opcode: 'getFoundFlag',
          blockType: 'reporter',
          text: '見つかった？（1/0）'
        },
        {
          opcode: 'getFoundCell',
          blockType: 'reporter',
          text: '見つかったセル'
        },
        {
          opcode: 'getFoundRow',
          blockType: 'reporter',
          text: '見つかった行番号'
        },
        {
          opcode: 'getFoundColumn',
          blockType: 'reporter',
          text: '見つかった列'
        },
        {
          opcode: 'getFoundCount',
          blockType: 'reporter',
          text: '見つかった件数'
        },
        '---',
        {
          opcode: 'getLastStatus',
          blockType: 'reporter',
          text: '最後の保存結果'
        },
        {
          opcode: 'isLastSuccess',
          blockType: 'Boolean',
          text: '最後の保存が成功した'
        }
      ],
      menus: {
        valueTypes: {
          acceptReporters: true,
          items: [
            { text: '自動', value: 'auto' },
            { text: '文字列', value: 'string' },
            { text: '数値', value: 'number' },
            { text: '真偽値', value: 'boolean' }
          ]
        },
        searchRanges: {
          acceptReporters: true,
          items: [
            { text: '全体', value: 'all' },
            { text: 'A列', value: 'A' },
            { text: 'B列', value: 'B' },
            { text: '1行', value: '1' }
          ]
        }
      }
    };
  }

  _setResult(succeeded, message) {
    this.lastSucceeded = Boolean(succeeded);
    this.lastStatus = message;
  }

  _resetFindResult() {
    this.lastFound = 0;
    this.lastFoundCell = '';
    this.lastFoundRow = 0;
    this.lastFoundColumn = '';
    this.lastFoundCount = 0;
  }

  setGasUrl(args) {
    const check = validateGasUrl(args.URL);
    if (!check.ok) {
      this._setResult(false, `エラー: ${check.error}`);
      console.error('スプレッドシート連携:', check.error);
      return;
    }
    this.gasUrl = check.url;
    if (check.isDevEndpoint) {
      this._setResult(true, '警告: /dev URLが設定されました（公開時は /exec を推奨）');
      console.warn('スプレッドシート連携: /dev ではなくデプロイ済みの /exec URL を使用してください。');
      return;
    }
    this._setResult(true, 'URLを設定しました');
  }

  async setCell(args) {
    const sheet = String(args.SHEET ?? '').trim();
    if (!sheet) {
      this._setResult(false, 'エラー: シート名が空です');
      return;
    }

    const cell = String(args.CELL ?? '').trim().toUpperCase();
    if (!CELL_REF_PATTERN.test(cell)) {
      this._setResult(false, `エラー: セル指定が不正です（例: A1）: ${cell}`);
      return;
    }

    const valueType = normalizeValueType(args.TYPE);
    if (!valueType) {
      this._setResult(false, `エラー: 値の型が不正です: ${args.TYPE}`);
      return;
    }

    const converted = convertValue(args.VALUE, valueType);
    if (!converted.ok) {
      this._setResult(false, `エラー: ${converted.error}`);
      return;
    }

    const payload = {
      action: 'setCell',
      sheet,
      cell,
      value: converted.value,
      valueType: converted.type
    };
    const result = await this._postToGas(payload);
    if (result.ok) {
      this._setResult(true, result.message || `OK: ${sheet}!${cell} に保存しました`);
    }
  }

  async appendRow(args) {
    const sheet = String(args.SHEET ?? '').trim();
    if (!sheet) {
      this._setResult(false, 'エラー: シート名が空です');
      return;
    }

    const col1 = convertValue(args.DATA1, 'auto');
    const col2 = convertValue(args.DATA2, 'auto');
    if (!col1.ok || !col2.ok) {
      this._setResult(false, `エラー: ${col1.error || col2.error}`);
      return;
    }

    const payload = {
      action: 'appendRow',
      sheet,
      values: [col1.value, col2.value],
      valueTypes: [col1.type, col2.type]
    };
    const result = await this._postToGas(payload);
    if (result.ok) {
      this._setResult(true, result.message || `OK: ${sheet} に1行追加しました`);
    }
  }

  async deleteCellShiftLeft(args) {
    const sheet = String(args.SHEET ?? '').trim();
    if (!sheet) {
      this._setResult(false, 'エラー: シート名が空です');
      return;
    }

    const cell = String(args.CELL ?? '').trim().toUpperCase();
    if (!CELL_REF_PATTERN.test(cell)) {
      this._setResult(false, `エラー: セル指定が不正です（例: A1）: ${cell}`);
      return;
    }

    const result = await this._postToGas({
      action: 'deleteCellShiftLeft',
      sheet,
      cell
    });
    if (result.ok) {
      this._setResult(true, result.message || `OK: ${sheet}!${cell} を削除して左に詰めました`);
    }
  }

  async insertCellShiftRight(args) {
    const sheet = String(args.SHEET ?? '').trim();
    if (!sheet) {
      this._setResult(false, 'エラー: シート名が空です');
      return;
    }

    const cell = String(args.CELL ?? '').trim().toUpperCase();
    if (!CELL_REF_PATTERN.test(cell)) {
      this._setResult(false, `エラー: セル指定が不正です（例: A1）: ${cell}`);
      return;
    }

    const valueType = normalizeValueType(args.TYPE);
    if (!valueType) {
      this._setResult(false, `エラー: 値の型が不正です: ${args.TYPE}`);
      return;
    }

    const converted = convertValue(args.VALUE, valueType);
    if (!converted.ok) {
      this._setResult(false, `エラー: ${converted.error}`);
      return;
    }

    const result = await this._postToGas({
      action: 'insertCellShiftRight',
      sheet,
      cell,
      value: converted.value,
      valueType: converted.type
    });
    if (result.ok) {
      this._setResult(true, result.message || `OK: ${sheet}!${cell} を右にずらして挿入しました`);
    }
  }

  async getCell(args) {
    const sheet = String(args.SHEET ?? '').trim();
    if (!sheet) {
      this.lastValue = '';
      this._setResult(false, 'エラー: シート名が空です');
      return;
    }

    const cell = String(args.CELL ?? '').trim().toUpperCase();
    if (!CELL_REF_PATTERN.test(cell)) {
      this.lastValue = '';
      this._setResult(false, `エラー: セル指定が不正です（例: A1）: ${cell}`);
      return;
    }

    const result = await this._postToGas({
      action: 'getCell',
      sheet,
      cell
    });
    if (!result.ok) {
      this.lastValue = '';
      return;
    }

    this.lastValue = result.value ?? '';
    this._setResult(true, result.message || `OK: ${sheet}!${cell} を読み込みました`);
  }

  getLoadedValue() {
    return this.lastValue;
  }

  async findCell(args) {
    const sheet = String(args.SHEET ?? '').trim();
    if (!sheet) {
      this._resetFindResult();
      this._setResult(false, 'エラー: シート名が空です');
      return;
    }

    const rangeCheck = normalizeSearchRange(args.RANGE);
    if (!rangeCheck.ok) {
      this._resetFindResult();
      this._setResult(false, `エラー: ${rangeCheck.error}`);
      return;
    }

    const query = String(args.QUERY ?? '').trim();
    if (!query) {
      this._resetFindResult();
      this._setResult(false, 'エラー: 探す値が空です');
      return;
    }

    const result = await this._postToGas({
      action: 'findCell',
      sheet,
      range: rangeCheck.range,
      query
    });
    if (!result.ok) {
      this._resetFindResult();
      return;
    }

    this.lastFound = result.found ? 1 : 0;
    this.lastFoundCell = result.found ? String(result.cell || '') : '';
    this.lastFoundRow = result.found ? Number(result.row || 0) : 0;
    this.lastFoundColumn = result.found ? String(result.col || '') : '';
    this.lastFoundCount = Number(result.count || 0);
    this._setResult(
      true,
      result.message ||
        (result.found
          ? `OK: ${sheet}!${this.lastFoundCell} で見つかりました（${this.lastFoundCount}件）`
          : `OK: ${query} は見つかりませんでした`)
    );
  }

  getFoundFlag() {
    return this.lastFound;
  }

  getFoundCell() {
    return this.lastFoundCell;
  }

  getFoundRow() {
    return this.lastFoundRow;
  }

  getFoundColumn() {
    return this.lastFoundColumn;
  }

  getFoundCount() {
    return this.lastFoundCount;
  }

  getLastStatus() {
    return this.lastStatus;
  }

  isLastSuccess() {
    return this.lastSucceeded;
  }

  async _postToGas(payload) {
    if (!this.gasUrl) {
      this._setResult(false, 'エラー: 先に「GASのURLを [...] に設定する」を実行してください');
      return { ok: false };
    }

    const hasAbortController = typeof AbortController === 'function';
    const controller = hasAbortController ? new AbortController() : null;
    const timer = controller
      ? setTimeout(() => controller.abort(), REQUEST_TIMEOUT_MS)
      : null;

    try {
      const fetchOptions = {
        method: 'POST',
        redirect: 'follow',
        headers: {
          'Content-Type': 'text/plain;charset=utf-8'
        },
        body: JSON.stringify(payload)
      };
      if (controller) {
        fetchOptions.signal = controller.signal;
      }

      const response = await fetch(this.gasUrl, fetchOptions);
      if (!response.ok) {
        const message = `エラー: HTTP ${response.status} ${response.statusText || ''}`.trim();
        this._setResult(false, message);
        console.error('スプレッドシートへの保存に失敗しました:', message);
        return { ok: false };
      }

      const text = await response.text();
      let data;
      try {
        data = JSON.parse(text);
      } catch {
        const message =
          'エラー: JSON応答を取得できませんでした（GASのアクセス権限「全員」と /exec URL を確認してください）';
        this._setResult(false, message);
        console.error('スプレッドシートへの保存に失敗しました:', message);
        return { ok: false };
      }

      if (!data || data.ok !== true) {
        const message = `エラー: ${data?.error || 'GAS側で保存に失敗しました'}`;
        this._setResult(false, message);
        console.error('スプレッドシートへの保存に失敗しました:', message);
        return { ok: false };
      }

      return data;
    } catch (error) {
      const isAbort = error && error.name === 'AbortError';
      const message = isAbort
        ? `エラー: タイムアウトしました（${REQUEST_TIMEOUT_MS / 1000}秒）`
        : `エラー: 通信に失敗しました（${error?.message || error}）`;
      this._setResult(false, message);
      console.error('スプレッドシートへの保存に失敗しました:', error);
      return { ok: false };
    } finally {
      if (timer !== null) {
        clearTimeout(timer);
      }
    }
  }
}

const entry = {
  name: EXTENSION_NAME,
  extensionId: EXTENSION_ID,
  extensionURL: import.meta.url,
  collaborator: 'IchiroSengoku',
  iconURL: ICON_URL,
  insetIconURL: INSET_ICON_URL,
  description: 'Googleスプレッドシートのセルに値を保存・読み込み・検索します',
  featured: true,
  disabled: false,
  bluetoothRequired: false,
  internetConnectionRequired: true
};

export { GoogleSheetsBlocks as blockClass, entry };
