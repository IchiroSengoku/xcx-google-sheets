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

class GoogleSheetsBlocks {
  constructor(runtime) {
    this.runtime = runtime;
    this.gasUrl = '';
    this.apiToken = '';
    this.lastStatus = '未実行';
    this.lastSucceeded = false;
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
        {
          opcode: 'setToken',
          blockType: 'command',
          text: 'トークンを [TOKEN] に設定する',
          arguments: {
            TOKEN: {
              type: 'string',
              defaultValue: ''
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
        }
      }
    };
  }

  _setResult(succeeded, message) {
    this.lastSucceeded = Boolean(succeeded);
    this.lastStatus = message;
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

  setToken(args) {
    this.apiToken = String(args.TOKEN ?? '').trim();
    if (this.apiToken) {
      this._setResult(true, 'トークンを設定しました');
    } else {
      this._setResult(true, 'トークンをクリアしました');
    }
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

    const body = this.apiToken ? { ...payload, token: this.apiToken } : payload;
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
        body: JSON.stringify(body)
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
  description: 'Googleスプレッドシートのセルに値を直接保存・追記します',
  featured: true,
  disabled: false,
  bluetoothRequired: false,
  internetConnectionRequired: true
};

export { GoogleSheetsBlocks as blockClass, entry };
