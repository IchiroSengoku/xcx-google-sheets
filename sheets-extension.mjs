class GoogleSheetsBlocks {
  constructor(runtime) {
    this.runtime = runtime;
  }

  getInfo() {
    return {
      id: 'googleSheetsSave',
      name: 'スプレッドシート連携',
      color1: '#0F9D58',
      blocks: [
        {
          opcode: 'saveRow',
          blockType: 'command',
          text: 'URL [URL] に [DATA1] と [DATA2] を保存する',
          arguments: {
            URL: {
              type: 'string',
              defaultValue: 'ここにGASのURLを貼り付け'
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
        }
      ]
    };
  }

  async saveRow(args) {
    const url = args.URL;
    const payload = {
      col1: args.DATA1,
      col2: args.DATA2
    };

    try {
      await fetch(url, {
        method: 'POST',
        headers: {
          'Content-Type': 'text/plain'
        },
        body: JSON.stringify(payload)
      });
    } catch (error) {
      console.error('スプレッドシートへの保存に失敗しました:', error);
    }
  }
}

const entry = {
  name: 'スプレッドシート連携',
  extensionId: 'googleSheetsSave',
  extensionURL: import.meta.url,
  collaborator: 'Your Name',
  description: 'Googleスプレッドシートにデータを保存します',
  featured: true,
  disabled: false,
  bluetoothRequired: false,
  internetConnectionRequired: true
};

export { GoogleSheetsBlocks as blockClass, entry };