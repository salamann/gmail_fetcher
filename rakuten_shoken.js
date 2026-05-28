function importAllMails() {
  importRakutenFundSellMails();
  importRakutenFundPurchaseMails();
  importRakutenBondInterestMails();
  importOctopusEnergyMails();
  importPontaPointMails();
  importRakutenCashChargeMails();
  importDPointMails();
  importAnaMileageMails();
  importJrePointMails();
  importAAdvantageMails();
  importDeltaSkyMilesMails();
  importUnitedMileagePlusMails();
  importHyattPointsMails();
  importMonexTradeNoticeMails();
}

function importRakutenFundSellMails() {

  const sheetName = 'rakuten_fund';
  const query = 'from:service@rakuten-sec.co.jp subject:"【投資信託】売却が完了しました（約定）"';

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);

    sheet.appendRow([
      'messageId',
      '種別',
      '商品名',
      '口座区分',
      '金額',
      '受渡日',
      '注文日',
      '取得日時'
    ]);
  }

  // 既存messageId取得
  let existingIds = [];

  if (sheet.getLastRow() > 1) {
    existingIds = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues()
      .flat();
  }

  const existingSet = new Set(existingIds);

  const threads = GmailApp.search(query, 0, 100);

  threads.forEach(thread => {

    const messages = thread.getMessages();

    messages.forEach(message => {

      const messageId = message.getId();

      // 重複防止
      if (existingSet.has(messageId)) {
        return;
      }

      const body = message.getPlainBody();

      // 商品名
      const productMatch =
        body.match(/\n\s*([^\n]+?)\s*\n\s*口座区分/);

      // 各項目
      const accountMatch =
        body.match(/口座区分\s+([^\n]+)/);

      const amountMatch =
        body.match(/受渡金額\s+([^\n]+)/);

      const deliveryDateMatch =
        body.match(/受渡日\s+([^\n]+)/);

      const orderDateMatch =
        body.match(/注文日\s+([^\n]+)/);

      const product =
        productMatch ? productMatch[1].trim() : '';

      const account =
        accountMatch ? accountMatch[1].trim() : '';

      const amountText =
        amountMatch ? amountMatch[1].trim() : '';

      const deliveryDateText =
        deliveryDateMatch ? deliveryDateMatch[1].trim() : '';

      const orderDateText =
        orderDateMatch ? orderDateMatch[1].trim() : '';

      // 金額を数値化
      const amount = Number(
        amountText
          .replace(/,/g, '')
          .replace(/円/g, '')
      );

      // Date型変換
      const deliveryDate = parseJapaneseDate(deliveryDateText);
      const orderDate = parseJapaneseDate(orderDateText);

      sheet.appendRow([
        messageId,
        'SELL',
        product,
        account,
        amount,
        deliveryDate,
        orderDate,
        new Date()
      ]);

      existingSet.add(messageId);
    });
  });

  // 日付フォーマット
  sheet.getRange('E:F').setNumberFormat('yyyy-mm-dd');

  // 金額フォーマット
  sheet.getRange('D:D').setNumberFormat('#,##0');
}


/**
 * "2026年5月12日" → Date型
 */
function parseJapaneseDate(text) {

  const match = text.match(/(\d+)年(\d+)月(\d+)日/);

  if (!match) {
    return null;
  }

  const year = Number(match[1]);
  const month = Number(match[2]) - 1;
  const day = Number(match[3]);

  return new Date(year, month, day);
}



function importRakutenBondInterestMails() {

  const sheetName = 'rakuten_bond_interest';

  const query =
    'from:service@rakuten-sec.co.jp subject:"【国内債券】利金の入金をお知らせします"';

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {

    sheet = ss.insertSheet(sheetName);

    sheet.appendRow([
      'messageId',
      '銘柄',
      '入金日',
      '入金額',
      '入金先',
      '取得日時'
    ]);
  }

  let existingIds = [];

  if (sheet.getLastRow() > 1) {

    existingIds = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues()
      .flat();
  }

  const existingSet = new Set(existingIds);

  const threads = GmailApp.search(query, 0, 100);

  threads.forEach(thread => {

    thread.getMessages().forEach(message => {

      const messageId = message.getId();

      // 同じメールはスキップ
      if (existingSet.has(messageId)) {
        return;
      }

      const body = message.getPlainBody();

      // 複数件抽出
      const regex =
        /([^\n]+?)\s+入金日\s+([^\n]+)\s+入金額\s+([^\n]+)\s+入金先\s+([^\n]+)/gs;

      const matches = [...body.matchAll(regex)];

      matches.forEach(match => {

        const product = match[1].trim();

        const paymentDateText = match[2].trim();

        const amountText = match[3].trim();

        const destination = match[4].trim();

        // 04月15日 → Date
        const paymentDate = parseMonthDay(paymentDateText);

        // 4,224円 → 4224
        const amount = Number(
          amountText
            .replace(/,/g, '')
            .replace(/円/g, '')
        );

        sheet.appendRow([
          messageId,
          product,
          paymentDate,
          amount,
          destination,
          new Date()
        ]);
      });

      existingSet.add(messageId);
    });
  });

  sheet.getRange('C:C')
    .setNumberFormat('yyyy-mm-dd');

  sheet.getRange('D:D')
    .setNumberFormat('#,##0');
}


/**
 * 04月15日 → Date型
 * 年は今年を使用
 */
function parseMonthDay(text) {

  const match = text.match(/(\d+)月(\d+)日/);

  if (!match) {
    return null;
  }

  const now = new Date();

  const year = now.getFullYear();

  const month = Number(match[1]) - 1;

  const day = Number(match[2]);

  return new Date(year, month, day);
}

function importRakutenFundPurchaseMails() {

  const sheetName = 'rakuten_fund';

  const query =
    'from:service@rakuten-sec.co.jp subject:"【投資信託】積立購入が完了しました（約定）"';

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {

    sheet = ss.insertSheet(sheetName);

    sheet.appendRow([
      'messageId',
      '種別',
      '商品名',
      '口座区分',
      '金額',
      '受渡日',
      '注文日',
      '取得日時'
    ]);
  }

  let existingIds = [];

  if (sheet.getLastRow() > 1) {

    existingIds = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues()
      .flat();
  }

  const existingSet = new Set(existingIds);

  const threads = GmailApp.search(query, 0, 100);

  threads.forEach(thread => {

    thread.getMessages().forEach(message => {

      const messageId = message.getId();

      if (existingSet.has(messageId)) {
        return;
      }

      const body = message.getPlainBody();

      const productMatch =
        body.match(/\n\s*([^\n]+?)\s*\n\s*口座区分/);

      const accountMatch =
        body.match(/口座区分\s+([^\n]+)/);

      const amountMatch =
        body.match(/購入金額\s+([^\n]+)/);

      const orderDateMatch =
        body.match(/注文日\s+([^\n]+)/);

      const product =
        productMatch ? productMatch[1].trim() : '';

      const account =
        accountMatch ? accountMatch[1].trim() : '';

      const amountText =
        amountMatch ? amountMatch[1].trim() : '';

      const orderDateText =
        orderDateMatch ? orderDateMatch[1].trim() : '';

      const amount = Number(
        amountText
          .replace(/,/g, '')
          .replace(/円/g, '')
      );

      const orderDate =
        parseJapaneseDate(orderDateText);

      sheet.appendRow([
        messageId,
        'BUY',
        product,
        account,
        amount,
        '', // 受渡日なし
        orderDate,
        new Date()
      ]);

      existingSet.add(messageId);
    });
  });

  sheet.getRange('F:G')
    .setNumberFormat('yyyy-mm-dd');

  sheet.getRange('E:E')
    .setNumberFormat('#,##0');
}


function importOctopusEnergyMails() {

  const sheetName = 'octopus_energy';

  const query =
    'from:hello@octopusenergy.co.jp "電気料金のご請求"';

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {

    sheet = ss.insertSheet(sheetName);

    sheet.appendRow([
      'messageId',
      'お客さま番号',
      '検針開始',
      '検針終了',
      '使用量(kWh)',
      '請求額',
      'カード立替日',
      '取得日時'
    ]);
  }

  let existingIds = [];

  if (sheet.getLastRow() > 1) {

    existingIds = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues()
      .flat();
  }

  const existingSet = new Set(existingIds);

  const threads = GmailApp.search(query, 0, 100);

  threads.forEach(thread => {

    thread.getMessages().forEach(message => {

      const messageId = message.getId();

      if (existingSet.has(messageId)) {
        return;
      }

      const body = message.getPlainBody();

      // お客さま番号
      const customerMatch =
        body.match(/お客さま番号[\s\S]*?([A-Z]-[A-Z0-9]+)/);


      // 検針期間
      const periodMatch =
        body.match(/(\d{4}\/\d{2}\/\d{2})\s*~\s*(\d{4}\/\d{2}\/\d{2})/);

      // 使用量
      const usageMatch =
        body.match(/([\d.]+)kWh/);

      // 請求額
      const amountMatch =
        body.match(/今回のご請求金額合計[\s\S]*?([\d,]+)円/);

      // カード立替日
      const cardDateMatch =
        body.match(/カード立替日\s*:\s*(\d{4}\/\d{2}\/\d{2})/);

      const customerNo =
        customerMatch ? customerMatch[1] : '';

      const startDate =
        periodMatch ? parseSlashDate(periodMatch[1]) : '';

      const endDate =
        periodMatch ? parseSlashDate(periodMatch[2]) : '';

      const usage =
        usageMatch ? Number(usageMatch[1]) : '';

      const amount =
        amountMatch
          ? Number(amountMatch[1].replace(/,/g, ''))
          : '';

      const cardDate =
        cardDateMatch
          ? parseSlashDate(cardDateMatch[1])
          : '';

      sheet.appendRow([
        messageId,
        customerNo,
        startDate,
        endDate,
        usage,
        amount,
        cardDate,
        new Date()
      ]);

      existingSet.add(messageId);
    });
  });

  sheet.getRange('C:D')
    .setNumberFormat('yyyy-mm-dd');

  sheet.getRange('G:G')
    .setNumberFormat('yyyy-mm-dd');

  sheet.getRange('F:F')
    .setNumberFormat('#,##0');

  sheet.getRange('E:E')
    .setNumberFormat('0.00');
}


/**
 * 2026/04/24 → Date
 */
function parseSlashDate(text) {

  const match =
    text.match(/(\d{4})\/(\d{2})\/(\d{2})/);

  if (!match) {
    return null;
  }

  return new Date(
    Number(match[1]),
    Number(match[2]) - 1,
    Number(match[3])
  );
}


function importPontaPointMails() {

  const sheetName = 'ponta_points';

  const query =
    'from:addp@point.recruit.co.jp subject:"【リクルートID】保有ポイントのお知らせ"';

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {

    sheet = ss.insertSheet(sheetName);

    sheet.appendRow([
      'messageId',
      '基準日',
      'Pontaポイント',
      'リクルートポイント',
      '期間限定ポイント',
      'ポイント合計',
      '取得日時'
    ]);
  }

  let existingIds = [];

  if (sheet.getLastRow() > 1) {

    existingIds = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues()
      .flat();
  }

  const existingSet = new Set(existingIds);

  const threads = GmailApp.search(query, 0, 100);

  threads.forEach(thread => {

    thread.getMessages().forEach(message => {

      const messageId = message.getId();

      if (existingSet.has(messageId)) {
        return;
      }

      const body = message.getPlainBody();

      // 日付
      const dateMatch =
        body.match(/(\d{4}年\d{2}月\d{2}日)時点/);

      // ポイント
      const totalMatch =
        body.match(/ポイント合計\s*([\d,]+)P/);

      const pontaMatch =
        body.match(/Pontaポイント\s*([\d,]+)P/);

      const recruitMatch =
        body.match(/リクルートポイント\s*([\d,]+)P/);

      const limitedMatch =
        body.match(/期間限定ポイント合計\s*([\d,]+)P/);

      const baseDate =
        dateMatch
          ? parseJapaneseDate(dateMatch[1])
          : '';

      const totalPoints =
        totalMatch
          ? Number(totalMatch[1].replace(/,/g, ''))
          : '';

      const pontaPoints =
        pontaMatch
          ? Number(pontaMatch[1].replace(/,/g, ''))
          : '';

      const recruitPoints =
        recruitMatch
          ? Number(recruitMatch[1].replace(/,/g, ''))
          : '';

      const limitedPoints =
        limitedMatch
          ? Number(limitedMatch[1].replace(/,/g, ''))
          : '';

      sheet.appendRow([
        messageId,
        baseDate,
        pontaPoints,
        recruitPoints,
        limitedPoints,
        totalPoints,
        new Date()
      ]);

      existingSet.add(messageId);
    });
  });

  sheet.getRange('B:B')
    .setNumberFormat('yyyy-mm-dd');

  sheet.getRange('C:F')
    .setNumberFormat('#,##0');
}




function importRakutenCashChargeMails() {

  const sheetName = 'rakuten_cash';

  const query =
    'from:pointcharge@mail.edy.rakuten.co.jp';

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {

    sheet = ss.insertSheet(sheetName);

    sheet.appendRow([
      'messageId',
      '種別',
      '取引日時',
      '内容',
      '金額',
      '取得日時'
    ]);
  }

  let existingIds = [];

  if (sheet.getLastRow() > 1) {

    existingIds = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues()
      .flat();
  }

  const existingSet = new Set(existingIds);

  const threads = GmailApp.search(query, 0, 100);

  threads.forEach(thread => {

    thread.getMessages().forEach(message => {

      const messageId = message.getId();

      if (existingSet.has(messageId)) {
        return;
      }

      const body = message.getPlainBody();

      // 取引日時
      const datetimeMatch =
        body.match(/\[取引日時\]\s*([0-9\/:\s]+)/);

      // 内容
      const contentMatch =
        body.match(/\[内容\]\s*(.+)/);

      // 金額
      const amountMatch =
        body.match(/\[金額\]\s*([\d,]+)円/);

      const transactionDate =
        datetimeMatch
          ? parseDateTime(datetimeMatch[1].trim())
          : '';

      const content =
        contentMatch
          ? contentMatch[1].trim()
          : '';

      const amount =
        amountMatch
          ? Number(amountMatch[1].replace(/,/g, ''))
          : '';

      sheet.appendRow([
        messageId,
        'CHARGE',
        transactionDate,
        content,
        amount,
        new Date()
      ]);

      existingSet.add(messageId);
    });
  });

  sheet.getRange('C:C')
    .setNumberFormat('yyyy-mm-dd hh:mm:ss');

  sheet.getRange('E:E')
    .setNumberFormat('#,##0');
}


/**
 * 2026/04/02 23:21:57 → Date
 */
function parseDateTime(text) {

  const match =
    text.match(
      /(\d{4})\/(\d{2})\/(\d{2})\s+(\d{2}):(\d{2}):(\d{2})/
    );

  if (!match) {
    return null;
  }

  return new Date(
    Number(match[1]),
    Number(match[2]) - 1,
    Number(match[3]),
    Number(match[4]),
    Number(match[5]),
    Number(match[6])
  );
}


function importDPointMails() {

  const sheetName = 'd_points';

  const query =
    'from:message_r@mail2.apl01.spmode.ne.jp subject:"ご利用可能ポイントと失効予定ポイントのご連絡"';

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {

    sheet = ss.insertSheet(sheetName);

    sheet.appendRow([
      'messageId',
      '基準日',
      '利用可能ポイント',
      '期間限定ポイント',
      '今月期限ポイント',
      'ランク判定ポイント',
      '取得日時'
    ]);
  }

  let existingIds = [];

  if (sheet.getLastRow() > 1) {

    existingIds = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues()
      .flat();
  }

  const existingSet = new Set(existingIds);

  const threads = GmailApp.search(query, 0, 100);

  threads.forEach(thread => {

    thread.getMessages().forEach(message => {

      const messageId = message.getId();

      if (existingSet.has(messageId)) {
        return;
      }

      const body = message.getPlainBody();

      // 基準日
      const dateMatch =
        body.match(/※(\d{4}年\d+月\d+日)時点/);

      // 利用可能ポイント
      const availableMatch =
        body.match(/ご利用可能ポイント[\s\S]*?([\d,]+)pt/);

      // 期間限定ポイント
      const limitedMatch =
        body.match(/dポイント\(期間･用途限定\)[\s\S]*?([\d,]+)pt/);

      // 今月期限ポイント
      const expireMatch =
        body.match(/今月期限のポイント（\*）[\s\S]*?([\d,]+)pt/);

      // ランク判定ポイント
      const rankMatch =
        body.match(/ランク判定ポイント[\s\S]*?([\d,]+)pt/);

      const baseDate =
        dateMatch
          ? parseJapaneseDate(dateMatch[1])
          : '';

      const availablePoints =
        availableMatch
          ? Number(availableMatch[1].replace(/,/g, ''))
          : '';

      const limitedPoints =
        limitedMatch
          ? Number(limitedMatch[1].replace(/,/g, ''))
          : '';

      const expirePoints =
        expireMatch
          ? Number(expireMatch[1].replace(/,/g, ''))
          : '';

      const rankPoints =
        rankMatch
          ? Number(rankMatch[1].replace(/,/g, ''))
          : '';

      sheet.appendRow([
        messageId,
        baseDate,
        availablePoints,
        limitedPoints,
        expirePoints,
        rankPoints,
        new Date()
      ]);

      existingSet.add(messageId);
    });
  });

  sheet.getRange('B:B')
    .setNumberFormat('yyyy-mm-dd');

  sheet.getRange('C:F')
    .setNumberFormat('#,##0');
}

function importAnaMileageMails() {

  const sheetName = 'ana_mileage';

  const query =
    'from:anastmt@mail.ana.co.jp';

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {

    sheet = ss.insertSheet(sheetName);

    sheet.appendRow([
      'messageId',
      'アカウント',
      '基準日',
      'マイル',
      'プレミアムポイント',
      'ANA SKY コイン',
      '取得日時'
    ]);
  }

  let existingIds = [];

  if (sheet.getLastRow() > 1) {

    existingIds = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues()
      .flat();
  }

  const existingSet = new Set(existingIds);

  const threads = GmailApp.search(query, 0, 100);

  threads.forEach(thread => {

    thread.getMessages().forEach(message => {

      const messageId = message.getId();

      // 重複防止
      if (existingSet.has(messageId)) {
        return;
      }

      const body = message.getPlainBody();

      // ANA残高メールでないものは除外
      if (
        !body.includes('マイル口座残高') &&
        !body.includes('マイル残高')
      ) {
        return;
      }

      // 基準日
      const dateMatch =
        body.match(/(\d{4}年\d+月\d+日)時点/);

      // マイル
      const mileMatch =
        body.match(/マイル口座残高[\s\S]*?([\d,]+)\s*マイル/);

      // プレミアムポイント
      const premiumMatch =
        body.match(/プレミアムポイント[\s\S]*?([\d,]+)\s*ポイント/);

      // SKYコイン
      const coinMatch =
        body.match(/ANA SKY コイン口座残高[\s\S]*?([\d,]+)\s*コイン/);

      const anaAccountConfig =
        typeof ANA_ACCOUNT_CONFIG !== 'undefined'
          ? ANA_ACCOUNT_CONFIG
          : DEFAULT_ANA_ACCOUNT_CONFIG;

      const accountName =
        body.includes(anaAccountConfig.childMarker)
          ? anaAccountConfig.childAccountName
          : anaAccountConfig.defaultAccountName;

      const baseDate =
        dateMatch
          ? parseJapaneseDate(dateMatch[1])
          : '';

      const miles =
        mileMatch
          ? Number(mileMatch[1].replace(/,/g, ''))
          : '';

      const premiumPoints =
        premiumMatch
          ? Number(premiumMatch[1].replace(/,/g, ''))
          : '';

      const skyCoins =
        coinMatch
          ? Number(coinMatch[1].replace(/,/g, ''))
          : '';

      sheet.appendRow([
        messageId,
        accountName,
        baseDate,
        miles,
        premiumPoints,
        skyCoins,
        new Date()
      ]);

      existingSet.add(messageId);
    });
  });

  sheet.getRange('C:C')
    .setNumberFormat('yyyy-mm-dd');

  sheet.getRange('D:F')
    .setNumberFormat('#,##0');
}



function importJrePointMails() {

  const sheetName = 'jre_point';

  const query =
    'from:info@ma.jrepoint.jp subject:"ポイント残高のお知らせ"';

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {

    sheet = ss.insertSheet(sheetName);

    sheet.appendRow([
      'messageId',
      '基準日',
      '総ポイント',
      '通常ポイント',
      '期間限定ポイント',
      '取得日時'
    ]);
  }

  let existingIds = [];

  if (sheet.getLastRow() > 1) {

    existingIds = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues()
      .flat();
  }

  const existingSet = new Set(existingIds);

  const threads = GmailApp.search(query, 0, 100);

  threads.forEach(thread => {

    thread.getMessages().forEach(message => {

      const messageId = message.getId();

      if (existingSet.has(messageId)) {
        return;
      }

      // HTML本文取得
      let body = message.getBody();

      // HTMLタグ除去
      body = body
        .replace(/<style[\s\S]*?<\/style>/gi, '')
        .replace(/<script[\s\S]*?<\/script>/gi, '')
        .replace(/<[^>]+>/g, ' ')
        .replace(/&nbsp;/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();

      // Logger.log(body);

      // 総ポイント
      const totalMatch =
        body.match(/現在の総保有ポイント\s*([\d,]+)\s*ポイント/);

      // 通常ポイント
      const normalMatch =
        body.match(/通常ポイント\s*([\d,]+)\s*ポイント/);

      // 期間限定ポイント
      const limitedMatch =
        body.match(/期間限定ポイント\s*([\d,]+)\s*ポイント/);

      const baseDate =
        new Date(message.getDate());

      const totalPoints =
        totalMatch
          ? Number(totalMatch[1].replace(/,/g, ''))
          : '';

      const normalPoints =
        normalMatch
          ? Number(normalMatch[1].replace(/,/g, ''))
          : '';

      const limitedPoints =
        limitedMatch
          ? Number(limitedMatch[1].replace(/,/g, ''))
          : '';

      sheet.appendRow([
        messageId,
        baseDate,
        totalPoints,
        normalPoints,
        limitedPoints,
        new Date()
      ]);

      existingSet.add(messageId);
    });
  });

  sheet.getRange('B:B')
    .setNumberFormat('yyyy-mm-dd');

  sheet.getRange('C:E')
    .setNumberFormat('#,##0');
}


function importAAdvantageMails() {

  const sheetName = 'aa_mileage';

  const query =
    'from:loyalty@loyalty.ms.aa.com subject:"account summary"';

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {

    sheet = ss.insertSheet(sheetName);

    sheet.appendRow([
      'messageId',
      '基準日',
      '会員番号',
      'Award Miles',
      'Loyalty Points',
      '取得日時'
    ]);
  }

  let existingIds = [];

  if (sheet.getLastRow() > 1) {

    existingIds = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues()
      .flat();
  }

  const existingSet = new Set(existingIds);

  const threads = GmailApp.search(query, 0, 100);

  threads.forEach(thread => {

    thread.getMessages().forEach(message => {

      const messageId = message.getId();

      if (existingSet.has(messageId)) {
        return;
      }

      // HTMLメール対応
      let body = message.getBody();

      // HTMLタグ除去
      body = body
        .replace(/<style[\s\S]*?<\/style>/gi, ' ')
        .replace(/<script[\s\S]*?<\/script>/gi, ' ')
        .replace(/<[^>]+>/g, ' ')
        .replace(/&nbsp;/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();

      // Logger.log(body);

      // 基準日
      const dateMatch =
        body.match(/as of ([A-Za-z]+ \d{1,2}, \d{4})/);

      // 会員番号
      const memberMatch =
        body.match(/#([A-Z0-9*]+)/);

      // Award Miles
      const milesMatch =
        body.match(/Award miles balance\s*([\d,]+)/i);

      // Loyalty Points
      const loyaltyMatch =
        body.match(/AAdvantage® status\s*([\d,]+)/i);

      const baseDate =
        dateMatch
          ? new Date(dateMatch[1])
          : new Date(message.getDate());

      const memberNumber =
        memberMatch
          ? memberMatch[1]
          : '';

      const awardMiles =
        milesMatch
          ? Number(milesMatch[1].replace(/,/g, ''))
          : '';

      const loyaltyPoints =
        loyaltyMatch
          ? Number(loyaltyMatch[1].replace(/,/g, ''))
          : '';

      sheet.appendRow([
        messageId,
        baseDate,
        memberNumber,
        awardMiles,
        loyaltyPoints,
        new Date()
      ]);

      existingSet.add(messageId);
    });
  });

  sheet.getRange('B:B')
    .setNumberFormat('yyyy-mm-dd');

  sheet.getRange('D:E')
    .setNumberFormat('#,##0');
}


function importDeltaSkyMilesMails() {

  const sheetName = 'delta_skymiles';

  const query =
    'from:DeltaAirLines@o.delta.com subject:"SkyMiles Statement"';

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {

    sheet = ss.insertSheet(sheetName);

    sheet.appendRow([
      'messageId',
      '基準日',
      '会員番号',
      'SkyMiles',
      'MQDs',
      '取得日時'
    ]);
  }

  let existingIds = [];

  if (sheet.getLastRow() > 1) {

    existingIds = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues()
      .flat();
  }

  const existingSet = new Set(existingIds);

  const threads = GmailApp.search(query, 0, 100);

  threads.forEach(thread => {

    thread.getMessages().forEach(message => {

      const messageId = message.getId();

      if (existingSet.has(messageId)) {
        return;
      }

      // HTMLメール対応
      let body = message.getBody();

      // HTML除去
      body = body
        .replace(/<style[\s\S]*?<\/style>/gi, ' ')
        .replace(/<script[\s\S]*?<\/script>/gi, ' ')
        .replace(/<[^>]+>/g, ' ')
        .replace(/&nbsp;/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();

      // Logger.log(body);

      // 会員番号
      const memberMatch =
        body.match(/#(\d{6,})/);

      // マイル
      const milesMatch =
        body.match(/([\d,]+)\s*Miles/i);

      // MQDs
      const mqdsMatch =
        body.match(/\$([\d,]+)\s*MQDs/i);

      // 月情報
      const monthMatch =
        body.match(/([A-Za-z]+)\s+SkyMiles Statement/i);

      // 基準日
      let baseDate = new Date(message.getDate());

      if (monthMatch) {

        const monthName = monthMatch[1];

        const currentYear =
          new Date(message.getDate()).getFullYear();

        baseDate =
          new Date(`${monthName} 1, ${currentYear}`);
      }

      const memberNumber =
        memberMatch
          ? memberMatch[1]
          : '';

      const miles =
        milesMatch
          ? Number(milesMatch[1].replace(/,/g, ''))
          : '';

      const mqds =
        mqdsMatch
          ? Number(mqdsMatch[1].replace(/,/g, ''))
          : '';

      sheet.appendRow([
        messageId,
        baseDate,
        memberNumber,
        miles,
        mqds,
        new Date()
      ]);

      existingSet.add(messageId);
    });
  });

  sheet.getRange('B:B')
    .setNumberFormat('yyyy-mm-dd');

  sheet.getRange('D:E')
    .setNumberFormat('#,##0');
}


function importUnitedMileagePlusMails() {

  const sheetName = 'united_mileageplus';

  const query =
    'from:MyMileagePlus@enews.united.com subject:statement';

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {

    sheet = ss.insertSheet(sheetName);

    sheet.appendRow([
      'messageId',
      '基準日',
      '会員番号',
      'Mileage Balance',
      'Lifetime Miles',
      'ステータス',
      '取得日時'
    ]);
  }

  let existingIds = [];

  if (sheet.getLastRow() > 1) {

    existingIds = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues()
      .flat();
  }

  const existingSet = new Set(existingIds);

  const threads = GmailApp.search(query, 0, 100);

  threads.forEach(thread => {

    thread.getMessages().forEach(message => {

      const messageId = message.getId();

      if (existingSet.has(messageId)) {
        return;
      }

      // HTMLメール取得
      let body = message.getBody();

      // HTML除去
      body = body
        .replace(/<style[\s\S]*?<\/style>/gi, ' ')
        .replace(/<script[\s\S]*?<\/script>/gi, ' ')
        .replace(/<[^>]+>/g, ' ')
        .replace(/&nbsp;/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();

      // Logger.log(body);

      // 基準日
      const dateMatch =
        body.match(/as of ([A-Za-z]+ \d{1,2}, \d{4})/i);

      // 会員番号
      const memberMatch =
        body.match(/MileagePlus #\s*([A-Z0-9*]+)/i);

      // マイル残高
      const balanceMatch =
        body.match(/Mileage balance\s*([\d,]+)/i);

      // Lifetime miles
      const lifetimeMatch =
        body.match(/Lifetime miles:\s*([\d,]+)/i);

      // ステータス
      const statusMatch =
        body.match(/MileagePlus status:\s*([A-Za-z]+)/i);

      const baseDate =
        dateMatch
          ? new Date(dateMatch[1])
          : new Date(message.getDate());

      const memberNumber =
        memberMatch
          ? memberMatch[1]
          : '';

      const mileageBalance =
        balanceMatch
          ? Number(balanceMatch[1].replace(/,/g, ''))
          : '';

      const lifetimeMiles =
        lifetimeMatch
          ? Number(lifetimeMatch[1].replace(/,/g, ''))
          : '';

      const status =
        statusMatch
          ? statusMatch[1]
          : '';

      sheet.appendRow([
        messageId,
        baseDate,
        memberNumber,
        mileageBalance,
        lifetimeMiles,
        status,
        new Date()
      ]);

      existingSet.add(messageId);
    });
  });

  sheet.getRange('B:B')
    .setNumberFormat('yyyy-mm-dd');

  sheet.getRange('D:E')
    .setNumberFormat('#,##0');
}


function importHyattPointsMails() {

  const sheetName = 'hyatt_points';

  const query =
    'from:worldofhyatt@loyalty.hyatt.com subject:"Your Account Summary"';

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {

    sheet = ss.insertSheet(sheetName);

    sheet.appendRow([
      'messageId',
      '基準日',
      'Current Points',
      'Lifetime Base Points',
      'Base Points YTD',
      'Qualifying Nights',
      '取得日時'
    ]);
  }

  let existingIds = [];

  if (sheet.getLastRow() > 1) {

    existingIds = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues()
      .flat();
  }

  const existingSet = new Set(existingIds);

  const threads = GmailApp.search(query, 0, 100);

  threads.forEach(thread => {

    thread.getMessages().forEach(message => {

      const messageId = message.getId();

      if (existingSet.has(messageId)) {
        return;
      }

      const body = message.getPlainBody();

      // ===== デバッグ =====
      Logger.log(body.substring(0, 5000));

      // Gmail受信日時を基準日にする
      const baseDate = message.getDate();

      // =========================
      // Current Points
      // =========================
      const currentPointsMatch =
        body.match(
          /Member[\s\S]*?([\d,]+)\s*Current\s*Points/i
        );

      // =========================
      // Lifetime Base Points
      // =========================
      const lifetimePointsMatch =
        body.match(
          /([\d,]+)\s*Lifetime\s*Base\s*Points/i
        );

      // =========================
      // Base Points YTD
      // =========================
      const ytdBasePointsMatch =
        body.match(
          /Your\s*activity\s*year\s*to\s*date[\s\S]*?([\d,]+)\s*Base\s*Points/i
        );

      // =========================
      // Qualifying Nights
      // =========================
      const nightsMatch =
        body.match(
          /Base\s*Points[\s\S]*?([\d,]+)\s*Qualifying\s*Nights/i
        );

      Logger.log(currentPointsMatch);
      Logger.log(lifetimePointsMatch);
      Logger.log(ytdBasePointsMatch);
      Logger.log(nightsMatch);

      const currentPoints =
        currentPointsMatch
          ? Number(currentPointsMatch[1].replace(/,/g, ''))
          : '';

      const lifetimePoints =
        lifetimePointsMatch
          ? Number(lifetimePointsMatch[1].replace(/,/g, ''))
          : '';

      const ytdBasePoints =
        ytdBasePointsMatch
          ? Number(ytdBasePointsMatch[1].replace(/,/g, ''))
          : '';

      const qualifyingNights =
        nightsMatch
          ? Number(nightsMatch[1].replace(/,/g, ''))
          : '';

      sheet.appendRow([
        messageId,
        baseDate,
        currentPoints,
        lifetimePoints,
        ytdBasePoints,
        qualifyingNights,
        new Date()
      ]);

      existingSet.add(messageId);
    });
  });

  sheet.getRange('B:B')
    .setNumberFormat('yyyy-mm-dd');

  sheet.getRange('C:F')
    .setNumberFormat('#,##0');
}


function importConserviceBills() {

  const sheetName = 'conservice_bills';

  const query =
    'from:ebill@ebill.conservicemail.com subject:"Monthly Conservice Statement"';

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {

    sheet = ss.insertSheet(sheetName);

    sheet.appendRow([
      'messageId',
      '請求期限',
      '口座末尾',
      'Water Base Charge',
      'Sewer Base',
      'Trash',
      'Service Fee',
      'Water 2',
      'Current Charges',
      '取得日時'
    ]);
  }

  let existingIds = [];

  if (sheet.getLastRow() > 1) {

    existingIds = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues()
      .flat();
  }

  const existingSet = new Set(existingIds);

  const threads = GmailApp.search(query, 0, 100);

  threads.forEach(thread => {

    thread.getMessages().forEach(message => {

      const messageId = message.getId();

      if (existingSet.has(messageId)) {
        return;
      }

      const body = message.getPlainBody();

      Logger.log(body.substring(0, 5000));

      // =========================
      // 請求期限
      // =========================
      const dueDateMatch =
        body.match(/due on\s+(\d{1,2}\/\d{1,2}\/\d{4})/i);

      // =========================
      // 口座末尾
      // =========================
      const accountMatch =
        body.match(/ending in\s+(\d+)/i);

      // =========================
      // 各料金
      // =========================
      const waterBaseMatch =
        body.match(/Water Base Charge[\s\S]*?\$([\d.]+)/i);

      const sewerMatch =
        body.match(/Sewer Base[\s\S]*?\$([\d.]+)/i);

      const trashMatch =
        body.match(/Trash[\s\S]*?\$([\d.]+)/i);

      const serviceFeeMatch =
        body.match(/Service Fee[\s\S]*?\$([\d.]+)/i);

      const water2Match =
        body.match(/Water 2[\s\S]*?\$([\d.]+)/i);

      // =========================
      // 合計
      // =========================
      const totalMatch =
        body.match(/Total Current Charges[\s\S]*?\$([\d.]+)/i);

      Logger.log(dueDateMatch);
      Logger.log(accountMatch);
      Logger.log(totalMatch);

      const dueDate =
        dueDateMatch
          ? parseUsDate(dueDateMatch[1])
          : '';

      const accountSuffix =
        accountMatch
          ? accountMatch[1]
          : '';

      const waterBase =
        waterBaseMatch
          ? Number(waterBaseMatch[1])
          : '';

      const sewer =
        sewerMatch
          ? Number(sewerMatch[1])
          : '';

      const trash =
        trashMatch
          ? Number(trashMatch[1])
          : '';

      const serviceFee =
        serviceFeeMatch
          ? Number(serviceFeeMatch[1])
          : '';

      const water2 =
        water2Match
          ? Number(water2Match[1])
          : '';

      const total =
        totalMatch
          ? Number(totalMatch[1])
          : '';

      sheet.appendRow([
        messageId,
        dueDate,
        accountSuffix,
        waterBase,
        sewer,
        trash,
        serviceFee,
        water2,
        total,
        new Date()
      ]);

      existingSet.add(messageId);
    });
  });

  sheet.getRange('B:B')
    .setNumberFormat('yyyy-mm-dd');

  sheet.getRange('D:I')
    .setNumberFormat('$#,##0.00');
}


/**
 * 04/01/2025 → Date型
 */
function parseUsDate(text) {

  const match =
    text.match(/(\d+)\/(\d+)\/(\d+)/);

  if (!match) {
    return null;
  }

  const month = Number(match[1]) - 1;
  const day = Number(match[2]);
  const year = Number(match[3]);

  return new Date(year, month, day);
}

function importSnoPudBills() {

  const sheetName = 'snopud_bill';

  const query =
    'from:myaccount@snopud.com subject:"New bill from Snohomish County PUD"';

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {

    sheet = ss.insertSheet(sheetName);

    sheet.appendRow([
      'messageId',
      'accountNumber',
      'dueDate',
      'amountDue',
      '取得日時'
    ]);
  }

  let existingIds = [];

  if (sheet.getLastRow() > 1) {

    existingIds = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues()
      .flat();
  }

  const existingSet = new Set(existingIds);

  const threads = GmailApp.search(query, 0, 100);

  threads.forEach(thread => {

    thread.getMessages().forEach(message => {

      const messageId = message.getId();

      if (existingSet.has(messageId)) {
        return;
      }

      const body = message.getPlainBody();

      Logger.log(body);

      // account number / account 両対応
      const accountMatch =
        body.match(/account(?: number)?\s+(\d+)/i);

      // Due Date / Due on 両対応
      const dueDateMatch =
        body.match(/Due (?:Date|on):\s*([0-9\/]+)/i);

      // amount
      const amountMatch =
        body.match(/Account Balance:\s*\$([\d,\.]+)/i);

      const accountNumber =
        accountMatch
          ? accountMatch[1].trim()
          : '';

      const dueDateText =
        dueDateMatch
          ? dueDateMatch[1].trim()
          : '';

      const amountText =
        amountMatch
          ? amountMatch[1].trim()
          : '';

      const dueDate =
        parseUsDate(dueDateText);

      const amount =
        amountText
          ? Number(amountText.replace(/,/g, ''))
          : '';

      sheet.appendRow([
        messageId,
        accountNumber,
        dueDate,
        amount,
        new Date()
      ]);

      existingSet.add(messageId);
    });
  });

  sheet.getRange('C:C')
    .setNumberFormat('yyyy-mm-dd');

  sheet.getRange('D:D')
    .setNumberFormat('$#,##0.00');
}


/**
 * 01/21/2026 → Date
 */
function parseUsDate(text) {

  const match =
    text.match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);

  if (!match) {
    return null;
  }

  const month = Number(match[1]) - 1;
  const day = Number(match[2]);
  const year = Number(match[3]);

  return new Date(year, month, day);
}


/**
 * [投資信託] 等のセクション抽出
 * ●買付 / ●解約 の有無に対応
 */
function extractMonexSection(body, sectionName) {

  // セクション開始位置
  const start =
    body.indexOf('[' + sectionName + ']');

  if (start === -1) {

    return {
      amount: 0,
      count: 0
    };
  }

  // 次のセクション開始
  const nextSection =
    body.slice(start + 1).match(/\n\[[^\]]+\]/);

  let sectionText;

  if (nextSection) {

    const end =
      start + 1 + nextSection.index;

    sectionText =
      body.substring(start, end);

  } else {

    sectionText =
      body.substring(start);
  }

  Logger.log(
    'section=' + sectionName + '\n' + sectionText
  );

  const amountMatch =
    sectionText.match(
      /約定金額（合計）：\s*([0-9,]+|0)\s*円?/);

  const countMatch =
    sectionText.match(
      /約定件数：\s*([0-9,]+)/);

  return {
    amount:
      amountMatch
        ? Number(
          amountMatch[1].replace(/,/g, '')
        )
        : 0,

    count:
      countMatch
        ? Number(
          countMatch[1].replace(/,/g, '')
        )
        : 0
  };
}

function importMonexTradeNoticeMails() {

  const sheetName = 'monex_trade_notice';

  const query =
    'from:notice@monex.co.jp subject:取引通知メール';

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {

    sheet = ss.insertSheet(sheetName);

    sheet.appendRow([
      'messageId',
      '通知日',
      '投資信託_約定金額',
      '投資信託_約定件数',
      '投信つみたて_約定金額',
      '投信つみたて_約定件数',
      'MMF_約定金額',
      'MMF_約定件数',
      '債券_約定金額',
      '債券_約定件数',
      '取得日時'
    ]);
  }

  let existingIds = [];

  if (sheet.getLastRow() > 1) {

    existingIds = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues()
      .flat();
  }

  const existingSet = new Set(existingIds);

  const threads = GmailApp.search(query, 0, 100);

  threads.forEach(thread => {

    thread.getMessages().forEach(message => {

      const messageId = message.getId();

      if (existingSet.has(messageId)) {
        return;
      }

      const body = message.getPlainBody();

      Logger.log(body);

      // 5月20日 の通知
      const dateMatch =
        body.match(/(\d+)月(\d+)日の取引通知メール/);

      let noticeDate = '';

      if (dateMatch) {

        const now = new Date();

        noticeDate = new Date(
          now.getFullYear(),
          Number(dateMatch[1]) - 1,
          Number(dateMatch[2])
        );
      }

      const fund =
        extractMonexSection(body, '投資信託');

      const tsumitate =
        extractMonexSection(body, '投信つみたて');

      const mmf =
        extractMonexSection(body, '外貨建てMMF');

      const bond =
        extractMonexSection(body, '債券');

      sheet.appendRow([
        messageId,
        noticeDate,
        fund.amount,
        fund.count,
        tsumitate.amount,
        tsumitate.count,
        mmf.amount,
        mmf.count,
        bond.amount,
        bond.count,
        new Date()
      ]);

      existingSet.add(messageId);
    });
  });

  sheet.getRange('B:B')
    .setNumberFormat('yyyy-mm-dd');

  sheet.getRange('C:J')
    .setNumberFormat('#,##0');
}