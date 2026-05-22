/**
 * オリパ利益計算ツール v2
 * 複数セット運用対応・在庫管理・日次月次集計
 */

// =============================================================
// メニュー & 初期化
// =============================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('オリパツール')
    .addItem('初期セットアップ', 'setupAll')
    .addItem('オリパ一覧を最新版に更新', 'migrateOripaList')
    .addSeparator()
    .addItem('新規セット作成', 'createNewSet')
    .addToUi();
}

function setupAll() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNames = ['カード在庫', 'オリパ一覧', 'オリパ明細', '日次・月次サマリ', 'ダッシュボード'];
  const before = sheetNames.filter(name => ss.getSheetByName(name));

  setupInventorySheet(ss);
  setupOripaListSheet(ss);
  setupOripaDetailSheet(ss);
  setupDailySummarySheet(ss);
  setupDashboardSheet(ss);

  const after = sheetNames.filter(name => ss.getSheetByName(name));
  const created = after.filter(name => !before.includes(name));
  const skipped = before;

  // デフォルトのSheet1を削除
  const defaultSheet = ss.getSheetByName('Sheet1') || ss.getSheetByName('シート1');
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  // ダッシュボードを先頭に
  const dashboard = ss.getSheetByName('ダッシュボード');
  if (dashboard) ss.setActiveSheet(dashboard);

  let msg = 'セットアップ完了！\n\n';
  if (created.length > 0) msg += '【新規作成】' + created.join(', ') + '\n';
  if (skipped.length > 0) msg += '【スキップ（既存）】' + skipped.join(', ') + '\n';
  msg += '\n【使い方】\n' +
    '1. 「カード在庫」にカードを登録\n' +
    '2. メニュー「オリパツール」→「新規セット作成」\n' +
    '3. 「オリパ明細」に封入カードを入力\n' +
    '4. 「ダッシュボード」で全体を確認';
  SpreadsheetApp.getUi().alert(msg);
}

// =============================================================
// 1. カード在庫（マスタ）
// =============================================================
function setupInventorySheet(ss) {
  let sheet = getOrCreateSheet(ss, 'カード在庫');
  if (!sheet) return;

  const headers = [
    'カードID', 'カード名', 'レア度', '仕入れ先',
    '仕入れ単価', '仕入れ枚数', '封入済み', '在庫残',
    '買取相場', '登録日', 'メモ'
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeader(sheet, headers.length);

  // サンプルデータ
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  const samples = [
    ['C001', 'リザードンex SAR', 'SAR', 'カードショップA', 15000, 3, '', '', 25000, today, ''],
    ['C002', 'ピカチュウex SR', 'SR', 'ヤフオク', 5000, 5, '', '', 8000, today, ''],
    ['C003', 'ミュウツーex RR', 'RR', 'カードショップA', 1500, 10, '', '', 2500, today, ''],
    ['C004', 'エーフィV SR', 'SR', 'メルカリ', 800, 20, '', '', 1200, today, ''],
    ['C005', 'ノーマルパック詰め合わせ', 'C/U', 'カードショップB', 50, 200, '', '', 200, today, 'ハズレ枠用'],
  ];
  sheet.getRange(2, 1, samples.length, samples[0].length).setValues(samples);

  // 封入済み = オリパ明細からSUMIFS
  for (let i = 2; i <= 500; i++) {
    sheet.getRange(i, 7).setFormula(
      `=IF(A${i}="","",SUMIFS('オリパ明細'!F$2:F$5000,'オリパ明細'!B$2:B$5000,A${i}))`
    );
    sheet.getRange(i, 8).setFormula(
      `=IF(A${i}="","",F${i}-G${i})`
    );
  }

  // レア度プルダウン
  const rarityRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['UR', 'SAR', 'SR', 'AR', 'RR', 'R', 'C/U', 'その他'])
    .setAllowInvalid(true)
    .build();
  sheet.getRange(2, 3, 500, 1).setDataValidation(rarityRule);

  // 数値フォーマット
  sheet.getRange(2, 5, 500, 1).setNumberFormat('#,##0');
  sheet.getRange(2, 9, 500, 1).setNumberFormat('#,##0');
  sheet.getRange(2, 8, 500, 1).setNumberFormat('#,##0');

  // 在庫残がマイナスなら赤（封入しすぎ警告）
  const rule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(0)
    .setFontColor('#ffffff')
    .setBackground('#d32f2f')
    .setRanges([sheet.getRange(2, 8, 500, 1)])
    .build();
  // 在庫残が0なら灰色
  const zeroRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberEqualTo(0)
    .setFontColor('#9e9e9e')
    .setBackground('#f5f5f5')
    .setRanges([sheet.getRange(2, 8, 500, 1)])
    .build();
  sheet.setConditionalFormatRules([rule, zeroRule]);

  // 列幅
  sheet.setColumnWidth(1, 80);
  sheet.setColumnWidth(2, 250);
  sheet.setColumnWidth(3, 70);
  sheet.setColumnWidth(4, 130);
  sheet.setColumnWidth(5, 100);
  sheet.setColumnWidth(6, 90);
  sheet.setColumnWidth(7, 80);
  sheet.setColumnWidth(8, 80);
  sheet.setColumnWidth(9, 90);
  sheet.setColumnWidth(10, 100);
  sheet.setColumnWidth(11, 150);

  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(2);
}

// =============================================================
// 2. オリパ一覧（1セット=1行）
// =============================================================
function setupOripaListSheet(ss) {
  let sheet = getOrCreateSheet(ss, 'オリパ一覧');
  if (!sheet) return;

  const headers = [
    'セットID', 'セット名', '作成日', '担当者',
    '1口価格', '総口数', '販売済み口数', 'ステータス',
    '総売上', '総原価', '粗利', '粗利率(%)',
    '原価率(%)', '1口あたり原価', '1口あたり粗利',
    '期待値', '還元率(%)', '封入チェック'
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeader(sheet, headers.length);

  // サンプル1セット
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  sheet.getRange(2, 1).setValue('S001');
  sheet.getRange(2, 2).setValue('リザードンSAR確定オリパ');
  sheet.getRange(2, 3).setValue(today);
  sheet.getRange(2, 4).setValue('');
  sheet.getRange(2, 5).setValue(500);
  sheet.getRange(2, 6).setValue(100);
  sheet.getRange(2, 7).setValue('');  // 販売済み口数（空欄=完売扱い）
  sheet.getRange(2, 8).setValue('準備中');

  // 自動計算列の数式（500行分）
  // 列マップ: A=セットID, B=セット名, C=作成日, D=担当者,
  //   E=1口価格, F=総口数, G=販売済み口数, H=ステータス,
  //   I=総売上, J=総原価, K=粗利, L=粗利率,
  //   M=原価率, N=1口あたり原価, O=1口あたり粗利,
  //   P=期待値, Q=還元率, R=封入チェック
  for (let i = 2; i <= 500; i++) {
    // 総売上 = 1口価格 * 販売済み口数（空欄なら総口数を使用）
    sheet.getRange(i, 9).setFormula(
      `=IF(A${i}="","",E${i}*IF(G${i}="",F${i},G${i}))`
    );
    // 総原価 = オリパ明細からSUMIFS
    sheet.getRange(i, 10).setFormula(
      `=IF(A${i}="","",SUMIFS('オリパ明細'!G$2:G$5000,'オリパ明細'!A$2:A$5000,A${i}))`
    );
    // 粗利
    sheet.getRange(i, 11).setFormula(
      `=IF(A${i}="","",I${i}-J${i})`
    );
    // 粗利率
    sheet.getRange(i, 12).setFormula(
      `=IF(OR(A${i}="",I${i}=0),"",K${i}/I${i}*100)`
    );
    // 原価率
    sheet.getRange(i, 13).setFormula(
      `=IF(OR(A${i}="",I${i}=0),"",J${i}/I${i}*100)`
    );
    // 1口あたり原価
    sheet.getRange(i, 14).setFormula(
      `=IF(OR(A${i}="",F${i}=0),"",J${i}/F${i})`
    );
    // 1口あたり粗利
    sheet.getRange(i, 15).setFormula(
      `=IF(OR(A${i}="",F${i}=0),"",K${i}/F${i})`
    );
    // 期待値 = オリパ明細のSUM(買取相場*封入枚数) / 総口数
    sheet.getRange(i, 16).setFormula(
      `=IF(A${i}="","",SUMIFS('オリパ明細'!H$2:H$5000,'オリパ明細'!A$2:A$5000,A${i})/F${i})`
    );
    // 還元率
    sheet.getRange(i, 17).setFormula(
      `=IF(OR(A${i}="",E${i}=0),"",P${i}/E${i}*100)`
    );
    // 封入チェック（封入枚数合計 vs 総口数）
    sheet.getRange(i, 18).setFormula(
      `=IF(A${i}="","",IF(SUMIFS('オリパ明細'!F$2:F$5000,'オリパ明細'!A$2:A$5000,A${i})=F${i},"OK","NG: "&SUMIFS('オリパ明細'!F$2:F$5000,'オリパ明細'!A$2:A$5000,A${i})&"/"&F${i}))`
    );
  }

  // ステータスプルダウン（H列=8）
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['準備中', '販売中', '完売', '解体', '中止'])
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, 8, 500, 1).setDataValidation(statusRule);

  // 数値フォーマット
  sheet.getRange(2, 5, 500, 1).setNumberFormat('#,##0');  // 1口価格
  sheet.getRange(2, 9, 500, 3).setNumberFormat('#,##0');  // 総売上・総原価・粗利
  sheet.getRange(2, 12, 500, 2).setNumberFormat('0.0');   // 粗利率・原価率
  sheet.getRange(2, 14, 500, 2).setNumberFormat('#,##0'); // 1口あたり原価・粗利
  sheet.getRange(2, 16, 500, 1).setNumberFormat('#,##0'); // 期待値
  sheet.getRange(2, 17, 500, 1).setNumberFormat('0.0');   // 還元率

  // 粗利マイナスは赤
  const profitRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(0)
    .setFontColor('#d32f2f')
    .setBackground('#fce4ec')
    .setRanges([sheet.getRange(2, 11, 500, 1), sheet.getRange(2, 15, 500, 1)])
    .build();
  // 封入NGは赤
  const ngRule = SpreadsheetApp.newConditionalFormatRule()
    .whenTextStartsWith('NG')
    .setFontColor('#d32f2f')
    .setBackground('#fce4ec')
    .setRanges([sheet.getRange(2, 18, 500, 1)])
    .build();
  // 還元率100%超は赤
  const evRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThan(100)
    .setFontColor('#d32f2f')
    .setRanges([sheet.getRange(2, 17, 500, 1)])
    .build();
  sheet.setConditionalFormatRules([profitRule, ngRule, evRule]);

  // 列幅
  sheet.setColumnWidth(1, 80);   // セットID
  sheet.setColumnWidth(2, 220);  // セット名
  sheet.setColumnWidth(3, 100);  // 作成日
  sheet.setColumnWidth(4, 80);   // 担当者
  sheet.setColumnWidth(5, 90);   // 1口価格
  sheet.setColumnWidth(6, 70);   // 総口数
  sheet.setColumnWidth(7, 100);  // 販売済み口数
  sheet.setColumnWidth(8, 80);   // ステータス
  sheet.setColumnWidth(9, 100);  // 総売上
  sheet.setColumnWidth(10, 100); // 総原価
  sheet.setColumnWidth(11, 100); // 粗利
  sheet.setColumnWidth(12, 80);  // 粗利率
  sheet.setColumnWidth(13, 80);  // 原価率
  sheet.setColumnWidth(14, 100); // 1口あたり原価
  sheet.setColumnWidth(15, 100); // 1口あたり粗利
  sheet.setColumnWidth(16, 80);  // 期待値
  sheet.setColumnWidth(17, 80);  // 還元率
  sheet.setColumnWidth(18, 110); // 封入チェック

  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(2);
}

// =============================================================
// 3. オリパ明細（どのセットにどのカードを何枚封入したか）
// =============================================================
function setupOripaDetailSheet(ss) {
  let sheet = getOrCreateSheet(ss, 'オリパ明細');
  if (!sheet) return;

  const headers = [
    'セットID', 'カードID', 'カード名', '等賞',
    'レア度', '封入枚数', '原価小計', '買取相場小計',
    '当選確率(%)'
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeader(sheet, headers.length);

  // サンプルデータ（S001セット）
  const sampleDetails = [
    ['S001', 'C001', '', '1等', '', 1, '', '', ''],
    ['S001', 'C002', '', '2等', '', 2, '', '', ''],
    ['S001', 'C003', '', '3等', '', 5, '', '', ''],
    ['S001', 'C004', '', '4等', '', 10, '', '', ''],
    ['S001', 'C005', '', 'ハズレ', '', 82, '', '', ''],
  ];
  sheet.getRange(2, 1, sampleDetails.length, sampleDetails[0].length).setValues(sampleDetails);

  // 自動参照の数式（5000行分）
  for (let i = 2; i <= 5000; i++) {
    // カード名 = カード在庫からVLOOKUP
    sheet.getRange(i, 3).setFormula(
      `=IF(B${i}="","",IFERROR(VLOOKUP(B${i},'カード在庫'!A:B,2,FALSE),"[未登録]"))`
    );
    // レア度
    sheet.getRange(i, 5).setFormula(
      `=IF(B${i}="","",IFERROR(VLOOKUP(B${i},'カード在庫'!A:C,3,FALSE),""))`
    );
    // 原価小計 = 仕入れ単価 * 封入枚数
    sheet.getRange(i, 7).setFormula(
      `=IF(B${i}="","",IFERROR(VLOOKUP(B${i},'カード在庫'!A:E,5,FALSE),0)*F${i})`
    );
    // 買取相場小計 = 買取相場 * 封入枚数
    sheet.getRange(i, 8).setFormula(
      `=IF(B${i}="","",IFERROR(VLOOKUP(B${i},'カード在庫'!A:I,9,FALSE),0)*F${i})`
    );
    // 当選確率 = 封入枚数 / そのセットの総口数 * 100
    sheet.getRange(i, 9).setFormula(
      `=IF(OR(A${i}="",F${i}=""),"",IFERROR(F${i}/VLOOKUP(A${i},'オリパ一覧'!A:F,6,FALSE)*100,""))`
    );
  }

  // 数値フォーマット
  sheet.getRange(2, 6, 5000, 1).setNumberFormat('#,##0');
  sheet.getRange(2, 7, 5000, 2).setNumberFormat('#,##0');
  sheet.getRange(2, 9, 5000, 1).setNumberFormat('0.00');

  // 列幅
  sheet.setColumnWidth(1, 80);
  sheet.setColumnWidth(2, 80);
  sheet.setColumnWidth(3, 250);
  sheet.setColumnWidth(4, 80);
  sheet.setColumnWidth(5, 70);
  sheet.setColumnWidth(6, 80);
  sheet.setColumnWidth(7, 100);
  sheet.setColumnWidth(8, 100);
  sheet.setColumnWidth(9, 100);

  sheet.setFrozenRows(1);
}

// =============================================================
// 4. 日次・月次サマリ
// =============================================================
function setupDailySummarySheet(ss) {
  let sheet = getOrCreateSheet(ss, '日次・月次サマリ');
  if (!sheet) return;

  // --- 日次セクション ---
  sheet.getRange(1, 1).setValue('【日次サマリ】');
  const dailyHeaders = ['日付', 'セット数', '総売上', '総原価', '粗利', '粗利率(%)', '平均口数'];
  sheet.getRange(2, 1, 1, dailyHeaders.length).setValues([dailyHeaders]);
  styleHeaderRange(sheet, sheet.getRange(2, 1, 1, dailyHeaders.length));
  sheet.getRange(1, 1).setBackground('#1a73e8').setFontColor('#ffffff').setFontWeight('bold');

  // 日次は手動 or QUERY関数で集計（ここではQUERY）
  // QUERYだとGASから直接は入れにくいので、UNIQUE+SUMIFSパターンで
  // 直近60日分の枠を用意
  for (let i = 0; i < 60; i++) {
    const row = 3 + i;
    // 日付（オリパ一覧のユニーク日付を取得）
    sheet.getRange(row, 1).setFormula(
      `=IFERROR(INDEX(SORT(UNIQUE(FILTER('オリパ一覧'!C$2:C$500,'オリパ一覧'!C$2:C$500<>"")),1,FALSE),${i + 1}),"")`
    );
    // セット数
    sheet.getRange(row, 2).setFormula(
      `=IF(A${row}="","",COUNTIFS('オリパ一覧'!C$2:C$500,A${row}))`
    );
    // 総売上
    sheet.getRange(row, 3).setFormula(
      `=IF(A${row}="","",SUMIFS('オリパ一覧'!I$2:I$500,'オリパ一覧'!C$2:C$500,A${row}))`
    );
    // 総原価
    sheet.getRange(row, 4).setFormula(
      `=IF(A${row}="","",SUMIFS('オリパ一覧'!J$2:J$500,'オリパ一覧'!C$2:C$500,A${row}))`
    );
    // 粗利
    sheet.getRange(row, 5).setFormula(`=IF(A${row}="","",C${row}-D${row})`);
    // 粗利率
    sheet.getRange(row, 6).setFormula(`=IF(OR(A${row}="",C${row}=0),"",E${row}/C${row}*100)`);
    // 平均口数
    sheet.getRange(row, 7).setFormula(
      `=IF(A${row}="","",SUMIFS('オリパ一覧'!F$2:F$500,'オリパ一覧'!C$2:C$500,A${row})/B${row})`
    );
  }

  // --- 月次セクション ---
  sheet.getRange(1, 9).setValue('【月次サマリ】');
  sheet.getRange(1, 9).setBackground('#1a73e8').setFontColor('#ffffff').setFontWeight('bold');
  const monthlyHeaders = ['年月', 'セット数', '総売上', '総原価', '粗利', '粗利率(%)'];
  sheet.getRange(2, 9, 1, monthlyHeaders.length).setValues([monthlyHeaders]);
  styleHeaderRange(sheet, sheet.getRange(2, 9, 1, monthlyHeaders.length));

  // 月次は日次から集計（直近12ヶ月分）
  for (let i = 0; i < 12; i++) {
    const row = 3 + i;
    // 年月（ユニークな年月を取得）
    sheet.getRange(row, 9).setFormula(
      `=IFERROR(INDEX(SORT(UNIQUE(FILTER(EOMONTH('オリパ一覧'!C$2:C$500,0),'オリパ一覧'!C$2:C$500<>"")),1,FALSE),${i + 1}),"")`
    );
    // セット数（その月の日付範囲でCOUNTIFS）
    sheet.getRange(row, 10).setFormula(
      `=IF(I${row}="","",COUNTIFS('オリパ一覧'!C$2:C$500,">="&DATE(YEAR(I${row}),MONTH(I${row}),1),'オリパ一覧'!C$2:C$500,"<="&I${row}))`
    );
    // 総売上
    sheet.getRange(row, 11).setFormula(
      `=IF(I${row}="","",SUMPRODUCT(('オリパ一覧'!C$2:C$500>=DATE(YEAR(I${row}),MONTH(I${row}),1))*('オリパ一覧'!C$2:C$500<=I${row})*'オリパ一覧'!I$2:I$500))`
    );
    // 総原価
    sheet.getRange(row, 12).setFormula(
      `=IF(I${row}="","",SUMPRODUCT(('オリパ一覧'!C$2:C$500>=DATE(YEAR(I${row}),MONTH(I${row}),1))*('オリパ一覧'!C$2:C$500<=I${row})*'オリパ一覧'!J$2:J$500))`
    );
    // 粗利
    sheet.getRange(row, 13).setFormula(`=IF(I${row}="","",K${row}-L${row})`);
    // 粗利率
    sheet.getRange(row, 14).setFormula(`=IF(OR(I${row}="",K${row}=0),"",M${row}/K${row}*100)`);
  }

  // 数値フォーマット
  sheet.getRange(3, 3, 60, 4).setNumberFormat('#,##0');
  sheet.getRange(3, 6, 60, 1).setNumberFormat('0.0');
  sheet.getRange(3, 7, 60, 1).setNumberFormat('0');
  sheet.getRange(3, 11, 12, 3).setNumberFormat('#,##0');
  sheet.getRange(3, 14, 12, 1).setNumberFormat('0.0');
  sheet.getRange(3, 9, 12, 1).setNumberFormat('yyyy/MM');

  sheet.setColumnWidth(1, 100);
  sheet.setColumnWidth(9, 100);
  sheet.setFrozenRows(2);
}

// =============================================================
// 6. ダッシュボード
// =============================================================
function setupDashboardSheet(ss) {
  let sheet = getOrCreateSheet(ss, 'ダッシュボード');
  if (!sheet) return;

  const data = [
    ['オリパ利益計算ダッシュボード', '', '', '', '', ''],
    ['', '', '', '', '', ''],
    ['【全体KPI】', '', '', '【在庫状況】', '', ''],
    ['累計セット数', '', '', '在庫カード種類数', '', ''],
    ['累計売上', '', '', '在庫カード総枚数', '', ''],
    ['累計原価', '', '', '在庫金額合計', '', ''],
    ['累計粗利', '', '', '在庫切れカード数', '', ''],
    ['累計粗利率(%)', '', '', '', '', ''],
    ['', '', '', '', '', ''],
    ['【今月の実績】', '', '', '【直近セット TOP5（粗利率順）】', '', ''],
    ['今月セット数', '', '', 'セット名', '粗利率(%)', '粗利'],
    ['今月売上', '', '', '', '', ''],
    ['今月原価', '', '', '', '', ''],
    ['今月粗利', '', '', '', '', ''],
    ['今月粗利率(%)', '', '', '', '', ''],
    ['今月平均粗利/セット', '', '', '', '', ''],
  ];
  sheet.getRange(1, 1, data.length, 6).setValues(data);

  // --- 全体KPI ---
  // 累計セット数
  sheet.getRange(4, 2).setFormula('=COUNTA(\'オリパ一覧\'!A2:A500)');
  // 累計売上
  sheet.getRange(5, 2).setFormula('=SUM(\'オリパ一覧\'!I2:I500)');
  // 累計原価
  sheet.getRange(6, 2).setFormula('=SUM(\'オリパ一覧\'!J2:J500)');
  // 累計粗利
  sheet.getRange(7, 2).setFormula('=B5-B6');
  // 累計粗利率
  sheet.getRange(8, 2).setFormula('=IF(B5=0,0,B7/B5*100)');

  // --- 在庫状況 ---
  // 在庫カード種類数（在庫残>0のカード数）
  sheet.getRange(4, 5).setFormula('=COUNTIFS(\'カード在庫\'!H2:H500,">"&0)');
  // 在庫カード総枚数
  sheet.getRange(5, 5).setFormula('=SUMIFS(\'カード在庫\'!H2:H500,\'カード在庫\'!H2:H500,">"&0)');
  // 在庫金額合計 = SUM(在庫残 * 仕入れ単価)
  sheet.getRange(6, 5).setFormula(
    '=SUMPRODUCT(IF(\'カード在庫\'!A2:A500<>"",\'カード在庫\'!H2:H500*\'カード在庫\'!E2:E500,0))'
  );
  // 在庫切れカード数
  sheet.getRange(7, 5).setFormula(
    '=COUNTIFS(\'カード在庫\'!A2:A500,"<>",\'カード在庫\'!H2:H500,"<=0")'
  );

  // --- 今月の実績 ---
  const thisMonthStart = '=DATE(YEAR(TODAY()),MONTH(TODAY()),1)';
  const thisMonthEnd = '=EOMONTH(TODAY(),0)';
  // 今月セット数
  sheet.getRange(11, 2).setFormula(
    `=COUNTIFS('オリパ一覧'!C2:C500,">="&DATE(YEAR(TODAY()),MONTH(TODAY()),1),'オリパ一覧'!C2:C500,"<="&EOMONTH(TODAY(),0))`
  );
  // 今月売上
  sheet.getRange(12, 2).setFormula(
    `=SUMPRODUCT(('オリパ一覧'!C2:C500>=DATE(YEAR(TODAY()),MONTH(TODAY()),1))*('オリパ一覧'!C2:C500<=EOMONTH(TODAY(),0))*'オリパ一覧'!I2:I500)`
  );
  // 今月原価
  sheet.getRange(13, 2).setFormula(
    `=SUMPRODUCT(('オリパ一覧'!C2:C500>=DATE(YEAR(TODAY()),MONTH(TODAY()),1))*('オリパ一覧'!C2:C500<=EOMONTH(TODAY(),0))*'オリパ一覧'!J2:J500)`
  );
  // 今月粗利
  sheet.getRange(14, 2).setFormula('=B12-B13');
  // 今月粗利率
  sheet.getRange(15, 2).setFormula('=IF(B12=0,0,B14/B12*100)');
  // 今月平均粗利/セット
  sheet.getRange(16, 2).setFormula('=IF(B11=0,0,B14/B11)');

  // --- 直近TOP5（粗利率が高い順） ---
  for (let i = 0; i < 5; i++) {
    const row = 12 + i;
    sheet.getRange(row, 4).setFormula(
      `=IFERROR(INDEX(SORT(FILTER('オリパ一覧'!B$2:B$500,'オリパ一覧'!A$2:A$500<>""),FILTER('オリパ一覧'!L$2:L$500,'オリパ一覧'!A$2:A$500<>""),FALSE),${i + 1}),"")`
    );
    sheet.getRange(row, 5).setFormula(
      `=IFERROR(INDEX(SORT(FILTER('オリパ一覧'!L$2:L$500,'オリパ一覧'!A$2:A$500<>""),FILTER('オリパ一覧'!L$2:L$500,'オリパ一覧'!A$2:A$500<>""),FALSE),${i + 1}),"")`
    );
    sheet.getRange(row, 6).setFormula(
      `=IFERROR(INDEX(SORT(FILTER('オリパ一覧'!K$2:K$500,'オリパ一覧'!A$2:A$500<>""),FILTER('オリパ一覧'!L$2:L$500,'オリパ一覧'!A$2:A$500<>""),FALSE),${i + 1}),"")`
    );
  }

  // --- 書式 ---
  // タイトル
  sheet.getRange(1, 1, 1, 6).merge()
    .setBackground('#1a73e8').setFontColor('#ffffff')
    .setFontWeight('bold').setFontSize(16)
    .setHorizontalAlignment('center');

  // セクションヘッダー
  ['A3', 'D3', 'A10', 'D10'].forEach(cell => {
    sheet.getRange(cell).setBackground('#e8eaf6').setFontWeight('bold');
  });

  // ラベル列
  [4, 5, 6, 7, 8, 11, 12, 13, 14, 15, 16].forEach(r => {
    sheet.getRange(r, 1).setFontWeight('bold');
  });
  [4, 5, 6, 7].forEach(r => {
    sheet.getRange(r, 4).setFontWeight('bold');
  });

  // 数値フォーマット
  sheet.getRange('B5').setNumberFormat('#,##0');
  sheet.getRange('B6').setNumberFormat('#,##0');
  sheet.getRange('B7').setNumberFormat('#,##0');
  sheet.getRange('B8').setNumberFormat('0.0');
  sheet.getRange('B12').setNumberFormat('#,##0');
  sheet.getRange('B13').setNumberFormat('#,##0');
  sheet.getRange('B14').setNumberFormat('#,##0');
  sheet.getRange('B15').setNumberFormat('0.0');
  sheet.getRange('B16').setNumberFormat('#,##0');
  sheet.getRange('E5').setNumberFormat('#,##0');
  sheet.getRange('E6').setNumberFormat('#,##0');
  sheet.getRange(12, 5, 5, 1).setNumberFormat('0.0');
  sheet.getRange(12, 6, 5, 1).setNumberFormat('#,##0');

  // KPI値を大きく表示
  ['B4', 'B5', 'B7', 'B8', 'E5', 'E6'].forEach(cell => {
    sheet.getRange(cell).setFontSize(14).setFontWeight('bold');
  });

  // 粗利マイナスは赤
  const rule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(0)
    .setFontColor('#d32f2f')
    .setRanges([sheet.getRange('B7'), sheet.getRange('B14')])
    .build();
  sheet.setConditionalFormatRules([rule]);

  sheet.setColumnWidth(1, 180);
  sheet.setColumnWidth(2, 120);
  sheet.setColumnWidth(3, 30);
  sheet.setColumnWidth(4, 200);
  sheet.setColumnWidth(5, 100);
  sheet.setColumnWidth(6, 100);
}

// =============================================================
// オリパ一覧マイグレーション（既存データを保持したまま列追加）
// =============================================================
function migrateOripaList() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('オリパ一覧');
  if (!sheet) {
    SpreadsheetApp.getUi().alert('オリパ一覧シートが見つかりません');
    return;
  }

  const header1 = sheet.getRange(1, 1).getValue();
  if (header1 !== 'セットID') {
    SpreadsheetApp.getUi().alert('オリパ一覧のヘッダーが想定と異なります');
    return;
  }

  // 現在のヘッダーを確認して、既にマイグレ済みかチェック
  const currentHeaders = sheet.getRange(1, 1, 1, 18).getValues()[0];
  if (currentHeaders[6] === '販売済み口数') {
    SpreadsheetApp.getUi().alert('既に最新版です');
    return;
  }

  // --- 旧ヘッダー（14列） ---
  // A=セットID, B=セット名, C=作成日, D=担当者,
  // E=1口価格, F=総口数, G=ステータス,
  // H=総売上, I=総原価, J=粗利, K=粗利率(%),
  // L=期待値, M=還元率(%), N=封入チェック

  // 1. G列の前に「販売済み口数」列を挿入（ステータスが右にずれる）
  sheet.insertColumnBefore(7);
  sheet.getRange(1, 7).setValue('販売済み口数');

  // 2. 粗利率の後（今のL列の後）に3列挿入：原価率, 1口あたり原価, 1口あたり粗利
  //    挿入後: ..., K=粗利, L=粗利率, M=原価率, N=1口あたり原価, O=1口あたり粗利, P=期待値, Q=還元率, R=封入チェック
  sheet.insertColumnsAfter(12, 3);
  sheet.getRange(1, 13).setValue('原価率(%)');
  sheet.getRange(1, 14).setValue('1口あたり原価');
  sheet.getRange(1, 15).setValue('1口あたり粗利');

  // ヘッダー書式を再適用
  const numCols = 18;
  sheet.getRange(1, 1, 1, numCols)
    .setBackground('#1a73e8')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');

  // 3. 数式を全行に設定（既存データ行を検出）
  const lastRow = Math.max(sheet.getLastRow(), 2);
  for (let i = 2; i <= Math.max(lastRow, 500); i++) {
    // I: 総売上 = 1口価格 * 販売済み口数（空欄なら総口数）
    sheet.getRange(i, 9).setFormula(
      `=IF(A${i}="","",E${i}*IF(G${i}="",F${i},G${i}))`
    );
    // J: 総原価
    sheet.getRange(i, 10).setFormula(
      `=IF(A${i}="","",SUMIFS('オリパ明細'!G$2:G$5000,'オリパ明細'!A$2:A$5000,A${i}))`
    );
    // K: 粗利
    sheet.getRange(i, 11).setFormula(
      `=IF(A${i}="","",I${i}-J${i})`
    );
    // L: 粗利率
    sheet.getRange(i, 12).setFormula(
      `=IF(OR(A${i}="",I${i}=0),"",K${i}/I${i}*100)`
    );
    // M: 原価率
    sheet.getRange(i, 13).setFormula(
      `=IF(OR(A${i}="",I${i}=0),"",J${i}/I${i}*100)`
    );
    // N: 1口あたり原価
    sheet.getRange(i, 14).setFormula(
      `=IF(OR(A${i}="",F${i}=0),"",J${i}/F${i})`
    );
    // O: 1口あたり粗利
    sheet.getRange(i, 15).setFormula(
      `=IF(OR(A${i}="",F${i}=0),"",K${i}/F${i})`
    );
    // P: 期待値
    sheet.getRange(i, 16).setFormula(
      `=IF(A${i}="","",SUMIFS('オリパ明細'!H$2:H$5000,'オリパ明細'!A$2:A$5000,A${i})/F${i})`
    );
    // Q: 還元率
    sheet.getRange(i, 17).setFormula(
      `=IF(OR(A${i}="",E${i}=0),"",P${i}/E${i}*100)`
    );
    // R: 封入チェック
    sheet.getRange(i, 18).setFormula(
      `=IF(A${i}="","",IF(SUMIFS('オリパ明細'!F$2:F$5000,'オリパ明細'!A$2:A$5000,A${i})=F${i},"OK","NG: "&SUMIFS('オリパ明細'!F$2:F$5000,'オリパ明細'!A$2:A$5000,A${i})&"/"&F${i}))`
    );
  }

  // 4. ステータスに「解体」追加
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['準備中', '販売中', '完売', '解体', '中止'])
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, 8, 500, 1).setDataValidation(statusRule);

  // 5. 数値フォーマット
  sheet.getRange(2, 5, 500, 1).setNumberFormat('#,##0');
  sheet.getRange(2, 9, 500, 3).setNumberFormat('#,##0');
  sheet.getRange(2, 12, 500, 2).setNumberFormat('0.0');
  sheet.getRange(2, 14, 500, 2).setNumberFormat('#,##0');
  sheet.getRange(2, 16, 500, 1).setNumberFormat('#,##0');
  sheet.getRange(2, 17, 500, 1).setNumberFormat('0.0');

  // 6. 条件付き書式
  const profitRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(0)
    .setFontColor('#d32f2f')
    .setBackground('#fce4ec')
    .setRanges([sheet.getRange(2, 11, 500, 1), sheet.getRange(2, 15, 500, 1)])
    .build();
  const ngRule = SpreadsheetApp.newConditionalFormatRule()
    .whenTextStartsWith('NG')
    .setFontColor('#d32f2f')
    .setBackground('#fce4ec')
    .setRanges([sheet.getRange(2, 18, 500, 1)])
    .build();
  const evRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThan(100)
    .setFontColor('#d32f2f')
    .setRanges([sheet.getRange(2, 17, 500, 1)])
    .build();
  sheet.setConditionalFormatRules([profitRule, ngRule, evRule]);

  // 7. 列幅
  sheet.setColumnWidth(7, 100);
  sheet.setColumnWidth(13, 80);
  sheet.setColumnWidth(14, 100);
  sheet.setColumnWidth(15, 100);

  SpreadsheetApp.getUi().alert(
    'オリパ一覧を最新版に更新しました！\n\n' +
    '【追加された列】\n' +
    '- 販売済み口数（空欄=完売扱い）\n' +
    '- 原価率(%)\n' +
    '- 1口あたり原価\n' +
    '- 1口あたり粗利\n' +
    '- ステータスに「解体」追加'
  );
}

// =============================================================
// 新規セット作成（メニューから実行）
// =============================================================
function createNewSet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const listSheet = ss.getSheetByName('オリパ一覧');
  if (!listSheet) {
    SpreadsheetApp.getUi().alert('先に初期セットアップを実行してください');
    return;
  }

  // 最後のセットIDを取得して+1
  const lastRow = listSheet.getLastRow();
  let nextId = 'S001';
  if (lastRow >= 2) {
    const lastId = listSheet.getRange(lastRow, 1).getValue();
    if (lastId && typeof lastId === 'string' && lastId.startsWith('S')) {
      const num = parseInt(lastId.replace('S', ''), 10) + 1;
      nextId = 'S' + String(num).padStart(3, '0');
    }
  }

  const ui = SpreadsheetApp.getUi();

  const nameRes = ui.prompt('新規セット作成', 'セット名を入力してください:', ui.ButtonSet.OK_CANCEL);
  if (nameRes.getSelectedButton() !== ui.Button.OK) return;
  const setName = nameRes.getResponseText();

  const priceRes = ui.prompt('新規セット作成', '1口価格（円）を入力してください:', ui.ButtonSet.OK_CANCEL);
  if (priceRes.getSelectedButton() !== ui.Button.OK) return;
  const price = parseInt(priceRes.getResponseText(), 10);

  const qtyRes = ui.prompt('新規セット作成', '総口数を入力してください:', ui.ButtonSet.OK_CANCEL);
  if (qtyRes.getSelectedButton() !== ui.Button.OK) return;
  const qty = parseInt(qtyRes.getResponseText(), 10);

  const memberRes = ui.prompt('新規セット作成', '担当者名を入力してください:', ui.ButtonSet.OK_CANCEL);
  if (memberRes.getSelectedButton() !== ui.Button.OK) return;
  const member = memberRes.getResponseText();

  if (isNaN(price) || isNaN(qty)) {
    ui.alert('価格と口数は数値で入力してください');
    return;
  }

  // 新しい行に追加
  const newRow = lastRow + 1;
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  listSheet.getRange(newRow, 1).setValue(nextId);
  listSheet.getRange(newRow, 2).setValue(setName);
  listSheet.getRange(newRow, 3).setValue(today);
  listSheet.getRange(newRow, 4).setValue(member);
  listSheet.getRange(newRow, 5).setValue(price);
  listSheet.getRange(newRow, 6).setValue(qty);
  // G列（販売済み口数）は空欄のまま = 完売扱い
  listSheet.getRange(newRow, 8).setValue('準備中');

  // オリパ明細シートに移動
  const detailSheet = ss.getSheetByName('オリパ明細');
  if (detailSheet) {
    ss.setActiveSheet(detailSheet);
    // 明細の最終行の次に移動
    const detailLastRow = detailSheet.getLastRow();
    detailSheet.getRange(detailLastRow + 1, 1).activate();
  }

  ui.alert(
    'セット「' + nextId + ': ' + setName + '」を作成しました！\n\n' +
    'オリパ明細シートに移動しました。\n' +
    'セットID「' + nextId + '」でカードを封入してください。'
  );
}

// =============================================================
// ユーティリティ
// =============================================================
function getOrCreateSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (sheet) {
    return null; // 既存シートはスキップ
  }
  return ss.insertSheet(name);
}

function styleHeader(sheet, numCols) {
  const range = sheet.getRange(1, 1, 1, numCols);
  styleHeaderRange(sheet, range);
  sheet.setFrozenRows(1);
}

function styleHeaderRange(sheet, range) {
  range.setBackground('#1a73e8')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
}
