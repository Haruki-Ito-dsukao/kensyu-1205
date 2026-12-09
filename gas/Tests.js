/**
 * テストケース（docs/05_テストケース.md と同じ番号）
 * 1 件ごとにシートを初期化してから実行し、結果を「test_results」シートに書き出す。
 */

function runAllTests() {
  // テストを 2 つ同時に流すと、片方の setupSheets がもう片方のデータを消して結果が狂う。
  // lendDevice が使うスクリプトロックとは別の、ドキュメントロックで 1 本ずつにする。
  const testLock = LockService.getDocumentLock();
  if (!testLock.tryLock(1000)) {
    SpreadsheetApp.getActiveSpreadsheet().toast('別のテストを実行中です。終わってからもう一度実行してください。');
    return;
  }
  try {
    runAllTestsCore_();
  } finally {
    testLock.releaseLock();
  }
}

function runAllTestsCore_() {
  const today = formatDate_(new Date());
  const day = function (n) { return addDays_(today, n); };
  const ok = 'OK';

  const cases = [
    // --- 正常系 ---
    { no: 'T01', title: '正常：相沢が PC-0001 を 7 日後まで借りる', args: ['PC-0001', 1011, day(7), '出張'], expect: ok,
      after: function () { return expectDevice_('PC-0001', 'LENT') || expectLendingCount_(1); } },
    { no: 'T02', title: '境界：返却予定日が今日', args: ['PC-0001', 1011, day(0), '会議'], expect: ok },
    { no: 'T03', title: '境界：返却予定日が今日＋14 日', args: ['PC-0001', 1011, day(14), '出張'], expect: ok },
    { no: 'T04', title: '境界：利用目的がちょうど 100 文字', args: ['PC-0001', 1011, day(7), repeat_('あ', 100)], expect: ok },
    { no: 'T05', title: '日付の書き方：yyyy/MM/dd でも受け付ける', args: ['PC-0001', 1011, slash_(day(7)), '出張'], expect: ok },

    // --- ④ 入力値 ---
    { no: 'T06', title: '資産番号が空', args: ['', 1011, day(7), '出張'], expect: 'E-01' },
    { no: 'T07', title: '社員 ID が数字でない', args: ['PC-0001', 'abc', day(7), '出張'], expect: 'E-02' },
    { no: 'T08', title: '返却予定日が空', args: ['PC-0001', 1011, '', '出張'], expect: 'E-03' },
    { no: 'T09', title: '存在しない日付 2026/02/30', args: ['PC-0001', 1011, '2026/02/30', '出張'], expect: 'E-04' },
    { no: 'T10', title: '返却予定日が昨日', args: ['PC-0001', 1011, day(-1), '出張'], expect: 'E-05' },
    { no: 'T11', title: '返却予定日が今日＋15 日', args: ['PC-0001', 1011, day(15), '出張'], expect: 'E-06' },
    { no: 'T12', title: '返却予定日が 10 年後', args: ['PC-0001', 1011, day(3650), '出張'], expect: 'E-06' },
    { no: 'T13', title: '利用目的が空白だけ', args: ['PC-0001', 1011, day(7), '   '], expect: 'E-07' },
    { no: 'T14', title: '利用目的が 101 文字', args: ['PC-0001', 1011, day(7), repeat_('あ', 101)], expect: 'E-08' },

    // --- ⑦ ロック ---
    { no: 'T15', title: 'ロックが取れない（テスト用に失敗させる）', args: ['PC-0001', 1011, day(7), '出張', { failAt: 'lock' }], expect: 'E-09',
      after: function () { return expectDevice_('PC-0001', 'AVAILABLE') || expectLendingCount_(0); } },

    // --- ② 人の状態 ---
    { no: 'T16', title: '未登録の社員 ID 9999', args: ['PC-0001', 9999, day(7), '出張'], expect: 'E-10' },
    { no: 'T17', title: '休職中（上田 1033）', args: ['PC-0001', 1033, day(7), '出張'], expect: 'E-11' },
    { no: 'T18', title: '退職済み（遠藤 1042）', args: ['PC-0001', 1042, day(7), '出張'], expect: 'E-12' },
    { no: 'T19', title: '延滞中の人が新規に借りる（大川 1055 が PC-0006 を延滞中）',
      prepare: function () { seedLending_(6, 1055, day(-3)); setDeviceStatus_('PC-0006', 'LENT'); },
      args: ['PC-0001', 1055, day(7), '出張'], expect: 'E-13' },
    { no: 'T20', title: '2 台目を借りる（1 人 1 台まで）',
      prepare: function () { lendDevice('PC-0002', 1011, day(7), '出張'); },
      args: ['PC-0001', 1011, day(7), '出張'], expect: 'E-14' },
    { no: 'T21', title: '確定ボタンの 2 度押し（同じ内容で 2 回呼ぶ）',
      prepare: function () { lendDevice('PC-0001', 1011, day(7), '出張'); },
      args: ['PC-0001', 1011, day(7), '出張'], expect: 'E-14',
      after: function () { return expectLendingCount_(1); } },

    // --- ① 在庫・状態 ---
    { no: 'T22', title: '登録されていない資産番号 PC-9999', args: ['PC-9999', 1011, day(7), '出張'], expect: 'E-15' },
    { no: 'T23', title: '修理中の端末 PC-0004', args: ['PC-0004', 1011, day(7), '出張'], expect: 'E-16' },
    { no: 'T24', title: '廃棄済みの端末 PC-0010', args: ['PC-0010', 1011, day(7), '出張'], expect: 'E-17' },
    { no: 'T25', title: '貸出中の端末 PC-0003', args: ['PC-0003', 1011, day(7), '出張'], expect: 'E-18' },
    { no: 'T26', title: '二重貸出：相沢が借りた PC-0001 を井上が借りる',
      prepare: function () { lendDevice('PC-0001', 1011, day(7), '出張'); },
      args: ['PC-0001', 1024, day(7), '検証'], expect: 'E-18',
      after: function () { return expectLendingCount_(1); } },
    { no: 'T27', title: '不整合：AVAILABLE なのに未返却の記録がある PC-0008',
      prepare: function () { seedLending_(8, 1042, day(3)); },
      args: ['PC-0008', 1024, day(7), '検証'], expect: 'E-19',
      after: function () { return expectDevice_('PC-0008', 'AVAILABLE') || expectLendingCount_(1); } },

    // --- ⑦ 失敗時 ---
    { no: 'T28', title: '書き込み途中の失敗：status 更新後、lendings 追加で失敗 → 元に戻る',
      args: ['PC-0001', 1011, day(7), '出張', { failAt: 'append' }], expect: 'E-20',
      after: function () { return expectDevice_('PC-0001', 'AVAILABLE') || expectLendingCount_(0); } },
  ];

  const results = [['No', 'テスト内容', '期待', '結果コード', '返ってきたメッセージ', 'データの確認', '判定']];
  cases.forEach(function (c) {
    setupSheets();
    if (c.prepare) c.prepare();
    const r = lendDevice.apply(null, c.args);
    const afterMsg = c.after ? (c.after() || 'OK') : '-';
    const pass = r.code === c.expect && (afterMsg === 'OK' || afterMsg === '-');
    results.push([c.no, c.title, c.expect, r.code, r.message, afterMsg, pass ? '○' : '×']);
  });

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('test_results') || ss.insertSheet('test_results');
  sheet.clear();
  sheet.getRange(1, 1, results.length, results[0].length).setValues(results);
  sheet.getRange(1, 1, 1, results[0].length).setFontWeight('bold');
  sheet.setFrozenRows(1);
  const passed = results.filter(function (r) { return r[6] === '○'; }).length;
  sheet.getRange(results.length + 2, 1).setValue('実行日時：' + Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd HH:mm') +
    '　合格 ' + passed + ' / ' + cases.length);
  setupSheets(); // テストで散らかったデータを元に戻す
  console.log('合格 ' + passed + ' / ' + cases.length);
}

// ---- テスト用の補助 ----

function seedLending_(deviceId, userId, dueYmd) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('lendings');
  const nextId = Math.max(1, sheet.getLastRow());
  sheet.appendRow([nextId, deviceId, userId, new Date(), toDateObj_(dueYmd), '', 'テスト用の事前データ']);
}

function setDeviceStatus_(assetNo, status) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('devices');
  const t = readTable_(sheet);
  const d = t.rows.find(function (r) { return r.asset_no === assetNo; });
  sheet.getRange(d._row, t.col.status + 1).setValue(status);
}

function expectDevice_(assetNo, status) {
  const t = readTable_(SpreadsheetApp.getActiveSpreadsheet().getSheetByName('devices'));
  const d = t.rows.find(function (r) { return r.asset_no === assetNo; });
  return d.status === status ? '' : assetNo + ' の status が ' + d.status + '（期待 ' + status + '）';
}

function expectLendingCount_(n) {
  const t = readTable_(SpreadsheetApp.getActiveSpreadsheet().getSheetByName('lendings'));
  return t.rows.length === n ? '' : 'lendings が ' + t.rows.length + ' 行（期待 ' + n + ' 行）';
}

function repeat_(s, n) {
  return new Array(n + 1).join(s);
}
