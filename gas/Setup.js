/**
 * シートの準備：devices / lendings / employees を作り、初期データを入れる。
 * 何度実行しても同じ状態に戻る（テスト前のリセットにも使う）。
 */

const DEVICES_HEADER = ['id', 'asset_no', 'model_name', 'device_type', 'status', 'purchased_at'];
const LENDINGS_HEADER = ['id', 'device_id', 'user_id', 'lent_at', 'due_date', 'returned_at', 'purpose'];
const EMPLOYEES_HEADER = ['id', 'name', 'department', 'employment_status'];

// 配布資料_AIP-4_端末マスタ（4 月 10 日時点）。id は資料に無いため 1〜20 を振った
const DEVICES_DATA = [
  [1, 'PC-0001', 'ノート A', 'LAPTOP', 'AVAILABLE', '2021-04-01'],
  [2, 'PC-0002', 'ノート A', 'LAPTOP', 'AVAILABLE', '2021-04-01'],
  [3, 'PC-0003', 'ノート A', 'LAPTOP', 'LENT', '2021-04-01'],
  [4, 'PC-0004', 'ノート A', 'LAPTOP', 'REPAIR', '2021-04-01'],
  [5, 'PC-0005', 'ノート B', 'LAPTOP', 'LENT', '2022-03-15'],
  [6, 'PC-0006', 'ノート B', 'LAPTOP', 'AVAILABLE', '2022-03-15'],
  [7, 'PC-0007', 'ノート B', 'LAPTOP', 'LENT', '2022-03-15'],
  [8, 'PC-0008', 'ノート B', 'LAPTOP', 'AVAILABLE', '2022-03-15'],
  [9, 'PC-0009', 'ノート B', 'LAPTOP', 'LENT', '2022-03-15'],
  [10, 'PC-0010', 'ノート C', 'LAPTOP', 'DISPOSED', '2019-09-01'],
  [11, 'PC-0011', 'ノート C', 'LAPTOP', 'AVAILABLE', '2023-06-20'],
  [12, 'PC-0012', 'ノート C', 'LAPTOP', 'LENT', '2023-06-20'],
  [13, 'PC-0013', 'ノート C', 'LAPTOP', 'AVAILABLE', '2023-06-20'],
  [14, 'PC-0014', 'ノート C', 'LAPTOP', 'LENT', '2023-06-20'],
  [15, 'PC-0015', 'ノート D', 'LAPTOP', 'LENT', '2024-08-05'],
  [16, 'PC-0016', 'ノート D', 'LAPTOP', 'AVAILABLE', '2024-08-05'],
  [17, 'PC-0017', 'ノート D', 'LAPTOP', 'AVAILABLE', '2024-08-05'],
  [18, 'PC-0018', 'ノート D', 'LAPTOP', 'LENT', '2024-08-05'],
  [19, 'PC-0019', 'ノート D', 'LAPTOP', 'AVAILABLE', '2024-08-05'],
  [20, 'PC-0020', 'ノート D', 'LAPTOP', 'AVAILABLE', '2024-08-05'],
];

// 配布資料 §6 のテスト用データ
const EMPLOYEES_DATA = [
  [1011, '相沢', '開発部', 'ACTIVE'],
  [1024, '井上', '開発部', 'ACTIVE'],
  [1033, '上田', '営業部', 'LEAVE'],
  [1042, '遠藤', '営業部', 'RETIRED'],
  [1055, '大川', '管理部', 'ACTIVE'],
];

/** メニューから実行する：3 シートを作り直す */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const devices = DEVICES_DATA.map(function (r) {
    return r.slice(0, 5).concat([toDateObj_(r[5])]);
  });
  writeSheet_(ss, 'devices', DEVICES_HEADER, devices);
  writeSheet_(ss, 'lendings', LENDINGS_HEADER, []);
  writeSheet_(ss, 'employees', EMPLOYEES_HEADER, EMPLOYEES_DATA);

  // 日付列の表示形式
  ss.getSheetByName('devices').getRange('F:F').setNumberFormat('yyyy/MM/dd');
  const lend = ss.getSheetByName('lendings');
  lend.getRange('D:D').setNumberFormat('yyyy/MM/dd HH:mm');
  lend.getRange('E:E').setNumberFormat('yyyy/MM/dd');
  lend.getRange('F:F').setNumberFormat('yyyy/MM/dd HH:mm');
  SpreadsheetApp.flush();
}

function writeSheet_(ss, name, header, rows) {
  const sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  sheet.clear();
  sheet.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, header.length).setValues(rows);
  }
  sheet.setFrozenRows(1);
}

/** スプレッドシートを開いたときにメニューを出す */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('PC貸出')
    .addItem('貸し出す', 'showLendForm')
    .addSeparator()
    .addItem('【実演用】途中で失敗させる', 'demoFailure')
    .addSeparator()
    .addItem('シートを初期化', 'setupSheets')
    .addItem('テストを全部実行', 'runAllTests')
    .addToUi();
}
