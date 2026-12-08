/**
 * AIP-4 PC 貸出処理
 * 仕様：docs/03_例外系仕様書.md（バリデーション定義・業務ルール B-x・エラーメッセージ E-xx）
 */

const TZ = 'Asia/Tokyo';
const MAX_LEND_DAYS = 14;      // B-5 貸出期間は最長 14 日
const PURPOSE_MAX = 100;       // 利用目的は 100 文字以内
const LOCK_WAIT_MS = 10000;    // B-6 ロックは最大 10 秒待つ

/**
 * 端末を貸し出す。
 * @param {string} assetNo  資産番号（例：PC-0001）
 * @param {number|string} userId 借用者の社員 ID
 * @param {string|Date} dueDate 返却予定日（yyyy-MM-dd / yyyy/MM/dd / Date）
 * @param {string} purpose 利用目的
 * @param {Object=} testHook テスト専用（失敗を意図的に起こす）。通常は渡さない
 * @return {{ok: boolean, message: string, code: string}}
 */
function lendDevice(assetNo, userId, dueDate, purpose, testHook) {
  const hook = testHook || {};

  // ===== ① 入力値のチェック（シートを読まずに判定できるので、ロックの前に行う） =====
  const asset = String(assetNo == null ? '' : assetNo).trim();
  const uidText = String(userId == null ? '' : userId).trim();
  const purposeText = String(purpose == null ? '' : purpose).trim();

  if (asset === '') return ng_('E-01', '資産番号を指定してください。');
  if (!/^\d+$/.test(uidText)) return ng_('E-02', '社員 ID を正しく指定してください。');
  if (dueDate == null || String(dueDate).trim() === '') return ng_('E-03', '返却予定日を入力してください。');

  const due = parseDate_(dueDate);
  if (due === null) {
    return ng_('E-04', '返却予定日が正しい日付ではありません。（例：2026/02/30 は存在しません）');
  }
  // 日付は「yyyy-MM-dd の文字列」どうしで比べる（時刻・タイムゾーンのずれを避けるため）
  // 「今日」は lendDevice を実行した時点＝確定した時点の日付（洗い出し No.21）
  const today = formatDate_(new Date());
  const lastDay = addDays_(today, MAX_LEND_DAYS);
  if (due < today) {
    return ng_('E-05', '返却予定日に過去の日付は指定できません。今日以降の日付を入力してください。');
  }
  if (due > lastDay) {
    return ng_('E-06', '返却予定日は今日から ' + MAX_LEND_DAYS + ' 日以内（' + slash_(lastDay) + ' まで）で指定してください。');
  }
  if (purposeText === '') return ng_('E-07', '利用目的を入力してください。');
  if (purposeText.length > PURPOSE_MAX) {
    return ng_('E-08', '利用目的は ' + PURPOSE_MAX + ' 文字以内で入力してください。（現在 ' + purposeText.length + ' 文字）');
  }

  // ===== ② ロックを取る（B-6：1 件ずつ順番に処理する） =====
  const lock = LockService.getScriptLock();
  if (hook.failAt === 'lock' || !lock.tryLock(LOCK_WAIT_MS)) {
    return ng_('E-09', 'ただいま混み合っています。少し待ってからもう一度お試しください。');
  }

  try {
    // ロックを取った「後」に読む。ロック前に読んだ値は、他の人の処理で古くなっている可能性がある
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const devSheet = ss.getSheetByName('devices');
    const lendSheet = ss.getSheetByName('lendings');
    const employees = readTable_(ss.getSheetByName('employees'));
    const devices = readTable_(devSheet);
    const lendings = readTable_(lendSheet);

    // ===== ③ 人のチェック（どの端末を選んでも解決しないので、端末より先に伝える） =====
    const emp = employees.rows.find(function (r) { return String(r.id) === uidText; });
    if (!emp) return ng_('E-10', '社員 ID「' + uidText + '」は登録されていません。');
    if (emp.employment_status === 'LEAVE') return ng_('E-11', '休職中の方は貸出できません。');
    if (emp.employment_status !== 'ACTIVE') return ng_('E-12', '退職された方は貸出できません。');

    // B-3 1 人 1 台まで ／ B-4 延滞中ならそれを伝える
    const myOpen = lendings.rows.find(function (r) {
      return String(r.user_id) === uidText && isBlank_(r.returned_at);
    });
    if (myOpen) {
      const myDevice = devices.rows.find(function (d) { return String(d.id) === String(myOpen.device_id); });
      const myAsset = myDevice ? myDevice.asset_no : '端末 ID ' + myOpen.device_id;
      const myDue = formatDate_(myOpen.due_date);
      if (myDue < today) {
        return ng_('E-13', '返却予定日（' + slash_(myDue) + '）を過ぎた端末 ' + myAsset + ' があります。返却してから申請してください。');
      }
      return ng_('E-14', 'すでに ' + myAsset + ' を借りています。返却してから申請してください。');
    }

    // ===== ④ 端末のチェック（B-1） =====
    const dev = devices.rows.find(function (r) { return String(r.asset_no) === asset; });
    if (!dev) return ng_('E-15', '資産番号「' + asset + '」の端末は登録されていません。');
    if (dev.status === 'REPAIR') return ng_('E-16', 'この端末は修理中のため、貸出できません。');
    if (dev.status === 'DISPOSED') return ng_('E-17', 'この端末は廃棄済みのため、貸出できません。');
    if (dev.status !== 'AVAILABLE') return ng_('E-18', 'この端末は現在貸出中のため、貸出できません。');

    // status が AVAILABLE でも、lendings 側に未返却の記録が残っていたら貸さない（2 テーブルの食い違い）
    const devOpen = lendings.rows.find(function (r) {
      return String(r.device_id) === String(dev.id) && isBlank_(r.returned_at);
    });
    if (devOpen) {
      return ng_('E-19', 'この端末の貸出記録に不整合があるため、貸出できません。情報システム部へご連絡ください。');
    }

    // ===== ⑤ 書き込み（B-7：status を先に LENT → lendings に追加。失敗したら元に戻す） =====
    const statusCell = devSheet.getRange(dev._row, devices.col.status + 1);
    try {
      statusCell.setValue('LENT');
      SpreadsheetApp.flush();
    } catch (e) {
      return ng_('E-20', failMessage_());
    }

    try {
      if (hook.failAt === 'append') throw new Error('テスト：lendings への追加で失敗');
      const newId = lendings.rows.reduce(function (max, r) { return Math.max(max, Number(r.id) || 0); }, 0) + 1;
      lendSheet.appendRow([newId, dev.id, Number(uidText), new Date(), toDateObj_(due), '', purposeText]);
      SpreadsheetApp.flush();
    } catch (e) {
      // 戻し処理：status を AVAILABLE に戻す。戻しにも失敗したら LENT のまま残る＝「貸せない側」で止まる
      try {
        statusCell.setValue('AVAILABLE');
        SpreadsheetApp.flush();
      } catch (e2) {
        console.error('戻し処理に失敗。' + asset + ' が LENT のまま残っています: ' + e2);
      }
      return ng_('E-20', failMessage_());
    }

    return { ok: true, code: 'OK', message: asset + ' を貸し出しました。返却予定日は ' + slash_(due) + ' です。' };
  } finally {
    lock.releaseLock();
  }
}

// ===================== 補助関数 =====================

function ng_(code, message) {
  return { ok: false, code: code, message: message };
}

function failMessage_() {
  return '貸出処理に失敗しました。もう一度お試しください。（何度も失敗する場合は情報システム部へご連絡ください）';
}

/** シートを読み、見出しをキーにしたオブジェクトの配列にする。_row はシート上の行番号 */
function readTable_(sheet) {
  const values = sheet.getDataRange().getValues();
  const header = values[0].map(String);
  const col = {};
  header.forEach(function (h, i) { col[h] = i; });
  const rows = values.slice(1)
    .map(function (v, i) {
      const o = { _row: i + 2 };
      header.forEach(function (h, j) { o[h] = v[j]; });
      return o;
    })
    .filter(function (o) { return String(o[header[0]]) !== ''; });
  return { col: col, rows: rows };
}

function isBlank_(v) {
  return v === '' || v === null || v === undefined;
}

/**
 * 返却予定日を 'yyyy-MM-dd' にする。実在しない日付・形式違いは null。
 * JavaScript の Date は 2026/02/30 を 3/2 に勝手に繰り上げるので、年月日を自分で確かめる（洗い出し No.2）
 */
function parseDate_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return isNaN(v.getTime()) ? null : formatDate_(v);
  }
  const m = String(v).trim().match(/^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})$/);
  if (!m) return null;
  const y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
  if (mo < 1 || mo > 12 || d < 1) return null;
  const daysInMonth = new Date(Date.UTC(y, mo, 0)).getUTCDate();
  if (d > daysInMonth) return null;
  return y + '-' + pad2_(mo) + '-' + pad2_(d);
}

function formatDate_(date) {
  return Utilities.formatDate(new Date(date), TZ, 'yyyy-MM-dd');
}

function addDays_(ymd, days) {
  const p = ymd.split('-').map(Number);
  const dt = new Date(Date.UTC(p[0], p[1] - 1, p[2] + days));
  return dt.getUTCFullYear() + '-' + pad2_(dt.getUTCMonth() + 1) + '-' + pad2_(dt.getUTCDate());
}

/** 'yyyy-MM-dd' を、シートに書き込む Date（日本時間の 0:00）にする */
function toDateObj_(ymd) {
  return new Date(ymd + 'T00:00:00+09:00');
}

function slash_(ymd) {
  return ymd.replace(/-/g, '/');
}

function pad2_(n) {
  return (n < 10 ? '0' : '') + n;
}
