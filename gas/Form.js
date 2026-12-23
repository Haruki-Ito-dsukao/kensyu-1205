/**
 * 貸出の入力画面（メニュー「PC貸出 → 貸し出す」）と、報告の実演用の操作。
 * チェックはすべて lendDevice で行う。画面側では判定しない（業務ルール B-9）。
 */

/** 入力画面を開く */
function showLendForm() {
  const t = HtmlService.createTemplateFromFile('LendForm');
  t.defaultDue = addDays_(formatDate_(new Date()), 7);
  SpreadsheetApp.getUi().showModelessDialog(t.evaluate().setWidth(400).setHeight(430), 'PCを借りる');
}

/** 入力画面の「確定」から呼ばれる */
function lendFromForm(form) {
  const r = lendDevice(form.assetNo, form.userId, form.dueDate, form.purpose);
  return { ok: r.ok, message: r.message };
}

/** 実演用：井上（1024）が PC-0002 を借りる途中で、わざと失敗させる。状態が元に戻ることを見せる */
function demoFailure() {
  const due = addDays_(formatDate_(new Date()), 7);
  const r = lendDevice('PC-0002', 1024, due, '実演', { failAt: 'append' });
  const ui = SpreadsheetApp.getUi();
  ui.alert('実演：途中で失敗させました', r.message, ui.ButtonSet.OK);
}
