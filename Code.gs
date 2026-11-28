/**
 * 副業1年目の収支・確定申告準備シート — GAS拡張
 * - サイドバーから収入・経費をかんたん入力
 * - 先月の収支レポートを自分宛てにメール送信（毎月1日の自動送信も可）
 */
const SHEET = { INCOME: '収入', EXPENSE: '経費', SETTINGS: '設定', LIST: 'リスト' };
const FIRST_ROW = 5; // 入力データの開始行

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('副業シート')
    .addItem('かんたん入力を開く', 'showSidebar')
    .addItem('先月のレポートをメールで送る', 'sendLastMonthReport')
    .addSeparator()
    .addItem('毎月1日に自動でレポートを送る', 'installMonthlyTrigger')
    .addItem('自動送信を止める', 'removeMonthlyTrigger')
    .addToUi();
}

/* ---------- かんたん入力 ---------- */

function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar').setTitle('かんたん入力');
  SpreadsheetApp.getUi().showSidebar(html);
}

/** サイドバーのプルダウン用に「リスト」シートの選択肢を返す */
function getOptions() {
  const values = SpreadsheetApp.getActive().getSheetByName(SHEET.LIST).getRange(5, 1, 20, 2).getValues();
  return {
    kubun: values.map(r => r[0]).filter(String),
    kamoku: values.map(r => r[1]).filter(String),
  };
}

/**
 * 1件追加する
 * @param {{type:'income'|'expense', date:string, partner:string, desc:string, category:string,
 *          amount:string, fee?:string, ratio?:string, receipt?:boolean, memo?:string}} e
 * @return {number} 書き込んだ行番号
 */
function addEntry(e) {
  const amount = Number(e.amount);
  if (!e.date || !(amount > 0)) throw new Error('日付と金額を入力してください。');
  const [y, m, d] = e.date.split('-').map(Number);
  const date = new Date(y, m - 1, d);

  const isIncome = e.type === 'income';
  const sh = SpreadsheetApp.getActive().getSheetByName(isIncome ? SHEET.INCOME : SHEET.EXPENSE);
  const row = nextEmptyRow_(sh);

  if (isIncome) {
    sh.getRange(row, 1, 1, 6).setValues([[date, e.partner || '', e.desc || '', e.category || '', amount, Number(e.fee) || 0]]);
    sh.getRange(row, 8).setValue(e.memo || '');
  } else {
    const ratio = e.ratio === '' || e.ratio == null ? '' : Number(e.ratio) / 100;
    sh.getRange(row, 1, 1, 6).setValues([[date, e.partner || '', e.desc || '', e.category || '', amount, ratio]]);
    sh.getRange(row, 8, 1, 2).setValues([[e.receipt ? '✓' : '', e.memo || '']]);
  }
  return row;
}

/** A列（日付）が空の最初の行を返す。G列の数式は残したまま使う */
function nextEmptyRow_(sh) {
  const n = sh.getMaxRows() - FIRST_ROW + 1;
  const dates = sh.getRange(FIRST_ROW, 1, n, 1).getValues();
  for (let i = 0; i < dates.length; i++) {
    if (dates[i][0] === '') return FIRST_ROW + i;
  }
  throw new Error('入力欄がいっぱいです。シートに行を追加してください。');
}

/* ---------- 月次レポート ---------- */

function sendLastMonthReport() {
  const now = new Date();
  const monthStart = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  const report = buildReport_(monthStart);
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), report.subject, report.body);
  try {
    SpreadsheetApp.getActive().toast('レポートを送信しました。', '副業シート');
  } catch (err) {
    // 時間主導トリガーから呼ばれた場合はUIがないので無視
  }
}

function buildReport_(monthStart) {
  const ss = SpreadsheetApp.getActive();
  const end = new Date(monthStart.getFullYear(), monthStart.getMonth() + 1, 1);
  const inMonth = r => r[0] instanceof Date && r[0] >= monthStart && r[0] < end;
  const rowsOf = name => {
    const sh = ss.getSheetByName(name);
    return sh.getRange(FIRST_ROW, 1, sh.getMaxRows() - FIRST_ROW + 1, 7).getValues().filter(inMonth);
  };
  const sum = (rows, col) => rows.reduce((t, r) => t + (Number(r[col]) || 0), 0);

  const income = rowsOf(SHEET.INCOME);
  const expense = rowsOf(SHEET.EXPENSE);
  const sales = sum(income, 4);
  const fee = sum(income, 5);
  const cost = sum(expense, 6); // G列 = 按分後の経費計上額
  const profit = sales - fee - cost;
  const target = Number(ss.getSheetByName(SHEET.SETTINGS).getRange('B5').getValue()) || 0;

  const byCat = {};
  expense.forEach(r => {
    const k = r[3] || '未分類';
    byCat[k] = (byCat[k] || 0) + (Number(r[6]) || 0);
  });
  const topCats = Object.entries(byCat).sort((a, b) => b[1] - a[1]).slice(0, 3);

  const yen = v => '¥' + Math.round(v).toLocaleString('ja-JP');
  const label = `${monthStart.getFullYear()}年${monthStart.getMonth() + 1}月`;
  const lines = [
    `${label}の副業レポート`,
    '',
    `売上　　：${yen(sales)}（${income.length}件）`,
    `手数料　：${yen(fee)}`,
    `経費　　：${yen(cost)}`,
    `利益　　：${yen(profit)}`,
    target > 0 ? `目標達成：${Math.round((profit / target) * 100)}%（目標 ${yen(target)}）` : '',
    '',
    topCats.length ? '経費の多い科目：' : '',
    ...topCats.map(([k, v]) => `・${k} ${yen(v)}`),
    '',
    `シートを開く：${ss.getUrl()}`,
  ].filter((l, i, arr) => l !== '' || arr[i - 1] !== '');

  return { subject: `【副業レポート】${label} 利益 ${yen(profit)}`, body: lines.join('\n') };
}

/* ---------- 自動送信の設定 ---------- */

function installMonthlyTrigger() {
  removeMonthlyTrigger();
  ScriptApp.newTrigger('sendLastMonthReport').timeBased().onMonthDay(1).atHour(8).create();
  SpreadsheetApp.getActive().toast('毎月1日の朝8時ごろにレポートを送ります。', '副業シート');
}

function removeMonthlyTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sendLastMonthReport')
    .forEach(t => ScriptApp.deleteTrigger(t));
}
