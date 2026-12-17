/**
 * 相場の自動取得を毎朝10:00に実行する
 *
 * 「催事用 貴金属相場表(自動計算)」の Apps Script に新しいファイルとして追加して使う。
 * いつもメニュー「相場の自動取得」から動かしている取得の関数を、
 * 平日の朝10:00に自動で実行する。今日の相場がまだ出ていなければ、
 * 5分おきに取り直す(11:30まで)。
 *
 * 使い方:
 *   1. 下の FETCH_FUNCTION を、いつもの取得の関数名に書き換えて保存する
 *      (onOpen の中の addItem('…', '関数名') の '関数名' の部分)
 *   2. 関数選択で setupAutoFetch を選んで「実行」し、権限を許可する
 * 止めるときは removeAutoFetch を実行する。
 */

const AUTO_FETCH = {
  FETCH_FUNCTION: 'ここに取得の関数名',
  settingsSheetName: '設定',
  dateCell: 'B9',          // 設定シートの「日付」(相場の取得日)
  hour: 10,
  minute: 0,
  retryMinutes: 5,
  giveUpHour: 11,
  giveUpMinute: 30,
};

const AUTO_FETCH_DAILY = 'autoFetchDaily';
const AUTO_FETCH_RUN = 'autoFetchRun';

/** 初回に1回だけ実行する。 */
function setupAutoFetch() {
  if (typeof globalThis[AUTO_FETCH.FETCH_FUNCTION] !== 'function') {
    throw new Error(`関数「${AUTO_FETCH.FETCH_FUNCTION}」が見つかりません。FETCH_FUNCTION を書き換えてください`);
  }
  removeAutoFetch();
  // 毎朝9時台に、その日の10:00ちょうどの実行を予約する
  ScriptApp.newTrigger(AUTO_FETCH_DAILY).timeBased().everyDays(1).atHour(9).create();
  autoFetchDaily();
}

/** 自動取得を止める。 */
function removeAutoFetch() {
  ScriptApp.getProjectTriggers()
    .filter(t => [AUTO_FETCH_DAILY, AUTO_FETCH_RUN].includes(t.getHandlerFunction()))
    .forEach(t => ScriptApp.deleteTrigger(t));
}

/** 平日なら、その日の10:00に1回きりのトリガーを作る。 */
function autoFetchDaily() {
  const now = new Date();
  if (!isWeekday_(now)) return;
  const at = todayAt_(AUTO_FETCH.hour, AUTO_FETCH.minute);
  if (at <= now) return;
  deleteRunTriggers_();
  ScriptApp.newTrigger(AUTO_FETCH_RUN).timeBased().at(at).create();
}

/** 取得を実行する。今日の相場が入らなければ少し待って取り直す。 */
function autoFetchRun() {
  deleteRunTriggers_();
  const today = fmt_(new Date(), 'yyyy/MM/dd');
  if (soubaDate_() === today) return; // もう今日の分は入っている

  try {
    globalThis[AUTO_FETCH.FETCH_FUNCTION]();
  } catch (e) {
    console.error(e);
  }
  SpreadsheetApp.flush();
  if (soubaDate_() === today) return;

  const giveUp = todayAt_(AUTO_FETCH.giveUpHour, AUTO_FETCH.giveUpMinute);
  if (new Date() < giveUp) {
    ScriptApp.newTrigger(AUTO_FETCH_RUN).timeBased()
      .after(AUTO_FETCH.retryMinutes * 60 * 1000).create();
  }
}

/** 設定シートの「日付」を yyyy/MM/dd で返す。 */
function soubaDate_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(AUTO_FETCH.settingsSheetName);
  if (!sheet) return '';
  const v = sheet.getRange(AUTO_FETCH.dateCell).getValue();
  if (v instanceof Date) return fmt_(v, 'yyyy/MM/dd');
  return String(v).trim().replace(/-/g, '/');
}

function deleteRunTriggers_() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === AUTO_FETCH_RUN)
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function isWeekday_(d) {
  return Number(fmt_(d, 'u')) <= 5; // 1=月 ... 7=日
}

function todayAt_(h, m) {
  const d = new Date();
  d.setHours(h, m, 0, 0);
  return d;
}

function fmt_(d, pattern) {
  return Utilities.formatDate(d, 'Asia/Tokyo', pattern);
}
