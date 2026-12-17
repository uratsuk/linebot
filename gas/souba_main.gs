/**
 * 催事用 貴金属相場表(自動計算)に紐づくスクリプト
 * 毎朝10時台に マテリアルPRO(https://www.nihonmaterial.co.jp/)の「買取価格一覧」から価格を拾い、設定シートに入れる。
 * - (IG)の付いた行(K24(IG)・Pt1000(IG)・Sv1000(IG))は使わない
 * - 相場表の金(A3) = K24 + 上乗せ、プラチナ(D3) = Pt1000 + 上乗せ、銀(G3) = Sv1000 + 上乗せ
 *   上乗せは設定シートの E5 / E6 / E7(初期 0円)
 * - マテリアルPROに載っている品位はその価格をそのまま使う(設定シートG列に入れ、買取単価 = G列)
 *   K24・K22・K21.6・K20・K18・K14・K10・K9・Pt950・Pt900・Pt850・SV925
 *   載っていない品位:K18WG = K18、K14WG = K14、Pm/Pt = Pt850 と同額。K23・K8 は 24分率(K ÷ 24)、
 *   SV950・SV900・SV は Sv1000 × 千分率 × 掛け率
 * - 10:01に取りに行き、まだ当日分が出ていなければ5分おきに12時まで取り直す
 *   (毎朝7時台のトリガーが、その日の10:01に一回きりのトリガーを仕掛ける。
 *    仕掛けが遅れて10:01を過ぎていたらその場で取得する。13時台にも、まだ取れていなければもう一度取りに行く)
 * - 取れたら LINEボットの友だち全員に、金・プラチナ・銀・金貨ごとの箇条書きで全品位の価格を送る(1日1回)
 *   LINEのトークンはスクリプトプロパティ LINE_TOKEN(メニューから登録。コードには書かない)
 * - 取れたら 相場表のPDFを MAIL_TO にメールで送る(1日1回)
 * - 日付が変わって最初の取得のときだけ、それまでの「本日」を「前回」に移す
 * - 取得結果は「取得履歴」シートに毎回1行残す
 * - 国内金貨の買取金額は百の位を切り上げて千円単位で表示する(636,300 → 637,000)
 */
const SOUBA = {
  URL: 'https://www.nihonmaterial.co.jp/',
  SOURCE: 'マテリアルPRO',
  SHEET: '設定',
  PRINT_SHEET: '相場表',
  TZ: 'Asia/Tokyo',
  // 設定シートの行:B=本日(=取得元の価格+上乗せ) C=前回 D=取得元の価格 E=上乗せ
  ROWS: { K24: 5, PT1000: 6, SV1000: 7 },
  CELL_DATE: 'B9',
  CELL_STATUS: 'D9',
  LOG_SHEET: '取得履歴',
  RUN_AT: '10:01',        // 毎朝この時刻に取得してLINEとメールで送る
  SCHEDULE_HOUR: 7,       // この時間帯に、その日の RUN_AT のトリガーを仕掛ける(GASの毎日トリガーは1時間の中のどこかで動くので早めに)
  LATE_CHECK_HOUR: 13,    // この時間帯に、まだ当日分が取れていなければもう一度取りに行く(12時・13時更新の日のため)
  TRIGGER_VERSION: 'T2',  // トリガーの組み方を変えたら上げる(次に動いたときにかけ直す)
  RETRY_MIN: 5,
  RETRY_UNTIL_HOUR: 12,
  // LINEの文面:設定シートの見出し(A列の「■ …」)ごとに、その下の品目(A列)と買取単価(E列)を並べる
  LINE_SECTIONS: [
    { head: '金スクラップ', title: '金', row: 5 },
    { head: 'プラチナスクラップ', title: 'プラチナ', row: 6 },
    { head: '銀スクラップ', title: '銀', row: 7 },
    { head: '国内金貨', title: '国内金貨' },
  ],
  MAIL_TO: 'info.bugyo@gmail.com',
  LAYOUT_VERSION: 'N1',
  // 取得元の価格をそのまま使う品位:src = マテリアルPROの品名、name = 設定シートA列の品目名
  // G列に価格を入れ、E列(買取単価)= G列。row は目安で、実際は品目名で行を探す
  DIRECT: [
    { src: 'K24', name: 'K24' }, { src: 'K22', name: 'K22' }, { src: 'K21.6', name: 'K21.6' },
    { src: 'K20', name: 'K20' }, { src: 'K18', name: 'K18' }, { src: 'K14', name: 'K14' },
    { src: 'K10', name: 'K10' }, { src: 'K9', name: 'K9' },
    { src: 'K18', name: 'K18WG' }, { src: 'K14', name: 'K14WG' },
    { src: 'Pt950', name: 'Pt950' }, { src: 'Pt900', name: 'Pt900' }, { src: 'Pt850', name: 'Pt850' },
    { src: 'Pt850', name: 'Pm/Pt' },
    { src: 'Sv925', name: 'SV925' },
  ],
  BASE: { K24: 'K24', PT1000: 'Pt1000', SV1000: 'Sv1000' },  // 設定シート B5〜B7 の元になる品名
  DIRECT_VERSION: 'M1',  // 品位を変えたら上げる(次の取得で対象行を書き直す)
};

function onOpen() {
  SpreadsheetApp.getUi().createMenu('相場の自動取得')
    .addItem('今すぐ相場を取得', 'updateGoldPrice')
    .addItem('取得してPDFをメールで送る', 'updateAndMailPdf')
    .addItem('PDFだけメールで送る', 'mailPdf')
    .addSeparator()
    .addItem('LINEのトークンを登録', 'setLineToken')
    .addItem('LINEに今の相場表を送る(テスト)', 'sendLineNow')
    .addSeparator()
    .addItem('毎朝10:01の自動取得とLINE・メール送信をオンにする', 'setupTrigger')
    .addItem('自動取得をオフにする', 'removeTrigger')
    .addToUi();
}

/** 毎朝7時台に scheduleToday を動かし、その日の10:01に runDaily を一回きりで仕掛ける */
function setupTrigger() {
  removeTrigger();
  ScriptApp.newTrigger('scheduleToday').timeBased().everyDays(1).atHour(SOUBA.SCHEDULE_HOUR)
    .inTimezone(SOUBA.TZ).create();
  ScriptApp.newTrigger('lateCheck').timeBased().everyDays(1).atHour(SOUBA.LATE_CHECK_HOUR)
    .inTimezone(SOUBA.TZ).create();
  scheduleRunAt_();
  PropertiesService.getDocumentProperties().setProperty('triggerVersion', SOUBA.TRIGGER_VERSION);
  notify_('毎朝' + SOUBA.RUN_AT + 'に' + SOUBA.SOURCE + 'の価格を取得して、LINEと ' + SOUBA.MAIL_TO + ' に送ります。');
}

function removeTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => ['updateGoldPrice', 'retryUpdate', 'scheduleToday', 'runDaily', 'lateCheck']
      .indexOf(t.getHandlerFunction()) >= 0)
    .forEach(t => ScriptApp.deleteTrigger(t));
}

/** 毎朝7時台:今日の10:01を仕掛ける。すでに10:01を過ぎていて、まだ取れていなければその場で取得する */
function scheduleToday() {
  convertOldTrigger_();
  if (!scheduleRunAt_() && !updatedToday_()) autoRun_();
}

/** 今日の RUN_AT(10:01)が先なら一回きりのトリガーを仕掛けて true、過ぎていたら false */
function scheduleRunAt_() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'runDaily')
    .forEach(t => ScriptApp.deleteTrigger(t));
  const today = Utilities.formatDate(new Date(), SOUBA.TZ, 'yyyy-MM-dd');
  const at = Utilities.parseDate(today + ' ' + SOUBA.RUN_AT, SOUBA.TZ, 'yyyy-MM-dd HH:mm');
  if (at.getTime() <= Date.now()) return false;
  ScriptApp.newTrigger('runDaily').timeBased().at(at).create();
  return true;
}

/** 10:01 の本番:取得して、取れたらLINEとメールで送る */
function runDaily() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'runDaily')
    .forEach(t => ScriptApp.deleteTrigger(t));
  autoRun_();
}

/** 13時台の念押し:まだ当日分が入っていなければもう一度取りに行く */
function lateCheck() {
  if (!updatedToday_()) autoRun_();
}

/** 設定シートの日付(B9)が今日なら、当日分はもう入っている */
function updatedToday_() {
  const v = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SOUBA.SHEET).getRange(SOUBA.CELL_DATE).getValue();
  const today = Utilities.formatDate(new Date(), SOUBA.TZ, 'yyyy-MM-dd');
  return v instanceof Date && Utilities.formatDate(v, SOUBA.TZ, 'yyyy-MM-dd') === today;
}

function autoRun_() {
  const status = update_();
  if (status === 'updated') {
    sendLineDaily_();
    mailPdfDaily_();
  } else if (status === 'gaveup') sendLineFailure_();
}

/**
 * 古い組み方のトリガーが残っていたら、今の組み方にかけ直す
 * (以前の「10時半に updateGoldPrice」や「9時台に10:01を仕掛ける」= 9時台の仕掛けが10時過ぎにずれて動かない日があった)
 */
function convertOldTrigger_() {
  const handlers = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  const old = handlers.indexOf('updateGoldPrice') >= 0 ||
    (handlers.indexOf('scheduleToday') >= 0 &&
      PropertiesService.getDocumentProperties().getProperty('triggerVersion') !== SOUBA.TRIGGER_VERSION);
  if (old) setupTrigger();
}

function updateAndMailPdf() {
  updateGoldPrice();
  mailPdf();
}

/** 当日分がまだ出ていなかったときの取り直し(一回きりのトリガーから呼ばれる) */
function retryUpdate() {
  clearRetry_();
  autoRun_();
}

function clearRetry_() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'retryUpdate')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function scheduleRetry_() {
  const hour = Number(Utilities.formatDate(new Date(Date.now() + SOUBA.RETRY_MIN * 60 * 1000), SOUBA.TZ, 'H'));
  if (hour >= SOUBA.RETRY_UNTIL_HOUR) return false;
  clearRetry_();
  ScriptApp.newTrigger('retryUpdate').timeBased().after(SOUBA.RETRY_MIN * 60 * 1000).create();
  return true;
}

/**
 * 田中 → N への切り替え(1回だけ)
 * - 「田中の価格」列を「Nの価格」に、上乗せを 0円に
 * - 金スクラップの掛け率を 100%(= 24分率そのまま)、Pt1000・SV1000 の掛け率を 100% に
 * - シートのタイムゾーンを日本時間に(取得履歴の時刻・日付がずれていたため)
 * - 自動取得がオンなら 10時半ごろに動くようにかけ直す
 */
function migrateToN_(ss, st) {
  const props = PropertiesService.getDocumentProperties();
  if (props.getProperty('layout') === SOUBA.LAYOUT_VERSION) return;
  const notes = [];

  if (ss.getSpreadsheetTimeZone() !== SOUBA.TZ) {
    ss.setSpreadsheetTimeZone(SOUBA.TZ);
    notes.push('タイムゾーンを日本時間に');
  }
  st.getRange('D4:E4').setValues([['Nの価格', '上乗せ']]).setFontWeight('bold').setBackground('#d9d9d9');
  st.getRange('F4').setValue('本日 = Nの業者様向け価格(K24・PT1000・SV1000。毎朝自動で入る) + 上乗せ')
    .setFontSize(9).setFontColor('#595959');
  Object.keys(SOUBA.ROWS).forEach(k => {
    const r = SOUBA.ROWS[k];
    st.getRange('E' + r).setValue(0).setNumberFormat('#,##0').setBackground('#fff2cc');
    st.getRange('B' + r).setFormula('=D' + r + '+E' + r).setBackground('#f2f2f2');
    st.getRange('D' + r).setNumberFormat('#,##0').setBackground('#f2f2f2');
    st.getRange('D' + r + ':E' + r).setBorder(true, true, true, true, true, true);
  });
  st.getRange('A7').setValue('銀');

  // 掛け率を100%にする行(品目名を確かめてから書く。行がずれていたら触らない)
  const setRate = (from, to, labels) => {
    const names = st.getRange('A' + from + ':A' + to).getValues().map(r => String(r[0]).trim());
    if (labels.some((l, i) => names[i] !== l)) {
      notes.push('A' + from + ':A' + to + ' の品目名が想定と違うため掛け率は変更せず');
      return;
    }
    st.getRange('D' + from + ':D' + to).setValues(labels.map(() => [1]));
  };
  setRate(13, 24, ['K24', 'K23', 'K22', 'K21.6', 'K20', 'K18', 'K14', 'K10', 'K9', 'K8', 'K18WG', 'K14WG']);
  setRate(28, 28, ['Pt1000']);
  setRate(36, 36, ['SV1000']);
  st.getRange('F11').setValue('品位 = K ÷ 24。買取単価 = 金相場(N K24) × 品位 × 掛け率(円未満切り捨て)');

  const hadTrigger = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'updateGoldPrice');
  if (hadTrigger) {
    setupTrigger();
    notes.push('自動取得を10時半ごろにかけ直し');
  }
  props.setProperty('layout', SOUBA.LAYOUT_VERSION);
  log_(ss, '切替', '', {}, '取得先を田中→Nに変更。' + notes.join('/'));
}

/**
 * DIRECT の品位を「取得元と同じ価格」にする(1回だけ。値が取れたあとに呼ぶ)
 * G列に価格を入れ、買取単価(E列)を =G の式に置き換える。品目名が見つからない品位は触らない
 */
function useDirect_(ss, st, result) {
  const props = PropertiesService.getDocumentProperties();
  if (props.getProperty('direct') === SOUBA.DIRECT_VERSION) return;
  const label = SOUBA.SOURCE + 'の価格';
  st.getRange('D4').setValue(label);
  st.getRange('F4').setValue('本日 = ' + SOUBA.SOURCE + 'の価格(K24・Pt1000・Sv1000。(IG)は使わない。毎朝自動で入る) + 上乗せ');
  [12, 27, 35].forEach(r => st.getRange('G' + r).setValue(label).setFontWeight('bold').setBackground('#d9d9d9')
    .setBorder(true, true, true, true, false, false));
  const names = st.getRange('A1:A60').getValues().map(r => String(r[0]).trim());
  const skipped = [];
  SOUBA.DIRECT.forEach(g => {
    const i = names.indexOf(g.name);
    if (i < 0) { skipped.push(g.name); return; }
    const r = i + 1;
    st.getRange('G' + r).setValue(result.grades[g.src]).setNumberFormat('#,##0').setBackground('#f2f2f2')
      .setBorder(true, true, true, true, false, false);
    st.getRange('E' + r).setFormula('=G' + r).setBackground('#f2f2f2');
    st.getRange('D' + r).setBackground('#d9d9d9').setFontColor('#999999');
    st.getRange('F' + r).setValue(SOUBA.SOURCE + 'の「' + g.src + '」をそのまま使用(掛け率は使わない)')
      .setFontSize(9).setFontColor('#595959');
  });
  props.setProperty('direct', SOUBA.DIRECT_VERSION);
  log_(ss, '切替', '', {}, '取得元を' + SOUBA.SOURCE + 'に変更。' + SOUBA.DIRECT.map(g => g.name).join('・') +
    ' を' + SOUBA.SOURCE + 'の価格に' + (skipped.length ? '(品目名が見つからず変更せず:' + skipped.join('・') + ')' : ''));
}

/** DIRECT の品位について、設定シートの何行目かを返す({品目名: 行}) */
function directRows_(st) {
  const names = st.getRange('A1:A60').getValues().map(r => String(r[0]).trim());
  const out = {};
  SOUBA.DIRECT.forEach(g => { const i = names.indexOf(g.name); if (i >= 0) out[g.name] = i + 1; });
  return out;
}

/** 国内金貨(設定シート E54:E57)の式を、百の位で切り上げる形に包む(1回だけ。品目名が金貨の行だけ) */
function roundUpCoins_(ss, st) {
  const props = PropertiesService.getDocumentProperties();
  if (props.getProperty('coinRoundUp') === '1') return;
  const done = [];
  for (let r = 54; r <= 57; r++) {
    const name = String(st.getRange('A' + r).getValue());
    const f = st.getRange('E' + r).getFormula();
    if (name.indexOf('金貨') < 0 || !f || /^=ROUNDUP\(/i.test(f)) continue;
    st.getRange('E' + r).setFormula('=ROUNDUP(' + f.slice(1) + ',-3)');
    done.push(name);
  }
  st.getRange('F52').setValue('買取金額 = 金相場 × 品位 × 掛け率 × 重量 を百の位で切り上げ(千円単位)');
  props.setProperty('coinRoundUp', '1');
  log_(ss, '切替', '', {}, '金貨の買取金額を百の位で切り上げに:' + (done.join('・') || '対象なし'));
}

/** メニューの「今すぐ取得」(LINEにもメールにも送らない) */
function updateGoldPrice() {
  update_();
}

/**
 * 取得して設定シートに入れる。戻り値:
 * 'updated' = 当日分を入れた / 'retry' = 取れなかったので取り直しを仕掛けた / 'gaveup' = 12時を過ぎても取れなかった
 */
function update_() {
  convertOldTrigger_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const st = ss.getSheetByName(SOUBA.SHEET);
  const tz = SOUBA.TZ;
  migrateToN_(ss, st);
  roundUpCoins_(ss, st);
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  let result;
  try {
    result = fetchSouba_();
  } catch (e) {
    const retry = scheduleRetry_();
    st.getRange(SOUBA.CELL_STATUS).setValue('取得できず(' + fmtNow_(tz) + ')前の値のまま' + (retry ? '・' + SOUBA.RETRY_MIN + '分後に再取得' : ''));
    log_(ss, '失敗', '', {}, String(e.message || e));
    notify_('取得できませんでした:' + (e.message || e));
    return retry ? 'retry' : 'gaveup';
  }
  const published = result.date + ' ' + result.time;
  useDirect_(ss, st, result);

  if (result.date !== today) {
    const retry = scheduleRetry_();
    st.getRange(SOUBA.CELL_STATUS).setValue('本日の更新まだ(最新は ' + published + ')前の値のまま' + (retry ? '・' + SOUBA.RETRY_MIN + '分後に再取得' : ''));
    log_(ss, '更新まだ', published, result, '当日分がまだ出ていないため更新せず');
    notify_(SOUBA.SOURCE + 'の本日分がまだ出ていません(最新 ' + published + ')。');
    return retry ? 'retry' : 'gaveup';
  }

  clearRetry_();
  const dateCell = st.getRange(SOUBA.CELL_DATE);
  const lastDate = dateCell.getValue() instanceof Date ? Utilities.formatDate(dateCell.getValue(), tz, 'yyyy-MM-dd') : '';
  Object.keys(SOUBA.ROWS).forEach(k => {
    const r = SOUBA.ROWS[k];
    // 日付が変わって最初の取得:それまでの本日を前回へ
    if (lastDate !== today) st.getRange('C' + r).setValue(st.getRange('B' + r).getValue());
    st.getRange('D' + r).setValue(result[k]);
  });
  const rows = directRows_(st);
  SOUBA.DIRECT.forEach(g => {
    const r = rows[g.name];
    if (r && st.getRange('E' + r).getFormula() === '=G' + r) st.getRange('G' + r).setValue(result.grades[g.src]);
  });
  dateCell.setValue(Utilities.parseDate(today, tz, 'yyyy-MM-dd')).setNumberFormat('yyyy/MM/dd');
  st.getRange(SOUBA.CELL_STATUS).setValue(SOUBA.SOURCE + ' ' + result.time + '更新分を取得(' + fmtNow_(tz) + ')');
  log_(ss, '更新', published, result, '');
  SpreadsheetApp.flush();
  notify_('K24 ' + result.K24.toLocaleString() + '円 / PT1000 ' + result.PT1000.toLocaleString() + '円 / SV1000 ' +
    result.SV1000.toLocaleString() + '円(' + SOUBA.SOURCE + ' ' + result.time + '更新)を入れました。');
  return 'updated';
}

/**
 * マテリアルPROのトップページ「買取価格一覧」から、品名 → 価格 と更新日時を読む
 * (IG)の行は使わない。コメントアウトされた行(K18WG など)も読まない
 */
function fetchSouba_() {
  const res = UrlFetchApp.fetch(SOUBA.URL, { muteHttpExceptions: true, followRedirects: true });
  if (res.getResponseCode() !== 200) throw new Error('ページが開けません(HTTP ' + res.getResponseCode() + ')');
  const html = res.getContentText('UTF-8');
  const at = html.indexOf('買取価格一覧');
  if (at < 0) throw new Error('「買取価格一覧」が見つかりません(ページの作りが変わった可能性)');
  const body = html.slice(at).replace(/<!--[\s\S]*?-->/g, '');

  const grades = {};
  const re = /<td class="scrap_name">([\s\S]*?)<\/td>\s*<td[^>]*>\s*<span class="scrap_price">([\d,]+)<\/span>/g;
  let m;
  while ((m = re.exec(body))) {
    const name = m[1].replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
    if (/\(IG\)/i.test(name) || name in grades) continue;  // (IG)は使わない。同じ品名は最初の1つだけ
    grades[name] = Number(m[2].replace(/,/g, ''));
  }
  const need = {};
  SOUBA.DIRECT.forEach(g => { need[g.src] = true; });
  Object.keys(SOUBA.BASE).forEach(k => { need[SOUBA.BASE[k]] = true; });
  Object.keys(need).forEach(name => {
    const v = grades[name];
    if (v === undefined) throw new Error(name + 'の行が見つかりません(ページの作りが変わった可能性)');
    const [lo, hi] = /^Sv/i.test(name) ? [10, 5000] : [1000, 100000];
    if (!(v > lo && v < hi)) throw new Error(name + 'の値がおかしい:' + v);
  });

  const out = { grades: grades };
  Object.keys(SOUBA.BASE).forEach(k => { out[k] = grades[SOUBA.BASE[k]]; });
  const d = body.match(/(\d{4})年(\d{1,2})月(\d{1,2})日\s*(\d{1,2})時(?:(\d{1,2})分)?\s*更新/);
  if (!d) throw new Error('更新日時が見つかりません');
  out.date = d[1] + '-' + ('0' + d[2]).slice(-2) + '-' + ('0' + d[3]).slice(-2);
  out.time = Number(d[4]) + ':' + ('0' + (d[5] || '0')).slice(-2);
  return out;
}

/** 相場表シートをA4縦1枚のPDFにする */
function exportPdf_(ss) {
  const sh = ss.getSheetByName(SOUBA.PRINT_SHEET);
  SpreadsheetApp.flush();
  const params = {
    format: 'pdf', gid: sh.getSheetId(), size: 'A4', portrait: 'true', fitw: 'true',
    gridlines: 'false', printtitle: 'false', sheetnames: 'false', pagenum: 'UNDEFINED', fzr: 'false',
    top_margin: '0.4', bottom_margin: '0.4', left_margin: '0.4', right_margin: '0.4',
    horizontal_alignment: 'CENTER', vertical_alignment: 'TOP',
  };
  const qs = Object.keys(params).map(k => k + '=' + encodeURIComponent(params[k])).join('&');
  const res = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?' + qs, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) throw new Error('PDF作成に失敗 HTTP ' + res.getResponseCode());
  const day = Utilities.formatDate(new Date(), SOUBA.TZ, 'yyyyMMdd');
  return res.getBlob().setName('貴金属相場表_' + day + '.pdf');
}

/** 相場表シートをA4縦1枚のPDFにしてメールで送る */
function mailPdf() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = SOUBA.TZ;
  let pdf;
  try {
    pdf = exportPdf_(ss);
  } catch (e) {
    notify_('PDFを作れませんでした:' + e.message);
    throw e;
  }
  MailApp.sendEmail({
    to: SOUBA.MAIL_TO,
    subject: '貴金属相場表 ' + Utilities.formatDate(new Date(), tz, 'yyyy/MM/dd'),
    body: '本日の貴金属相場表(A4)を添付します。\n' + ss.getSheetByName(SOUBA.SHEET).getRange(SOUBA.CELL_STATUS).getValue() +
      '\n\nシート:' + ss.getUrl(),
    attachments: [pdf],
  });
  notify_('PDFを ' + SOUBA.MAIL_TO + ' に送りました。');
}

/** 毎朝の自動送信用のPDFメール(当日すでに送っていたら送らない) */
function mailPdfDaily_() {
  const props = PropertiesService.getDocumentProperties();
  const today = Utilities.formatDate(new Date(), SOUBA.TZ, 'yyyy-MM-dd');
  if (props.getProperty('mailSentDate') === today) return;
  try {
    mailPdf();
    props.setProperty('mailSentDate', today);
    log_(SpreadsheetApp.getActiveSpreadsheet(), 'メール送信', '', {}, SOUBA.MAIL_TO + ' に送信');
  } catch (e) {
    log_(SpreadsheetApp.getActiveSpreadsheet(), 'メール失敗', '', {}, String(e.message || e));
  }
}

// ══════════════ LINE ══════════════

/** メニュー:LINEのチャネルアクセストークン(長期)を登録する。値はスクリプトプロパティに入れ、画面にもログにも出さない */
function setLineToken() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('LINEのトークンを登録',
    'LINE Developers の Messaging API 設定にある「チャネルアクセストークン(長期)」を貼り付けてください。', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const token = res.getResponseText().trim();
  if (!token) return;
  const info = UrlFetchApp.fetch('https://api.line.me/v2/bot/info', {
    headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true,
  });
  if (info.getResponseCode() !== 200) {
    ui.alert('このトークンではLINEにつながりませんでした(HTTP ' + info.getResponseCode() + ')。登録していません。');
    return;
  }
  PropertiesService.getScriptProperties().setProperty('LINE_TOKEN', token);
  ui.alert('登録しました。ボット名:' + (JSON.parse(info.getContentText()).displayName || '(不明)'));
}

/** メニュー:今のシートの内容でLINEに送る(テスト。1日1回の制限は無視する) */
function sendLineNow() {
  notify_(sendLine_());
}

/** 毎朝の送信(当日すでに送っていたら送らない) */
function sendLineDaily_() {
  const props = PropertiesService.getDocumentProperties();
  const today = Utilities.formatDate(new Date(), SOUBA.TZ, 'yyyy-MM-dd');
  if (props.getProperty('lineSentDate') === today) return;
  const r = sendLine_();
  if (r.indexOf('送りました') >= 0) props.setProperty('lineSentDate', today);
}

/** 12時を過ぎても取れなかった日に1回だけ知らせる */
function sendLineFailure_() {
  const props = PropertiesService.getDocumentProperties();
  const today = Utilities.formatDate(new Date(), SOUBA.TZ, 'yyyy-MM-dd');
  if (props.getProperty('lineFailDate') === today || props.getProperty('lineSentDate') === today) return;
  const st = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SOUBA.SHEET);
  const status = String(st.getRange(SOUBA.CELL_STATUS).getValue());
  const head = status.indexOf('本日の更新まだ') === 0
    ? '【相場表】' + SOUBA.SOURCE + 'は本日の相場を更新していません(休日など)。'
    : '【相場表】本日の' + SOUBA.SOURCE + 'の価格を取得できませんでした。';
  const code = pushLine_([{ type: 'text', text: head + '\n' + status + '\n相場表は前回の価格のままです。' }]);
  if (code === 200) props.setProperty('lineFailDate', today);
}

/** 価格の一覧を、ボットの友だち全員に送る。結果を文字で返す */
function sendLine_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!PropertiesService.getScriptProperties().getProperty('LINE_TOKEN')) {
    log_(ss, 'LINE未送信', '', {}, 'LINEのトークンが未登録');
    return 'LINEのトークンが未登録のため送っていません。';
  }
  const code = pushLine_([{ type: 'text', text: lineText_(ss) }]);
  const msg = code === 200 ? 'LINEに送りました' : 'LINEに送れませんでした(HTTP ' + code + ')';
  log_(ss, code === 200 ? 'LINE送信' : 'LINE失敗', '', {}, msg);
  return msg;
}

/** ボットの友だち全員に送る(broadcast)。HTTPステータスを返す */
function pushLine_(messages) {
  const token = PropertiesService.getScriptProperties().getProperty('LINE_TOKEN');
  if (!token) return 0;
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/broadcast', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token, 'X-Line-Retry-Key': Utilities.getUuid() },
    payload: JSON.stringify({ messages: messages }),
  });
  if (res.getResponseCode() !== 200) console.warn('LINE ' + res.getResponseCode() + ' ' + res.getContentText());
  return res.getResponseCode();
}

/** 設定シートから文面を作る(見出しごとに、品目と買取単価を箇条書き) */
function lineText_(ss) {
  const st = ss.getSheetByName(SOUBA.SHEET);
  const tz = SOUBA.TZ;
  const now = new Date();
  const wd = '月火水木金土日'.charAt(Number(Utilities.formatDate(now, tz, 'u')) - 1);
  const yen = v => Number(v).toLocaleString();
  const values = st.getRange('A1:E80').getValues();
  const diff = r => {
    const d = Number(values[r - 1][1]) - Number(values[r - 1][2]);
    return (d > 0 ? '+' : d < 0 ? '−' : '±') + yen(Math.abs(d));
  };
  const lines = ['【本日の買取相場】' + Utilities.formatDate(now, tz, 'M/d') + '(' + wd + ')'];
  SOUBA.LINE_SECTIONS.forEach(sec => {
    const h = values.findIndex(r => /^■/.test(String(r[0])) && String(r[0]).indexOf(sec.head) >= 0);
    if (h < 0) return;
    lines.push('');
    lines.push(sec.row
      ? '■' + sec.title + ' ' + yen(values[sec.row - 1][1]) + '円(前日比 ' + diff(sec.row) + ')'
      : '■' + sec.title);
    // 見出しの次の行は「品目」の見出し。その下から空行までが品目
    for (let i = h + 2; i < values.length && String(values[i][0]).trim() !== ''; i++) {
      const v = values[i][4];
      if (v === '' || isNaN(Number(v))) continue;
      lines.push('・' + String(values[i][0]).trim() + ' ' + yen(v) + '円');
    }
  });
  return lines.join('\n');
}

const LOG_HEAD = ['取得日時', '結果', '取得元の更新', 'K24(円/g)', 'Pt1000(円/g)', '銀(円/g)', 'メモ'];

function log_(ss, status, published, r, note) {
  let sh = ss.getSheetByName(SOUBA.LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(SOUBA.LOG_SHEET);
    sh.setFrozenRows(1);
  }
  if (sh.getRange('C1').getValue() !== LOG_HEAD[2]) sh.getRange(1, 1, 1, LOG_HEAD.length).setValues([LOG_HEAD]);
  sh.appendRow([new Date(), status, published ? SOUBA.SOURCE + ' ' + published : '', r.K24 || '', r.PT1000 || '',
    r.SV1000 || '', note]);
}

function fmtNow_(tz) {
  return Utilities.formatDate(new Date(), tz, 'M/d HH:mm');
}

/** メニューから手で動かしたときだけ画面に出す(時間トリガーでは何もしない) */
function notify_(msg) {
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast(msg, '相場の自動取得', 8);
  } catch (e) { /* トリガー実行時は表示先がない */ }
}
