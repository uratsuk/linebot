# 相場表スクリプトの修正(自動取得のあとにPDFメールも送る)

## 1. 送り先を変える
変更前:
```js
  MAIL_TO: 'uratsu.k@gmail.com',
```
変更後:
```js
  MAIL_TO: 'info.bugyo@gmail.com',
```

## 2. 自動取得で当日分が取れたら、PDFメールも送る
`function autoRun_()` を丸ごと次に置き換え、すぐ下に `mailPdfDaily_` を追加する。

```js
function autoRun_() {
  const status = update_();
  if (status === 'updated') {
    sendLineDaily_();
    mailPdfDaily_();
  } else if (status === 'gaveup') sendLineFailure_();
}

/** 毎朝のPDFメール(当日すでに送っていたら送らない) */
function mailPdfDaily_() {
  const props = PropertiesService.getDocumentProperties();
  const today = Utilities.formatDate(new Date(), SOUBA.TZ, 'yyyy-MM-dd');
  if (props.getProperty('mailSentDate') === today) return;
  try {
    mailPdf();
    props.setProperty('mailSentDate', today);
  } catch (e) {
    log_(SpreadsheetApp.getActiveSpreadsheet(), 'メール失敗', '', {}, String(e.message || e));
  }
}
```

## 3. 保存して、自動取得をオンにする
スプレッドシートを開き直し、メニュー「相場の自動取得」→「毎朝10:01の自動取得とLINE送信をオンにする」を1回押す。
