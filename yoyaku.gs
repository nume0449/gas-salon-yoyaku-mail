/**
 * 予約フォームの受付メールと前日リマインド（Googleフォーム + スプレッドシート）
 * 設定するのは CONFIG だけです。手順は記事の本文を見てください。
 */
var CONFIG = {
  SHOP_NAME: 'お店の名前',
  OWNER_EMAIL: 'owner@example.com',   // 予約が入ったら知らせる先
  SHOP_CONTACT: 'お電話 000-0000-0000', // お客様の変更・キャンセル連絡先
  SHEET_NAME: 'フォームの回答 1',
  REMIND_HOUR: 18,                    // 前日の何時ごろに送るか
  CLOSED_DATES: []                    // 臨時休業日。例: ['2026/12/31', '2027/1/1', '2027/1/2']
};

// フォームの質問名（スプレッドシート1行目）と合わせます
var COL = { NAME: 'お名前', EMAIL: 'メールアドレス', DATE: '希望日', TIME: '希望時刻', MENU: 'メニュー' };
// スクリプトが右端に足す列。「予約状態」はお店が「確定」と入力します
var ADD = { ACK: '受付メール', STATUS: '予約状態', REMIND: 'リマインド' };
var TZ = 'Asia/Tokyo';

function setup() {
  CONFIG.CLOSED_DATES.forEach(function (d) {
    if (!dayKey_(d)) throw new Error('休業日「' + d + '」は 2027/1/1 の形で書いてください');
  });
  var sheet = getSheet_();
  ensureColumns_(sheet);
  ScriptApp.getProjectTriggers().forEach(function (t) {
    var f = t.getHandlerFunction();
    if (f === 'onFormSubmit' || f === 'sendReminders') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('onFormSubmit').forSpreadsheet(SpreadsheetApp.getActive()).onFormSubmit().create();
  ScriptApp.newTrigger('sendReminders').timeBased().everyDays(1).atHour(CONFIG.REMIND_HOUR).inTimezone(TZ).create();
}

function getSheet_() {
  var sheet = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) throw new Error('シート「' + CONFIG.SHEET_NAME + '」がありません');
  return sheet;
}

function headers_(sheet) {
  return sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(function (v) { return String(v).trim(); });
}

function ensureColumns_(sheet) {
  var head = headers_(sheet);
  Object.keys(COL).forEach(function (k) {
    if (head.indexOf(COL[k]) < 0) throw new Error('列「' + COL[k] + '」がありません。フォームの質問名を確認してください');
  });
  Object.keys(ADD).forEach(function (k) {
    if (head.indexOf(ADD[k]) < 0) {
      sheet.getRange(1, head.length + 1).setValue(ADD[k]);
      head.push(ADD[k]);
    }
  });
  return head;
}

function validEmail_(s) { return /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(s); }

function dayKey_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  }
  var m = String(v).trim().match(/^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})$/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}

function timeText_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, TZ, 'HH:mm');
  return String(v).trim();
}

function row_(head, values) {
  var get = function (name) { return values[head.indexOf(name)]; };
  return {
    name: String(get(COL.NAME)).trim(),
    email: String(get(COL.EMAIL)).trim(),
    day: dayKey_(get(COL.DATE)),
    time: timeText_(get(COL.TIME)),
    menu: String(get(COL.MENU)).trim(),
    ack: String(get(ADD.ACK)),
    status: String(get(ADD.STATUS)).trim(),
    remind: String(get(ADD.REMIND))
  };
}

function detail_(r) {
  return '日付: ' + (r.day || '（未入力）') + '\n時刻: ' + r.time + '\nメニュー: ' + r.menu + '\n';
}

function send_(to, subject, body) {
  if (MailApp.getRemainingDailyQuota() < 1) return false;
  MailApp.sendEmail(to, subject, body, { name: CONFIG.SHOP_NAME });
  return true;
}

function onFormSubmit(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = getSheet_();
    if (e.range.getSheet().getName() !== CONFIG.SHEET_NAME) return;
    var head = ensureColumns_(sheet);
    var n = e.range.getRow();
    var r = row_(head, sheet.getRange(n, 1, 1, head.length).getValues()[0]);
    if (r.ack) return; // 二重送信の防止
    var mark = sheet.getRange(n, head.indexOf(ADD.ACK) + 1);
    var closed = r.day !== '' && CONFIG.CLOSED_DATES.map(dayKey_).indexOf(r.day) >= 0;
    var sentOk = false;
    if (!validEmail_(r.email)) {
      mark.setValue('未送信: メールアドレスを確認');
    } else {
      var result = '未送信: 送信失敗';
      try {
        var subject = closed ? 'ご希望の日はお休みです' : 'ご予約の希望を受け付けました';
        var lead = closed
          ? 'ご希望の日はお休みをいただいています。ご予約はまだ取れていません。\nお手数ですが、別の日でもう一度お申し込みください。'
          : 'ご予約の希望を受け付けました。まだ確定ではありません。\nお店からの確定の連絡をお待ちください。';
        sentOk = send_(r.email, '【' + CONFIG.SHOP_NAME + '】' + subject,
          r.name + ' 様\n\n' + lead + '\n\n' +
          detail_(r) + '\n変更・キャンセル: ' + CONFIG.SHOP_CONTACT + '\n' + CONFIG.SHOP_NAME);
        result = sentOk ? (closed ? '送信済（休業日の案内）' : '送信済') : '未送信: 1日の上限';
      } catch (err) {
        console.error('受付メールの送信に失敗: ' + n + '行目 ' + err.message);
      }
      mark.setValue(result);
    }
    send_(CONFIG.OWNER_EMAIL, '予約の希望が入りました',
      r.name + ' 様\n' + detail_(r) + (sentOk ? '' : '※お客様への受付メールは送れていません。別の方法で連絡してください。\n') +
      (closed ? '※休業日の希望です。確定しないでください。\n'
        : '\n確定する場合は、お客様へ連絡のうえ「' + ADD.STATUS + '」列に「確定」と入力してください。'));
  } finally {
    lock.releaseLock();
  }
}

/** 明日の日付で「確定」の予約にだけ送ります */
function sendReminders(now) {
  var base = Object.prototype.toString.call(now) === '[object Date]' ? now : new Date();
  var tomorrow = Utilities.formatDate(new Date(base.getTime() + 86400000), TZ, 'yyyy-MM-dd');
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = getSheet_();
    var head = ensureColumns_(sheet);
    if (sheet.getLastRow() < 2) return 0;
    var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, head.length).getValues();
    var sent = 0, failed = 0;
    rows.forEach(function (values, i) {
      var r = row_(head, values);
      if (r.status !== '確定' || r.day !== tomorrow || r.remind === '送信済') return;
      var mark = sheet.getRange(i + 2, head.indexOf(ADD.REMIND) + 1);
      if (!validEmail_(r.email)) { mark.setValue('未送信: メールアドレスを確認'); failed++; return; }
      var ok = false;
      try {
        ok = send_(r.email, '【' + CONFIG.SHOP_NAME + '】明日のご予約のお知らせ',
          r.name + ' 様\n\n明日のご予約をお知らせします。\n\n' + detail_(r) +
          '\n変更・キャンセル: ' + CONFIG.SHOP_CONTACT + '\n' + CONFIG.SHOP_NAME);
      } catch (err) {
        console.error('リマインド送信に失敗: ' + (i + 2) + '行目 ' + err.message);
      }
      mark.setValue(ok ? '送信済' : '未送信: 送信失敗');
      if (ok) sent++; else failed++;
    });
    if (failed) send_(CONFIG.OWNER_EMAIL, 'リマインドを送れなかった予約があります', failed + '件あります。スプレッドシートの「' + ADD.REMIND + '」列を確認してください。');
    return sent;
  } finally {
    lock.releaseLock();
  }
}
