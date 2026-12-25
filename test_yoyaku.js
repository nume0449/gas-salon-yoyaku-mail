'use strict';
const fs = require('fs'), vm = require('vm'), assert = require('assert');
const src = fs.readFileSync(__dirname + '/yoyaku.gs', 'utf8');
const HEAD = ['タイムスタンプ', 'お名前', 'メールアドレス', '希望日', '希望時刻', 'メニュー', '受付メール', '予約状態', 'リマインド'];
function env(rows, opt = {}) {
  const data = [(opt.head || HEAD).slice(), ...rows.map(r => r.slice())];
  const mails = [], triggers = (opt.triggers || []).slice();
  const sheet = {
    getName: () => 'フォームの回答 1',
    getLastRow: () => data.length, getLastColumn: () => data[0].length,
    getRange: (r, c, nr = 1, nc = 1) => ({
      getValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => data[r - 1 + i][c - 1 + j] ?? '')),
      setValue: v => { data[r - 1][c - 1] = v; },
      getRow: () => r, getSheet: () => sheet, getValue: () => data[r - 1][c - 1] ?? '',
    }),
  };
  let quota = opt.quota ?? 100;
  const ctx = {
    console: { error: () => {} },
    SpreadsheetApp: { getActive: () => ({ getSheetByName: n => (n === 'フォームの回答 1' ? sheet : null) }) },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    MailApp: {
      getRemainingDailyQuota: () => quota,
      sendEmail: (to, subject, body) => { if (to === opt.failTo) throw new Error('send failed'); quota--; mails.push({ to, subject, body }); },
    },
    Utilities: { formatDate: (d, tz, f) => { const j = new Date(d.getTime() + 9 * 3600e3).toISOString(); return f === 'HH:mm' ? j.slice(11, 16) : j.slice(0, 10); } },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: t => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: name => {
        const b = { forSpreadsheet: () => b, onFormSubmit: () => b, timeBased: () => b, everyDays: () => b, atHour: () => b, inTimezone: () => b,
          create: () => triggers.push({ getHandlerFunction: () => name }) };
        return b;
      },
    },
  };
  vm.createContext(ctx);
  vm.runInContext(src, ctx);
  // vm 内の Date と型を合わせる
  const D = s => vm.runInContext(`new Date('${s}')`, ctx);
  return { ctx, data, mails, triggers, D, submit: n => ctx.onFormSubmit({ range: sheet.getRange(n, 1) }) };
}
const row = (o = {}) => ['', o.name ?? '架空 花子', o.email ?? 'hanako@example.com', o.day ?? '2026/12/20', o.time ?? '10:00', '整体60分', o.ack ?? '', o.status ?? '', o.remind ?? ''];
const NOW = '2026-12-19T18:00:00+09:00';
const tests = {
  '受付メールはお客様とお店に1通ずつ': () => { const e = env([row()]); e.submit(2); assert.deepStrictEqual(e.mails.map(m => m.to), ['hanako@example.com', 'owner@example.com']); assert.strictEqual(e.data[1][6], '送信済'); },
  '受付メールは確定ではないと書く': () => { const e = env([row()]); e.submit(2); assert.ok(e.mails[0].body.includes('まだ確定ではありません')); },
  '受付メールが送信エラーでもお店に知らせる': () => { const e = env([row({ email: 'ng@example.com' })], { failTo: 'ng@example.com' }); e.submit(2); assert.deepStrictEqual(e.mails.map(m => m.to), ['owner@example.com']); assert.strictEqual(e.data[1][6], '未送信: 送信失敗'); assert.ok(e.mails[0].body.includes('受付メールは送れていません')); },
  '同じ行は二度送らない': () => { const e = env([row()]); e.submit(2); e.submit(2); assert.strictEqual(e.mails.length, 2); },
  '不正なアドレスには送らずお店に知らせる': () => { const e = env([row({ email: 'a@b' })]); e.submit(2); assert.deepStrictEqual(e.mails.map(m => m.to), ['owner@example.com']); assert.ok(e.data[1][6].startsWith('未送信')); },
  '明日の確定予約にだけリマインド': () => { const e = env([row({ status: '確定' }), row({ status: '' }), row({ status: 'キャンセル' }), row({ status: '確定', day: '2026/12/21' })]); assert.strictEqual(e.ctx.sendReminders(e.D(NOW)), 1); assert.strictEqual(e.data[1][8], '送信済'); },
  'リマインドは二度送らない': () => { const e = env([row({ status: '確定' })]); e.ctx.sendReminders(e.D(NOW)); e.ctx.sendReminders(e.D(NOW)); assert.strictEqual(e.mails.length, 1); },
  '日付型の希望日でも送る（年またぎ）': () => { const e = env([row({ status: '確定' })]); e.data[1][3] = e.D('2027-01-01T00:00:00+09:00'); assert.strictEqual(e.ctx.sendReminders(e.D('2026-12-31T18:00:00+09:00')), 1); },
  '1件の失敗で残りを止めない': () => { const e = env([row({ status: '確定', email: 'ng@example.com' }), row({ status: '確定' })], { failTo: 'ng@example.com' }); assert.strictEqual(e.ctx.sendReminders(e.D(NOW)), 1); assert.strictEqual(e.data[1][8], '未送信: 送信失敗'); assert.strictEqual(e.mails.at(-1).to, 'owner@example.com'); },
  '送信上限に達したら送信済にしない': () => { const e = env([row({ status: '確定' })], { quota: 0 }); assert.strictEqual(e.ctx.sendReminders(e.D(NOW)), 0); assert.notStrictEqual(e.data[1][8], '送信済'); },
  'setupは列を足しトリガーを重複させない': () => { const e = env([], { head: HEAD.slice(0, 6) }); e.ctx.setup(); e.ctx.setup(); assert.strictEqual(e.data[0].length, 9); assert.strictEqual(e.triggers.length, 2); },
  '質問名が違えばエラーで知らせる': () => { const e = env([], { head: ['タイムスタンプ', '名前'] }); assert.throws(() => e.ctx.setup(), /列「お名前」/); },
  '休業日の希望には、お休みと返し、お店にも知らせる': () => { const e = env([row({ day: '2027/01/01' })]); e.ctx.CONFIG.CLOSED_DATES = ['2027-1-1']; e.submit(2); assert.ok(e.mails[0].body.includes('お休みをいただいています')); assert.ok(!e.mails[0].body.includes('確定の連絡をお待ち')); assert.ok(e.mails[1].body.includes('休業日の希望です')); assert.strictEqual(e.data[1][6], '送信済（休業日の案内）'); },
  '休業日でない日は今までどおり': () => { const e = env([row()]); e.ctx.CONFIG.CLOSED_DATES = ['2027/01/01']; e.submit(2); assert.ok(e.mails[0].body.includes('確定の連絡をお待ち')); assert.ok(!e.mails[1].body.includes('休業日')); assert.ok(!e.mails[1].body.includes('送れていません')); },
  '休業日の書き間違いはsetupで知らせる': () => { const e = env([]); e.ctx.CONFIG.CLOSED_DATES = ['1月1日']; assert.throws(() => e.ctx.setup(), /休業日/); },
};
let ok = 0;
for (const [name, fn] of Object.entries(tests)) {
  try { fn(); ok++; console.log('PASS ' + name); } catch (err) { console.log('FAIL ' + name + ' : ' + err.message); process.exitCode = 1; }
}
console.log(ok + '/' + Object.keys(tests).length);
