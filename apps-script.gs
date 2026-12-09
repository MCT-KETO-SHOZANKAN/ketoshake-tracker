/**
 * ケトシェイク記録ノート 記録受け取り用（Google Apps Script）
 * ツールから送られた記録を、このスプレッドシートに保存する。
 * 「記録」タブ：1人1日1行（同じ人・同じ日は上書き）
 * 「参加者」タブ：1人1行
 */
const KEY = 'ketoneup-shake-2027';          // ツール側と同じ値。いたずら送信をふるい落とすための合言葉
const SHEET_LOG = '記録';
const SHEET_USER = '参加者';
const LOG_HEAD = ['ID', 'ニックネーム', 'コース', 'テスト', '日付', '朝', '昼', '夜', '杯数', '体重(kg)', '最終更新'];
const USER_HEAD = ['ID', 'ニックネーム', 'コース', 'テスト', '同意日時', '最終送信', '送信停止',
  'アンケート回答日時', '年代', '身長(cm)', '体重(kg)', '目標体重(kg)', 'ダイエットの悩み', '悩み（自由記述）', '達成したいこと', '達成したいこと（自由記述）'];
const USER_BASE = 7;   // 参加者タブのうち、毎回の送信で更新する列の数（残りはアンケート）

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents);
    if (d.k !== KEY) return out({ ok: false, error: 'key' });
    const id = clean(d.id, 40);
    if (!/^[a-z0-9-]{8,40}$/i.test(id)) return out({ ok: false, error: 'id' });
    const now = new Date();
    const nick = clean(d.nickname, 30);
    const course = clean(d.course, 40);
    const test = d.test ? '社内テスト' : '';
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const us = sheet(ss, SHEET_USER, USER_HEAD);

    // 参加者
    const uRow = findRow(us, r => r[0] === id);
    const consent = clean(d.consentAt, 40);
    const stop = d.type === 'optout' ? now : '';
    const uVals = [id, nick, course, test, consent, now, stop];
    let row = uRow;
    if (row) us.getRange(row, 1, 1, USER_BASE).setValues([uVals]);
    else { us.appendRow(uVals); row = us.getLastRow(); }
    if (d.type === 'optout') return out({ ok: true });

    // 事前アンケート（参加者タブにだけ保存。記録タブには入れない）
    if (d.type === 'survey') {
      const q = d.survey || {};
      const num = (v, lo, hi) => (typeof v === 'number' && v >= lo && v <= hi) ? v : '';
      const list = v => Array.isArray(v) ? v.slice(0, 12).map(x => clean(x, 40)).join('、') : '';
      const sv = [now, clean(q.age, 10), num(q.height, 100, 230), num(q.weight, 20, 250), num(q.goal, 20, 250),
        list(q.worries), clean(q.worriesNote, 200), list(q.wants), clean(q.wantsNote, 200)];
      us.getRange(row, USER_BASE + 1, 1, sv.length).setValues([sv]);
      return out({ ok: true });
    }

    // 記録（1人1日1行で上書き）
    const ls = sheet(ss, SHEET_LOG, LOG_HEAD);
    const days = Array.isArray(d.days) ? d.days.slice(0, 400) : [];
    const last = ls.getLastRow();
    const keys = last > 1 ? ls.getRange(2, 1, last - 1, 5).getDisplayValues() : [];
    const index = {};
    keys.forEach((r, i) => { index[r[0] + '|' + r[4]] = i + 2; });
    const appends = [];
    days.forEach(x => {
      const date = clean(x.date, 10);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return;
      const m = !!x.m, n = !!x.n, ev = !!x.e;
      const w = (typeof x.w === 'number' && x.w >= 20 && x.w <= 250) ? x.w : '';
      const row = [id, nick, course, test, date, m ? '○' : '', n ? '○' : '', ev ? '○' : '', (m ? 1 : 0) + (n ? 1 : 0) + (ev ? 1 : 0), w, now];
      const at = index[id + '|' + date];
      if (at) ls.getRange(at, 1, 1, row.length).setValues([row]);
      else { appends.push(row); index[id + '|' + date] = -1; }
    });
    if (appends.length) ls.getRange(ls.getLastRow() + 1, 1, appends.length, LOG_HEAD.length).setValues(appends);
    return out({ ok: true, saved: days.length });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function doGet() { return out({ ok: true, service: 'ketoshake-tracker' }); }

// 最初に1回だけ実行：タブと見出しを作る
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  sheet(ss, SHEET_LOG, LOG_HEAD);
  sheet(ss, SHEET_USER, USER_HEAD);
  const first = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (first && ss.getSheets().length > 2) ss.deleteSheet(first);
}

function sheet(ss, name, head) {
  let s = ss.getSheetByName(name);
  if (s && s.getLastColumn() < head.length) {   // 列を足したときに見出しを追加する
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#f3e9d8');
  }
  if (!s) {
    s = ss.insertSheet(name);
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#f3e9d8');
    s.setFrozenRows(1);
    s.getRange('A:E').setNumberFormat('@');   // IDや日付が自動変換されないよう文字列にする
  }
  return s;
}
function findRow(s, fn) {
  const last = s.getLastRow(); if (last < 2) return 0;
  const v = s.getRange(2, 1, last - 1, s.getLastColumn()).getDisplayValues();
  for (let i = 0; i < v.length; i++) if (fn(v[i])) return i + 2;
  return 0;
}
function clean(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, '').replace(/^[=+\-@]/, "'$&").slice(0, max); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
