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
  'アンケート回答日時', '年代', '身長(cm)', '体重(kg)', '目標体重(kg)', 'ダイエットの悩み', '悩み（自由記述）', '達成したいこと', '達成したいこと（自由記述）', '減らしたい体重(kg)'];
const USER_BASE = 7;   // 参加者タブのうち、毎回の送信で更新する列の数（残りはアンケート）
// 本番の受付開始日時。これより前に同意した人の本番コースのデータは受け付けない（社員が試した分が本番の集計に混ざらないように）
// 社内テストのコースのデータと、送信停止の連絡は対象外
const PROD_CONSENT_FROM = new Date('2026-12-19T00:00:00+09:00');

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
    if (!d.test && d.type !== 'optout') {
      const c = new Date(d.consentAt);
      if (!(c >= PROD_CONSENT_FROM)) return out({ ok: true, ignored: 'before-start' });
    }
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
      // 減らしたい体重：直接入れた値、なければ「現在の体重 − 目標体重」
      const w = num(q.weight, 20, 250), g = num(q.goal, 20, 250), l = num(q.lose, 0.1, 100);
      const lose = l !== '' ? l : (w !== '' && g !== '' && w > g ? Math.round((w - g) * 10) / 10 : '');
      const sv = [now, clean(q.age, 10), num(q.height, 100, 230), w, g,
        list(q.worries), clean(q.worriesNote, 200), list(q.wants), clean(q.wantsNote, 200), lose];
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

// 「集計」タブを作り直す（数式で自動計算。対象はB2の「本番／社内テスト」で切り替え）
function buildSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('集計');
  if (sh) sh.clear(); else sh = ss.insertSheet('集計', 0);
  const L = "'記録'!", U = "'参加者'!";
  const T = '$B$3';
  const rows = [];
  const put = (r, c, v) => rows.push([r, c, v]);
  put(1, 1, '集計（シートに記録が入ると自動で計算されます）');
  put(2, 1, '対象'); put(2, 2, '本番');
  put(3, 1, '（計算用）テスト列'); put(3, 2, '=IF($B$2="社内テスト","社内テスト","")');
  put(4, 1, '（計算用）1週間コース名'); put(4, 2, '=IF($B$2="社内テスト","1週間コース（社内テスト）","1週間コース")');
  put(5, 1, '（計算用）週末集中コース名'); put(5, 2, '=IF($B$2="社内テスト","週末集中コース（社内テスト）","週末集中コース")');
  put(6, 1, '（計算用）1週間コース開始日'); put(6, 2, '=IF($B$2="社内テスト",DATE(2026,12,11),DATE(2027,1,18))');
  put(7, 1, '（計算用）週末集中コース開始日'); put(7, 2, '=IF($B$2="社内テスト",DATE(2026,12,11),DATE(2027,1,16))');

  put(9, 1, '■ 参加者');
  put(10, 1, '送信に協力した人'); put(10, 2, `=COUNTIFS(${U}A2:A,"<>",${U}D2:D,${T})`);
  put(11, 1, '　1週間コース'); put(11, 2, `=COUNTIFS(${U}C2:C,$B$4)`);
  put(12, 1, '　週末集中コース'); put(12, 2, `=COUNTIFS(${U}C2:C,$B$5)`);
  put(13, 1, '送信をやめた人'); put(13, 2, `=COUNTIFS(${U}A2:A,"<>",${U}D2:D,${T},${U}G2:G,"<>")`);
  put(14, 1, 'アンケートに答えた人'); put(14, 2, `=COUNTIFS(${U}A2:A,"<>",${U}D2:D,${T},${U}H2:H,"<>")`);

  const head = ['日', '日付', '記録した人', '3杯すべて', '朝', '昼', '夜', '体重を記録'];
  // 本番は prodDays 日、社内テストは TEST_DAYS 日（12/11〜12/18）。本番では余る行を空欄にする
  const TEST_DAYS = 8;
  const block = (top, title, nameCell, startCell, prodDays) => {
    const days = Math.max(prodDays, TEST_DAYS);
    const nDays = `IF($B$2="社内テスト",${TEST_DAYS},${prodDays})`;
    put(top, 1, title);
    head.forEach((h, i) => put(top + 1, i + 1, h));
    for (let i = 0; i < days; i++) {
      const r = top + 2 + i, d = `$B${r}`;
      const base = `${L}$C:$C,${nameCell},${L}$E:$E,${d}`;
      put(r, 1, `=IF(${i + 1}<=${nDays},"Day ${i + 1}","")`);
      put(r, 2, `=IF(${i + 1}<=${nDays},TEXT(${startCell}+${i},"yyyy-mm-dd"),"")`);
      const cnt = cond => `=IF(${d}="","",COUNTIFS(${base},${cond}))`;   // 本番で使わない行は空欄
      put(r, 3, cnt(`${L}$I:$I,">0"`));
      put(r, 4, cnt(`${L}$I:$I,3`));
      put(r, 5, cnt(`${L}$F:$F,"○"`));
      put(r, 6, cnt(`${L}$G:$G,"○"`));
      put(r, 7, cnt(`${L}$H:$H,"○"`));
      put(r, 8, cnt(`${L}$J:$J,"<>"`));
    }
    const r = top + 2 + days, first = `$B${top + 2}`;
    const lastD = `TEXT(${startCell}+${nDays}-1,"yyyy-mm-dd")`;
    put(r, 1, `="全"&${nDays}&"日に記録した人"`);
    put(r, 3, `=IFERROR(COUNTIF(INDEX(QUERY(${L}A2:I,"select A, count(E) where C = '"&${nameCell}&"' and I > 0 and E >= '"&${first}&"' and E <= '"&${lastD}&"' group by A label count(E) ''",0),0,2),${nDays}),0)`);
    put(r + 1, 1, `="Day "&${nDays}&"に記録した人"`);
    put(r + 1, 3, `=IFERROR(COUNTIFS(${L}$C:$C,${nameCell},${L}$E:$E,${lastD},${L}$I:$I,">0"),0)`);
    return r + 3;
  };
  let next = block(16, '■ 1週間コース（日ごと）', '$B$4', '$B$6', 7);
  next = block(next, '■ 週末集中コース（日ごと）', '$B$5', '$B$7', 2);

  put(next, 1, '■ アンケート（年代）');
  ['20代以下', '30代', '40代', '50代', '60代', '70代以上'].forEach((a, i) => {
    put(next + 1 + i, 1, a); put(next + 1 + i, 2, `=COUNTIFS(${U}A2:A,"<>",${U}D2:D,${T},${U}I2:I,"${a}")`);
  });
  next += 8;
  put(next, 1, '■ アンケート（平均）');
  [['身長(cm)', 'J'], ['体重(kg)', 'K'], ['目標体重(kg)', 'L'], ['減らしたい体重(kg)', 'Q']].forEach(([n, c], i) => {
    put(next + 1 + i, 1, n); put(next + 1 + i, 2, `=IFERROR(ROUND(AVERAGEIFS(${U}${c}2:${c},${U}D2:D,${T},${U}${c}2:${c},"<>"),1),"")`);
  });
  next += 6;
  put(next, 1, '■ ダイエットの悩み（人数）');
  ['食べすぎ・間食がやめられない', '運動する時間がない', '体重が落ちにくくなった', 'お腹まわりが気になる', 'ダイエットが続いたことがない', 'リバウンドしやすい', '何を食べればいいか分からない'].forEach((w, i) => {
    put(next + 1 + i, 1, w); put(next + 1 + i, 2, `=COUNTIFS(${U}A2:A,"<>",${U}D2:D,${T},${U}M2:M,"*${w}*")`);
  });
  next += 9;
  put(next, 1, '■ 達成したいこと（人数）');
  ['目標体重に近づきたい', '正月に乱れた食生活を戻したい', '間食を減らしたい', '置き換えを習慣にしたい', '服をすっきり着たい', '最後まで続けたい'].forEach((w, i) => {
    put(next + 1 + i, 1, w); put(next + 1 + i, 2, `=COUNTIFS(${U}A2:A,"<>",${U}D2:D,${T},${U}O2:O,"*${w}*")`);
  });

  rows.forEach(([r, c, v]) => {
    const cell = sh.getRange(r, c);
    if (typeof v === 'string' && v.charAt(0) === '=') cell.setFormula(v); else cell.setValue(v);
  });
  sh.getRange('B2').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['本番', '社内テスト'], true).build())
    .setBackground('#fff4c2').setFontWeight('bold');
  sh.getRange('A3:B7').setFontColor('#999999');
  sh.getRange('A1').setFontWeight('bold').setFontSize(13);
  sh.getRange(1, 1, sh.getLastRow(), 1).getValues().forEach((v, i) => {
    if (String(v[0]).indexOf('■') === 0) sh.getRange(i + 1, 1).setFontWeight('bold').setBackground('#f3e9d8');
    if (v[0] === '日') sh.getRange(i + 1, 1, 1, 8).setFontWeight('bold');
  });
  sh.setColumnWidth(1, 230); sh.setColumnWidths(2, 7, 95);
  sh.setFrozenRows(2);
}
