/**
 * 勤怠管理アプリ ― Googleスプレッドシート連携用スクリプト
 *
 * 使い方（詳しくは README.md）
 *  1. スプレッドシートの「拡張機能 → Apps Script」にこのファイルの中身を貼り付けて保存
 *  2. 関数「setup」を実行 → 実行ログに表示される「合言葉」を控える
 *  3. 「デプロイ → 新しいデプロイ → ウェブアプリ」
 *     次のユーザーとして実行: 自分 / アクセスできるユーザー: 全員
 *  4. 表示されたウェブアプリURLと合言葉をアプリの「出力・設定」に入力
 */

const SHEET_NAME = '勤怠';
const HEAD = ['日付', '曜日', '出勤', '退勤', '休憩', '休憩時間', '実働時間', '残業時間', 'メモ', '更新日時'];
const COL = { date: 1, wd: 2, in: 3, out: 4, brk: 5, brkMin: 6, work: 7, over: 8, note: 9, updated: 10 };
const WD = ['日', '月', '火', '水', '木', '金', '土'];
const props = PropertiesService.getScriptProperties();

/** 最初に1回だけ実行：シートを作り、合言葉を発行する */
function setup() {
  getSheet_();
  let token = props.getProperty('TOKEN');
  if (!token) {
    token = Utilities.getUuid().replace(/-/g, '');
    props.setProperty('TOKEN', token);
  }
  console.log('合言葉: ' + token);
}

/** 合言葉を作り直したいときに実行（古い合言葉は使えなくなる） */
function resetToken() {
  props.deleteProperty('TOKEN');
  setup();
}

function doGet() {
  return ContentService.createTextOutput('勤怠管理API は動作しています');
}

/** アプリからの同期リクエスト: { token, ops:[{op:'put',date,rec}|{op:'del',date}|{op:'settings',settings}] } */
function doPost(e) {
  let res;
  try {
    const req = JSON.parse(e.postData.contents);
    const token = props.getProperty('TOKEN');
    if (!token || req.token !== token) throw new Error('合言葉が正しくありません');
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const sh = getSheet_();
      let needSort = false;
      (req.ops || []).forEach(op => { if (applyOp_(sh, op)) needSort = true; });
      if (needSort) sortSheet_(sh);
      res = { ok: true, records: readAll_(sh), settings: getSettings_() };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    res = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

/** シートを直接編集したときに、曜日・休憩時間・実働などを再計算する */
function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== SHEET_NAME) return;
  const first = Math.max(2, e.range.getRow()), last = e.range.getLastRow();
  for (let r = first; r <= last; r++) calcRow_(sh, r, true);
}

// ---------- 内部処理 ----------
function getSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, sh.getMaxRows(), HEAD.length).setNumberFormat('@'); // 時刻が自動変換されないよう文字列扱い
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function getSettings_() {
  const v = Number(props.getProperty('STD_MIN'));
  return { stdMin: isNaN(v) || props.getProperty('STD_MIN') === null ? 480 : v };
}

function applyOp_(sh, op) {
  if (op.op === 'settings') {
    props.setProperty('STD_MIN', String(Number(op.settings.stdMin) || 0));
    for (let r = 2; r <= sh.getLastRow(); r++) calcRow_(sh, r, false);
    return false;
  }
  const date = normDate_(op.date);
  if (!date) throw new Error('日付が正しくありません: ' + op.date);
  let row = findRow_(sh, date);
  if (op.op === 'del') {
    if (row) sh.deleteRow(row);
    return false;
  }
  if (op.op === 'put') {
    const r = op.rec || {};
    let appended = false;
    if (!row) { row = Math.max(sh.getLastRow(), 1) + 1; appended = true; }
    sh.getRange(row, 1, 1, HEAD.length).setNumberFormat('@').setValues([[
      date, '', normTime_(r.in), normTime_(r.out), breaksToText_(r.breaks), '', '', '', r.note || '', ''
    ]]);
    calcRow_(sh, row, true);
    return appended;
  }
  throw new Error('不明な操作: ' + op.op);
}

function findRow_(sh, date) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return 0;
  const vals = sh.getRange(2, COL.date, n, 1).getDisplayValues();
  for (let i = 0; i < n; i++) if (normDate_(vals[i][0]) === date) return i + 2;
  return 0;
}

function sortSheet_(sh) {
  const n = sh.getLastRow() - 1;
  if (n > 1) sh.getRange(2, 1, n, HEAD.length).sort(COL.date);
}

function readAll_(sh) {
  const out = {};
  const n = sh.getLastRow() - 1;
  if (n < 1) return out;
  sh.getRange(2, 1, n, HEAD.length).getDisplayValues().forEach(v => {
    const date = normDate_(v[COL.date - 1]);
    if (!date) return;
    const rec = { breaks: parseBreaks_(v[COL.brk - 1]), note: v[COL.note - 1] || '' };
    const tin = normTime_(v[COL.in - 1]), tout = normTime_(v[COL.out - 1]);
    if (tin) rec.in = tin;
    if (tout) rec.out = tout;
    out[date] = rec;
  });
  return out;
}

/** 1行分の曜日・休憩時間・実働時間・残業時間（・更新日時）を計算して書き込む */
function calcRow_(sh, row, touch) {
  const v = sh.getRange(row, 1, 1, HEAD.length).getDisplayValues()[0];
  const date = normDate_(v[COL.date - 1]);
  if (!date) return;
  const rec = { in: normTime_(v[COL.in - 1]), out: normTime_(v[COL.out - 1]), breaks: parseBreaks_(v[COL.brk - 1]) };
  const [y, m, d] = date.split('-').map(Number);
  const bm = rec.breaks.reduce((t, b) => t + (b.e ? span_(b.s, b.e) : 0), 0);
  const work = rec.in && rec.out ? Math.max(0, span_(rec.in, rec.out) - bm) : null;
  const over = work == null ? null : Math.max(0, work - getSettings_().stdMin);
  sh.getRange(row, COL.wd).setValue(WD[new Date(y, m - 1, d).getDay()]);
  sh.getRange(row, COL.brkMin, 1, 3).setValues([[fmtDur_(bm), fmtDur_(work), fmtDur_(over)]]);
  if (touch) sh.getRange(row, COL.updated).setValue(
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'));
}

function normDate_(s) {
  const m = String(s || '').trim().match(/^(\d{4})[-\/年](\d{1,2})[-\/月](\d{1,2})/);
  return m ? `${m[1]}-${('0' + m[2]).slice(-2)}-${('0' + m[3]).slice(-2)}` : '';
}
function normTime_(s) {
  const m = String(s || '').trim().match(/^(\d{1,2})[:：](\d{2})/);
  return m ? `${('0' + m[1]).slice(-2)}:${m[2]}` : '';
}
/** "12:00-13:00, 15:00-15:10" ⇔ [{s,e}] （終了が空なら休憩中） */
function parseBreaks_(s) {
  return String(s || '').split(/[,、]/).map(x => x.trim()).filter(Boolean).map(x => {
    const p = x.split(/[-~〜–]/);
    const b = { s: normTime_(p[0]) };
    const e = normTime_(p[1]);
    if (e) b.e = e;
    return b;
  }).filter(b => b.s);
}
function breaksToText_(bs) {
  return (bs || []).filter(b => b && b.s).map(b => `${normTime_(b.s)}-${normTime_(b.e)}`).join(', ');
}
function toMin_(t) { const p = t.split(':').map(Number); return p[0] * 60 + p[1]; }
function span_(s, e) { let a = toMin_(s), b = toMin_(e); if (b < a) b += 1440; return b - a; }
function fmtDur_(m) { return m == null ? '' : `${Math.floor(m / 60)}:${('0' + (m % 60)).slice(-2)}`; }
