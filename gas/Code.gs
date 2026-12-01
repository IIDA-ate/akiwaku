/**
 * ate 空き枠対策チェックシート（Google Apps Script 本体）
 * スプレッドシートに紐づけて使う（拡張機能 → Apps Script）。
 * 初回だけ setup() を実行すると、必要なシートができる。
 */

// チェック項目（並び順＝シートの列順。変えるときは「提出」シートの見出しも合わせる）
const ITEMS = [
  '翌日の空き枠確認',
  'スタッフ別の空き状況把握',
  '空き枠に対する対策決定',
  'HPBブログ・クーポン更新',
  'Instagramストーリー投稿',
  '既存客への来店促進',
  '朝礼で空き枠・目標共有',
  '12時の予約状況再確認',
  '15時の予約状況再確認',
  '営業終了後の振り返り',
];

const SHEET_STORE = '店舗';
const SHEET_STAFF = 'スタッフ';
const SHEET_LOG = '提出';
const LOG_HEAD = ['日付', '店舗', '記入者'].concat(ITEMS, ['実施数', '未実施項目・理由', '対策前の空き枠', '予約獲得数', '空き枠の残数', '更新日時']);
const TOKEN_SEC = 21600; // ログインの有効時間（6時間）

// ===== 画面 =====
function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('空き枠対策チェックシート')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); // GitHub Pages の中に表示するため
}

// ===== 初回セットアップ（手動で1回実行） =====
function setup() {
  const ss = SpreadsheetApp.getActive();
  const make = (name, head, rows) => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (name === SHEET_STAFF) sh.getRange('D:D').setNumberFormat('@'); // 書き込む前に文字列にして先頭0を守る
    if (sh.getLastRow() === 0) {
      sh.appendRow(head);
      rows.forEach(r => sh.appendRow(r));
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
    }
    return sh;
  };
  make(SHEET_STORE, ['店舗名'], [['店舗A'], ['店舗B']]);
  make(SHEET_STAFF, ['名前', 'ローマ字', '店舗', '暗証番号', '権限'], [
    ['見本 花子', 'Mihon', '店舗A', '1234', 'スタッフ'],
    ['本部', 'Honbu', '', '0000', '管理者'],
  ]);
  make(SHEET_LOG, LOG_HEAD, []);
}

// ===== 共通 =====
function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('「' + name + '」シートがありません。setup() を実行してください。');
  return sh;
}
function rows_(name) {
  const v = sheet_(name).getDataRange().getValues();
  v.shift();
  return v.filter(r => String(r[0]).trim() !== '');
}
function fmtDate_(d) {
  return d instanceof Date ? Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd') : String(d);
}
function user_(token) {
  const s = token && CacheService.getScriptCache().get('t_' + token);
  if (!s) throw new Error('ログインの有効期限が切れました。もう一度ログインしてください。');
  return JSON.parse(s);
}
function canUse_(u, store) {
  if (u.role !== '管理者' && u.store !== store) throw new Error('この店舗は入力できません。');
}

// ===== 公開する関数（画面から呼ぶ） =====

/** ログイン前：スタッフ一覧（暗証番号は返さない） */
function getStaff() {
  return rows_(SHEET_STAFF).map(r => ({ name: String(r[0]), roman: String(r[1] || r[0]), store: String(r[2] || ''), role: String(r[4] || 'スタッフ') }));
}

/** ログイン：成功したら token を返す */
function login(name, pin) {
  const r = rows_(SHEET_STAFF).find(r => String(r[0]) === name);
  // 暗証番号は数字として保存されて先頭の0が消えることがあるので、4桁にそろえて比べる
  if (!r || String(r[3]).trim().padStart(4, '0') !== String(pin)) return { ok: false };
  const u = { name: String(r[0]), store: String(r[2] || ''), role: String(r[4] || 'スタッフ') };
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('t_' + token, JSON.stringify(u), TOKEN_SEC);
  const stores = rows_(SHEET_STORE).map(r => String(r[0]));
  return { ok: true, token, user: u, stores: u.role === '管理者' ? stores : [u.store], items: ITEMS };
}

/** 1日分の記録を読む（なければ null） */
function getRecord(token, store, date) {
  canUse_(user_(token), store);
  const v = sheet_(SHEET_LOG).getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (fmtDate_(v[i][0]) === date && String(v[i][1]) === store) return toRecord_(v[i]);
  }
  return null;
}

/** 提出（同じ店舗・同じ日付は上書き） */
function submit(token, rec) {
  const u = user_(token);
  canUse_(u, rec.store);
  const n = ITEMS.length;
  const checks = ITEMS.map((_, i) => rec.checks[i] === 'done' ? '済' : rec.checks[i] === 'not' ? '未' : '');
  const done = checks.filter(c => c === '済').length;
  const before = rec.before === '' || rec.before == null ? '' : Number(rec.before);
  const gained = rec.gained === '' || rec.gained == null ? '' : Number(rec.gained);
  const remain = before === '' ? '' : Math.max(0, before - (gained || 0));
  const row = [rec.date, rec.store, u.name].concat(checks, [done + '/' + n, rec.reason || '', before, gained, remain, new Date()]);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_(SHEET_LOG);
    const v = sh.getDataRange().getValues();
    let at = -1;
    for (let i = 1; i < v.length; i++) {
      if (fmtDate_(v[i][0]) === rec.date && String(v[i][1]) === rec.store) { at = i + 1; break; }
    }
    if (at > 0) sh.getRange(at, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    sh.getRange(at > 0 ? at : sh.getLastRow(), 1).setNumberFormat('yyyy-mm-dd');
  } finally {
    lock.releaseLock();
  }
  return { ok: true, remain };
}

/** 店舗の直近の提出（30件） */
function getHistory(token, store) {
  canUse_(user_(token), store);
  return sheet_(SHEET_LOG).getDataRange().getValues().slice(1)
    .filter(r => String(r[1]) === store)
    .map(toRecord_)
    .sort((a, b) => b.date.localeCompare(a.date))
    .slice(0, 30);
}

/** 管理者用：指定日の全店舗の提出状況 */
function getAllStores(token, date) {
  const u = user_(token);
  if (u.role !== '管理者') throw new Error('管理者だけが見られます。');
  const logs = sheet_(SHEET_LOG).getDataRange().getValues().slice(1).filter(r => fmtDate_(r[0]) === date).map(toRecord_);
  return rows_(SHEET_STORE).map(r => {
    const store = String(r[0]);
    return { store, rec: logs.find(l => l.store === store) || null };
  });
}

function toRecord_(r) {
  const n = ITEMS.length;
  const checks = {};
  for (let i = 0; i < n; i++) {
    const c = r[3 + i];
    if (c === '済') checks[i] = 'done';
    else if (c === '未') checks[i] = 'not';
  }
  return {
    date: fmtDate_(r[0]), store: String(r[1]), author: String(r[2]), checks,
    done: String(r[3 + n]), reason: String(r[4 + n] || ''),
    before: r[5 + n] === '' ? '' : r[5 + n], gained: r[6 + n] === '' ? '' : r[6 + n], remain: r[7 + n] === '' ? '' : r[7 + n],
  };
}
