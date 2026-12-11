/**
 * ate 空き枠対策チェックシート（Google Apps Script 本体）
 * スプレッドシートに紐づけて使う（拡張機能 → Apps Script）。
 * スタッフ・店舗・暗証番号は「業績アプリ（ate業績管理）」のシートをそのまま読む。
 * 提出の記録は、このスプレッドシートの「提出」シートに貯める（初回だけ setup() を実行）。
 */

// 業績アプリのスプレッドシート（スタッフ・店舗の元）
const SOURCE_ID = '1w7BmffNlMxwzqEjsWefd1Qg0_vpVvQ7cvvqUwkBi9SI';

// チェック項目（並び順＝シートの列順。変えるときは「提出」シートの見出しも合わせる）
const ITEMS = [
  'LINEの返信',
  '口コミの返信',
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

const SHEET_LOG = '提出';
const LOG_HEAD = ['日付', '店舗', '記入者'].concat(ITEMS, ['実施数', '未実施項目・理由', '対策前の空き枠', '予約獲得数', '空き枠の残数', '更新日時']);
const TOKEN_SEC = 21600;              // ログインの有効時間（6時間）
const PIN_TRY_MAX = 5, PIN_LOCK_MIN = 15; // 5回まちがえると15分ロック（業績アプリと同じ）

// 管理タブを使える人と、見られる店舗（管理者は全店舗）
const KANRI = { '巽': ['堺市駅店', '津久野店'], '後藤': ['津久野店'] };

// 業績アプリと同じローマ字（シートにローマ字がない人用）
const ROMA_DEFAULT = { '巽': 'Tatsumi', '窪田': 'Kubota', '後藤': 'Goto', '大宅': 'Oya', '桐生': 'Kiryu', '堀野': 'Horino', '森': 'Mori', '本田': 'Honda', '山庄司': 'Yamashoji' };

// ===== 画面 =====
function doGet() {
  const t = HtmlService.createTemplateFromFile('Index');
  // 名簿をページに埋め込んで返す（開いたあとの問い合わせを1回減らす）
  try { t.boot = JSON.stringify(getStaff()).replace(/</g, '\\u003c'); } catch (e) { t.boot = 'null'; }
  return t.evaluate()
    .setTitle('空き枠対策チェックシート')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); // GitHub Pages の中に表示するため
}

// ===== 初回セットアップ（手動で1回実行）：「提出」シートを作る =====
function setup() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_LOG);
  if (!sh) sh = ss.insertSheet(SHEET_LOG);
  if (sh.getLastRow() === 0) {
    sh.appendRow(LOG_HEAD);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, LOG_HEAD.length).setFontWeight('bold');
  }
  staff_(); // 業績アプリのシートを読む許可をここで出しておく
}

// ===== 業績アプリのシートを読む =====
function source_(name, fresh) {
  const cache = CacheService.getScriptCache(), key = 'src_' + name;
  const hit = cache.get(key);
  if (hit && !fresh) return JSON.parse(hit); // 業績アプリを毎回開かない（速さのため）
  const sh = SpreadsheetApp.openById(SOURCE_ID).getSheetByName(name);
  if (!sh) throw new Error('業績アプリに「' + name + '」シートがありません。');
  const v = sh.getDataRange().getValues();
  v.shift();
  const out = v.map(r => r.map(c => c instanceof Date ? '' : c));
  try { cache.put(key, JSON.stringify(out), 3600); } catch (e) {}
  return out;
}
/** 在籍中のスタッフ（暗証番号つき。画面には渡さない） */
function staff_(fresh) {
  return source_('スタッフ', fresh)
    .filter(r => String(r[1]).trim() !== '' && String(r[7] || '在籍') === '在籍')
    .sort((a, b) => (Number(a[8]) || 999) - (Number(b[8]) || 999))
    .map(r => {
      const name = String(r[1]).trim();
      const role = String(r[4] || 'スタッフ');
      const store = String(r[3] || '');
      const manage = String(r[10] || '').split(/[,、]/).map(s => s.trim()).filter(Boolean);
      return { id: String(r[0]), name, store, role, pin: String(r[5] || '').trim(), manage,
        roman: String(r[11] || '').trim() || ROMA_DEFAULT[name] || name };
    });
}
/** 店舗名（並び順どおり） */
function stores_() {
  return source_('店舗')
    .filter(r => String(r[1]).trim() !== '')
    .sort((a, b) => (Number(a[3]) || 999) - (Number(b[3]) || 999))
    .map(r => String(r[1]).trim());
}

// ===== 暗証番号（業績アプリと同じ確かめ方） =====
function hex_(bytes) { return bytes.map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join(''); }
function pinHash_(pin, salt) { return 'h1:' + salt + ':' + hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pin, Utilities.Charset.UTF_8)); }
function pinOk_(stored, pin) {
  stored = String(stored || '');
  if (stored.indexOf('h1:') === 0) return pinHash_(pin, stored.split(':')[1]) === stored;
  return stored.padStart(4, '0') === pin; // 前の形（そのままの4桁）
}

// ===== 共通 =====
function logSheet_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_LOG);
  if (!sh) throw new Error('「提出」シートがありません。setup() を実行してください。');
  migrate_(sh);
  return sh;
}
/** 項目を増やしたとき、「提出」シートの列を自動で合わせる（記入者の後ろに列を足す） */
function migrate_(sh) {
  const cache = CacheService.getScriptCache(), key = 'cols_' + ITEMS.length;
  if (cache.get(key)) return;
  const lock = LockService.getScriptLock(), mine = !lock.hasLock(); // 提出中（すでにロック中）なら取り直さない
  if (mine) lock.waitLock(20000);
  try {
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const add = ITEMS.filter(x => head.indexOf(x) < 0);
    if (add.length && head.length === LOG_HEAD.length - add.length && String(head[3]) === ITEMS[add.length]) {
      sh.insertColumnsBefore(4, add.length);
      sh.getRange(1, 4, 1, add.length).setValues([add]).setFontWeight('bold');
      SpreadsheetApp.flush();
      cache.remove(LOG_KEY);
    }
    cache.put(key, '1', 21600);
  } finally { if (mine) lock.releaseLock(); }
}
/** 提出の一覧（直近60日分はキャッシュから。古い日付だけシートを読む） */
const LOG_KEY = 'log60_' + ITEMS.length; // 項目数が変わったら古いキャッシュは使わない
function logRows_(oldest) {
  const cache = CacheService.getScriptCache();
  const hit = cache.get(LOG_KEY);
  if (hit) {
    const c = JSON.parse(hit);
    if (!oldest || oldest >= c.from) return c.rows;
  }
  const rows = logSheet_().getDataRange().getValues().slice(1).map(toRecord_);
  const from = Utilities.formatDate(new Date(Date.now() - 60 * 86400000), 'Asia/Tokyo', 'yyyy-MM-dd');
  try { cache.put(LOG_KEY, JSON.stringify({ from, rows: rows.filter(r => r.date >= from) }), 600); } catch (e) {}
  return rows;
}
/** ログインした人が見られる店舗の、直近60日分の提出とメンバーをまとめて返す（画面移動は端末側だけで済ませる） */
function from60_() { return Utilities.formatDate(new Date(Date.now() - 60 * 86400000), 'Asia/Tokyo', 'yyyy-MM-dd'); }
function bundle_(u) {
  const from = from60_();
  const see = u.stores.concat((u.kanri || []).filter(s => u.stores.indexOf(s) < 0));
  const rows = logRows_(from).filter(r => r.date >= from && see.indexOf(r.store) >= 0);
  const members = {};
  if ((u.kanri || []).length) {
    const staff = staff_();
    u.kanri.forEach(st => { members[st] = staff.filter(m => m.store === st).map(m => m.name); });
  }
  return { from, rows, members };
}
function getBundle(token) { return bundle_(user_(token)); }

/** ログイン画面を開いたときに先に呼んで、サーバーと一覧を温めておく */
function warm() { staff_(true); stores_(); logRows_(); return true; } // 名簿は読み直して最新の暗証番号にしておく
function fmtDate_(d) {
  return d instanceof Date ? Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd') : String(d);
}
function user_(token) {
  const s = token && CacheService.getScriptCache().get('t_' + token);
  if (!s) throw new Error('ログインの有効期限が切れました。もう一度ログインしてください。');
  return JSON.parse(s);
}
function canUse_(u, store) {
  if (u.stores.indexOf(store) < 0) throw new Error('この店舗は入力できません。');
}

// ===== 公開する関数（画面から呼ぶ） =====

/** ログイン前：スタッフ一覧（暗証番号は返さない） */
function getStaff() {
  const order = stores_();
  return staff_().map(s => ({ name: s.name, roman: s.roman, store: s.store, role: s.role }))
    .sort((a, b) => (order.indexOf(a.store) + 1 || 99) - (order.indexOf(b.store) + 1 || 99));
}

/** ログイン：成功したら token を返す */
function login(name, pin, date) {
  pin = String(pin);
  const cache = CacheService.getScriptCache(), key = 'f_' + name;
  const fails = Number(cache.get(key) || 0);
  if (fails >= PIN_TRY_MAX) return { ok: false, msg: '暗証番号を' + PIN_TRY_MAX + '回まちがえたため、' + PIN_LOCK_MIN + '分間ロックしています。' };

  // チェックシート共通の暗証番号（スクリプト プロパティ COMMON_PIN）。設定があれば全員これで入る（業績アプリの番号は使わない）
  const common = String(PropertiesService.getScriptProperties().getProperty('COMMON_PIN') || '');
  let s = staff_().find(x => x.name === name);
  if (common) {
    if (!s) s = staff_(true).find(x => x.name === name);
    if (!s) return { ok: false };
  } else {
    // 覚えている一覧で合わないときだけ、業績アプリを読み直す（暗証番号を変えた直後など）
    if (!s || !s.pin || !pinOk_(s.pin, pin)) s = staff_(true).find(x => x.name === name);
    if (!s) return { ok: false };
    if (!s.pin) return { ok: false, msg: '暗証番号がまだ決まっていません。先に業績アプリ（日報）で暗証番号を設定してください。' };
  }
  if (common ? pin !== common : !pinOk_(s.pin, pin)) {
    cache.put(key, String(fails + 1), PIN_LOCK_MIN * 60);
    return { ok: false };
  }
  cache.remove(key);

  const all = stores_();
  const stores = s.role === '管理者' ? all
    : all.filter(st => st === s.store || (s.role === '店長' && s.manage.indexOf(st) >= 0));
  const kanri = s.role === '管理者' ? all : (KANRI[s.name] || []).filter(st => all.indexOf(st) >= 0);
  const u = { name: s.name, store: s.store, role: s.role, stores, kanri };
  const token = Utilities.getUuid();
  cache.put('t_' + token, JSON.stringify(u), TOKEN_SEC);
  const first = stores.indexOf(s.store) >= 0 ? s.store : stores[0];
  const day = first && date ? day_(first, date) : { rec: null, hist: [] };
  return { ok: true, token, user: { name: u.name, store: u.store, role: u.role }, stores, kanri, items: ITEMS, store: first, rec: day.rec, hist: day.hist, bundle: bundle_(u) };
}

/** 1日分の記録と履歴を、シート1回の読み込みでまとめて返す */
function day_(store, date) {
  const rows = logRows_(date).filter(r => r.store === store);
  return {
    rec: rows.find(r => r.date === date) || null,
    hist: rows.sort((a, b) => b.date.localeCompare(a.date)).slice(0, 30),
  };
}
function getDay(token, store, date) {
  canUse_(user_(token), store);
  return day_(store, date);
}

/** 1日分の記録を読む（なければ null） */
function getRecord(token, store, date) {
  canUse_(user_(token), store);
  const v = logSheet_().getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (fmtDate_(v[i][0]) === date && String(v[i][1]) === store) return toRecord_(v[i]);
  }
  return null;
}

/** 提出（同じ店舗・同じ日付は上書き） */
function submit(token, rec) {
  const u = user_(token);
  canUse_(u, rec.store);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(rec.date))) throw new Error('日付が正しくありません。');
  const num = x => {
    if (x === '' || x == null) return '';
    const v = Number(x);
    if (!Number.isInteger(v) || v < 0 || v > 999) throw new Error('数字は0以上の整数で入れてください。');
    return v;
  };
  const n = ITEMS.length;
  const checks = ITEMS.map((_, i) => rec.checks[i] === 'done' ? '済' : rec.checks[i] === 'not' ? '未' : '');
  const done = checks.filter(c => c === '済').length;
  const before = num(rec.before), gained = num(rec.gained);
  const remain = before === '' ? '' : Math.max(0, before - (gained || 0));
  const reason = String(rec.reason || '').slice(0, 1000);
  const safe = /^[=+\-@]/.test(reason) ? "'" + reason : reason; // 数式として扱われないように
  const row = [rec.date, rec.store, u.name].concat(checks, [done + '/' + n, safe, before, gained, remain, new Date()]);
  const saved = toRecord_([rec.date, rec.store, u.name].concat(checks, [done + '/' + n, reason, before, gained, remain]));

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = logSheet_();
    const last = sh.getLastRow();
    const keys = last > 1 ? sh.getRange(2, 1, last - 1, 2).getValues() : []; // 日付と店舗の2列だけ読む
    let at = -1;
    for (let i = 0; i < keys.length; i++) {
      if (fmtDate_(keys[i][0]) === rec.date && String(keys[i][1]) === rec.store) { at = i + 2; break; }
    }
    if (at < 0) at = last + 1;
    sh.getRange(at, 1, 1, row.length).setValues([row]);
    sh.getRange(at, 1).setNumberFormat('yyyy-mm-dd');
    SpreadsheetApp.flush();
    // 覚えている提出一覧を、読み直さずにその場で差し替える
    const cache = CacheService.getScriptCache(), hit = cache.get(LOG_KEY);
    if (hit) {
      const c = JSON.parse(hit);
      c.rows = c.rows.filter(r => !(r.date === rec.date && r.store === rec.store));
      if (rec.date >= c.from) c.rows.push(saved);
      try { cache.put(LOG_KEY, JSON.stringify(c), 600); } catch (e) { cache.remove(LOG_KEY); }
    }
  } finally {
    lock.releaseLock();
  }
  return Object.assign({ ok: true, remain, saved }, day_(rec.store, rec.date));
}

/** ログアウト：この端末のログインを消す */
function logout(token) {
  if (token) CacheService.getScriptCache().remove('t_' + token);
  return true;
}

/** 端末で起きたエラーを「エラー記録」シートに残す（原因調べ用） */
function report(e) {
  try {
    e = e || {};
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName('エラー記録') || ss.insertSheet('エラー記録');
    if (sh.getLastRow() === 0) sh.appendRow(['日時', '名前', '起きた時刻', 'エラー', '端末']);
    const cut = x => String(x == null ? '' : x).slice(0, 500).replace(/^[=+\-@]/, "'$&");
    sh.appendRow([new Date(), cut(e.name), cut(e.at), cut(e.msg), cut(e.ua)]);
  } catch (x) {}
  return true;
}

/** 店舗の直近の提出（30件） */
function getHistory(token, store) {
  canUse_(user_(token), store);
  return logSheet_().getDataRange().getValues().slice(1)
    .filter(r => String(r[1]) === store)
    .map(toRecord_)
    .sort((a, b) => b.date.localeCompare(a.date))
    .slice(0, 30);
}

/** 管理タブ：見られる店舗ごとに、指定日の提出・直近7日・メンバー */
function getKanri(token, date) {
  const u = user_(token);
  if (!u.kanri || !u.kanri.length) throw new Error('管理タブを見る権限がありません。');
  const staff = staff_();
  const from = Utilities.formatDate(new Date(new Date(date + 'T00:00:00+09:00').getTime() - 6 * 86400000), 'Asia/Tokyo', 'yyyy-MM-dd');
  const logs = logRows_(from);
  return u.kanri.map(store => {
    const mine = logs.filter(l => l.store === store);
    return {
      store,
      rec: mine.find(l => l.date === date) || null,
      week: mine.filter(l => l.date >= from && l.date <= date).sort((x, y) => y.date.localeCompare(x.date)),
      members: staff.filter(m => m.store === store).map(m => m.name),
    };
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
