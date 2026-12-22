/**
 * ふりふりフィッシング ランキング&ログイン用 Google Apps Script
 * スプレッドシートの「拡張機能 → Apps Script」に、このコードをまるごと貼り付けてください。
 * 「players」シートに、ニックネームごとに1行で記録を保存します。
 * 記録は「大きいほう・多いほう」だけを残すので、上書きで減ることはありません。
 */
const SHEET = 'players';

// データの世代(gen)ごとに別のシートに記録する。gen=1 は従来の「players」シート
function sheet_(gen) {
  const g = String(gen || '1').replace(/[^0-9A-Za-z_-]/g, '').slice(0, 10) || '1';
  const name = (g === '1' || g === '2') ? SHEET : SHEET + '_' + g; // 今の記録(gen 1・2)は「players」シートに入っている
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.appendRow(['ニックネーム', '図鑑の発見数', 'ヌシ討伐数', '魚ごとの最大サイズ', '図鑑データ', '更新日時', 'その他の記録']);
  }
  if (s.getRange(1, 7).getValue() === '') s.getRange(1, 7).setValue('その他の記録');
  if (s.getRange(1, 8).getValue() === '') s.getRange(1, 8).setValue('最終ログイン');
  return s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function norm_(v) {
  return String(v || '').normalize('NFKC').trim().slice(0, 10);
}

// 2つの図鑑データを合わせる(魚ごとに大きいほう・多いほうを残す)
function merge_(a, b) {
  const out = {};
  const keys = Array.from(new Set(Object.keys(a || {}).concat(Object.keys(b || {})))).slice(0, 300); // 重複を除いてから数える(以前は二重に数えて60種で止まっていた)
  keys.forEach(k => {
    const name = String(k).slice(0, 20);
    const x = (a && a[k]) || {}, y = (b && b[k]) || {};
    const num = v => { v = Number(v); return v > 0 && v < 100000 ? v : 0; };
    const r = {
      count: Math.max(num(x.count), num(y.count)),
      best: Math.max(num(x.best), num(y.best))
    };
    const big = Math.max(num(x.big), num(y.big));
    const nushi = Math.max(num(x.nushi), num(y.nushi));
    if (big) r.big = big;
    if (nushi) r.nushi = nushi;
    if (r.count > 0) out[name] = r;
  });
  return out;
}

// 数字だけの記録(プレイ記録)を合わせる:項目ごとに大きいほう
function maxDeep_(a, b, depth) {
  const out = {};
  if (depth > 3) return out;
  const keys = Array.from(new Set(Object.keys(a || {}).concat(Object.keys(b || {})))).slice(0, 200);
  keys.forEach(k => {
    const x = a && a[k], y = b && b[k];
    if ((x && typeof x === 'object') || (y && typeof y === 'object')) {
      out[String(k).slice(0, 30)] = maxDeep_(x && typeof x === 'object' ? x : {}, y && typeof y === 'object' ? y : {}, depth + 1);
    } else {
      const nx = Number(x) || 0, ny = Number(y) || 0;
      const v = Math.max(nx, ny);
      if (isFinite(v) && v >= 0 && v < 1e9) out[String(k).slice(0, 30)] = v;
    }
  });
  return out;
}

// 実績・称号・エサ・お題を合わせる
// 記録と実績は多いほう、エサ・お題・称号は最後に変えたほう(t が新しいほう)を残す
function mergeExtra_(a, b) {
  a = a || {}; b = b || {};
  const ach = {};
  Array.from(new Set(Object.keys(a.ach || {}).concat(Object.keys(b.ach || {})))).slice(0, 200).forEach(k => {
    const x = a.ach && a.ach[k], y = b.ach && b.ach[k];
    ach[String(k).slice(0, 30)] = x && y ? Math.min(Number(x), Number(y)) || x : (x || y);
  });
  const ta = Number(a.t) || 0, tb = Number(b.t) || 0;
  const n = tb > ta ? b : a;
  return {
    stats: maxDeep_(a.stats, b.stats, 0),
    ach: ach,
    title: String(n.title || '').slice(0, 30),
    bait: Math.max(0, Math.min(9999, Number(n.bait) || 0)),
    mis: n.mis && typeof n.mis === 'object' ? n.mis : null,
    t: Math.max(ta, tb)
  };
}

// ---------- ログイン履歴:1人1日1行 ----------
// 日付・ニックネーム・はじめの時刻・最後の時刻・送信回数・図鑑の数・その日に釣った数・珍品の数・合計釣果
// ＋ プレイ時間(分)・投げた回数・逃げられた回数・空振り・釣り場別・仕掛け別(ゲームが送る1日分の記録)
const LOG = 'ログイン履歴';
function logSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(LOG);
  if (!s) {
    s = ss.insertSheet(LOG);
    s.appendRow(['日付', 'ニックネーム', 'はじめの時刻', '最後の時刻', '送信回数', '図鑑の数', 'その日に釣った数', '珍品の数', '合計釣果', '(その日のはじめの合計)', 'プレイ時間(分)', '投げた回数', '逃げられた回数', '空振り', '釣り場別', '仕掛け別']);
    s.setFrozenRows(1);
  }
  return s;
}
const SPN_ = { b: '防波堤', i: '磯', s: '砂浜', f: '船着場', m: 'ニトリ前' }, RGN_ = { S: 'サビキ', N: 'ちょい投げ', U: 'ウキ', L: 'ルアー' };
function cnts_(o, names) {
  return Object.keys(o || {}).filter(k => names[k]).map(k => names[k] + ' ' + (Number(o[k]) || 0)).join(' / ');
}
function logVisit_(name, found, extra, day) {
  try {
    const s = logSheet_(), now = new Date();
    const dayStr = day0_(now);
    const time = Utilities.formatDate(now, 'Asia/Tokyo', 'HH:mm');
    const st = (extra && extra.stats) || {};
    const total = Number(st.total) || 0;
    const cp = Object.keys(st.cp || {}).length;
    // 新しい行ほど下にあるので、最後の300行だけ探す
    const last = s.getLastRow(), from = Math.max(2, last - 299);
    let row = -1;
    if (last >= 2) {
      const v = s.getRange(from, 1, last - from + 1, 2).getDisplayValues();
      for (let i = v.length - 1; i >= 0; i--) {
        if (v[i][0] !== dayStr) break;
        if (v[i][1] === name) { row = from + i; break; }
      }
    }
    // ゲームが送る1日分の記録(その日のものだけ使う。複数のスマホなら大きいほう)
    const dd = day && typeof day === 'object' ? day : null;
    const today = Number(Utilities.formatDate(now, 'Asia/Tokyo', 'yyyyMMdd'));
    const ok = dd && Number(dd.d) === today;
    const num = v => Math.max(0, Math.min(1e7, Number(v) || 0));
    const play = ok ? Math.round(num(dd.ms) / 60000) : 0, castN = ok ? num(dd.cast) : 0, lostN = ok ? num(dd.lost) : 0, missN = ok ? num(dd.miss) : 0;
    const sp = ok ? cnts_(dd.sp, SPN_) : '', rg = ok ? cnts_(dd.rg, RGN_) : '';
    if (row < 0) {
      s.appendRow(["'" + day0_(now), name, "'" + time, "'" + time, 1, found, 0, cp, total, total, play, castN, lostN, missN, sp, rg]); // ' を付けて文字のまま保存(日付に自動変換させない)
    } else {
      const r = s.getRange(row, 1, 1, 16).getValues()[0];
      const first = Number(r[9]) || total;
      s.getRange(row, 4, 1, 13).setValues([["'" + time, (Number(r[4]) || 0) + 1, found, Math.max(0, total - first), cp, total, first,
        Math.max(play, Number(r[10]) || 0), Math.max(castN, Number(r[11]) || 0), Math.max(lostN, Number(r[12]) || 0), Math.max(missN, Number(r[13]) || 0),
        sp || r[14], rg || r[15]]]);
    }
  } catch (e) {}
}

function day0_(d) { return Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd'); }

// ---------- スマホの環境:前回と変わったときだけ1行追加 ----------
const ENV = '端末の記録';
function logEnv_(name, env) {
  try {
    if (!env || typeof env !== 'object') return;
    const t = v => String(v == null ? '' : v).slice(0, 300);
    const vals = [t(env.dev), t(env.os), t(env.br), t(env.scr), t(env.lang), t(env.tz), env.home ? 'はい' : 'いいえ', env.sensor ? 'あり' : 'なし', t(env.perm), env.ctrl === 'finger' ? '指だけ' : env.ctrl === 'shake' ? '振る' : t(env.ctrl), t(env.ua)];
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let s = ss.getSheetByName(ENV);
    if (!s) {
      s = ss.insertSheet(ENV);
      s.appendRow(['日時', 'ニックネーム', '端末', 'OS', 'ブラウザ', '画面', '言語', 'タイムゾーン', 'ホーム画面から', 'センサー', 'センサー許可', '操作', 'UserAgent']);
      s.setFrozenRows(1);
    }
    // その人の最新の記録と比べて、同じなら何もしない
    const last = s.getLastRow(), from = Math.max(2, last - 499);
    if (last >= 2) {
      const v = s.getRange(from, 2, last - from + 1, 12).getDisplayValues();
      for (let i = v.length - 1; i >= 0; i--) {
        if (v[i][0] !== name) continue;
        if (v[i].slice(1).join('\t') === vals.join('\t')) return;
        break;
      }
    }
    s.appendRow(["'" + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm'), name].concat(vals));
  } catch (e) {}
}

// ---------- 管理用ダッシュボード(パスワードが合ったときだけデータを返す) ----------
// パスワードそのものはコードに書かない。ソルト付きのハッシュだけを置く(公開している ranking-gas.js では空にしてある)
const ADMIN_SALT = 'furifuri-admin-v1';
const ADMIN_HASH = ''; // デプロイ先のGASにだけ値を入れる
function adminOk_(pass) {
  if (!ADMIN_HASH) return false;
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('admin_fail') || 0);
  if (fails >= 20) return false; // 10分で20回まちがえたら、しばらく受け付けない
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, ADMIN_SALT + String(pass || ''), Utilities.Charset.UTF_8);
  const hex = bytes.map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
  if (hex === ADMIN_HASH) return true;
  cache.put('admin_fail', String(fails + 1), 600);
  return false;
}
function adminData_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ps = sheet_('2').getDataRange().getValues().slice(1).filter(r => r[0]).map(r => {
    let x = {};
    try { x = JSON.parse(r[6] || '{}'); } catch (e) {}
    const st = x.stats || {};
    return { name: String(r[0]), found: Number(r[1]) || 0, nushi: Number(r[2]) || 0,
      updated: r[5] ? Utilities.formatDate(new Date(r[5]), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm') : '',
      last: r[7] ? Utilities.formatDate(new Date(r[7]), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm') : '',
      total: Number(st.total) || 0, cp: Object.keys(st.cp || {}).length, maxR: Number(st.maxR) || 0,
      ach: Object.keys(x.ach || {}).length, title: String(x.title || ''), days: Number(st.days) || 0 };
  });
  const lg = ss.getSheetByName(LOG), ev = ss.getSheetByName(ENV);
  let log = [];
  if (lg && lg.getLastRow() > 1) {
    const n = lg.getLastRow() - 1, from = Math.max(2, lg.getLastRow() - 3000 + 1);
    log = lg.getRange(from, 1, lg.getLastRow() - from + 1, 16).getDisplayValues();
  }
  const env = ev && ev.getLastRow() > 1 ? ev.getRange(2, 1, ev.getLastRow() - 1, 13).getDisplayValues() : [];
  return { players: ps, log: log, env: env, at: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm') };
}

function readExtra_(s, row) {
  try { return JSON.parse(s.getRange(row, 7).getValue() || '{}'); } catch (e) { return {}; }
}

// ランキングを読む
function doGet(e) {
  const rows = sheet_(e && e.parameter && e.parameter.gen).getDataRange().getValues().slice(1);
  const out = rows.filter(r => r[0]).map(r => {
    let best = {};
    try { best = JSON.parse(r[3] || '{}'); } catch (e) {}
    let title = '';
    try { const x = JSON.parse(r[6] || '{}'); if (x.title && x.ach && x.ach[x.title]) title = String(x.title); } catch (e) {}
    return { name: String(r[0]), found: Number(r[1]) || 0, nushi: Number(r[2]) || 0, best: best, title: title };
  });
  return json_(out);
}

// ログイン・記録の保存
// action: 'sync' = 手元の記録と合わせて保存し、合わせた結果を返す / 'load' = 保存済みの記録を返すだけ
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false }); }
  if (d && d.action === 'admin') return json_(adminOk_(d.pass) ? { ok: true, data: adminData_() } : { ok: false });
  const name = norm_(d && d.name);
  if (!name) return json_({ ok: false });

  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const s = sheet_(d.gen);
    const last = s.getLastRow();
    const names = last > 1 ? s.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : [];
    const i = names.indexOf(name);
    let saved = {}, savedX = {};
    if (i >= 0) { try { saved = JSON.parse(s.getRange(i + 2, 5).getValue() || '{}'); } catch (err) {} savedX = readExtra_(s, i + 2); }

    if (d.action === 'load') { logVisit_(name, Object.keys(saved).length, savedX, d.day); logEnv_(name, d.env); return json_({ ok: true, save: saved, extra: savedX }); }

    // 古いゲーム(extra を送らない)からの保存では、その他の記録をそのまま残す
    const extra = d.extra && typeof d.extra === 'object' ? mergeExtra_(savedX, d.extra) : savedX;
    let xs = JSON.stringify(extra);
    if (xs.length > 40000) xs = JSON.stringify(savedX);

    const merged = merge_(saved, d.save || {});
    const best = {};
    let nushi = 0;
    Object.keys(merged).forEach(k => { best[k] = merged[k].best; if (merged[k].nushi) nushi++; });
    const row = [name, Object.keys(merged).length, nushi, JSON.stringify(best), JSON.stringify(merged), new Date(), xs, new Date()];
    if (i >= 0) s.getRange(i + 2, 1, 1, row.length).setValues([row]);
    else s.appendRow(row);
    logVisit_(name, Object.keys(merged).length, extra, d.day);
    logEnv_(name, d.env);
    return json_({ ok: true, save: merged, extra: JSON.parse(xs) });
  } finally {
    lock.releaseLock();
  }
}
