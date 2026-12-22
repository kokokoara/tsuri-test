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

    if (d.action === 'load') return json_({ ok: true, save: saved, extra: savedX });

    // 古いゲーム(extra を送らない)からの保存では、その他の記録をそのまま残す
    const extra = d.extra && typeof d.extra === 'object' ? mergeExtra_(savedX, d.extra) : savedX;
    let xs = JSON.stringify(extra);
    if (xs.length > 40000) xs = JSON.stringify(savedX);

    const merged = merge_(saved, d.save || {});
    const best = {};
    let nushi = 0;
    Object.keys(merged).forEach(k => { best[k] = merged[k].best; if (merged[k].nushi) nushi++; });
    const row = [name, Object.keys(merged).length, nushi, JSON.stringify(best), JSON.stringify(merged), new Date(), xs];
    if (i >= 0) s.getRange(i + 2, 1, 1, row.length).setValues([row]);
    else s.appendRow(row);
    return json_({ ok: true, save: merged, extra: JSON.parse(xs) });
  } finally {
    lock.releaseLock();
  }
}
