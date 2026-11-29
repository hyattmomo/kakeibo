// 桃nuts + 本体
// 設定は config.js で行います。このファイルは書き換えなくて大丈夫です。
import * as CONFIG from './config.js';
import { buildXlsx, S, col, dateSerial } from './xlsx.js';
import { Character } from './character.js';

const { firebaseConfig, MEMBERS } = CONFIG;
const APP_NAME = '桃nuts +';
const FB = '12.19.0'; // Firebase JavaScript SDK のバージョン
const GS = (name) => `https://www.gstatic.com/firebasejs/${FB}/${name}.js`;
const AI_MODEL = (typeof CONFIG.AI_MODEL === 'string' && CONFIG.AI_MODEL.trim()) || 'gemini-4-hydrogen';
const SITE_KEY = typeof CONFIG.RECAPTCHA_SITE_KEY === 'string' ? CONFIG.RECAPTCHA_SITE_KEY.trim() : '';
const DEFAULT_CATS = ['家賃', '電気代', '水道代', 'ガス代', '食費', '外食費', '日用品', '娯楽費', '交通費', '医療費', 'ご褒費', 'その他'];
const ALIASES = { 'ご褒美費': 'ご褒費' }; // 前の名前で記録したものも新しい項目として扱う
const CATS = Array.isArray(CONFIG.CATEGORIES) && CONFIG.CATEGORIES.length
  ? [...new Set(CONFIG.CATEGORIES.map((c) => String(c).trim()).filter(Boolean))]
  : DEFAULT_CATS;
const OTHER = CATS.includes('その他') ? 'その他' : CATS[CATS.length - 1];
const FIXED = ['家賃'].filter((c) => CATS.includes(c)); // 「先月の分をコピー」の対象
const RENT = CATS.includes('家賃') ? '家賃' : null;
const PALETTE = ['#e8546b', '#f2a541', '#4aa3df', '#f07b3f', '#7cb342', '#c0ca33', '#26a69a', '#ab47bc', '#5c6bc0', '#ec407a', '#ffca28', '#9e9e9e'];
const colorOf = (c) => (c === OTHER ? '#9e9e9e' : PALETTE[CATS.indexOf(c) % (PALETTE.length - 1)]);
const WD = ['日', '月', '火', '水', '木', '金', '土'];
const BILLS = ['家賃', '電気代', '水道代', 'ガス代']; // 月に1回払うもの（「昨日使いすぎ」の対象外）
const cleanBudgets = (o) => { const b = {}; if (o && typeof o === 'object') CATS.forEach((c) => { const v = Math.round(Number(o[c])); if (Number.isFinite(v) && v > 0) b[c] = v; }); return b; };
const DEFAULT_BUDGETS = cleanBudgets(CONFIG.BUDGETS);
const NAMES = { h: (MEMBERS && MEMBERS.h) || '隼人', n: (MEMBERS && MEMBERS.n) || '夏花' };

const $ = (s) => document.querySelector(s);
const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const yen = (n) => '¥' + Math.round(n).toLocaleString('ja-JP');
const pad = (n) => String(n).padStart(2, '0');
const today = () => { const d = new Date(); return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); };
const addM = (m, k) => { let y = Number(m.slice(0, 4)), mo = Number(m.slice(5, 7)) + k; while (mo < 1) { mo += 12; y--; } while (mo > 12) { mo -= 12; y++; } return y + '-' + pad(mo); };
const mLabel = (m) => m.slice(0, 4) + '年' + Number(m.slice(5, 7)) + '月';
const ls = { get(k) { try { return localStorage.getItem(k); } catch (e) { return null; } }, set(k, v) { try { localStorage.setItem(k, v); } catch (e) { /* 保存できなくても動く */ } } };
const nameOf = (k) => (k === 'h' ? NAMES.h : k === 'n' ? NAMES.n : '');
const ini = (k) => (nameOf(k) || '?').slice(0, 1);
const isNative = () => !!(window.Capacitor && window.Capacitor.isNativePlatform && window.Capacitor.isNativePlatform());

// その月の平均を出すときの日数（今月は今日まで、過去の月はその月の日数、未来の月は0）
function daysOf(m) {
  const t = today(), tm = t.slice(0, 7);
  if (m > tm) return 0;
  if (m === tm) return Number(t.slice(8, 10));
  return new Date(Number(m.slice(0, 4)), Number(m.slice(5, 7)), 0).getDate();
}

let F = null, fbApp = null, auth = null, db = null, user = null, me = null;
let cur = today().slice(0, 7), entries = [], budgets = { ...DEFAULT_BUDGETS };
let unsubs = [], entUnsub = null, started = false, initialLoad = true;
let editing = null, confirmDel = false, filter = 'all';
let toastTimer = null, toastFn = null;
const sel = { cat: ls.get('kb-cat') || '食費' };
if (!CATS.includes(sel.cat)) sel.cat = CATS.includes('食費') ? '食費' : CATS[0];

function screen(id) { ['boot', 'message', 'login', 'pick', 'app'].forEach((s) => { $('#' + s).hidden = s !== id; }); }
function message(title, html, withLogout) { $('#mTitle').textContent = title; $('#mBody').innerHTML = html; $('#mLogout').hidden = !withLogout; screen('message'); }
const setNote = (t) => { $('#note').textContent = t; };

function toast(msg, action, ms) {
  const t = $('#toast'); $('#tmsg').textContent = msg;
  const b = $('#tbtn'); toastFn = action ? action[1] : null; b.hidden = !action; if (action) b.textContent = action[0];
  t.classList.remove('off'); clearTimeout(toastTimer);
  toastTimer = setTimeout(() => t.classList.add('off'), ms || (action ? 6000 : 3000));
}
$('#tbtn').addEventListener('click', () => { const fn = toastFn; toastFn = null; $('#toast').classList.add('off'); if (fn) fn(); });

// ---------- 起動 ----------
window.__kakeiboBooted = true;
if (!firebaseConfig || !firebaseConfig.apiKey || /ここに/.test(firebaseConfig.apiKey)) {
  message('設定がまだです', 'docs フォルダの <code>config.js</code> に、Firebaseの設定（firebaseConfig）を貼り付けてください。', false);
} else {
  start();
}
if ('serviceWorker' in navigator && location.protocol === 'https:' && !isNative()) {
  navigator.serviceWorker.register('sw.js').catch(() => {});
}

async function start() {
  let mApp, mAuth, mFs;
  try {
    [mApp, mAuth, mFs] = await Promise.all([import(GS('firebase-app')), import(GS('firebase-auth')), import(GS('firebase-firestore'))]);
  } catch (e) {
    message('つながりません', 'Firebaseを読み込めませんでした。ネットにつながっているか確かめて、開き直してください。', false);
    return;
  }
  F = { ...mAuth, ...mFs };
  fbApp = mApp.initializeApp(firebaseConfig);
  auth = mAuth.initializeAuth(fbApp, { persistence: [mAuth.indexedDBLocalPersistence, mAuth.browserLocalPersistence] });
  try {
    db = mFs.initializeFirestore(fbApp, { localCache: mFs.persistentLocalCache({ tabManager: mFs.persistentMultipleTabManager() }) });
  } catch (e) {
    db = mFs.initializeFirestore(fbApp, { localCache: mFs.memoryLocalCache() });
  }
  mAuth.onAuthStateChanged(auth, onUser);
}

function stopAll() {
  unsubs.forEach((u) => u()); unsubs = [];
  if (entUnsub) { entUnsub(); entUnsub = null; }
  started = false; me = null; entries = [];
}

function onUser(u) {
  stopAll();
  user = u;
  if (!u) { screen('login'); return; }
  screen('boot');
  unsubs.push(F.onSnapshot(F.doc(db, 'users', u.uid), (s) => {
    const k = s.exists() ? (s.data() || {}).key : null;
    me = k === 'h' || k === 'n' ? k : null;
    if (!me) { renderPick(); screen('pick'); return; }
    if (!started) {
      started = true; sub();
      unsubs.push(F.onSnapshot(F.doc(db, 'settings', 'budgets'), (b) => {
        budgets = b.exists() ? cleanBudgets((b.data() || {}).v) : { ...DEFAULT_BUDGETS };
        renderBudgets(false); renderBuddy();
      }, () => {}));
    }
    screen('app'); render();
  }, dataError));
}

function dataError(err) {
  if (err && err.code === 'permission-denied') {
    message('まだ使えません', 'このアカウントには家計簿を見る権限がありません。Firestoreのルールに、二人のUIDが正しく入っているか確かめてください。<br><br>このアカウントのUID：<br><code>' + esc(user ? user.uid : '') + '</code>', true);
  } else {
    setNote('データを読み込めませんでした。開き直してください。（' + esc(err && err.code ? err.code : 'error') + '）');
  }
}

function clean(d) {
  const x = d.data() || {}; const amt = Math.round(Number(x.amt));
  if (!Number.isFinite(amt) || amt <= 0) return null;
  const date = typeof x.date === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(x.date) ? x.date : null;
  if (!date) return null;
  const k = (v) => (v === 'h' || v === 'n' ? v : null);
  const cat = ALIASES[x.cat] || x.cat;
  return { id: d.id, date, month: date.slice(0, 7), cat: CATS.includes(cat) ? cat : OTHER, amt,
    memo: typeof x.memo === 'string' ? x.memo.slice(0, 60) : '', payer: k(x.payer), by: k(x.by), eb: k(x.eb), ts: Number(x.ts) || 0 };
}

function sub() {
  if (!db || !F) return;
  if (entUnsub) entUnsub();
  initialLoad = true;
  const q = F.query(F.collection(db, 'entries'), F.where('month', '>=', addM(cur, -1)), F.where('month', '<=', cur));
  entUnsub = F.onSnapshot(q, (s) => {
    entries = s.docs.map(clean).filter(Boolean);
    if (!initialLoad) {
      s.docChanges().forEach((ch) => {
        if (ch.type !== 'added' || ch.doc.metadata.hasPendingWrites) return;
        const x = clean(ch.doc);
        if (x && x.by && x.by !== me && Date.now() - x.ts < 120000) toast(nameOf(x.by) + 'が「' + x.cat + ' ' + yen(x.amt) + '」を記録しました');
      });
    }
    initialLoad = false;
    setNote('');
    render();
  }, dataError);
}

// ---------- 画面の描画 ----------
const monthEntries = (m) => entries.filter((x) => x.month === m);
const sumOf = (xs) => xs.reduce((s, x) => s + x.amt, 0);

function renderHeader() {
  $('#mlab').textContent = mLabel(cur);
  const T = sumOf(monthEntries(cur)), days = daysOf(cur);
  $('#tot').textContent = yen(T);
  $('#split').textContent = T && days ? '1日あたり ' + yen(T / days) + '　1週あたり ' + yen(T / days * 7) : 'この月の支出はまだありません';
}

function renderAdd() {
  document.querySelectorAll('#pay2 .pay').forEach((b) => { b.querySelector('span').textContent = nameOf(b.dataset.pay) + ' 支払い'; });
  $('#cats').innerHTML = CATS.map((c) => '<button type="button" class="chip" data-cat="' + esc(c) + '" aria-pressed="' + (c === sel.cat) + '">' + esc(c) + '</button>').join('');
}

function fixedSource() {
  if (monthEntries(cur).some((x) => FIXED.includes(x.cat))) return [];
  return monthEntries(addM(cur, -1)).filter((x) => FIXED.includes(x.cat));
}

function renderList() {
  $('#filter').innerHTML = '<button type="button" class="all" data-f="all" aria-pressed="' + (filter === 'all') + '">ふたりとも</button>' +
    ['h', 'n'].map((k) => '<button type="button" data-f="' + k + '" aria-pressed="' + (filter === k) + '"><span class="av sm ' + k + ' r">' + esc(ini(k)) + '</span>' + esc(nameOf(k)) + '</button>').join('');
  const src = fixedSource();
  $('#fixedBox').innerHTML = src.length ? '<div class="banner"><span>先月の固定費（' + esc([...new Set(src.map((x) => x.cat))].join('・')) + '）を今月にコピーできます</span><button class="ghost" id="copyFixed" type="button">' + src.length + '件コピー</button></div>' : '';
  const m = monthEntries(cur).filter((x) => filter === 'all' || x.by === filter).sort((p, q) => q.date.localeCompare(p.date) || q.ts - p.ts);
  if (!m.length) {
    $('#list').innerHTML = '<p class="empty">' + esc(mLabel(cur)) + (filter === 'all' ? 'の記録はまだありません。<br>「記録」から追加すると、ふたりのスマホに同時に反映されます。' : 'に' + esc(nameOf(filter)) + 'が記入した記録はありません。') + '</p>';
    return;
  }
  const days = [...new Set(m.map((x) => x.date))];
  $('#list').innerHTML = days.map((d) => {
    const rows = m.filter((x) => x.date === d), dt = new Date(d + 'T00:00:00');
    return '<div class="day"><span>' + Number(d.slice(5, 7)) + '月' + Number(d.slice(8)) + '日（' + WD[dt.getDay()] + '）</span><span>' + yen(sumOf(rows)) + '</span></div><ul class="list">' +
      rows.map((x) => {
        const who = x.by ? nameOf(x.by) + 'が記入' : '記入者不明';
        const edited = x.eb && x.eb !== x.by ? '・' + nameOf(x.eb) + 'が編集' : '';
        return '<li><button class="row" data-id="' + esc(x.id) + '" aria-label="' + esc(who) + '"><span class="av r ' + (x.by || '') + '">' + esc(x.by ? ini(x.by) : '?') + '</span>' +
          '<span class="mid"><span class="memo">' + esc(x.memo || x.cat) + '</span><small><i class="dot" style="background:' + colorOf(x.cat) + '"></i>' + esc(x.cat) + (x.payer ? '・' + esc(nameOf(x.payer)) + ' 支払い' : '') + '</small><small>' + esc(who + edited) + '</small></span>' +
          '<span class="v r">' + yen(x.amt) + '</span></button></li>';
      }).join('') + '</ul>';
  }).join('');
}

function pieSvg(parts, total) {
  const R = 96, r = 58, C = 100;
  const pt = (a, rad) => [C + rad * Math.sin(a), C - rad * Math.cos(a)];
  let a0 = 0;
  const paths = parts.map(([c, v]) => {
    const a1 = a0 + (v / total) * Math.PI * 2;
    let d;
    if (parts.length === 1) {
      d = `M${C} ${C - R}A${R} ${R} 0 1 1 ${C - 0.01} ${C - R}ZM${C} ${C - r}A${r} ${r} 0 1 0 ${C + 0.01} ${C - r}Z`;
    } else {
      const big = a1 - a0 > Math.PI ? 1 : 0;
      const [x0, y0] = pt(a0, R), [x1, y1] = pt(a1, R), [x2, y2] = pt(a1, r), [x3, y3] = pt(a0, r);
      d = `M${x0.toFixed(2)} ${y0.toFixed(2)}A${R} ${R} 0 ${big} 1 ${x1.toFixed(2)} ${y1.toFixed(2)}L${x2.toFixed(2)} ${y2.toFixed(2)}A${r} ${r} 0 ${big} 0 ${x3.toFixed(2)} ${y3.toFixed(2)}Z`;
    }
    a0 = a1;
    return '<path d="' + d + '" fill="' + colorOf(c) + '" fill-rule="evenodd" stroke="var(--bg)" stroke-width="1.5"><title>' + esc(c) + ' ' + yen(v) + '</title></path>';
  }).join('');
  return '<svg viewBox="0 0 200 200" role="img" aria-label="項目の割合の円グラフ">' + paths + '</svg>';
}

function renderSum() {
  const m = monthEntries(cur), T = sumOf(m), days = daysOf(cur);
  const rent = RENT ? sumOf(m.filter((x) => x.cat === RENT)) : 0;
  if (T && days) {
    const last = cur === today().slice(0, 7) ? Number(today().slice(8, 10)) : days;
    $('#avg').innerHTML = '<div><small>1日あたり</small><b class="r">' + yen(T / days) + '</b></div><div><small>1週あたり</small><b class="r">' + yen(T / days * 7) + '</b></div>';
    $('#avgNote').textContent = Number(cur.slice(5, 7)) + '月1日〜' + last + '日の' + days + '日分で計算しています。' +
      (rent ? RENT + 'をのぞくと、1日あたり ' + yen((T - rent) / days) + '・1週あたり ' + yen((T - rent) / days * 7) + 'です。' : '');
  } else {
    $('#avg').innerHTML = '<div><small>1日あたり</small><b class="r">-</b></div><div><small>1週あたり</small><b class="r">-</b></div>';
    $('#avgNote').textContent = days ? '記録すると、この月の平均が出ます。' : 'まだ始まっていない月です。';
  }
  const parts = CATS.map((c) => [c, sumOf(m.filter((x) => x.cat === c))]).filter((x) => x[1] > 0).sort((p, q) => q[1] - p[1]);
  if (!parts.length) {
    $('#pie').innerHTML = '<p class="empty">記録すると、項目ごとの割合が円グラフで出ます。</p>';
    $('#pieList').innerHTML = '';
    return;
  }
  $('#pie').innerHTML = '<div class="donut">' + pieSvg(parts, T) + '<div class="mid-label"><small>合計</small><b class="r">' + yen(T) + '</b></div></div>';
  $('#pieList').innerHTML = parts.map(([c, v]) => '<li><i class="sw" style="background:' + colorOf(c) + '"></i><span class="nm">' + esc(c) + '</span><span class="v r">' + yen(v) + '</span><span class="p">' + (v / T * 100).toFixed(1) + '%</span></li>').join('');
}

function renderSet() {
  renderBudgets(false);
  $('#meSeg').innerHTML = ['h', 'n'].map((k) => '<button type="button" data-me="' + k + '" aria-pressed="' + (k === me) + '"><span class="av sm r ' + k + '">' + esc(ini(k)) + '</span>' + esc(nameOf(k)) + '</button>').join('');
  $('#acct').textContent = user && user.email ? user.email + ' でログイン中' : '';
  $('#expMonth').textContent = mLabel(cur) + 'の分';
}
function renderPick() {
  $('#pickBtns').innerHTML = ['h', 'n'].map((k) => '<button type="button" data-me="' + k + '"><span class="av r ' + k + '">' + esc(ini(k)) + '</span><span class="r">' + esc(nameOf(k)) + '</span></button>').join('');
}
function render() { if (!me) return; renderHeader(); renderAdd(); renderList(); renderSum(); renderSet(); renderBuddy(); }

// ---------- 月の目安 ----------
function renderBudgets(force) {
  const box = $('#budgets');
  if (!force && box.contains(document.activeElement)) return;
  box.innerHTML = CATS.map((c) => '<label><span>' + esc(c) + '</span><input inputmode="numeric" data-b="' + esc(c) + '" value="' + (budgets[c] ? budgets[c].toLocaleString('ja-JP') : '') + '" placeholder="なし" aria-label="' + esc(c) + 'の月の目安"><span>円</span></label>').join('');
}
$('#budgets').addEventListener('input', (e) => {
  const t = e.target.closest('input[data-b]'); if (!t) return;
  const d = t.value.replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0)).replace(/\D/g, '').replace(/^0+/, '').slice(0, 8);
  t.value = d ? Number(d).toLocaleString('ja-JP') : '';
});
$('#bf').addEventListener('submit', (e) => {
  e.preventDefault(); if (!db) return;
  const v = {};
  document.querySelectorAll('#budgets input[data-b]').forEach((i) => { const n = parseInt(i.value.replace(/\D/g, ''), 10); if (n > 0) v[i.dataset.b] = n; });
  budgets = v;
  F.setDoc(F.doc(db, 'settings', 'budgets'), { v }).catch(writeError);
  document.activeElement && document.activeElement.blur();
  toast('月の目安を保存しました'); renderBuddy();
});

// ---------- キャラクターのひと言 ----------
const round100 = (n) => Math.round(n / 100) * 100;
function buildAdvice() {
  const tm = today().slice(0, 7), out = [];
  const m = monthEntries(cur), T = sumOf(m);
  const catSum = (xs, c) => sumOf(xs.filter((x) => x.cat === c));
  const top = CATS.filter((c) => c !== RENT).map((c) => [c, catSum(m, c)]).filter((x) => x[1] > 0).sort((p, q) => q[1] - p[1])[0];
  if (cur > tm) return [{ id: 'future', text: 'まだ先の月だよ。今月の画面に戻ってね', mood: 'info' }];
  if (cur < tm) { // 過ぎた月のふりかえり
    const mo = Number(cur.slice(5, 7));
    if (!T) return [{ id: 'past-none', text: mo + '月の記録はないみたい', mood: 'info' }];
    out.push({ id: 'past-total', text: mo + '月は合計 ' + yen(T) + ' だったよ', mood: 'info' });
    const over = Object.keys(budgets).map((c) => [c, catSum(m, c) - budgets[c]]).filter((x) => x[1] > 0).sort((p, q) => q[1] - p[1]);
    over.slice(0, 2).forEach(([c, v]) => out.push({ id: 'past-over:' + c, text: mo + '月の' + c + 'は、目安より ' + yen(v) + ' オーバーしてたね', mood: 'warn' }));
    if (!over.length && Object.keys(budgets).length) out.push({ id: 'past-ok', text: 'どの項目も目安の中に収まってたよ。えらい！', mood: 'good' });
    if (top) out.push({ id: 'past-top', text: 'いちばん使ったのは' + top[0] + '（' + yen(top[1]) + '）だったよ', mood: 'info' });
    return out;
  }
  // 今月
  const d = Number(today().slice(8, 10)), dim = new Date(Number(cur.slice(0, 4)), Number(cur.slice(5, 7)), 0).getDate(), left = dim - d;
  if (!T) out.push({ id: 'empty', text: '今月はまだ記録がないよ。まずは今日の支出から入れてみよう！', mood: 'info' });
  const warns = [], goods = [];
  Object.keys(budgets).forEach((c) => {
    const B = budgets[c], S = catSum(m, c);
    if (S > B) warns.push([S / B, { id: 'over:' + c, text: '今月の' + c + '、もう目安の ' + yen(B) + ' を超えちゃった…（今 ' + yen(S) + '）' + (left > 0 ? '。残り' + left + '日はひかえめにしよう' : ''), mood: 'warn' }]);
    else if (d >= 5 && S > 0 && S / d * dim > B * 1.05) warns.push([S / d * dim / B, { id: 'pace:' + c, text: 'このペースだと、今月の' + c + 'は ' + yen(round100(S / d * dim)) + ' くらいになりそう。' + yen(B) + ' を超えそうだから抑えた方がいいね', mood: 'warn' }]);
    else if (d >= 10 && S > 0 && S / d * dim <= B * 0.8) goods.push({ id: 'good:' + c, text: c + 'は目安の ' + Math.round(S / B * 100) + '% だよ。いい感じ！', mood: 'good' });
  });
  warns.sort((p, q) => q[0] - p[0]).slice(0, 3).forEach((w) => out.push(w[1]));
  // 昨日の使いすぎ
  const yd = new Date(); yd.setDate(yd.getDate() - 1);
  const yKey = yd.getFullYear() + '-' + pad(yd.getMonth() + 1) + '-' + pad(yd.getDate());
  const yList = entries.filter((x) => x.date === yKey);
  CATS.filter((c) => !BILLS.includes(c)).forEach((c) => {
    const yS = catSum(yList, c); if (!yS) return;
    const dimY = new Date(yd.getFullYear(), yd.getMonth() + 1, 0).getDate();
    let limit;
    if (budgets[c]) limit = Math.max(budgets[c] / dimY * 2, 1500);
    else {
      const rest = m.filter((x) => x.cat === c && x.date !== yKey), days = Math.max(1, d - 1);
      limit = rest.length >= 3 ? Math.max(sumOf(rest) / days * 3, 3000) : Infinity;
    }
    if (yS >= limit) out.push({ id: 'yday:' + c, text: '昨日は' + c + 'が ' + yen(yS) + ' で、ちょっと使いすぎたかも。今日はおさえよう', mood: 'warn' });
  });
  if (T && !m.some((x) => x.date === today())) out.push({ id: 'today', text: '今日の分はもう記録した？ レシートがあれば「撮る」で読み取れるよ', mood: 'info' });
  if (d <= 3) {
    const prev = monthEntries(addM(cur, -1));
    if (prev.length) out.push({ id: 'prev', text: Number(addM(cur, -1).slice(5, 7)) + '月は合計 ' + yen(sumOf(prev)) + ' だったよ。今月もいっしょにがんばろう', mood: 'info' });
  }
  if (top && T) out.push({ id: 'top', text: '今月いちばん使ってるのは' + top[0] + '（' + yen(top[1]) + '）だよ', mood: 'info' });
  goods.slice(0, 2).forEach((g) => out.push(g));
  if (!warns.length && T && d >= 7 && Object.keys(budgets).length) out.push({ id: 'allgood', text: '今のところ、目安の中でやりくりできてるよ。この調子！', mood: 'good' });
  if (!out.length) out.push({ id: 'total', text: '今月はここまでで合計 ' + yen(T) + ' だよ', mood: 'info' });
  return out;
}

const MOOD_MOTION = { warn: 'worry', good: 'happy', info: 'nod' };
const TAP_MOTIONS = ['hop', 'happy', 'spin', 'nod'];
const AWAY_MS = 60 * 1000; // これ以上ほかのアプリに行っていたら「開き直した」とみなす
let picked = {}, shownKey = '', buddyShown = false, hiddenAt = 0;
const character = new Character($('#figure'), { onTap: () => character.play(TAP_MOTIONS[Math.floor(Math.random() * TAP_MOTIONS.length)]) });
if (typeof CONFIG.CHARACTER_IMAGE === 'string' && CONFIG.CHARACTER_IMAGE.trim()) $('#charaImg').src = CONFIG.CHARACTER_IMAGE.trim();
function showAdvice(a, motion) {
  const b = $('#bubble'); b.classList.remove('warn', 'good'); if (a.mood !== 'info') b.classList.add(a.mood);
  $('#bubbleText').textContent = a.text;
  if (b.animate && !(window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches)) b.animate([{ opacity: 0, transform: 'translateY(4px)' }, { opacity: 1, transform: 'none' }], { duration: 260, easing: 'ease-out' });
  if (motion) character.play(motion);
}
// アプリを開いたときに候補からランダムに1つ選ぶ。開いているあいだは同じひと言のまま
// （記録して金額が変わったら数字だけ更新。当てはまらなくなったひと言だけ選び直す）
function renderBuddy() {
  if (!me) return;
  const list = buildAdvice();
  let a = list.find((x) => x.id === picked[cur]), motion = null;
  if (!a) {
    a = list[Math.floor(Math.random() * list.length)];
    if (!a) return;
    picked[cur] = a.id;
    motion = buddyShown ? MOOD_MOTION[a.mood] : 'peek';
  }
  const key = cur + '|' + a.id + '|' + a.text;
  if (key === shownKey) return;
  shownKey = key; buddyShown = true;
  showAdvice(a, motion);
}
function reopened() {
  const away = hiddenAt ? Date.now() - hiddenAt : 0; hiddenAt = 0;
  if (away < AWAY_MS) return;
  picked = {}; shownKey = ''; buddyShown = false; renderBuddy();
}
const wentAway = () => { if (!hiddenAt) hiddenAt = Date.now(); };
document.addEventListener('visibilitychange', () => (document.hidden ? wentAway() : reopened()));
document.addEventListener('pause', wentAway); document.addEventListener('resume', reopened); // Androidアプリ版

// ---------- 操作 ----------
function show(v) {
  ['add', 'list', 'sum', 'set'].forEach((k) => { $('#v-' + k).hidden = k !== v; });
  document.querySelectorAll('nav button').forEach((b) => { if (b.dataset.v === v) b.setAttribute('aria-current', 'page'); else b.removeAttribute('aria-current'); });
  $('#main').scrollTop = 0;
}
document.querySelector('nav').addEventListener('click', (e) => { const b = e.target.closest('button[data-v]'); if (b) show(b.dataset.v); });
$('#prev').addEventListener('click', () => { cur = addM(cur, -1); render(); sub(); });
$('#next').addEventListener('click', () => { cur = addM(cur, 1); render(); sub(); });

$('#lf').addEventListener('submit', async (e) => {
  e.preventDefault();
  if (!F || !auth) return;
  const btn = $('#lbtn'); btn.disabled = true; $('#lerr').textContent = '';
  try {
    await F.signInWithEmailAndPassword(auth, $('#email').value.trim(), $('#pw').value);
    $('#pw').value = '';
  } catch (err) {
    const c = (err && err.code) || '';
    $('#lerr').textContent =
      /invalid-credential|wrong-password|user-not-found|invalid-email|invalid-login/.test(c) ? 'メールアドレスかパスワードが違います' :
      /too-many-requests/.test(c) ? '失敗が続いたので一時的に止まっています。少し待ってからもう一度どうぞ' :
      /network-request-failed/.test(c) ? '通信できません。ネットにつながっているか確かめてください' :
      /api-key/.test(c) ? 'config.js のFirebase設定が正しくありません' :
      /operation-not-allowed/.test(c) ? 'Firebaseで「メール/パスワード」のログインが有効になっていません' :
      'ログインできませんでした（' + c + '）';
  }
  btn.disabled = false;
});
const doLogout = () => { if (F && auth) F.signOut(auth); };
$('#logout').addEventListener('click', doLogout);
$('#mLogout').addEventListener('click', doLogout);

function setMe(k) {
  if (!user || !db) return;
  F.setDoc(F.doc(db, 'users', user.uid), { key: k }).catch(writeError);
}
$('#pickBtns').addEventListener('click', (e) => { const b = e.target.closest('[data-me]'); if (b) setMe(b.dataset.me); });
$('#meSeg').addEventListener('click', (e) => { const b = e.target.closest('[data-me]'); if (b && b.dataset.me !== me) { setMe(b.dataset.me); toast(nameOf(b.dataset.me) + 'として使います'); } });

function writeError(err) {
  toast(err && err.code === 'permission-denied' ? '保存する権限がありません（ルールを確認）' : '保存できませんでした。もう一度どうぞ');
}

const amt = $('#amt');
const setAmt = (v) => { amt.value = v ? Number(v).toLocaleString('ja-JP') : ''; };
amt.addEventListener('input', () => {
  const d = amt.value.replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0)).replace(/\D/g, '').replace(/^0+/, '').slice(0, 9);
  setAmt(d);
});
$('#cats').addEventListener('click', (e) => { const b = e.target.closest('[data-cat]'); if (!b) return; sel.cat = b.dataset.cat; renderAdd(); });
$('#date').value = today();

function startEdit(id) {
  const x = entries.find((e) => e.id === id); if (!x) return;
  editing = id; confirmDel = false; sel.cat = x.cat;
  setAmt(x.amt); $('#date').value = x.date; $('#memo').value = x.memo;
  $('#editTitle').textContent = (x.by ? nameOf(x.by) + 'が記入した' : '') + '記録を編集中';
  $('#editbar').hidden = false; $('#del').textContent = '削除';
  document.querySelectorAll('#pay2 .pay').forEach((b) => b.classList.toggle('cur', b.dataset.pay === x.payer));
  renderAdd(); show('add');
}
function endEdit() {
  editing = null; confirmDel = false; amt.value = ''; $('#memo').value = ''; $('#date').value = today();
  $('#editbar').hidden = true; document.querySelectorAll('#pay2 .pay').forEach((b) => b.classList.remove('cur')); renderAdd();
}
$('#list').addEventListener('click', (e) => { const b = e.target.closest('[data-id]'); if (b) startEdit(b.dataset.id); });
$('#filter').addEventListener('click', (e) => { const b = e.target.closest('[data-f]'); if (!b) return; filter = b.dataset.f; renderList(); });
$('#cancelEdit').addEventListener('click', endEdit);
$('#del').addEventListener('click', () => {
  if (!editing || !db) return;
  if (!confirmDel) { confirmDel = true; $('#del').textContent = '本当に削除'; return; }
  const id = editing, old = entries.find((x) => x.id === id);
  F.deleteDoc(F.doc(db, 'entries', id)).catch(writeError);
  endEdit(); show('list');
  toast('削除しました', old ? ['元に戻す', () => {
    const { id: _id, ...rest } = old; const data = { ...rest };
    Object.keys(data).forEach((k) => { if (data[k] === null || data[k] === undefined) delete data[k]; });
    F.setDoc(F.doc(db, 'entries', id), data).then(() => {}, writeError); toast('元に戻しました');
  }] : null);
});

let pendingPay = null; // どちらの「支払い」ボタンで記録したか
$('#pay2').addEventListener('click', (e) => { const b = e.target.closest('[data-pay]'); if (b) pendingPay = b.dataset.pay; });
$('#f').addEventListener('submit', (e) => {
  e.preventDefault();
  if (!db || !me) return;
  const sb = e.submitter && e.submitter.dataset ? e.submitter.dataset.pay : null;
  const payer = sb === 'h' || sb === 'n' ? sb : pendingPay || me;
  pendingPay = null;
  const v = parseInt(amt.value.replace(/\D/g, ''), 10);
  if (!v) { toast('金額を入れてください'); amt.focus(); return; }
  const date = /^\d{4}-\d{2}-\d{2}$/.test($('#date').value) ? $('#date').value : today();
  const base = { date, month: date.slice(0, 7), cat: sel.cat, amt: v, payer, memo: $('#memo').value.trim().slice(0, 60) };
  if (editing) {
    const old = entries.find((x) => x.id === editing) || {};
    const data = { ...base, by: old.by || me, ts: old.ts || Date.now(), eb: me, ets: Date.now() };
    F.setDoc(F.doc(db, 'entries', editing), data).catch(writeError);
    endEdit(); toast(nameOf(payer) + ' 支払いで更新しました');
  } else {
    const ref = F.doc(F.collection(db, 'entries'));
    F.setDoc(ref, { ...base, by: me, ts: Date.now() }).catch(writeError);
    amt.value = ''; $('#memo').value = ''; $('#date').value = today();
    toast(nameOf(payer) + ' 支払いで ' + yen(v) + ' を記録しました', ['取り消す', () => { F.deleteDoc(ref).catch(writeError); toast('取り消しました'); }]);
  }
  ls.set('kb-cat', sel.cat);
  if (base.month !== cur) { cur = base.month; sub(); }
  render();
});

$('#fixedBox').addEventListener('click', (e) => {
  if (!e.target.closest('#copyFixed') || !db) return;
  const src = fixedSource(), last = new Date(Number(cur.slice(0, 4)), Number(cur.slice(5, 7)), 0).getDate();
  src.forEach((x) => {
    const date = cur + '-' + pad(Math.min(Number(x.date.slice(8)), last));
    const copy = { date, month: cur, cat: x.cat, amt: x.amt, memo: x.memo, by: me, ts: Date.now() };
    if (x.payer) copy.payer = x.payer;
    F.setDoc(F.doc(F.collection(db, 'entries')), copy).catch(writeError);
  });
  toast(src.length + '件コピーしました');
});

// ---------- レシートを読み取る（Gemini） ----------
let aiModel = null;
async function getAiModel() {
  if (aiModel) return aiModel;
  if (!SITE_KEY || /ここに/.test(SITE_KEY)) { const e = new Error('no-site-key'); e.code = 'kb/no-site-key'; throw e; }
  const [mAc, mAi] = await Promise.all([import(GS('firebase-app-check')), import(GS('firebase-ai'))]);
  mAc.initializeAppCheck(fbApp, { provider: new mAc.ReCaptchaV3Provider(SITE_KEY), isTokenAutoRefreshEnabled: true });
  const ai = mAi.getAI(fbApp, { backend: new mAi.GoogleAIBackend() });
  aiModel = mAi.getGenerativeModel(ai, { model: AI_MODEL, generationConfig: { responseMimeType: 'application/json', temperature: 0 } });
  return aiModel;
}

function shrinkImage(file) {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(file), img = new Image();
    img.onload = () => {
      const max = 1600, k = Math.min(1, max / Math.max(img.naturalWidth, img.naturalHeight));
      const c = document.createElement('canvas'); c.width = Math.round(img.naturalWidth * k); c.height = Math.round(img.naturalHeight * k);
      const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.drawImage(img, 0, 0, c.width, c.height);
      URL.revokeObjectURL(url);
      resolve(c.toDataURL('image/jpeg', 0.82).split(',')[1]);
    };
    img.onerror = () => { URL.revokeObjectURL(url); reject(new Error('image')); };
    img.src = url;
  });
}

function receiptPrompt() {
  return 'これは日本のお店のレシートの写真です。次のキーを持つJSONだけを返してください。\n' +
    '- "total": 支払った合計金額（税込、円、整数）。小計・お預かり・お釣り・ポイントではなく、「合計」「お会計」「お支払い」の金額。読めなければ null\n' +
    '- "date": 買った日（"YYYY-MM-DD"）。読めなければ null\n' +
    '- "store": お店の名前（短く）。読めなければ null\n' +
    '- "category": 次の中から最も合うもの1つ：' + CATS.join('、') + '\n' +
    'レシートでなければ、すべて null にしてください。';
}

function parseReceipt(text) {
  const s = String(text || '').replace(/```(?:json)?/g, '').trim();
  const j = JSON.parse(s.slice(s.indexOf('{'), s.lastIndexOf('}') + 1));
  const total = Math.round(Number(String(j.total == null ? '' : j.total).replace(/[^\d.]/g, '')));
  let date = typeof j.date === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(j.date) ? j.date : null;
  if (date) { // 先の日付や、1年以上前の日付は読み間違いとみなす
    const t = new Date(today() + 'T00:00:00'), d = new Date(date + 'T00:00:00');
    if (isNaN(d) || d - t > 86400000 || t - d > 366 * 86400000) date = null;
  }
  return {
    total: Number.isFinite(total) && total > 0 && total < 10000000 ? total : null,
    date,
    store: typeof j.store === 'string' ? j.store.trim().slice(0, 40) : '',
    category: CATS.includes(j.category) ? j.category : null,
  };
}

async function readReceipt(file) {
  if (!file || !fbApp) return;
  const box = $('#ocr'); box.classList.add('busy'); $('#ocrState').textContent = 'レシートを読み取っています…';
  try {
    const [data, model] = await Promise.all([shrinkImage(file), getAiModel()]);
    const res = await model.generateContent([receiptPrompt(), { inlineData: { data, mimeType: 'image/jpeg' } }]);
    const r = parseReceipt(res.response.text());
    if (!r.total) { toast('合計金額を読み取れませんでした。もう一度撮るか、手で入力してください', null, 5000); return; }
    setAmt(r.total);
    if (r.date) $('#date').value = r.date;
    if (r.category) { sel.cat = r.category; renderAdd(); }
    if (r.store && !$('#memo').value.trim()) $('#memo').value = r.store;
    toast('読み取りました。内容を確かめて、支払った人のボタンを押してください', null, 5000);
  } catch (err) {
    const msg = String((err && (err.code || err.message)) || '');
    toast(
      /no-site-key/.test(msg) ? 'config.js にreCAPTCHAのサイトキーが入っていません' :
      /app-check|appCheck|attestation|recaptcha/i.test(msg) ? 'アプリの確認（App Check）に失敗しました。手順書1-6を確かめてください' :
      /429|quota|exhausted|RESOURCE/i.test(msg) ? '今日の読み取り回数の上限に達しました。時間をおいてどうぞ' :
      /image/.test(msg) ? '写真を開けませんでした' :
      /JSON|Unexpected|token/i.test(msg) ? 'うまく読み取れませんでした。もう一度撮ってみてください' :
      '読み取れませんでした（' + msg.slice(0, 40) + '）', null, 5000);
  } finally {
    box.classList.remove('busy'); $('#ocrState').textContent = '';
  }
}
['#ocrCam', '#ocrPick'].forEach((id) => {
  $(id).addEventListener('change', (e) => { const f = e.target.files && e.target.files[0]; e.target.value = ''; readReceipt(f); });
});

// ---------- Excelに書き出す ----------
const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const slash = (d) => d.slice(0, 4) + '/' + Number(d.slice(5, 7)) + '/' + Number(d.slice(8, 10));

function makeWorkbook(list, label) {
  const rows = [...list].sort((p, q) => p.date.localeCompare(q.date) || p.ts - q.ts);
  const months = [...new Set(rows.map((x) => x.month))].sort();
  const stamp = label + '　書き出し日 ' + slash(today());

  // 明細
  const d = [[{ v: APP_NAME + '　明細', s: S.title }], [{ v: stamp, s: S.sub }], [],
    ['日付', '曜日', '項目', '金額', '支払った人', '記入した人', 'メモ'].map((v) => ({ v, s: S.head }))];
  rows.forEach((x) => d.push([{ v: dateSerial(x.date), s: S.date }, { v: WD[new Date(x.date + 'T00:00:00').getDay()], s: S.center },
    { v: x.cat, s: S.text }, { v: x.amt, s: S.yen }, { v: x.payer ? nameOf(x.payer) : '', s: S.center }, { v: x.by ? nameOf(x.by) : '', s: S.center }, { v: x.memo, s: S.text }]));
  const dLast = d.length;
  d.push([{ v: '合計', s: S.totLabel }, { s: S.totBlank }, { s: S.totBlank }, { v: sumOf(rows), f: rows.length ? `SUM(D5:D${dLast})` : '', s: S.totYen }, { s: S.totBlank }, { s: S.totBlank }, { s: S.totBlank }]);

  // 月別集計
  const m = [[{ v: APP_NAME + '　月別・項目別の支出', s: S.title }], [{ v: stamp, s: S.sub }], [],
    ['年月', ...CATS, '合計', '1日あたり', '1週あたり'].map((v) => ({ v, s: S.head }))];
  const lastCatCol = col(CATS.length);
  months.forEach((mo) => {
    const xs = rows.filter((x) => x.month === mo), ri = m.length + 1, T = sumOf(xs), days = daysOf(mo) || 1;
    m.push([{ v: mLabel(mo), s: S.text }, ...CATS.map((c) => ({ v: sumOf(xs.filter((x) => x.cat === c)), s: S.yen })),
      { v: T, f: `SUM(B${ri}:${lastCatCol}${ri})`, s: S.yenBold }, { v: Math.round(T / days), s: S.yen }, { v: Math.round(T / days * 7), s: S.yen }]);
  });
  const mLast = m.length;
  m.push([{ v: '合計', s: S.totLabel }, ...[...CATS, '合計'].map((c, i) => {
    const v = i === CATS.length ? sumOf(rows) : sumOf(rows.filter((x) => x.cat === c));
    return { v, f: months.length ? `SUM(${col(i + 1)}5:${col(i + 1)}${mLast})` : '', s: S.totYen };
  }), { s: S.totBlank }, { s: S.totBlank }]);

  const big = { 0: 26 };
  return buildXlsx([
    { name: '明細', widths: [12, 6, 11, 12, 11, 11, 40], rows: d, freezeRow: 4, filter: rows.length ? `A4:G${dLast}` : null, heights: big },
    { name: '月別集計', widths: [12, ...CATS.map((c) => Math.max(10, c.length * 2.4 + 2)), 13, 12, 12], rows: m, freezeRow: 4, freezeCol: 1, heights: big, landscape: true },
  ]);
}

function toBase64(bytes) {
  let s = '';
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(s);
}

async function saveFile(bytes, name) {
  if (isNative()) {
    const P = window.Capacitor.Plugins || {};
    if (!P.Filesystem || !P.Share) { toast('書き出しの部品が入っていません（手順書3章をやり直してください）'); return; }
    const res = await P.Filesystem.writeFile({ path: name, data: toBase64(bytes), directory: 'CACHE' });
    await P.Share.share({ title: name, files: [res.uri], dialogTitle: 'Excelファイルを保存・送信' });
    return;
  }
  const file = new File([bytes], name, { type: XLSX_TYPE });
  if (navigator.canShare && navigator.share) {
    let ok = false; try { ok = navigator.canShare({ files: [file] }); } catch (e) { ok = false; }
    if (ok) { await navigator.share({ files: [file], title: name }); return; }
  }
  const url = URL.createObjectURL(file), a = document.createElement('a');
  a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}

async function exportXlsx(scope, btn) {
  if (!db || !F) return;
  btn.disabled = true;
  try {
    let list, label, name;
    if (scope === 'month') {
      list = monthEntries(cur); label = mLabel(cur) + 'の分'; name = 'kakeibo_' + cur + '.xlsx';
    } else {
      toast('全期間の記録を集めています…');
      const s = await F.getDocs(F.collection(db, 'entries'));
      list = s.docs.map(clean).filter(Boolean); label = '全期間'; name = 'kakeibo_all_' + today() + '.xlsx';
    }
    if (!list.length) { toast('書き出す記録がありません'); return; }
    await saveFile(makeWorkbook(list, label), name);
    toast('Excelファイルを作りました（' + list.length + '件）');
  } catch (err) {
    const msg = String((err && (err.message || err.name)) || '');
    if (/AbortError|cancel/i.test(msg)) return; // 共有をやめただけ
    toast('書き出せませんでした（' + (msg || 'error').slice(0, 40) + '）');
  } finally {
    btn.disabled = false;
  }
}
$('#expMonth').addEventListener('click', (e) => exportXlsx('month', e.currentTarget));
$('#expAll').addEventListener('click', (e) => exportXlsx('all', e.currentTarget));
