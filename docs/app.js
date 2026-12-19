// 桃nuts+ 本体
// 設定は config.js で行います。このファイルは書き換えなくて大丈夫です。
import * as CONFIG from './config.js';
import { buildXlsx, S, col, dateSerial } from './xlsx.js';
import { Character } from './character.js';

const { firebaseConfig, MEMBERS } = CONFIG;
const APP_NAME = '桃nuts+';
// バージョン履歴（新しい順）。更新したらいちばん上に足す
const VERSIONS = [
  ['2.0.3', '2026/12/19', [
    '記録ページの液晶を、いちばん上（ヘッダーのすぐ下）に',
  ]],
  ['2.0.2', '2026/12/19', [
    '記録ページの電卓のキーを、画面の空いているぶん大きく（キャラクターの上下のすき間も詰めた）',
  ]],
  ['2.0.1', '2026/12/19', [
    '記録したときのお祝いの文字を、太いゴシック体でポンと弾む動きに',
    'お祝いの言葉が記録するたびに変わるように（たまにレアな言葉も）',
  ]],
  ['1.15.0', '2026/12/19', [
    '文字をゴシック体に',
    'ヘッダーをすっきり（プレミアムプランはアプリ名の上、月の矢印は小さな丸）。合計はヘッダーから集計へ',
    '記録ページを電卓風に（日付・カメラ・アルバム、メモ・種別、液晶、キーボード）',
    '種別はドラムを回して選ぶように（タップすると一覧からも選べる）',
    '支払った人は、このスマホを使う人で自動で決まるように',
    '金額がないまま記録すると、上に赤いエラーが出るように',
    '記録すると、キャラクターがお祝いしてくれるように',
    '設定に「テーマの色」（ピンク・ターコイズ・オレンジ・ブラック・ホワイト・ベージュ）',
  ]],
  ['1.14.1', '2026/12/05', ['文字を長押ししても、選択やコピーが出ないように（入力欄はそのまま）']],
  ['1.14.0', '2026/12/05', ['記録の削除を、ポップアップで確認するように', '収支に「貯まった額の合計」（期間をえらんで合計・月ごとのグラフと累計）']],
  ['1.13.1', '2026/12/04', ['読み取りに失敗したとき、原因（番号つき）が分かるように', '横にして縦に戻したときの画面の縮みをさらに対策']],
  ['1.13.0', '2026/12/04', ['読み取ったレシートの写真を保存して、明細から見られるように', '編集画面で写真の追加・差し替え・外すができるように']],
  ['1.12.1', '2026/12/04', ['レシートの読み取りを速く（AIの考える量を最小に・送る写真を軽く・準備を先にすませる）']],
  ['1.12.0', '2026/12/02', ['横にして縦に戻したとき、画面の比率がくずれるのを修正', 'プレミアムプランをタップするとポップアップが出るように（退会も…）']],
  ['1.11.3', '2026/12/02', ['＋ボタンへ行くとき、楕円が丸くなって＋の下に入って消えるように（＋のまわりにピンクを残さない）']],
  ['1.11.2', '2026/12/02', ['＋ボタンへ行くとき、楕円が丸にふくらんで＋のまわりの輪になるように']],
  ['1.11.1', '2026/12/02', ['＋ボタンへ行くときも、楕円がなめらかにすべって＋に吸いこまれるように']],
  ['1.11.0', '2026/12/02', ['下のボタンを押したとき、楕円がのびながらなめらかに動くように', '画面の切り替えをふわっと', '集計の「この月」を「今月」に', '下のボタンの「口座」を「収支」に']],
  ['1.10.2', '2026/12/02', ['設定の並びを「月の目安」「毎月の入金」「家賃の自動記録」の順に']],
  ['1.10.1', '2026/12/02', ['真ん中の＋ボタンの上が、画面の中身に隠れて欠けて見えるのを修正']],
  ['1.10.0', '2026/12/02', ['下のボタンを新しい形に（真ん中の大きな＋が記録）']],
  ['1.9.1', '2026/12/01', ['1週平均を「合計 ÷ 週の数」で出すように（月の初めに大きくなりすぎないように）']],
  ['1.9.0', '2026/12/01', ['「1日あたり」「1週あたり」を「1日平均」「1週平均」に', '上の年月をタップすると、月をえらべる画面が開くように', '集計に「月ごと」（直近12か月の棒グラフ・月平均・項目ごとの月平均）', '記録画面の日付が、日がかわっても前の日のままになるのを修正']],
  ['1.8.2', '2026/12/01', ['プレミアムプランのマークの位置を、合計金額の数字の下にそろえる']],
  ['1.8.1', '2026/12/01', ['プレミアムプランのマークを控えめな形に', 'バージョン履歴をタップで開く形に']],
  ['1.8.0', '2026/11/30', ['設定のアイコンを歯車に', '上の帯にプレミアムプランのマーク', '設定にバージョン履歴', 'アプリ名を「桃nuts+」に']],
  ['1.7.1', '2026/11/30', ['毎月の入金を設定に移動（金額を変えると、その月から反映）', '口座の「入金」を押すと内訳が開くように']],
  ['1.7.0', '2026/11/30', ['家賃の自動記録（毎月1日・共同支払い）', '口座タブ（その月に貯まった額）', '支払った人に「共同」を追加']],
  ['1.6.1', '2026/11/30', ['スマホがダークモードでも、いつも白い画面に']],
  ['1.6.0', '2026/11/30', ['円グラフをタップすると、項目と金額を表示', '明細にカレンダー表示（日ごとの合計）']],
  ['1.5.0', '2026/11/30', ['明細から開く編集画面（保存ボタン付き）']],
  ['1.4.3', '2026/11/30', ['メインのピンクと支払いボタンの色を淡く']],
  ['1.4.2', '2026/11/30', ['iPhoneで日付とメモの欄が重なるのを修正']],
  ['1.4.1', '2026/11/29', ['キャラクターのひと言が、アプリを開くたびに変わるように']],
  ['1.4.0', '2026/11/29', ['記録画面にキャラクターのひと言', '設定に月の目安']],
  ['1.3.0', '2026/11', ['支払いボタンを「隼人 支払い」「夏花 支払い」の2つに', '集計を円グラフと1日・1週の平均に', '日付とメモを項目の上に']],
  ['1.2.0', '2026/11', ['アプリ名とアイコン', 'レシートの読み取り（AI）']],
  ['1.1.0', '2026/11', ['項目を見直し（交通費・医療費・ご褒費を追加）', 'Excelに書き出し']],
  ['1.0.0', '2026/11', ['最初の版（記録・明細・集計、ふたりのスマホで同期、記入した人の表示）']],
];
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
const nameOf = (k) => (k === 'h' ? NAMES.h : k === 'n' ? NAMES.n : k === 'k' ? '共同' : '');
const ini = (k) => (nameOf(k) || '?').slice(0, 1);
const isNative = () => !!(window.Capacitor && window.Capacitor.isNativePlatform && window.Capacitor.isNativePlatform());

// その月の平均を出すときの日数（今月は今日まで、過去の月はその月の日数、未来の月は0）
// 1週平均＝合計 ÷ 週の数（日数 ÷ 7）。7日にならないうちは1週として数えるので、合計より大きくならない
const weeksOf = (days) => Math.max(1, days / 7);
function daysOf(m) {
  const t = today(), tm = t.slice(0, 7);
  if (m > tm) return 0;
  if (m === tm) return Number(t.slice(8, 10));
  return new Date(Number(m.slice(0, 4)), Number(m.slice(5, 7)), 0).getDate();
}

let F = null, fbApp = null, auth = null, db = null, user = null, me = null;
let cur = today().slice(0, 7), entries = [], budgets = { ...DEFAULT_BUDGETS };
let unsubs = [], entUnsub = null, started = false, initialLoad = true;
let filter = 'all';
let toastTimer = null, toastFn = null;
const sel = { cat: '食費' }; // 記録ページを開いたときは、いつも「食費」から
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
      unsubs.push(F.onSnapshot(F.doc(db, 'settings', 'fixed'), (b) => {
        const v = b.exists() ? b.data() || {} : {};
        const sd = typeof v.done === 'string' ? v.done : '';
        fixedCfg = { rent: posInt(v.rent), done: sd > fixedCfg.done ? sd : fixedCfg.done }; // 古い通知で「済み」を戻さない
        renderRent(false); renderList(); autoRent();
      }, () => {}));
      unsubs.push(F.onSnapshot(F.doc(db, 'settings', 'deposit'), (b) => {
        const v = b.exists() ? b.data() || {} : {};
        depPlans = (Array.isArray(v.plans) ? v.plans : []).filter((x) => x && /^\d{4}-\d{2}$/.test(x.from)).map((x) => ({ from: x.from, ...cleanDep(x) })).sort((p, q) => p.from.localeCompare(q.from));
        renderBank(); renderDepForm(false);
      }, () => {}));
    }
    autoRent();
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
  const k = (v) => (v === 'h' || v === 'n' ? v : null), kk = (v) => (v === 'k' ? 'k' : k(v));
  const cat = ALIASES[x.cat] || x.cat;
  return { id: d.id, date, month: date.slice(0, 7), cat: CATS.includes(cat) ? cat : OTHER, amt,
    memo: typeof x.memo === 'string' ? x.memo.slice(0, 60) : '', payer: kk(x.payer), by: kk(x.by), eb: k(x.eb), ts: Number(x.ts) || 0,
    auto: x.auto === 'rent' ? 'rent' : undefined, rc: x.rc === true ? true : undefined };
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
        if (x && x.by && x.by !== me && !x.auto && Date.now() - x.ts < 120000) toast(nameOf(x.by) + 'が「' + x.cat + ' ' + yen(x.amt) + '」を記録しました');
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
}

function renderAdd() {
  if (typeof dateDefault === 'string' && dateDefault !== today() && $('#date').value === dateDefault) { $('#date').value = today(); dateDefault = today(); }
  if (drumReady && !drumDrag && !drumAnim && CATS[drumIdx(drumPos)] !== sel.cat) drumJump(sel.cat);
}

function fixedSource() {
  if (fixedCfg.rent > 0) return [];
  if (monthEntries(cur).some((x) => FIXED.includes(x.cat))) return [];
  return monthEntries(addM(cur, -1)).filter((x) => FIXED.includes(x.cat));
}

function rowHtml(x) {
  const who = x.auto ? '自動で記録' : x.by ? nameOf(x.by) + 'が記入' : '記入者不明';
  const edited = x.eb && x.eb !== x.by ? '・' + nameOf(x.eb) + 'が編集' : '';
  return '<li><button class="row" data-id="' + esc(x.id) + '" aria-label="' + esc(who) + '"><span class="av r ' + (x.by || '') + '">' + esc(x.by ? ini(x.by) : '?') + '</span>' +
    '<span class="mid"><span class="memo">' + esc(x.memo || x.cat) + (x.rc ? '<svg class="rcic" viewBox="0 0 24 24" aria-label="レシート写真あり"><path d="M6 3h12v18l-3-2-3 2-3-2-3 2z"/><path d="M9 8h6M9 12h6"/></svg>' : '') + '</span><small><i class="dot" style="background:' + colorOf(x.cat) + '"></i>' + esc(x.cat) + (x.payer ? '・' + esc(nameOf(x.payer)) + ' 支払い' : '') + '</small><small>' + esc(who + edited) + '</small></span>' +
    '<span class="v r">' + yen(x.amt) + '</span></button></li>';
}
const dayLabel = (d) => Number(d.slice(5, 7)) + '月' + Number(d.slice(8)) + '日（' + WD[new Date(d + 'T00:00:00').getDay()] + '）';
const calAmt = (v) => v >= 100000 ? (Math.round(v / 1000) / 10).toString().replace(/\.0$/, '') + '万' : v.toLocaleString('ja-JP');
let lview = ls.get('kb-lview') === 'cal' ? 'cal' : 'list', calSel = null, calMonth = '';

function calHtml(m) {
  const y = Number(cur.slice(0, 4)), mo = Number(cur.slice(5, 7));
  const first = new Date(y, mo - 1, 1).getDay(), dim = new Date(y, mo, 0).getDate(), pdim = new Date(y, mo - 1, 0).getDate();
  const byDay = {}; m.forEach((x) => { byDay[x.date] = (byDay[x.date] || 0) + x.amt; });
  const wdc = (w) => (w === 0 ? ' sun' : w === 6 ? ' sat' : '');
  const cells = [];
  for (let i = first - 1; i >= 0; i--) cells.push('<span class="cd out" aria-hidden="true"><span class="n">' + (pdim - i) + '</span></span>');
  for (let d = 1; d <= dim; d++) {
    const key = cur + '-' + pad(d), v = byDay[key] || 0, w = (first + d - 1) % 7;
    cells.push('<button type="button" class="cd' + wdc(w) + (key === today() ? ' today' : '') + (v ? ' has' : '') + '" data-d="' + key + '" aria-pressed="' + (key === calSel) + '" aria-label="' + mo + '月' + d + '日 ' + (v ? yen(v) : '記録なし') + '">' +
      '<span class="n">' + d + '</span><span class="a">' + (v ? calAmt(v) : '') + '</span></button>');
  }
  for (let d = 1; cells.length % 7; d++) cells.push('<span class="cd out" aria-hidden="true"><span class="n">' + d + '</span></span>');
  let detail;
  if (calSel) {
    const rows = m.filter((x) => x.date === calSel).sort((p, q) => q.ts - p.ts);
    detail = '<div class="day"><span>' + dayLabel(calSel) + '</span><span>' + yen(sumOf(rows)) + '</span></div>' +
      (rows.length ? '<ul class="list">' + rows.map(rowHtml).join('') + '</ul>' : '<p class="cal-hint">この日の記録はありません</p>') +
      '<button class="ghost addday" type="button" data-addday="' + calSel + '">この日の記録を追加</button>';
  } else detail = '<p class="cal-hint">日付をタップすると、その日の明細が出ます</p>';
  return '<div class="cal-wd" aria-hidden="true">' + WD.map((w, i) => '<span class="' + wdc(i).trim() + '">' + w + '</span>').join('') + '</div>' +
    '<div class="cal" role="group" aria-label="' + esc(mLabel(cur)) + 'のカレンダー">' + cells.join('') + '</div>' + detail;
}

function renderList() {
  document.querySelectorAll('#lview [data-lv]').forEach((b) => b.setAttribute('aria-pressed', String(b.dataset.lv === lview)));
  $('#filter').innerHTML = '<button type="button" class="all" data-f="all" aria-pressed="' + (filter === 'all') + '">ふたりとも</button>' +
    ['h', 'n'].map((k) => '<button type="button" data-f="' + k + '" aria-pressed="' + (filter === k) + '"><span class="av sm ' + k + ' r">' + esc(ini(k)) + '</span>' + esc(nameOf(k)) + '</button>').join('');
  const src = fixedSource();
  $('#fixedBox').innerHTML = src.length ? '<div class="banner"><span>先月の固定費（' + esc([...new Set(src.map((x) => x.cat))].join('・')) + '）を今月にコピーできます</span><button class="ghost" id="copyFixed" type="button">' + src.length + '件コピー</button></div>' : '';
  const m = monthEntries(cur).filter((x) => filter === 'all' || x.by === filter).sort((p, q) => q.date.localeCompare(p.date) || q.ts - p.ts);
  if (lview === 'cal') {
    if (calMonth !== cur) { calMonth = cur; calSel = today().slice(0, 7) === cur ? today() : null; }
    $('#list').innerHTML = calHtml(m);
    return;
  }
  if (!m.length) {
    $('#list').innerHTML = '<p class="empty">' + esc(mLabel(cur)) + (filter === 'all' ? 'の記録はまだありません。<br>「記録」から追加すると、ふたりのスマホに同時に反映されます。' : 'に' + esc(nameOf(filter)) + 'が記入した記録はありません。') + '</p>';
    return;
  }
  const days = [...new Set(m.map((x) => x.date))];
  $('#list').innerHTML = days.map((d) => {
    const rows = m.filter((x) => x.date === d);
    return '<div class="day"><span>' + dayLabel(d) + '</span><span>' + yen(sumOf(rows)) + '</span></div><ul class="list">' + rows.map(rowHtml).join('') + '</ul>';
  }).join('');
}

function pieSvg(parts, total, sel) {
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
    const mid = (a0 + a1) / 2, on = c === sel;
    const tr = on && parts.length > 1 ? ' transform="translate(' + (7 * Math.sin(mid)).toFixed(2) + ' ' + (-7 * Math.cos(mid)).toFixed(2) + ')"' : '';
    a0 = a1;
    return '<path d="' + d + '" data-pc="' + esc(c) + '"' + (on ? ' class="on"' : '') + tr + ' fill="' + colorOf(c) + '" fill-rule="evenodd" stroke="var(--bg)" stroke-width="1.5"><title>' + esc(c) + ' ' + yen(v) + '</title></path>';
  }).join('');
  return '<svg viewBox="-10 -10 220 220" role="img" aria-label="項目の割合の円グラフ">' + paths + '</svg>';
}

let pieSel = null;
let sumView = ls.get('kb-sview') === 'trend' ? 'trend' : 'month';
let stats = { key: '', list: [], at: 0, loading: false, err: false }, trSel = '';
const statsKey = () => addM(cur, -11) + '|' + cur;
// 直近12か月の記録をまとめて読む（集計の「月ごと」や月えらびを開いたときだけ。5分間は使い回す）
async function loadStats() {
  if (!db || !F || stats.loading) return;
  const key = statsKey(), [start, end] = key.split('|');
  if (stats.key === key && Date.now() - stats.at < 5 * 60 * 1000) return;
  stats = { ...stats, loading: true, err: false }; renderTrend();
  try {
    const q = F.query(F.collection(db, 'entries'), F.where('month', '>=', start), F.where('month', '<=', end));
    const snap = await F.getDocs(q);
    stats = { key, list: snap.docs.map(clean).filter((x) => x && x.month >= start && x.month <= end), at: Date.now(), loading: false, err: false };
  } catch (e) {
    console.error(e); stats = { ...stats, loading: false, err: true };
  }
  renderTrend();
  if (!$('#mbk').hidden) renderPicker();
  if (stats.key !== statsKey() && sumView === 'trend' && !$('#v-sum').hidden) loadStats(); // 読んでいるあいだに月を変えたとき
}
// 月ごとの記録（いま見ている月と前の月は、リアルタイムの記録を使う）
function trendData() {
  const live = addM(cur, -1), list = stats.list.filter((x) => x.month < live || x.month > cur).concat(entries);
  const by = {}; list.forEach((x) => { (by[x.month] = by[x.month] || []).push(x); });
  return by;
}
function monthTotals() { const by = trendData(), r = {}; Object.keys(by).forEach((m) => { r[m] = sumOf(by[m]); }); return r; }
const shortYen = (v) => (v >= 10000 ? (Math.round(v / 1000) / 10).toString().replace(/\.0$/, '') + '万' : v.toLocaleString('ja-JP'));
function niceStep(max) {
  const raw = max / 4, p = Math.pow(10, Math.floor(Math.log10(raw))), n = raw / p;
  return (n <= 1 ? 1 : n <= 2 ? 2 : n <= 2.5 ? 2.5 : n <= 5 ? 5 : 10) * p;
}
function renderTrend() {
  if (!me || sumView !== 'trend') return;
  const end = cur, months = Array.from({ length: 12 }, (_, i) => addM(end, i - 11)), tm = today().slice(0, 7);
  const ready = stats.key === statsKey() && !stats.loading;
  $('#trTitle').textContent = mLabel(months[0]) + '〜' + mLabel(end);
  if (!ready) {
    $('#trState').hidden = false;
    $('#trState').textContent = stats.err ? '読み込めませんでした。電波のよいところで開き直してください。' : '読み込み中…';
    $('#trBody').hidden = true; return;
  }
  $('#trState').hidden = true; $('#trBody').hidden = false;
  const by = trendData();
  const rows = months.map((m) => {
    const xs = by[m] || [], t = sumOf(xs), r = RENT ? sumOf(xs.filter((x) => x.cat === RENT)) : 0;
    return { m, t, r, n: xs.length, days: daysOf(m), done: m < tm };
  });
  // 平均は「終わった月」で記録がある月だけ（今月は途中なので入れない）
  const done = rows.filter((x) => x.done && x.n);
  const avg = (f) => (done.length ? done.reduce((s, x) => s + f(x), 0) / done.length : 0);
  $('#trAvg').innerHTML = '<div><small>月平均</small><b class="r">' + (done.length ? yen(avg((x) => x.t)) : '-') + '</b></div>' +
    '<div><small>' + esc(RENT || '家賃') + 'をのぞく月平均</small><b class="r">' + (done.length ? yen(avg((x) => x.t - x.r)) : '-') + '</b></div>';
  $('#trNote').textContent = done.length ? '記録がある' + done.length + 'か月分（' + done.map((x) => Number(x.m.slice(5, 7)) + '月').join('・') + '）の平均です。' + (rows.some((x) => x.m === tm) ? '今月は途中なので入れていません。' : '')
    : '1か月分の記録がそろうと、月平均が出ます（今月は途中なので入りません）。';
  // 棒グラフ（下の薄い色が家賃）
  const max = Math.max(1, ...rows.map((x) => x.t)), step = niceStep(max), top = Math.ceil(max / step) * step;
  const W = 340, H = 190, L = 36, B = 22, T = 18, bw = (W - L) / 12;
  if (trSel && !rows.some((x) => x.m === trSel)) trSel = '';
  let g = '';
  for (let v = 0; v <= top + 1e-6; v += step) {
    const y = T + (H - T - B) * (1 - v / top);
    g += '<line x1="' + L + '" x2="' + W + '" y1="' + y.toFixed(1) + '" y2="' + y.toFixed(1) + '" class="gl"/><text x="' + (L - 4) + '" y="' + (y + 3.5).toFixed(1) + '" class="yl">' + (v ? shortYen(v) : '0') + '</text>';
  }
  rows.forEach((x, i) => {
    const hT = (H - T - B) * x.t / top, hR = (H - T - B) * x.r / top, x0 = L + i * bw + bw * 0.18, w = bw * 0.64, yb = H - B;
    const dim = trSel && trSel !== x.m ? ' dim' : '';
    g += '<g class="bar' + dim + (x.m === tm ? ' nowm' : '') + '" data-tm="' + x.m + '"><rect x="' + (L + i * bw).toFixed(1) + '" y="' + T + '" width="' + bw.toFixed(1) + '" height="' + (H - T) + '" fill="transparent"/>' +
      (x.t - x.r > 0 ? '<rect x="' + x0.toFixed(1) + '" y="' + (yb - hT).toFixed(1) + '" width="' + w.toFixed(1) + '" height="' + (hT - hR).toFixed(1) + '" class="bo"/>' : '') +
      (x.r ? '<rect x="' + x0.toFixed(1) + '" y="' + (yb - hR).toFixed(1) + '" width="' + w.toFixed(1) + '" height="' + hR.toFixed(1) + '" class="br"/>' : '') +
      '<text x="' + (L + i * bw + bw / 2).toFixed(1) + '" y="' + (H - 6) + '" class="xl">' + Number(x.m.slice(5, 7)) + '</text></g>';
  });
  $('#trChart').innerHTML = '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="月ごとの支出の棒グラフ">' + g + '</svg>' +
    '<div class="trleg"><span><i class="lo"></i>' + esc(RENT || '家賃') + '以外</span><span><i class="lr"></i>' + esc(RENT || '家賃') + '</span><span class="mu">下の数字は月</span></div>';
  const sx = rows.find((x) => x.m === trSel);
  $('#trPick').innerHTML = sx ? '<div class="trp"><div><b class="r">' + mLabel(sx.m) + (sx.m === tm ? '（途中）' : '') + '</b><span>合計 ' + yen(sx.t) + (sx.r ? '（' + esc(RENT) + ' ' + yen(sx.r) + '）' : '') + '</span>' + (sx.days && sx.t ? '<span>1日平均 ' + yen(sx.t / sx.days) + '</span>' : '') + '</div><button class="ghost" type="button" data-gom="' + sx.m + '">この月を見る</button></div>'
    : '<p class="fine" style="margin:6px 0 0">棒をタップすると、その月の金額が出ます。</p>';
  // 項目ごとの月平均
  const catAvg = CATS.map((c) => [c, done.length ? done.reduce((sum, x) => sum + sumOf((by[x.m] || []).filter((e) => e.cat === c)), 0) / done.length : 0]).filter((x) => x[1] > 0).sort((p, q) => q[1] - p[1]);
  $('#trCats').innerHTML = catAvg.length ? catAvg.map(([c, v]) => '<li><i class="sw" style="background:' + colorOf(c) + '"></i><span class="nm">' + esc(c) + '</span><span class="v r">' + yen(v) + '</span><span class="p">/月</span></li>').join('') : '<li class="mu">終わった月の記録がたまると出ます。</li>';
  // 月ごとの一覧（新しい順）
  $('#trList').innerHTML = rows.slice().reverse().filter((x) => x.n || x.m === tm).map((x) => '<li><button type="button" data-gom="' + x.m + '"><span class="mn">' + mLabel(x.m) + (x.m === tm ? '<small>途中</small>' : '') + '</span><span class="mv r">' + yen(x.t) + '</span><span class="md">' + (x.days && x.t ? '1日平均 ' + yen(x.t / x.days) : '') + '</span></button></li>').join('') || '<li class="mu">まだ記録がありません。</li>';
}

function renderSum() {
  document.querySelectorAll('#sview [data-sv]').forEach((b) => b.setAttribute('aria-pressed', String(b.dataset.sv === sumView)));
  $('#sumMonth').hidden = sumView !== 'month'; $('#sumTrend').hidden = sumView !== 'trend';
  if (sumView === 'trend') { renderTrend(); if (!$('#v-sum').hidden && (stats.key !== statsKey() || Date.now() - stats.at > 5 * 60 * 1000)) loadStats(); return; }
  const m = monthEntries(cur), T = sumOf(m), days = daysOf(cur);
  const rent = RENT ? sumOf(m.filter((x) => x.cat === RENT)) : 0;
  $('#sumTot').textContent = yen(T);
  if (T && days) {
    const last = cur === today().slice(0, 7) ? Number(today().slice(8, 10)) : days;
    $('#avg').innerHTML = '<div><small>1日平均</small><b class="r">' + yen(T / days) + '</b></div><div><small>1週平均</small><b class="r">' + yen(T / weeksOf(days)) + '</b></div>';
    $('#avgNote').textContent = Number(cur.slice(5, 7)) + '月1日〜' + last + '日の' + days + '日分で計算しています（1週平均は「合計 ÷ 週の数」で、7日未満は1週として計算）。' +
      (rent ? RENT + 'をのぞくと、1日平均 ' + yen((T - rent) / days) + '・1週平均 ' + yen((T - rent) / weeksOf(days)) + 'です。' : '');
  } else {
    $('#avg').innerHTML = '<div><small>1日平均</small><b class="r">-</b></div><div><small>1週平均</small><b class="r">-</b></div>';
    $('#avgNote').textContent = days ? '記録すると、この月の平均が出ます。' : 'まだ始まっていない月です。';
  }
  const parts = CATS.map((c) => [c, sumOf(m.filter((x) => x.cat === c))]).filter((x) => x[1] > 0).sort((p, q) => q[1] - p[1]);
  if (!parts.length) {
    $('#pie').innerHTML = '<p class="empty">記録すると、項目ごとの割合が円グラフで出ます。</p>';
    $('#pieList').innerHTML = '';
    return;
  }
  if (pieSel && !parts.some((x) => x[0] === pieSel)) pieSel = null;
  const sp = parts.find((x) => x[0] === pieSel);
  $('#pie').innerHTML = '<div class="donut' + (sp ? ' sel' : '') + '">' + pieSvg(parts, T, pieSel) + '<div class="mid-label" aria-live="polite">' +
    (sp ? '<small class="pc-name"><i class="sw" style="background:' + colorOf(sp[0]) + '"></i>' + esc(sp[0]) + '</small><b class="r">' + yen(sp[1]) + '</b><small>' + (sp[1] / T * 100).toFixed(1) + '%</small>'
      : '<small>合計</small><b class="r">' + yen(T) + '</b><small class="tap">タップで項目別</small>') + '</div></div>';
  $('#pieList').innerHTML = parts.map(([c, v]) => '<li role="button" tabindex="0" data-pc="' + esc(c) + '" aria-pressed="' + (c === pieSel) + '"><i class="sw" style="background:' + colorOf(c) + '"></i><span class="nm">' + esc(c) + '</span><span class="v r">' + yen(v) + '</span><span class="p">' + (v / T * 100).toFixed(1) + '%</span></li>').join('');
}

function renderSet() {
  renderBudgets(false); renderRent(false); renderDepForm(false);
  $('#meSeg').innerHTML = ['h', 'n'].map((k) => '<button type="button" data-me="' + k + '" aria-pressed="' + (k === me) + '"><span class="av sm r ' + k + '">' + esc(ini(k)) + '</span>' + esc(nameOf(k)) + '</button>').join('');
  renderThemes();
  $('#acct').textContent = user && user.email ? user.email + ' でログイン中' : '';
  $('#expMonth').textContent = mLabel(cur) + 'の分';
}
function renderPick() {
  $('#pickBtns').innerHTML = ['h', 'n'].map((k) => '<button type="button" data-me="' + k + '"><span class="av r ' + k + '">' + esc(ini(k)) + '</span><span class="r">' + esc(nameOf(k)) + '</span></button>').join('');
}
function render() {
  if (!render.warmed) { render.warmed = true; setTimeout(() => warmAi(), 2500); } // 読み取りの準備を先に
  if (!me) return; renderHeader(); renderAdd(); renderList(); renderSum(); renderBank(); renderSet(); renderBuddy();
  moveNavInd(false);
  if (editId && !entries.some((x) => x.id === editId)) { closeEdit(); toast('開いていた記録は削除されました'); }
}

// ---------- 家賃の自動記録 ----------
const posInt = (v) => { const n = Math.round(Number(v)); return Number.isFinite(n) && n > 0 ? n : 0; };
const digits = (v) => v.replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0)).replace(/\D/g, '').replace(/^0+/, '').slice(0, 8);
const fmtIn = (n) => (n ? Number(n).toLocaleString('ja-JP') : '');
let fixedCfg = { rent: 0, done: '' }, rentTried = '';
function renderRent(force) {
  const i = $('#rentAmt'); if (!force && document.activeElement === i) return;
  i.value = fmtIn(fixedCfg.rent);
  $('#rentNote').textContent = fixedCfg.rent ? '毎月1日の分として、' + yen(fixedCfg.rent) + 'を「共同」支払いで自動で記録します。' : '今は自動で記録していません。';
}
function autoRent() {
  if (!db || !me || !RENT || !(fixedCfg.rent > 0)) return;
  const tm = today().slice(0, 7);
  if (fixedCfg.done >= tm || rentTried === tm) return;
  rentTried = tm; // このアプリを開いているあいだは1回だけ
  fixedCfg = { ...fixedCfg, done: tm };
  F.setDoc(F.doc(db, 'entries', 'auto-rent-' + tm), { date: tm + '-01', month: tm, cat: RENT, amt: fixedCfg.rent, payer: 'k', by: 'k', memo: '家賃（自動）', auto: 'rent', ts: Date.now() }).catch(writeError);
  F.setDoc(F.doc(db, 'settings', 'fixed'), { rent: fixedCfg.rent, done: tm }).catch(writeError);
  toast(Number(tm.slice(5, 7)) + '月の家賃 ' + yen(fixedCfg.rent) + ' を自動で記録しました');
}
$('#rentAmt').addEventListener('input', (e) => { const d = digits(e.target.value); e.target.value = fmtIn(d); });
$('#rentf').addEventListener('submit', (e) => {
  e.preventDefault(); if (!db) return;
  const v = posInt($('#rentAmt').value.replace(/\D/g, '')), tm = today().slice(0, 7);
  let done = fixedCfg.done;
  if (v && done < tm) {
    const known = cur === tm || addM(cur, -1) === tm;
    // 今月の家賃をもう記録してあれば、今月は入れずに来月から
    if (!known || entries.some((x) => x.month === tm && x.cat === RENT)) done = tm;
  }
  fixedCfg = { rent: v, done };
  F.setDoc(F.doc(db, 'settings', 'fixed'), fixedCfg).catch(writeError);
  document.activeElement && document.activeElement.blur();
  renderRent(true); renderList();
  if (!v) { toast('家賃の自動記録を止めました'); return; }
  if (done >= tm) toast('来月から毎月1日に、家賃 ' + yen(v) + ' を自動で記録します');
  else autoRent();
});

// ---------- 口座：毎月の入金（設定）と、その月に貯まった額 ----------
// 入金額は「この月から」の形で残すので、途中で金額を変えても前の月の計算は変わらない
const DEP_ITEMS = [['rent', '家賃'], ['fixed', '固定費'], ['save', '貯金']];
const cleanDep = (o) => { const r = {}; ['h', 'n'].forEach((k) => { r[k] = {}; DEP_ITEMS.forEach(([f]) => { r[k][f] = posInt(o && o[k] && o[k][f]); }); }); return r; };
const depSum = (d, k) => (d ? (k ? DEP_ITEMS.reduce((s, [f]) => s + d[k][f], 0) : depSum(d, 'h') + depSum(d, 'n')) : 0);
let depPlans = [], depDirty = false, depOpen = false;
const planFor = (m) => { let r = null; depPlans.forEach((p) => { if (p.from <= m) r = p; }); return r; };

function renderBank() {
  if (!me) return;
  renderSavings();
  const d = planFor(cur), mo = Number(cur.slice(5, 7));
  const out = sumOf(monthEntries(cur)), inn = depSum(d), left = inn - out;
  $('#balTitle').textContent = mo + '月の収支';
  if (!inn) {
    $('#bal').innerHTML = '<div class="bal-card"><div class="bal-main"><small>' + mo + '月に貯まった額</small><b class="r none">-</b></div>' +
      '<div class="bal-rows"><div class="rowline"><span>入金</span><b>' + (depPlans.length ? 'この月はまだ設定前' : '未設定') + '</b></div><div class="rowline"><span>出金（記録した支出）</span><b>' + yen(out) + '</b></div></div>' +
      (depPlans.length ? '' : '<button class="ghost wide" type="button" data-goset="dep">設定で毎月の入金を入れる</button>') + '</div>';
    return;
  }
  const pct = Math.min(100, Math.round(out / inn * 100));
  const cell = (v) => '<span class="num">' + (v ? v.toLocaleString('ja-JP') : '-') + '</span>';
  $('#bal').innerHTML = '<div class="bal-card"><div class="bal-main"><small>' + mo + '月に貯まった額</small><b class="r ' + (left >= 0 ? 'plus' : 'minus') + '">' + (left < 0 ? '−' : '') + yen(Math.abs(left)) + '</b>' +
    (left < 0 ? '<small class="warn">入金より ' + yen(-left) + ' 多く使っています</small>' : '') + '</div>' +
    '<div class="bal-bar" role="img" aria-label="入金のうち ' + pct + '% を使いました"><i style="width:' + pct + '%"></i></div>' +
    '<div class="bal-rows"><details class="dep-d" id="depD"' + (depOpen ? ' open' : '') + '><summary><span>入金</span><b>' + yen(inn) + '</b><i class="chev" aria-hidden="true"></i></summary>' +
    '<div class="dep-tb"><span></span><span class="th">' + esc(nameOf('h')) + '</span><span class="th">' + esc(nameOf('n')) + '</span>' +
    DEP_ITEMS.map(([f, l]) => '<span>' + l + '</span>' + cell(d.h[f]) + cell(d.n[f])).join('') +
    '<span class="dtot">小計</span><span class="num dtot">' + depSum(d, 'h').toLocaleString('ja-JP') + '</span><span class="num dtot">' + depSum(d, 'n').toLocaleString('ja-JP') + '</span></div></details>' +
    '<div class="rowline"><span>出金（記録した支出）</span><b>−' + yen(out) + '</b></div></div></div>';
  $('#depD').addEventListener('toggle', (e) => { depOpen = e.currentTarget.open; });
}
$('#bal').addEventListener('click', (e) => {
  if (!e.target.closest('[data-goset]')) return;
  show('set'); const t = $('#depSet'); if (t) t.scrollIntoView({ block: 'start' });
});

// これまでに貯まった額（期間を選んで合計。毎月の入金を設定した月から）
const SV_PERIODS = [['all', 'すべて'], ['y', '今年'], ['py', '去年'], ['12', '直近12か月'], ['custom', '期間を指定']];
let svPeriod = ls.get('kb-svp') || 'all', svData = { key: '', list: [], at: 0, loading: false, err: false };
if (!SV_PERIODS.some((p) => p[0] === svPeriod)) svPeriod = 'all';
function svRangeOf() {
  const tm = today().slice(0, 7), y = Number(tm.slice(0, 4)), first = depPlans.length ? depPlans[0].from : tm;
  let from, to;
  if (svPeriod === 'y') { from = y + '-01'; to = tm; }
  else if (svPeriod === 'py') { from = (y - 1) + '-01'; to = (y - 1) + '-12'; }
  else if (svPeriod === '12') { from = addM(tm, -11); to = tm; }
  else if (svPeriod === 'custom') { from = $('#svFrom').value || first; to = $('#svTo').value || tm; if (from > to) [from, to] = [to, from]; }
  else { from = first; to = tm; }
  if (to > tm) to = tm;
  return { from, to, tm };
}
async function loadSavings(from, to) {
  const key = from + '|' + to;
  if (!db || !F || svData.loading || (svData.key === key && Date.now() - svData.at < 5 * 60 * 1000)) return;
  svData = { ...svData, loading: true, err: false }; renderSavings();
  try {
    const snap = await F.getDocs(F.query(F.collection(db, 'entries'), F.where('month', '>=', from), F.where('month', '<=', to)));
    svData = { key, list: snap.docs.map(clean).filter((x) => x && x.month >= from && x.month <= to), at: Date.now(), loading: false, err: false };
  } catch (e) { console.error(e); svData = { ...svData, loading: false, err: true }; }
  renderSavings();
}
function renderSavings() {
  if (!me) return;
  $('#svPeriod').innerHTML = SV_PERIODS.map(([k, l]) => '<button type="button" data-svp="' + k + '" aria-pressed="' + (k === svPeriod) + '">' + l + '</button>').join('');
  $('#svRange').hidden = svPeriod !== 'custom';
  if (!depPlans.length) {
    $('#svState').hidden = false; $('#svState').textContent = '設定の「毎月の入金」を入れると、貯まった額の合計が出ます。'; $('#svBody').hidden = true; return;
  }
  const { from, to, tm } = svRangeOf();
  if (svPeriod === 'custom') { if (!$('#svFrom').value) $('#svFrom').value = from; if (!$('#svTo').value) $('#svTo').value = to; }
  const key = from + '|' + to;
  if (!$('#v-bank').hidden && (svData.key !== key || Date.now() - svData.at > 5 * 60 * 1000) && !svData.loading) loadSavings(from, to);
  if (svData.key !== key || svData.loading) {
    $('#svState').hidden = false; $('#svState').textContent = svData.err ? '読み込めませんでした。電波のよいところで開き直してください。' : '読み込み中…'; $('#svBody').hidden = true; return;
  }
  // いま見ている月と前の月は、リアルタイムの記録を使う
  const live = addM(cur, -1), list = svData.list.filter((x) => x.month < live || x.month > cur).concat(entries.filter((x) => x.month >= from && x.month <= to));
  const by = {}; list.forEach((x) => { by[x.month] = (by[x.month] || 0) + x.amt; });
  const months = []; for (let m = from; m <= to; m = addM(m, 1)) { const inn = depSum(planFor(m)); if (inn) months.push({ m, inn, out: by[m] || 0 }); }
  if (!months.length) {
    $('#svState').hidden = false; $('#svState').textContent = 'この期間は、毎月の入金を設定する前の月だけです。'; $('#svBody').hidden = true; return;
  }
  $('#svState').hidden = true; $('#svBody').hidden = false;
  let acc = 0; months.forEach((x) => { x.left = x.inn - x.out; acc += x.left; x.acc = acc; });
  const T = acc, I = months.reduce((s, x) => s + x.inn, 0), O = months.reduce((s, x) => s + x.out, 0);
  const lab = (m) => Number(m.slice(0, 4)) + '年' + Number(m.slice(5, 7)) + '月';
  const sign = (v) => (v < 0 ? '−' : '') + yen(Math.abs(v));
  const skipped = from < months[0].m;
  $('#svSum').innerHTML = '<div class="bal-card svsum"><div class="bal-main"><small class="per">' + lab(months[0].m) + (months.length > 1 ? '〜' + lab(months[months.length - 1].m) : '') + '（' + months.length + 'か月）</small><small>貯まった額の合計</small><b class="r ' + (T >= 0 ? 'plus' : 'minus') + '">' + sign(T) + '</b></div>' +
    '<div class="bal-rows"><div class="rowline"><span>入金の合計</span><b>' + yen(I) + '</b></div><div class="rowline"><span>出金の合計</span><b>−' + yen(O) + '</b></div><div class="rowline"><span>1か月あたり</span><b>' + sign(T / months.length) + '</b></div></div>' +
    ((months.some((x) => x.m === tm) || skipped) ? '<p class="fine" style="margin:8px 0 0">' + (months.some((x) => x.m === tm) ? '今月は途中までの金額です。' : '') + (skipped ? '毎月の入金を設定する前の月は入っていません。' : '') + '</p>' : '') + '</div>';
  // 棒グラフ（プラスは水色、マイナスはピンク）
  // 0の線は、プラスとマイナスの大きさの割合で決める（マイナスが小さい月だけなら、線は下のほう）
  const show = months.slice(-24), pos = Math.max(0, ...show.map((x) => x.left)), neg = Math.max(0, ...show.map((x) => -x.left)), span = Math.max(1, pos + neg);
  const W = 340, H = 150, L = 36, B = 20, T0 = 12, bw = (W - L) / show.length, plotH = H - T0 - B;
  const zeroY = T0 + plotH * (pos / span), scale = plotH / span;
  let g = '<line x1="' + L + '" x2="' + W + '" y1="' + zeroY.toFixed(1) + '" y2="' + zeroY.toFixed(1) + '" class="zl"/>' +
    (pos ? '<text x="' + (L - 4) + '" y="' + (T0 + 4) + '" class="yl">' + shortYen(pos) + '</text>' : '') +
    '<text x="' + (L - 4) + '" y="' + (zeroY + 3.5).toFixed(1) + '" class="yl">0</text>' +
    (neg && H - B - zeroY >= 14 ? '<text x="' + (L - 4) + '" y="' + (H - B) + '" class="yl">−' + shortYen(neg) + '</text>' : ''); // 0の線に近すぎるときは出さない
  const step = Math.ceil(show.length / 12);
  show.forEach((x, i) => {
    const h = Math.abs(x.left) * scale, x0 = L + i * bw + bw * 0.18, w = Math.max(2, bw * 0.64);
    g += '<g class="bar" data-svm="' + x.m + '"><rect x="' + (L + i * bw).toFixed(1) + '" y="' + T0 + '" width="' + bw.toFixed(1) + '" height="' + (H - T0) + '" fill="transparent"/>' +
      (h ? '<rect x="' + x0.toFixed(1) + '" y="' + (x.left >= 0 ? zeroY - h : zeroY).toFixed(1) + '" width="' + w.toFixed(1) + '" height="' + h.toFixed(1) + '" rx="2" class="' + (x.left >= 0 ? 'bp' : 'bn') + '"/>' : '') +
      (i % step === 0 || i === show.length - 1 ? '<text x="' + (L + i * bw + bw / 2).toFixed(1) + '" y="' + (H - 5) + '" class="xl">' + Number(x.m.slice(5, 7)) + '</text>' : '') + '</g>';
  });
  $('#svChart').innerHTML = '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="月ごとの貯まった額の棒グラフ">' + g + '</svg>' + (months.length > 24 ? '<p class="fine" style="margin:4px 0 0">グラフは最後の24か月分です。</p>' : '');
  $('#svList').innerHTML = months.slice().reverse().map((x) => '<li><button type="button" data-svm="' + x.m + '"><span class="mn">' + lab(x.m) + (x.m === tm ? '<small>途中</small>' : '') + '</span><span class="mv r ' + (x.left >= 0 ? 'plus' : 'minus') + '">' + (x.left >= 0 ? '+' : '') + sign(x.left) + '</span><span class="md">入金 ' + yen(x.inn) + '・出金 ' + yen(x.out) + '・累計 ' + sign(x.acc) + '</span></button></li>').join('');
}
$('#svPeriod').addEventListener('click', (e) => { const b = e.target.closest('[data-svp]'); if (!b || b.dataset.svp === svPeriod) return; svPeriod = b.dataset.svp; ls.set('kb-svp', svPeriod); renderSavings(); });
['#svFrom', '#svTo'].forEach((id) => $(id).addEventListener('change', renderSavings));
['#svChart', '#svList'].forEach((id) => $(id).addEventListener('click', (e) => {
  const b = e.target.closest('[data-svm]'); if (!b) return;
  setMonth(b.dataset.svm); $('#main').scrollTo({ top: 0, behavior: calmMotion() ? 'auto' : 'smooth' });
}));

// 設定の「毎月の入金」
function readDepForm() {
  const r = { h: {}, n: {} };
  document.querySelectorAll('#dep input[data-k]').forEach((i) => { r[i.dataset.k][i.dataset.f] = posInt(i.value.replace(/\D/g, '')); });
  return r;
}
function renderDepTotals() {
  const d = readDepForm();
  ['h', 'n'].forEach((k) => { $('#depSub-' + k).textContent = yen(depSum(d, k)); });
  $('#depTot').innerHTML = '<span>毎月の入金の合計</span><b class="r">' + yen(depSum(d)) + '</b>';
}
function renderDepForm(force) {
  if (!force && (depDirty || $('#dep').contains(document.activeElement))) { renderDepTotals(); return; }
  depDirty = false;
  const tm = today().slice(0, 7), v = planFor(tm) || depPlans[depPlans.length - 1] || cleanDep({});
  $('#dep').innerHTML = '<span></span>' + ['h', 'n'].map((k) => '<span class="dh"><span class="av sm r ' + k + '">' + esc(ini(k)) + '</span>' + esc(nameOf(k)) + '</span>').join('') +
    DEP_ITEMS.map(([f, l]) => '<span class="dl">' + l + '</span>' + ['h', 'n'].map((k) => '<label class="din"><input inputmode="numeric" data-k="' + k + '" data-f="' + f + '" value="' + fmtIn(v[k][f]) + '" placeholder="0" aria-label="' + esc(nameOf(k)) + 'の' + l + '"><span>円</span></label>').join('')).join('') +
    '<span class="dl">小計</span>' + ['h', 'n'].map((k) => '<b class="dsub r" id="depSub-' + k + '"></b>').join('');
  const first = depPlans[0];
  $('#depNote').textContent = first ? Number(first.from.slice(0, 4)) + '年' + Number(first.from.slice(5, 7)) + '月から、この金額で毎月計算しています。金額を変えて保存すると、その月から新しい金額になり、前の月の計算は変わりません。' : '一度入れておけば、毎月この金額で計算します。';
  renderDepTotals();
}
$('#dep').addEventListener('input', (e) => { const i = e.target.closest('input[data-k]'); if (!i) return; i.value = fmtIn(digits(i.value)); depDirty = true; renderDepTotals(); });
$('#depf').addEventListener('submit', (e) => {
  e.preventDefault(); if (!db) return;
  const tm = today().slice(0, 7), d = readDepForm();
  depPlans = depPlans.filter((p) => p.from !== tm).concat([{ from: tm, ...d }]).sort((p, q) => p.from.localeCompare(q.from));
  depDirty = false;
  F.setDoc(F.doc(db, 'settings', 'deposit'), { plans: depPlans, eb: me, ets: Date.now() }).catch(writeError);
  document.activeElement && document.activeElement.blur();
  renderDepForm(true); renderBank();
  toast('毎月の入金を保存しました（' + Number(tm.slice(5, 7)) + '月から）');
});

// ---------- プレミアムプラン（飾り）とバージョン履歴 ----------
// エラーの帯をヘッダーのすぐ下に出すため、ヘッダーの高さを測っておく
function setHdH() {
  const h = document.querySelector('#app header');
  if (h && h.offsetHeight) document.documentElement.style.setProperty('--hdH', h.offsetHeight + 'px');
}
if (document.fonts && document.fonts.ready) document.fonts.ready.then(() => { setHdH(); lcdFit(); });
// プレミアムプランのポップアップ（×か外側で閉じる）。退会は…検討しておきます
function renderPrem(step) {
  const b = $('#pBody');
  if (step === 'ask') b.innerHTML = '<p class="pmsg">本当に退会しますか？</p><div class="pbtns"><button class="ghost" type="button" data-pstep="info">やめる</button><button class="btn-quit" type="button" data-pstep="done">退会する</button></div>';
  else if (step === 'done') b.innerHTML = '<p class="pmsg">退会させるか検討しておきます</p><button class="primary r one" type="button" data-pstep="close">閉じる</button>';
  else b.innerHTML = '<p class="pmsg">プレミアムプラン加入中</p><p class="psub">（ふたり限定・ずっと無料）</p><button class="ghost pquit" type="button" data-pstep="ask">退会</button>';
  const f = b.querySelector('button'); if (f && step !== 'info') f.focus({ preventScroll: true });
}
function openPrem() {
  renderPrem('info'); $('#pbk').hidden = false; $('#pmodal').focus({ preventScroll: true });
  if ($('#pmodal').animate && !calmMotion()) $('#pmodal').animate([{ opacity: 0, transform: 'scale(.92)' }, { opacity: 1, transform: 'none' }], { duration: 200, easing: 'cubic-bezier(.3,1.3,.5,1)' });
  try { history.pushState({ kbSheet: 1 }, ''); } catch (_) { /* 戻るで閉じられないだけ */ }
}
function closePrem(fromBack) {
  if ($('#pbk').hidden) return;
  $('#pbk').hidden = true; $('#prem').focus({ preventScroll: true });
  if (!fromBack) popOwnState();
}
$('#prem').addEventListener('click', openPrem);
$('#pClose').addEventListener('click', () => closePrem());
$('#pbk').addEventListener('click', (e) => { if (e.target === e.currentTarget) closePrem(); });
$('#pBody').addEventListener('click', (e) => { const b = e.target.closest('[data-pstep]'); if (!b) return; if (b.dataset.pstep === 'close') closePrem(); else renderPrem(b.dataset.pstep); });
document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !$('#pbk').hidden) closePrem(); });

// 画面を横にして縦に戻したとき、古い大きさのまま描かれることがある（Androidのアプリ内）ので、実際の大きさを測って組み直す
function fitViewport() {
  const r = document.documentElement;
  r.style.setProperty('--app-w', window.innerWidth + 'px');
  r.style.setProperty('--app-h', window.innerHeight + 'px');
  moveNavInd(false); setHdH(); lcdFit(); kpFit();
}
// 電卓のキーが高くなったぶん、文字も少し大きくする
function kpFit() {
  const kp = $('#kp'), k = kp && kp.querySelector('[data-k="7"]');
  if (!k || !k.offsetHeight) return;
  const h = k.offsetHeight;
  kp.style.setProperty('--kf', Math.max(20, Math.min(26, Math.round(h * 0.4))) + 'px');
  kp.style.setProperty('--kfs', Math.max(16, Math.min(19, Math.round(h * 0.3))) + 'px');
}
if (window.ResizeObserver) new ResizeObserver(() => kpFit()).observe($('#kp'));
let fitTimers = [];
const vpMeta = document.querySelector('meta[name=viewport]'), VP = vpMeta ? vpMeta.getAttribute('content') : '';
function resetViewport() {
  if (!vpMeta) return;
  vpMeta.setAttribute('content', VP + ',maximum-scale=1');
  setTimeout(() => { vpMeta.setAttribute('content', VP); fitViewport(); }, 350);
}
function refit(e) {
  fitTimers.forEach(clearTimeout); fitViewport();
  if (e && e.type !== 'resize') resetViewport(); // 回転したときだけ
  fitTimers = [80, 300, 700, 1200].map((ms) => setTimeout(fitViewport, ms));
}
window.addEventListener('resize', refit);
window.addEventListener('orientationchange', refit);
if (screen.orientation && screen.orientation.addEventListener) screen.orientation.addEventListener('change', refit);
setTimeout(fitViewport, 0); // ほかの準備が終わってから
(function renderVersions() {
  const item = ([v, d, notes], i) => '<details class="vitem"' + (i === 0 ? ' open' : '') + '><summary><b class="r">v' + v + (i === 0 ? '（いまの版）' : '') + '</b><span>' + d + '</span><i class="chev" aria-hidden="true"></i></summary><ul>' + notes.map((n) => '<li>' + esc(n) + '</li>').join('') + '</ul></details>';
  $('#vers').innerHTML = '<details class="vbox"><summary><span>' + esc(APP_NAME) + ' v' + VERSIONS[0][0] + '（いまの版）</span><i class="chev" aria-hidden="true"></i></summary><div class="vacc">' + VERSIONS.map(item).join('') + '</div></details>';
})();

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
if (typeof CONFIG.CHARACTER_IMAGE === 'string' && CONFIG.CHARACTER_IMAGE.trim()) { $('#charaImg').src = CONFIG.CHARACTER_IMAGE.trim(); $('#celImg').src = CONFIG.CHARACTER_IMAGE.trim(); }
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
  autoRent(); renderAdd();
  if (away < AWAY_MS) return;
  picked = {}; shownKey = ''; buddyShown = false; renderBuddy();
}
const wentAway = () => { if (!hiddenAt) hiddenAt = Date.now(); };
document.addEventListener('visibilitychange', () => (document.hidden ? wentAway() : reopened()));
document.addEventListener('pause', wentAway); document.addEventListener('resume', reopened); // Androidアプリ版

// ---------- 操作 ----------
// Androidの「戻る」：いちばん上に開いている画面だけを閉じる
// （×などで閉じたときは自分で積んだ履歴を戻すので、そのときの「戻る」は無視する）
// 長押しで出るコピー等のメニューを止める（入力欄は除く）
document.addEventListener('contextmenu', e => {
  if (!e.target.closest || !e.target.closest('input,textarea,select,[contenteditable],.msg code')) e.preventDefault();
});

let skipPop = 0;
// 確認のポップアップ（「やめる」「外側」「戻る」「Esc」は false）
let confirmResolve = null;
function askConfirm({ title, msg, yes = 'OK', no = 'やめる' }) {
  if (confirmResolve) confirmResolve(false);
  return new Promise((res) => {
    confirmResolve = res;
    $('#cTitle').textContent = title; $('#cMsg').textContent = msg || ''; $('#cYes').textContent = yes; $('#cNo').textContent = no;
    $('#cbk').hidden = false; $('#cNo').focus({ preventScroll: true });
    if ($('#cmodal').animate && !calmMotion()) $('#cmodal').animate([{ opacity: 0, transform: 'scale(.92)' }, { opacity: 1, transform: 'none' }], { duration: 180, easing: 'cubic-bezier(.3,1.3,.5,1)' });
  });
}
function closeConfirm(ok) {
  if ($('#cbk').hidden) return;
  $('#cbk').hidden = true; const r = confirmResolve; confirmResolve = null; if (r) r(!!ok);
}
$('#cYes').addEventListener('click', () => closeConfirm(true));
$('#cNo').addEventListener('click', () => closeConfirm(false));
$('#cbk').addEventListener('click', (e) => { if (e.target === e.currentTarget) closeConfirm(false); });
window.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !$('#cbk').hidden) { e.stopImmediatePropagation(); closeConfirm(false); } }, true);
function popOwnState() { if (history.state && (history.state.kbSheet || history.state.kbView)) { skipPop++; history.back(); } }
window.addEventListener('popstate', () => {
  if (skipPop) { skipPop--; return; }
  if (!$('#rview').hidden) { $('#rview').hidden = true; return; }
  // 確認のポップアップは自分では履歴を積まないので、「戻る」で消えた下の画面の分を積み直す
  if (!$('#cbk').hidden) { closeConfirm(false); try { history.pushState({ kbSheet: 1 }, ''); } catch (_) { /* なにもしない */ } return; }
  if (!$('#tbk').hidden) { closeTypes(true); return; }
  if (!$('#pbk').hidden) { closePrem(true); return; }
  if (!$('#mbk').hidden) { closePicker(true); return; }
  if (!$('#ebk').hidden) closeEdit(true);
});
const calmMotion = () => window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
function show(v) {
  const was = (document.querySelector('nav button[aria-current=page]') || {}).dataset;
  ['add', 'list', 'sum', 'bank', 'set'].forEach((k) => { $('#v-' + k).hidden = k !== v; });
  if (v === 'sum' && me) renderSum();
  if (v === 'bank' && me) renderBank();
  if (v === 'add') requestAnimationFrame(() => { setHdH(); lcdFit(); kpFit(); if (drumReady) drumPaint(); });
  document.querySelectorAll('nav button').forEach((b) => { if (b.dataset.v === v) b.setAttribute('aria-current', 'page'); else b.removeAttribute('aria-current'); });
  $('#main').scrollTop = 0;
  moveNavInd(true);
  // 画面の中身もふわっと切り替える
  const pane = $('#v-' + v);
  if (was && was.v !== v && pane.animate && !calmMotion()) pane.animate([{ opacity: 0, transform: 'translateY(6px)' }, { opacity: 1, transform: 'none' }], { duration: 220, easing: 'ease-out' });
}
// 下のボタンの楕円：すぐ跳ばずに、のびながら「ヌルッ」と次のボタンへ動く。
// ＋へ行くときは、すべりながら丸くなって＋の下に入って消える（＋から出るときはその逆）。＋のまわりには残さない
const IND_W = 46, IND_H = 32, HALO = 60;
let indPos = null; // { cx, cy, w, h }
function moveNavInd(animate) {
  const ind = $('#nind'), bar = ind && ind.parentElement, cur_ = document.querySelector('nav button[aria-current=page]');
  const anyNi = document.querySelector('nav .ni');
  if (!ind || !cur_ || !anyNi) return;
  const br = bar.getBoundingClientRect(); if (!br.width) return;
  const onFab = cur_.classList.contains('nfab');
  const tr = (cur_.querySelector('.ni') || cur_.querySelector('.fab')).getBoundingClientRect(), nr = anyNi.getBoundingClientRect();
  const cyTab = nr.top - br.top + nr.height / 2;
  const next = onFab ? { cx: tr.left - br.left + tr.width / 2, cy: tr.top - br.top + tr.height / 2, w: HALO, h: HALO } : { cx: tr.left - br.left + tr.width / 2, cy: cyTab, w: IND_W, h: IND_H };
  const K = (p, extra) => Object.assign({ transform: 'translate(' + (p.cx - p.w / 2).toFixed(1) + 'px,' + (p.cy - p.h / 2).toFixed(1) + 'px)', width: p.w.toFixed(1) + 'px', height: p.h.toFixed(1) + 'px' }, extra || {});
  const prev = indPos;
  if (animate && prev && ind.animate && !calmMotion() && (Math.abs(prev.cx - next.cx) > 1 || prev.w !== next.w)) {
    const wasFab = prev.w === HALO, dist = Math.abs(next.cx - prev.cx), st = 1 + Math.min(dist / 120, 0.9);
    const mid = { cx: (prev.cx + next.cx) / 2, cy: cyTab, w: IND_W * st, h: IND_H * 0.86 };
    let frames;
    if (onFab && !wasFab) { // 楕円 → すべる → 丸くなって＋の下へ → 消える
      const near = { cx: next.cx, cy: cyTab - 2, w: 50, h: 44 };
      frames = [K(prev, { opacity: 1 }), K(mid, { opacity: 1, offset: 0.4 }), K(near, { opacity: 1, offset: 0.72 }), K(next, { opacity: 1, offset: 0.9 }), K(next, { opacity: 0 })];
    } else if (wasFab && !onFab) { // ＋の下から丸が出てくる → 楕円にのびて → すべる
      const near = { cx: prev.cx, cy: cyTab - 2, w: 50, h: 44 };
      frames = [K(prev, { opacity: 0 }), K(prev, { opacity: 1, offset: 0.1 }), K(near, { opacity: 1, offset: 0.3 }), K(mid, { opacity: 1, offset: 0.62 }), K(next, { opacity: 1 })];
    } else frames = [K(prev), K(mid, { offset: 0.45 }), K(next)];
    ind.animate(frames, { duration: 400 + Math.min(dist, 240) * 0.5 + (onFab !== wasFab ? 160 : 0), easing: 'cubic-bezier(.45,0,.2,1)' });
  }
  const f = K(next); ind.style.transform = f.transform; ind.style.width = f.width; ind.style.height = f.height;
  ind.classList.toggle('on', !onFab); indPos = next;
}
window.addEventListener('resize', () => moveNavInd(false));
if (document.fonts && document.fonts.ready) document.fonts.ready.then(() => moveNavInd(false));
document.querySelector('nav').addEventListener('click', (e) => { const b = e.target.closest('button[data-v]'); if (b) show(b.dataset.v); });
function setMonth(m) { if (m === cur) return; cur = m; render(); sub(); }
$('#prev').addEventListener('click', () => setMonth(addM(cur, -1)));
$('#next').addEventListener('click', () => setMonth(addM(cur, 1)));
let pickYear = 0;
function renderPicker() {
  const tm = today().slice(0, 7), tot = monthTotals();
  $('#yLab').textContent = pickYear + '年';
  $('#mgrid').innerHTML = Array.from({ length: 12 }, (_, i) => {
    const m = pickYear + '-' + pad(i + 1), v = tot[m];
    return '<button type="button" class="mcell' + (m === tm ? ' now' : '') + (m > tm ? ' fut' : '') + '" data-m="' + m + '" aria-pressed="' + (m === cur) + '"><b>' + (i + 1) + '月</b><small>' + (v ? calAmt(v) : '') + '</small></button>';
  }).join('');
}
function openPicker() {
  pickYear = Number(cur.slice(0, 4)); renderPicker();
  $('#mbk').hidden = false; $('#msheet').focus({ preventScroll: true });
  try { history.pushState({ kbSheet: 1 }, ''); } catch (_) { /* 戻るで閉じられないだけ */ }
  if (stats.key !== statsKey()) loadStats();
}
function closePicker(fromBack) {
  if ($('#mbk').hidden) return;
  $('#mbk').hidden = true; $('#mlab').focus({ preventScroll: true });
  if (!fromBack) popOwnState();
}
$('#mlab').addEventListener('click', openPicker);
$('#mClose').addEventListener('click', () => closePicker());
$('#mbk').addEventListener('click', (e) => { if (e.target === e.currentTarget) closePicker(); });
document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !$('#mbk').hidden) closePicker(); });
$('#yPrev').addEventListener('click', () => { pickYear--; renderPicker(); });
$('#yNext').addEventListener('click', () => { pickYear++; renderPicker(); });
$('#mgrid').addEventListener('click', (e) => { const b = e.target.closest('[data-m]'); if (!b) return; setMonth(b.dataset.m); closePicker(); });
$('#mToday').addEventListener('click', () => { setMonth(today().slice(0, 7)); closePicker(); });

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

// ---------- 記録（電卓） ----------
// 液晶は電卓のような7セグメントの数字。うしろに消えている「8」をうっすら出す（1けたずつ同じ枠に重ねるのでずれない）
const LCD_POS = 6, CALC_MAX = 9999999;
let calc = { cur: '0', acc: null, op: null, fresh: false };
function lcdHtml(v) {
  const s = String(Math.round(v)), n = Math.max(LCD_POS, s.length);
  let h = '';
  for (let k = n - 1; k >= 0; k--) {
    const ch = k < s.length ? s[s.length - 1 - k] : '';
    h += '<span class="d"><i>8</i><b>' + ch + '</b></span>';
    if (k > 0 && k % 3 === 0) h += '<span class="c"><i></i>' + (k < s.length ? '<b></b>' : '') + '</span>';
  }
  return '<span class="lrow">' + h + '</span>';
}
function lcdFit() {
  const el = $('#digs'), row = el && el.firstChild;
  if (!row) return;
  el.style.fontSize = '56px';
  const r = row.getBoundingClientRect().width, a = el.clientWidth;
  if (r > 0 && a > 0) el.style.fontSize = Math.max(24, Math.min(56, Math.floor(56 * a / r))) + 'px';
}
function lcdShow(n) {
  $('#digs').innerHTML = lcdHtml(n); lcdFit();
  $('#opi').textContent = calc.op || '';
  $('#lcdText').textContent = '金額 ' + yen(n) + (calc.op ? '（' + calc.op + ' の途中）' : '');
}
const calcOp = (a, b, o) => {
  const r = o === '+' ? a + b : o === '−' ? a - b : o === '×' ? a * b : (b ? a / b : a);
  return Math.min(CALC_MAX, Math.max(0, Math.round(r)));
};
// 計算の途中なら答えを出して、液晶の金額を返す
function calcSettle() {
  let v = +calc.cur;
  if (calc.op) v = calc.fresh ? calc.acc : calcOp(calc.acc, +calc.cur, calc.op);
  calc = { cur: String(v), acc: null, op: null, fresh: true };
  lcdShow(v); return v;
}
function calcSet(v) {
  v = Math.min(CALC_MAX, Math.max(0, Math.round(Number(v) || 0)));
  calc = { cur: String(v), acc: null, op: null, fresh: v > 0 };
  lcdShow(v);
}
function calcKey(k) {
  if (/^\d+$/.test(k)) {
    if (calc.fresh) { calc.cur = '0'; calc.fresh = false; }
    if (calc.cur.length >= 7) return;
    calc.cur = calc.cur === '0' ? (k === '00' ? '0' : k) : (calc.cur + k).slice(0, 7);
    lcdShow(+calc.cur); return;
  }
  if (k === 'AC') { calcSet(0); return; }
  if (k === 'Del') {
    if (calc.op && calc.fresh) return;
    calc.fresh = false; calc.cur = calc.cur.slice(0, -1) || '0'; lcdShow(+calc.cur); return;
  }
  if (k === 'REC') { record(); return; }
  if (calc.acc === null) calc.acc = +calc.cur; else if (!calc.fresh) calc.acc = calcOp(calc.acc, +calc.cur, calc.op);
  calc.op = k; calc.fresh = true; lcdShow(calc.acc);
}
$('#kp').addEventListener('click', (e) => { const b = e.target.closest('[data-k]'); if (b) calcKey(b.dataset.k); });
// パソコンのキーボードでも打てるように（入力欄にいるときと、ほかの画面が開いているときは何もしない）
document.addEventListener('keydown', (e) => {
  if ($('#v-add').hidden || $('#app').hidden || e.ctrlKey || e.metaKey || e.altKey) return;
  if (!$('#tbk').hidden || !$('#ebk').hidden || !$('#mbk').hidden || !$('#pbk').hidden || !$('#cbk').hidden || !$('#rview').hidden) return;
  if (e.target.closest && e.target.closest('input,textarea,select,[contenteditable]')) return;
  const map = { '+': '+', '-': '−', '*': '×', '/': '÷', Backspace: 'Del', Delete: 'AC', Enter: 'REC' };
  const k = /^\d$/.test(e.key) ? e.key : map[e.key];
  if (!k || (k === 'REC' && e.target.closest && e.target.closest('button,[role=button]'))) return;
  e.preventDefault(); calcKey(k);
});

// 上に出るエラー（赤い帯）。閉じるボタンはなく、少したつとふわっと消える
let xerrAnim = null, xerrTimer = 0;
function flashErr(t) {
  const el = $('#xerr'); $('#xerrT').textContent = t;
  if (xerrAnim) xerrAnim.cancel();
  clearTimeout(xerrTimer);
  if (!el.animate) { el.style.opacity = '1'; xerrTimer = setTimeout(() => { el.style.opacity = '0'; }, 2400); return; }
  const move = calmMotion() ? ['none', 'none'] : ['translateY(-6px)', 'none'];
  xerrAnim = el.animate([{ opacity: 0, transform: move[0] }, { opacity: 1, transform: move[1], offset: 0.07 }, { opacity: 1, transform: 'none', offset: 0.75 }, { opacity: 0, transform: 'none' }], { duration: 2800, easing: 'ease-out', fill: 'forwards' });
}

// ---------- 種別のドラム（上下に回して選ぶ。タップで一覧） ----------
const DN = CATS.length, DSTEP = 360 / DN, DIH = 22, DR = DIH / 2 / Math.tan(DSTEP / 2 * Math.PI / 180), DPX = DR * DSTEP * Math.PI / 180, DTAU = 325;
var drumReady = false, drumPos = Math.max(0, CATS.indexOf(sel.cat)), drumShown = -1, drumRaf = 0, drumAnim = 0, drumDrag = null, drumWheelT = 0, drumTapped = false;
function drumIdx(p) { return ((Math.round(p) % DN) + DN) % DN; }
$('#cyl').innerHTML = CATS.map((c, i) => '<div class="it" role="option" aria-selected="false" style="transform:rotateX(' + (-i * DSTEP) + 'deg) translateZ(' + DR.toFixed(2) + 'px)">' + esc(c) + '</div>').join('');
const drumItems = [...$('#cyl').children];
let shadeC = [246, 201, 210];
function readShade() {
  const h = getComputedStyle(document.documentElement).getPropertyValue('--shade').trim().replace('#', '');
  if (/^[0-9a-f]{6}$/i.test(h)) shadeC = [0, 2, 4].map((i) => parseInt(h.substr(i, 2), 16));
}
function drumPaint() {
  drumRaf = 0;
  $('#cyl').style.transform = 'translateZ(' + (-DR).toFixed(2) + 'px) rotateX(' + (drumPos * DSTEP).toFixed(3) + 'deg)';
  for (let i = 0; i < DN; i++) {
    let a = ((drumPos - i) * DSTEP) % 360; if (a > 180) a -= 360; if (a < -180) a += 360;
    const t = 1 - Math.max(0, Math.cos(a * Math.PI / 180)); // 正面から離れるほど少し色をつけて、筒の丸みを出す
    drumItems[i].style.background = 'rgb(' + shadeC.map((c) => Math.round(255 - (255 - c) * t)).join(',') + ')';
  }
  const k = drumIdx(drumPos);
  if (k !== drumShown) {
    if (drumShown >= 0) { drumItems[drumShown].classList.remove('on'); drumItems[drumShown].setAttribute('aria-selected', 'false'); }
    drumItems[k].classList.add('on'); drumItems[k].setAttribute('aria-selected', 'true'); drumShown = k;
    sel.cat = CATS[k];
    $('#drum').setAttribute('aria-label', '種別：' + CATS[k] + '（上下に回して選ぶ・タップで一覧）');
  }
}
const drumReq = () => { if (!drumRaf) drumRaf = requestAnimationFrame(drumPaint); };
function drumStop() { if (drumAnim) cancelAnimationFrame(drumAnim); drumAnim = 0; }
// 指をはなしたあと、だんだん遅くなって1つの種別にぴったり止まる
function drumGlide(target) {
  drumStop();
  if (calmMotion()) { drumPos = target; drumPaint(); return; }
  const from = drumPos, amp = target - from, t0 = performance.now();
  const f = (now) => {
    const r = Math.exp(-(now - t0) / DTAU); drumPos = target - amp * r;
    if (Math.abs(amp * r) < 0.002) { drumPos = target; drumPaint(); drumAnim = 0; return; }
    drumPaint(); drumAnim = requestAnimationFrame(f);
  };
  drumAnim = requestAnimationFrame(f);
}
const drumNear = (cat) => { const i = CATS.indexOf(cat), r = Math.round(drumPos); return i < 0 ? r : r + ((i - drumIdx(r)) % DN + DN + DN / 2) % DN - DN / 2; };
function drumJump(cat) { drumStop(); drumPos = drumNear(cat); drumPaint(); }
function drumSpinTo(cat) { if (CATS.includes(cat)) drumGlide(drumNear(cat)); }
const drum = $('#drum');
drum.addEventListener('pointerdown', (e) => {
  drumStop(); clearTimeout(drumWheelT); drumTapped = false;
  drumDrag = { id: e.pointerId, y: e.clientY, p: drumPos, moved: false, h: [[e.timeStamp, drumPos]] };
  try { drum.setPointerCapture(e.pointerId); } catch (_) { /* なにもしない */ }
});
drum.addEventListener('pointermove', (e) => {
  const d = drumDrag; if (!d || e.pointerId !== d.id) return;
  const dy = e.clientY - d.y; if (Math.abs(dy) > 4) d.moved = true; if (!d.moved) return;
  drumPos = d.p - dy / DPX; d.h.push([e.timeStamp, drumPos]);
  while (d.h.length > 2 && e.timeStamp - d.h[0][0] > 100) d.h.shift();
  drumReq();
});
function drumEnd(e) {
  const d = drumDrag; if (!d || e.pointerId !== d.id) return; drumDrag = null;
  if (!d.moved) { drumGlide(Math.round(drumPos)); drumTapped = e.type === 'pointerup'; return; }
  const a = d.h[0], b = d.h[d.h.length - 1], dt = b[0] - a[0], v = dt > 8 ? (b[1] - a[1]) / dt : 0;
  drumGlide(Math.round(drumPos + Math.max(-12, Math.min(12, v * DTAU))));
}
drum.addEventListener('pointerup', drumEnd);
drum.addEventListener('pointercancel', drumEnd);
// 1回タップしたら一覧を出す（指をはなした瞬間ではなく、タップが確定してから開く。すぐ閉じないように）
drum.addEventListener('click', () => { if (drumTapped) { drumTapped = false; openTypes(); } });
drum.addEventListener('touchmove', (e) => { e.preventDefault(); }, { passive: false }); // ドラムの上では画面をスクロールしない
drum.addEventListener('wheel', (e) => {
  e.preventDefault(); drumStop();
  drumPos += (e.deltaMode === 1 ? e.deltaY * 33 : e.deltaY) / 100; drumReq();
  clearTimeout(drumWheelT); drumWheelT = setTimeout(() => drumGlide(Math.round(drumPos)), 130);
}, { passive: false });
drum.addEventListener('keydown', (e) => {
  if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); drumGlide(Math.round(drumPos) + (e.key === 'ArrowDown' ? 1 : -1)); }
  else if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); openTypes(); }
});

// 種別の一覧（ポップアップ）
let typesOpenedAt = 0;
const typesTooSoon = () => performance.now() - typesOpenedAt < 350;
function openTypes() {
  $('#tChips').innerHTML = CATS.map((c) => '<button type="button" class="chip" data-tc="' + esc(c) + '" aria-pressed="' + (c === sel.cat) + '">' + esc(c) + '</button>').join('');
  typesOpenedAt = performance.now();
  $('#tbk').hidden = false; $('#tmodal').focus({ preventScroll: true });
  if ($('#tmodal').animate && !calmMotion()) {
    $('#tbk').animate([{ opacity: 0 }, { opacity: 1 }], { duration: 160, easing: 'ease-out' });
    $('#tmodal').animate([{ opacity: 0, transform: 'scale(.94)' }, { opacity: 1, transform: 'none' }], { duration: 200, easing: 'cubic-bezier(.2,.8,.2,1)' });
  }
  try { history.pushState({ kbSheet: 1 }, ''); } catch (_) { /* 戻るで閉じられないだけ */ }
}
function closeTypes(fromBack) {
  if ($('#tbk').hidden) return;
  $('#tbk').hidden = true; drum.focus({ preventScroll: true });
  if (!fromBack) popOwnState();
}
$('#tChips').addEventListener('click', (e) => {
  if (typesTooSoon()) return;
  const b = e.target.closest('[data-tc]'); if (!b) return;
  $('#tChips').querySelectorAll('[data-tc]').forEach((x) => x.setAttribute('aria-pressed', String(x === b)));
  const c = b.dataset.tc;
  setTimeout(() => { closeTypes(); drumSpinTo(c); }, 120);
});
$('#tClose').addEventListener('click', () => { if (!typesTooSoon()) closeTypes(); });
$('#tbk').addEventListener('click', (e) => { if (e.target === e.currentTarget && !typesTooSoon()) closeTypes(); });
document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !$('#tbk').hidden) closeTypes(); });

// 記録したときのお祝い（いつものキャラクターが出てくる）
let celTimer = 0, celRays = null, celOut = null;
// お祝いの言葉。記録するたびにランダム。「ぽぴん！」はレア（2%）。直前と同じ言葉は出さない
const CEL_WORDS = ['記録したよ！', '記録完了！', 'Nice Cash', 'あっぱれ！', 'Excellent！', 'Congratulations！', 'なちかちのかちかち', 'GGWP'];
const CEL_RARE = 'ぽぴん！', CEL_RARE_RATE = 0.02;
let celLast = '';
function celWord(cat, v) {
  if (celLast !== CEL_RARE && Math.random() < CEL_RARE_RATE) return (celLast = CEL_RARE);
  const pool = CEL_WORDS.slice();
  if (cat === '食費') pool.push('今日は何食べよう！');
  if (v >= 3000) pool.push('ちょっと使いすぎか！');
  const c = pool.filter((w) => w !== celLast);
  return (celLast = c[Math.floor(Math.random() * c.length)]);
}
// 長い言葉は、画面の幅に収まるまで文字を小さくする
function celFit() {
  const h = $('#celH'), cel = $('#cel');
  const max = cel.clientWidth - (parseFloat(getComputedStyle(cel).paddingLeft) || 0) - (parseFloat(getComputedStyle(cel).paddingRight) || 0);
  let s = 38; h.style.fontSize = s + 'px';
  while (h.scrollWidth > max && s > 22) { s--; h.style.fontSize = s + 'px'; }
}
function celebrate(cat, v, memo) {
  const cel = $('#cel');
  const word = celWord(cat, v);
  $('#celH').textContent = word;
  $('#celSum').textContent = cat + '　' + yen(v) + (memo ? '（' + memo + '）' : '');
  if (celOut) { celOut.cancel(); celOut = null; }
  cel.hidden = false;
  celFit();
  if (document.fonts && document.fonts.load) document.fonts.load('900 38px "Noto Sans JP"', word).then(() => { if (!cel.hidden && $('#celH').textContent === word) celFit(); }).catch(() => {});
  clearTimeout(celTimer); celTimer = setTimeout(closeCel, 2200);
  if (!cel.animate || calmMotion()) return;
  cel.animate([{ opacity: 0 }, { opacity: 1 }], { duration: 180, easing: 'ease-out' });
  if (celRays) celRays.cancel();
  celRays = $('#rays').animate([{ transform: 'translate(-50%,-50%) rotate(0deg)' }, { transform: 'translate(-50%,-50%) rotate(360deg)' }], { duration: 14000, iterations: Infinity });
  const img = $('#celImg');
  img.animate([{ transform: 'translateY(60px) scale(.3)', opacity: 0 }, { transform: 'translateY(-14px) scale(1.12)', opacity: 1, offset: 0.55 }, { transform: 'translateY(2px) scale(.96)', offset: 0.78 }, { transform: 'none' }], { duration: 640, easing: 'cubic-bezier(.2,.8,.2,1)' });
  img.animate([{ transform: 'none' }, { transform: 'translateY(-10px) rotate(-5deg)' }, { transform: 'none' }, { transform: 'translateY(-10px) rotate(5deg)' }, { transform: 'none' }], { duration: 900, delay: 640, easing: 'ease-in-out' });
  $('#celH').animate([{ transform: 'scale(.3)', opacity: 0 }, { transform: 'scale(1.18)', opacity: 1, offset: 0.5 }, { transform: 'scale(.94)', offset: 0.72 }, { transform: 'scale(1.03)', offset: 0.86 }, { transform: 'none', opacity: 1 }], { duration: 520, delay: 200, easing: 'ease-out', fill: 'backwards' });
  $('#celSum').animate([{ opacity: 0, transform: 'translateY(8px)' }, { opacity: 1, transform: 'none' }], { duration: 300, delay: 420, fill: 'backwards' });
  document.querySelectorAll('#cel .spk').forEach((s, i) => s.animate([{ transform: 'scale(0) rotate(0deg)', opacity: 0 }, { transform: 'scale(1.25) rotate(45deg)', opacity: 1, offset: 0.45 }, { transform: 'scale(0) rotate(90deg)', opacity: 0 }], { duration: 900, delay: 260 + i * 110, iterations: 2, easing: 'ease-out' }));
}
function closeCel() {
  clearTimeout(celTimer);
  const cel = $('#cel'); if (cel.hidden) return;
  const done = () => { cel.hidden = true; if (celRays) { celRays.cancel(); celRays = null; } };
  if (!cel.animate || calmMotion()) { done(); return; }
  if (celOut) return;
  celOut = cel.animate([{ opacity: 1 }, { opacity: 0 }], { duration: 220, easing: 'ease-in', fill: 'forwards' });
  celOut.onfinish = () => { const a = celOut; celOut = null; done(); if (a) a.cancel(); };
}
$('#cel').addEventListener('click', closeCel);

// テーマの色（設定）。このスマホだけに保存（theme.js）
function renderThemes() {
  const T = window.KB_THEME, box = $('#themes');
  if (!T) { box.innerHTML = '<p class="fine">テーマを読み込めませんでした。</p>'; return; }
  box.innerHTML = T.list.map(([id, name]) => {
    const v = T.themes[id];
    return '<button type="button" data-th="' + id + '" aria-pressed="' + (id === T.current) + '"><span class="tchk" aria-hidden="true"><svg viewBox="0 0 24 24"><path d="M5 12.5l4.5 4.5L19 7.5"/></svg></span><span class="tdot" aria-hidden="true" style="background:' + v.head + '"><i style="background:' + v.pale + '"></i></span>' + esc(name) + '</button>';
  }).join('');
}
$('#themes').addEventListener('click', (e) => {
  const b = e.target.closest('[data-th]'), T = window.KB_THEME;
  if (!b || !T || b.dataset.th === T.current) return;
  T.set(b.dataset.th); readShade(); drumPaint(); renderThemes(); setHdH();
  const nm = (T.list.find((x) => x[0] === b.dataset.th) || [])[1] || '';
  toast('テーマを「' + nm + '」にしました');
});
readShade(); drumPaint(); calcSet(0); drumReady = true;
$('#date').value = today(); var dateDefault = today(); // 日がかわったら、さわっていない日付欄を今日に戻すため

$('#list').addEventListener('click', (e) => { const b = e.target.closest('[data-id]'); if (b) openEdit(b.dataset.id, b); });
$('#filter').addEventListener('click', (e) => { const b = e.target.closest('[data-f]'); if (!b) return; filter = b.dataset.f; renderList(); });
$('#lview').addEventListener('click', (e) => { const b = e.target.closest('[data-lv]'); if (!b || b.dataset.lv === lview) return; lview = b.dataset.lv; ls.set('kb-lview', lview); renderList(); });
$('#list').addEventListener('click', (e) => {
  const d = e.target.closest('[data-d]');
  if (d) { calSel = d.dataset.d === calSel ? null : d.dataset.d; renderList(); return; }
  const a = e.target.closest('[data-addday]');
  if (a) { $('#date').value = a.dataset.addday; show('add'); toast(dayLabel(a.dataset.addday) + 'の記録を入力できます'); }
});
const pickPie = (c) => { pieSel = c && c !== pieSel ? c : null; renderSum(); };
$('#pie').addEventListener('click', (e) => { const p = e.target.closest('[data-pc]'); pickPie(p ? p.dataset.pc : null); });
$('#pieList').addEventListener('click', (e) => { const p = e.target.closest('[data-pc]'); if (p) pickPie(p.dataset.pc); });
$('#sview').addEventListener('click', (e) => { const b = e.target.closest('[data-sv]'); if (!b || b.dataset.sv === sumView) return; sumView = b.dataset.sv; ls.set('kb-sview', sumView); renderSum(); });
$('#trChart').addEventListener('click', (e) => { const b = e.target.closest('[data-tm]'); trSel = b && b.dataset.tm !== trSel ? b.dataset.tm : ''; renderTrend(); });
$('#sumTrend').addEventListener('click', (e) => { const b = e.target.closest('[data-gom]'); if (!b) return; trSel = ''; sumView = 'month'; ls.set('kb-sview', sumView); setMonth(b.dataset.gom); renderSum(); $('#main').scrollTop = 0; });
$('#pieList').addEventListener('keydown', (e) => { const p = e.target.closest('[data-pc]'); if (p && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); pickPie(p.dataset.pc); } });

// ---------- 記録の編集（明細からひらくシート） ----------
let editId = null, eCat = '', ePayer = 'h', eArmed = false, eFrom = null;
let eRc = { had: false, data: null, w: 0, h: 0, change: '', loading: false, err: false };
function renderERc() {
  const show = eRc.change === 'remove' ? null : eRc.data;
  let h;
  if (eRc.loading) h = '<p class="mu">写真を読み込み中…</p>';
  else if (show) h = '<div class="rcrow"><img class="rcth" data-rc="view" src="data:image/jpeg;base64,' + show + '" alt="レシートの写真（タップで大きく）"><div class="rcbtns"><button type="button" class="ghost" data-rc="pick">差し替え</button><button type="button" class="ghost" data-rc="remove">外す</button></div></div>' + (eRc.change === 'add' ? '<p class="mu">「保存する」で、この写真を保存します</p>' : '');
  else h = (eRc.err ? '<p class="mu">写真を読み込めませんでした。電波のよいところで開き直してください。</p>' : '') + (eRc.change === 'remove' ? '<p class="mu">「保存する」で、写真を外します</p>' : '') + '<button type="button" class="ghost wide" data-rc="pick">写真を追加</button>';
  $('#eRc').innerHTML = h;
}
$('#eRc').addEventListener('click', (e) => {
  const b = e.target.closest('[data-rc]'); if (!b) return;
  if (b.dataset.rc === 'pick') $('#eRcPick').click();
  else if (b.dataset.rc === 'view' && eRc.data) openViewer(eRc.data);
  else if (b.dataset.rc === 'remove') { if (eRc.had) eRc.change = 'remove'; else eRc = { ...eRc, data: null, change: '' }; renderERc(); }
});
$('#eRcPick').addEventListener('change', (e) => {
  const f = e.target.files && e.target.files[0]; e.target.value = ''; if (!f) return;
  receiptForSave(f).then((r) => { eRc = { ...eRc, data: r.data, w: r.w, h: r.h, change: 'add', err: false }; renderERc(); }).catch(() => toast('写真を開けませんでした'));
});
const eAmt = $('#eAmt');
const setEAmt = (v) => { eAmt.value = v ? Number(v).toLocaleString('ja-JP') : ''; };
eAmt.addEventListener('input', () => {
  const d = eAmt.value.replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0)).replace(/\D/g, '').replace(/^0+/, '').slice(0, 9);
  setEAmt(d);
});
function renderEdit() {
  const cats = CATS.includes(eCat) ? CATS : CATS.concat([eCat]);
  $('#eCats').innerHTML = cats.map((c) => '<button type="button" class="chip" data-cat="' + esc(c) + '" aria-pressed="' + (c === eCat) + '">' + esc(c) + '</button>').join('');
  document.querySelectorAll('#ePay [data-p]').forEach((b) => { b.textContent = nameOf(b.dataset.p); b.setAttribute('aria-checked', String(b.dataset.p === ePayer)); });
  const d = $('#eDel'); d.classList.remove('armed'); d.textContent = 'この記録を削除';
}
function openEdit(id, from) {
  const x = entries.find((e) => e.id === id); if (!x || !db) return;
  editId = id; eCat = x.cat; ePayer = x.payer || x.by || me || 'h'; eArmed = false; eFrom = from || null;
  setEAmt(x.amt); $('#eDate').value = x.date; $('#eMemo').value = x.memo || '';
  eRc = { had: !!x.rc, data: rcCache[id] || null, w: 0, h: 0, change: '', loading: !!x.rc && !rcCache[id], err: false };
  renderERc();
  if (eRc.loading) {
    (async () => {
      try {
        const snap = await F.getDoc(F.doc(db, 'receipts', id));
        if (editId !== id) return;
        const d = snap.exists() ? snap.data() : null;
        if (d && d.img) rcCache[id] = d.img;
        eRc = { ...eRc, loading: false, data: (d && d.img) || null, err: !d };
      } catch (e) {
        if (editId !== id) return;
        eRc = { ...eRc, loading: false, err: true };
      }
      renderERc();
    })();
  }
  $('#eWho').textContent = (x.auto ? '毎月の家賃として自動で記録' : x.by ? nameOf(x.by) + 'が記入' : '') + (x.eb && x.eb !== x.by ? '・' + nameOf(x.eb) + 'が編集' : '');
  renderEdit();
  $('#ebk').hidden = false; $('#esheet').scrollTop = 0; $('#esheet').focus({ preventScroll: true });
  try { history.pushState({ kbSheet: 1 }, ''); } catch (_) { /* 戻るボタンで閉じられないだけ */ }
}
function closeEdit(fromBack) {
  if ($('#ebk').hidden) return;
  $('#ebk').hidden = true; editId = null; eArmed = false;
  if (document.activeElement && $('#ebk').contains(document.activeElement)) document.activeElement.blur();
  if (eFrom && document.body.contains(eFrom)) eFrom.focus({ preventScroll: true });
  if (!fromBack) popOwnState();
}
$('#eClose').addEventListener('click', () => closeEdit());
$('#eCancel').addEventListener('click', () => closeEdit());
$('#ebk').addEventListener('click', (e) => { if (e.target === e.currentTarget) closeEdit(); });
document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !$('#ebk').hidden) closeEdit(); });
$('#eCats').addEventListener('click', (e) => { const b = e.target.closest('[data-cat]'); if (!b) return; eCat = b.dataset.cat; eArmed = false; renderEdit(); });
$('#ePay').addEventListener('click', (e) => { const b = e.target.closest('[data-p]'); if (!b) return; ePayer = b.dataset.p; eArmed = false; renderEdit(); });
$('#ef').addEventListener('submit', (e) => {
  e.preventDefault();
  if (!editId || !db || !me) return;
  const v = parseInt(eAmt.value.replace(/\D/g, ''), 10);
  if (!v) { toast('金額を入れてください'); eAmt.focus(); return; }
  const old = entries.find((x) => x.id === editId);
  if (!old) { closeEdit(); toast('この記録はもうありません'); return; }
  const date = /^\d{4}-\d{2}-\d{2}$/.test($('#eDate').value) ? $('#eDate').value : old.date;
  const data = { date, month: date.slice(0, 7), cat: eCat, amt: v, payer: ePayer, memo: $('#eMemo').value.trim().slice(0, 60), by: old.by || me, ts: old.ts || Date.now(), eb: me, ets: Date.now() };
  if (old.auto) data.auto = old.auto;
  const rcChange = eRc.change, id = editId;
  if (rcChange === 'add' || (old.rc && rcChange !== 'remove')) data.rc = true;
  const changed = ['date', 'cat', 'amt', 'payer', 'memo'].some((k) => (old[k] || '') !== data[k]) || !!rcChange;
  if (rcChange === 'add') saveReceipt(id, eRc, data.month);
  if (rcChange === 'remove') { F.deleteDoc(F.doc(db, 'receipts', id)).catch(writeError); delete rcCache[id]; }
  const moved = data.month !== old.month;
  if (changed) F.setDoc(F.doc(db, 'entries', editId), data).catch(writeError);
  closeEdit();
  toast(!changed ? '変更はありませんでした' : moved ? '保存しました（' + Number(date.slice(5, 7)) + '月に移動）' : '保存しました');
});
$('#eDel').addEventListener('click', async () => {
  if (!editId || !db) return;
  const id = editId, old = entries.find((x) => x.id === id);
  const ok = await askConfirm({
    title: 'この記録を削除しますか？',
    msg: (old ? old.cat + '　' + yen(old.amt) + (old.memo ? '（' + old.memo + '）' : '') : '') + (old && old.rc ? '\nレシートの写真も一緒に消えます。' : ''),
    yes: '削除する',
  });
  if (!ok || editId !== id) return;
  F.deleteDoc(F.doc(db, 'entries', id)).catch(writeError);
  const rcTimer = old && old.rc ? setTimeout(() => { F.deleteDoc(F.doc(db, 'receipts', id)).catch(() => {}); delete rcCache[id]; }, 9000) : null;
  closeEdit();
  toast('削除しました', old ? ['元に戻す', () => {
    clearTimeout(rcTimer);
    const { id: _id, ...rest } = old; const data = { ...rest };
    Object.keys(data).forEach((k) => { if (data[k] === null || data[k] === undefined) delete data[k]; });
    F.setDoc(F.doc(db, 'entries', id), data).then(() => {}, writeError); toast('元に戻しました');
  }] : null);
});

// 「記録」を押したとき。支払った人は、このスマホを使う人（ログインしているアカウント）
function record() {
  if (!db || !me) return;
  const v = calcSettle();
  if (!v) { flashErr('金額を入れてください'); return; }
  if (!CATS.includes(sel.cat)) { flashErr('種別を選択してください'); return; }
  const payer = me;
  const date = /^\d{4}-\d{2}-\d{2}$/.test($('#date').value) ? $('#date').value : today();
  const base = { date, month: date.slice(0, 7), cat: sel.cat, amt: v, payer, memo: $('#memo').value.trim().slice(0, 60) };
  const ref = F.doc(F.collection(db, 'entries')), rc = pendingRc, id = rcId(ref);
  F.setDoc(ref, { ...base, by: me, ts: Date.now(), ...(rc ? { rc: true } : {}) }).catch(writeError);
  if (rc) saveReceipt(id, rc, base.month);
  pendingRc = null; renderRcPend();
  calcSet(0); $('#memo').value = ''; // 種別と日付はそのまま（続けて記録しやすいように）
  celebrate(base.cat, v, base.memo);
  toast(nameOf(payer) + ' 支払いで ' + yen(v) + ' を記録しました' + (rc ? '（写真つき）' : ''), ['取り消す', () => {
    F.deleteDoc(ref).catch(writeError);
    if (rc) { F.deleteDoc(F.doc(db, 'receipts', id)).catch(() => {}); delete rcCache[id]; }
    toast('取り消しました');
  }]);
  if (base.month !== cur) { cur = base.month; sub(); }
  render();
}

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
// 読み取りを速くするため、AIの「考える量」をいちばん少なくする（レシートの読み取りは簡単な作業なので十分）。
// モデルが対応していない設定だったときは、ひとつ上の設定 → 設定なし の順に自動で切り替える
const THINK_STEPS = ['MINIMAL', 'LOW', ''];
let aiModel = null, aiMods = null, aiCore = null, appCheck = null;
let thinkStep = (() => { const v = ls.get('kb-think'); return v === 'none' ? 2 : Math.max(0, THINK_STEPS.indexOf(v || 'MINIMAL')); })();
async function getAiModel() {
  if (aiModel) return aiModel;
  if (!SITE_KEY || /ここに/.test(SITE_KEY)) { const e = new Error('no-site-key'); e.code = 'kb/no-site-key'; throw e; }
  if (!aiMods) {
    const [mAc, mAi] = await Promise.all([import(GS('firebase-app-check')), import(GS('firebase-ai'))]);
    appCheck = mAc.initializeAppCheck(fbApp, { provider: new mAc.ReCaptchaV3Provider(SITE_KEY), isTokenAutoRefreshEnabled: true });
    aiCore = mAi.getAI(fbApp, { backend: new mAi.GoogleAIBackend() });
    aiMods = { mAc, mAi };
  }
  const lvl = THINK_STEPS[thinkStep], { mAi } = aiMods;
  const generationConfig = { responseMimeType: 'application/json', temperature: 0 };
  if (lvl) generationConfig.thinkingConfig = { thinkingLevel: (mAi.ThinkingLevel && mAi.ThinkingLevel[lvl]) || lvl };
  aiModel = mAi.getGenerativeModel(aiCore, { model: AI_MODEL, generationConfig });
  return aiModel;
}
// アプリを開いて少ししたら、読み取りの準備（部品の読み込みと App Check の確認）を先にすませておく
let aiWarm = false;
function warmAi() {
  if (aiWarm || !fbApp || !SITE_KEY || /ここに/.test(SITE_KEY)) return;
  aiWarm = true;
  getAiModel().then(() => aiMods.mAc.getToken(appCheck)).catch(() => { aiWarm = false; });
}

// 写真を、長い辺 maxSide・画素数 maxPixels までに小さくして JPEG（base64）にする
function imageToJpeg(file, maxSide, maxPixels, quality) {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(file), img = new Image();
    img.onload = () => {
      const W = img.naturalWidth, H = img.naturalHeight, k = Math.min(1, maxSide / Math.max(W, H), Math.sqrt(maxPixels / (W * H)));
      const c = document.createElement('canvas'); c.width = Math.max(1, Math.round(W * k)); c.height = Math.max(1, Math.round(H * k));
      const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.drawImage(img, 0, 0, c.width, c.height);
      URL.revokeObjectURL(url);
      resolve({ data: c.toDataURL('image/jpeg', quality).split(',')[1], w: c.width, h: c.height });
    };
    img.onerror = () => { URL.revokeObjectURL(url); reject(new Error('image')); };
    img.src = url;
  });
}
// AIに送る写真（約120万画素まで。細長いレシートでも幅が細くなりすぎないように）
const shrinkImage = (file) => imageToJpeg(file, 1600, 1.2e6, 0.8).then((r) => r.data);
// 保存する写真（文字が読める大きさで、1枚あたり400KBくらいまで）
async function receiptForSave(file) {
  let side = 1400, q = 0.62, r = null;
  for (let i = 0; i < 5; i++) {
    r = await imageToJpeg(file, side, 0.9e6, q);
    if (r.data.length < 550000) return r;
    q = Math.max(0.35, q - 0.08); side = Math.round(side * 0.85);
  }
  return r;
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
    const [data] = await Promise.all([shrinkImage(file), getAiModel()]);
    const parts = [receiptPrompt(), { inlineData: { data, mimeType: 'image/jpeg' } }];
    let res, retried = false;
    for (;;) {
      try { res = await aiModel.generateContent(parts); break; } catch (e) {
        // Google側が混んでいる（500番台）ときは、少し待って1回だけやり直す
        if (!retried && /\[5\d\d\b/.test(String((e && e.message) || ''))) { retried = true; await new Promise((r) => setTimeout(r, 1500)); continue; }
        // 「考える量」の設定にモデルが対応していないときだけ、設定をゆるめてやり直す
        const m = String((e && e.message) || '') + ' ' + String((e && e.code) || '');
        if (thinkStep < THINK_STEPS.length - 1 && /thinking|invalid[_ -]?argument|\[400\b|\b400\b/i.test(m)) {
          thinkStep++; ls.set('kb-think', THINK_STEPS[thinkStep] || 'none'); aiModel = null; await getAiModel(); continue;
        }
        throw e;
      }
    }
    const r = parseReceipt(res.response.text());
    if (!r.total) { toast('合計金額を読み取れませんでした。もう一度撮るか、手で入力してください', null, 5000); return; }
    calcSet(r.total);
    if (r.date) $('#date').value = r.date;
    if (r.category && CATS.includes(r.category)) drumSpinTo(r.category);
    if (r.store && !$('#memo').value.trim()) $('#memo').value = r.store;
    toast('読み取りました。内容を確かめて「記録」を押してください', null, 5000);
  } catch (err) {
    console.error(err);
    const text = String((err && err.message) || '') + ' ' + String((err && err.code) || '');
    const st = (text.match(/\[(\d{3})\b/) || [])[1] || '';
    const why = (text.split(']').slice(1).join(']').trim() || String((err && err.code) || text)).replace(/\s*\(AI\/[^)]*\)/g, '').replace(/\s+/g, ' ').trim().slice(0, 60);
    toast(
      /no-site-key/.test(text) ? 'config.js にreCAPTCHAのサイトキーが入っていません' :
      st === '429' || /quota|exhausted|RESOURCE_EXHAUSTED/i.test(text) ? '読み取りの回数が無料の上限に達しました。しばらく（長いときは翌日まで）待ってからどうぞ（429）' :
      st === '401' || /app.?check|attestation|recaptcha/i.test(text) ? 'アプリの確認（App Check）に失敗しました（' + (st || 'App Check') + '）' :
      st === '403' ? 'Firebaseで読み取りが許可されていません（403）：' + why :
      /Failed to fetch|NetworkError|network|timeout|aborted/i.test(text) && !st ? '通信できませんでした。電波のよいところでもう一度どうぞ' :
      /^image\b/.test(String(err && err.message)) ? '写真を開けませんでした' :
      /JSON|Unexpected token/i.test(text) && !st ? 'うまく読み取れませんでした。もう一度撮ってみてください' :
      '読み取れませんでした（' + (st ? st + '：' : '') + why + '）', null, 9000);
  } finally {
    box.classList.remove('busy'); $('#ocrState').textContent = '';
  }
}
['#ocrCam', '#ocrPick'].forEach((id) => {
  $(id).addEventListener('change', (e) => {
    const f = e.target.files && e.target.files[0]; e.target.value = ''; if (!f) return;
    readReceipt(f);
    receiptForSave(f).then((r) => { pendingRc = r; renderRcPend(); }).catch(() => {});
  });
});

// ---------- レシートの写真（Firestoreの receipts/{記録のID} に保存） ----------
let pendingRc = null; // 記録画面で、次に記録するときに一緒に保存する写真
const rcCache = {};   // 一度見た写真は読み直さない
const rcId = (ref) => ref.id || String(ref.path || '').split('/').pop();
function renderRcPend() {
  $('#rcPend').hidden = !pendingRc;
  if (pendingRc) $('#rcThumb').src = 'data:image/jpeg;base64,' + pendingRc.data;
}
$('#rcDrop').addEventListener('click', () => { pendingRc = null; renderRcPend(); toast('写真は保存しません'); });
$('#rcThumb').addEventListener('click', () => { if (pendingRc) openViewer(pendingRc.data); });
function saveReceipt(id, r, month) {
  rcCache[id] = r.data;
  return F.setDoc(F.doc(db, 'receipts', id), { img: r.data, w: r.w || 0, h: r.h || 0, month, by: me, ts: Date.now() }).catch(writeError);
}

// 写真を大きく見る（タップで拡大・もう一度タップで戻す）
function openViewer(data) {
  $('#rvImg').src = 'data:image/jpeg;base64,' + data;
  const v = $('#rview'); v.classList.remove('zoom'); v.hidden = false; $('#rvBox').scrollTo(0, 0); $('#rvClose').focus({ preventScroll: true });
  try { history.pushState({ kbView: 1 }, ''); } catch (_) { /* 戻るで閉じられないだけ */ }
}
function closeViewer() {
  if ($('#rview').hidden) return;
  $('#rview').hidden = true;
  popOwnState();
}
window.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !$('#rview').hidden) { e.stopImmediatePropagation(); closeViewer(); } }, true);
$('#rvClose').addEventListener('click', closeViewer);
$('#rvImg').addEventListener('click', () => $('#rview').classList.toggle('zoom'));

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
    ['年月', ...CATS, '合計', '1日平均', '1週平均'].map((v) => ({ v, s: S.head }))];
  const lastCatCol = col(CATS.length);
  months.forEach((mo) => {
    const xs = rows.filter((x) => x.month === mo), ri = m.length + 1, T = sumOf(xs), days = daysOf(mo) || 1;
    m.push([{ v: mLabel(mo), s: S.text }, ...CATS.map((c) => ({ v: sumOf(xs.filter((x) => x.cat === c)), s: S.yen })),
      { v: T, f: `SUM(B${ri}:${lastCatCol}${ri})`, s: S.yenBold }, { v: Math.round(T / days), s: S.yen }, { v: Math.round(T / weeksOf(days)), s: S.yen }]);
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
