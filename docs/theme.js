// 桃nuts+ のテーマの色（設定の「テーマの色」）
// ・このスマホだけに保存します（localStorage の kb-theme）
// ・画面が出る前に読み込んで色を当てるので、開いたときに色がちらつきません
(function () {
  var THEMES = {
    pink: {
      head: '#f07d90', onHead: '#ffffff', nbBg: 'rgba(255,255,255,.22)', hdLine: 'transparent',
      accent: '#f07d90', accentText: '#dc5068', tint: '#fdeef1', line: '#f3d8de',
      pale: '#fbe3e8', paleEdge: '#f3c4ce', shade: '#f6c9d2',
      ink: '#3b1f2b', mute: '#86656f', gray: '#b9a7ad',
      navBg: '#fdf3f5', navInd: '#fbd9e0', fabA: '#f598a7', fabB: '#ec6c82', fabA2: '#f28a9b', fabB2: '#e45a72', fabSh: 'rgba(236,108,130,.42)',
      soft: '#f7c3cc', soft2: '#f5a3b1', celBg: '#fff0f3', ray: '#fde0e7'
    },
    turq: {
      head: '#2ab3ad', onHead: '#ffffff', nbBg: 'rgba(255,255,255,.22)', hdLine: 'transparent',
      accent: '#2ab3ad', accentText: '#12837e', tint: '#e7f6f5', line: '#cbe9e7',
      pale: '#d6f1ef', paleEdge: '#ace0dc', shade: '#bfe6e3',
      ink: '#173236', mute: '#5a7a7d', gray: '#9db6b8',
      navBg: '#f1faf9', navInd: '#cdeeeb', fabA: '#4cc7c1', fabB: '#22a39d', fabA2: '#3dbab4', fabB2: '#1a948e', fabSh: 'rgba(34,163,157,.40)',
      soft: '#b5e4e1', soft2: '#8fd6d1', celBg: '#edf9f8', ray: '#d2f0ed'
    },
    orange: {
      head: '#f39a45', onHead: '#ffffff', nbBg: 'rgba(255,255,255,.24)', hdLine: 'transparent',
      accent: '#f39a45', accentText: '#cf6c14', tint: '#fff2e6', line: '#f5dcc3',
      pale: '#fde4cc', paleEdge: '#f3c69c', shade: '#f7d3b0',
      ink: '#3a2416', mute: '#8a6a55', gray: '#bfa490',
      navBg: '#fff7ef', navInd: '#fddcbc', fabA: '#f7b067', fabB: '#ef8a2c', fabA2: '#f4a253', fabB2: '#e37b1d', fabSh: 'rgba(239,138,44,.40)',
      soft: '#f9d2ab', soft2: '#f6bb83', celBg: '#fff5ec', ray: '#fde0c4'
    },
    black: {
      head: '#2f2f33', onHead: '#ffffff', nbBg: 'rgba(255,255,255,.16)', hdLine: 'transparent',
      accent: '#36363b', accentText: '#2f2f33', tint: '#f2f2f4', line: '#e0e0e4',
      pale: '#ebebee', paleEdge: '#d2d2d7', shade: '#dcdce0',
      ink: '#1c1c1e', mute: '#6c6c72', gray: '#a4a4aa',
      navBg: '#f6f6f7', navInd: '#e2e2e6', fabA: '#4a4a50', fabB: '#2f2f33', fabA2: '#404046', fabB2: '#26262a', fabSh: 'rgba(30,30,34,.35)',
      soft: '#c9c9ce', soft2: '#a9a9b0', celBg: '#f4f4f6', ray: '#e4e4e8'
    },
    white: {
      head: '#ffffff', onHead: '#2b2f36', nbBg: 'rgba(43,47,54,.07)', hdLine: '#e6e8eb',
      accent: '#8a95a3', accentText: '#556170', tint: '#f4f5f7', line: '#e4e7eb',
      pale: '#eceff3', paleEdge: '#d6dbe1', shade: '#e1e5ea',
      ink: '#2b2f36', mute: '#6f7782', gray: '#a7aeb7',
      navBg: '#f8f9fa', navInd: '#e6e9ed', fabA: '#a4aeb9', fabB: '#7f8a98', fabA2: '#98a3af', fabB2: '#737e8c', fabSh: 'rgba(110,120,135,.35)',
      soft: '#d3d8de', soft2: '#bcc3cb', celBg: '#f7f8fa', ray: '#e9ecf0'
    },
    beige: {
      head: '#c8a87e', onHead: '#ffffff', nbBg: 'rgba(255,255,255,.24)', hdLine: 'transparent',
      accent: '#c8a87e', accentText: '#9c7443', tint: '#f8f2ea', line: '#ebdfcf',
      pale: '#f3e8d9', paleEdge: '#e2cfb3', shade: '#ecdcc5',
      ink: '#3b2f24', mute: '#85725f', gray: '#b8a893',
      navBg: '#fbf7f1', navInd: '#efe2cf', fabA: '#d6bb95', fabB: '#bf9c6e', fabA2: '#cdb088', fabB2: '#b28f60', fabSh: 'rgba(170,135,90,.38)',
      soft: '#e8d7bd', soft2: '#dcc4a2', celBg: '#fbf6ef', ray: '#f1e4d2'
    }
  };
  var LIST = [['pink', 'ピンク'], ['turq', 'ターコイズ'], ['orange', 'オレンジ'], ['black', 'ブラック'], ['white', 'ホワイト'], ['beige', 'ベージュ']];

  function apply(id) {
    var t = THEMES[id] || THEMES.pink, s = document.documentElement.style;
    for (var k in t) s.setProperty('--' + k, t[k]);
    document.documentElement.setAttribute('data-theme', THEMES[id] ? id : 'pink');
    var m = document.querySelector('meta[name=theme-color]');
    if (m) m.setAttribute('content', t.head);
    // Androidアプリ：白いヘッダーのときだけ、上の時計などを濃い色にする（ほかはいつもどおり）
    try {
      var SB = window.Capacitor && window.Capacitor.Plugins && window.Capacitor.Plugins.SystemBars;
      if (SB && SB.setStyle) SB.setStyle({ style: id === 'white' ? 'LIGHT' : 'DEFAULT' }).catch(function () {});
    } catch (e) { /* なにもしない */ }
  }

  var cur = 'pink';
  try { cur = localStorage.getItem('kb-theme') || 'pink'; } catch (e) { /* 保存できない環境 */ }
  if (!THEMES[cur]) cur = 'pink';
  apply(cur);

  window.KB_THEME = {
    list: LIST,
    themes: THEMES,
    get current() { return cur; },
    set: function (id) {
      if (!THEMES[id]) return;
      cur = id; apply(id);
      try { localStorage.setItem('kb-theme', id); } catch (e) { /* 保存できない環境 */ }
    }
  };
})();
