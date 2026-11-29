// 桃nuts + のキャラクター
// ・動きは下の MOTIONS に並んでいます。ここに足すと、app.js から character.play('名前') で呼べます。
// ・キャラクターの絵は config.js の CHARACTER_IMAGE で差し替えられます。
// ・指でつまんで引っぱると動き、離すとぽよんと元の場所に戻ります。

const reduce = () => !!(window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches);
const T = (y, sx, sy, r) => ({ transform: `translateY(${y}px) rotate(${r || 0}deg) scale(${sx},${sy})` });

export const MOTIONS = {
  // ずっと続く、ゆっくり息をする動き
  idle: { frames: [T(0, 1, 1), T(-3, 1.02, 0.98), T(0, 1, 1)], opts: { duration: 2400, iterations: Infinity, easing: 'ease-in-out' } },
  // 下から出てくる（最初に表示したとき）
  peek: {
    frames: [{ transform: 'translateY(46px) scale(0.7,0.7)', opacity: 0 }, { ...T(-8, 1.05, 1.05), opacity: 1, offset: 0.7 }, { ...T(0, 1, 1), opacity: 1 }],
    opts: { duration: 650, easing: 'ease-out' },
  },
  // ぴょんと1回跳ねる
  hop: { frames: [T(0, 1, 1), { ...T(0, 1.12, 0.86), offset: 0.15 }, { ...T(-34, 0.94, 1.08), offset: 0.45 }, { ...T(0, 1.1, 0.9), offset: 0.75 }, T(0, 1, 1)], opts: { duration: 620, easing: 'ease-out' } },
  // うれしい：くるっと傾きながら2回跳ねる
  happy: {
    frames: [T(0, 1, 1), { ...T(0, 1.1, 0.88), offset: 0.1 }, { ...T(-28, 0.95, 1.06, -8), offset: 0.3 }, { ...T(0, 1.08, 0.92), offset: 0.5 },
      { ...T(-22, 0.96, 1.05, 8), offset: 0.7 }, { ...T(0, 1.06, 0.94), offset: 0.88 }, T(0, 1, 1)],
    opts: { duration: 1000, easing: 'ease-out' },
  },
  // 心配：しょんぼり縮んで、ぷるぷる震える
  worry: {
    frames: [T(0, 1, 1), { ...T(4, 1.06, 0.92, -6), offset: 0.2 }, { ...T(4, 1.06, 0.92, 6), offset: 0.35 }, { ...T(4, 1.06, 0.92, -5), offset: 0.5 },
      { ...T(4, 1.06, 0.92, 4), offset: 0.65 }, { ...T(3, 1.04, 0.95, 0), offset: 0.8 }, T(0, 1, 1)],
    opts: { duration: 900, easing: 'ease-in-out' },
  },
  // うなずく
  nod: { frames: [T(0, 1, 1), { ...T(3, 1.03, 0.97, -6), offset: 0.3 }, { ...T(0, 1, 1, 4), offset: 0.6 }, T(0, 1, 1)], opts: { duration: 620, easing: 'ease-in-out' } },
  // くるっと回る
  spin: { frames: [{ transform: 'rotateY(0deg)' }, { transform: 'rotateY(360deg)' }], opts: { duration: 700, easing: 'ease-in-out' } },
};

export class Character {
  // el は .figure の要素（中に .act と .idle と img がある）
  constructor(el, options = {}) {
    this.el = el;
    this.act = el.querySelector('.act');
    this.idleEl = el.querySelector('.idle');
    this.onTap = options.onTap || (() => {});
    this.current = null;
    if (!reduce() && this.idleEl.animate) this.idle = this.idleEl.animate(MOTIONS.idle.frames, MOTIONS.idle.opts);
    this.bindDrag();
  }

  // 動きを1回再生する（終わると Promise が解決）
  play(name) {
    const m = MOTIONS[name];
    if (!m || reduce() || !this.act.animate) return Promise.resolve();
    if (this.current) this.current.cancel();
    this.current = this.act.animate(m.frames, m.opts);
    return this.current.finished.catch(() => {});
  }

  bindDrag() {
    const el = this.el;
    let sx = 0, sy = 0, dx = 0, dy = 0, down = false, moved = false, back = null, pid = null;
    el.addEventListener('pointerdown', (e) => {
      down = true; moved = false; sx = e.clientX; sy = e.clientY; dx = 0; dy = 0; pid = e.pointerId;
      if (back) { back.cancel(); back = null; }
      try { el.setPointerCapture(pid); } catch (err) { /* 失敗しても動く */ }
      el.classList.add('held');
    });
    el.addEventListener('pointermove', (e) => {
      if (!down) return;
      dx = e.clientX - sx; dy = e.clientY - sy;
      if (!moved && Math.hypot(dx, dy) > 8) moved = true;
      if (!moved) return;
      dx = Math.max(-260, Math.min(40, dx)); dy = Math.max(-200, Math.min(30, dy));
      el.style.transform = `translate(${dx}px,${dy}px) rotate(${dx / 14}deg)`;
    });
    const up = () => {
      if (!down) return;
      down = false; el.classList.remove('held');
      try { el.releasePointerCapture(pid); } catch (err) { /* 失敗しても動く */ }
      if (!moved) { this.onTap(); return; }
      const from = el.style.transform; el.style.transform = '';
      if (!reduce() && el.animate) {
        back = el.animate([{ transform: from }, { transform: 'translate(0px,0px) rotate(0deg)' }], { duration: 560, easing: 'cubic-bezier(.34,1.56,.64,1)' });
        back.finished.then(() => this.play('hop'), () => {});
      }
    };
    el.addEventListener('pointerup', up);
    el.addEventListener('pointercancel', up);
    el.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); this.onTap(); } });
  }
}
