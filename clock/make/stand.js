// 置き時計モード。飾った時計だけを画面いっぱいに出し、画面が消えないようにする。
const apple = /iPhone|iPad|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
const fromIcon = matchMedia('(display-mode: standalone), (display-mode: fullscreen)').matches || navigator.standalone === true;
let standing = false, lock = null, asking = false, hideBar = 0, installer = null, wasFull = false;

async function holdScreen() {
  if (!standing || document.hidden || lock || asking) return;
  if (!navigator.wakeLock) return $('stand-note').hidden = false;
  asking = true;
  try {
    const got = await navigator.wakeLock.request('screen');
    if (!standing) got.release(); else { lock = got; $('stand-note').hidden = true; got.addEventListener('release', () => { if (lock === got) lock = null; }); }
  } catch { if (standing) $('stand-note').hidden = false; }
  asking = false;
}
function showBar() { document.body.classList.add('stand-bar'); clearTimeout(hideBar); hideBar = setTimeout(() => document.body.classList.remove('stand-bar'), 5000); }
function stand() {
  if (standing || !shown) return;
  if (view !== 'show') go('show');
  standing = true; document.body.classList.add('stand'); showBar(); holdScreen();
  const root = document.documentElement;
  if (!fromIcon && root.requestFullscreen) root.requestFullscreen({ navigationUI: 'hide' }).then(() => { wasFull = true; if (!standing) document.exitFullscreen().catch(() => {}); }).catch(() => {});
}
function unstand() {
  if (!standing) return;
  standing = false; clearTimeout(hideBar); document.body.classList.remove('stand', 'stand-bar');
  if (lock) { const old = lock; lock = null; old.release().catch(() => {}); }
  if (document.fullscreenElement) document.exitFullscreen().catch(() => {}); wasFull = false;
}
document.addEventListener('visibilitychange', holdScreen);
// 端末の「もどる」や Esc で全画面が終わったら、いつもの画面へ戻る。
document.addEventListener('fullscreenchange', () => { if (!document.fullscreenElement && wasFull) unstand(); });
addEventListener('keydown', (e) => { if (!standing) return; if (e.key === 'Escape') unstand(); else showBar(); });
$('stage').addEventListener('click', () => { if (standing) showBar(); });
addEventListener('beforeinstallprompt', (e) => { e.preventDefault(); installer = e; });
addEventListener('appinstalled', () => { installer = null; });

// iPhone・iPadのアイコンは保存場所が別なので、時計の設計をアドレスにのせて渡す。名前はサーバーに送られない # の後ろに置く。
function carryURL(d) {
  const { name, cast, ...rest } = copyOf(d); // なかまの写真は渡せないので、配役ものせない
  return `?${new URLSearchParams({ stand: 1, clock: JSON.stringify(rest) })}#${encodeURIComponent(name)}`;
}
function takeCarried(query) {
  let d; try { d = JSON.parse(query.get('clock')); } catch { return; }
  if (!d || typeof d !== 'object' || !d.id) return;
  let name = ''; try { name = decodeURIComponent(location.hash.slice(1)); } catch { /* 名前なし */ }
  const id = String(d.id).slice(0, 24); if (taken.includes(id)) return;
  taken.push(id);
  if (!clocks.some((c) => c.id === id) && clocks.length < 12) clocks.push(tidy({ ...d, id, name: name || 'わたしの とけい' }));
  shown = clocks.find((c) => c.id === id) || shown; save();
}
function iconGuide() {
  const steps = (list) => el('ol', {}, ...list.map((text) => el('li', { textContent: text })));
  const last = el('p', { textContent: 'つぎからは、アイコンを おすだけで とけいが ひらきます。' });
  if (installer) return ask('アイコンを おく', [last], [['やめる'], ['おく', () => { installer.prompt(); installer = null; }, true]]);
  if (apple) {
    document.querySelector('link[rel=manifest]')?.remove(); history.replaceState(null, '', carryURL(shown));
    $('dialog').addEventListener('close', () => history.replaceState(null, '', location.pathname), { once: true });
    return ask('アイコンを おく', [steps(['この まどを ひらいた まま、ブラウザの「きょうゆう」ボタン（□に ↑）を おす', '「ホーム画面に追加」を えらぶ', '「追加」を おす']), last, el('p', { textContent: 'アイコンには いまの とけいが はいります。あとで なおしたときは、もういちど おいてください。' }), ...(Object.values(shown.cast || {}).some((id) => pals[id]) ? [el('p', { textContent: 'しゃしんの なかまは アイコンには はいりません。アイコンから ひらいて「おわる」→「なおす」→「なかま」で、もういちど いれてください。' })] : [])], [['とじる', null, true]]);
  }
  ask('アイコンを おく', [steps(['ブラウザの メニュー（︙）を ひらく', '「ホーム画面に追加」か「インストール」を えらぶ']), last], [['とじる', () => {}, true]]);
}
function standGuide() {
  const own = clocks.includes(shown);
  const icon = el('button', { type: 'button', className: 'wide', textContent: 'ホームがめんに アイコンを おく', onclick: () => { $('dialog').addEventListener('close', iconGuide, { once: true }); $('dialog').close(); } });
  ask('おきどけいに する', [el('p', { textContent: 'とけいだけが がめんいっぱいに でます。ひらいている あいだは、がめんが きえないように します。' }),
    el('p', { textContent: 'あさ7時から よる8時まで、まいじ ちょうどに うごきます。じゅうでんしながら つかってください。' }),
    ...(fromIcon ? [] : own ? [icon] : [el('p', { textContent: 'たなに かざった とけいなら、ホームがめんの アイコンからも ひらけます。' })])], [['やめる'], ['はじめる', stand, true]]);
}
$('display-stand').onclick = standGuide;
$('stand-run').onclick = () => { toggle(); showBar(); };
$('stand-end').onclick = unstand;

// アイコンから開いたときは、すぐ置き時計にする。
const opened = new URLSearchParams(location.search);
if (opened.has('stand')) {
  takeCarried(opened);
  if (!clocks.includes(shown)) shown = clocks[clocks.length - 1] || null;
  if (shown) { go('show'); stand(); }
  if (!apple || !fromIcon) history.replaceState(null, '', location.pathname);
}
