// なかま：しゃしんを切り抜いて、時計の中のキャラクターと入れ替える。画像はこの端末の中だけに置く。
const PAL_MAX = 8, PAL_SIZE = 320;
const KINDS = { body: 'ぜんしん', face: 'かおだけ' };
let palBase = null;

function openPals() {
  if (!palBase) palBase = new Promise((done, fail) => {
    const ask = indexedDB.open('karakuri_make_pals', 1);
    ask.onupgradeneeded = () => ask.result.createObjectStore('pals', { keyPath: 'id' });
    ask.onsuccess = () => done(ask.result); ask.onerror = ask.onblocked = () => fail(ask.error);
  }).catch((e) => { palBase = null; throw e; });
  return palBase;
}
async function palWork(mode, work) {
  const base = await openPals();
  return new Promise((done, fail) => { const t = base.transaction('pals', mode), r = work(t.objectStore('pals')); t.oncomplete = () => done(r.result); t.onerror = t.onabort = () => fail(t.error); });
}
async function decode(blob) {
  const url = URL.createObjectURL(blob), img = new Image();
  try { img.src = url; await img.decode(); return img; } finally { URL.revokeObjectURL(url); }
}
async function loadPals() {
  let rows; try { rows = await palWork('readonly', (s) => s.getAll()); } catch { return; }
  const next = {};
  for (const r of rows.sort((a, b) => a.made - b.made)) try { next[r.id] = { ...r, img: await decode(new Blob([r.png], { type: 'image/png' })) }; } catch { /* こわれた画像は出さない */ }
  for (const id of Object.keys(pals)) if (!next[id] && pals[id].loose) next[id] = pals[id];
  for (const id of Object.keys(pals)) delete pals[id]; Object.assign(pals, next); repaint();
}
function repaint() { if (view === 'shelf') fillShelf(); else refresh(); }
async function storePal(pal) {
  const { img, loose, ...row } = pal;
  try { await palWork('readwrite', (s) => s.put(row)); pal.loose = false; return true; }
  catch { pal.loose = true; return false; }
}

const palPicture = (pal, size) => picture(size, size, (c) => { const h = size * 0.92, k = Math.min(h / pal.img.height, h / pal.img.width); c.imageSmoothingQuality = 'high'; c.drawImage(pal.img, (size - pal.img.width * k) / 2, (size - pal.img.height * k) / 2, pal.img.width * k, pal.img.height * k); }, 3);
const usedRoles = () => Object.keys(ROLES).filter((role) => Object.values(design.slots).includes(role.split('.')[0]));

trays.pals = () => {
  const list = Object.values(pals);
  const cells = list.map((pal) => { const b = el('button', { type: 'button', onclick: () => palMenu(pal) }, palPicture(pal, 50), el('span', { textContent: pal.name })); b.classList.toggle('on', usedRoles().some((r) => design.cast[r] === pal.id)); return b; });
  if (list.length < PAL_MAX) cells.push(el('button', { type: 'button', className: 'add', onclick: choosePhoto }, el('i', { textContent: '＋' }), 'いれる'));
  return [el('div', { className: 'grid pals' }, ...cells), el('div', { className: 'row' }, el('p', { textContent: list.length ? 'なかまを おすと、だれと いれかえるか えらべます。' : 'ぬいぐるみの しゃしんや えを、とけいの キャラクターに できます。しゃしんは この きかいの なかだけに しまいます。' }))];
};

// 今の時計に出ているキャラクターから、入れ替える相手を選ぶ
function palMenu(pal) {
  const roles = usedRoles(), grid = el('div', { className: 'grid roles' });
  const everyone = el('button', { type: 'button', className: 'wide' });
  const all = () => roles.every((r) => design.cast[r] === pal.id);
  const fill = () => {
    grid.replaceChildren(...roles.map((role) => {
      const mine = design.cast[role] === pal.id, b = pick(mine, el('button', { onclick: () => { change(() => { if (mine) delete design.cast[role]; else design.cast[role] = pal.id; }); fill(); } }, rolePicture(role, 50, design.cast), ROLES[role]));
      b.setAttribute('aria-label', `${PARTS[role.split('.')[0]].short}の ${ROLES[role]}`); return b;
    }));
    everyone.textContent = all() ? 'ぜんぶ もとに もどす' : 'ぜんぶ いれかえる'; everyone.hidden = roles.length < 2;
  };
  everyone.onclick = () => { const off = all(); change(() => { for (const r of roles) if (off) delete design.cast[r]; else design.cast[r] = pal.id; }); fill(); };
  fill();
  ask(pal.name, [el('p', { textContent: roles.length ? 'だれと いれかえる？' : 'いまの とけいには、いれかえられる キャラクターが いません。「しかけ」で、とり・ダンス・ぎょうれつ などを つけてください。' }), grid, everyone], [['けす', () => dropPal(pal)], ['できた', () => {}, true]]);
}
function dropPal(pal) {
  ask(`「${pal.name}」を けしますか？`, [el('p', { textContent: 'この なかまが でている とけいは、もとの キャラクターに もどります。けした しゃしんは もどせません。' })], [['やめる', () => palMenu(pal)], ['けす', async () => {
    try { await palWork('readwrite', (s) => s.delete(pal.id)); } catch { if (!pal.loose) return say('けせませんでした。もういちど ためしてください。'); }
    delete pals[pal.id];
    for (const d of [design, shown, ...clocks]) if (d && d.cast) for (const r of Object.keys(d.cast)) if (d.cast[r] === pal.id) delete d.cast[r];
    save(); refresh();
  }, true]]);
}

function choosePhoto() {
  const input = el('input', { type: 'file', accept: 'image/*' });
  input.onchange = async () => {
    const file = input.files[0]; if (!file) return;
    let img; try { img = await decode(file); if (!img.width) throw 0; } catch { return ask('ひらけませんでした', [el('p', { textContent: 'この ファイルは つかえません。べつの しゃしんか えを えらんでください。' })], [['とじる', () => {}, true]]); }
    cutter(img);
  };
  input.click();
}
// 指で囲んで切り抜く。背景が透明な絵は、そのまま使う。
function cutter(img) {
  const k = Math.min(1, 1100 / Math.max(img.width, img.height)), W = Math.max(1, Math.round(img.width * k)), H = Math.max(1, Math.round(img.height * k));
  const photo = el('canvas', { width: W, height: H }), pc = photo.getContext('2d', { willReadFrequently: true }); pc.imageSmoothingQuality = 'high'; pc.drawImage(img, 0, 0, W, H);
  const px = pc.getImageData(0, 0, W, H).data; let holes = 0; for (let i = 3; i < px.length; i += 4) if (px[i] < 24) holes++;
  const clear = holes / (W * H) > 0.03, whole = [[0, 0], [W, 0], [W, H], [0, H]];
  const view = el('canvas', { width: W, height: H, className: 'cut' }), vc = view.getContext('2d'); view.setAttribute('role', 'img'); view.setAttribute('aria-label', 'えらんだ しゃしん。ゆびで かこんで きりぬきます');
  const tip = el('p', {}), test = el('div', { className: 'test' }), kinds = el('div', { className: 'kinds' });
  const name = el('input', { maxLength: 8, placeholder: 'なまえ', enterKeyHint: 'done' }); name.setAttribute('aria-label', 'なかまの なまえ');
  const useAll = el('button', { type: 'button', className: 'wide', textContent: 'かこまないで ぜんぶ つかう', hidden: clear, onclick: () => { loop = whole; made = true; settle(); } });
  let loop = clear ? whole : [], made = clear, kind = 'body', result = null, finger = null, ok = null;
  const path = (c, pts) => { c.beginPath(); if (pts === whole) c.rect(0, 0, W, H); else { const n = pts.length, mid = (i) => [(pts[i % n][0] + pts[(i + 1) % n][0]) / 2, (pts[i % n][1] + pts[(i + 1) % n][1]) / 2]; c.moveTo(...mid(0)); for (let i = 1; i <= n; i++) c.quadraticCurveTo(...pts[i % n], ...mid(i)); } c.closePath(); };
  const paint = () => {
    vc.clearRect(0, 0, W, H); vc.drawImage(photo, 0, 0);
    if (loop.length < 2 || loop === whole) return;
    if (made) { vc.fillStyle = 'rgba(50,28,28,.62)'; vc.beginPath(); vc.fillRect(0, 0, W, H); vc.save(); path(vc, loop); vc.clip(); vc.drawImage(photo, 0, 0); vc.restore(); path(vc, loop); }
    else { vc.beginPath(); loop.forEach((p) => vc.lineTo(...p)); }
    const w = Math.max(W, H) / 110; vc.lineJoin = vc.lineCap = 'round'; vc.lineWidth = w * 1.9; vc.strokeStyle = '#fff'; vc.stroke(); vc.lineWidth = w; vc.strokeStyle = '#e2602f'; vc.stroke();
  };
  const settle = () => {
    paint(); result = made ? cutOut(photo, loop === whole ? null : (c) => path(c, loop), clear || loop !== whole) : null; if (made && !result) { made = false; loop = []; paint(); }
    const spot = kind === 'face' ? 'かお' : 'からだ ぜんぶ';
    tip.textContent = !result ? `${spot}を、ふちに そって ゆびで ぐるっと かこんでください。` : loop !== whole ? 'かきなおすときは、もういちど かこんでください。' : clear && kind === 'body' ? 'はいけいの ない えなので、そのまま つかえます。' : `${spot}だけに するときは、ゆびで かこんでください。`;
    kinds.replaceChildren(...Object.keys(KINDS).map((id) => pick(kind === id, el('button', { textContent: KINDS[id], onclick: () => { if (kind !== id) { kind = id; loop = clear ? whole : []; made = clear; } settle(); } }))));
    test.replaceChildren(...(result ? ['parade.rabbit', 'wood.bear', 'bird.bird'].map((role) => { pals['?'] = { img: result, kind }; const p = rolePicture(role, 74, { [role]: '?' }); delete pals['?']; return p; }) : []));
    if (ok) ok.disabled = !result;
  };
  const at = (e) => { const r = view.getBoundingClientRect(); return [Math.max(0, Math.min(W, (e.clientX - r.left) * W / r.width)), Math.max(0, Math.min(H, (e.clientY - r.top) * H / r.height))]; };
  view.onpointerdown = (e) => { if (finger !== null || e.button) return; e.preventDefault(); finger = e.pointerId; view.setPointerCapture(finger); loop = [at(e)]; made = false; paint(); };
  view.onpointermove = (e) => { if (e.pointerId !== finger) return; const p = at(e), q = loop[loop.length - 1]; if (Math.hypot(p[0] - q[0], p[1] - q[1]) > Math.max(W, H) / 130) { loop.push(p); paint(); } };
  view.onpointerup = view.onpointercancel = (e) => {
    if (e.pointerId !== finger) return; finger = null;
    const area = Math.abs(loop.reduce((s, p, i) => { const q = loop[(i + 1) % loop.length]; return s + p[0] * q[1] - q[0] * p[1]; }, 0)) / 2;
    made = loop.length > 5 && area > W * H * 0.004; if (!made) loop = clear ? whole : []; if (clear && !made) made = true; settle();
  };
  ask('なかまを つくる', [kinds, tip, view, useAll, test, name], [['やめる'], ['なかまに する', async () => {
    if (!result) return;
    const pal = { id: `p${Date.now().toString(36)}${Math.random().toString(36).slice(2, 5)}`, name: name.value.trim() || `なかま ${Object.keys(pals).length + 1}`, kind, made: Date.now(), img: result };
    const blob = await new Promise((done) => result.toBlob(done, 'image/png')); pal.png = await blob.arrayBuffer();
    pals[pal.id] = pal; const kept = await storePal(pal); tab = 'pals'; refresh();
    if (kept) return palMenu(pal);
    ask('ほぞん できませんでした', [el('p', { textContent: 'いまは つかえますが、とじると この なかまは きえます。きかいの あきようりょうを たしかめてください。' })], [['わかった', () => palMenu(pal), true]]);
  }, true]]);
  ok = $('dialog').querySelector('.buttons .main'); view.style.aspectRatio = `${W} / ${H}`; view.style.setProperty('--w', W / H); settle();
}
// 囲んだ中だけを残し、余白を詰め、シールのような白いふちを付ける。
function cutOut(photo, path, sticker) {
  const W = photo.width, H = photo.height, cut = el('canvas', { width: W, height: H }), c = cut.getContext('2d', { willReadFrequently: true });
  if (path) { path(c); c.fill(); c.globalCompositeOperation = 'source-in'; } c.drawImage(photo, 0, 0);
  const d = c.getImageData(0, 0, W, H).data; let l = W, r = -1, t = H, b = -1;
  for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) if (d[(y * W + x) * 4 + 3] > 24) { if (x < l) l = x; if (x > r) r = x; if (y < t) t = y; b = y; }
  const w = r - l + 1, h = b - t + 1; if (w < 8 || h < 8) return null;
  const rim = sticker ? 7 : 0, k = (PAL_SIZE - rim * 2) / Math.max(w, h), out = el('canvas', { width: Math.round(w * k) + rim * 2, height: Math.round(h * k) + rim * 2 }), o = out.getContext('2d');
  o.imageSmoothingQuality = 'high'; const draw = (x, y) => o.drawImage(cut, l, t, w, h, rim + x, rim + y, w * k, h * k);
  if (rim) { for (let i = 0; i < 24; i++) draw(Math.cos(i * TAU / 24) * rim * 0.85, Math.sin(i * TAU / 24) * rim * 0.85); o.globalCompositeOperation = 'source-in'; o.fillStyle = '#fffaf0'; o.fillRect(0, 0, out.width, out.height); o.globalCompositeOperation = 'source-over'; }
  draw(0, 0); return out;
}
// キャラクターひとりだけの絵
const rolePicture = (role, size, cast) => picture(size, size, (c) => {
  const [part, who] = role.split('.'), bird1 = part === 'bird'; c.translate(size / 2, size * (bird1 ? 0.62 : part === 'rooster' ? 0.52 : 0.95)); c.scale(size / (part === 'rooster' ? 104 : 48), size / (part === 'rooster' ? 104 : 48));
  withCast(part, cast, () => { if (part === 'rooster') PARTS.rooster.draw(c, { ...POSE }); else if (bird1) bird(c); else animal(c, who); });
}, 3);
addEventListener('storage', (e) => { if (e.key === STORE) loadPals(); });
loadPals();
