const $ = id => document.getElementById(id);
const ctx = $('wheel').getContext('2d');
const TAU = Math.PI * 2, S = 1000, C = S / 2;
let rot = 0, spinning = false;

// persistence (storage may be unavailable, e.g. some private modes)
const store = {
  get: k => { try { return localStorage.getItem(k); } catch { return null; } },
  set: (k, v) => { try { localStorage.setItem(k, v); } catch { } }
};

$('items').value = store.get('wheel-items') ?? 'Alice\nBob\nChloé\nDavid\nEmma\nFarid';
$('remove').checked = store.get('wheel-remove') !== '0';
const items = () => $('items').value.split('\n').map(s => s.trim()).filter(Boolean);
function update() {
  store.set('wheel-items', $('items').value);
  $('nb').textContent = `· ${items().length}`;
  draw();
}
const setItems = list => { $('items').value = list.join('\n'); update(); };

// Fit a label in its segment: shrink the font first, then cut with "…" only if still too long.
// The text may not reach inward past the radius where the segment gets thinner than the font.
const MIN_FONT = 15, MAX_FONT = 25; // canvas px (canvas is 1000px, shown at ~560px)
function fit(label, n, R) {
  const base = Math.max(MIN_FONT, Math.min(MAX_FONT, 620 / n));
  const room = f => R - 30 - Math.max(75, f * 1.15 * n / TAU);
  ctx.font = `600 ${base}px system-ui`;
  const w = ctx.measureText(label).width;
  const size = Math.max(MIN_FONT, Math.min(base, base * room(base) / w));
  ctx.font = `600 ${size}px system-ui`;
  const max = room(size);
  if (ctx.measureText(label).width <= max) return [label, size];
  let cut = label.length;
  while (cut > 1 && ctx.measureText(label.slice(0, cut) + '…').width > max) cut--;
  return [label.slice(0, cut).trimEnd() + '…', size];
}

// drawn only when the list or theme changes; spinning is a CSS transform (GPU, no redraw)
function draw() {
  const css = getComputedStyle(document.documentElement), v = k => css.getPropertyValue(k).trim();
  const list = items(), n = list.length, R = C - 10, a = TAU / Math.max(n, 1);
  ctx.clearRect(0, 0, S, S);
  ctx.save();
  ctx.translate(C, C);
  if (!n) { ctx.beginPath(); ctx.arc(0, 0, R, 0, TAU); ctx.fillStyle = v('--btn'); ctx.fill(); }
  list.forEach((label, i) => {
    ctx.beginPath();
    ctx.moveTo(0, 0);
    ctx.arc(0, 0, R, i * a, (i + 1) * a);
    ctx.fillStyle = `hsl(${i * 360 / n + +v('--hue')}, 75%, ${i % 2 ? 58 : 66}%)`;
    ctx.fill();
    ctx.strokeStyle = '#fff6';
    ctx.lineWidth = 3;
    ctx.stroke();
    ctx.save();
    ctx.rotate((i + 0.5) * a);
    ctx.fillStyle = '#14152b';
    const [text, size] = fit(label, n, R);
    ctx.font = `600 ${size}px system-ui`;
    ctx.textAlign = 'right';
    ctx.textBaseline = 'middle';
    ctx.fillText(text, R - 30, 0);
    ctx.restore();
  });
  ctx.restore();
  // hub
  ctx.beginPath(); ctx.arc(C, C, 60, 0, TAU); ctx.fillStyle = v('--card'); ctx.fill();
  ctx.lineWidth = 8; ctx.strokeStyle = v('--accent'); ctx.stroke();
}

function spin() {
  const list = items();
  if (spinning || list.length < 2) return;
  spinning = true;
  $('spin').disabled = true;
  $('result').textContent = '';
  $('result').classList.remove('show');
  const n = list.length, a = TAU / n;
  const win = crypto.getRandomValues(new Uint32Array(1))[0] % n;
  // pointer is at the top (-90°): land so its angle falls inside segment `win`
  const offset = (0.1 + Math.random() * 0.8) * a;
  let target = -Math.PI / 2 - (win * a + offset);
  target += Math.ceil((rot - target) / TAU) * TAU + 6 * TAU; // always forward, 6+ turns
  const start = rot, t0 = performance.now(), dur = 5000;
  (function frame(t) {
    const p = Math.min((t - t0) / dur, 1);
    rot = start + (target - start) * (1 - Math.pow(1 - p, 4));
    $('wheel').style.transform = `rotate(${rot}rad)`;
    if (p < 1) return requestAnimationFrame(frame);
    rot %= TAU;
    $('wheel').style.transform = `rotate(${rot}rad)`;
    $('result').textContent = '🎉 ' + list[win];
    $('result').classList.add('show');
    const done = () => { spinning = false; $('spin').disabled = false; };
    if ($('remove').checked) setTimeout(() => { list.splice(win, 1); setItems(list); done(); }, 1500);
    else done();
  })(t0);
}

const setPlay = on => {
  document.body.classList.toggle('play', on);
  $('mode').textContent = on ? '⚙ Paramètres' : '▶ Mode tirage';
};
$('mode').onclick = () => setPlay(!document.body.classList.contains('play'));
document.addEventListener('keydown', e => { if (e.key === 'Escape') setPlay(false); });

const setTheme = t => {
  document.documentElement.dataset.theme = t;
  $('theme').textContent = t === 'light' ? '🌙 Sombre' : '☀️ Clair';
  store.set('wheel-theme', t);
  draw();
};
$('theme').onclick = () => setTheme(document.documentElement.dataset.theme === 'light' ? 'dark' : 'light');
setTheme(store.get('wheel-theme') ?? (matchMedia('(prefers-color-scheme: light)').matches ? 'light' : 'dark'));

$('gen').onclick = () => {
  const n = Math.max(2, +$('count').value | 0);
  setItems(Array.from({ length: n }, (_, i) => i + 1));
};
$('file').onchange = async e => {
  const f = e.target.files[0];
  if (!f) return;
  e.target.value = '';
  // Excel: first column of the first sheet; SheetJS is fetched only when needed
  if (/\.xlsx?$/i.test(f.name)) {
    try {
      const XLSX = await import('https://cdn.sheetjs.com/xlsx-0.20.3/package/xlsx.mjs');
      const wb = XLSX.read(await f.arrayBuffer());
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: false });
      setItems(rows.map(r => String(r[0] ?? '').trim()).filter(Boolean));
    } catch { alert('Impossible de lire ce fichier Excel.'); }
    return;
  }
  // one entry per line; for CSV keep only the first column
  // Excel/Notepad often save in Windows-1252, not UTF-8: try strict UTF-8 first, then fall back
  const buf = await f.arrayBuffer();
  let text;
  try { text = new TextDecoder('utf-8', { fatal: true }).decode(buf); }
  catch { text = new TextDecoder('windows-1252').decode(buf); }
  setItems(text.split(/\r?\n/).map(l => l.split(/[;,]/)[0].replace(/^"|"$/g, '').trim()).filter(Boolean));
};
$('items').oninput = update;
$('remove').onchange = () => store.set('wheel-remove', $('remove').checked ? '1' : '0');
$('spin').onclick = $('wheel').onclick = spin;
update();
