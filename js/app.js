import { TEAMS, TEAM_KO, buildPptx, layout } from './engine.js';
import { makeIndex, fromJson, fromPdf, toCols, autoCols, normKo, normEn } from './script.js';

const $ = id => document.getElementById(id);
const SIGS = {
  ssapt: { w: 'data/sig/ssapt_w.png', b: 'data/sig/ssapt_b.png' },
  jyejye: { w: 'data/sig/jyejye_w.png', b: 'data/sig/jyejye_b.png' },
  edod: { one: 'data/sig/edod.png' },
};
const A4 = 7559675 / 10691813;
const EMU = 595 / 7559675;            // preview scale

const S = {
  chars: [], index: null, list: [],   // list: [{c, col, order, fuzzy}]
  title: null, poster: null, sig: null,
  teller: '', tone: 'auto', band: '352B53', swatches: [],
};
const imgCache = new Map();

// ---------- helpers ----------
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
function loadImg(src) {
  if (imgCache.has(src)) return imgCache.get(src);
  const p = new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = src; });
  imgCache.set(src, p);
  return p;
}
const fileUrl = f => URL.createObjectURL(f);
const toBlob = (cv, type = 'image/png', q) => new Promise(r => cv.toBlob(r, type, q));
const bytes = async b => new Uint8Array(await b.arrayBuffer());
function canvasOf(img, w = img.naturalWidth, h = img.naturalHeight) {
  const c = document.createElement('canvas'); c.width = w; c.height = h;
  c.getContext('2d').drawImage(img, 0, 0, w, h); return c;
}
function setStatus(el, text, bad) { el.textContent = text; el.style.color = bad ? '#a2410f' : ''; }

// ---------- data ----------
async function boot() {
  const r = await fetch('data/chars.json');
  S.chars = await r.json();
  S.index = makeIndex(S.chars);
  $('allChars').innerHTML = S.chars.map(c => `<option value="${esc(c.ko)} (${esc(c.en)})"></option>`).join('');
  renderTeams(); renderSwatches(); draw(); check();
}

// ---------- step 1: script ----------
async function readPdf(buf) {
  const pdfjs = await import('../vendor/pdf.min.mjs');
  pdfjs.GlobalWorkerOptions.workerSrc = new URL('../vendor/pdf.worker.min.mjs', import.meta.url).href;
  const doc = await pdfjs.getDocument({ data: buf, cMapUrl: new URL('../vendor/cmaps/', import.meta.url).href, cMapPacked: true }).promise;
  const pages = [];
  for (let i = 1; i <= doc.numPages; i++) {
    const p = await doc.getPage(i); const vp = p.getViewport({ scale: 1 });
    const tc = await p.getTextContent();
    pages.push({ width: vp.width, items: tc.items.filter(t => 'str' in t).map(t => ({
      str: t.str, x: t.transform[4], y: t.transform[5], w: t.width,
      h: Math.hypot(t.transform[2], t.transform[3]) || t.height })) });
  }
  return pages;
}
function guessTeller(author) {
  const a = normEn(author) + normKo(author);
  if (/edward|에도드|edod/.test(a)) return 'edod';
  if (/ssapt|쌉티/.test(a)) return 'ssapt';
  if (/jyejye|졔졔|제제/.test(a)) return 'jyejye';
  return '';
}
async function onScript(file) {
  const st = $('scriptStatus');
  setStatus(st, '읽는 중…');
  try {
    let r;
    if (/\.json$/i.test(file.name) || file.type.includes('json')) {
      r = fromJson(await file.text(), S.index);
      autoCols(r.found);
    } else {
      r = fromPdf(await readPdf(new Uint8Array(await file.arrayBuffer())), S.index);
    }
    S.list = r.found;
    const counts = TEAMS.map(t => S.list.filter(e => e.c.team === t).length);
    const name = r.meta.name || file.name.replace(/\.[^.]+$/, '');
    $('fileName').value = name;
    setStatus(st, `「${name}」${r.meta.author ? ' · ' + r.meta.author : ''}에서 캐릭터 ${S.list.length}명을 찾았어요 (주민 ${counts[0]} · 외지인 ${counts[1]} · 하수인 ${counts[2]} · 악마 ${counts[3]}).`);
    $('dropScript').classList.add('done');
    $('missing').textContent = r.missing.length ? `캐릭터 정리에 없어 빠진 캐릭터: ${r.missing.join(', ')}` : '';
    const t = guessTeller(r.meta.author || '');
    if (t && !S.teller) { document.querySelector(`input[name=teller][value=${t}]`).checked = true; await setTeller(t); }
  } catch (e) {
    console.error(e);
    setStatus(st, '파일을 읽지 못했어요. 공식 스크립트 툴의 JSON이나 스크립트 PDF인지 확인해 주세요.', true);
  }
  renderTeams(); draw(); check();
}

// ---------- step 2: characters ----------
function renderTeams() {
  const box = $('teams');
  box.innerHTML = TEAMS.map(t => {
    const f = S.list.filter(e => e.c.team === t);
    const col = k => f.filter(e => e.col === k).map(e => chip(e)).join('') || '<p>비어 있음</p>';
    return `<div class="team"><h3>${TEAM_KO[t]} <small>${f.length}명</small></h3>
      <div class="cols"><div class="col">${col(0)}</div><div class="col">${col(1)}</div></div></div>`;
  }).join('');
}
function chip(e) {
  const i = S.list.indexOf(e), c = e.c, good = c.team === 'townsfolk' || c.team === 'outsider';
  const note = e.fuzzy ? `<small>스크립트 표기: ${esc(e.fuzzy)} · 맞는지 확인</small>` : `<small>${esc(c.en)}</small>`;
  return `<div class="chip ${good ? 'good' : 'evil'}${e.fuzzy ? ' fuzzy' : ''}">
    <img src="data/icons/${encodeURIComponent(c.icon)}" alt="" loading="lazy">
    <span class="nm">${esc(c.ko)}${note}</span>
    <span class="ctl">
      <button type="button" data-a="up" data-i="${i}" aria-label="${esc(c.ko)} 위로">↑</button>
      <button type="button" data-a="down" data-i="${i}" aria-label="${esc(c.ko)} 아래로">↓</button>
      <button type="button" data-a="side" data-i="${i}" aria-label="${esc(c.ko)} 반대쪽 칸으로">${e.col ? '←' : '→'}</button>
      <button type="button" data-a="del" data-i="${i}" aria-label="${esc(c.ko)} 빼기">×</button>
    </span></div>`;
}
function move(i, a) {
  const e = S.list[i];
  const same = S.list.filter(x => x.c.team === e.c.team && x.col === e.col);
  const k = same.indexOf(e);
  if (a === 'del') S.list.splice(i, 1);
  else if (a === 'side') { S.list.splice(i, 1); e.col = e.col ? 0 : 1; S.list.push(e); }
  else {
    const other = same[a === 'up' ? k - 1 : k + 1];
    if (!other) return;
    const j = S.list.indexOf(other);
    [S.list[i], S.list[j]] = [S.list[j], S.list[i]];
  }
  renderTeams(); draw(); check();
}
function addChar() {
  const v = $('addInput').value.trim();
  if (!v) return;
  const ko = v.replace(/\s*\(.*\)\s*$/, '');
  const c = S.index.get(normKo(ko)) || S.index.get(normEn(v)) || S.index.get(normEn(ko));
  if (!c) { $('missing').textContent = `「${v}」을(를) 캐릭터 정리에서 찾지 못했어요.`; return; }
  if (S.list.some(e => e.c === c)) { $('missing').textContent = `${c.ko}은(는) 이미 들어 있어요.`; return; }
  const f = S.list.filter(e => e.c.team === c.team);
  const L = f.filter(e => e.col === 0).length, R = f.length - L;
  S.list.push({ c, col: L <= R ? 0 : 1 });
  $('addInput').value = ''; $('missing').textContent = '';
  renderTeams(); draw(); check();
}

// ---------- step 3: images ----------
async function onTitle(file) {
  const img = await loadImg(fileUrl(file));
  const cv = canvasOf(img);
  // trim transparent margins (kept in the file, cropped with srcRect like the hand-made sheets)
  const { width: w, height: h } = cv, d = cv.getContext('2d').getImageData(0, 0, w, h).data;
  let x0 = w, y0 = h, x1 = -1, y1 = -1;
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (d[(y * w + x) * 4 + 3] > 10) {
    if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y;
  }
  const box = x1 < 0 ? { x: 0, y: 0, w, h } : { x: x0, y: y0, w: x1 - x0 + 1, h: y1 - y0 + 1 };
  S.title = { img, w, h, box, data: await bytes(await toBlob(cv)) };
  const dz = $('dropTitle'); dz.classList.add('done'); showThumb(dz, img.src);
  draw(); check();
}
async function onPoster(file) {
  const img = await loadImg(fileUrl(file));
  let w = img.naturalWidth, h = img.naturalHeight, sx = 0, sy = 0;
  if (w / h > A4) { const nw = Math.round(h * A4); sx = (w - nw) / 2; w = nw; }
  else { const nh = Math.round(w / A4); sy = (h - nh) / 2; h = nh; }
  const k = Math.min(1, 3508 / h);
  const cv = document.createElement('canvas'); cv.width = Math.round(w * k); cv.height = Math.round(h * k);
  cv.getContext('2d').drawImage(img, sx, sy, w, h, 0, 0, cv.width, cv.height);
  S.poster = { cv, data: await bytes(await toBlob(cv)) };
  S.swatches = bandColors(cv);
  S.band = S.swatches[0] || '352B53';
  renderSwatches();
  const dz = $('dropPoster'); dz.classList.add('done'); showThumb(dz, img.src);
  await pickSig(); draw(); check();
}
function showThumb(dz, src) {
  let im = dz.querySelector('img');
  if (!im) { im = document.createElement('img'); im.alt = ''; dz.append(im); }
  im.src = src;
}
// dark, saturated colours that cover the most of the poster
function bandColors(cv) {
  const s = document.createElement('canvas'); s.width = 90; s.height = Math.round(90 / A4);
  const g = s.getContext('2d'); g.drawImage(cv, 0, 0, s.width, s.height);
  const d = g.getImageData(0, 0, s.width, s.height).data, bins = new Map();
  for (let i = 0; i < d.length; i += 4) {
    const r = d[i] / 255, gg = d[i + 1] / 255, b = d[i + 2] / 255;
    const mx = Math.max(r, gg, b), mn = Math.min(r, gg, b), l = (mx + mn) / 2, c = mx - mn;
    if (l < 0.08 || l > 0.42 || c < 0.08) continue;
    let hue = mx === r ? ((gg - b) / c) % 6 : mx === gg ? (b - r) / c + 2 : (r - gg) / c + 4;
    hue = Math.round(((hue * 60 + 360) % 360) / 15);
    const e = bins.get(hue) || { n: 0, r: 0, g: 0, b: 0, w: 0 };
    const wt = c;                       // favour stronger colour
    e.n++; e.w += wt; e.r += d[i] * wt; e.g += d[i + 1] * wt; e.b += d[i + 2] * wt;
    bins.set(hue, e);
  }
  const hex = v => Math.round(v).toString(16).padStart(2, '0');
  return [...bins.values()].filter(e => e.n > 20).sort((a, b) => b.w - a.w).slice(0, 5)
    .map(e => {   // darken toward the template's depth so white labels stay readable
      let r = e.r / e.w, g = e.g / e.w, b = e.b / e.w;
      const L = (Math.max(r, g, b) + Math.min(r, g, b)) / 2 / 255, k = L > 0.3 ? 0.3 / L : 1;
      return (hex(r * k) + hex(g * k) + hex(b * k)).toUpperCase();
    });
}
function renderSwatches() {
  $('swatches').innerHTML = S.swatches.map(c =>
    `<button type="button" style="background:#${c}" data-c="${c}" aria-label="추천 색 #${c}" aria-pressed="${c === S.band}"></button>`).join('');
  $('recLbl').textContent = S.swatches.length ? '포스터 추천 색' : (S.poster ? '추천할 만한 색을 찾지 못했어요. 직접 골라 주세요' : '포스터를 올리면 어울리는 색을 추천해요');
  $('band').value = '#' + S.band.toLowerCase();
  $('bandDot').style.background = '#' + S.band;
  if (document.activeElement !== $('bandHex')) $('bandHex').value = '#' + S.band;
}
async function setTeller(t) {
  S.teller = t;
  $('sigToneField').hidden = !!SIGS[t].one;
  await pickSig(); draw(); check();
}
async function pickSig() {
  if (!S.teller) { S.sig = null; return; }
  const s = SIGS[S.teller];
  let tone = S.tone;
  if (!s.one && tone === 'auto') {
    // under the signature the poster shows through a 41% white header
    let lum = 60;
    if (S.poster) {
      const cv = S.poster.cv, g = cv.getContext('2d');
      const d = g.getImageData(Math.round(cv.width * 0.86), Math.round(cv.height * 0.055), Math.round(cv.width * 0.12), Math.round(cv.height * 0.04)).data;
      let sum = 0; for (let i = 0; i < d.length; i += 4) sum += 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
      lum = sum / (d.length / 4);
    }
    tone = lum * 0.59 + 255 * 0.41 > 150 ? 'b' : 'w';
  }
  const src = s.one || s[tone];
  const img = await loadImg(src);
  const data = new Uint8Array(await (await fetch(src)).arrayBuffer());
  S.sig = { img, data, w: img.naturalWidth, h: img.naturalHeight };
}

// ---------- preview ----------
let drawQueued = false;
function draw() {
  if (drawQueued) return; drawQueued = true;
  requestAnimationFrame(async () => { drawQueued = false; await paint(); });
}
async function paint() {
  const cv = $('pv'), g = cv.getContext('2d'), W = cv.width, H = cv.height;
  const X = v => v * EMU;
  g.clearRect(0, 0, W, H);
  if (S.poster) g.drawImage(S.poster.cv, 0, 0, W, H); else { g.fillStyle = '#3a2a2c'; g.fillRect(0, 0, W, H); }
  g.fillStyle = 'rgba(255,255,255,.41)'; g.fillRect(0, 0, W, X(1356746));
  g.fillStyle = 'rgba(255,255,255,.9)'; g.fillRect(0, X(1100000), W, X(9193193));
  if (S.title) {
    const b = S.title.box, k = Math.min(5000000 / b.w, 860556 / b.h), w = b.w * k, h = b.h * k;
    g.drawImage(S.title.img, b.x, b.y, b.w, b.h, X(3779837 - w / 2), X(550000 - h / 2), X(w), X(h));
  }
  if (S.sig) {
    const k = Math.min(1100000 / S.sig.w, 380000 / S.sig.h), w = S.sig.w * k, h = S.sig.h * k;
    g.drawImage(S.sig.img, X(7470000 - w), X(790000 - h / 2), X(w), X(h));
  }
  const L = layout(toCols(S.list));
  g.font = '600 7px Pretendard, sans-serif';
  L.secs.forEach((s, i) => {
    g.fillStyle = '#' + S.band; g.fillRect(0, X(s.y), X(343379), X(s.h));
    g.save(); g.translate(X(171690), X(s.y + s.h / 2)); g.rotate(Math.PI / 2);
    g.fillStyle = '#f2f2f2'; g.textAlign = 'center'; g.textBaseline = 'middle';
    g.fillText({ townsfolk: 'TOWNSFOLK', outsider: 'OUTSIDERS', minion: 'MINIONS', demon: 'DEMONS' }[s.team].split('').join(' '), 0, 0);
    g.restore();
    g.strokeStyle = '#795A37'; g.lineWidth = 0.6;
    if (i) { g.beginPath(); g.moveTo(X(171690), X(s.y)); g.lineTo(W, X(s.y)); g.stroke(); }
    g.strokeStyle = 'rgba(46,8,10,.5)'; g.beginPath(); g.moveTo(X(3955248), X(s.y + 80000)); g.lineTo(X(3955248), X(s.y + s.h - 80000)); g.stroke();
  });
  for (const it of L.items) {
    const c = it.c, good = c.team === 'townsfolk' || c.team === 'outsider';
    try {
      const im = await loadImg('data/icons/' + encodeURIComponent(c.icon));
      g.drawImage(im, X(it.ix), X(it.iy), X(c.iw), X(c.ih));
    } catch { /* icon missing: skip in preview */ }
    const top = X(it.gy), x = X(it.gx), dx = X(it.gx + c.descDx);
    g.fillStyle = good ? '#0070C0' : '#6E0101'; g.font = '700 10px Pretendard, sans-serif'; g.textBaseline = 'top';
    g.fillText(c.ko, x, top + X(c.h) / 2 - 9);
    g.fillStyle = '#333'; g.font = '6px Pretendard, sans-serif';
    g.fillText(c.en, x + 3, top + X(c.h) / 2 + 3);
    g.font = '5.4px Pretendard, sans-serif'; g.fillStyle = '#222';
    const lines = wrap(g, c.desc, X(1948100 - 39600));
    const lh = X(131500), y0 = top + X(c.h) / 2 - lines.length * lh / 2;
    lines.forEach((ln, k) => g.fillText(ln, dx + X(39600), y0 + k * lh));
  }
  if (L.warnings.length) setStatus($('makeStatus'), L.warnings[0], true);
}
function wrap(g, text, maxW) {
  const out = []; let line = '';
  for (const ch of text) {
    if (g.measureText(line + ch).width > maxW && line) {
      const sp = line.lastIndexOf(' ');
      if (sp > 0) { out.push(line.slice(0, sp)); line = line.slice(sp + 1) + ch; }
      else { out.push(line); line = ch; }
    } else line += ch;
  }
  if (line) out.push(line);
  return out;
}

// ---------- make ----------
function check() {
  const miss = [];
  if (!S.list.length) miss.push('스크립트');
  if (!S.title) miss.push('제목 이미지');
  if (!S.poster) miss.push('포스터');
  if (!S.teller) miss.push('텔러');
  $('makeBtn').disabled = !!miss.length;
  if (miss.length) setStatus($('makeStatus'), `${miss.join(', ')}을(를) 정하면 만들 수 있어요.`);
  else if (!layout(toCols(S.list)).warnings.length) setStatus($('makeStatus'), '준비됐어요.');
}
async function make() {
  const btn = $('makeBtn'), st = $('makeStatus');
  btn.disabled = true; setStatus(st, '만드는 중…');
  try {
    const tpl = await (await fetch('data/template.pptx')).arrayBuffer();
    const { data, warnings } = await buildPptx({
      JSZip: window.JSZip, template: tpl, cols: toCols(S.list),
      icon: async n => new Uint8Array(await (await fetch('data/icons/' + encodeURIComponent(n))).arrayBuffer()),
      bg: S.poster.data, title: S.title, sig: S.sig, band: S.band,
    });
    const name = ($('fileName').value.trim() || '캐릭터 시트').replace(/[\\/:*?"<>|]/g, '');
    const url = URL.createObjectURL(new Blob([data], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }));
    const a = document.createElement('a'); a.href = url; a.download = `${name}_캐릭터 시트.pptx`;
    document.body.append(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
    setStatus(st, warnings.length ? `만들었어요. 단, ${warnings[0]}` : `「${name}_캐릭터 시트.pptx」를 내려받았어요.`, !!warnings.length);
  } catch (e) {
    console.error(e);
    setStatus(st, '만드는 중 문제가 생겼어요: ' + e.message, true);
  }
  btn.disabled = false;
}

// ---------- events ----------
{
  const bindDrop = (zoneId, inputId, fn) => {
    const z = $(zoneId), inp = $(inputId);
    inp.addEventListener('change', () => inp.files[0] && fn(inp.files[0]));
    z.addEventListener('dragover', e => { e.preventDefault(); z.classList.add('over'); });
    z.addEventListener('dragleave', () => z.classList.remove('over'));
    z.addEventListener('drop', e => { e.preventDefault(); z.classList.remove('over'); const f = e.dataTransfer.files[0]; if (f) fn(f); });
  };
  bindDrop('dropScript', 'fScript', onScript);
  bindDrop('dropTitle', 'fTitle', onTitle);
  bindDrop('dropPoster', 'fPoster', onPoster);
  $('teams').addEventListener('click', e => { const b = e.target.closest('button[data-a]'); if (b) move(+b.dataset.i, b.dataset.a); });
  $('addBtn').addEventListener('click', addChar);
  $('addInput').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); addChar(); } });
  $('addInput').addEventListener('change', () => { if (/\(.+\)$/.test($('addInput').value)) addChar(); });
  $('teller').addEventListener('change', e => setTeller(e.target.value));
  $('sigTone').addEventListener('change', async e => { S.tone = e.target.value; await pickSig(); draw(); });
  $('swatches').addEventListener('click', e => { const b = e.target.closest('button[data-c]'); if (!b) return; S.band = b.dataset.c; renderSwatches(); draw(); });
  $('band').addEventListener('input', e => { S.band = e.target.value.slice(1).toUpperCase(); renderSwatches(); draw(); });
  $('bandHex').addEventListener('input', e => {
    const m = e.target.value.trim().match(/^#?([0-9a-f]{6})$/i);
    if (m) { S.band = m[1].toUpperCase(); renderSwatches(); draw(); }
  });
  $('bandHex').addEventListener('blur', () => { $('bandHex').value = '#' + S.band; });
  $('makeBtn').addEventListener('click', make);
  boot();
}
