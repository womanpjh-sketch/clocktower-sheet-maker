import { TEAMS, TEAM_KO, buildPptx, layout } from './engine.js?v=202612221529';
import { renderSheet, loadFonts, jpegToPdf, SLIDE } from './render.js?v=202612221529';
import { makeIndex, fromJson, fromPdf, toCols, autoCols, normKo, normEn } from './script.js?v=202612221529';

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
  teller: '', tone: 'auto', marks: [], markList: [], markIndex: new Map(),
  header: { color: 'FFFFFF', alpha: 41 }, sigScale: 1, markScale: 1, titleDy: 0, sigDy: 0, layout: 'default',
  hline: '795A37', vline: '2E080A', lineRec: [], lineMore: [], band: '352B53', swatches: [], swMore: [],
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
  S.markList = await (await fetch('data/marks.json')).json();
  for (const m of S.markList) { S.markIndex.set(m.id, m.id); S.markIndex.set(normEn(m.name), m.id); }
  S.markIndex.set('지니', 'djinn');
  $('markAdd').innerHTML = '<option value="">+ 마크 추가</option>' +
    ['fabled', 'loric'].map(t => `<optgroup label="${t === 'fabled' ? 'Fabled' : 'Loric'}">${S.markList.filter(m => m.team === t)
      .map(m => `<option value="${esc(m.id)}">${esc(m.name)}</option>`).join('')}</optgroup>`).join('');
  renderMarks();
  $('allChars').innerHTML = S.chars.map(c => `<option value="${esc(c.ko)} (${esc(c.en)})"></option>`).join('');
  renderTeams(); renderSwatches(); renderLineFields(); check();
  try { await loadTemplateImages(); } catch (e) { console.error(e); }
  renderMarks();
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
      r = fromJson(await file.text(), S.index, S.markIndex);
      autoCols(r.found);
    } else {
      r = fromPdf(await readPdf(new Uint8Array(await file.arrayBuffer())), S.index, S.markIndex);
    }
    S.list = r.found;
    S.marks = r.marks || []; renderMarks();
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

// ---------- top-right marks (Djinn and other Fabled / Loric) ----------
const markImgs = new Map();
function markSrc(id) { return id === 'djinn' ? null : `data/marks/${id}.png`; }
function markInfo(id) {
  const m = S.markList.find(x => x.id === id); if (!m) return null;
  if (id === 'djinn') { const im = tplImgs.lamp; return im && { id, name: m.name, img: im, w: im.naturalWidth, h: im.naturalHeight, pad: true }; }
  const im = markImgs.get(id);
  if (!im) { loadImg(markSrc(id)).then(i => { markImgs.set(id, i); draw(); }).catch(() => {}); return null; }
  return { id, name: m.name, img: im, w: im.naturalWidth, h: im.naturalHeight };
}
async function markData() {
  const out = [];
  for (const id of S.marks) {
    const m = S.markList.find(x => x.id === id); if (!m) continue;
    if (id === 'djinn') { const im = tplImgs.lamp; out.push({ name: m.name, w: im.naturalWidth, h: im.naturalHeight, pad: true }); continue; }
    const im = markImgs.get(id) || await loadImg(markSrc(id));
    out.push({ name: m.name, w: im.naturalWidth, h: im.naturalHeight,
      data: new Uint8Array(await (await fetch(markSrc(id))).arrayBuffer()) });
  }
  return out;
}
function renderMarks() {
  $('markChips').innerHTML = S.marks.map(id => {
    const m = S.markList.find(x => x.id === id); if (!m) return '';
    const src = id === 'djinn' ? (tplImgs.lamp?.src || '') : markSrc(id);
    return `<span class="mchip"><img src="${esc(src)}" alt=""><span>${esc(m.name)}</span><button type="button" data-m="${esc(id)}" aria-label="${esc(m.name)} 빼기">×</button></span>`;
  }).join('') || '<span class="hint">없음</span>';
  $('markSizeField').hidden = !S.marks.length;
  draw();
}

// ---------- eyedropper: pick a colour straight from the poster ----------
let dropKey = null;
function setColour(k, c) {
  S[k] = c;
  if (k === 'band') renderSwatches(); else renderLineFields();
  draw();
}
function dropAt(e) {
  const cv = $('dropCv'), r = cv.getBoundingClientRect();
  const x = Math.round((e.clientX - r.left) / r.width * cv.width), y = Math.round((e.clientY - r.top) / r.height * cv.height);
  const d = cv.getContext('2d').getImageData(Math.max(0, x - 2), Math.max(0, y - 2), 5, 5).data;
  let rr = 0, gg = 0, bb = 0, n = 0;
  for (let i = 0; i < d.length; i += 4) { rr += d[i]; gg += d[i + 1]; bb += d[i + 2]; n++; }
  const hx = v => Math.round(v / n).toString(16).padStart(2, '0');
  return { c: (hx(rr) + hx(gg) + hx(bb)).toUpperCase(), lx: e.clientX - r.left + cv.offsetLeft, ly: e.clientY - r.top + cv.offsetTop };
}
function openDropper(k) {
  if (!S.poster) return;
  dropKey = k;
  const src = S.poster.cv, cv = $('dropCv'), sc = Math.min(1, 1400 / src.height);
  cv.width = Math.round(src.width * sc); cv.height = Math.round(src.height * sc);
  cv.getContext('2d', { willReadFrequently: true }).drawImage(src, 0, 0, cv.width, cv.height);
  $('dropTitle').textContent = k === 'band' ? '포스터에서 유형 띠 색 고르기' : '포스터에서 가로 구분선 색 고르기';
  $('dropDot').style.background = '#' + S[k]; $('dropHex').textContent = '#' + S[k];
  $('dropLens').hidden = true;
  $('dropDlg').showModal();
}
function initDropper() {
  document.querySelectorAll('.dropper').forEach(b => b.addEventListener('click', () => openDropper(b.dataset.k)));
  const cv = $('dropCv'), lens = $('dropLens');
  cv.addEventListener('pointermove', e => {
    const p = dropAt(e);
    lens.hidden = false; lens.style.left = p.lx + 'px'; lens.style.top = p.ly + 'px'; lens.style.background = '#' + p.c;
    $('dropDot').style.background = '#' + p.c; $('dropHex').textContent = '#' + p.c;
  });
  cv.addEventListener('pointerleave', () => { lens.hidden = true; $('dropDot').style.background = '#' + S[dropKey]; $('dropHex').textContent = '#' + S[dropKey]; });
  cv.addEventListener('click', e => { setColour(dropKey, dropAt(e).c); $('dropDlg').close(); });
  $('dropClose').addEventListener('click', () => $('dropDlg').close());
  $('dropDlg').addEventListener('click', e => { if (e.target === $('dropDlg')) $('dropDlg').close(); });
}

// ---------- step 2: characters ----------
function renderTeams() {
  const box = $('teams');
  box.innerHTML = TEAMS.map(t => {
    const f = S.list.filter(e => e.c.team === t);
    const col = k => f.filter(e => e.col === k).map(e => chip(e)).join('') || '<p>비어 있음</p>';
    if (S.layout === 'split') {
      const side = t === 'townsfolk' ? '시트 왼쪽' : '시트 오른쪽';
      return `<div class="team"><h3>${TEAM_KO[t]} <small>${f.length}명 · ${side}</small></h3>
        <div class="cols one"><div class="col">${f.map(e => chip(e)).join('') || '<p>비어 있음</p>'}</div></div></div>`;
    }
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
      ${S.layout === 'split' ? '' : `<button type="button" data-a="side" data-i="${i}" aria-label="${esc(c.ko)} 반대쪽 칸으로">${e.col ? '←' : '→'}</button>`}
      <button type="button" data-a="del" data-i="${i}" aria-label="${esc(c.ko)} 빼기">×</button>
    </span></div>`;
}
function move(i, a) {
  const e = S.list[i];
  const same = S.list.filter(x => x.c.team === e.c.team && (S.layout === 'split' || x.col === e.col));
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
  ({ top: S.swatches, more: S.swMore } = bandColors(cv));
  ({ top: S.lineRec, more: S.lineMore } = bandColors(cv, 0.42, 3, [LINE_DEF.hline]));
  S.band = S.swatches[0] || '352B53';
  renderSwatches(); renderLineFields();
  document.querySelectorAll('.dropper').forEach(b => { b.disabled = false; b.title = ''; });
  const dz = $('dropPoster'); dz.classList.add('done'); showThumb(dz, img.src);
  await pickSig(); draw(); check();
}
function showThumb(dz, src) {
  let im = dz.querySelector('img');
  if (!im) { im = document.createElement('img'); im.alt = ''; dz.append(im); }
  im.src = src;
}
// dark, saturated colours that cover the most of the poster
const hueOf = hx => {
  const r = parseInt(hx.slice(0, 2), 16), g = parseInt(hx.slice(2, 4), 16), b = parseInt(hx.slice(4, 6), 16);
  const mx = Math.max(r, g, b), mn = Math.min(r, g, b), c = mx - mn;
  if (!c) return 0;
  const h = mx === r ? ((g - b) / c) % 6 : mx === g ? (b - r) / c + 2 : (r - g) / c + 4;
  return (h * 60 + 360) % 360;
};
const hueGap = (a, b) => { const d = Math.abs(a - b) % 360; return Math.min(d, 360 - d); };
// Poster colours for the bands/dividers: up to n picks, as far apart in hue as the poster allows
// (wide gap first, then narrower), so the choices are not four shades of the same colour.
function bandColors(cv, maxL = 0.3, n = 4, avoid = [], extra = 12) {
  const s = document.createElement('canvas'); s.width = 90; s.height = Math.round(90 / A4);
  const g = s.getContext('2d'); g.drawImage(cv, 0, 0, s.width, s.height);
  const d = g.getImageData(0, 0, s.width, s.height).data, bins = new Map();
  for (let i = 0; i < d.length; i += 4) {
    const r = d[i] / 255, gg = d[i + 1] / 255, b = d[i + 2] / 255;
    const mx = Math.max(r, gg, b), mn = Math.min(r, gg, b), l = (mx + mn) / 2, c = mx - mn;
    if (l < 0.08 || l > 0.75 || c < 0.06) continue;   // picks are darkened later, so brighter areas count too
    let hue = mx === r ? ((gg - b) / c) % 6 : mx === gg ? (b - r) / c + 2 : (r - gg) / c + 4;
    hue = Math.round(((hue * 60 + 360) % 360) / 10) % 36 + 36 * (l < 0.25 ? 0 : l < 0.45 ? 1 : 2);   // hue × dark/mid/light
    const e = bins.get(hue) || { n: 0, r: 0, g: 0, b: 0, w: 0 };
    const wt = c;                       // favour stronger colour
    e.n++; e.w += wt; e.r += d[i] * wt; e.g += d[i + 1] * wt; e.b += d[i + 2] * wt;
    bins.set(hue, e);
  }
  const hex = v => Math.round(v).toString(16).padStart(2, '0');
  const cands = [...bins.values()].filter(e => e.n > 6).sort((a, b) => b.w - a.w)
    .map(e => {   // darken toward the template's depth so white labels stay readable
      let r = e.r / e.w, g = e.g / e.w, b = e.b / e.w;
      const L = (Math.max(r, g, b) + Math.min(r, g, b)) / 2 / 255, k = L > maxL ? maxL / L : 1;
      return (hex(r * k) + hex(g * k) + hex(b * k)).toUpperCase();
    });
  const rgbGap = (a, b) => Math.hypot(...[0, 2, 4].map(i => parseInt(a.substr(i, 2), 16) - parseInt(b.substr(i, 2), 16)));
  const taken = avoid.map(hueOf), used = [...avoid];
  // greedy: take colours as far from everything already shown as the poster allows, widest hue gap first
  const pick = (max, passes) => {
    const got = [];
    for (const [gap, minRgb] of passes) for (const c of cands) {
      if (got.length >= max) return got;
      if (used.some(o => rgbGap(o, c) < minRgb)) continue;
      const h = hueOf(c);
      if (taken.every(t => hueGap(t, h) >= gap)) { got.push(c); used.push(c); taken.push(h); }
    }
    return got;
  };
  const out = pick(n, [[60, 20], [40, 20], [25, 20], [12, 20], [0, 20]]);   // a single-colour poster still gets n picks
  // "추천 더보기": more poster colours, still avoiding the families already shown; a same-hue colour only
  // gets in when it is clearly lighter/darker/greyer than everything listed
  const more = pick(extra, [[40, 20], [25, 20], [15, 22], [8, 28], [0, 34]]);
  return { top: out, more };
}
const swBtns = (list, cur, k = '') => list.map(c =>
  `<button type="button" style="background:#${c}" data-c="${c}"${k ? ` data-k="${k}"` : ''} aria-label="추천 색 #${c}" aria-pressed="${c === cur}"></button>`).join('');
function renderMore(id, list, cur, k) {
  $(id + 'Btn').hidden = !list.length;
  $(id).innerHTML = swBtns(list, cur, k);
  if (!list.length) $(id).hidden = true;
  $(id + 'Btn').textContent = $(id).hidden ? `추천 더보기 (${list.length})` : '추천 접기';
}
function renderSwatches() {
  $('swatches').innerHTML = swBtns(S.swatches, S.band);
  renderMore('bandMore', S.swMore, S.band);
  $('recLbl').textContent = S.swatches.length ? '포스터 추천 색' : (S.poster ? '추천할 만한 색을 찾지 못했어요. 직접 골라 주세요' : '포스터를 올리면 어울리는 색을 추천해요');
  $('band').value = '#' + S.band.toLowerCase();
  $('bandDot').style.background = '#' + S.band;
  if (document.activeElement !== $('bandHex')) $('bandHex').value = '#' + S.band;
}
// horizontal divider colour (the vertical one stays the template colour): the template colour always comes first, then poster picks, then a free picker
const LINE_DEF = { hline: '795A37', vline: '2E080A' };
function renderLineFields() {
  for (const k of ['hline']) {
    const recs = [LINE_DEF[k], ...S.lineRec.filter(c => c !== LINE_DEF[k])].slice(0, 4);
    $(k + 'Sw').innerHTML = recs.map((c, i) =>
      `<button type="button" style="background:#${c}" data-k="${k}" data-c="${c}" aria-label="${i ? '추천 색' : '기본 색'} #${c}" aria-pressed="${c === S[k]}"></button>`).join('');
    renderMore(k + 'More', S.lineMore, S[k], k);
    $(k + 'Dot').style.background = '#' + S[k];
    $(k + 'Pick').value = '#' + S[k].toLowerCase();
    if (document.activeElement !== $(k + 'Hex')) $(k + 'Hex').value = '#' + S[k];
  }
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
const icons = new Map();          // icon file -> HTMLImageElement (loaded)
const tplImgs = {};               // lamp + design credit from the template
async function ensureIcons() {
  await Promise.all(S.list.map(async e => {
    if (icons.has(e.c.icon)) return;
    try { icons.set(e.c.icon, await loadImg('data/icons/' + encodeURIComponent(e.c.icon))); } catch { icons.set(e.c.icon, null); }
  }));
}
async function loadTemplateImages() {
  const zip = await window.JSZip.loadAsync(await (await fetch('data/template.pptx')).arrayBuffer());
  for (const [k, f] of [['designed', 'image2.png'], ['lamp', 'image4.png']]) {
    const b = await zip.file('ppt/media/' + f).async('blob');
    tplImgs[k] = await loadImg(URL.createObjectURL(b));
  }
}
function sheetData() {
  return {
    L: layout(toCols(S.list), S.layout), band: S.band, poster: S.poster?.cv,
    title: S.title, sig: S.sig, icon: n => icons.get(n), ...tplImgs,
    marks: S.marks.map(id => markInfo(id)).filter(Boolean),
    header: S.header, sigScale: S.sigScale, markScale: S.markScale, titleDy: S.titleDy, sigDy: S.sigDy, hline: S.hline, vline: S.vline,
  };
}
let drawQueued = false;
function draw() {
  if (drawQueued) return; drawQueued = true;
  requestAnimationFrame(async () => {
    drawQueued = false;
    await Promise.all([loadFonts(), ensureIcons()]);
    const cv = $('pv'), g = cv.getContext('2d');
    const d = sheetData();
    renderSheet(g, cv.width / SLIDE.w, d);
    if (d.L.warnings.length) setStatus($('makeStatus'), d.L.warnings[0] + (S.layout === 'split' ? '' : ' 배치 방식을 "디자인 B (세로형)"로 바꾸면 여유가 생길 수 있어요.'), true);
  });
}

// ---------- make ----------
function check() {
  const miss = [];
  if (!S.list.length) miss.push('스크립트');
  if (!S.title) miss.push('제목 이미지');
  if (!S.poster) miss.push('포스터');
  if (!S.teller) miss.push('텔러');
  $('makeBtn').disabled = $('pdfBtn').disabled = $('jpgBtn').disabled = !!miss.length;
  if (miss.length) setStatus($('makeStatus'), `${miss.join(', ')}을(를) 정하면 만들 수 있어요.`);
  else if (!layout(toCols(S.list), S.layout).warnings.length) setStatus($('makeStatus'), '준비됐어요.');
}
const baseName = () => ($('fileName').value.trim() || '캐릭터 시트').replace(/[\\/:*?"<>|]/g, '');
function save(data, filename, type) {
  const url = URL.createObjectURL(new Blob([data], { type }));
  const a = document.createElement('a'); a.href = url; a.download = filename;
  document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}
async function sheetJpeg() {
  await Promise.all([loadFonts(), ensureIcons()]);
  const cv = document.createElement('canvas');
  cv.width = 2067; cv.height = Math.round(2067 * SLIDE.h / SLIDE.w);   // A4 at 250 dpi
  const g = cv.getContext('2d');
  g.fillStyle = '#fff'; g.fillRect(0, 0, cv.width, cv.height);
  renderSheet(g, cv.width / SLIDE.w, sheetData());
  return { cv, jpg: await bytes(await toBlob(cv, 'image/jpeg', 0.92)) };
}
async function makeImage(kind) {
  const btn = $(kind === 'pdf' ? 'pdfBtn' : 'jpgBtn'), st = $('makeStatus');
  btn.disabled = true; setStatus(st, `${kind.toUpperCase()} 만드는 중…`);
  try {
    const { cv, jpg } = await sheetJpeg();
    const name = baseName();
    if (kind === 'pdf') save(jpegToPdf(jpg, cv.width, cv.height), `${name}_캐릭터 시트.pdf`, 'application/pdf');
    else save(jpg, `${name}_캐릭터 시트.jpg`, 'image/jpeg');
    setStatus(st, `「${name}_캐릭터 시트.${kind}」를 내려받았어요.`);
  } catch (e) {
    console.error(e);
    setStatus(st, `${kind.toUpperCase()}를 만드는 중 문제가 생겼어요: ` + e.message, true);
  }
  btn.disabled = false;
}
async function make() {
  const btn = $('makeBtn'), st = $('makeStatus');
  btn.disabled = true; setStatus(st, '만드는 중…');
  try {
    const tpl = await (await fetch('data/template.pptx')).arrayBuffer();
    const { data, warnings } = await buildPptx({
      JSZip: window.JSZip, template: tpl, cols: toCols(S.list), layout: S.layout,
      icon: async n => new Uint8Array(await (await fetch('data/icons/' + encodeURIComponent(n))).arrayBuffer()),
      bg: S.poster.data, title: S.title, sig: S.sig, band: S.band, marks: await markData(),
      header: S.header, sigScale: S.sigScale, markScale: S.markScale, titleDy: S.titleDy, sigDy: S.sigDy, hline: S.hline, vline: S.vline,
    });
    const name = baseName();
    save(data, `${name}_캐릭터 시트.pptx`, 'application/vnd.openxmlformats-officedocument.presentationml.presentation');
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
  initDropper();
  for (const id of ['swatches', 'bandMore']) $(id).addEventListener('click', e => { const b = e.target.closest('button[data-c]'); if (!b) return; S.band = b.dataset.c; renderSwatches(); draw(); });
  for (const id of ['bandMore', 'hlineMore']) $(id + 'Btn').addEventListener('click', () => {
    $(id).hidden = !$(id).hidden; id === 'bandMore' ? renderSwatches() : renderLineFields();
  });
  for (const k of ['hline']) {
    $(k + 'More').addEventListener('click', e => { const b = e.target.closest('button[data-c]'); if (!b) return; S[k] = b.dataset.c; renderLineFields(); draw(); });
    $(k + 'Sw').addEventListener('click', e => { const b = e.target.closest('button[data-c]'); if (!b) return; S[k] = b.dataset.c; renderLineFields(); draw(); });
    $(k + 'Pick').addEventListener('input', e => { S[k] = e.target.value.slice(1).toUpperCase(); renderLineFields(); draw(); });
    $(k + 'Hex').addEventListener('input', e => { const m = e.target.value.trim().match(/^#?([0-9a-f]{6})$/i); if (m) { S[k] = m[1].toUpperCase(); renderLineFields(); draw(); } });
    $(k + 'Hex').addEventListener('blur', () => { $(k + 'Hex').value = '#' + S[k]; });
  }
  $('band').addEventListener('input', e => { S.band = e.target.value.slice(1).toUpperCase(); renderSwatches(); draw(); });
  $('bandHex').addEventListener('input', e => {
    const m = e.target.value.trim().match(/^#?([0-9a-f]{6})$/i);
    if (m) { S.band = m[1].toUpperCase(); renderSwatches(); draw(); }
  });
  $('bandHex').addEventListener('blur', () => { $('bandHex').value = '#' + S.band; });
  $('layoutSel').addEventListener('change', e => {
    S.layout = e.target.value;
    // one list per type in the split layout (left column first); back to two balanced columns otherwise
    const byTeam = TEAMS.flatMap(t => [0, 1].flatMap(k => S.list.filter(x => x.c.team === t && (x.col === k || (k === 1 && x.col !== 0)))));
    S.list = byTeam;
    if (S.layout === 'split') S.list.forEach(x => { x.col = 0; }); else autoCols(S.list);
    renderTeams(); draw(); check();
  });
  $('markAdd').addEventListener('change', e => { const v = e.target.value; e.target.value = ''; if (v && !S.marks.includes(v)) { S.marks.push(v); renderMarks(); } });
  $('markChips').addEventListener('click', e => { const b = e.target.closest('button[data-m]'); if (!b) return; S.marks = S.marks.filter(x => x !== b.dataset.m); renderMarks(); });
  $('hdColor').addEventListener('change', e => { S.header.color = e.target.value; draw(); });
  const slider = (id, out, fn) => { const f = () => { $(out).textContent = $(id).value + '%'; fn(+$(id).value); draw(); }; $(id).addEventListener('input', f); f(); };
  slider('hdAlpha', 'hdAlphaV', v => { S.header.alpha = v; });
  slider('sigSize', 'sigSizeV', v => { S.sigScale = v / 100; });
  // up/down in mm (36,000 EMU = 1 mm); negative = up
  const mm = (id, out, fn) => { const f = () => { const v = +$(id).value; $(out).textContent = v === 0 ? '0' : (v < 0 ? `위 ${-v}mm` : `아래 ${v}mm`); fn(v * 36000); draw(); }; $(id).addEventListener('input', f); f(); };
  mm('titleY', 'titleYV', v => { S.titleDy = v; });
  mm('sigY', 'sigYV', v => { S.sigDy = v; });
  slider('markSize', 'markSizeV', v => { S.markScale = v / 100; });
  $('makeBtn').addEventListener('click', make);
  $('pdfBtn').addEventListener('click', () => makeImage('pdf'));
  $('jpgBtn').addEventListener('click', () => makeImage('jpg'));
  boot();
}
