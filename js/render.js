// Draws the sheet on a canvas the way the PPTX lays it out: used for the live
// preview and for the PDF download. Text comes from each character's slide XML.

import { marks } from './engine.js?v=202612221529';

const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const PT = 12700;                       // EMU per point
export const SLIDE = { w: 7559675, h: 10691813 };

// fonts the sheet uses, and what stands in for them on the web
const FONTS = [
  ['KBO Dia Gothic', 'vendor/fonts/KBO-Dia-Gothic_bold.woff', '700'],
  ['Pretendard', 'vendor/fonts/Pretendard-Regular.woff2', '400'],
  ['Pretendard', 'vendor/fonts/Pretendard-Medium.woff2', '500'],
  ['Pretendard', 'vendor/fonts/Pretendard-Bold.woff2', '700'],
  ['Gowun Batang', 'vendor/fonts/gowun-batang-latin-700-normal.woff2', '700'],
  ['Gowun Batang', 'vendor/fonts/gowun-batang-korean-700-normal.woff2', '700'],
];
let fontsReady = null;
export function loadFonts() {
  if (!fontsReady) {
    fontsReady = Promise.all(FONTS.map(([fam, url, weight]) => {
      const f = new FontFace(fam, `url(${url})`, { weight });
      document.fonts.add(f);
      return f.load().catch(() => null);
    }));
  }
  return fontsReady;
}
function cssFont(typeface, bold, px) {
  const t = typeface || '';
  if (/KBO/.test(t)) return `700 ${px}px "KBO Dia Gothic", Pretendard, sans-serif`;
  if (/조선|Batang|Myeong|명조/.test(t)) return `700 ${px}px "Gowun Batang", serif`;
  const w = bold ? 700 : /Medium/.test(t) ? 500 : 400;
  return `${w} ${px}px Pretendard, "Apple SD Gothic Neo", "Malgun Gothic", sans-serif`;
}

// ---------- parse a character group into positioned text boxes ----------
const parsed = new Map();
function parseGroup(xml) {
  if (parsed.has(xml)) return parsed.get(xml);
  const doc = new DOMParser().parseFromString(
    `<root xmlns:p="${NS_P}" xmlns:a="${NS_A}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">${xml}</root>`, 'application/xml');
  const top = doc.documentElement.firstElementChild;
  const boxes = [];
  walk(top, null, boxes);
  const x = xf(top);
  const res = { boxes, off: { x: x.x, y: x.y } };
  parsed.set(xml, res);
  return res;
}
const kid = (el, ns, name) => [...el.children].find(c => c.namespaceURI === ns && c.localName === name);
const kids = (el, ns, name) => [...el.children].filter(c => c.namespaceURI === ns && c.localName === name);
function xf(el) {
  const pr = kid(el, NS_P, el.localName === 'grpSp' ? 'grpSpPr' : 'spPr');
  const x = pr && kid(pr, NS_A, 'xfrm');
  if (!x) return null;
  const g = (n, a) => +kid(x, NS_A, n)?.getAttribute(a) || 0;
  return { x: g('off', 'x'), y: g('off', 'y'), w: g('ext', 'cx'), h: g('ext', 'cy'),
    cx: g('chOff', 'x'), cy: g('chOff', 'y'), cw: g('chExt', 'cx'), ch: g('chExt', 'cy') };
}
// map: child coords -> slide coords (as a function), composed down the tree
function walk(el, map, out) {
  const t = xf(el);
  if (el.localName === 'grpSp') {
    const m2 = p => {
      const sx = t.cw ? t.w / t.cw : 1, sy = t.ch ? t.h / t.ch : 1;
      const q = { x: t.x + (p.x - t.cx) * sx, y: t.y + (p.y - t.cy) * sy, w: p.w * sx, h: p.h * sy };
      return map ? map(q) : q;
    };
    for (const c of el.children) if (c.localName === 'sp' || c.localName === 'grpSp') walk(c, m2, out);
    return;
  }
  if (el.localName !== 'sp' || !t) return;
  const tb = kid(el, NS_P, 'txBody');
  if (!tb) return;
  const r = map ? map(t) : t;
  out.push({ rect: r, body: readBody(tb) });
}
function readRPr(el, base) {
  const o = { ...base };
  if (!el) return o;
  if (el.getAttribute('sz')) o.sz = +el.getAttribute('sz') / 100;
  if (el.getAttribute('b') !== null) o.b = el.getAttribute('b') === '1';
  const fill = kid(el, NS_A, 'solidFill');
  const rgb = fill && kid(fill, NS_A, 'srgbClr');
  if (rgb) o.color = '#' + rgb.getAttribute('val');
  const ea = kid(el, NS_A, 'ea') || kid(el, NS_A, 'latin');
  if (ea) o.face = ea.getAttribute('typeface');
  return o;
}
function readBody(tb) {
  const bp = kid(tb, NS_A, 'bodyPr');
  const g = (a, d) => bp.getAttribute(a) !== null ? +bp.getAttribute(a) : d;
  const fit = kid(bp, NS_A, 'normAutofit');
  const scale = fit && fit.getAttribute('fontScale') ? +fit.getAttribute('fontScale') / 100000 : 1;
  const lnRed = fit && fit.getAttribute('lnSpcReduction') ? +fit.getAttribute('lnSpcReduction') / 100000 : 0;
  const ls = kid(tb, NS_A, 'lstStyle');
  const lvl = ls && kid(ls, NS_A, 'lvl1pPr');
  const base = readRPr(lvl && kid(lvl, NS_A, 'defRPr'), { sz: 18, b: false, color: '#000000', face: '' });
  const paras = kids(tb, NS_A, 'p').map(p => {
    const ppr = kid(p, NS_A, 'pPr');
    const runs = [];
    for (const c of p.children) {
      if (c.localName === 'r') runs.push({ text: kid(c, NS_A, 't')?.textContent || '', ...readRPr(kid(c, NS_A, 'rPr'), base) });
      else if (c.localName === 'br') runs.push({ br: true, ...readRPr(kid(c, NS_A, 'rPr'), base) });
    }
    const end = readRPr(kid(p, NS_A, 'endParaRPr'), base);
    return { runs, end, algn: ppr?.getAttribute('algn') || 'l' };
  });
  return {
    wrap: bp.getAttribute('wrap') !== 'none', anchor: bp.getAttribute('anchor') || 't',
    l: g('lIns', 91440), r: g('rIns', 91440), t: g('tIns', 45720), b: g('bIns', 45720),
    scale, lnRed, paras, autofit: !!fit,
  };
}

// ---------- text layout ----------
function layoutText(g, body, k, maxW) {
  // returns lines: [{segs:[{text,font,color,w}], w, h}]
  const lines = [];
  for (const p of body.paras) {
    let line = { segs: [], w: 0, h: 0, algn: p.algn };
    const push = () => { if (!line.h) line.h = p.end.sz * body.scale; lines.push(line); line = { segs: [], w: 0, h: 0, algn: p.algn }; };
    for (const r of p.runs) {
      const sz = r.sz * body.scale;
      if (r.br) { line.h = Math.max(line.h, sz); push(); continue; }
      const font = cssFont(r.face, r.b, sz * PT * k);
      g.font = font;
      // break into tokens: words with their trailing space, so lines wrap at spaces like PowerPoint
      const toks = r.text.match(/[^\s]+\s*|\s+/g) || [];
      for (let tok of toks) {
        let w = g.measureText(tok).width;
        if (body.wrap && line.w + g.measureText(tok.trimEnd()).width > maxW && line.segs.length) push();
        // a single word longer than the line: split by letters
        if (body.wrap && w > maxW) lines.split = true;
        while (body.wrap && w > maxW) {
          let n = tok.length;
          while (n > 1 && g.measureText(tok.slice(0, n)).width > maxW - line.w) n--;
          line.segs.push({ text: tok.slice(0, n), font, color: r.color, w: g.measureText(tok.slice(0, n)).width });
          line.h = Math.max(line.h, sz); push();
          tok = tok.slice(n); w = g.measureText(tok).width;
        }
        if (!line.segs.length) { tok = tok.replace(/^\s+/, ''); w = g.measureText(tok).width; }
        line.segs.push({ text: tok, font, color: r.color, w });
        line.w += w; line.h = Math.max(line.h, sz);
      }
    }
    push();
  }
  for (const ln of lines) ln.lh = ln.h * 1.2 * (1 - (lnRedOf(body)));
  return lines;
}
const lnRedOf = b => b.lnRed;

function drawBox(g, box, k, dx, dy) {
  const { rect, body } = box;
  const x = (rect.x + dx) * k, y = (rect.y + dy) * k, w = rect.w * k, h = rect.h * k;
  const innerW = w - (body.l + body.r) * k;
  let lines = layoutText(g, body, k, body.wrap ? innerW : Infinity);
  let total = lines.reduce((s, l) => s + l.lh * PT * k, 0);
  // "shrink text on overflow": web fonts run wider than the sheet's, so shrink instead of splitting words
  if (body.autofit) {
    const room = h - (body.t + body.b) * k;
    let f = 1;
    while ((lines.split || total > room) && f > 0.5) {
      f -= 0.04;
      lines = layoutText(g, { ...body, scale: body.scale * f }, k, innerW);
      total = lines.reduce((s, l) => s + l.lh * PT * k, 0);
    }
  }
  let cy = body.anchor === 'ctr' ? y + (h - total) / 2 : body.anchor === 'b' ? y + h - body.b * k - total : y + body.t * k;
  g.textBaseline = 'alphabetic';
  for (const ln of lines) {
    const lh = ln.lh * PT * k;
    const tw = ln.segs.reduce((s, sg) => s + sg.w, 0);
    let cx = x + body.l * k;
    if (ln.algn === 'ctr') cx = x + body.l * k + (innerW - tw) / 2;
    else if (ln.algn === 'r') cx = x + w - body.r * k - tw;
    const base = cy + lh * 0.5 + ln.h * PT * k * 0.36;
    for (const sg of ln.segs) { g.font = sg.font; g.fillStyle = sg.color; g.fillText(sg.text, cx, base); cx += sg.w; }
    cy += lh;
  }
}

// ---------- the whole sheet ----------
/**
 * g: 2D context sized to the slide at k px per EMU
 * d: { L (layout()), band, poster (canvas|image), title {img, box}, sig {img, w, h}, icon(name)->img, lamp, designed }
 */
export function renderSheet(g, k, d) {
  const W = SLIDE.w * k, H = SLIDE.h * k, X = v => v * k;
  g.save();
  g.clearRect(0, 0, W, H);
  if (d.poster) g.drawImage(d.poster, 0, 0, W, H); else { g.fillStyle = '#3a2a2c'; g.fillRect(0, 0, W, H); }
  const hd = d.header || { color: 'FFFFFF', alpha: 41 };
  g.fillStyle = hd.color === '000000' ? `rgba(0,0,0,${hd.alpha / 100})` : `rgba(255,255,255,${hd.alpha / 100})`;
  g.fillRect(X(-6351), 0, X(7566026), X(1356746));
  const ML = d.marks || [];
  const M = marks(d.sig, d.sigScale, ML, d.markScale, d.sigDy || 0);
  g.fillStyle = 'rgba(255,255,255,.9)'; g.fillRect(X(-66027), X(d.L.top), X(7892717), X(10293193 - d.L.top));
  if (d.title) {
    const b = d.title.box, s = Math.min(5000000 / b.w, 860556 / b.h), w = b.w * s, h = b.h * s;
    g.drawImage(d.title.img, b.x, b.y, b.w, b.h, X(3779837 - w / 2), X(550000 + (d.titleDy || 0) - h / 2), X(w), X(h));
  }
  ML.forEach((m, i) => { if (m.img) { const P = M.marks[i]; g.drawImage(m.img, X(P.x), X(P.y), X(P.w), X(P.h)); } });
  if (d.sig) g.drawImage(d.sig.img, X(M.sig.x), X(M.sig.y), X(M.sig.w), X(M.sig.h));
  const LBL = { townsfolk: 'TOWNSFOLK', outsider: 'OUTSIDERS', minion: 'MINIONS', demon: 'DEMONS' };
  d.L.secs.forEach(s => {
    g.fillStyle = '#' + d.band; g.fillRect(X(s.bx), X(s.y), X(343379), X(s.h));
    // vertical label: 11.33pt, letter-spaced, rotated like eaVert
    g.save(); g.translate(X(s.bx + 171690 + 38856), X(s.y + s.h / 2)); g.rotate(Math.PI / 2);
    g.fillStyle = '#f2f2f2'; g.font = cssFont('조선100년체', true, 11.33 * PT * k); g.textBaseline = 'middle';
    const sp = 6.48 * PT * k, chars = [...LBL[s.team]];
    const tw = chars.reduce((a, c) => a + g.measureText(c).width + sp, -sp);
    let cx = -tw / 2;
    for (const c of chars) { g.fillText(c, cx, 0); cx += g.measureText(c).width + sp; }
    g.restore();
    if (s.hline) {   // brown rule with a diamond head between sections
      g.strokeStyle = '#' + (d.hline || '795A37'); g.lineWidth = Math.max(0.5, X(9525));
      g.beginPath(); g.moveTo(X(s.lx), X(s.y)); g.lineTo(X(171690 + 7674211), X(s.y)); g.stroke();
      const r = X(40000); g.fillStyle = '#' + (d.hline || '795A37');
      g.beginPath(); g.moveTo(X(s.lx) - r, X(s.y)); g.lineTo(X(s.lx), X(s.y) - r / 1.6); g.lineTo(X(s.lx) + r, X(s.y)); g.lineTo(X(s.lx), X(s.y) + r / 1.6); g.fill();
    }
    if (!s.vline) return;
    const y0 = X(s.y + 40000), y1 = X(s.y + s.h - 40000);
    const gr = g.createLinearGradient(0, y0, 0, y1);
    const vc = d.vline || '2E080A', rgb = [0, 2, 4].map(i => parseInt(vc.slice(i, i + 2), 16)).join(',');
    gr.addColorStop(0, `rgba(${rgb},0)`); gr.addColorStop(0.16, `rgba(${rgb},1)`);
    gr.addColorStop(0.85, `rgba(${rgb},1)`); gr.addColorStop(1, `rgba(${rgb},0)`);
    g.strokeStyle = gr; g.lineWidth = Math.max(0.5, X(9525));
    g.beginPath(); g.moveTo(X(3955248), y0); g.lineTo(X(3955248), y1); g.stroke();
  });
  for (const it of d.L.items) {
    const c = it.c, ic = d.icon(c.icon);
    if (ic) g.drawImage(ic, X(it.ix), X(it.iy), X(c.iw), X(c.ih));
    const grp = parseGroup(c.xml);
    const dx = it.gx - grp.off.x, dy = it.gy - grp.off.y;
    for (const b of grp.boxes) drawBox(g, b, k, dx, dy);
  }
  // footer: "* 첫번째 밤 제외" pill and the design credit
  g.fillStyle = 'rgba(255,255,255,.89)';
  const fx = X(2682052), fy = X(10371006), fw = X(2243037), fh = X(288202), rr = fh * 0.17;
  g.beginPath(); g.roundRect ? g.roundRect(fx, fy, fw, fh, rr) : g.rect(fx, fy, fw, fh); g.fill();
  g.fillStyle = '#000'; g.font = cssFont('조선100년체', true, 11.87 * PT * k); g.textAlign = 'center'; g.textBaseline = 'middle';
  g.fillText('* 첫번째 밤 제외', fx + fw / 2, fy + fh / 2);
  g.textAlign = 'start';
  if (d.designed) {
    const im = d.designed, iw = im.naturalWidth, ih = im.naturalHeight;
    const sx = iw * 0.12791, sy = ih * 0.35486, sw = iw * (1 - 0.12791 - 0.11274), sh = ih * (1 - 0.35486 - 0.40407);
    g.drawImage(im, sx, sy, sw, sh, X(6332654), X(10370385), X(1153152), X(244067));
  }
  g.restore();
}

// ---------- one-page PDF holding a JPEG ----------
export function jpegToPdf(jpeg, pxW, pxH) {
  const enc = new TextEncoder(), parts = [], offs = [];
  let len = 0;
  const add = b => { const u = typeof b === 'string' ? enc.encode(b) : b; parts.push(u); len += u.length; };
  const W = (SLIDE.w / PT).toFixed(2), H = (SLIDE.h / PT).toFixed(2);
  const content = `q ${W} 0 0 ${H} 0 0 cm /Im0 Do Q`;
  add('%PDF-1.4\n%\xE2\xE3\xCF\xD3\n');
  const obj = (n, body) => { offs[n] = len; add(`${n} 0 obj\n`); body(); add('\nendobj\n'); };
  obj(1, () => add('<< /Type /Catalog /Pages 2 0 R >>'));
  obj(2, () => add('<< /Type /Pages /Kids [3 0 R] /Count 1 >>'));
  obj(3, () => add(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${W} ${H}] /Resources << /XObject << /Im0 4 0 R >> >> /Contents 5 0 R >>`));
  obj(4, () => { add(`<< /Type /XObject /Subtype /Image /Width ${pxW} /Height ${pxH} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${jpeg.length} >>\nstream\n`); add(jpeg); add('\nendstream'); });
  obj(5, () => add(`<< /Length ${content.length} >>\nstream\n${content}\nendstream`));
  const xref = len;
  add(`xref\n0 6\n0000000000 65535 f \n${[1, 2, 3, 4, 5].map(n => String(offs[n]).padStart(10, '0') + ' 00000 n \n').join('')}`);
  add(`trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`);
  const out = new Uint8Array(len); let p = 0;
  for (const u of parts) { out.set(u, p); p += u.length; }
  return out;
}
