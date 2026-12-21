// Sheet engine: lays out the chosen characters and writes the PPTX from the template.
// Works in the browser and in Node (pass JSZip in).

export const TEAMS = ['townsfolk', 'outsider', 'minion', 'demon'];
export const TEAM_KO = { townsfolk: '마을주민', outsider: '외지인', minion: '하수인', demon: '악마' };

// Template geometry (EMU), from the reference sheets.
const G = {
  top: 1100000, bottom: 10293192,          // white panel
  descX: [1922379, 5536339],               // 설명 box x, left/right column
  iconCx: [708346, 4322306],               // icon centre x
  band: { townsfolk: 16, outsider: 199, minion: 215, demon: 219 },   // band rect ids
  hline: { outsider: 47, minion: 220, demon: 222 },                  // line at top of section
  vline: { townsfolk: 56, outsider: 304, minion: 258, demon: 259 },  // centre divider
  title: { id: 9, cx: 3779837, cy: 550000, maxW: 5000000, maxH: 860556 },
  djinn: 7,
  sig: { id: 20, right: 7470000, cy: 790000, maxW: 1100000, maxH: 380000 },
};

const int = Math.round;

// cols: { townsfolk: [[left chars...],[right chars...]], ... }
// Fitting, from roomiest to tightest (the hand-made sheets used all of these):
// 1) rows shared by both columns, padding, 1,480k minimum per section; 2) no minimum;
// 3) less padding; 4) panel starts higher (957,835, as in 「거짓말에도 사정이 있다」);
// 5) each column spaced on its own; 6) rows overlap a little (text boxes keep inner margins).
const STEPS = [
  { top: 1100000, min: 1480000, pad: 15000, sec: 50000, indep: false },
  { top: 1100000, min: 0, pad: 15000, sec: 50000, indep: false },
  { top: 1100000, min: 0, pad: 0, sec: 20000, indep: false },
  { top: 957835, min: 0, pad: 0, sec: 20000, indep: false },
  { top: 957835, min: 0, pad: 0, sec: 20000, indep: true },
];
// mode "split": all townsfolk down the left; outsiders, minions and demons stacked on the right
// Design B geometry, from 「너의 결혼식」: left column moved left so it clears the right-hand bands
const SPLIT = { bandX: 3708033, descX: [1743793, 5555589], iconCx: [590000, 4341556] };
export function layout(cols, mode = 'default') {
  const all = TEAMS.map(t => ({ team: t, c: cols[t] || [[], []] })).filter(s => s.c[0].length || s.c[1].length);
  let stacks;
  if (mode === 'split') {
    const tf = all.filter(s => s.team === 'townsfolk').map(s => ({ ...s, c: [[...s.c[0], ...s.c[1]], []] }));
    const rest = all.filter(s => s.team !== 'townsfolk').map(s => ({ ...s, c: [[], [...s.c[0], ...s.c[1]]] }));
    stacks = [tf, rest].filter(x => x.length);
  } else stacks = [all];
  const colSum = (col, st, q = 1) => col.reduce((a, c) => a + c.h * q + st.pad, 0);
  const sharedRows = (s, st, q = 1) => Array.from({ length: Math.max(s.c[0].length, s.c[1].length) },
    (_, i) => Math.max(s.c[0][i]?.h || 0, s.c[1][i]?.h || 0) * q + st.pad);
  const content = (s, st, q = 1) => (st.indep ? Math.max(colSum(s.c[0], st, q), colSum(s.c[1], st, q))
    : sharedRows(s, st, q).reduce((a, b) => a + b, 0)) + 2 * st.sec;
  const need = (secs, st, q = 1) => secs.reduce((a, s) => a + Math.max(content(s, st, q), st.min), 0);
  const st = STEPS.find(t => stacks.every(k => need(k, t) <= G.bottom - t.top)) || STEPS[STEPS.length - 1];
  const avail = G.bottom - st.top, warnings = [], out = [], secsOut = [];
  for (const secs of stacks) {
    let q = 1;
    if (need(secs, st) > avail) {           // shrink row heights (not the text) until it fits
      const fixed = need(secs, st, 0);
      q = (avail - fixed) / (need(secs, st) - fixed);
      if (q < 0.86 && !warnings.length) warnings.push(`캐릭터가 많아 줄 간격을 ${Math.round((1 - q) * 100)}% 줄였어요. 글이 겹치지 않는지 꼭 확인해 주세요.`);
    }
    const nrOf = s => Math.max(s.c[0].length, s.c[1].length);
    const heights = secs.map(s => Math.max(content(s, st, q), st.min));
    const extra = Math.max(0, avail - heights.reduce((a, b) => a + b, 0));
    const totalRows = secs.reduce((a, s) => a + nrOf(s), 0);
    let y = st.top;
    secs.forEach((s, si) => {
      const H = heights[si] + extra * nrOf(s) / totalRows;
      s.y = Math.round(y);
      const GX = mode === 'split' ? SPLIT : G;
      const place = (c, col, mid) => out.push({
        c, col, team: s.team, gx: GX.descX[col] - c.descDx, gy: int(mid - c.h / 2),
        ix: int(GX.iconCx[col] - c.iw / 2), iy: int(mid + c.iconDy - c.ih / 2),
      });
      // each column fills the whole section with even gaps, so a column with
      // fewer characters (e.g. 6 beside 7) spreads out instead of leaving an empty slot
      for (const col of [0, 1]) {
        const list = s.c[col]; if (!list.length) continue;
        const add = (H - 2 * st.sec - colSum(list, st, q)) / list.length;
        let ry = y + st.sec;
        for (const c of list) { const h = c.h * q + st.pad + add; place(c, col, ry + h / 2); ry += h; }
      }
      y += H;
      s.h = Math.round(y) - s.y;
      const right = mode === 'split' && s.team !== 'townsfolk';
      s.bx = right ? SPLIT.bandX : 0;          // band x
      s.vline = mode !== 'split';               // centre divider inside the section
      s.hline = si > 0;                         // rule on the section's top edge
      s.lx = s.bx + 171690;                     // where that rule starts
      secsOut.push(s);
    });
    if (secs.length) secs[secs.length - 1].h = G.bottom - secs[secs.length - 1].y;
  }
  secsOut.sort((a, b) => TEAMS.indexOf(a.team) - TEAMS.indexOf(b.team));
  return { secs: secsOut, items: out, warnings, top: st.top, mode };
}

// --- XML helpers (string based, the template is fixed) ---
function shapeById(xml, id) {
  // returns [start, end] of the top-level element whose cNvPr has this id
  const m = new RegExp(`<p:cNvPr id="${id}" `).exec(xml);
  if (!m) return null;
  const tags = ['p:sp', 'p:cxnSp', 'p:pic', 'p:grpSp'];
  let best = null;
  for (const t of tags) {
    const s = xml.lastIndexOf(`<${t}>`, m.index);
    if (s >= 0 && (!best || s > best.s)) best = { s, t };
  }
  const end = xml.indexOf(`</${best.t}>`, m.index) + best.t.length + 3;
  return [best.s, end];
}
function editShape(xml, id, fn) {
  const r = shapeById(xml, id);
  if (!r) return xml;
  return xml.slice(0, r[0]) + fn(xml.slice(r[0], r[1])) + xml.slice(r[1]);
}
const setOff = (s, x, y) => s.replace(/<a:off x="-?\d+" y="-?\d+"\/>/, `<a:off x="${int(x)}" y="${int(y)}"/>`);
const setExt = (s, cx, cy) => s.replace(/<a:ext cx="\d+" cy="\d+"\/>/, `<a:ext cx="${int(cx)}" cy="${int(cy)}"/>`);
const removeShape = (xml, id) => editShape(xml, id, () => '');

// Where the signature and the top-right marks (Djinn lamp, other Fabled/Loric) go.
// marks: [{w, h, pad}] in order from the right edge; scale 1 = the Djinn lamp of the reference sheets.
export function marks(sig, sigScale = 1, list = [], markScale = 1, sigDy = 0) {
  const out = { marks: [] };
  if (sig) {
    const [w, h] = fit(sig.w, sig.h, G.sig.maxW * sigScale, G.sig.maxH * sigScale);
    out.sig = { x: int(G.sig.right - w), y: int(G.sig.cy + sigDy - h / 2), w: int(w), h: int(h) };
  }
  const L = 631369 * markScale;      // the lamp's box; icons without padding use 80% of it
  let right = 7597992;
  for (const m of list) {
    const box = L * (m.pad ? 1 : 0.8);
    const [w, h] = fit(m.w, m.h, box, box);
    const cx = right - L / 2;
    out.marks.push({ x: int(cx - w / 2), y: int(202114 - h / 2), w: int(w), h: int(h) });
    right -= L * 0.92;
  }
  return out;
}

function cropRect(img, box) {
  // srcRect in 1/1000 % from a pixel crop box {x,y,w,h} of an image {w,h}
  const l = int(box.x / img.w * 100000), t = int(box.y / img.h * 100000);
  const r = int((img.w - box.x - box.w) / img.w * 100000), b = int((img.h - box.y - box.h) / img.h * 100000);
  return `<a:srcRect l="${l}" t="${t}" r="${r}" b="${b}"/>`;
}
function fit(w, h, maxW, maxH) {
  const k = Math.min(maxW / w, maxH / h);
  return [w * k, h * k];
}

/**
 * opts: { JSZip, template, cols, icon(name)->Promise<Uint8Array>,
 *         bg: Uint8Array (png, A4 ratio), title: {data, w, h, box}, sig: {data, w, h},
 *         band: 'RRGGBB', label }
 */
export async function buildPptx(opts) {
  const { JSZip } = opts;
  const zip = await JSZip.loadAsync(opts.template);
  const path = 'ppt/slides/slide1.xml', rpath = 'ppt/slides/_rels/slide1.xml.rels';
  let xml = await zip.file(path).async('string');
  let rels = await zip.file(rpath).async('string');
  const L = layout(opts.cols, opts.layout);

  // sections: bands, lines, dividers
  for (const t of TEAMS) {
    const s = L.secs.find(x => x.team === t);
    if (!s) {
      xml = removeShape(xml, G.band[t]);
      xml = removeShape(xml, G.vline[t]);
      if (G.hline[t]) xml = removeShape(xml, G.hline[t]);
      continue;
    }
    xml = editShape(xml, G.band[t], e => setExt(setOff(e, s.bx, s.y), 343379, s.h)
      .replace(/<a:srgbClr val="[0-9A-Fa-f]{6}"\/>/, `<a:srgbClr val="${opts.band}"/>`));
    if (s.vline) xml = editShape(xml, G.vline[t], e => setExt(setOff(e, 3955248, s.y + 40000), 0, s.h - 80000)
      .replace(/<a:srgbClr val="2E080A"\/>/g, `<a:srgbClr val="${opts.vline || '2E080A'}"/>`));
    else xml = removeShape(xml, G.vline[t]);
    if (G.hline[t]) {
      if (s.hline) xml = editShape(xml, G.hline[t], e => setExt(setOff(e, s.lx, s.y), 7674211 - (s.lx - 171690), 0)
        .replace(/<a:srgbClr val="795A37"\/>/g, `<a:srgbClr val="${opts.hline || '795A37'}"/>`));
      else xml = removeShape(xml, G.hline[t]);
    }
  }
  // white panel follows the top of the first section
  xml = editShape(xml, 265, e => setExt(setOff(e, -66027, L.top), 7892717, G.bottom - L.top + 1));

  // title
  if (opts.title) {
    const T = opts.title, box = T.box || { x: 0, y: 0, w: T.w, h: T.h };
    const [w, h] = fit(box.w, box.h, G.title.maxW, G.title.maxH);
    xml = editShape(xml, G.title.id, e => setExt(setOff(e, G.title.cx - w / 2, G.title.cy + (opts.titleDy || 0) - h / 2), w, h)
      .replace(/<a:srcRect[^>]*\/>/, cropRect(T, box)));
    zip.file('ppt/media/image5.png', T.data);
  }
  // signature
  const ML = opts.marks || [];
  const M = marks(opts.sig, opts.sigScale, ML, opts.markScale, opts.sigDy || 0);
  if (opts.sig) {
    const S = opts.sig, { x, y, w, h } = M.sig;
    xml = editShape(xml, G.sig.id, e => setExt(setOff(e, x, y), w, h)
      .replace(/<a:srcRect[^>]*\/>/, '<a:srcRect/>'));
    zip.file('ppt/media/image3.png', S.data);
  } else {
    xml = removeShape(xml, G.sig.id);
  }
  if (opts.bg) zip.file('ppt/media/image1.png', opts.bg);
  // top-right marks: only those the script has (Djinn lamp from the template, other Fabled/Loric icons)
  const r0 = shapeById(xml, G.djinn), lampXml = xml.slice(r0[0], r0[1]);
  xml = removeShape(xml, G.djinn);
  let markXml = '';
  ML.forEach((m, i) => {
    let rid = 'rId6';                 // image4.png, the lamp
    if (m.data) {
      rid = `rId${280 + i}`;
      zip.file(`ppt/media/mark_${i + 1}.png`, m.data);
      rels = rels.replace('</Relationships>',
        `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/mark_${i + 1}.png"/></Relationships>`);
    }
    const P = M.marks[i];
    markXml += setExt(setOff(lampXml, P.x, P.y), P.w, P.h).replace(/r:embed="[^"]+"/, `r:embed="${rid}"`)
      .replace(/<p:cNvPr id="\d+" name="[^"]*"/, `<p:cNvPr id="${3900 + i}" name="${m.name || 'mark'}"`)
      .replace(/<a:extLst>.*?<\/a:extLst><\/p:cNvPr>/, '</p:cNvPr>');
  });
  // title backdrop: white or black, opacity in %
  if (opts.header) {
    const a = int(Math.max(0, Math.min(100, opts.header.alpha)) * 1000);
    xml = editShape(xml, 5, e => e.replace(/<a:solidFill><a:schemeClr val="bg1"><a:alpha val="\d+"\/><\/a:schemeClr><\/a:solidFill>/,
      `<a:solidFill><a:srgbClr val="${opts.header.color}"><a:alpha val="${a}"/></a:srgbClr></a:solidFill>`));
  }

  // characters
  let id = 4000, rid = 300, add = '';
  const icons = new Map();
  for (const it of L.items) {
    const c = it.c;
    let r = icons.get(c.icon);
    if (!r) {
      r = `rId${rid++}`;
      const ext = c.icon.split('.').pop();
      const media = `chr_${rid - 300}.${ext}`;
      zip.file(`ppt/media/${media}`, await opts.icon(c.icon));
      rels = rels.replace('</Relationships>',
        `<Relationship Id="${r}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${media}"/></Relationships>`);
      icons.set(c.icon, r);
    }
    const pic = setOff(c.pic, it.ix, it.iy).replace(/r:embed="[^"]+"/, `r:embed="${r}"`)
      .replace(/<p:cNvPr id="\d+"/g, () => `<p:cNvPr id="${id++}"`);
    const grp = setOff(c.xml, it.gx, it.gy).replace(/<p:cNvPr id="\d+"/g, () => `<p:cNvPr id="${id++}"`);
    add += pic + grp;
  }
  xml = xml.replace('</p:spTree>', markXml + add + '</p:spTree>');
  if (/="-?\d+\.\d+"/.test(xml)) throw new Error('internal: non-integer coordinate');
  zip.file(path, xml);
  zip.file(rpath, rels);

  // speaker note: counts per type
  const np = 'ppt/notesSlides/notesSlide1.xml';
  if (zip.file(np)) {
    const counts = TEAMS.map(t => (opts.cols[t]?.[0].length || 0) + (opts.cols[t]?.[1].length || 0)).join('/');
    let n = await zip.file(np).async('string');
    n = n.replace(/<a:t>\d+\/\d+\/\d+\/\d+<\/a:t>/, `<a:t>${counts}</a:t>`);
    zip.file(np, n);
  }
  const out = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
  return { data: out, warnings: L.warnings };
}
