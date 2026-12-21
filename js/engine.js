// Sheet engine: lays out the chosen characters and writes the PPTX from the template.
// Works in the browser and in Node (pass JSZip in).

export const TEAMS = ['townsfolk', 'outsider', 'minion', 'demon'];
export const TEAM_KO = { townsfolk: '마을주민', outsider: '외지인', minion: '하수인', demon: '악마' };

// Template geometry (EMU), from the reference sheets.
const G = {
  top: 1100000, bottom: 10293192,          // white panel
  descX: [1922379, 5536339],               // 설명 box x, left/right column
  iconCx: [708346, 4322306],               // icon centre x
  rowPad: 15000, secPad: 50000, secMin: 1480000,
  band: { townsfolk: 16, outsider: 199, minion: 215, demon: 219 },   // band rect ids
  hline: { outsider: 47, minion: 220, demon: 222 },                  // line at top of section
  vline: { townsfolk: 56, outsider: 304, minion: 258, demon: 259 },  // centre divider
  title: { id: 9, cx: 3779837, cy: 550000, maxW: 5000000, maxH: 860556 },
  sig: { id: 20, right: 7470000, cy: 790000, maxW: 1100000, maxH: 380000 },
};

const int = Math.round;

// cols: { townsfolk: [[left chars...],[right chars...]], ... }
export function layout(cols) {
  const secs = [];
  for (const t of TEAMS) {
    const [L, R] = cols[t] || [[], []];
    const n = Math.max(L.length, R.length);
    if (!n) continue;
    const rows = [];
    for (let i = 0; i < n; i++) {
      const h = Math.max(L[i]?.h || 0, R[i]?.h || 0) + G.rowPad;
      rows.push({ h, l: L[i], r: R[i] });
    }
    const content = rows.reduce((s, r) => s + r.h, 0) + 2 * G.secPad;
    secs.push({ team: t, rows, content });
  }
  const avail = G.bottom - G.top;
  const warnings = [];
  let min = G.secMin;
  let total = secs.reduce((s, x) => s + Math.max(x.content, min), 0);
  if (total > avail) {           // too tall: drop the minimum section height
    min = 0;
    total = secs.reduce((s, x) => s + x.content, 0);
  }
  if (total > avail) warnings.push(`캐릭터가 많아 시트 아래로 약 ${((total - avail) / 360000).toFixed(1)}cm 넘칩니다. 캐릭터 수를 줄여 주세요.`);
  const nrows = secs.reduce((s, x) => s + x.rows.length, 0);
  const extra = Math.max(0, avail - total);
  // each section: floor it at min by spreading over its rows, then spread the extra evenly over all rows
  for (const s of secs) {
    const floor = Math.max(0, min - s.content) / s.rows.length;
    for (const r of s.rows) r.h += floor + extra / nrows;
  }
  let y = G.top;
  const out = [];
  for (const s of secs) {
    s.y = int(y);
    let ry = y + G.secPad;
    for (const r of s.rows) {
      const mid = ry + r.h / 2;
      [r.l, r.r].forEach((c, col) => {
        if (!c) return;
        const gy = int(mid - c.h / 2);
        out.push({
          c, col, team: s.team,
          gx: G.descX[col] - c.descDx, gy,
          ix: int(G.iconCx[col] - c.iw / 2), iy: int(mid + c.iconDy - c.ih / 2),
        });
      });
      ry += r.h;
    }
    y = ry + G.secPad;
    s.h = int(y) - s.y;
  }
  // last section ends exactly at the bottom
  if (secs.length && !warnings.length) secs[secs.length - 1].h = G.bottom - secs[secs.length - 1].y;
  return { secs, items: out, warnings };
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
  const L = layout(opts.cols);

  // sections: bands, lines, dividers
  for (const t of TEAMS) {
    const s = L.secs.find(x => x.team === t);
    if (!s) {
      xml = removeShape(xml, G.band[t]);
      xml = removeShape(xml, G.vline[t]);
      if (G.hline[t]) xml = removeShape(xml, G.hline[t]);
      continue;
    }
    xml = editShape(xml, G.band[t], e => setExt(setOff(e, 0, s.y), 343379, s.h)
      .replace(/<a:srgbClr val="[0-9A-Fa-f]{6}"\/>/, `<a:srgbClr val="${opts.band}"/>`));
    xml = editShape(xml, G.vline[t], e => setExt(setOff(e, 3955248, s.y + 40000), 0, s.h - 80000));
    if (G.hline[t]) xml = editShape(xml, G.hline[t], e => setOff(e, 171690, s.y));
  }
  // the first visible section must not draw a line on its top edge
  const first = L.secs[0];
  if (first && G.hline[first.team]) xml = removeShape(xml, G.hline[first.team]);

  // title
  if (opts.title) {
    const T = opts.title, box = T.box || { x: 0, y: 0, w: T.w, h: T.h };
    const [w, h] = fit(box.w, box.h, G.title.maxW, G.title.maxH);
    xml = editShape(xml, G.title.id, e => setExt(setOff(e, G.title.cx - w / 2, G.title.cy - h / 2), w, h)
      .replace(/<a:srcRect[^>]*\/>/, cropRect(T, box)));
    zip.file('ppt/media/image5.png', T.data);
  }
  // signature
  if (opts.sig) {
    const S = opts.sig;
    const [w, h] = fit(S.w, S.h, G.sig.maxW, G.sig.maxH);
    xml = editShape(xml, G.sig.id, e => setExt(setOff(e, G.sig.right - w, G.sig.cy - h / 2), w, h)
      .replace(/<a:srcRect[^>]*\/>/, '<a:srcRect/>'));
    zip.file('ppt/media/image3.png', S.data);
  } else {
    xml = removeShape(xml, G.sig.id);
  }
  if (opts.bg) zip.file('ppt/media/image1.png', opts.bg);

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
  xml = xml.replace('</p:spTree>', add + '</p:spTree>');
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
