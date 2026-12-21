// Reads a script (official JSON or PDF text) and finds its characters in the database.
import { TEAMS } from './engine.js?v=202612211701';

export const normKo = s => s.replace(/[\s·・.,:;'"’‘“”()\[\]\-_/]/g, '');
export const normEn = s => s.toLowerCase().replace(/[^a-z0-9]/g, '');

function lev(a, b) {
  if (Math.abs(a.length - b.length) > 1) return 9;
  const d = Array.from({ length: a.length + 1 }, (_, i) => [i]);
  for (let j = 1; j <= b.length; j++) d[0][j] = j;
  for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++)
    d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
  return d[a.length][b.length];
}

export function makeIndex(chars) {
  const m = new Map();
  for (const c of chars) {
    for (const k of [normKo(c.ko), normEn(c.en), c.key, ...(c.alias || []).map(normKo)]) {
      if (k && !m.has(k)) m.set(k, c);
    }
  }
  return m;
}

// Official script tool JSON: [ {id:"_meta", name, author}, "washerwoman", {id:"chef"}, ... ]
export function fromJson(text, index, markIndex = new Map()) {
  let data = JSON.parse(text);
  if (!Array.isArray(data)) data = data.characters || data.roles || [];
  const found = [], missing = [];
  let meta = {}; const marks = new Set();
  for (const e of data) {
    const o = typeof e === 'string' ? { id: e } : e || {};
    if (o.id === '_meta') { meta = o; continue; }
    if (o.jinxes) marks.add('djinn');
    const mk = markIndex.get(normEn(String(o.id || ''))) || markIndex.get(normEn(String(o.name || '')));
    if (mk) { marks.add(mk); continue; }
    const keys = [o.id, o.name].filter(Boolean).flatMap(v => [normEn(String(v)), normKo(String(v))]);
    // some exports prefix ids, e.g. "tb_washerwoman"
    const c = keys.map(k => index.get(k) || index.get(k.replace(/^[a-z]{2,3}(?=[a-z]{3,})/, ''))).find(Boolean);
    if (c) { if (!found.some(f => f.c === c)) found.push({ c, col: null, order: found.length }); }
    else if (o.id || o.name) missing.push(String(o.name || o.id));
  }
  return { meta: { name: meta.name || '', author: meta.author || '' }, found, missing, marks: [...marks] };
}

/**
 * pages: [{ width, items: [{str, x, y, h}] }] in PDF units (y grows upward).
 * A character name sits alone on its line; the first time a name shows is the
 * character list, later pages (night order) repeat it.
 */
export function fromPdf(pages, index, markIndex = new Map()) {
  const found = [], seen = new Set();
  let title = '', author = ''; const marks = new Set();
  pages.forEach((pg, pi) => {
    const items = pg.items.filter(i => i.str.trim());
    // lines: same baseline, horizontally close
    items.sort((a, b) => b.y - a.y || a.x - b.x);
    const lines = [];
    for (const it of items) {
      const ln = lines.find(l => Math.abs(l.y - it.y) < Math.max(2, it.h * 0.3) && it.x - l.x1 < Math.max(it.h, 4) * 1.2 && it.x >= l.x0 - 1);
      if (ln) { ln.str += (it.x - ln.x1 > it.h * 0.15 ? ' ' : '') + it.str; ln.x1 = it.x + it.w; }
      else lines.push({ str: it.str, x0: it.x, x1: it.x + it.w, y: it.y, h: it.h });
    }
    if (pi === 0 && lines.length) {
      const by = lines.find(l => /\s(by|지은이)\s/i.test(l.str));
      title = (by || lines.slice().sort((a, b) => b.h - a.h)[0]).str.trim();
    }
    for (const ln of lines) {
      const cands = [normKo(ln.str), normEn(ln.str)];
      if (cands[0] === '진' || cands[0] === '지니') marks.add('djinn');   // Korean jinx box header
      const mk = markIndex.get(cands[1]) || markIndex.get(cands[0]);    // Fabled / Loric named on the script
      if (mk) marks.add(mk);
      let c = cands.map(k => k && index.get(k)).find(Boolean);
      let fuzzy = false;
      if (!c && /^[가-힣]{4,9}$/.test(cands[0])) {   // official names that differ by one letter
        c = [...new Set(index.values())].find(x => lev(normKo(x.ko), cands[0]) === 1);
        fuzzy = !!c;
      }
      if (!c || seen.has(c)) continue;
      seen.add(c);
      found.push({ c, page: pi, x: ln.x0, y: ln.y, w: pg.width, fuzzy: fuzzy ? ln.str.trim() : '' });
    }
  });
  // column per team: split the x positions at the biggest gap (two columns)
  for (const t of TEAMS) {
    const f = found.filter(e => e.c.team === t);
    const xs = [...new Set(f.map(e => Math.round(e.x / e.w * 100)))].sort((a, b) => a - b);
    let cut = 50, gap = 0;
    for (let i = 1; i < xs.length; i++) if (xs[i] - xs[i - 1] > gap) { gap = xs[i] - xs[i - 1]; cut = (xs[i] + xs[i - 1]) / 2; }
    if (gap < 15) cut = 50;
    f.forEach(e => { e.col = e.x / e.w * 100 > cut ? 1 : 0; });
  }
  found.sort((a, b) => a.col - b.col || a.page - b.page || b.y - a.y);
  // "제목 by 작가" / "제목 지은이 작가"; drop glyphs the PDF font could not map
  title = title.replace(/[\u0000-\u001f\ufffd]/g, '').replace(/^[\s.·]+|[\s.·]+$/g, '');
  const m = title.match(/^(.*?)\s*(?:\bby|지은이)\s+(.+)$/i);
  return {
    meta: m ? { name: m[1].trim(), author: m[2].trim() } : { name: title, author },
    found: found.map((e, i) => ({ c: e.c, col: e.col, order: i, fuzzy: e.fuzzy })), missing: [], marks: [...marks],
  };
}

// Split chosen characters into the two sheet columns per team.
export function toCols(list) {
  const cols = {};
  for (const t of TEAMS) {
    const f = list.filter(e => e.c.team === t);
    let L = f.filter(e => e.col === 0), R = f.filter(e => e.col === 1);
    const rest = f.filter(e => e.col !== 0 && e.col !== 1);
    for (const e of rest) (L.length <= R.length ? L : R).push(e);
    cols[t] = [L.map(e => e.c), R.map(e => e.c)];
  }
  return cols;
}

// Balanced default split for lists without column info: first half left.
export function autoCols(list) {
  for (const t of TEAMS) {
    const f = list.filter(e => e.c.team === t);
    const half = Math.ceil(f.length / 2);
    f.forEach((e, i) => { e.col = i < half ? 0 : 1; });
  }
  return list;
}
