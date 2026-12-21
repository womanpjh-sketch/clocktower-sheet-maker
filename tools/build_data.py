"""Extract character data from 캐릭터 정리.pptx and a clean template from the latest sheet.
usage: build_data.py SRC_DIR TPL_DIR SIG_DIR OUT_DIR
"""
import sys, os, re, json, copy, shutil
from lxml import etree

SRC, TPL, SIG, OUT = sys.argv[1:5]
P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
ns = {'p': P, 'a': A, 'r': R}
TEAMS = {1: 'townsfolk', 2: 'townsfolk', 3: 'townsfolk', 4: 'outsider', 5: 'minion', 6: 'demon'}
os.makedirs(f'{OUT}/icons', exist_ok=True)


def xfrm(el):
    """slide-space bbox (x,y,cx,cy) and child frame of a top-level shape"""
    tag = etree.QName(el).localname
    if tag == 'grpSp':
        x = el.find('p:grpSpPr/a:xfrm', ns)
    elif tag == 'pic':
        x = el.find('p:spPr/a:xfrm', ns)
    else:
        x = el.find('p:spPr/a:xfrm', ns)
    off, ext = x.find('a:off', ns), x.find('a:ext', ns)
    return x, int(off.get('x')), int(off.get('y')), int(ext.get('cx')), int(ext.get('cy'))


def texts(el):
    out = []
    for sp in el.iter(f'{{{P}}}sp'):
        t = ''.join(sp.find('.//p:txBody', ns).itertext()) if sp.find('.//p:txBody', ns) is not None else ''
        t = t.strip()
        if t:
            out.append((sp, t))
    return out


def wrap(elems):
    """wrap top-level shapes into a new grpSp whose child frame = slide frame"""
    boxes = [xfrm(e)[1:] for e in elems]
    x0 = min(b[0] for b in boxes); y0 = min(b[1] for b in boxes)
    x1 = max(b[0] + b[2] for b in boxes); y1 = max(b[1] + b[3] for b in boxes)
    g = etree.fromstring(
        f'<p:grpSp xmlns:p="{P}" xmlns:a="{A}"><p:nvGrpSpPr><p:cNvPr id="1" name="그룹"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        f'<p:grpSpPr><a:xfrm><a:off x="{x0}" y="{y0}"/><a:ext cx="{x1-x0}" cy="{y1-y0}"/>'
        f'<a:chOff x="{x0}" y="{y0}"/><a:chExt cx="{x1-x0}" cy="{y1-y0}"/></a:xfrm></p:grpSpPr></p:grpSp>')
    for e in elems:
        g.append(copy.deepcopy(e))
    return g


def norm_key(s):
    return re.sub(r'[^a-z0-9]', '', s.lower())


chars = []
for n in range(1, 7):
    sx = etree.parse(f'{SRC}/ppt/slides/slide{n}.xml')
    rels = etree.parse(f'{SRC}/ppt/slides/_rels/slide{n}.xml.rels')
    rmap = {r.get('Id'): r.get('Target') for r in rels.getroot()}
    tree = sx.find('.//p:cSld/p:spTree', ns)
    tops = [e for e in tree if etree.QName(e).localname in ('sp', 'grpSp', 'pic')]
    pics = [e for e in tops if etree.QName(e).localname == 'pic']
    groups = [e for e in tops if etree.QName(e).localname == 'grpSp']
    loose = [e for e in tops if etree.QName(e).localname == 'sp']
    used = set()
    units = []
    for g in groups:
        t = texts(g)
        if len(t) >= 3:
            units.append(g)
            continue
        # irregular: name group/sp + separate desc sp (정치인, 퍼즐마스터) or name sp + group(en+desc) (군인)
        _, gx, gy, gcx, gcy = xfrm(g)
        best = None
        for s in loose:
            if id(s) in used:
                continue
            _, sx_, sy_, scx, scy = xfrm(s)
            if abs(sy_ - gy) < 200000 and abs(sx_ - gx) < 4000000 and s is not None:
                d = abs(sy_ - gy) + abs(sx_ - gx) / 10
                if best is None or d < best[0]:
                    best = (d, s)
        if best is None:
            print('UNMATCHED group', t, file=sys.stderr)
            continue
        used.add(id(best[1]))
        order = sorted([g, best[1]], key=lambda e: (xfrm(e)[1], xfrm(e)[2]))
        units.append(wrap(order))
    for u in units:
        t = [x[1] for x in texts(u)]
        if len(t) < 3:
            print('SKIP', t, file=sys.stderr); continue
        ko, en, desc = t[0], t[1], ''.join(t[2:])
        x, gx, gy, gcx, gcy = xfrm(u)
        cho, che = x.find('a:chOff', ns), x.find('a:chExt', ns)
        chx, chy = int(cho.get('x')), int(cho.get('y'))
        chcx, chcy = int(che.get('cx')), int(che.get('cy'))
        sxr = gcx / chcx if chcx else 1
        # desc box = sp holding the desc text (last text sp)
        dsp = texts(u)[-1][0]
        doff = dsp.find('p:spPr/a:xfrm/a:off', ns)
        desc_dx = round((int(doff.get('x')) - chx) * sxr)
        # icon: nearest pic whose centre is left of the group, by vertical distance
        gcyc = gy + gcy / 2
        cand = []
        for p in pics:
            _, px, py, pcx, pcy = xfrm(p)
            if px + pcx / 2 < gx and gx - (px + pcx / 2) < 1200000:
                cand.append((abs(py + pcy / 2 - gcyc), p))
        cand.sort(key=lambda c: c[0])
        if not cand:
            print('NO ICON', ko, file=sys.stderr); continue
        pic = cand[0][1]
        pics.remove(pic)
        _, px, py, pcx, pcy = xfrm(pic)
        blip = pic.find('.//a:blip', ns)
        target = rmap[blip.get(f'{{{R}}}embed')]
        key = norm_key(en)
        ext = os.path.splitext(target)[1].lower()
        icon = f'{key or ko}{ext}'
        shutil.copy(os.path.normpath(f'{SRC}/ppt/slides/{target}'), f'{OUT}/icons/{icon}')
        pic = copy.deepcopy(pic)
        # strip creationId extLst etc from cNvPr to avoid duplicate ids
        for e in list(u.iter(f'{{{P}}}cNvPr')) + list(pic.iter(f'{{{P}}}cNvPr')):
            for c in list(e):
                e.remove(c)
        gxml = etree.tostring(u, encoding='unicode')
        gxml = re.sub(r'\s+xmlns:\w+="[^"]+"', '', gxml)
        pxml = etree.tostring(pic, encoding='unicode')
        pxml = re.sub(r'\s+xmlns:(p|a|r)="[^"]+"', '', pxml)
        chars.append(dict(team=TEAMS[n], slide=n, ko=ko, en=en, key=key, desc=desc,
                          w=gcx, h=gcy, descDx=desc_dx, icon=icon, iw=pcx, ih=pcy,
                          iconDy=round(py + pcy / 2 - gcyc), xml=gxml, pic=pxml))

# duplicates check
seen = {}
for c in chars:
    if c['key'] in seen:
        print('DUP', c['ko'], c['en'], file=sys.stderr)
    seen[c['key']] = 1
json.dump(chars, open(f'{OUT}/chars.json', 'w'), ensure_ascii=False, indent=0)
print(len(chars), {t: sum(1 for c in chars if c['team'] == t) for t in set(TEAMS.values())})
