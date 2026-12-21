import sys,re,os,shutil,subprocess
from lxml import etree
T,OUT=sys.argv[1:3]
ns={'p':'http://schemas.openxmlformats.org/presentationml/2006/main','a':'http://schemas.openxmlformats.org/drawingml/2006/main'}
sp=f'{T}/ppt/slides/slide1.xml'
t=etree.parse(sp); tree=t.find('.//p:cSld/p:spTree',ns)
for el in list(tree):
    nv=el.find('.//p:cNvPr',ns)
    if nv is not None and int(nv.get('id'))>=4000: tree.remove(el)
t.write(sp,xml_declaration=True,encoding='UTF-8',standalone=True)
rp=f'{T}/ppt/slides/_rels/slide1.xml.rels'
r=open(rp,encoding='utf8').read()
r=re.sub(r'<Relationship Id="rId3\d\d"[^>]*/>','',r); open(rp,'w',encoding='utf8').write(r)
for f in os.listdir(f'{T}/ppt/media'):
    if f.startswith('njs_chr'): os.remove(f'{T}/ppt/media/{f}')
