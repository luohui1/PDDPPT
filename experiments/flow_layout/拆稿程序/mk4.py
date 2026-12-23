"""新的两套皮：医护青（康呼安心）、工业蓝（冠维科技，零件加全）。第1页封面，第2页零件"""
import sys,os,io,re,copy; HERE=os.path.dirname(os.path.abspath(__file__)); TOOL=os.path.dirname(HERE); WORK=HERE+'/工作/'; os.makedirs(WORK,exist_ok=True); sys.path[:0]=[HERE,TOOL]
from parts import Presentation,parse_xml,RT,Image,A,P,R,NS
from skins import shift
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from lxml import etree
OUT=TOOL+'/皮/'; TAGS=(P+'sp',P+'pic',P+'grpSp',P+'cxnSp',P+'graphicFrame'); g=io.BytesIO(); Image.new('RGB',(64,40),'#777777').save(g,'PNG')
def find(s,i): return next(e for e in s._element.iter(*TAGS) if e[0].find(P+'cNvPr').get('id')==str(i))
def xf(e): return e.find(P+'grpSpPr').find(A+'xfrm') if e.tag==P+'grpSp' else e.find(P+'xfrm') if e.tag==P+'graphicFrame' else e.find(P+'spPr').find(A+'xfrm')
def absbox(e):   # 组里的零件换算成页面坐标
    o,x=xf(e).find(A+'off'),xf(e).find(A+'ext'); a,b,w,h=int(o.get('x')),int(o.get('y')),int(x.get('cx')),int(x.get('cy')); q=e.getparent()
    while q is not None and q.tag==P+'grpSp':
        t=q.find(P+'grpSpPr').find(A+'xfrm')
        if t is not None:
            O,E,CO,CE=(t.find(A+k) for k in('off','ext','chOff','chExt')); fx=int(E.get('cx'))/max(1,int(CE.get('cx'))); fy=int(E.get('cy'))/max(1,int(CE.get('cy'))); a=int(O.get('x'))+(a-int(CO.get('x')))*fx; b=int(O.get('y'))+(b-int(CO.get('y')))*fy; w*=fx; h*=fy
        q=q.getparent()
    return [int(round(v)) for v in(a,b,w,h)]
def bring(e,src,dst):
    bx=absbox(e); e=copy.deepcopy(e); o,x=xf(e).find(A+'off'),xf(e).find(A+'ext'); o.set('x',str(bx[0])); o.set('y',str(bx[1])); x.set('cx',str(bx[2])); x.set('cy',str(bx[3]))
    for b in e.iter(A+'blip'):
        if b.get(R+'embed'): b.set(R+'embed',dst.part.get_or_add_image_part(io.BytesIO(src.part.related_part(b.get(R+'embed')).blob))[1])
        [b.remove(z) for z in b.findall(A+'extLst')]
    for q in list(e.iter(P+'custDataLst')): q.getparent().remove(q)
    for q in list(e.iter(P+'nvPr')): [q.remove(z) for z in list(q)]
    for h in list(e.iter(A+'hlinkClick',A+'hlinkHover')): h.getparent().remove(h)
    return e
def group(es):   # 几个零件并成一个组，坐标不变
    bs=[[int(xf(e).find(A+'off').get(k)) for k in'xy']+[int(xf(e).find(A+'ext').get(k)) for k in('cx','cy')] for e in es]; x,y=min(b[0] for b in bs),min(b[1] for b in bs); w,h=max(b[0]+b[2] for b in bs)-x,max(b[1]+b[3] for b in bs)-y
    G=parse_xml(f'<p:grpSp xmlns:p="{P[1:-1]}" xmlns:a="{NS}"><p:nvGrpSpPr><p:cNvPr id="1" name="组"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/><a:chOff x="{x}" y="{y}"/><a:chExt cx="{w}" cy="{h}"/></a:xfrm></p:grpSpPr></p:grpSp>'); [G.append(e) for e in es]; return G
def theme(src):   # 主题色写死，换到别的底稿里颜色不变
    m=src.slide_layout.slide_master; th=[r.target_part for r in m.part.rels.values() if 'theme' in r.reltype][0]; t=etree.fromstring(th.blob); cs=t.find('.//'+A+'clrScheme'); d={c.tag[len(A):]:(c[0].get('val') if c[0].tag==A+'srgbClr' else c[0].get('lastClr')) for c in cs}; mp=m._element.find(P+'clrMap'); return {k:d.get(mp.get(k,k),d.get(k)) for k in('bg1','tx1','bg2','tx2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink')}|{k:d[k] for k in('dk1','lt1','dk2','lt2')}
def bake(e,T,hue=None):
    for c in list(e.iter(A+'schemeClr')):
        v=T.get(c.get('val'))
        if v: n=c.makeelement(A+'srgbClr',{'val':v}); [n.append(z) for z in list(c)]; c.getparent().replace(c,n)
    if hue: [c.set('val',shift(c.get('val'),*hue)) for c in e.iter(A+'srgbClr')]
    for q in list(e.iter(P+'style')):
        for z in list(q):
            pass
    return e
def build(name,host,cover,body,keep,roles,extra=(),blank=()):
    pr=Presentation(host); S=list(pr.slides); c,s=S[cover-1],S[body-1]; T=theme(s); got=[]
    for r,(n,i) in roles.items(): es=[bake(bring(find(S[n-1],k),S[n-1],s),T) for k in(i if isinstance(i,list) else [i])]; got.append((r,group(es) if isinstance(i,list) else es[0]))
    for path,hue,rs in extra:
        q=Presentation(path); Q=list(q.slides); tt=theme(Q[0])
        for r,(n,i) in rs.items():
            sl=Q[n-1]; e=next(z for z in sl.shapes._spTree if z.tag in TAGS and z[0].find(P+'cNvPr').get('name')=='零件:'+i) if isinstance(i,str) else find(sl,i); got.append((r,bake(bring(e,sl,s),tt,hue)))
    ct=c.shapes._spTree; el=[(k,find(c,i)) for k,i in keep.items()]; top=set()
    for k,e in el:
        e[0].find(P+'cNvPr').set('name','封面:'+k); z=e
        while z.getparent() is not ct: z=z.getparent()
        if z is not e: b=absbox(e); z.addprevious(e); o,x=xf(e).find(A+'off'),xf(e).find(A+'ext'); o.set('x',str(b[0])); o.set('y',str(b[1])); x.set('cx',str(b[2])); x.set('cy',str(b[3]))
    ok=[e for _,e in el]; [ct.remove(e) for e in list(ct)[2:] if e not in ok]
    t=s.shapes._spTree; [t.remove(e) for e in list(t)[2:]]; bg=s._element.find(P+'cSld').find(P+'bg'); bg is not None and s._element.find(P+'cSld').remove(bg)
    for i,(r,e) in enumerate(got):
        t.append(e); q=e[0].find(P+'cNvPr'); [z.set('id',str(100+i*400+k)) for k,z in enumerate(e.iter(P+'cNvPr'))]; q.set('name','零件:'+r)
        if r in blank:
            for b in list(e.iter(A+'blip'))[1 if r=='电脑' else 0:]: g.seek(0); b.set(R+'embed',s.part.get_or_add_image_part(g)[1]); [b.remove(z) for z in list(b)]
        for z in e.iter(P+'cNvPr'): z.attrib.pop('descr',None); z.attrib.pop('title',None); [z.remove(k) for k in list(z)]
        for x in e.iter(A+'t'):
            if x.text and x.text.strip(): x.text='字'
    for z in ct.iter(P+'cNvPr'): z.attrib.pop('descr',None); z.attrib.pop('title',None)
    for x in ct.iter(A+'t'):
        if x.text and x.text.strip(): x.text='字'
    ids=pr.slides._sldIdLst; order=[None,None]
    for e,q in zip(list(ids),S):
        if q is c: order[0]=e
        elif q is s: order[1]=e
        else: ids.remove(e); pr.part.drop_rel(e.get(R+'id'))
    [ids.remove(e) for e in order]; [ids.append(e) for e in order]
    for q in(c,s):
        for e in q._element.findall(P+'timing')+q._element.findall(P+'transition')+[z for z in q._element if z.tag.endswith('AlternateContent')]: q._element.remove(e)
        used=set(re.findall(r'"(rId\d+)"',etree.tostring(q._element,encoding='unicode')))
        for r,v in list(q.part.rels.items()):
            if r not in used and 'slideLayout' not in v.reltype: q.part.drop_rel(r)
    for z in list(pr.part._element.iter('{http://schemas.microsoft.com/office/powerpoint/2010/main}sectionLst')): w=z.getparent(); w.getparent().remove(w)
    keepL={c.slide_layout.part,s.slide_layout.part}; ms=pr.part._element.find(P+'sldMasterIdLst')
    for m in list(pr.slide_masters):
        if not any(l.part in keepL for l in m.slide_layouts):
            for e in list(ms):
                if pr.part.related_part(e.get(R+'id')) is m.part: ms.remove(e); pr.part.drop_rel(e.get(R+'id'))
            continue
        L=m._element.find(P+'sldLayoutIdLst')
        for e in list(L):
            if m.part.related_part(e.get(R+'id')) not in keepL: m.part.drop_rel(e.get(R+'id')); L.remove(e)
    for l in keepL:
        for e in list(l._element.iter(P+'sp')):
            if e.find('.//'+P+'ph') is not None or any('‹#›' in (x.text or '') for x in e.iter(A+'t')): e.getparent().remove(e)
    k=pr.core_properties; k.author=k.last_modified_by=k.title=k.comments=k.keywords=k.subject=k.category=''; f=OUT+name+'.pptx'; pr.save(f); print(name,len(got),__import__('os').path.getsize(f)//1024,'KB')
def fonts(f,src):   # 用 PowerPoint 自己嵌过的字体数据
    b=Presentation(f); e=b.part._element; o=e.find(P+'embeddedFontLst'); o is not None and e.remove(o); L=e.makeelement(P+'embeddedFontLst',{}); k=0
    for path,names in src:
        a=Presentation(path)
        for z in a.part._element.iter(P+'embeddedFont'):
            if z.find(P+'font').get('typeface') not in names: continue
            z=copy.deepcopy(z)
            for c in z:
                if c.get(R+'id'): k+=1; q=Part(PackURI(f'/ppt/fonts/font{k}.fntdata'),'application/x-fontdata',b.part.package,a.part.related_part(c.get(R+'id')).blob); c.set(R+'id',b.part.relate_to(q,'http://schemas.openxmlformats.org/officeDocument/2006/relationships/font'))
            L.append(z)
    e.find(P+'notesSz').addnext(L); e.set('embedTrueTypeFonts','1'); e.attrib.pop('saveSubsetFonts',None); b.save(f); print('字体',k)
