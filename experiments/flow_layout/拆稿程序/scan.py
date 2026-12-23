"""只读：自动认零件。每份稿：背景覆盖率、标题栏、卡片框、标签、数字底座各有几种；每页构图属于哪类"""
import sys,re,hashlib,collections,json,os
from pptx import Presentation
A='{http://schemas.openxmlformats.org/drawingml/2006/main}'; P='{http://schemas.openxmlformats.org/presentationml/2006/main}'; R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
T=(P+'sp',P+'pic',P+'grpSp',P+'cxnSp',P+'graphicFrame')
def xf(e): return e.find(P+'grpSpPr').find(A+'xfrm') if e.tag==P+'grpSp' else e.find(P+'xfrm') if e.tag==P+'graphicFrame' else (e.find(P+'spPr').find(A+'xfrm') if e.find(P+'spPr') is not None else None)
def walk(t,m=(1,0,1,0)):
    for e in t:
        if e.tag not in T: continue
        x=xf(e)
        if x is None or x.find(A+'off') is None: continue
        o,z=x.find(A+'off'),x.find(A+'ext'); a,b,w,h=int(o.get('x'))*m[0]+m[1],int(o.get('y'))*m[2]+m[3],int(z.get('cx'))*m[0],int(z.get('cy'))*m[2]
        if e.tag==P+'grpSp':
            c,d=x.find(A+'chOff'),x.find(A+'chExt')
            if c is None or not int(d.get('cx')) or not int(d.get('cy')): continue
            fx,fy=int(z.get('cx'))/int(d.get('cx')),int(z.get('cy'))/int(d.get('cy')); yield from walk(e,(m[0]*fx,a-int(c.get('x'))*m[0]*fx,m[2]*fy,b-int(c.get('y'))*m[2]*fy)); continue
        yield e,a,b,w,h
def look(e,part):   # 长相：形状+填充+描边，不含字和大小
    s=e.find(P+'spPr'); g=s.find(A+'prstGeom') if s is not None else None; geo=g.get('prst') if g is not None else 'cust%d'%len(list(s.iter(A+'pt'))) if s is not None else ''
    if e.tag==P+'pic':
        b=next(e.iter(A+'blip'),None); i=b.get(R+'embed') if b is not None else None
        try: return 'pic:'+hashlib.md5(part.related_part(i).blob).hexdigest()[:8]
        except Exception: return None
    if s is None: return None
    f=next((c for c in s if c.tag in(A+'solidFill',A+'gradFill',A+'blipFill')),None); l=s.find(A+'ln'); L=l is not None and l.find(A+'noFill') is None and len(l)>0
    if f is None and not L: return None
    col=lambda q:'/'.join(c.get('val','') for c in q.iter(A+'srgbClr',A+'schemeClr')) if q is not None else ''
    return f'{geo}|{col(f)}|{col(l) if L else ""}'
def run(f):
    try: pr=Presentation(f)
    except Exception as e: return dict(f=os.path.basename(f),err=str(e)[:60])
    W,H=pr.slide_width,pr.slide_height; S=list(pr.slides); bg=collections.Counter(); ti=collections.Counter(); K={k:collections.defaultdict(set) for k in('卡片','标签','数字底')}; comp=collections.Counter(); per=[]
    for si,s in enumerate(S):
        E=list(walk(s.shapes._spTree)); b=[look(e,s.part) for e,x,y,w,h in E[:4] if w>W*.95 and h>H*.95 and e.tag!=P+'graphicFrame']; bg[(s.slide_layout.name,tuple(z for z in b if z))]+=1
        tx=[(e,x,y,w,h,''.join(t.text or '' for t in e.iter(A+'t')).strip(),max([int(r.get('sz')) for r in e.iter(A+'rPr') if r.get('sz')] or [0])) for e,x,y,w,h in E]
        top=[q for q in tx if q[5] and q[2]+q[4]/2<H*.2 and q[6]>=2000]
        if top: q=max(top,key=lambda q:q[6]); ti[(round(q[1]/W*12),round(q[2]/H*12))]+=1
        nt=[q for q in tx if re.match(r'^[\d.,]+\s*[%％万亿+个家项年人次倍]*$',q[5]) and q[6]>=1800]; used=set()
        for e,x,y,w,h in E:
            if w<=0 or h<=0 or w>W*.9: continue
            v=look(e,s.part)
            if not v: continue
            inside=[q for q in tx if q[5] and q[1]>x-w*.05 and q[2]>y-h*.05 and q[1]+q[3]<x+w*1.05 and q[2]+q[4]<y+h*1.05]
            if .1*W<w<.85*W and .15*H<h<.8*H and sum(len(q[5]) for q in inside)>=12: K['卡片'][v].add(si); used.add(v)
            elif .06*W<w<.45*W and .025*H<h<.12*H and inside and 2<=len(inside[0][5])<=12: K['标签'][v].add(si)
            if any(abs(x+w/2-q[1]-q[3]/2)<W*.06 and abs(y+h/2-q[2]-q[4]/2)<H*.1 for q in nt) and w<W*.35 and h<H*.4: K['数字底'][v].add(si)
        per.append(len(used))
        # 构图：中间有大主体、四周围着字 / 整页大图 / 并排卡片 / 左右分栏
        big=[(x,y,w,h) for e,x,y,w,h in E if (e.tag in(P+'pic',P+'graphicFrame')) and w*h>W*H*.12 and w<W*.95]; cen=[q for q in big if abs(q[0]+q[2]/2-W/2)<W*.1 and abs(q[1]+q[3]/2-H*.55)<H*.15 and q[2]<W*.7]
        ts=[q for q in tx if len(q[5])>=10]; L=[q for q in ts if q[1]+q[3]/2<W*.38]; Rr=[q for q in ts if q[1]+q[3]/2>W*.62]
        full=any(e.tag==P+'pic' and w>W*.95 and h>H*.7 for e,x,y,w,h in E); circ=sum(1 for e,x,y,w,h in E if 'ellipse' in (look(e,s.part) or '') and w>W*.12)
        rows=collections.Counter(round(q[2]/H*20) for q in ts)
        comp['居中主体四周围绕' if cen and L and Rr else '圆环放射' if circ>=2 and L and Rr else '三列以上并排' if rows and max(rows.values())>=3 else '左右分栏' if L and Rr else '整图压字' if full and len(ts)<=3 else '其他']+=1
    rep=lambda d:sum(len(v)>=1 for v in d.values())
    q=bg.most_common(1)[0][1]
    return dict(f=os.path.basename(f)[:16],页=len(S),同底=q,标题=ti.most_common(1)[0][1] if ti else 0,**{k:rep(v) for k,v in K.items()},构图=dict(comp))
if __name__=='__main__':
    from concurrent.futures import ProcessPoolExecutor as X
    with X(4) as x:
        r=list(x.map(run,sys.argv[1:]))
    json.dump(r,open(os.path.dirname(os.path.abspath(__file__))+'/工作/scan.json','w',encoding='utf-8'),ensure_ascii=False)
    for z in r: print(z)
