"""每个零件单独放到底上渲染，量它真正占的范围、颜色、平不平。probe.py build 名 → 出探测稿；probe.py read 名 → 读渲染图写回 json"""
import sys,os,json,copy; HERE=os.path.dirname(os.path.abspath(__file__)); TOOL=os.path.dirname(HERE); WORK=HERE+'/工作/'; os.makedirs(WORK,exist_ok=True); sys.path[:0]=[HERE,TOOL]
from parts import *
from pptx import Presentation
import glob,math
O=WORK
def els(s): return {e[0].find(P+'cNvPr').get('name')[3:]:e for e in s.shapes._spTree if e.tag in(P+'sp',P+'pic',P+'grpSp',P+'cxnSp') and (e[0].find(P+'cNvPr').get('name') or '').startswith('零件:')}
if sys.argv[1]=='build':
    n=sys.argv[2]; pr=Presentation(O+n+'.pptx'); c,s=list(pr.slides)[:2]; L=els(s); L0=[e for r,e in L.items() if r.startswith('底')]; rs=[r for r in L if not r.startswith('底') and not r.startswith('标题')]
    def new(add):
        q=pr.slides.add_slide(s.slide_layout); T=q.shapes._spTree; [T.remove(e) for e in list(T)[2:]]
        for e in L0+add:
            e=copy.deepcopy(e)
            for b in e.iter(A+'blip'):
                if b.get(R+'embed'): b.set(R+'embed',q.part.relate_to(s.part.related_part(b.get(R+'embed')),RT.IMAGE))
            T.append(e)
    new([]); [new([L[r]]) for r in rs]; pr.save(f'{O}{n}_probe.pptx'); json.dump(rs,open(f'{O}{n}_rs.json','w',encoding='utf-8'),ensure_ascii=False); print(n,len(rs))
else:
    from PIL import ImageChops,ImageDraw,ImageFont
    n=sys.argv[2]; J=json.load(open(O+n+'.json',encoding='utf-8')); rs=json.load(open(f'{O}{n}_rs.json',encoding='utf-8')); g=sorted(glob.glob(f'{O}{n}_r/slide_*.*')); I=lambda i:Image.open(g[i]).convert('RGB').resize((960,540),Image.LANCZOS); base=I(2); lum=lambda c:(.299*c[0]+.587*c[1]+.114*c[2])
    st=ImageStat.Stat(base.crop((40,90,920,520))); J['底色']=dict(rgb=[round(v) for v in st.mean],亮=round(lum(st.mean)),乱=round(sum(st.stddev)/3)); f=ImageFont.truetype('C:/Windows/Fonts/msyhbd.ttc',17); T=[('底',base.resize((320,180)))]
    for i,r in enumerate(rs):
        im=I(3+i); d=ImageChops.difference(im,base).convert('L').point(lambda v:255 if v>7 else 0); bx=d.getbbox(); o=J['零件'][r]; x,y,w,h=[v*k for v,k in zip(o['框'],(960,540,960,540))]
        if bx: o['实']=list(bx)
        q=[max(0,x+w*.14),max(0,y+h*.2),min(960,x+w*.86),min(540,y+h*.86)] if r[0] not in '圆铺' else [max(0,x+w*.3),max(0,y+h*.3),min(960,x+w*.7),min(540,y+h*.7)]
        if q[2]-q[0]>2 and q[3]-q[1]>2: s=ImageStat.Stat(im.crop([int(v) for v in q])); o['rgb']=[round(v) for v in s.mean]; o['亮']=round(lum(s.mean)); o['乱']=round(sum(s.stddev)/3); s0=ImageStat.Stat(base.crop([int(v) for v in q])); o['显']=round(sum(abs(a-b) for a,b in zip(s.mean,s0.mean)))
        T.append((r,im.resize((320,180))))
    ap=lambda r:I(3+rs.index(r)).crop([int(v*k) for v,k in zip((lambda b:(b[0],b[1],b[0]+b[2],b[1]+b[3]))(J['零件'][r]['框']),(960,540,960,540))]).resize((24,24)) if min(J['零件'][r]['框'][2:])>0 else None
    kept=[]
    for r in rs:   # 看不见的、长得一样的，标记不用
        o=J['零件'][r]; g_=r[0]; x,y,w,h=o['框']; m=ap(r); o['用']=1
        edge=max(sum(abs(a-b) for a,b in zip(p,q)) for p,q in zip(I(3+rs.index(r)).resize((240,135)).getdata(),base.resize((240,135)).getdata()))
        o['边']=edge
        if edge<45: o['用']=0; continue
        for r2,m2 in kept:
            o2=J['零件'][r2]; a2=o2['框']
            if r2[0]==g_ and abs(math.log((w/h)/(a2[2]/a2[3])))<.35 and sum(ImageStat.Stat(ImageChops.difference(m,m2)).mean)<16: o['用']=0; break
        if o['用']: kept.append((r,m))
    json.dump(J,open(O+n+'.json','w',encoding='utf-8'),ensure_ascii=False,indent=1); T.append(('封面',I(0).resize((320,180)))); k=6; o=Image.new('RGB',(k*326,-(-len(T)//k)*206),'white'); dr=ImageDraw.Draw(o)
    T=[(f"{t} 亮{J['零件'][t].get('亮')} 乱{J['零件'][t].get('乱')} 边{J['零件'][t].get('边')}"+('' if J['零件'][t].get('用') else ' ×') if t in J['零件'] else t,im) for t,im in T]
    for i,(t,im) in enumerate(T): o.paste(im,(i%k*326,i//k*206+22)); dr.text((i%k*326+2,i//k*206),t,'black',f)
    o.save(f'{O}{n}_零件.jpg',quality=84); print(n,o.size,J['底色'])
