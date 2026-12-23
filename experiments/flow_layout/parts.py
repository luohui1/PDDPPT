"""零件和画法：全部取自同一套真人稿"""
import copy,io,itertools,json,math,os,re,sys
D=os.path.dirname(os.path.abspath(__file__)); sys.path.append(D+'/vendor')
from PIL import Image,ImageDraw,ImageFilter,ImageOps,ImageStat
from pptx import Presentation
from pptx.oxml import parse_xml
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
NS='http://schemas.openxmlformats.org/drawingml/2006/main'; A='{%s}'%NS; P='{http://schemas.openxmlformats.org/presentationml/2006/main}'; R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
pt=lambda v:int(round(v*12700)); GAP=16; uid=[50000]
size=lambda t:sum(.55 if ord(c)<128 else 1 for c in t)
def lines(t,fs,w): return sum(max(1,math.ceil(size(l)*fs*1.05/max(1,w))) for l in t.split('\n'))
# ---------- 零件：全部从真人稿里取
C={}   # 当前风格的颜色和开关，由 skins.py 填
def find(s,i):
    if isinstance(i,str): return s.el[i]
    return next(e for e in s._element.iter(P+'sp',P+'pic',P+'grpSp',P+'cxnSp',P+'graphicFrame') if e[0].find(P+'cNvPr').get('id')==str(i))
def xfrm(e): return e.find(P+'grpSpPr').find(A+'xfrm') if e.tag==P+'grpSp' else e.find(P+'xfrm') if e.tag==P+'graphicFrame' else e.find(P+'spPr').find(A+'xfrm')
def part(src,i,dst,box=None,before=None):
    e=copy.deepcopy(find(src,i))
    for c in e.iter(P+'cNvPr'): uid[0]+=1; c.set('id',str(uid[0]))
    for b in e.iter(A+'blip'):
        if b.get(R+'embed'): b.set(R+'embed',dst.part.relate_to(src.part.related_part(b.get(R+'embed')),RT.IMAGE))
        for x in b.findall(A+'extLst'): b.remove(x)
    for q in list(e.iter(P+'custDataLst')): q.getparent().remove(q)
    if box: place(e,box)
    dst.shapes._spTree.append(e) if before is None else before.addprevious(e); return e
def place(e,box):
    o,x=xfrm(e).find(A+'off'),xfrm(e).find(A+'ext'); o.set('x',str(pt(box[0]))); o.set('y',str(pt(box[1]))); x.set('cx',str(pt(box[2]))); x.set('cy',str(pt(box[3])))
SH0='<a:effectLst><a:outerShdw blurRad="38100" dist="38100" dir="2700000" algn="tl"><a:srgbClr val="000000"><a:alpha val="43000"/></a:srgbClr></a:outerShdw></a:effectLst>'
FILL=lambda k:C['题'] if k=='绿' else C['强填'] if k=='黄' and C.get('强填') else f'<a:solidFill><a:srgbClr val="{C[dict(白="字",反="反",黄="强",数="文强")[k]]}"/></a:solidFill>'
esc=lambda t:t.replace('&','&amp;').replace('<','&lt;')
def run(t,fs,col='白',w='Medium'):
    if C.get('题体'): f=C['题体'] if w=='题' else C['数体'] if w=='Heavy' else C['字体']; bd=' b="1"' if w=='Bold' or f=='微软雅黑' and w in('题','Heavy') else ''
    else: f,bd=(f'思源黑体 CN {"Heavy" if w=="题" else w}','') if C['字体']=='思源' else ('优设标题黑','') if w=='题' and not C['浅'] else ('微软雅黑',' b="1"' if w!='Medium' else '')
    return f'<a:r><a:rPr lang="zh-CN" sz="{int(fs*100)}"{bd} dirty="0">{FILL(col)}{SH0 if C["影"] else ""}<a:latin typeface="{f}"/><a:ea typeface="{f}"/></a:rPr><a:t>{esc(t)}</a:t></a:r>'
def rich(t,fs,w='Medium',k=1.0):   # 数字自动标亮，和真人稿一样；1:0.46、3～5 这类连着的不拆开
    return ''.join(run(x,fs*k if i%2 else fs,'数' if i%2 else '白','Bold' if i%2 else w) for i,x in enumerate(re.split(r'((?<![A-Za-z\d.])\d[\d.,]*(?:[:：～~]\d[\d.]*)?(?:%|‰|万元|亿元|万|亿|元)?)',t)) if x)
def nv(v):   # 大数字拆成“数”和“单位”；比例、中文说法整体放大
    v=str(v).strip()
    if re.fullmatch(r'[\d.]+\s*[:：/]\s*[\d.]+',v): return v,''
    m=re.match(r'([-+]?[\d.,]+(?:[～~-][\d.,]+)?\+?[%‰]?)(.*)',v); return (m[1],m[2]) if m and not re.search(r'\d',m[2]) else (v,'')
wd=lambda a:sum(.36 if c in '.,:：' else .62 if ord(c)<128 and c!='%' else .98 for c in a)   # 粗体大数字实际占的宽度
def label(s,X,role,t,box,fs,al='ctr'):   # 标签：零件自带字就换字，没有就在上面写
    e=part(X,role,s,box); x,y,w,h=box
    if not X.has('云'): [q.getparent().remove(q) for q in list(e.iter(P+'txBody'))]
    if X.has('云'): settext(e,t,fs)
    else: text(s,(x+(0 if al=='ctr' else 14),y,w-(0 if al=='ctr' else 14),h),[para(run(t,min(fs,h*.62),'反','Bold'),al,100)],'ctr')
    return e
def para(runs,al='l',ls=125,sb=0,mark=False):
    m='<a:buFont typeface="Wingdings"/><a:buChar char="p"/>' if mark else '<a:buNone/>'
    return f'<a:p><a:pPr algn="{al}" marL="{pt(20) if mark else 0}" indent="{-pt(20) if mark else 0}"><a:lnSpc><a:spcPct val="{ls*1000}"/></a:lnSpc><a:spcBef><a:spcPts val="{int(sb*100)}"/></a:spcBef>{m}</a:pPr>{runs}</a:p>'
def text(s,box,paras,anchor='t',ins=0):
    uid[0]+=1; x,y,w,h=map(pt,box)
    s.shapes._spTree.append(parse_xml(f'<p:sp xmlns:p="{P[1:-1]}" xmlns:a="{NS}"><p:nvSpPr><p:cNvPr id="{uid[0]}" name="文字 {uid[0]}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="{pt(ins)}" rIns="{pt(ins)}" tIns="0" bIns="0" anchor="{anchor}"/><a:lstStyle/>{"".join(paras)}</p:txBody></p:sp>'))
def settext(e,t,fs=None):
    for b in e.iter(P+'txBody'):
        rs=list(b.iter(A+'r'))
        if not rs: continue
        rs[0].find(A+'t').text=t
        for r in rs[1:]: r.getparent().remove(r)
        for q in b.findall(A+'p')[1:]: b.remove(q)
        if fs:
            for q in b.iter(A+'rPr'): q.set('sz',str(int(fs*100)))
        return
# ---------- 图片：先看它是什么，再决定怎么摆
def trim(im):   # 截图、视频截帧常带黑边白边，先切掉
    if im.mode=='RGBA' and im.getchannel('A').getextrema()[0]<20: return im
    g=im.convert('L'); w,h=g.size; sm=g.resize((200,200),Image.BOX); px=sm.load(); flat=lambda v:max(v)-min(v)<14 and (sum(v)/200<14)
    a=next((i for i in range(60) if not flat([px[x,i] for x in range(200)])),0); b=next((i for i in range(60) if not flat([px[x,199-i] for x in range(200)])),0); c=next((i for i in range(60) if not flat([px[i,y] for y in range(200)])),0); d=next((i for i in range(60) if not flat([px[199-i,y] for y in range(200)])),0)
    f=lambda i,m: math.ceil((i+1)*m/200) if i else 0
    im=im.crop((f(c,w),f(a,h),w-f(d,w),h-f(b,h))) if a+b+c+d else im
    g=im.convert('L').resize((200,200),Image.BOX); px=g.load(); dark=[sum(px[x,y]<16 for x in range(200))/200 for y in range(200)]; m=[sum(px[x,y] for x in range(200))/200 for y in range(200)]   # 黑条上印着字的字幕边
    n=next((i for i in range(40) if dark[199-i]<.72),40)
    if 4<=n<40 and m[199-n-2]>m[199-1]+14: im=im.crop((0,0,im.width,im.height-math.ceil((n+1)*im.height/200)))
    return im
class Pic:
    def __init__(s,d,base):
        d={'文件':d} if isinstance(d,str) else d; s.file=os.path.join(base,d['文件']); s.cap=(d.get('说明') or '').strip(); im=trim(ImageOps.exif_transpose(Image.open(s.file))); s.im=im; s.w,s.h=im.size; s.r=s.w/s.h; s.main=bool(d.get('主图')); s.at=str(d.get('重点') or '')
        k=d.get('类')
        if not k:
            a=im.getchannel('A').resize((64,64)) if im.mode=='RGBA' else None; g=im.convert('L').resize((64,64)); wh=sum(v>225 for v in g.getdata())/4096
            k='抠图' if a and sum(v<20 for v in a.getdata())/4096>.12 else '文件' if s.r<.85 and wh>.5 else '海报' if s.r<.62 else '截图' if '截图' in d['文件'] or '截屏' in d['文件'] or 'screen' in d['文件'].lower() else '照片'
        s.kind=k
        if k=='照片' and im.mode!='RGBA' or k=='照片' and im.getchannel('A').getextrema()[0]>250:   # 白底的产品图、示意图、图表截图：不裁，放进白卡片
            g=im.convert('RGB').resize((80,80),Image.BOX); px=g.load(); e=[px[x,y] for i in range(80) for x,y in((i,0),(i,79),(0,i),(79,i))]; ok=sum(min(q)>236 for q in e)/320
            if ok>.86: s.kind='白底'
class Tile:
    def __init__(s,pics):
        p=pics[0]; s.pics=pics; s.kind=p.kind; s.cap=p.cap; s.main=any(q.main for q in pics); n=len(pics)
        if s.kind=='文件' and n>1: r=p.r*(1+.42*(n-1)); s.lo=s.hi=r; s.cap=next((q.cap for q in pics if q.cap),'')
        elif s.kind in('文件','海报','抠图'): s.lo=s.hi=p.r
        elif s.kind=='白底': s.r=p.r; s.lo,s.hi=p.r*.86,p.r*1.35
        elif s.kind=='截图': s.lo=s.hi=1.98
        elif p.r>2.4: s.lo,s.hi=max(1.9,p.r*.5),p.r
        else: s.lo,s.hi=p.r*.74,p.r*1.3
        s.r=min(max(p.r,s.lo),s.hi)
def pack_rows(rows,W,H):
    if H-GAP*(len(rows)-1)<30 or any(W-GAP*(len(r)-1)<30 for r in rows): return [(t,(0,0,1,1)) for r in rows for t in r]   # 放不下，给个最低分
    n=len(rows); inner=H-GAP*(n-1)
    mn=[(W-GAP*(len(r)-1))/sum(t.hi for t in r) for r in rows]; mx=[(W-GAP*(len(r)-1))/sum(t.lo for t in r) for r in rows]; nat=[(W-GAP*(len(r)-1))/sum(t.r for t in r) for r in rows]
    sc=1
    if sum(mn)>=inner: hs=[h*inner/sum(mn) for h in mn]; sc=inner/sum(mn)
    elif sum(mx)<=inner: hs=mx
    else:
        a,b=(mn,nat) if sum(nat)>inner else (nat,mx); f=(inner-sum(a))/max(1e-6,sum(b)-sum(a)); hs=[p+(q-p)*f for p,q in zip(a,b)]
    y=(H-sum(hs)-GAP*(n-1))/2; out=[]
    for r,h in zip(rows,hs):
        w=[t.r for t in r]; tot=(W-GAP*(len(r)-1))/h if sc==1 else sum(t.hi for t in r)
        d=tot-sum(w); room=[(t.hi-t.r if d>0 else t.r-t.lo) for t in r]; R0=sum(room) or 1; w=[a+max(-1,min(1,d/R0))*q for a,q in zip(w,room)]
        rw=sum(w)*h+GAP*(len(r)-1); x=(W-rw)/2
        for t,a in zip(r,w): out.append((t,(x,y,a*h,h))); x+=a*h+GAP
        y+=h+GAP
    return out
def flip(t):
    q=copy.copy(t); q.lo,q.hi,q.r=1/t.hi,1/t.lo,1/t.r; q.src=t; return q
def pack(ts,W,H,deep=True,order=False):
    """试遍所有分行/分列/大图带小图的摆法，挑面积用得最满、裁得最少的"""
    n=len(ts); cand=[]
    if order and n>1:
        q=[copy.copy(t) for t in ts]
        for t in q:
            if t.kind=='照片': t.lo,t.hi=min(t.lo,.6),t.hi; t.r=min(t.hi,max(t.lo,(W-GAP*(n-1))/n/H))
        per=n if n<=5 else math.ceil(n/2); o=pack_rows([q[i:i+per] for i in range(0,n,per)],W,H); return sum(b[2]*b[3] for _,b in o)/(W*H),o
    def splits(m): 
        for k in range(1,min(4,m)+1):
            for c in itertools.combinations(range(1,m),k-1): yield [slice(a,b) for a,b in zip((0,)+c,c+(m,))]
    for sp in splits(n): cand.append(pack_rows([ts[s] for s in sp],W,H)); fl=[flip(t) for t in ts]; cand.append([(t.src,(y,x,h,w)) for t,(x,y,w,h) in pack_rows([fl[s] for s in sp],H,W)])
    if deep and n>2:
        for i,t in enumerate(ts):
            if not(t.main or t.kind!='照片' or t.r>2.2 or i==0): continue
            rest=ts[:i]+ts[i+1:]
            for rr in {t.lo,t.r,t.hi}:
                w=H*rr
                if .25*W<w<.72*W: _,o=pack(rest,W-w-GAP,H,False); cand.append([(t,(0,0,w,H))]+[(q,(x+w+GAP,y,a,b)) for q,(x,y,a,b) in o])
                h=W/rr
                if .25*H<h<.72*H: _,o=pack(rest,W,H-h-GAP,False); cand.append([(t,(0,0,W,h))]+[(q,(x,y+h+GAP,a,b)) for q,(x,y,a,b) in o])
    def score(o):
        ar=[b[2]*b[3] for _,b in o]; cut=sum(abs(math.log(max(1,b[2])/max(1,b[3])/t.pics[0].r)) for t,b in o if t.kind=='照片')/n
        big=sum(.12 for (t,b),a in zip(o,ar) if t.main and a==max(ar) and a>1.25*sorted(ar)[-2 if n>1 else -1]); small=sum(.15 for (t,b) in o if min(b[2],b[3])<86)+sum(.12 for (t,b) in o if t.kind=='文件' and b[3]<230)+sum(.5 for (t,b) in o if t.kind in('图表','结构') and (b[2]<(270 if t.narrow else 330) or b[3]<210))+sum(min(.45,.22*(b[2]*1.6/t.pics[0].w-1)) for (t,b) in o if isinstance(t,Tile) and b[2]*1.6>t.pics[0].w)
        return sum(ar)/(W*H)-.35*cut-(.10 if any(t.main for t,_ in o) else .5)*(1-min(ar)*n/sum(ar))+big-small
    b=max(cand,key=score); return score(b),b
def photo(s,X,p,box,line=True,refl=False,shadow=False):
    e=part(X,'照片',s,box); im=p.im; x,y,w,h=box
    buf=io.BytesIO(); m=max(im.size); im2=im
    if m>2000: im2=im.resize((round(im.width*2000/m),round(im.height*2000/m)),Image.LANCZOS)
    if im2.mode in('RGBA','P') and (p.kind=='抠图' or p.kind=='人像'): im2.save(buf,'PNG')
    else: im2.convert('RGB').save(buf,'JPEG',quality=90)
    buf.seek(0); _,rid=s.part.get_or_add_image_part(buf); bf=e.find(P+'blipFill'); bf.find(A+'blip').set(R+'embed',rid)
    for q in bf.findall(A+'srcRect'): bf.remove(q)
    r=w/h; q=bf.makeelement(A+'srcRect',{})
    if r>p.r*1.005: c=1-p.r/r; top=0 if p.kind=='截图' or '上' in p.at else c if '下' in p.at else c*.42; q.set('t',str(int(top*1e5))); q.set('b',str(int((c-top)*1e5)))
    elif r<p.r*.995: c=1-r/p.r; lf=0 if '左' in p.at else c if '右' in p.at else c/2; q.set('l',str(int(lf*1e5))); q.set('r',str(int((c-lf)*1e5)))
    bf.find(A+'blip').addnext(q); sp=e.find(P+'spPr')
    for t in sp.findall(A+'effectLst'): 
        if not refl: sp.remove(t)
    if not line or C['浅']:
        for t in sp.findall(A+'ln'): sp.remove(t)
    else: [c.addprevious(parse_xml(f'<a:srgbClr xmlns:a="{NS}" val="{C["线"]}"/>')) or c.getparent().remove(c) for l in sp.findall(A+'ln') for c in list(l.iter(A+'srgbClr',A+'schemeClr'))]
    if shadow and not refl: sp.append(parse_xml(f'<a:effectLst xmlns:a="{NS}"><a:outerShdw blurRad="101600" dist="38100" dir="5400000" algn="t"><a:srgbClr val="000000"><a:alpha val="45000"/></a:srgbClr></a:outerShdw></a:effectLst>'))
    return e
def ribbon(s,X,cap,box,short=False):
    if not cap: return
    x,y,w,h=box
    if not X.has('角签折'):
        fs=min(16,(w-16)/size(cap)); hh=max(26,fs*1.8)
        if short: ww=min(w,size(cap)*fs+44); x+=(w-ww)/2; w=ww
        label(s,X,'丝带',cap,(x,y+h-hh,w,hh),fs); return
    fs=16 if w>190 else 14 if w>140 else 12
    while size(cap)*fs+30>w+22 and fs>10.5: fs-=.5
    ww=min(w+22,max(size(cap)*fs+46,w*.62)); hh=fs*1.95; e=label(s,X,'丝带',cap,(x+(w-ww)/2,y+h-hh-8,ww,hh),fs)
    for b in e.iter(A+'bodyPr'): b.set('wrap','none'); b.set('anchor','ctr'); [b.remove(q) for q in list(b)]
def draw_tile(s,X,t,box,refl,cap='丝带'):
    x,y,w,h=box; p=t.pics[0]
    if t.kind in('图表','结构','表格'): return {'图表':lambda:chart(s,X,t.data,box,t.cap),'结构':lambda:tree(s,X,t.data,box),'表格':lambda:versus(s,X,t.data,box) if w>=600 and vs_ok(t.data) and h/len(t.data)>=44 else draw_table(s,X,t.data,box)}[t.kind]()
    if cap=='上条' and t.cap: y+=40; h-=40
    box=(x,y,w,h)
    if t.kind=='截图':
        L=part(X,'电脑',s,(x-w*.06,y,w*1.12,h)); pics=list(L.iter(P+'pic')); sx=w*1.12/649; sy=h/318; bx=(x-w*.06+(471-348)*sx,y+(189-175)*sy,415*sx,227*sy); L.remove(pics[1]); photo(s,X,p,bx,line=False)
    elif t.kind=='文件' and len(t.pics)>1:
        n=len(t.pics); dw=h*p.r
        for k in reversed(range(n)): photo(s,X,t.pics[k],(x+k*(w-dw)/(n-1),y+k*5,dw,h-(n-1)*5),line=False,shadow=True)
    elif t.kind=='白底': white(s,X,p,box); return
    else: photo(s,X,p,box,line=t.kind not in('抠图',),refl=refl and t.kind!='抠图',shadow=t.kind!='抠图')
    caption(s,X,t.cap,box,cap if t.kind=='照片' else '短' if t.kind=='抠图' else '丝带')
def white(s,X,p,box,cap=True):   # 白底图放进白色圆角卡，说明写在图下面，不压图
    x,y,w,h=box; c=p.cap if cap else ''; b=30 if c else 0; rect(s,box,'<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>','roundRect',C['淡']); m=8; W,H=w-2*m,h-2*m-b
    if W/H>p.r: W=H*p.r
    else: H=W/p.r
    photo(s,X,p,(x+(w-W)/2,y+m+(h-2*m-b-H)/2,W,H),line=False)
    if c: fs=min(15,(w-20)/size(c)); rect(s,(x+1,y+h-b,w-2,1),f'<a:solidFill><a:srgbClr val="{C["淡"]}"/></a:solidFill>'); text(s,(x+6,y+h-b,w-12,b),[para(run(c,fs,'白','Bold').replace(FILL('白'),'<a:solidFill><a:srgbClr val="333333"/></a:solidFill>').replace(SH0,''),'ctr',100)],'ctr')
def tiles(ps):   # 没写说明的文件，跟着前一份叠放；人和版面都更省地方
    out=[]
    for p in ps:
        if p.kind=='文件' and out and out[-1][0].kind=='文件' and (not p.cap or p.cap==out[-1][0].cap) and len(out[-1])<4: out[-1].append(p)
        else: out.append([p])
    return [Tile(g) for g in out]
# ---------- 文字：同样是按条数和长短挑摆法
norm=lambda q:{'题':'', '文':q} if isinstance(q,str) else {'题':q.get('题','') or '', '文':q.get('文','') or ''}
def text_plans(items,W,H,order,solo=False):
    n=len(items); out=[]; FS=(26,24,22,21) if solo else (24,22,21) if sum(size(q['题']+q['文']) for q in items)<=64 else ()
    if all(not q['文'] or not q['题'] for q in items) and max(size(q['题'] or q['文']) for q in items)<=16 and n<=5:   # 短句 → 斜条
        h=min(68 if solo else 62,(H-(n-1)*14)/n); fs=min(30 if solo else 26,(W-56)/max(size(q['题'] or q['文']) for q in items))
        if h>=34 and fs>=15: out.append((min(fs,20)/20+(.6 if solo else .1*(n*h+(n-1)*14)/H),'斜条',dict(h=h,fs=min(fs,h*.5))))
    for fs in FS+(20,19,18,17,16,15,14,13):   # 一张卡里竖着排
        iw=W-44; hh=[(lines(q['题'],fs+2,iw-20)*(fs+2)*1.3 if q['题'] else 0)+(lines(q['文'],fs,iw)*fs*1.34 if q['文'] else 0) for q in items]; need=sum(hh)+(n-1)*fs*.75+34
        if need<=H: long=iw/fs; out.append((min(fs,22)/20-.35*(1-need/H)-(.25 if long>44 else 0),'一张卡',dict(fs=fs,need=need,hh=hh))); break
    if W>=300 and H>=190:   # 角框卡：四角带框，字再收进去一圈
        for fs in FS+(20,19,18,17,16,15,14):
            iw=W-74; need=sum((lines(q['题'],fs+2,iw-20)*(fs+2)*1.3 if q['题'] else 0)+(lines(q['文'],fs,iw)*fs*1.34 if q['文'] else 0) for q in items)+(n-1)*fs*.75+64
            if need<=H: long=iw/fs; out.append((min(fs,22)/20-.35*(1-need/H)-(.25 if long>44 else 0)+.04,'角框卡',dict(fs=fs,need=need))); break
    if n==1 and '云卡' not in C['禁'] and items[0]['题'] and items[0]['文'] and size(items[0]['题'])<=7 and W>=240 and H>=150:
        for fs in FS+(20,19,18,17,16,15,14):
            need=lines(items[0]['文'],fs,W-48)*fs*1.34+100
            if need<=H: out.append((min(fs,22)/20-.30*(1-need/H)+.06,'云卡',dict(fs=fs,need=need))); break
    if n>1 and all(q['题'] and q['文'] for q in items):   # 左边标签右边字，一条一行
        m=max(size(q['题']) for q in items)+(1.4 if order else 0)
        for kind,lab,ok in(('云签行',max(104,m*19+44),m<=6.6 and W>=400),('斜签行',max(150,m*20+64),m<=9 and W>=470),('六角行',88,m<=4.3 and W>=360 and '六角行' in C.get('加',()))):
            if not ok or kind in C['禁']: continue
            for fs in FS+(20,19,18,17,16,15,14):
                hh=[max(80 if kind=='六角行' else 54,lines(q['文'],fs,W-lab-30)*fs*1.34+16) for q in items]; need=sum(hh)+(n-1)*10
                if need<=H: out.append((min(fs,22)/20-.30*(1-need/H)-(.25 if (W-lab-30)/fs>46 else 0)+.05,kind,dict(fs=fs,lab=lab,hh=hh,need=need))); break
    if n>1 and all(q['题'] for q in items):
        for c in range(1,n+1):   # 分成几张小卡
            rws=math.ceil(n/c)
            if c>5 or (rws*c-n)>1 or (c==1 and n>4): continue
            cw=(W-GAP*(c-1))/c; ch=(H-(GAP+12)*(rws-1)-14)/rws
            if cw<140 or ch<74: continue
            for fs in FS+(20,19,18,17,16,15,14,13):
                need=max(lines(q['文'],fs,cw-32)*fs*1.34 if q['文'] else 0 for q in items)+44
                if need<=ch and max(size(q['题']) for q in items)*15+24<=cw: out.append((min(fs,22)/20-.30*(1-need/ch)+(.10 if c>1 else 0)-(.25 if (cw-32)/fs>44 else 0)+(.3 if order and rws==1 else 0)-(.2 if solo and rws*c>n else 0),'小卡',dict(c=c,r=rws,cw=cw,ch=min(ch,max(need*1.25+10,ch*.62 if solo else 0)),fs=fs))); '栏卡' in C.get('加',()) and need+14<=ch and out.append((out[-1][0]+.01,'流程卡' if order and rws==1 and c>1 else '栏卡',{**out[-1][2],'ch':min(ch,out[-1][2]['ch']+12)})); break
    if solo and n>1:   # 整页只有字、句子又短时，大卡会空半边
        out=[(q[0]-(.35 if q[1] in('一张卡','角框卡') and max(size(z['文'] or z['题']) for z in items)*q[2]['fs']<W*.62 else 0),*q[1:]) for q in out]
    return sorted(out,key=lambda q:-q[0])
def draw_text(s,X,items,box,plan,order,edge=False):
    x,y,W,H=box; _,k,a=plan; fs=a['fs']; n=len(items)
    if k in('角框卡','云卡'):
        h=min(H,a['need']*(1.12 if a['need']<H*.6 else 1.04)+8); y+=(H-h)/2
        if k=='云卡':
            q=items[0]; cw=max(120,size(q['题'])*21+46); part(X,'卡',s,(x,y+34,W,h-34)); cloud(s,X,q['题'],(x+22,y,cw,54),21); text(s,(x+24,y+60,W-48,h-72),[para(rich(q['文'],fs),ls=125)],'ctr'); return
        corners(s,X,(x,y,W,h)); ps=[]; sp=fs*.75+min(fs,(h-a['need'])/max(1,n))
        for i,q in enumerate(items):
            if q['题']: ps.append(para(run(('%d  '%(i+1) if order else '')+q['题'],fs+2,'黄','Bold'),ls=112,sb=sp if i else 0))
            if q['文']: ps.append(para(rich(q['文'],fs),ls=122,sb=(sp if i and not q['题'] else 0)))
        text(s,(x+37,y+28,W-74,h-56),ps,'ctr'); return
    if k in('云签行','斜签行','六角行'):
        lab=a['lab']; gap=min(30,(H-sum(a['hh']))/max(1,n-1)); add=min(20,max(0,(H-sum(a['hh'])-gap*(n-1))/n)); y+=(H-sum(a['hh'])-gap*(n-1)-add*n)/2
        for i,q in enumerate(items):
            h=a['hh'][i]+add; t=(f'{i+1}  ' if order else '')+q['题']
            if k=='云签行': cloud(s,X,t,(x,y+h/2-29,lab,56),min(20,(lab-40)/size(t)))
            elif k=='六角行': hexa(s,X,i,q['题'],(x+3,y+h/2-37,80,74),order)
            else: slant(s,X,t,(x,y+h/2-25,lab,50),min(21,(lab-52)/size(t)))
            text(s,(x+lab+18,y,W-lab-24,h),[para(rich(q['文'],fs),ls=122)],'ctr')
            if i<n-1: rect(s,(x+lab+18,y+h+gap/2,W-lab-24,1),grad([(0,C['线'],70),(100,C['线'],0)],0))
            y+=h+gap
        return
    if k=='斜条':
        if edge: W=960-x+34
        gap=min(30,(H-n*a['h'])/max(1,n-1)) if n>1 else 0; y+=(H-n*a['h']-(n-1)*gap)/2
        for i,q in enumerate(items): no=f'{i+1}  ' if order else ''; fs=min(fs,(W-a['h']*1.1)/(size(q['题'] or q['文'])+1.6)); part(X,'斜条',s,(x,y,W,a['h'])); text(s,(x+a['h']*.55,y,W-a['h']*.6,a['h']*(.92 if X.has('云') else 1)),[para(run(no+(q['题'] or q['文']),fs,'反','Bold'),ls=100)],'ctr'); y+=a['h']+gap
    elif k=='一张卡':
        h=min(H,max(a['need']*1.12,H*.72 if a['need']>H*.5 else 0)); y+=(H-h)/2; part(X,'卡',s,(x,y,W,h)); ps=[]
        sp=fs*.75+min(fs*1.2,(h-a['need'])/max(1,n))
        for i,q in enumerate(items):
            if q['题']: ps.append(para(run(('%d  '%(i+1) if order else '')+q['题'],fs+2,'绿','Bold'),ls=112,sb=sp if i else 0,mark=not order))
            if q['文']: ps.append(para(rich(q['文'],fs),ls=122,sb=(sp if i and not q['题'] else 0)))
        text(s,(x+22,y+14,W-44,h-28),ps,'ctr')
    else:
        c,r,cw,ch=a['c'],a['r'],a['cw'],a['ch']; tot=r*ch+(r-1)*(GAP+12)+14; y0=y+max(0,(H-tot)/2)+14
        for i,q in enumerate(items):
            row=i//c; m=min(c,n-row*c); cx=x+(W-m*cw-(m-1)*GAP)/2+(i%c)*(cw+GAP); cy=y0+row*(ch+GAP+12); t=(f'{i+1}  ' if order else '')+q['题']; al='l' if lines(q['文'],fs,cw-32)>1 else 'ctr'
            if k in('栏卡','流程卡'):
                part(X,'题框',s,(cx,cy+17,cw,ch-17)); f=min(18,(cw-(46 if k=='流程卡' else 20))/max(1,size(t)))
                label(s,X,'栏头' if k=='栏卡' else '流头' if i==0 else '流尖',t,(cx,cy-15,cw+(GAP+3 if k=='流程卡' and i<n-1 else 0),32 if k=='栏卡' else 36),f)
                if q['文']: text(s,(cx+16,cy+26,cw-32,ch-34),[para(rich(q['文'],fs),al,ls=124)],'ctr')
                continue
            part(X,'题框',s,(cx,cy,cw,ch)); pw=min(cw-16,max(size(q['题'])*17+40,cw*.6)); label(s,X,'题签',t,(cx+(cw-pw)/2,cy-15,pw,31),min(17,(pw-20)/max(1,size(t))))
            if q['文']: text(s,(cx+16,cy+22,cw-32,ch-30),[para(rich(q['文'],fs),al,ls=122)],'ctr')
            if order and i%c<c-1 and i<n-1: part(X,'小箭',s,(cx+cw-7,cy-9,30,18)) if X.has('小箭') else arrow(s,X,cx+cw+GAP/2,cy+ch*.5,22,16)
def draw_nums(s,X,ns,box,solo=False):
    x,y,W,H=box; n=len(ns); w=W/n; q=[(*nv(z['值']),z['名']) for z in ns]; fs=min([96 if solo else max(40,H*.46),H*(.44 if solo else .52)]+[(w-34)/max(1,wd(a)+wd(b)*.56) for a,b,_ in q]); nf=min(26,max(14,fs*.42)); nl=1
    while max(size(z[2]) for z in q)*nf>w-18 and nf>13: nf-=.5
    if max(size(z[2]) for z in q)*nf>w-18: nl=2
    nh=nf*1.3*nl+4; vh=fs*1.22; top=y+(H-nh-vh)/2; base=X.has('数台') and not solo
    if solo: part(X,'卡',s,(x,y,W,H))
    for i,(a,b,m) in enumerate(q):
        cx=x+i*w
        if base: part(X,'数台',s,(cx+w*.1,top+vh+1,w*.8,nh))
        text(s,(cx+4,top+(vh if base else 0),w-8,nh),[para(run(m,nf),'ctr',104)],'ctr' if base else 'b'); text(s,(cx,top+(0 if base else nh),w,vh),[para(run(a,fs,'黄','Heavy')+(run(b,fs*.55,w='Bold') if b else ''),'ctr',100)],'ctr')
        if i and solo and n==2 and re.search('去年|上年|此前|原来|以前|改造前',q[0][2]) and re.search('今年|现在|如今|目前|改造后',m): arrow(s,X,x+w,y+H*.56,64,38)
        elif i and not base: vline(s,X,x+i*w,y+H*.16 if solo else y+6,H*.68 if solo else H-12)
def vline(s,X,x,y,h): part(X,'竖线',s,(x,y,0,h)) if X.has('竖线') else rect(s,(x-.5,y,1,h),grad([(0,C['线'],0),(50,C['线'],80),(100,C['线'],0)],90))
def hexa(s,X,i,t,box,order):   # 六边形标签，四个字以上分两行
    x,y,w,h=box; e=part(X,'六角',s,(x+(w-h)/2,y+(h-w)/2,h,w)); ks=[k for k in range(1,len(t)) if not(t[k-1].isdigit() or t[k-1].isascii() and t[k].isascii())] or [len(t)//2]; k=min(ks,key=lambda k:abs(size(t[:k])-size(t[k:]))); r=(t[:k],t[k:]) if size(t)>=3.5 else (t,); fs=min(20,(w-20)/max(map(size,r)))
    text(s,(x,y,w,h),[para(run(q,fs,'反','Bold'),'ctr',100) for q in r],'ctr')
def draw_table(s,X,rows,box):   # 表头加底色，数字居中
    x,y,W,H=box; e=part(X,'表',s); tb=e.find('.//'+A+'tbl'); tr=tb.findall(A+'tr'); nc=len(rows[0]); nr=len(rows); cwd=[max(4,max(size(str(r[j])) for r in rows)) for j in range(nc)]; tot=sum(cwd); rh=min(54 if nr<=6 else 46,H/nr); fs=max(11,min(22,rh*.44,(W-nc*24)/tot))
    g=tb.find(A+'tblGrid'); [g.remove(c) for c in list(g)]; [g.append(g.makeelement(A+'gridCol',{'w':str(pt(W*w/tot))})) for w in cwd]
    for i,r in enumerate(rows):
        last=i==nr-1 and re.search('合计|总计|共计',str(r[0])); src=tr[0] if i==0 else tr[-1] if last else tr[1+(i-1)%2]; t=copy.deepcopy(src); tc=t.findall(A+'tc'); [t.remove(c) for c in tc]
        for j in range(nc):
            c=copy.deepcopy(tc[min(j,len(tc)-1)]); b=c.find(A+'txBody'); [b.remove(q) for q in b.findall(A+'p')]; b.append(parse_xml(para(run(str(r[j]),fs,'反' if i==0 else '白','Bold' if i==0 or last or (j==0 and C['浅']) else 'Medium') if not last or j==0 else rich(str(r[j]),fs),'ctr',100).replace('<a:p>',f'<a:p xmlns:a="{NS}">',1))); k=c.find(A+'tcPr'); k.set('anchor','ctr'); t.insert(j,c)
            if C.get('表色'):   # 深蓝底上的表头和行底要压得住
                [k.remove(z) for z in k.findall(A+'solidFill')+k.findall(A+'noFill')+k.findall(A+'gradFill')]; ln=[z for z in k if z.tag.split('}')[1].startswith('ln')]; f=parse_xml(f'<a:solidFill xmlns:a="{NS}"><a:srgbClr val="{C["表色"][0 if i==0 else 1+i%2]}"><a:alpha val="{92000 if i==0 else 78000}"/></a:srgbClr></a:solidFill>'); k.insert(len(ln),f)
        t.set('h',str(pt(rh))); [t.remove(q) for q in t.findall(A+'extLst')]; [[c.attrib.pop(q,None) for q in('gridSpan','rowSpan','hMerge','vMerge')] for c in t]; tb.append(t)
    [tb.remove(t) for t in tr]; place(e,(x,y+(H-rh*nr)/2,W,rh*nr))
def draw_people(s,X,ps,box,base):
    x,y,W,H=box; n=len(ps); w=min(262,(W-GAP*(n-1))/n); x+=(W-n*w-(n-1)*GAP)/2; d=min(178,w*.78,H*.45); need=max(lines(q.get('介绍',''),16,w-26) for q in ps)*16*1.34+70; H1=min(H,d*1.17+need+14); y+=(H-H1)/2; H=H1
    for q in ps:
        im=ImageOps.exif_transpose(Image.open(os.path.join(base,q['图']))).convert('RGBA'); bb=im.getchannel('A').point(lambda v:255*(v>40)).getbbox(); cut=im.getchannel('A').getextrema()[0]<20; im=im.crop(bb); a,b=im.size; hh=min(b,int(a*1.12)); im=im.crop((0,0,a,hh)).resize((420,int(420*hh/a)),Image.LANCZOS)
        c=Image.new('RGBA',(420,470),(0,0,0,0)); c.paste(im,(0,470-im.height)); m=Image.new('L',(420,470),0); g=ImageDraw.Draw(m); g.ellipse((10,60,410,460),fill=255); cut and g.rectangle((10,0,410,260),fill=255); z=Image.new('RGBA',(420,470),(0,0,0,0)); z.paste(c,(0,0),Image.composite(c.getchannel('A'),Image.new('L',(420,470),0),m)); buf=io.BytesIO(); z.save(buf,'PNG'); buf.seek(0)
        part(X,'人底' if X.has('人底') else '题框',s,(x,y+d*(.9 if X.has('人头') else .62),w,H-d*(.9 if X.has('人头') else .62))); G=part(X,'人头',s) if X.has('人头') else None; cx=x+(w-d)/2
        if G is None: r0='人圆' if X.has('人圆') else '圆'; part(X,r0,s,(cx+d*.024,y+d*.143,d*.952,d*.952)); pc=part(X,'照片',s,(cx,y,d,d*470/420)); [pc.find(P+'spPr').remove(k) for k in pc.find(P+'spPr').findall(A+'ln')+pc.find(P+'spPr').findall(A+'effectLst')]; _,rid=s.part.get_or_add_image_part(buf); bf=pc.find(P+'blipFill'); bf.find(A+'blip').set(R+'embed',rid); [bf.remove(k) for k in bf.findall(A+'srcRect')]
        else:
            cc=[k for k in G if k.tag in(P+'sp',P+'pic')]; [G.remove(k) for k in cc]; G.getparent().remove(G); el=cc[0]; s.shapes._spTree.append(el); place(el,(cx+d*.024,y+d*.143,d*.952,d*.952)); pc=cc[1]; s.shapes._spTree.append(pc); _,rid=s.part.get_or_add_image_part(buf); bf=pc.find(P+'blipFill'); bf.find(A+'blip').set(R+'embed',rid); [bf.remove(k) for k in bf.findall(A+'srcRect')]; place(pc,(cx,y,d,d*470/420))
        fs=16; ty=y+d*1.17
        while lines(q.get('介绍',''),fs,w-26)*fs*1.34+58>y+H-ty and fs>12: fs-=1
        text(s,(x+12,ty,w-24,y+H-ty-10),[para(run(q['名'],20,'绿','Bold'),'ctr',110),para(run(q.get('职',''),15),'ctr',115)]+([para(rich(q['介绍'],fs),'l',122,sb=8)] if q.get('介绍') else [])); x+=w+GAP
# ---------- 以下是第二批画法：角框、云签、斜签行、桂冠、光框、照片墙、山路、结构图、图表、大图
PEN={'黄斜':'FFC000'}
def nowrap(e,fs=None,t=None,al='ctr'):
    if t is not None: settext(e,t,fs)
    for b in e.iter(A+'bodyPr'): b.set('wrap','none'); b.set('anchor','ctr'); b.set('lIns','0'); b.set('rIns','0'); [b.remove(q) for q in list(b)]
    for q in e.iter(P+'txBody'):
        for z in q.findall(A+'p'): z.get_or_add_pPr().set('algn',al)
    return e
def corners(s,X,box,card=True):
    x,y,w,h=box; d=33
    if X.has('角框'):
        part(X,'角框',s,box); X.has('角纹') and part(X,'角纹',s,(x+w-36,y,36,36)); return
    if not X.has('角框底'): part(X,'题框',s,box); return
    if card: part(X,'角框底',s,(x+11,y+11,w-22,h-22)); part(X,'角框光',s,(x+34,y-9,w-68,40))
    for i,a,b in((1,x,y),(2,x+w-d,y),(3,x+w-d,y+h-d),(4,x,y+h-d)): part(X,f'角{i}',s,(a,b,d,d))
def cloud(s,X,t,box,fs):
    e=part(X,'云',s,box); nowrap(e,fs,t)
    for b in e.iter(A+'bodyPr'): b.set('tIns',str(pt(box[3]*.2)))
def slant(s,X,t,box,fs):   # 实心斜条，字在里面
    x,y,w,h=box; part(X,'斜条',s,(x,y,w,h)); text(s,(x+h*.42,y,w-h*.62,h*.92) if X.has('云') else (x+4,y,w-h*.5,h) if not C['浅'] else box,[para(run(t,fs,'反','Bold'),'ctr',100)],'ctr')
def bar(s,X,t,box,fs):
    if not X.has('云'):
        part(X,'结论条',s,box); t and text(s,box,[para(run(t,fs,w='Bold'),'ctr',100)],'ctr'); return
    e=part(X,'结论条',s,box); nowrap(e,fs,t); [c.append(c.makeelement(A+'alpha',{'val':'42000'})) for c in e.find(P+'spPr').find(A+'gradFill').iter(A+'srgbClr') if c.find(A+'alpha') is None]
def arrow(s,X,cx,cy,l=38,w=20,rot=270):
    if C.get('箭')=='右': return part(X,'大箭',s,(cx-l/2,cy-w/2,l,w))
    e=part(X,'大箭',s,(cx-w/2,cy-l/2,w,l)); xfrm(e).set('rot',str(rot*60000))
def subhead(s,X,t,box,fs=20): text(s,box,[para(run(t,fs,'绿','Bold'),mark=True,ls=105)],'ctr')
def pic_on(s,X,i,p,box):   # 用真人稿里某张图的边框、倒影或透视效果，换成自己的图
    e=part(X,i,s,box); im=p.im; x,y,w,h=box; m=max(im.size); im=im if m<=1600 else im.resize((round(im.width*1600/m),round(im.height*1600/m)),Image.LANCZOS)
    buf=io.BytesIO(); im.convert('RGB').save(buf,'JPEG',quality=90); buf.seek(0); _,rid=s.part.get_or_add_image_part(buf); bf=e.find(P+'blipFill'); bl=bf.find(A+'blip'); bl.set(R+'embed',rid); [bl.remove(q) for q in list(bl)]; crop(bf,p,w/h); X.has('云') or [c.addprevious(parse_xml(f'<a:srgbClr xmlns:a="{NS}" val="{C["线"]}"/>')) or c.getparent().remove(c) for l in e.iter(A+'ln') for c in list(l.iter(A+'srgbClr',A+'schemeClr'))]; return e
def crop(bf,p,r):
    for q in bf.findall(A+'srcRect'): bf.remove(q)
    q=bf.makeelement(A+'srcRect',{})
    if r>p.r*1.005: c=1-p.r/r; a=0 if '上' in p.at or p.kind=='截图' else c if '下' in p.at else c*.42; q.set('t',str(int(a*1e5))); q.set('b',str(int((c-a)*1e5)))
    elif r<p.r*.995: c=1-r/p.r; a=0 if '左' in p.at else c if '右' in p.at else c/2; q.set('l',str(int(a*1e5))); q.set('r',str(int((c-a)*1e5)))
    bf.find(A+'blip').addnext(q)
def rect(s,box,fill,geo='rect',ln=None):
    uid[0]+=1; x,y,w,h=map(pt,box); s.shapes._spTree.append(parse_xml(f'<p:sp xmlns:p="{P[1:-1]}" xmlns:a="{NS}"><p:nvSpPr><p:cNvPr id="{uid[0]}" name="底 {uid[0]}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="{geo}"><a:avLst>{A5 if geo=="roundRect" else ""}</a:avLst></a:prstGeom>{fill}<a:ln{W1 if ln else ""}>{L1(ln) if ln else "<a:noFill/>"}</a:ln></p:spPr></p:sp>'))
A5='<a:gd name="adj" fmla="val 4000"/>'; W1=' w="12700"'; L1=lambda c:f'<a:solidFill><a:srgbClr val="{c}"/></a:solidFill>'
def grad(stops,ang): return '<a:gradFill><a:gsLst>'+''.join(f'<a:gs pos="{int(p*1000)}"><a:srgbClr val="{c}"><a:alpha val="{int(a*1000)}"/></a:srgbClr></a:gs>' for p,c,a in stops)+f'</a:gsLst><a:lin ang="{ang*60000}" scaled="0"/></a:gradFill>'
# ---------- 背景：常用山林 / 本稿照片染成同色 / 整页大图 / 夜路
def back(s,X,kind,p=None,side='左'):
    a0,b0,c0=C['罩']; k=.6 if C['浅'] else 1
    if kind=='染' and p:
        r=C['染']; im=ImageOps.fit(p.im.convert('RGB'),(1600,900),Image.LANCZOS,centering=(.5,.42)); g=ImageOps.autocontrast(im.convert('L'),cutoff=1); im=ImageOps.colorize(g,r[0],r[2],mid=r[1]); buf=io.BytesIO(); im.save(buf,'JPEG',quality=86); buf.seek(0)
        e=part(X,'铺图',s,(0,0,960,540)); _,rid=s.part.get_or_add_image_part(buf); bf=e.find(P+'blipFill'); bf.find(A+'blip').set(R+'embed',rid); [bf.remove(q) for q in bf.findall(A+'srcRect')]; rect(s,(0,0,960,540),grad([(0,a0,82),(45,a0,50),(100,b0,78)],90))
    elif kind=='大图' and C['浅']:   # 浅色风格：照片贴满标题线以下的一侧，字在白底上
        pic_on(s,X,'铺图',p,(14,62,935,468)); a=[(0,'FFFFFF',100),(46,'FFFFFF',97),(70,'FFFFFF',0)]; rect(s,(14,62,935,468),grad(a if side=='左' else [(100-q,c,v) for q,c,v in reversed(a)],0))
    elif kind=='大图':
        pic_on(s,X,'铺图',p,(0,0,960,540)); rect(s,(0,0,960,540),grad([(0,b0,84),(13,b0,62),(28,b0,16),(60,b0,8),(100,b0,78)],90)); a=[(0,c0,95),(40,c0,80),(72,c0,0)]
        rect(s,(0,0,960,540),grad(a if side=='左' else [(100-q,c,v) for q,c,v in reversed(a)],0))
    elif kind=='夜路': part(X,'夜底',s); part(X,'夜罩',s)
    elif X.has('廊'):
        z='廊' if C.get('景')=='商务' else ['底图','廊','景手'][side%3 if isinstance(side,int) else 0]; part(X,z,s,(0,-3,960,546)); z!='廊' and part(X,'底罩',s,(0,-3,960,546))
    elif X.has('地格'): part(X,'地格',s,(0,384,960,156))
    elif X.has('底图'): part(X,'底图',s); part(X,'底罩',s)
def calm_side(p):   # 哪一侧画面更空，字就放哪一侧
    if '左' in p.at: return '右'
    if '右' in p.at: return '左'
    e=ImageOps.fit(p.im.convert('L'),(160,90)).filter(ImageFilter.FIND_EDGES).crop((3,3,157,87)); w,h=e.size; f=lambda b:ImageStat.Stat(e.crop(b)).mean[0]; return '左' if f((0,0,w//2,h))<=f((w//2,0,w,h)) else '右'
# ---------- 数字
def nums_laurel(s,X,ns,box):
    x,y,W,H=box; n=len(ns); w=W/n; lh=min(H*1.32,121); lw=lh*65/123
    for i,q in enumerate(ns):
        a,b=nv(q['值']); fs=min(30,H*.4,(w-2*lw-6)/max(1,wd(a)+wd(b)*.56)); iw=max(size(a)*fs+size(b)*fs*.55,size(q['名'])*14)+6; cx=x+(i+.5)*w; off=min(w/2-lw*.55,iw/2+lw*.32)
        part(X,'桂左',s,(cx-off-lw/2,y+H/2-lh/2,lw,lh)); part(X,'桂右',s,(cx+off-lw/2,y+H/2-lh/2,lw,lh))
        text(s,(cx-w/2,y,w,H),[para(run(a,fs,'黄','Heavy')+(run(b,fs*.55,w='Bold') if b else ''),'ctr',98),para(run(q['名'],14),'ctr',105)],'ctr')
def nums_col(s,X,ns,box):
    x,y,W,H=box; n=len(ns); part(X,'卡',s,(x,y,W,H)); h=(H-20)/n
    for i,q in enumerate(ns):
        a,b=nv(q['值']); fs=min(44,h*.42,(W-34)/max(1,wd(a)+wd(b)*.52))
        text(s,(x+12,y+10+i*h,W-24,h),[para(run(a,fs,'黄','Heavy')+(run(b,fs*.5,w='Bold') if b else ''),'ctr',98),para(run(q['名'],15),'ctr',105)],'ctr')
        if i: rect(s,(x+30,y+10+i*h,W-60,1),grad([(0,C['淡'],0),(50,C['淡'],90),(100,C['淡'],0)],0))
def put(s,X,p,box,**k):   # 照片铺满；证书、截图、海报不裁，完整放进框里
    x,y,w,h=box
    if p.kind!='照片':
        if w/h>p.r: a=h*p.r; x+=(w-a)/2; w=a
        else: a=w/p.r; y+=(h-a)/2; h=a
    if p.kind=='白底': return white(s,X,p,box)
    photo(s,X,p,(x,y,w,h),**k); caption(s,X,p.cap,(x,y,w,h),'角签')
# ---------- 图文一一对应的卡片
def pairs(s,X,ps,items,box,style,order):
    x,y,W,H=box; n=len(ps); g=22; w=(W-g*(n-1))/n; fs=18
    while True:
        need=max((lines(q['文'],fs,w-34)*fs*1.34 if q['文'] else 0) for q in items)+8
        if need<=H*.42 or fs<=13: break
        fs-=.5
    if need>H*.5: raise ValueError('图下面的字太多，每条压到 30 个字以内')
    for i,(p,q) in enumerate(zip(ps,items)):
        cx=x+i*(w+g); t=(f'{i+1}  ' if order else '')+q['题']; tf=min(18,(w*.86-16)/max(1,size(t)))
        if style=='光框':
            ph=min(H-need-66,(w-28)/1.25); h=min(H,ph+need+70); y0=y+(H-h)/2+4; part(X,'光框',s,(cx,y0,w,h)); part(X,'光晕',s,(cx-w*.1,y0-w*.2,w*1.2,w*.4)); put(s,X,p,(cx+14,y0+16,w-28,ph)); ty=y0+ph+20
            if t: text(s,(cx+10,ty,w-20,30),[para(run(t,min(20,tf*1.1),'黄','Bold'),'ctr',100)],'ctr'); ty+=30
            text(s,(cx+17,ty,w-34,y0+h-ty-4),[para(rich(q['文'],fs),'l' if lines(q['文'],fs,w-34)>1 else 'ctr',122)])
        elif style=='题签卡':
            ph=min(H-need-46,(w-20)/1.25); h=min(H-14,ph+need+44); y0=y+14+(H-14-h)/2; part(X,'题框',s,(cx,y0,w,h)); put(s,X,p,(cx+10,y0+22,w-20,ph))
            if t: pw=min(w-16,max(size(t)*tf+40,w*.6)); label(s,X,'题签',t,(cx+(w-pw)/2,y0-15,pw,31),tf)
            text(s,(cx+17,y0+ph+28,w-34,need+8),[para(rich(q['文'],fs),'l' if lines(q['文'],fs,w-34)>1 else 'ctr',122)])
        elif style=='台卡':   # 上面相框、下面托板，标签压在接缝上
            ph=min(H-need-50,(w-16)/1.28); h=ph+need+46; y0=y+(H-h)/2; part(X,'卡',s,(cx,y0+ph*.45,w,h-ph*.45)); put(s,X,p,(cx+8,y0,w-16,ph)); pw=min(w-24,max(size(t)*tf+46,w*.62)); t and label(s,X,'题签',t,(cx+(w-pw)/2,y0+ph-14,pw,29),tf)
            text(s,(cx+18,y0+ph+24,w-36,need+10),[para(rich(q['文'],fs),'l' if lines(q['文'],fs,w-36)>1 else 'ctr',122)])
        elif style=='条下':   # 图下面一条标题，再下面是字
            ph=min(H-need-52,w/1.2); y0=y+(H-ph-need-44)/2; put(s,X,p,(cx,y0,w,ph)); t and label(s,X,'丝带',t,(cx,y0+ph,w,32),min(18,tf*1.05)); text(s,(cx+6,y0+ph+42,w-12,need+6),[para(rich(q['文'],fs),'l' if lines(q['文'],fs,w-12)>1 else 'ctr',124)])
        else:   # 错落：一张在上一张在下
            th=need+40; ph=min(H-th-14,w/1.05); up=i%2==0; y0=y+(H-ph-th-10)/2; py=y0 if up else y0+th+10; ty=y0+ph+10 if up else y0
            put(s,X,p,(cx,py,w,ph),shadow=True)
            if t: text(s,(cx+4,ty,w-8,32),[para(run(t,min(21,tf*1.15),'绿','Bold'),mark=not order,ls=100)],'ctr')
            text(s,(cx+4,ty+34,w-8,need+6),[para(rich(q['文'],fs),ls=122)])
        if order and i<n-1: arrow(s,X,cx+w+g/2,y+H*.42,34,20)
def rows_zig(s,X,ps,items,box,order):   # 图文左右交错两三行
    x,y,W,H=box; n=len(ps); g=16; h=(H-g*(n-1))/n; pw=min(W*.46,h*2.1)
    for i,(p,q) in enumerate(zip(ps,items)):
        yy=y+i*(h+g); L=i%2==0; px=x if L else x+W-pw; tx=x+pw+24 if L else x; tw=W-pw-24; part(X,'卡',s,(tx-(24 if L else 0),yy+8,tw+24,h-16)); put(s,X,p,(px,yy,pw,h),shadow=True); fs=20
        while lines(q['文'],fs,tw-42)*fs*1.34+44>h-24 and fs>13: fs-=.5
        text(s,(tx+(14 if L else 24),yy+14,tw-42,h-28),([para(run((f'{i+1}  ' if order else '')+q['题'],fs+3,'黄','Bold'),ls=110)] if q['题'] else [])+[para(rich(q['文'],fs),ls=125,sb=4)],'ctr')
def wall(s,X,ps,box):   # 透视照片墙
    x,y,W,H=box; n=len(ps); rows=[ps] if n<=4 else [ps[:-(-n//2)],ps[-(-n//2):]]; rh=H/len(rows); cap=any(p.cap for p in ps)
    for r,row in enumerate(rows):
        m=len(row); vis=W/m; h=min(rh-(34 if cap else 14),vis*.66); w=vis*.93+6
        for c,p in enumerate(row):
            cx=x+vis*(c+.5); yy=y+r*rh+(rh-h-(30 if cap else 0))/2; f=(c+.5)/m
            if abs(f-.5)<.01: pic_on(s,X,'透左',p,(cx-vis*.47,yy,vis*.94,h)); e=s.shapes._spTree[-1]; [z.getparent().remove(z) for z in list(e.iter(A+'scene3d'))]
            else: pic_on(s,X,'透左' if f<.5 else '透右',p,(cx-w*.62,yy,w*1.24,h))
            if p.cap: text(s,(cx-vis/2,yy+h+4,vis,26),[para(run(p.cap,min(17,vis*.9/size(p.cap))),'ctr',100)],'ctr')
# ---------- 山路时间线（整页）
def road(s,X,items,say=False):
    P4=[(126,153,'下'),(398,373,'上'),(588,313,'下'),(792,268,'上')]; n=len(items)
    for i,q in enumerate(items):
        px,py,d=P4[i]; w=(222 if d=='下' and i==0 else 232 if i in(1,2) and n>3 else 300 if i==1 else 330 if i==2 else 150); fs=17
        while (lines(q['文'],fs,w)*fs*1.32>(92 if i==0 else 118)) and fs>12: fs-=.5
        th=lines(q['文'],fs,w)*fs*1.32+6
        if d=='下': part(X,'路下',s,(px,py+3,0,(462 if i==0 else 494)-py)); ty=366 if i==0 else 348
        else: ty=(108 if i==1 else 100)+(20 if say else 0); part(X,'路上',s,(px,ty+4,0,py-ty-4))
        part(X,'路点',s,(px-4,py-4,8,8)); text(s,(px+10,ty,w,34),[para(run(q['题'],23,'绿','Bold'),ls=100)],'ctr'); text(s,(px+10,ty+36,w,th),[para(rich(q['文'],fs),ls=122)])
def road_ok(items): return 3<=len(items)<=4 and all(q['题'] and size(q['题'])<=6 and size(q['文'])<=(42,46,58,28)[i] for i,q in enumerate(items))
# ---------- 结构图
def link(s,X,x,y,h):
    e=part(X,'连线',s,(x,y,0,h)); [c.addprevious(parse_xml(f'<a:srgbClr xmlns:a="{NS}" val="{C["线"]}"/>')) or c.getparent().remove(c) for l in e.iter(A+'ln') for c in list(l.iter(A+'srgbClr',A+'schemeClr'))]
def tree(s,X,d,box):
    x,y,W,H=box; b=d['分支']; n=len(b); w=min(230,(W-14*(n-1))/n); x0=x+(W-n*w-14*(n-1))/2; deep=max(len(q['下']) for q in b); rh=min(52,H*.15); g1=min(56,H*.15); g2=26 if deep else 0; lh=min(40,(H-rh*2-g1-g2)/max(1,deep)-8) if deep else 0; tot=rh*2+g1+g2+deep*(lh+8); y+=max(0,(H-tot)/2)
    if deep and lh<20: raise ValueError('这页太挤，结构图放不下，把“结构”单独放一页')
    fr=min(24,rh*.5); rw=max(180,size(d['中心'])*fr+70); cx=x+W/2; label(s,X,'题签',d['中心'],(cx-rw/2,y,rw,rh),fr); ym=y+rh+g1/2; c=[x0+i*(w+14)+w/2 for i in range(n)]
    ln=lambda x1,y1,x2,y2: rect(s,(min(x1,x2)-.6,min(y1,y2)-.6,abs(x2-x1)+1.2,abs(y2-y1)+1.2),f'<a:solidFill><a:srgbClr val="{C["线"]}"/></a:solidFill>')
    ln(cx,y+rh,cx,ym); n>1 and ln(c[0],ym,c[-1],ym); fb=min([20,rh*.42]+[(w-20)/max(1,size(q['题'])) for q in b]); fl=min([17,lh*.5 or 17]+[(w-26)/max(1,size(z)) for q in b for z in q['下']])
    if fb<11 or fl<10.5: raise ValueError('结构图里的字太小看不清：'+('把“结构”单独放一页' if W<700 or H<330 else '每个名字压到 8 个字以内'))
    for a,q in zip(c,b):
        link(s,X,a,ym,y+rh+g1-ym); by=y+rh+g1; nowrap(part(X,'分支',s,(a-w/2+4,by,w-8,rh)),fb,q['题']) if X.has('分支') else label(s,X,'栏头' if X.has('栏头') else '题签',q['题'],(a-w/2+4,by,w-8,rh),fb); yy=by+rh+g2
        if q['下']: link(s,X,a,by+rh,g2-2); part(X,'题框',s,(a-w/2+4,yy-4,w-8,len(q['下'])*(lh+8)+4))
        for z in q['下']: text(s,(a-w/2+8,yy,w-16,lh+4),[para(rich(z,fl),'ctr',100)],'ctr'); yy+=lh+8
# ---------- 图表：PPT 原生，双击能改数
def num(v):
    m=re.fullmatch(r'\s*[¥￥约]?\s*([-+]?[\d,]+(?:\.\d+)?)\s*([^\d\s]*)\s*',re.sub('[－−]','-',str(v))) if re.search(r'\d',str(v)) else None; return (float(m[1].replace(',','')),m[2]) if m else None
_Y=r'(?:\d{4}年?|[12]\d年|去年|今年|明年|后年|前年|上年|本年)'; _N='[一二三四五六七八九十]'
TIME=re.compile(rf'(?:{_Y}|{_Y}?\s*(?:第?[一二三四1-4]季度?|[Qq][1-4]|[春夏秋冬][天季]?|[上下]半年|(?:\d{{1,2}}\s*[-~～—至]\s*)?\d{{1,2}}月[份底初]?|{_N}{{1,2}}月[份底初]?)|\d{{4}}[./-]\d{{1,2}}(?:[./-]\d{{1,2}})?|\d{{1,2}}月\d{{1,2}}[日号]|第(?:\d+|{_N}+)[周天月年季期次轮]|[上本下]个?(?:月|周|季度|期)|目标|计划|目前|现在|当前|之前|之后|以前|原来|后来|(?!.*\d0[前后]).*[前后])(?:目标|计划|预计|实际)?')
ist=lambda z:bool(TIME.fullmatch(str(z).strip()))   # 是不是时间：青年、第一车间这种不算
def when(z):   # 时间换成能比大小的数，认不出就是 None
    z=re.sub(r'(目标|计划|预计|实际)$','',str(z).strip())
    if not z or not ist(z): return None
    m=re.match(r'(\d{4})|([12]\d)年',z); y=int(m[1]) if m and m[1] else 2000+int(m[2]) if m else next((v for k,v in {'前年':-2,'去年':-1,'上年':-1,'今年':0,'本年':0,'明年':1,'后年':2}.items() if z.startswith(k)),None); r=re.sub(r'^(\d{4}年?[./-]?|[12]\d年|[前去上今本明后]年)','',z) if y is not None else z
    cn={c:i+1 for i,c in enumerate('一二三四五六七八九十')}; f=lambda v:int(v) if v.isdigit() else 10+cn.get(v[1:],0) if v[0]=='十' else cn.get(v[0],0)
    q=re.match(r'第?([一二三四1-4])季|[Qq]([1-4])',r); mo=re.search(r'(\d{1,2}|[一二三四五六七八九十]{1,2})(?:月|$)',r)
    s=f(q[1] or q[2])*3 if q else {'春':3,'夏':6,'秋':9,'冬':12}.get(r[:1]) if r[:1] in '春夏秋冬' and r else 3 if '上半年' in r else 9 if '下半年' in r else f(mo[1]) if mo else None
    if y is None and s is None: return (0,0,0) if re.search('前$|以前|原来',z) else (0,0,1) if re.search('后$|后来|现在|目前|当前',z) else None
    return (y if y is not None else 0,s or 0,int((re.search(r'月(\d{1,2})',r) or [0,0])[1]))
def chron(c):   # 1 从早到晚，-1 从晚到早，0 说不清
    q=[when(z) for z in c]
    if None in q or len({bool(z[0]>1900) for z in q})>1 or len(q)<3 and all(z[0]==0 and z[1] for z in q) and q[0]>q[-1]: return 0   # 只写 12月、1月 可能跨年，不当倒序
    return 1 if all(a<b for a,b in zip(q,q[1:])) else -1 if all(a>b for a,b in zip(q,q[1:])) else 0
PLAN=re.compile('目标|计划|预计|预算|标准|要求')
def ordered(c):   # 20、40、60mg/L，pH5、7、9，-10～30℃，1:1～1:5 这种本身有顺序，不能按大小重排；1号店、方案2 只是编号，不算
    if len(c)<3 or any(re.search(r'\d\s*(?:号|店|班|组|楼|车间|栋|#|线|队|部|科|街|路|村|校|区)|[\u4e00-\u9fff]\d+$',z) for z in c): return False
    q=[[float(v) for v in re.findall(r'(?<![\d.])-?\d+(?:\.\d+)?',re.sub('[－−]','-',z))] for z in c]; k=len(q[0])
    return k>0 and all(len(z)==k for z in q) and any(all(a[j]<b[j] for a,b in zip(q,q[1:])) or all(a[j]>b[j] for a,b in zip(q,q[1:])) for j in range(k))
def chart_spec(rows):
    if not isinstance(rows,list) or len(rows)<3 or any(not isinstance(r,list) or len(r)!=len(rows[0]) for r in rows) or not 2<=len(rows[0])<=4: raise ValueError('“图表”写成二维数组：第一行表头，下面至少两行，每行“名称,数值”，数值最多 3 列')
    if len(rows)>9: raise ValueError('图表最多 8 项')
    v=[[num(c) for c in r[1:]] for r in rows[1:]]
    if any(c is None for r in v for c in r): raise ValueError('“图表”的数值列只能写数字加单位，比如 "45%"、"12.5万"')
    if all(ist(r[0]) for r in rows[1:]) and chron([r[0] for r in rows[1:]])<0: rows=[rows[0]]+rows[:0:-1]; v=v[::-1]
    u=[{r[j][1] for r in v} for j in range(len(v[0]))]
    if len(set().union(*u))>1: raise ValueError('“图表”里的单位要一样，不一样的分成两个图或改用表格')
    c=[str(r[0]).strip() for r in rows[1:]]; seq=ordered(c)
    val=[[r[j][0] for r in v] for j in range(len(v[0]))]; unit=next(iter(u[0])); time=all(map(ist,c)); part_=len(val)==1 and unit=='%' and abs(sum(val[0])-100)<1.5 and len(c)<=5
    lo=min(map(min,val)); hi=max(map(max,val)); line=(seq or time) and lo>0 and (len(c)>=6 or len(c)>=4 and (lo>.6*hi or seq))   # 有顺序的多个点画折线，看得出走势
    return dict(c=c,v=val,h=[str(z) for z in rows[0][1:]],u=unit,k='环' if part_ else '线' if line else '柱' if time or seq or len(val)>1 or len(c)<=4 and max(map(size,c))<=5 else '条',time=time,点亮=next((z for z in c[::-1] if not PLAN.search(z)),'') if time and len(val)==1 and PLAN.search(c[-1]) else '')   # 最后一期是目标：点亮最近的实际数
def chart(s,X,d,box,cap,bare=False):
    from pptx.chart.data import CategoryChartData as CD; from pptx.enum.chart import XL_CHART_TYPE as T,XL_LEGEND_POSITION as LP,XL_LABEL_POSITION as LB; from pptx.util import Pt; from pptx.dml.color import RGBColor as RGB
    x,y,W,H=box; y0=y+14; h=H-14; cd=CD(); k=d['k']
    if bare: x,W,y0,h=x-12,W+24,y-22,H+30
    else: part(X,'题框',s,(x,y0,W,h)); t=cap or d['h'][0]; f=min(17,(W*.8-20)/size(t)); pw=min(W-16,max(size(t)*f+44,W*.42)); label(s,X,'题签',t,(x+(W-pw)/2,y0-15,pw,31),f)
    fmt='General'+(f'"{d["u"]}"' if d['u'] else ''); it=list(zip(d['c'],*d['v']))
    if all(float(v).is_integer() for q in d['v'] for v in q): fmt=fmt.replace('General','#,##0')
    if k=='条': it=sorted(it,key=lambda q:q[1])
    if k=='环': it=sorted(it,key=lambda q:-q[1])
    cd.categories=[q[0] for q in it]; [cd.add_series(n,[q[i+1] for q in it]) for i,n in enumerate(d['h'])]
    ink=RGB.from_string(C['字']); ff0='思源黑体 CN Medium' if C['字体']=='思源' else '微软雅黑'; bx=(x+12,y0+22,W*.5 if k=='环' else W-24,h-30); g=s.shapes.add_chart({'柱':T.COLUMN_CLUSTERED,'条':T.BAR_CLUSTERED,'环':T.DOUGHNUT,'线':T.LINE_MARKERS}[k],*map(pt,bx),cd); c=g.chart; uid[0]+=1; g._element[0].find(P+'cNvPr').set('id',str(uid[0])); fs=min(16,max(13,H/19)); c.font.size=Pt(fs); c.font.color.rgb=ink; c.font.name=ff0; c.has_title=False; m=len(d['v']); c.has_legend=m>1
    if m>1: c.legend.position=LP.TOP; c.legend.include_in_layout=False
    pl=c.plots[0]; col=lambda q,z:(q.format.fill.solid(),setattr(q.format.fill.fore_color,'rgb',RGB.from_string(z)))
    if k=='环':
        tint=C['环'][:len(it)]; se=pl.series[0]
        if d.get('点亮') in d['c']: hot=C['亮'] if C['亮'] in C['环'] else C['环'][1]; rest=[z for z in C['环'] if z!=hot]; tint=[hot if q[0]==d['点亮'] else rest.pop(0) for q in it]
        for i,z in enumerate(tint): q=se.points[i]; col(q,z); q.format.line.color.rgb=RGB.from_string(C['环缝']); q.format.line.width=Pt(2)
        for q in g.chart._chartSpace.iter('{http://schemas.openxmlformats.org/drawingml/2006/chart}holeSize'): q.set('val','58')
        lh=min(50,(h-40)/len(it)); lx=x+W*.53; ly=y0+16+(h-16-lh*len(it))/2; lw=W*.44; ff=min(19,lh*.42,(lw-24)/max(size(a)+size(fmtn(b,d['u']))*1.25+1.4 for a,b in it))
        for i,(a,b) in enumerate(it): rect(s,(lx,ly+i*lh+lh/2-6,12,12),f'<a:solidFill><a:srgbClr val="{tint[i]}"/></a:solidFill>'); text(s,(lx+22,ly+i*lh,lw-22,lh),[para(run(a+'  ',ff)+run(fmtn(b,d['u']),ff*1.2,w='Heavy'),ls=100)],'ctr')
        return
    va,ca=c.value_axis,c.category_axis; va.visible=False; va.has_major_gridlines=False; va.minimum_scale=min(0,min(min(q) for q in d['v'])*1.1); va.maximum_scale=max(max(q) for q in d['v'])*1.16 or 1; ca.format.line.color.rgb=RGB.from_string(C['轴']); ca.has_major_gridlines=False
    from pptx.enum.chart import XL_TICK_MARK as TM,XL_TICK_LABEL_POSITION as TP; ca.major_tick_mark=TM.NONE; ca.tick_label_position=TP.LOW
    if k=='线':
        lo=min(min(q) for q in d['v']); hi=max(max(q) for q in d['v']); sp=(hi-lo) or 1; va.minimum_scale=max(0,lo-sp*.45) if lo>=0 else lo-sp*.45; va.maximum_scale=hi+sp*.28; pl.has_data_labels=True; dl=pl.data_labels; dl.number_format=fmt; dl.number_format_is_linked=False; dl.position=LB.ABOVE; dl.show_value=True; dl.font.size=Pt(fs*1.05); dl.font.bold=True; dl.font.color.rgb=ink; dl.font.name=ff0
        from pptx.enum.chart import XL_MARKER_STYLE as MS
        for i,se in enumerate(pl.series):
            z=C['主'] if m==1 else C['系'][i]; se.smooth=False; se.format.line.color.rgb=RGB.from_string(z); se.format.line.width=Pt(3); se.marker.style=MS.CIRCLE; se.marker.size=9; mk=lambda q,z:(q.format.fill.solid(),setattr(q.format.fill.fore_color,'rgb',RGB.from_string(z)),setattr(q.format.line.color,'rgb',RGB.from_string(z))); mk(se.marker,z)
            if m==1: j=peak(d,[q[1] for q in it],it); q=se.points[j].marker; q.style=MS.CIRCLE; q.size=14; mk(q,C['亮'])
        return
    if k=='柱' and max(max(q) for q in d['v'])>0: va.maximum_scale=max(max(q) for q in d['v'])/(1-min(.45,fs*1.9/max(40,bx[3]-fs*2.2)))
    slot=((bx[2] if k=='柱' else bx[3]*.92)/len(it)); lw=max(size(fmtn(v,d['u'])) for q in d['v'] for v in q); th=min(46 if m==1 else max(30,lw*fs*1.2),slot*.76/m); pl.gap_width=int(max(40,min(500,(slot-th*m)/th*100))); pl.overlap=0 if m==1 else -8; pl.has_data_labels=True; dl=pl.data_labels; dl.number_format=fmt; dl.number_format_is_linked=False; dl.position=LB.OUTSIDE_END; dl.show_value=True; dl.font.size=Pt(fs*1.12 if m==1 else max(9,min(fs,th*.9/lw))); dl.font.bold=True; dl.font.color.rgb=ink; dl.font.name=ff0; pair=m==2 and all(map(ist,d['h']))
    for i,se in enumerate(pl.series):
        col(se,C['主'] if m==1 else (C['旧'],C['亮'])[i] if pair else C['系'][i]); se.invert_if_negative=False
        if m==1: q=se.points[peak(d,[q[1] for q in it],it)]; col(q,C['亮'])
def peak(d,vs,it=None):
    if d.get('点亮') in d['c'] and it: return [q[0] for q in it].index(d['点亮'])
    return len(vs)-1 if d['time'] else len(vs)-1-vs[::-1].index(max(vs))   # 按时间排的点亮最近一期，其余点亮最大的一项
def vs_ok(r):   # 三列、每行两个数单位一样：改造前后、我方和对方
    if len(r[0])!=3 or not 3<=len(r)<=6: return None
    v=[[num(c) for c in q[1:]] for q in r[1:]]; return v if all(a and b and a[1]==b[1] and a[0]>0 and b[0]>0 for a,b in v) and all(size(q[0])<=11 for q in r[1:]) else None
def star(h):   # 对比的两列谁是主角：按时间的是后一列，其余看哪一列是“我们”或封面题目里的东西
    q=chron(h)
    if q: return int(q>0)
    for f in(lambda z:re.search('实际|实测|完成|达成',z),lambda z:not PLAN.search(z),lambda z:re.search('后$|现在|目前|当前',z),lambda z:re.search('我|自研|自家|自有|本(?:店|公司|院|校|厂|村|社|队|组|方|品|文|方案|研究|项目|产品)',z),lambda z:len(z)>1 and z in C.get('题名',''),lambda z:re.search('新(?:版|品|店|款|线|方案|工艺|设备|系统|流程|模式|方法|产品|材料|配方|车间)$',z)):
        a,b=bool(f(h[0])),bool(f(h[1]))
        if a!=b: return int(b)
    return 1 if all(map(ist,h)) else 0
def versus(s,X,r,box):
    x,y,W,H=box; v=vs_ok(r); n=len(v); cw=max(170,max(size(q[0]) for q in r)*17+44); hh=min(84,(H-54)/n); top=y+(H-54-hh*n)/2; cx=x+W/2; mx=(W-cw)/2-112; T=[ist(z) for z in r[0][1:]]; st=star(r[0][1:]); col=(C['旧'],C['亮']) if st else (C['亮'],C['旧'])
    for k,z in enumerate(r[0][1:]):
        f=min(21,(mx+60)/size(z)); a=cx-cw/2-14-size(z)*f-24 if k==0 else cx+cw/2+14; rect(s,(a if k==0 else a,top+13,14,14),f'<a:solidFill><a:srgbClr val="{col[k]}"/></a:solidFill>'); text(s,(a+22,top,size(z)*f+20,40),[para(run(z,f,w='Bold'),ls=100)],'ctr')
    for i,((a,u),(b,_)) in enumerate(v):
        yy=top+54+i*hh; m=max(a,b); hb=min(30,hh*.44); label(s,X,'题签',r[i+1][0],(cx-cw/2,yy+hh/2-17,cw,34),17)
        for k,z in enumerate((a,b)):
            l=max(10,mx*z/m); bx=cx-cw/2-10-l if k==0 else cx+cw/2+10; g=[(0,col[k],45),(100,col[k],100)]; rect(s,(bx,yy+(hh-hb)/2,l,hb),grad(g if k else [(100-q,c,o) for q,c,o in reversed(g)],0)); f=min(25,hb*.95); win=k==st; tx=(bx-108,'r') if k==0 else (bx+l+8,'l'); text(s,(tx[0],yy,100,hh),[para(run(fmtn(z,u),f,'黄' if win else '白','Bold'),tx[1],100)],'ctr')
        if i<n-1: rect(s,(x+20,yy+hh,W-40,1),grad([(0,C['淡'],0),(50,C['淡'],45),(100,C['淡'],0)],0))
def insight(c):   # 图表旁边补一列增减，全是用表里的数算出来的
    def d(a,b):
        if c['u']=='%': return f'{b-a:+g}个点' if a!=b else None
        return f'{(b-a)/a*100:+.0f}%' if a>0 and b>=0 and round((b-a)/a*100) and abs((b-a)/a)<10 else None
    T=lambda z:all(map(ist,z)); o=[]
    if T(c['c']) and len(c['v'])==1: o=[(d(c['v'][0][0],c['v'][0][-1]),f'{c["c"][-1]}比{c["c"][0]}')]
    elif T(c['h']) and len(c['h'])>=2 and len(c['c'])<=4: o=[(d(c['v'][0][i],c['v'][-1][i]),f'{n}比{c["h"][0]}' if len(c['h'])==2 and not re.search(r'\d',''.join(c['h'])) else f'{n} {c["h"][0]}→{c["h"][-1]}') for i,n in enumerate(c['c'])]
    elif T(c['c']): o=[(d(v[0],v[-1]),f'{h}比{c["c"][0]}') for h,v in zip(c['h'],c['v'])]
    return [{'值':a,'名':b} for a,b in o] if o and all(a for a,_ in o) and all(size(b)<=11 for _,b in o) else []
def honor(s,X,t,box,hd=''):   # 桂冠围着一句话，放在证书旁边
    x,y,W,H=box; h=min(H*.8,300); w=h*65/123; cx=x+W/2; cy=y+H/2; iw=W-w*1.15; fs=28
    while lines(t,fs,iw)*fs*1.4>h*.62 and fs>15: fs-=1
    n=lines(t,fs,iw); iw=min(iw,max(size(t)*fs*1.1/n+fs*1.6,150))
    part(X,'桂左',s,(cx-iw/2-w*.78,cy-h/2,w,h)); part(X,'桂右',s,(cx+iw/2-w*.22,cy-h/2,w,h)); text(s,(cx-iw/2,cy-h/2,iw,h),([para(run(hd,min(28,iw/size(hd)*.95),'黄','Bold'),'ctr',120)] if hd else [])+[para(rich(t,fs,'Bold',1.1) if not hd else rich(t,fs*.8),'ctr',130)],'ctr')
def fmtn(v,u): return (f'{v:,.0f}' if float(v).is_integer() else f'{v:g}')+u
class Box:   # 图表、结构图、表格和图片一样参加排版
    main=True; at=''; lead=False; narrow=False
    def __init__(s,kind,data,cap,lo,r,hi): s.kind=kind; s.data=data; s.cap=cap; s.lo,s.r,s.hi=lo,r,hi; s.pics=[s]
# ---------- 图片说明的几种写法
def caption(s,X,cap,box,style):
    if not cap: return
    x,y,w,h=box
    if style=='斜签' and not X.has('斜签'): fs=min(17,(w*.8)/size(cap)); label(s,X,'斜条',cap,(x-10,y+h*.7,size(cap)*fs+56,fs*2),fs)
    elif style=='角签' and not X.has('角签折'): fs=min(15,(w*.85)/size(cap)); hh=fs*1.8; label(s,X,'角签',cap,(x,y+h-hh-12,size(cap)*fs+30,hh),fs)
    elif style=='斜签': fs=min(18,(w*.8)/size(cap)); hh=fs*2.1; ww=size(cap)*fs+88; part(X,'斜签',s,(x-30,y+h*.62-hh/2,ww,hh)); text(s,(x+18,y+h*.62-hh/2,size(cap)*fs+24,hh),[para(run(cap,fs,w='Bold'),'ctr',100)],'ctr')
    elif style=='角签': fs=min(16,(w*.85)/size(cap)); hh=fs*1.75; ww=size(cap)*fs+30; yy=y+h-hh-12; part(X,'角签折',s,(x-12,yy-12,12,12.5)); nowrap(part(X,'角签',s,(x-12,yy,ww,hh)),fs,cap)
    elif style=='上条': bar(s,X,cap,(x,y-40,w,34),min(19,w*.8/size(cap)))
    else: ribbon(s,X,cap,box,style=='短')
def people_side(s,X,ps,box,base):   # 头像在左、介绍在右，适合人少介绍长
    x,y,W,H=box; n=len(ps); c=1 if n<=2 else 2; r=-(-n//c)
    if c==1: x+=(W-760)/2; W=760
    w=(W-30*(c-1))/c; h=min(215,(H-18*(r-1))/r); y+=(H-r*h-18*(r-1))/2
    for i,q in enumerate(ps):
        m=min(c,n-i//c*c); cx=x+(W-m*w-30*(m-1))/2+(i%c)*(w+30); cy=y+i//c*(h+18); d=min(h*.98,w*.4); im=ImageOps.exif_transpose(Image.open(os.path.join(base,q['图']))).convert('RGBA'); cut=im.getchannel('A').getextrema()[0]<20; im=im.crop(im.getchannel('A').point(lambda v:255*(v>40)).getbbox()); im=ImageOps.fit(im,(420,470),Image.LANCZOS,centering=(.5,0)) if im.width/im.height<1.2 else ImageOps.fit(im,(420,470),Image.LANCZOS)
        M=Image.new('L',(420,470),0); g=ImageDraw.Draw(M); g.rounded_rectangle((40,70 if not cut else 0,380,440),70,fill=255); cut and g.rectangle((0,0,420,250),fill=255); z=Image.new('RGBA',(420,470),(0,0,0,0)); z.paste(im,(0,0),Image.composite(im.getchannel('A'),Image.new('L',(420,470),0),M)); buf=io.BytesIO(); z.save(buf,'PNG'); buf.seek(0)
        dw=d*.9; dh=dw*470/420; k0=1.25 if c==1 else 1; oy=cy+(h-dh)/2; part(X,'卡',s,(cx+dw*.5,cy+h*.08,w-dw*.5,h*.84)); part(X,'人框',s,(cx+dw*.06,oy+dh*.16,dw*.88,dh*.79)); e=part(X,'人图',s,(cx,oy,dw,dh)); [e.find(P+'spPr').remove(k) for k in list(e.find(P+'spPr')) if k.tag in(A+'custGeom',A+'prstGeom')]; xfrm(e).addnext(parse_xml(f'<a:prstGeom xmlns:a="{NS}" prst="rect"><a:avLst/></a:prstGeom>')); _,rid=s.part.get_or_add_image_part(buf); bf=e.find(P+'blipFill'); bf.find(A+'blip').set(R+'embed',rid); [bf.remove(k) for k in bf.findall(A+'srcRect')]
        tw=w-dw-44; fs=17*k0
        while lines(q['介绍'],fs,tw)*fs*1.34+54>h*.8 and fs>12: fs-=.5
        text(s,(cx+dw+20,cy+h*.1,tw,h*.8),[para(run(q['名'],22*k0,'绿','Bold')+(run('   '+q['职'],15*k0) if q['职'] else ''),ls=110)]+([para(rich(q['介绍'],fs),ls=125,sb=5)] if q['介绍'] else []),'ctr')
