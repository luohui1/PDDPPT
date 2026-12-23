"""一页放几块内容：程序按每块的多少算分区，再用真人稿的零件画出来。块：数字、图表、图、要点、表格、结构、图文对应"""
from skins import *
import parts as K
import functools
from PIL import ImageEnhance
ICON=json.load(open(D+'/图标.json',encoding='utf-8'))
# ---------- 图标：按标题里的词自动配，AI 不用管
SPARE=['Lightbulb','Target','Star','PuzzlePiece','Flag','CheckCircle','Path','ChartBar']
def icon_of(t,used=()):
    best=max(((len(w)*(1.6 if t.startswith(w) or t.endswith(w) else 1)-(2.5 if k in used else 0),k) for k,v in ICON.items() for w in v['词'] if w in t),default=(0,''))
    return best[1] if best[0]>0 else next((k for k in SPARE if k not in used),SPARE[0])
def icons_for(ts):
    out=[]
    for t in ts: out.append(icon_of(t,out))
    return out
def glyph(s,k,box,fill):
    uid[0]+=1; x,y,w,h=map(pt,box); s.shapes._spTree.append(parse_xml(f'<p:sp xmlns:p="{P[1:-1]}" xmlns:a="{NS}"><p:nvSpPr><p:cNvPr id="{uid[0]}" name="图标 {uid[0]}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="25600" h="25600">{ICON[k]["形"]}</a:path></a:pathLst></a:custGeom>{fill}<a:ln><a:noFill/></a:ln></p:spPr></p:sp>'))
def lin(a,b,ang=0): return f'<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="{a}"/></a:gs><a:gs pos="100000"><a:srgbClr val="{b}"/></a:gs></a:gsLst><a:lin ang="{ang*60000}" scaled="0"/></a:gradFill>'
def tone(): return C.get('调',(C['主'],C['线']))
def shape(s,box,fill,geo='rect',ln=None,lw=1,adj=None,shadow=None):
    uid[0]+=1; x,y,w,h=map(pt,box); sh=f'<a:effectLst><a:outerShdw blurRad="{pt(shadow[0])}" dist="{pt(abs(shadow[1]))}" dir="{5400000 if shadow[1]>=0 else 16200000}" algn="t"><a:srgbClr val="{shadow[2]}"><a:alpha val="{shadow[3]*1000}"/></a:srgbClr></a:outerShdw></a:effectLst>' if shadow else ''
    s.shapes._spTree.append(parse_xml(f'<p:sp xmlns:p="{P[1:-1]}" xmlns:a="{NS}"><p:nvSpPr><p:cNvPr id="{uid[0]}" name="底 {uid[0]}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="{geo}"><a:avLst>{f"""<a:gd name="adj" fmla="val {adj}"/>""" if adj is not None else ""}</a:avLst></a:prstGeom>{fill}<a:ln w="{pt(lw)}">{ln or "<a:noFill/>"}</a:ln>{sh}</p:spPr></p:sp>'))
def badge(s,X,k,cx,cy,d):   # 渐变圆底加图标，外面一圈细线
    a,b=tone(); shape(s,(cx-d/2-3,cy-d/2-3,d+6,d+6),'<a:noFill/>','ellipse',f'<a:solidFill><a:srgbClr val="{C["线"]}"><a:alpha val="45000"/></a:srgbClr></a:solidFill>',.9)
    shape(s,(cx-d/2,cy-d/2,d,d),lin(a,b,60),'ellipse',shadow=(6,2,a,35)); g=d*.56
    if len(k)<=2: text(s,(cx-d/2,cy-d/2,d,d),[para(run(k,d*.46,'反','Bold'),'ctr',100)],'ctr')
    else: glyph(s,k,(cx-g/2,cy-g/2,g,g),SOLID('FFFFFF'))
def bare(X,role,s,box):   # 只要底板，零件自带的字清空
    e=part(X,role,s,box); [setattr(t,'text','') for t in e.iter(A+'t')]; return e
def orphan(t,fs,cw):   # 最后一行只剩一两个字
    n=lines(t,fs,cw); return n>1 and size(t)*fs*1.02-(n-1)*cw<2.3*fs
def even(t,fs,cw):   # 居中的多行字：把框收窄，让各行差不多长
    n=lines(t,fs,cw); return cw if n<2 else min(cw,size(t)*fs*1.02/n+fs*1.3)
def big(v,fs,col='黄'):   # 大数字：数和单位分开
    a,b=nv(v); return run(a,fs,col,'Heavy')+(run(b,fs*.52,'白','Bold') if b else '')
wid=lambda v,fs:(wd(nv(v)[0])+size(nv(v)[1])*.54)*fs
# ---------- 框：每套风格自己的样子
def frame(s,X,box,title='',k=0,plain=False):   # 返回里面能放东西的范围
    x,y,w,h=box
    if X.auto: import mix; return mix.frame(s,X,box,title,k,plain)
    if X.has('座框'):
        if title and not plain and h>=150:   # 立体底座，标题写在底座上
            q=min(20,w*.05); bh=28; part(X,'座梯',s,(x,y+h-bh-min(46,h*.2),w,min(48,h*.2+2))); part(X,'座框',s,(x+q,y,w-2*q,h-4)); part(X,'座带',s,(x,y+h-bh,w,bh)); text(s,(x+8,y+h-bh,w-16,bh),[para(run(title,min(16,(w-24)/size(title)),'反','Bold'),'ctr',100)],'ctr'); return x+q+12,y+10,w-2*q-24,h-bh-16
        f1,f2,f3,f4=C.get('框',('35B6DC','A5EFE6','F1FBFD','5AAFC4')); shape(s,box,lin('FFFFFF',f3,90),'roundRect',lin(f1,f2,45),1.3,3600,(9,3,f4,26))
        if title: part(X,'花左',s,(x+12,y+14,24,11)); text(s,(x+42,y+6,w-52,28),[para(run(title,min(17,(w-56)/size(title)),'绿','Bold'),ls=100)],'ctr'); return x+14,y+38,w-28,h-48
        return x+14,y+12,w-28,h-24
    if X.has('剪框'):
        if title and not plain and h>=150 and k%2==0 and w<=560:   # 悬浮屏，标题签压在下沿
            part(X,'屏',s,(x,y,w,h-14)); t=min(16,(w*.62)/size(title)); lw=max(w*.42,size(title)*t+56); part(X,'屏签',s,(x+(w-lw)/2,y+h-30,lw,30)); text(s,(x+(w-lw)/2,y+h-30,lw,30),[para(run(title,t,'反','Bold'),'ctr',100)],'ctr'); return x+16,y+16,w-32,h-52
        part(X,'顶框',s,box)
        if title: t=min(17,(w*.7)/size(title)); lw=size(title)*t+52; part(X,'五边',s,(x,y+8,lw,30)); part(X,'五光',s,(x-8,y+6,lw+10,52)); text(s,(x+14,y+8,lw-34,30),[para(run(title,t,'反','Bold'),ls=100)],'ctr'); return x+18,y+46,w-36,h-58
        return x+18,y+14,w-36,h-28
    tk=lambda q:shape(s,q,lin('FFFFFF','EFF4FC',90),'roundRect',SOLID('9DB6DF'),1,1800,(8,3,'31589D',22)) if X.name=='学术蓝' else part(X,'题框',s,q)
    if title: tk((x,y+14,w,h-14)); f=min(17,(w*.8-20)/size(title)); lw=min(w-16,max(size(title)*f+44,w*.42)); label(s,X,'题签',title,(x+(w-lw)/2,y,lw,31),f); return x+14,y+36,w-28,h-46
    tk(box); return x+14,y+12,w-28,h-24
# ---------- 块
class Blk:
    kind=''; wt=1; main=False
    def fit(q,w,h): return -9,None
class NumB(Blk):
    kind='数字'; hero=False
    def __init__(q,ns): q.d=ns; q.ic=icons_for([z['名'] for z in ns])
    def fit(q,w,h):
        n=len(q.d); best=(-9,None); nw=max(size(z['名']) for z in q.d)
        for c in sorted({1,2,n}):
            r=-(-n//c)
            if c>n or r*c-n>1: continue
            cw,ch=w/c,h/r; fs=min(44,(cw-26)/max(wid(z['值'],1) for z in q.d),ch*.42); lf=min(16,(cw-20)/nw)
            if cw<112 or ch<66 or fs<20 or lf<11.5: continue
            sc=min(1,fs/36)*.8+.25-.5*max(0,(ch-150)/120)-.35*max(0,(cw-270)/200)-(.14 if r*c!=n else 0)+(.3 if q.hero and r==1 and w>Q[2]*.9 else 0)
            if sc>best[0]: best=(sc,(c,r,fs,lf))
        return best
    def draw(q,s,X,box,plan,k):
        x,y,w,h=box; c,r,fs,lf=plan; n=len(q.d); cw,ch=w/c,h/r; light=C['浅']
        band=q.hero and light and r==1 and w>Q[2]*.9
        if band:   # 整条深色带，白字金数
            c1,c2=C.get('带',('2B57A5','4C7FD0')); shape(s,box,lin(c1,c2),'roundRect',adj=9000,shadow=(10,4,c1,40)); g=min(66,h*.62)
            for i,z in enumerate(q.d):
                a=x+i*cw; mid=a+cw/2; f2=min(50,h*.4,(cw-g-46)/wid(z['值'],1)); tw=max(wid(z['值'],f2),size(z['名'])*lf)+8; L=mid-(g+16+tw)/2; cx=L+g/2; cy=y+h/2
                shape(s,(cx-g/2,cy-g/2,g,g),SOLID('FFFFFF').replace('/></a:solidFill>','><a:alpha val="16000"/></a:srgbClr></a:solidFill>'),'ellipse','<a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="60000"/></a:srgbClr></a:solidFill>',1); glyph(s,q.ic[i],(cx-g*.27,cy-g*.27,g*.54,g*.54),SOLID('FFFFFF')); t=y+(h-f2*1.18-lf*1.5)/2; n_,u_=nv(z['值']); hot=lambda r_:r_.replace(FILL('反'),SOLID('FFE9A6'))
                text(s,(L+g+16,t,tw+30,f2*1.18),[para(hot(run(n_,f2,'反','Heavy'))+(run(u_,f2*.5,'反','Bold') if u_ else ''),ls=100)],'ctr'); text(s,(L+g+16,t+f2*1.18,tw+30,lf*1.6),[para(run(z['名'],lf,'反','Bold'),ls=100)],'ctr')
                if i: rect(s,(a-.5,y+h*.22,1,h*.56),grad([(0,'FFFFFF',0),(50,'FFFFFF',70),(100,'FFFFFF',0)],90))
            return
        if X.has('波台') : frame(s,X,box)
        elif X.has('剪框'): (r>1 and c==1 and ch>=128) or part(X,'顶框',s,box)
        else: part(X,'卡',s,box)
        for i,z in enumerate(q.d):
            row=i//c; m=min(c,n-row*c); a=x+(w-m*cw)/2+(i%c)*cw; b=y+row*ch; tot=fs*1.18+lf*1.5; ic=ch-tot>=52; tot+=40 if ic else 0; t=b+(ch-tot)/2; mid=a+cw/2
            if X.has('光台') and ch>=128 and c==1:   # 六边形光台，数字立在光里
                gw=min(cw*1.04,ch*1.32); part(X,'光柱',s,(mid-gw*.47,b+2,gw*.94,ch-2)); part(X,'光台',s,(mid-gw/2,b+ch*.02,gw,ch*.96)); fs2=min(fs,gw*.62/wid(z['值'],1)); text(s,(a,b+ch*.16,cw,fs2*1.2),[para(big(z['值'],fs2),'ctr',100)],'ctr'); text(s,(a,b+ch*.16+fs2*1.2,cw,lf*1.6),[para(run(z['名'],min(lf,gw*.6/size(z['名'])),w='Bold'),'ctr',100)],'ctr'); continue
            if ic: badge(s,X,q.ic[i],mid,t+17,30); t+=40
            if X.has('波台'): e=min(cw*.92,wid(z['值'],fs)+70); part(X,'波台',s,(mid-e/2,t+fs*.42,e,e*.215+lf*.7))
            elif X.has('小梯'): e=min(cw*.94,max(wid(z['值'],fs),size(z['名'])*lf)+60); part(X,'小梯',s,(mid-e/2,t+fs*1.16,e,lf*1.75))
            text(s,(a,t,cw,fs*1.18),[para(big(z['值'],fs),'ctr',100)],'ctr'); text(s,(a,t+fs*1.18,cw,lf*1.6),[para(run(z['名'],lf,w='Bold'),'ctr',100)],'ctr')
            if i%c and not X.has('波台'): vline(s,X,a,b+ch*.2,ch*.6)
def growth(d):   # 一列、有时间或本身有顺序、一路涨或一路跌：标出总变化
    v=d['v'][0]
    if len(d['v'])>1 or not(d['time'] or ordered(d['c'])) or K.PLAN.search(d['c'][-1]) or len(v)<2 or min(v)<=0: return None
    up=all(a<=b for a,b in zip(v,v[1:])) and v[-1]>v[0]; dn=all(a>=b for a,b in zip(v,v[1:])) and v[-1]<v[0]
    if not(up or dn): return None
    g=lambda z:f'{z:.1f}'.rstrip('0').rstrip('.')
    pc=d['u'] in('%','‰') or not d['u'] and max(v)<=100 and re.search('[%％率]|占比|比例|满意度',d['说明']+''.join(d['h']))
    return ('提高' if up else '下降')+(g(abs(v[-1]-v[0]))+'个点' if pc else g(abs(v[-1]/v[0]-1)*100)+'%'),up
class ChartB(Blk):
    kind='图表'; main=True
    def __init__(q,d): q.d=d; q.g=growth(d) if d['k'] in('柱','线') else None
    def fit(q,w,h):
        n=len(q.d['c']); m=len(q.d['v']); mw=300 if q.d['k']=='环' else max(200,n*(44+22*(m-1))+50); mh=max(180,n*30+80) if q.d['k']=='条' else 190 if q.g else 175
        if w<mw or h<mh: return -9,None
        r=w/h; return .72+.9*min(.42,w*h/Q[0])-.35*max(0,1.05-r)-.3*max(0,r-2.3),1
    def draw(q,s,X,box,plan,k):
        i=frame(s,X,box,q.d['说明'] or q.d['h'][0],k); n0=len(s.shapes._spTree); x,y,w,h=i
        if q.g: y+=20; h-=20
        chart(s,X,q.d,(x,y,w,h),'',True); a,b=tone()
        gf=s.shapes._spTree[-1] if s.shapes._spTree[-1].tag==P+'graphicFrame' else None
        if gf is not None: cjk(s,gf); snug(s,gf,w,q.d); q.d['k'] in('柱','条') and polish(s,gf,q.d['k'])
        if q.g:
            t,up=q.g; tw=size(t)*14+44; bx=x+4 if up else x+w-tw-4; shape(s,(bx,i[1]-2,tw,26),lin(*((C['亮'],C.get('亮2',C['亮'])) if not C['浅'] else ('E0701E','F3A03C'))),'roundRect',adj=50000); glyph(s,'ChartLineUp' if up else 'ChartLineDown',(bx+10,i[1]+3,16,16),SOLID('FFFFFF' if C['浅'] else '0A1F5C')); text(s,(bx+28,i[1]-2,tw-34,26),[para(run(t,14,'反','Bold').replace(FILL('反'),SOLID('FFFFFF' if C['浅'] else '0A1F5C')).replace(SH0,''),'ctr',100)],'ctr')
def cjk(s,gf):   # 图表里的中文字体也写死，不跟着底稿的主题走
    root=s.part.related_part(next(e.get(R+'id') for e in gf.iter() if e.get(R+'id')))._element
    for l in list(root.iter(A+'latin')):
        if l.getnext() is None or l.getnext().tag!=A+'ea': l.addnext(l.makeelement(A+'ea',{'typeface':l.get('typeface')}))
def snug(s,gf,w,d):   # 柱顶的数不折行：关掉自动换行，窄图再缩一点字
    root=s.part.related_part(next(e.get(R+'id') for e in gf.iter() if e.get(R+'id')))._element; CN='{http://schemas.openxmlformats.org/drawingml/2006/chart}'; L=max(size(fmtn(v,d['u'])) for q in d['v'] for v in q)
    for dl in root.iter(CN+'dLbls'):
        for b in dl.iter(A+'bodyPr'): b.set('wrap','none'); [b.set(k,'0') for k in('lIns','rIns')]
        for p in dl.iter(A+'defRPr'):
            z=int(p.get('sz') or 1600); p.set('sz',str(int(max(1100,min(z,w*.19/L*100)))))
def polish(s,gf,kind):   # 柱子上渐变
    from pptx.chart.chart import Chart
    rid=next(e.get(R+'id') for e in gf.iter() if e.get(R+'id')); root=s.part.related_part(rid)._element; CN='{http://schemas.openxmlformats.org/drawingml/2006/chart}'
    for sp in list(root.iter(CN+'spPr')):
        if sp.getparent().tag not in(CN+'ser',CN+'dPt'): continue
        f=sp.find(A+'solidFill')
        if f is None: continue
        c=f[0].get('val'); r=[int(c[i:i+2],16) for i in(0,2,4)]; mix=lambda k,t:''.join(f'{round(v+(t-v)*k):02X}' for v in r); lt=mix(.16,255) if C.get('题体') else mix(.42,255) if C['浅'] else mix(.34,255); dk=mix(.22,0) if C.get('题体') else c if C['浅'] else mix(.12,0)
        sp.replace(f,parse_xml(lin(*((lt,dk,90) if kind=='柱' else (dk,lt,0))).replace('<a:gradFill>',f'<a:gradFill xmlns:a="{NS}">',1)))
class PicB(Blk):
    kind='图'; main=True
    def __init__(q,ts,order): q.ts=ts; q.o=order; q.memo={}
    def fit(q,w,h):
        if w<150 or h<110 or w*h/len(q.ts)<13000: return -9,None
        z=(round(w/8),round(h/8))
        if z not in q.memo: sc,o=pack(q.ts,w,h,deep=len(q.ts)<6,order=q.o); q.memo[z]=(-9,None) if any(min(b[2],b[3])<70 for _,b in o) else (min(1,sc)*.8+.75*min(.42,sum(b[2]*b[3] for _,b in o)/Q[0]),1)
        return q.memo[z]
    def draw(q,s,X,box,plan,k):
        x,y,w,h=box; _,o=pack(q.ts,w,h,deep=len(q.ts)<6,order=q.o)
        for i,(t,(a,b,c,d)) in enumerate(o): tile(s,X,t,(x+a,y+b,c,d),k+i)
def tile(s,X,t,box,k=0):
    x,y,w,h=box
    if t.kind!='照片' or w<150 or h<110: return draw_tile(s,X,t,box,False,X.c['图说0'])
    p=t.pics[0]
    if X.has('座框') and w>=210 and h>=170 and t.cap: i=frame(s,X,box,t.cap); photo(s,X,p,(i[0]-4,i[1]-2,i[2]+8,i[3]+4),line=False); return
    if X.has('屏') and w>=200 and h>=150 and t.cap: part(X,'屏',s,(x,y,w,h-13)); photo(s,X,p,(x+11,y+11,w-22,h-36),line=False); f=min(15,w*.6/size(t.cap)); lw=max(w*.44,size(t.cap)*f+50); part(X,'屏签',s,(x+(w-lw)/2,y+h-29,lw,29)); text(s,(x+(w-lw)/2,y+h-29,lw,29),[para(run(t.cap,f,'反','Bold'),'ctr',100)],'ctr'); return
    draw_tile(s,X,t,box,False,X.c['图说0'])
class TextB(Blk):
    kind='要点'; fill=False
    def __init__(q,it,order):
        if any(z['题'] and z['文'] for z in it) and not all(z['题'] for z in it): it=[{'题':'','文':z['题']+'：'+z['文'] if z['题'] and z['文'] else z['题'] or z['文']} for z in it]
        q.d=it; q.o=order; q.ic=icons_for([(z['题'] or '')+(z['文'] if not z['题'] else '') for z in it]); q.time=order and all(z['题'] and re.search(r'[年月季日周度]|阶段|期',z['题']) for z in it)
    def fit(q,w,h): p=q.plans(w,h); return (p[0][0],p) if p else (-9,None)
    @functools.lru_cache(None)
    def plans(q,w,h):
        it=q.d; n=len(it); out=[]; T=all(z['题'] for z in it); F=[z for z in it if z['文']]; W0=lambda fs,cw:max((lines(z['文'],fs,cw)*fs*1.32 for z in F),default=0)
        val=lambda fs,need:(min(fs,18)/17)-.62*max(0,.74-need/h)
        if T and F:
            cw=(w-(n-1)*(26 if q.o else 14))/n
            got=0
            if n<=5 and cw>=140 and h>=112:   # 竖卡：头上图标加标题
                for f2 in range(44 if q.fill else 38,25,-1):
                    fs=f2/2; need=W0(fs,cw-30)+(74 if h>=165 else 56)
                    if need<=h and max(size(z['题']) for z in it)*15<=cw-(16 if h>=165 else 44):
                        out.append((val(fs,need)+.12+(.06 if q.o else 0)-.12*sum(orphan(z['文'],fs,cw-30) for z in F)-(.35 if cw>300 else 0),'竖卡',fs,need)); got+=1
                        if got>4: break
            if q.time and n<=6 and cw>=104 and h>=104:   # 一条横轴
                got=0
                for f2 in range(42 if q.fill else 34,24,-1):
                    fs=f2/2; need=W0(fs,cw-8)+78
                    if need<=h:
                        out.append((val(fs,need)+.22+fs/1000,'横轴',fs,need)); got+=1
                        if got>7: break
            for c in(1,2):
                if c>n or w/c<190 or c==2 and n==3 and w<620: continue
                r=-(-n//c); cw=(w-28-(c-1)*22)/c-(76 if q.fill else 58)
                for f2 in range(46 if q.fill else 40,25,-1):
                    fs=f2/2; hh=max(48,W0(fs,cw)+fs*1.6); need=r*hh+(r-1)*20+30
                    if need<=h: out.append((val(fs,need)-(.18 if cw/fs>40 else 0)-(.22 if c==1 and max(size(z['文']) for z in F)*fs<cw*.5 else 0)-(.4 if r*c!=n else 0)+(.04 if c==1 else 0),'图标行' if c==1 else '图标格',fs,need)); break
        else:
            for c in range(1,min(n,3)+1):
                r=-(-n//c); cw=(w-(c-1)*14)/c; L=max(size(z['题'] or z['文']) for z in it)
                for f2 in range(40,25,-1):
                    fs=f2/2; m=max(1,math.ceil(L*fs*1.04/(cw-66))); hh=max(44,m*fs*1.3+18); need=r*hh+(r-1)*12
                    if need<=h and m<=3: out.append((val(fs,need)-(.12 if c==1 and cw/fs>38 else 0),'条列',fs,need,c,hh)); break
        return tuple(sorted(out,key=lambda z:-z[0]))
    def draw(q,s,X,box,plan,k):
        x,y,w,h=box; it=q.d; n=len(it); M=Q[1]; p=max(plan,key=lambda z:z[0]-M.pen(z[1])*.5); M.now.append(p[1]); _,way,fs,need=p[:4]; no=[str(i+1) for i in range(n)] if q.o else q.ic
        if way=='竖卡':
            g=26 if q.o else 14; cw=(w-(n-1)*g)/n; tall=h>=165; H=h if q.fill else min(h,max(need*1.18,h if h<need*1.9 else need*1.6)); y+=(h-H)/2
            for i,z in enumerate(it):
                a=x+i*(cw+g); tf=min(19 if tall else 17,(cw-(16 if tall else 46))/size(z['题']))
                if X.has('柱框'):
                    ch=62 if tall else 42; part(X,'柱框',s,(a,y,cw,H)); part(X,'柱头',s,(a,y,cw,ch)); part(X,'柱脚',s,(a,y+H-9,cw,9))
                elif X.has('屏下'):
                    ch=62 if tall else 42; part(X,'人底',s,(a,y+(17 if tall else 0),cw,H-(17 if tall else 0))); rect(s,(a+14,y+ch+4,cw-28,1),grad([(0,C['线'],0),(50,C['线'],90),(100,C['线'],0)],0))
                else: ch=62 if tall else 42; part(X,'题框',s,(a,y,cw,H)); bare(X,'题签' if X.name=='青山绿' or not X.has('栏头') else '栏头',s,(a,y,cw,ch))
                if tall:
                    if X.has('柱框') or not X.has('屏下'): glyph(s,no[i],(a+cw/2-12,y+6,24,24),SOLID('FFFFFF')) if not q.o else text(s,(a,y+4,cw,28),[para(run(no[i],20,'反','Heavy'),'ctr',100)],'ctr'); text(s,(a,y+31,cw,28),[para(run(z['题'],tf,'反','Bold'),'ctr',100)],'ctr')
                    else: badge(s,X,no[i],a+cw/2,y+17,34); text(s,(a,y+36,cw,28),[para(run(z['题'],tf,'绿','Bold'),'ctr',100)],'ctr')
                else: iw=size(z['题'])*tf+28; b=a+(cw-iw)/2; f=X.has('柱框') or not X.has('屏下'); (glyph(s,no[i],(b,y+11,20,20),SOLID('FFFFFF') if f else C['题']) if not q.o else text(s,(b,y+8,20,26),[para(run(no[i],18,'反' if f else '黄','Heavy'),'ctr',100)],'ctr')); text(s,(b+26,y+8,iw,26),[para(run(z['题'],tf,'反' if f else '绿','Bold'),ls=100)],'ctr')
                wm=min(cw*.4,(H-ch-14-lines(z['文'],fs,cw-30)*fs*1.32)*(.52 if q.fill else .8))
                if wm>46: glyph(s,q.ic[i],(a+cw-wm-8,y+H-wm-12,wm,wm),f'<a:solidFill><a:srgbClr val="{C["线"]}"><a:alpha val="{11000 if C["浅"] else 16000}"/></a:srgbClr></a:solidFill>')
                text(s,(a+15,y+ch+6,cw-30,H-ch-18),[para(rich(z['文'],fs),'l' if lines(z['文'],fs,cw-30)>1 else 'ctr',124)],'ctr')
                if q.o and i<n-1: arrow(s,X,a+cw+g/2,y+H*.5,30,22)
        elif way=='横轴':
            H=min(h,need*2) if q.fill else min(h,need*1.16); y+=(h-H)/2; X.has('剪框') and part(X,'剪框',s,(x,y,w,H)); (not X.has('剪框')) and frame(s,X,(x,y,w,H)); cw=(w-28)/n; dy=max(0,H-need*1.16)*.42; ly=y+52+dy; a,b=tone(); shape(s,(x+16,ly-1.5,w-32,3),lin(a,b),'rightArrow' if 0 else 'rect')
            for i,z in enumerate(it):
                cx=x+14+cw*(i+.5); lw=min(cw-8,size(z['题'])*15+26); label(s,X,'题签' if not X.has('屏签') else '屏签',z['题'],(cx-lw/2,y+12+dy*.8,lw,26),min(15,(lw-16)/size(z['题'])))
                if X.has('星点'): part(X,'星点',s,(cx-24,ly-24,48,48))
                else: shape(s,(cx-7,ly-7,14,14),SOLID('FFFFFF'),'ellipse',SOLID(a),2); shape(s,(cx-3.5,ly-3.5,7,7),SOLID(C['亮']),'ellipse')
                c3=lines(z['文'],fs,cw-8)<3; e=even(z['文'],fs,cw-8) if c3 else cw-8; text(s,(cx-e/2,ly+14,e,y+H-ly-18),[para(rich(z['文'],fs),'ctr' if c3 else 'l',122)])
        elif way in('图标行','图标格'):
            c=1 if way=='图标行' else 2; r=-(-n//c); H=h if q.fill else min(h,max(need*1.3,h if h<need*2.3 else 0)); y+=(h-H)/2; a,b,W,H1=frame(s,X,(x,y,w,H)); cw=(W-(c-1)*22)/c; rh=H1/r; bd=min(56,max(38,rh*.42)) if q.fill else 38
            for i,z in enumerate(it):
                cx,cy=a+i%c*(cw+22),b+i//c*rh; badge(s,X,no[i],cx+3+bd/2,cy+rh/2,bd); text(s,(cx+bd+18,cy,cw-bd-18,rh),([para(run(z['题'],fs+2,'绿','Bold'),ls=108)] if z['题'] else [])+([para(rich(z['文'],fs),ls=122,sb=1)] if z['文'] else []),'ctr')
                if i//c: rect(s,(cx+4,cy,cw-8,1),grad([(0,C['线'],55),(100,C['线'],5)],0))
        else:
            c,hh=p[4:]; r=-(-n//c); g=min(18,(h-r*hh)/max(1,r-1)) if r>1 else 0; add=min(14,max(0,(h-r*hh-(r-1)*g)/r)); hh+=add; y+=max(0,(h-r*hh-(r-1)*g)/2); cw=(w-(c-1)*14)/c
            for i,z in enumerate(it):
                m=min(c,n-i//c*c); a=x+(w-m*cw-(m-1)*14)/2+i%c*(cw+14); b=y+i//c*(hh+g)
                if X.has('座框'): f1,f2,f3,f4=C.get('框',('35B6DC','A5EFE6','E9F8FB','5AAFC4')); shape(s,(a,b,cw,hh),lin('FFFFFF',f3),'roundRect',lin(f1,f2,0),1.2,16000,(7,2,f4,24))
                elif X.has('屏下'): shape(s,(a,b,cw,hh),grad([(0,'1C5FE0',80),(100,'0B2A7A',35)],0),'roundRect',lin('6FE3FF','1C4FC0',0),1,12000)
                else: part(X,'题框',s,(a,b,cw,hh))
                badge(s,X,no[i],a+27,b+hh/2,min(34,hh-12)); text(s,(a+54,b,cw-62,hh),[para(rich(z['题'] or z['文'],fs,'Bold'),ls=116)],'ctr')
class PairB(Blk):   # 一张图配一条字
    kind='图文'; main=True
    def __init__(q,ps,it,order): q.p=ps; q.d=it; q.o=order
    @functools.lru_cache(None)
    def fit(q,w,h):
        n=len(q.d); g=26 if q.o else 16; cw=(w-(n-1)*g)/n
        if cw<150 or h<210: return -9,None
        for f2 in range(36,25,-1):
            fs=f2/2; need=max(lines(z['文'],fs,cw-32)*fs*1.32 for z in q.d)+12; ph=h-need-44
            if ph>=max(100,cw*.42): return min(fs,17)/17+.45*min(1,w*h/Q[0]),(fs,need,min(ph,cw/1.15))
        return -9,None
    def draw(q,s,X,box,plan,k):
        x,y,w,h=box; fs,need,ph=plan; n=len(q.d); g=26 if q.o else 16; cw=(w-(n-1)*g)/n; H=min(h,ph+need+48); y+=(h-H)/2
        for i,(p,z) in enumerate(zip(q.p,q.d)):
            a=x+i*(cw+g); t=(f'{i+1}  ' if q.o else '')+(z['题'] or p.cap); cap=p.cap; p.cap=''
            if X.has('柱框'): part(X,'柱框',s,(a,y,cw,H)); part(X,'柱脚',s,(a,y+H-9,cw,9)); put(s,X,p,(a+8,y+8,cw-16,ph),line=False)
            elif X.has('屏'): part(X,'屏下',s,(a,y+ph-6,cw,H-ph+6)); part(X,'屏',s,(a,y,cw,ph+4)); put(s,X,p,(a+10,y+9,cw-20,ph-16),line=False)
            else: part(X,'题框',s,(a,y,cw,H)); put(s,X,p,(a+8,y+8,cw-16,ph))
            p.cap=cap
            if t: tf=min(17,(cw*.84-26)/size(t)); lw=max(cw*.62,size(t)*tf+44); label(s,X,'屏签' if X.has('屏签') else '题签',t,(a+(cw-lw)/2,y+ph-10,lw,30),tf)
            text(s,(a+16,y+ph+24,cw-32,H-ph-34),[para(rich(z['文'],fs),'l' if lines(z['文'],fs,cw-32)>1 else 'ctr',124)],'ctr')
            if q.o and i<n-1: arrow(s,X,a+cw+g/2,y+H*.42,34,26)
class TableB(Blk):
    kind='表格'; main=True
    def __init__(q,d): q.d=d; q.vs=bool(vs_ok(d))
    def fit(q,w,h):
        n=len(q.d); tot=sum(max(4,max(size(str(r[j])) for r in q.d)) for j in range(len(q.d[0])))
        if q.vs and (w>=640 and (h-78)/(n-1)>=46 or w>=350 and (h-52)/(n-1)>=34): return .95+.5*min(.45,w*h/Q[0])-.3*max(0,(h-54)/(n-1)-74)/40,'宽比' if w>=640 and (h-78)/(n-1)>=46 else '比'
        rh=h/n; fs=min(20,rh*.44,(w-len(q.d[0])*24)/tot); return (min(fs,17)/17+.3*min(.4,w*h/Q[0])-max(0,rh-50)/90,'表') if fs>=11.5 else (-9,None)
    def draw(q,s,X,box,plan,k):
        if plan!='表': (rows3 if plan=='比' else versus)(s,X,q.d,frame(s,X,box)); return
        draw_table(s,X,q.d,box)
def rows3(s,X,r,box):   # 窄一点的前后对比：上面是指标，下面两根条
    x,y,w,h=box; v=vs_ok(r); n=len(v); st=K.star(r[0][1:]); col=(C['旧'],C['亮']) if st else (C['亮'],C['旧']); lx=x+w*.30; lab=w*.30; rh=(h-26)/n; mw=w-lab-92
    for j,z in enumerate(r[0][1:]): a=lx+j*(size(z)*14+44); rect(s,(a,y+6,11,11),SOLID(col[j])); text(s,(a+17,y,size(z)*14+16,23),[para(run(z,14,w='Bold'),ls=100)],'ctr')
    for i,((a,u),(b,_)) in enumerate(v):
        yy=y+26+i*rh; bh=min(17,rh*.34); m=max(a,b); f=min(16,(lab-10)/size(r[i+1][0])); text(s,(x,yy,lab-8,rh),[para(run(r[i+1][0],f,w='Bold'),'r',100)],'ctr')
        for j,z in enumerate((a,b)):
            L=max(10,mw*z/m); t=yy+rh/2-bh-1.5 if j==0 else yy+rh/2+1.5; c=col[j]; shape(s,(lx,t,L,bh),lin(c,C.get('亮2',c) if j==st else c),'rect'); text(s,(lx+L+7,t-3,92,bh+6),[para(run(str(r[i+1][j+1]),15 if j==st else 13.5,'黄' if j==st else '白','Bold'),ls=100)],'ctr')
        if i: rect(s,(x+6,yy,w-12,1),grad([(0,C['线'],0),(50,C['线'],50),(100,C['线'],0)],0))
class TreeB(Blk):
    kind='结构'; main=True
    def __init__(q,d): q.d=d
    def fit(q,w,h):
        n=len(q.d['分支']); deep=max(len(z['下']) for z in q.d['分支']); bw=min(230,(w-14*(n-1))/n); rh=min(52,h*.15); lh=min(40,(h-rh*2-min(56,h*.15)-(26 if deep else 0))/max(1,deep)-8) if deep else 0
        fb=min([20,rh*.42]+[(bw-20)/max(1,size(z['题'])) for z in q.d['分支']]); fl=min([17,lh*.5 or 17]+[(bw-26)/max(1,size(z)) for g in q.d['分支'] for z in g['下']])
        return (.8+.5*min(.5,w*h/Q[0])-.4*max(0,14-fl)-.2*max(0,14-fb),1) if w>=420 and fb>=11.5 and fl>=11 and (lh>=21 or not deep) else (-9,None)
    def draw(q,s,X,box,plan,k): tree(s,X,q.d,box)
class AmbB(Blk):   # 材料里没有图也没有图表：放一张底稿自带的行业照片，不写说明
    kind='配图'; main=True
    def __init__(q,p): q.p=p
    def fit(q,w,h): return (.62+.5*min(.3,w*h/Q[0])-.4*max(0,w/h-1.5),1) if 190<=w<=430 and h>=190 else (-9,None)
    def draw(q,s,X,box,plan,k):
        x,y,w,h=box; frame(s,X,box); photo(s,X,q.p,(x+8,y+8,w-16,h-16),line=False); a,b=tone(); rect(s,(x+8,y+8,w-16,h-16),grad([(0,a,0),(60,a,8),(100,b,58)],90))
class Own:   # 底稿自带的照片
    kind='照片'; cap=''; at=''; main=False
    def __init__(q,X,role,cut=None):
        q.im=Image.open(io.BytesIO(X.src.part.related_part(next(X.el[role].iter(A+'blip')).get(R+'embed')).blob)).convert('RGB')
        if cut: W,H=q.im.size; q.im=q.im.crop((int(cut[0]*W),int(cut[1]*H),int(cut[2]*W),int(cut[3]*H)))
        q.w,q.h=q.im.size; q.r=q.w/q.h
AMB=[('景诊',None),('景手',(0,.36,.62,1))]
Q=[1,None,888]
# ---------- 分区：把页面切成块，试遍切法，挑总分最高的
def solve(bs,W,H,nx=22,ny=13,G=16):
    n=len(bs); ux,uy=(W+G)/nx,(H+G)/ny; Q[0]=W*H
    @functools.lru_cache(None)
    def leaf(i,a,b): v=bs[i].fit(round(a*ux-G,1),round(b*uy-G,1))[0]; return v if v>-5 else -999   # 放不下就是放不下，别的块得分再高也补不回来
    @functools.lru_cache(None)
    def go(m,a,b):
        ids=[i for i in range(n) if m>>i&1]
        if len(ids)==1: v=leaf(ids[0],a,b); return v,None
        best=(-99,None); low=m&-m; sub=(m-1)&m
        while sub:
            if sub&low:
                o=m^sub
                for c in range(4,a-3):
                    v=go(sub,c,b)[0]
                    if v>-5:
                        v+=go(o,a-c,b)[0]
                        if v>best[0]: best=(v,('左右',sub,o,c))
                for c in range(2,b-1):
                    v=go(sub,a,c)[0]
                    if v>-5:
                        v+=go(o,a,b-c)[0]
                        if v>best[0]: best=(v,('上下',sub,o,c))
            sub=(sub-1)&m
        return best
    v,_=go((1<<n)-1,nx,ny)
    if v<-5: return None
    def walk(m,a,b):
        _,z=go(m,a,b)
        if z is None: i=next(i for i in range(n) if m>>i&1); return bs[i]
        d,p,q,c=z; return (d,walk(p,*((c,b) if d=='左右' else (a,c))),walk(q,*((a-c,b) if d=='左右' else (a,b-c))),c*ux-G if d=='左右' else c*uy-G,(a-c)*ux-G if d=='左右' else (b-c)*uy-G)
    return v,walk((1<<n)-1,nx,ny)
def kinds(t): return [t] if isinstance(t,Blk) else kinds(t[1])+kinds(t[2])
def place_all(t,box,k,G=16):
    x,y,w,h=box
    if isinstance(t,Blk): return [(t,box)]
    d,a,b,u,v=t; ka,kb=kinds(a),kinds(b); vis=lambda z:sum(q.main for q in z)
    if d=='左右':
        flip=(vis(ka)<vis(kb))!=(k%2==1) if vis(ka)!=vis(kb) else False   # 图和图表一页在左一页在右
        if flip: a,b,u,v=b,a,v,u
        return place_all(a,(x,y,u,h),k)+place_all(b,(x+u+G,y,v,h),k)
    rank=lambda z:min({'数字':0 if k%3 else 5,'图':1,'图文':1,'配图':1,'图表':2,'表格':2,'结构':2,'要点':4}[q.kind]+(2 if q.kind=='要点' and q.o else 0) for q in z)
    if rank(ka)>rank(kb): a,b,u,v=b,a,v,u
    return place_all(a,(x,y,w,u),k)+place_all(b,(x,y+u+G,w,v),k)
# ---------- 一句话主张
def claim(s,X,t,y,k):
    f=min(20,700/size(t)); w=max(380,min(888,size(t)*f+110))
    if X.has('胶囊'): part(X,'胶囊',s,(480-w/2,y,w,32)); part(X,'胶左',s,(480-w/2-118,y+11,112,10)); part(X,'胶右',s,(480+w/2+6,y+11,112,10)); text(s,(480-w/2,y,w,32),[para(run(t,f,'反','Bold'),'ctr',100)],'ctr')
    elif X.has('光梯'):
        part(X,'光梯',s,(480-w/2-30,y+4,w+60,34)); text(s,(480-w/2,y-1,w,32),[para(rich(t,f,'Bold'),'ctr',100)],'ctr')
    else: bar(s,X,'',(480-w/2,y,w,34),f); text(s,(480-w/2,y,w,34),[para(rich(t,f,'Bold') if not C['浅'] else run(t,f,'反' if X.name!='学术蓝' else '绿','Bold'),'ctr',100)],'ctr')
def compose(s,X,p,box,k,M,pics,ts):
    bs=[]; order=p['有先后']; t=p['表格']
    if t and len(t)==2 and 3<=len(t[0])<=7 and len(p['图表'])<2 and not any(re.search('合计|总计|共计|总数|小计',z) for z in t[0][1:]):
        try: p={**p,'图表':p['图表']+[{**chart_spec([['','数值']]+[[a,b] for a,b in zip(t[0][1:],t[1][1:])]),'说明':t[1][0]+('' if t[0][0] in('','指标','指标名称','项目','名称','类别','类型','分类','对比','对比项','内容','维度','科目') or t[0][0] in t[1][0] else t[0][0])}],'表格':None}
        except ValueError: pass
    for d in p['图表']:
        if not d.get('点亮') and len(d['v'])==1 and not d['time'] and not ordered(d['c']) and not growth({**d}):
            for z in(p['一句话'],' '.join(q['题'] for q in p['要点'])):
                m=[c for c in d['c'] if size(c)>=2 and (c in z or len(c)>3 and c[:-1] in z)]
                if len(m)==1: d['点亮']=m[0]
                if m: break
    if p['数字']: bs.append(NumB(p['数字']))
    for d in p['图表']: bs.append(ChartB(d))
    if p['表格']: bs.append(TableB(p['表格']))
    if p['结构']: bs.append(TreeB(p['结构']))
    if p['图文对应']: bs.append(PairB(pics,p['要点'],order))
    else:
        if pics: bs.append(PicB(tiles(pics),order and not p['要点']))
        if p['要点']: bs.append(TextB(p['要点'],order))
    dry=not any(b.main for b in bs)
    if dry and len(bs)<4 and X.has('景诊') and M.amb<1 and C.get('景')!='商务': M.amb+=1; i,c=AMB[0]; bs.append(AmbB(Own(X,i,c)))
    elif dry:
        for b in bs: b.hero=b.fill=True
    Q[1]=M; M.now=[]; x,y,W,H=box; Q[2]=W
    if p['一句话']: claim(s,X,p['一句话'],y,k); y+=44; H-=44; M.now.append('主张')
    z=solve(bs,W,H)
    if not z: raise ValueError('这页东西太多，一页放不下，拿掉一样或者拆成两页')
    for b,q in place_all(z[1],(x,y,W,H),k): b.draw(s,X,q,b.fit(round(q[2],1),round(q[3],1))[1],k); M.now.append(b.kind)
    return M.now
