"""自动风格：零件是程序从真人稿里拆出来的；构图只存关系（谁在中心、谁围着、怎么走），位置按内容现算"""
from skins import *
import parts as K, skins as SK, blocks as B
from blocks import Blk,solve,place_all,glyph,icons_for,lin,shape,Q,nv,wid,growth,vs_ok
import contextlib,math
WF={'优设标题黑':1.13,'思源宋体 CN Heavy':1.05,'云峰飞云体':1.0}; wid=lambda v,fs:B.wid(v,fs)*WF.get(C.get('数体'),1.0)
TF={'云峰飞云体':1.14,'优设标题黑':1.05}; tsz=lambda t:size(t)*TF.get(C.get('题体'),1.02)   # 各家字体宽窄不一样
LUM=lambda c:sum(int(c[i:i+2],16)*k for i,k in((0,.299),(2,.587),(4,.114)))
@contextlib.contextmanager
def ink():   # 里面怎么换墨色，出来都还原
    o=dict(C); 
    try: yield
    finally: C.clear(); C.update(o)
def setink(X,l): C.update(X.c['墨']['浅' if l>=138 else '深'])
def alpha(c,a): return f'<a:solidFill><a:srgbClr val="{c}"><a:alpha val="{int(a*1000)}"/></a:srgbClr></a:solidFill>'
def free(s,cmds,fill,ln=None,lw=1,shadow=None):   # 任意轮廓：给页面坐标
    P_=[(a,b) for c in cmds for a,b in zip(c[1::2],c[2::2])]; x0,y0=min(p[0] for p in P_),min(p[1] for p in P_); x1,y1=max(p[0] for p in P_),max(p[1] for p in P_); w,h=max(.1,x1-x0),max(.1,y1-y0); q=lambda a,b:f'<a:pt x="{pt(a-x0)}" y="{pt(b-y0)}"/>'; T=dict(M='moveTo',L='lnTo',C='cubicBezTo'); body=''
    for c in cmds: body+='<a:close/>' if c[0]=='Z' else f'<a:{T[c[0]]}>'+''.join(q(a,b) for a,b in zip(c[1::2],c[2::2]))+f'</a:{T[c[0]]}>'
    uid[0]+=1; sh=f'<a:effectLst><a:outerShdw blurRad="{pt(shadow[0])}" dist="{pt(abs(shadow[1]))}" dir="{5400000 if shadow[1]>=0 else 16200000}" algn="t"><a:srgbClr val="{shadow[2]}"><a:alpha val="{shadow[3]*1000}"/></a:srgbClr></a:outerShdw></a:effectLst>' if shadow else ''
    s.shapes._spTree.append(parse_xml(f'<p:sp xmlns:p="{P[1:-1]}" xmlns:a="{NS}"><p:nvSpPr><p:cNvPr id="{uid[0]}" name="形 {uid[0]}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{pt(x0)}" y="{pt(y0)}"/><a:ext cx="{pt(w)}" cy="{pt(h)}"/></a:xfrm><a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="{pt(w)}" h="{pt(h)}">{body}</a:path></a:pathLst></a:custGeom>{fill or "<a:noFill/>"}<a:ln w="{pt(lw)}" cap="rnd">{ln or "<a:noFill/>"}</a:ln>{sh}</p:spPr></p:sp>')); return s.shapes._spTree[-1]
def poly(s,pts,fill,**k): return free(s,[('M',*pts[0])]+[('L',*p) for p in pts[1:]]+[('Z',)],fill,**k)
def curve(pts):   # 过所有点的平滑曲线
    o=[('M',*pts[0])]
    for i in range(len(pts)-1):
        p0,p1,p2,p3=pts[max(0,i-1)],pts[i],pts[i+1],pts[min(len(pts)-1,i+2)]; o.append(('C',p1[0]+(p2[0]-p0[0])/6,p1[1]+(p2[1]-p0[1])/6,p2[0]-(p3[0]-p1[0])/6,p2[1]-(p3[1]-p1[1])/6,*p2))
    return o
def arc(cx,cy,r,a,b,n=0):   # 圆弧，角度从右边起逆时针
    n=n or max(2,int(abs(b-a)/30)+1); st=math.radians((b-a)/n); k=4/3*math.tan(st/4)*r; o=[]
    for i in range(n):
        t0,t1=math.radians(a)+i*st,math.radians(a)+(i+1)*st; c=lambda t:(cx+r*math.cos(t),cy-r*math.sin(t)); p,q=c(t0),c(t1); o.append((p,(p[0]-k*math.sin(t0),p[1]-k*math.cos(t0)),(q[0]+k*math.sin(t1),q[1]+k*math.cos(t1)),q))
    return o
def sector(cx,cy,r1,r2,a,b):   # 圆环上的一段
    A_=arc(cx,cy,r2,a,b); B_=arc(cx,cy,r1,b,a); o=[('M',*A_[0][0])]+[('C',*p,*q,*r) for _,p,q,r in A_]+[('L',*B_[0][0])]+[('C',*p,*q,*r) for _,p,q,r in B_]+[('Z',)]; return o
# ---------- 皮：把拆出来的零件登记好
def seen_(v):   # 看得见的部分占整个框多少，太少的不能当卡片用
    b=[p*q for p,q in zip(v['框'],(960,540,960,540))]; o=v.get('实'); return min((min(o[2],b[0]+b[2])-max(o[0],b[0]))/b[2],(min(o[3],b[1]+b[3])-max(o[1],b[1]))/b[3]) if o else 1
def setup(X):
    X.J=X.c['自动']; X.inf={k:v for k,v in X.J['零件'].items() if k in X.el}; f=lambda z:[k for k in X.inf if k[0]==z]
    X.cards=[r for r in f('卡') if seen_(X.inf[r])>=.7]; X.tags=f('签'); X.beds=f('铺'); X.rings=f('圆'); X.orn=f('饰'); X.turn=0; X.tstyle=X.J.get('字样',['签文','圆标','卡签','大序']); X.used=[]
def ar(X,r): b=X.inf[r]['框']; return b[2]*960/(b[3]*540)
def card(X,w,h,k=0,strong=None):
    L=[r for r in X.cards if abs(math.log(w/h/ar(X,r)))<.95 and (strong is None or (X.inf[r]['显']>=60)==strong)]
    L.sort(key=lambda r:abs(math.log(w/h/ar(X,r)))//.45); return L[k%min(3,len(L))] if L else None
def tag(s,X,t,box,fs=17,k=0,al='ctr'):   # 标签：真人稿的零件，字色按它自己的深浅定
    x,y,w,h=box; T_=X.tags if C['浅']==(X.J['底色']['亮']>=138) else [r for r in X.tags if not X.inf[r].get('透')]; L=sorted(T_,key=lambda r:abs(math.log(w/h/ar(X,r)))//.6); L=[r for r in L if abs(math.log(w/h/ar(X,r)))<1.1] or L[:1]
    if not L: shape(s,box,lin(*C['调']),'roundRect',adj=22000); l=LUM(C['调'][0])
    else: r=L[k%min(2,len(L))]; part(X,r,s,box); l=X.inf[r]['亮'] if not X.inf[r].get('透') or X.inf[r]['显']>=60 else None
    with ink(): l is not None and setink(X,l); text(s,(x+(0 if al=='ctr' else 12),y,w-(0 if al=='ctr' else 12),h),[para(run(t,min(fs,(w-18)/size(t),h*.62),w='Bold'),al,100)],'ctr')
def frame(s,X,box,title='',k=0,plain=False):   # 返回能放东西的范围；墨色跟着换
    x,y,w,h=box; r=card(X,w,h,k); pos=X.J['签位']
    if r is None or plain:
        if title: f=min(18,(w-20)/size(title)); shape(s,(x+2,y+7,5,20),lin(*C['调'],90)); text(s,(x+14,y,w-14,32),[para(run(title,f,'绿','Bold'),ls=100)],'ctr'); rect(s,(x,y+33,w,1),grad([(0,C['线'],70),(100,C['线'],0)],0)); return x+4,y+42,w-8,h-46
        return x,y,w,h
    if title and pos=='骑中' and not X.inf[r].get('头'): y+=15; h-=15; box=(x,y,w,h)
    part(X,r,s,box); o=X.inf[r]; setink(X,o['亮']); t0=o.get('顶',0)*h
    if o.get('实') and o['亮']>=138:   # 里外深浅不一样，字要躲开边
        a=[v*k for v,k in zip(o['框'],(960,540,960,540))]; pl=max(0,(o['实'][0]-a[0])/a[2]*w); pr_=max(0,(a[0]+a[2]-o['实'][2])/a[2]*w); pt_=max(0,(o['实'][1]-a[1])/a[3]*h); pb=max(0,(a[1]+a[3]-o['实'][3])/a[3]*h); g_=6 if max(pl,pr_,pt_,pb)>4 else 0
        x+=pl+g_; w-=pl+pr_+2*g_; y+=pt_; h-=pt_+pb+g_
    if o.get('头') and h*o['头']>=24:
        hh=h*o['头']
        if title:
            f=min(18,(w-40)/size(title),hh*.56)
            with ink(): setink(X,o['头亮']); text(s,(x+16,y,w-32,hh),[para(run(title,f,'白','Bold'),'ctr',100)],'ctr')
        return x+14,y+hh+8,w-28,h-hh-18
    if title:
        f=min(17,(w*.8-30)/size(title)); lw=min(w-20,max(size(title)*f+46,size(title)*f/.76))
        if pos=='骑中': tag(s,X,title,(x+(w-lw)/2,y-13,lw,30),f); return x+14,y+26+t0,w-28,h-38-t0
        if pos=='内中': tag(s,X,title,(x+(w-lw)/2,y+8+t0,lw,30),f); return x+14,y+46+t0,w-28,h-58-t0
        tag(s,X,title,(x,y+8+t0,lw,30),f,al='l'); return x+14,y+46+t0,w-28,h-58-t0
    return x+14,y+12+t0,w-28,h-24-t0
def badge(s,X,ic,cx,cy,d,ring=True):
    a,b=C['调']; ring and shape(s,(cx-d/2-4,cy-d/2-4,d+8,d+8),'<a:noFill/>','ellipse',alpha(C['线'],50),.9); shape(s,(cx-d/2,cy-d/2,d,d),lin(a,b,60),'ellipse',shadow=(6,2,C['影色'],40)); g=d*.54; c=C['调字']
    if len(ic)<=2: text(s,(cx-d/2,cy-d/2,d,d),[para(run(ic,d*.44,w='Heavy').replace(FILL('白'),SOLID(c)),'ctr',100)],'ctr')
    else: glyph(s,ic,(cx-g/2,cy-g/2,g,g),SOLID(c))
def bigrun(v,fs,col='黄'): a,b=nv(v); return run(a,fs,col,'Heavy')+(run(b,fs*.48,'白','Bold') if b else '')
def num(s,X,z,box,al='l',fs=40,nf=15):   # 大数字带名字，竖着两行
    x,y,w,h=box; fs=min(fs,w/wid(z['值'],1)*.96,(h-nf*1.5)/1.16); t=y+(h-fs*1.16-nf*1.55)/2; nf=min(nf,w/size(z['名'])); text(s,(x,t,w,fs*1.16),[para(bigrun(z['值'],fs),al,100)],'ctr'); text(s,(x,t+fs*1.16,w,nf*1.6),[para(run(z['名'],nf,w='Bold'),al,100)],'ctr'); return t+fs*1.16+nf*1.6
def two_(z,w,fs): return bool(z.get('数')) and wid(z['数']['值'],fs*1.6)+size(z['数']['名'])*fs*.86+fs>w
def need(z,w,tf,fs): return (tf*1.45 if z['题'] else 0)+(lines(z['文'],fs,w)*fs*1.34 if z['文'] else 0)+((fs*3.2 if two_(z,w,fs) else fs*2.1) if z.get('数') else 0)
def fitp(z,w,h,tf=19,fs=16,lo=12):   # 一条要点在这么大的地方能用多大的字；放不下返回 0
    while fs>=lo:
        if need(z,w,min(tf,w/max(1,size(z['题']))),fs)<=h: return fs
        fs-=.5
    return 0
def item(s,X,z,box,al='l',tf=19,fs=16,va='t',mark=False):   # 一条要点：题亮色，文正常色，有对得上的数字就带上
    x,y,w,h=box; fs=fitp(z,w,h,tf,fs) or 12; tf=min(tf,w/max(1,size(z['题']))); H=need(z,w,tf,fs); y+=(h-H)/2 if va=='ctr' else h-H if va=='b' else 0
    if z['题']: text(s,(x,y,w,tf*1.45),[para(run(z['题'],tf,'绿','Bold'),al,100)],'ctr'); y+=tf*1.45
    if z['文']: n=lines(z['文'],fs,w); e_=B.even(z['文'],fs,w) if al=='ctr' or 2<=n<=3 and size(z['文'])-(n-1)*int(w/fs)<=2.5 else w; text(s,(x+(w-e_)*dict(ctr=.5,r=1,l=0)[al],y,e_,n*fs*1.34+4),[para(rich(z['文'],fs),al,122)]); y+=n*fs*1.34
    if z.get('数'):
        if two_(z,w,fs): text(s,(x,y+2,w,fs*2),[para(bigrun(z['数']['值'],fs*1.7),al,100)],'ctr'); text(s,(x,y+2+fs*1.95,w,fs*1.2),[para(run(z['数']['名'],min(fs*.82,w/size(z['数']['名'])),w='Bold'),al,100)],'ctr')
        else: text(s,(x,y+2,w,fs*2),[para(bigrun(z['数']['值'],fs*1.6)+run('  '+z['数']['名'],fs*.86,w='Bold'),al,100)],'ctr')
    return H
# ---------- 小块：给构图剩下的空地用
class ANum(Blk):
    kind='数字'; hero=False
    def __init__(q,ns): q.d=ns; q.ic=icons_for([z['名'] for z in ns])
    def fit(q,w,h):
        n=len(q.d); best=(-9,None); nw=max(size(z['名']) for z in q.d); vw=max(wid(z['值'],1) for z in q.d)
        for c in sorted({1,2,n}):
            r=-(-n//c)
            if c>n or r*c-n>1: continue
            cw,ch=w/c,h/r; fs=min(46,(cw-20)/vw,ch*.5); lf=min(16,(cw-14)/nw)
            if cw<104 or ch<58 or fs<19 or lf<11: continue
            sc=min(1,fs/38)*.85+.2-.4*max(0,(ch-130)/120)-.3*max(0,(cw-300)/200)-(.14 if r*c!=n else 0)
            if sc>best[0]: best=(sc,(c,r,fs,lf))
        return best
    def draw(q,s,X,box,plan,k):
        x,y,w,h=box; c,r,fs,lf=plan; n=len(q.d); cw,ch=w/c,h/r; st='饰' if X.orn and k%2==0 else '开'
        for i,z in enumerate(q.d):
            row=i//c; m=min(c,n-row*c); a=x+(w-m*cw)/2+(i%c)*cw; b=y+row*ch
            with ink():
                if st=='饰':
                    o=X.orn[(k//2)%len(X.orn)]; R_=ar(X,o); ow=min(cw-8,(ch-6)*R_ if R_<3 else cw-8); H_=fs*1.16+lf*1.6; oh=min(ch-6,max(ow/R_,ch*.8,H_+16)) if R_>=1.2 else min(ch-6,ow/R_); ok_=oh>=H_+4 and not(.75<R_<1.3 and ow<1.42*max(wid(z['值'],fs),size(z['名'])*lf)); ok_ and part(X,o,s,(a+(cw-ow)/2,b+(ch-oh)/2,ow,oh)); ok_ and X.inf[o].get('显',0)>60 and setink(X,X.inf[o]['亮'])
                num(s,X,z,(a+8,b,cw-16,ch),'ctr',fs,lf)
            if st=='开' and i%c: rect(s,(a-.5,b+ch*.2,1,ch*.6),grad([(0,C['线'],0),(50,C['线'],80),(100,C['线'],0)],90))
class AText(Blk):
    kind='要点'
    def __init__(q,it,order): q.d=it; q.o=order; q.ic=icons_for([(z['题'] or '')+(z['文'] if not z['题'] else '') for z in it])
    def fit(q,w,h):
        n=len(q.d); best=(-9,None)
        for c in sorted({1,2,n}):
            r=-(-n//c)
            if c>n or c>4 or r*c-n>1: continue
            cw,ch=(w-14*(c-1))/c,(h-10*(r-1))/r; side=c==1 or cw>300; iw=cw-(74 if side else 26); ih=ch-(6 if side else 46 if c>1 else 8)
            if iw<118 or ih<30: continue
            fs=min([fitp(z if side else {**z,'题':''},iw,ih) for z in q.d])
            if not fs: continue
            full=max(need(z if side else {**z,'题':''},iw,19,fs) for z in q.d)/ih
            sc=.55+.5*fs/16-.55*max(0,.62-full)-(.12 if r*c!=n else 0)
            if sc>best[0]: best=(sc,(c,r,fs,side))
        return best
    def draw(q,s,X,box,plan,k):
        x,y,w,h=box; c,r,fs,side=plan; n=len(q.d); cw,ch=(w-14*(c-1))/c,(h-10*(r-1))/r
        st=X.turnof(side,k)
        for i,z in enumerate(q.d):
            row=i//c; m=min(c,n-row*c); a=x+(w-m*(cw+14)+14)/2+(i%c)*(cw+14) if m<c else x+(i%c)*(cw+14); b=y+row*(ch+10)
            with ink():
                if side:
                    H=min(ch,need(z,cw-58,19,fs)+16); t=b+(ch-H)/2
                    if st=='卡': rr=card(X,cw,ch,k); rr and (part(X,rr,s,(a,b,cw,ch)),setink(X,X.inf[rr]['亮']))
                    if st=='大序': text(s,(a,b,50,ch),[para(run(f'{i+1:02d}',30,'黄','Heavy'),'ctr',100)],'ctr')
                    else: badge(s,X,q.ic[i] if not q.o else str(i+1),a+25,b+ch/2,34)
                    item(s,X,z,(a+58,b,cw-(58 if st!='卡' else 72),ch),fs=fs,va='ctr')
                    if st!='卡' and row<r-1: rect(s,(a+58,b+ch+5,cw-58,1),grad([(0,C['线'],55),(100,C['线'],0)],0))
                else:
                    tf=min(17,(cw-34)/max(1,size(z['题']))); lw=min(cw-6,max(cw*.62,size(z['题'])*tf+44)); body={**z,'题':''}
                    if st=='卡':
                        rr=card(X,cw,ch-14,k); rr and (part(X,rr,s,(a,b+14,cw,ch-14)),setink(X,X.inf[rr]['亮']))
                    z['题'] and tag(s,X,z['题'],(a+(cw-lw)/2,b,lw,32),tf,k)
                    H=need(body,cw-24,1,fs); item(s,X,body,(a+12,b+38+max(0,(ch-46-H)*.4),cw-24,H+4),'ctr' if lines(z['文'],fs,cw-24)<=1 else 'l',fs=fs)
def turnof(X,side,k):   # 同一份里每次换一种样子
    L=[z for z in (('卡','圆标','大序') if side else ('卡','签')) if z not in X.used[-1:]]; X.used.append(L[(X.turn+k)%len(L)]); X.turn+=1; return X.used[-1]
class AChart(B.ChartB):
    def __init__(q,d,plain=None): super().__init__(d); q.plain=plain
    def draw(q,s,X,box,plan,k):
        with ink(): super().draw(s,X,box,plan,k)
class AVs(Blk):   # 两边对比
    kind='表格'; main=True
    def __init__(q,d): q.d=d; q.v=vs_ok1(d)
    def fit(q,w,h): n=len(q.v); return (.9+.3*min(.4,w*h/Q[0])-.4*max(0,(h/n-150)/100),1) if w>=300 and h/n>=92 else (-9,None)
    def draw(q,s,X,box,plan,k): duel(s,X,q.d,box)
class ATable(B.TableB):   # 多行表：前后对比画成两根条，别的用原生表格
    def fit(q,w,h):
        n=len(q.d); a=super().fit(w,h) if not q.vs else (-9,None)
        if q.vs:
            if w>=350 and (h-90)/(n-1)>=34: return .95+.5*min(.45,w*h/Q[0])-.3*max(0,(h-54)/(n-1)-74)/40,'比'
            q.vs=False; a=super().fit(w,h); q.vs=True
        return a if a[1]!='宽比' else (-9,None)
    def draw(q,s,X,box,plan,k): B.rows3(s,X,q.d,frame(s,X,box,'',k)) if plan=='比' else draw_table(s,X,q.d,box)
class AFrame(Blk):   # 借用旧块（表格、结构、图），外面套自己的框
    def __init__(q,b): q.b=b; q.kind=b.kind; q.main=b.main; q.o=getattr(b,'o',False)
    def fit(q,w,h): return q.b.fit(w,h)
    def draw(q,s,X,box,plan,k):
        with ink(): q.b.draw(s,X,box,plan,k)
def duel(s,X,d,box):   # 两块斜板对着，中间一个 VS
    x,y,w,h=box; v=vs_ok1(d); n=len(v); st=K.star(d[0][1:]); sl=min(34,h*.16); mid=x+w/2; g=5; hot,cold=lin(*C['调'],20),lin(*C['冷'],20)
    L=[(x,y),(mid+sl/2-g,y),(mid-sl/2-g,y+h),(x,y+h)]; R_=[(mid+sl/2+g,y),(x+w,y),(x+w,y+h),(mid-sl/2+g,y+h)]
    for j,Pn in enumerate((L,R_)):
        poly(s,Pn,hot if j==st else cold,shadow=(9,3,C['影色'],35)); hw=w/2-sl/2-34; bx=x+14 if j==0 else mid+sl/2+20
        with ink():
            setink(X,LUM(C['调'][0]) if j==st else LUM(C['冷'][0])); f=min(20,hw/size(d[0][j+1])); rh=(h-34)/n
            n==1 and h<132 and hw>250 or text(s,(bx,y+6,hw,26),[para(run(d[0][j+1],f,w='Bold'),'ctr',100)],'ctr')
            if n==1 and h<132 and hw>250:
                a=hw*.42; q=dict(值=str(d[1][j+1]),名=str(d[1][0])); fs=min(56,h*.62,(hw-a-10)/wid(q['值'],1)); text(s,(bx+6,y+h/2-29,a,32),[para(run(d[0][j+1],min(24,a/size(d[0][j+1])),w='Bold'),'r',100)],'ctr'); text(s,(bx+6,y+h/2+4,a,24),[para(run(q['名'],15),'r',100)],'ctr'); text(s,(bx+a+20,y,hw-a-14,h),[para(bigrun(q['值'],fs),'l',100)],'ctr'); continue
            for i in range(n): num(s,X,dict(值=str(d[i+1][j+1]),名=str(d[i+1][0])),(bx,y+32+i*rh,hw,rh-2),'ctr',min(62,rh*.6),15)
    D_=min(58,h*.34); shape(s,(mid-D_/2-4,y+h/2-D_/2-4,D_+8,D_+8),SOLID(C['底']),'ellipse'); shape(s,(mid-D_/2,y+h/2-D_/2,D_,D_),lin(*C['金'],60),'ellipse',shadow=(6,2,C['影色'],45)); text(s,(mid-D_/2,y+h/2-D_/2,D_,D_),[para(run('VS',D_*.38,w='Heavy').replace(FILL('白'),SOLID(C['金字'])),'ctr',100)],'ctr')
# ---------- 照片：任意轮廓的裁切、说明压在下沿
def geom(cmds):
    P_=[(a,b) for c in cmds for a,b in zip(c[1::2],c[2::2])]; x0,y0=min(p[0] for p in P_),min(p[1] for p in P_); w,h=max(p[0] for p in P_)-x0,max(p[1] for p in P_)-y0; q=lambda a,b:f'<a:pt x="{pt(a-x0)}" y="{pt(b-y0)}"/>'; T=dict(M='moveTo',L='lnTo',C='cubicBezTo')
    body=''.join('<a:close/>' if c[0]=='Z' else f'<a:{T[c[0]]}>'+''.join(q(a,b) for a,b in zip(c[1::2],c[2::2]))+f'</a:{T[c[0]]}>' for c in cmds)
    return (x0,y0,w,h),f'<a:custGeom xmlns:a="{NS}"><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="{pt(w)}" h="{pt(h)}">{body}</a:path></a:pathLst></a:custGeom>'
def shot(s,X,p,cmds,ln=None,lw=2,shadow=True):
    box,g=geom(cmds); e=photo(s,X,p,box,line=False); sp=e.find(P+'spPr'); [sp.remove(z) for z in list(sp) if z.tag!=A+'xfrm']; sp.append(parse_xml(g))
    if ln: sp.append(parse_xml(f'<a:ln xmlns:a="{NS}" w="{pt(lw)}">{ln}</a:ln>'))
    if shadow: sp.append(parse_xml(f'<a:effectLst xmlns:a="{NS}"><a:outerShdw blurRad="{pt(12)}" dist="{pt(4)}" dir="5400000" algn="t"><a:srgbClr val="{C["影色"]}"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>'))
    return e
def quad(*P_): return [('M',*P_[0])]+[('L',*q) for q in P_[1:]]+[('Z',)]
def ring_(cx,cy,r): A_=arc(cx,cy,r,0,360); return [('M',*A_[0][0])]+[('C',*b,*c,*d) for _,b,c,d in A_]+[('Z',)]
def capfit(cap,w,nm=3,hi=15,lo=11):   # 说明写几行、多大字
    for n in range(1,nm+1):
        f=min(hi,w*n*(.9 if n>1 else 1)/size(cap))
        if f>=lo: break
    if f<8.5: raise ValueError('图片说明太长，压到 20 个字以内')
    return n,f
def extra(cap,z):   # 小标题和正文里没提到的图片说明，要另外写出来
    q=lambda v:re.sub(r'[\s，。、（）()：:]','',v or ''); return cap if cap and z['题'] and q(cap) not in q(z['题'])+'|'+q(z['文']) else ''
def capbar(s,X,cap,box,al='l',top=False):   # 照片说明：下沿压一条渐暗，白字
    if not cap: return
    x,y,w,h=box; n,f=capfit(cap,w-20); th=n*f*1.3+4; H=min(h,th+16); a=y if top else y+h-H
    rect(s,(x,a,w,H),grad([(0,'000000',74),(100,'000000',0)] if top else [(0,'000000',0),(100,'000000',74)],90)); text(s,(x+10,y+3 if top else y+h-th-3,w-20,th),[para(run(cap,f,w='Bold').replace(FILL('白'),SOLID('FFFFFF')),al,104)],'ctr')
class APic(B.PicB):
    def draw(q,s,X,box,plan,k):
        x,y,w,h=box; _,o=B.pack(q.ts,w,h,deep=len(q.ts)<6,order=q.o)
        for i,(t,(a,b,c,d)) in enumerate(o):
            z=(x+a,y+b,c,d)
            if t.kind=='照片': shot(s,X,t.pics[0],quad((z[0],z[1]),(z[0]+c,z[1]),(z[0]+c,z[1]+d),(z[0],z[1]+d)),SOLID(C['线']),1.4); capbar(s,X,t.cap,z)
            else:
                cap=t.cap if t.kind!='白底' else ''; n_,f=capfit(cap,c-10,2) if cap else (0,0); room=n_*f*1.3+7 if cap else 0; o_=t.cap; t.cap=''; K.draw_tile(s,X,t,(z[0],z[1],c,d-room),False); t.cap=o_
                if cap: text(s,(z[0],z[1]+d-room+3,c,room-3),[para(run(cap,f,w='Bold'),'ctr',100)],'ctr')
class APair(B.PairB):
    def draw(q,s,X,box,plan,k):
        x,y,w,h=box; fs,need_,ph=plan; n=len(q.d); g=26 if q.o else 16; cw=(w-(n-1)*g)/n; H=min(h,ph+need_+48); y+=(h-H)/2
        for i,(p,z) in enumerate(zip(q.p,q.d)):
            a=x+i*(cw+g); t=z['题'] or p.cap; ex=extra(p.cap,z); r=card(X,cw,H,0)
            with ink():
                if r: part(X,r,s,(a,y,cw,H)); setink(X,X.inf[r]['亮'])
                else: shape(s,(a,y,cw,H),grad([(0,C['调'][0],70),(100,C['调'][1],88)],90),'roundRect',grad([(0,C['金'][0],90),(100,C['金'][1],20)],90),1.2,adj=4000); setink(X,LUM(C['调'][0]))
                if p.kind=='照片': shot(s,X,p,quad((a+8,y+8),(a+cw-8,y+8),(a+cw-8,y+ph),(a+8,y+ph)),shadow=False); capbar(s,X,ex,(a+8,y+8,cw-16,ph-8),top=True)
                else:
                    cap=p.cap; n_,f=capfit(ex,cw-20,2) if ex else (0,0); rm=n_*f*1.3+5 if ex else 0; p.cap=''; put(s,X,p,(a+8,y+8+rm,cw-16,ph-8-rm)); p.cap=cap
                    if ex: text(s,(a+8,y+7,cw-16,rm-2),[para(run(ex,f,w='Bold'),'ctr',100)],'ctr')
                if t: f=min(17,(cw*.84-26)/size(t)); lw=max(cw*.62,size(t)*f/.8+10); tag(s,X,('%d  '%(i+1) if q.o else '')+t,(a+(cw-lw)/2,y+ph-12,lw,32),f,0)
                text(s,(a+16,y+ph+26,cw-32,H-ph-34),[para(rich(z['文'],fs),'l' if lines(z['文'],fs,cw-32)>1 else 'ctr',124)],'ctr')
class ATree(B.TreeB):   # 上面一块主牌，下面几条枝
    def draw(q,s,X,box,plan,k):
        x,y,W,H=box; b=q.d['分支']; n=len(b); w=min(230,(W-14*(n-1))/n); x0=x+(W-n*w-14*(n-1))/2; deep=max(len(z['下']) for z in b); rh=min(52,H*.15); g1=min(56,H*.15); g2=26 if deep else 0; lh=min(40,(H-rh*2-g1-g2)/max(1,deep)-8) if deep else 0; y+=max(0,(H-(rh*2+g1+g2+deep*(lh+8)))/2)
        fr=min(24,rh*.5); rw=max(180,size(q.d['中心'])*fr+70); cx=x+W/2; ym=y+rh+g1/2; c=[x0+i*(w+14)+w/2 for i in range(n)]; L=SOLID(C['线']); rect(s,(cx-.7,y+rh,1.4,g1/2),L); n>1 and rect(s,(c[0],ym-.7,c[-1]-c[0],1.4),L)
        shape(s,(cx-rw/2,y,rw,rh),lin(*C['金']),'roundRect',adj=50000,shadow=(8,3,C['影色'],40)); text(s,(cx-rw/2,y,rw,rh),[para(run(q.d['中心'],fr,w='题').replace(FILL('白'),SOLID(C['金字'])),'ctr',100)],'ctr'); fb=min([20,rh*.42]+[(w-20)/max(1,size(z['题'])) for z in b]); fl=min([17,lh*.5 or 17]+[(w-26)/max(1,size(z)) for g in b for z in g['下']])
        for a,z in zip(c,b):
            by=y+rh+g1; rect(s,(a-.7,ym,1.4,by-ym),L); yy=by+rh+g2
            if z['下']: m=len(z['下'])*(lh+8); rect(s,(a-.7,by+rh,1.4,g2),L); shape(s,(a-w/2+4,yy-6,w-8,m+6),alpha(C['调'][0],14),'roundRect',alpha(C['线'],60),1,adj=5000)
            shape(s,(a-w/2+4,by,w-8,rh),lin(*C['调']),'roundRect',adj=16000,shadow=(6,2,C['影色'],35))
            with ink(): setink(X,LUM(C['调'][0])); text(s,(a-w/2+4,by,w-8,rh),[para(run(z['题'],fb,w='Bold').replace(FILL('白'),SOLID(C['调字'])),'ctr',100)],'ctr')
            for v in z['下']: text(s,(a-w/2+8,yy-2,w-16,lh+4),[para(rich(v,fl),'ctr',100)],'ctr'); yy+=lh+8
# ---------- 内容先理一遍
class G_: pass
num_=K.num
def vs_ok1(r):   # 只有一行也算对比
    if len(r[0])==3 and len(r)==2: v=[num_(c) for c in r[1][1:]]; return [v] if all(v) and v[0][1]==v[1][1] and v[0][0]>0 and v[1][0]>0 else None
    return vs_ok(r)
gram=lambda t:{t[i:i+2] for i in range(len(t)-1)}
TIME=re.compile(r'第?[一二三四]季度?|[上下]半年|[今去明前]年|全年|年度|本[月年季周]|[上下]个?[月周]|每[天月年日]|合计|总[数量额计]|平均|\d+[年月日]?')
gram2=lambda t:gram(TIME.sub('|',t))   # 时间词、合计这类到处都有的字不算对得上
def digest(p,pics,ts):
    g=G_(); g.p=p; g.ns=list(p['数字']); g.ch=list(p['图表']); g.pts=[dict(z) for z in p['要点']]; g.say=p['一句话']; g.t=p['标题']; g.o=p['有先后']; g.vs=p['表格'] if p['表格'] and len(p['表格'])<=3 and vs_ok1(p['表格']) else None; g.tab=p['表格'] if not g.vs else None; g.tree=p['结构']; g.pics=pics; g.ts=ts; g.pair=p['图文对应']; key=gram(g.t+'|'+g.say)
    if g.pair: g.pts=[]
    g.hero=max(g.ns,key=lambda z:(len(gram(z['名'])&key),size(z['值']))) if g.ns else None; g.free=list(g.ns)
    for z in g.ns:   # 名字对得上的数字跟着那条要点走
        m=[q for q in g.pts if q['题'] and not q.get('数') and len({v for v in gram2(z['名'])&gram2(q['题']) if '|' not in v})>=2]
        if len(m)==1: m[0]['数']=z; g.free.remove(z)
    if len(g.free)<len(g.ns) and g.free: 
        for q in g.pts: q.pop('数',None)
        g.free=list(g.ns)
    return g
def rest(g,no=()):   # 构图没用掉的内容，变成小块
    o=[]; 
    if '数字' not in no and g.ns: o.append(ANum(g.ns))
    if '图表' not in no: o+=[AChart(d) for d in g.ch]
    if '对比' not in no and g.vs: o.append(AVs(g.vs))
    if g.tab: o.append(AFrame(ATable(g.tab)))
    if g.tree: o.append(AFrame(ATree(g.tree)))
    if g.pair: o.append(AFrame(APair(g.pics,g.p['要点'],g.o)))
    elif g.pics: o.append(AFrame(APic(B.tiles(g.pics),g.o and not g.pts)))
    if '要点' not in no and g.pts: o.append(AText([{k:v for k,v in z.items() if k!='数'} for z in g.pts],g.o))   # 数字在别处整块画，这里不再画第二遍
    return o
def lay(bs,box):   # 剩下的小块在这块空地里能不能排开
    if not bs: return lambda s,X,k:None
    if box[2]<150 or box[3]<60: return None
    z=solve(bs,box[2],box[3])
    if not z: return None
    def d(s,X,k):
        for b,q in place_all(z[1],box,k):
            with ink(): b.draw(s,X,q,b.fit(round(q[2],1),round(q[3],1))[1],k)
    d.score=z[0]/len(bs); return d
# ---------- 构图：每个返回（分，画法）；放不下返回 None
def 斜分(X,g,y0,y1):   # 左边一块斜切的色板压着主数字，出血到页边
    if len(g.ns)<2 or not(g.ch or g.vs or g.tab) or len(g.ns)>4: return None
    a,b=372,292; r=lay(rest(g,('数字',)),(a+26,y0+6,960-40-a-26,y1-y0-6))
    if not r: return None
    def d(s,k):
        yt=y0-4; poly(s,[(0,yt),(a,yt),(b,540),(0,540)],lin(*C['调'],50),shadow=(16,5,C['影色'],45)); poly(s,[(a+9,yt),(a+15,yt),(b+15,540),(b+9,540)],lin(*C['金'],90)); poly(s,[(0,yt+(540-yt)*.62),(b+(a-b)*.38,yt+(540-yt)*.62),(b,540),(0,540)],alpha('000000',14))
        with ink():
            setink(X,LUM(C['调'][0])); h=540-yt; z=g.hero; o=[q for q in g.ns if q is not z]; fs=min(74,270/wid(z['值'],1)); text(s,(38,yt+20,300,28),[para(run(z['名'],17,w='Bold'),ls=100)],'ctr'); text(s,(36,yt+48,310,fs*1.2),[para(bigrun(z['值'],fs),ls=100)],'ctr'); y=yt+48+fs*1.2+8; rect(s,(38,y,230,2),grad([(0,C['强'],95),(100,C['强'],0)],0)); y+=16; rh=min(92,(540-yt-(y-yt)-22)/len(o)); y+=max(0,(540-24-y-rh*len(o))*.4)
            for i,q in enumerate(o): badge(s,X,icons_for([q['名']])[0],62,y+i*rh+rh/2,38); num(s,X,q,(96,y+i*rh,190,rh),'l',34,14)
        r(s,X,k)
    return 1.05,d
def 铺底(X,g,y0,y1):   # 数字立在真人稿的铺底上（绸带、弧面、台面），上面放别的
    L=[r for r in X.beds if X.inf[r]['乱']<34 and X.inf[r]['显']>=50 and X.inf[r].get('平',1)]
    if not L or not 2<=len(g.ns)<=4: return None
    L.sort(key=lambda r:(getattr(X,'bed',[]).count(r),-X.inf[r]['边'])); hb=128; top=540-hb-34; r=lay(rest(g,('数字',)),(46,y0+6,868,top-y0-2))
    if not r: return None
    def d(s,k):
        e=L[0]; X.bed=getattr(X,'bed',[])+[e]; o=X.inf[e]['实']; b=[v*c for v,c in zip(X.inf[e]['框'],(960,540,960,540))]; H=540-o[1]; sc=(hb+34)/H if H>0 else 1; nh=b[3]*sc; part(X,e,s,(b[0],540-hb-34-(o[1]-b[1])*sc,b[2]*X.J.get('铺宽',{}).get(e,1),nh))
        with ink():
            setink(X,X.inf[e]['亮']); n=len(g.ns); w=840/n
            for i,z in enumerate(g.ns):
                cx=60+i*w+w/2; fs=min(54 if z is g.hero else 44,(w-86)/wid(z['值'],1)); tw=max(wid(z['值'],fs),size(z['名'])*15)+10; x=cx-(tw+58)/2; badge(s,X,icons_for([q['名'] for q in g.ns])[i],x+24,540-hb/2-8,44); num(s,X,z,(x+58,540-hb+2,tw+6,hb-22),'l',fs,15)
        r(s,X,k)
    return 1.0,d
def 阶梯(X,g,y0,y1):   # 逐期上升：台阶一级比一级高，直落到页底
    c=next((d for d in g.ch if len(d['v'])==1 and 3<=len(d['c'])<=5 and (growth(d) or (0,False))[1] and min(d['v'][0])>0),None)
    if not c: return None
    q=G_(); q.__dict__.update(g.__dict__); q.ch=[d for d in g.ch if d is not c]; r=lay(rest(q),(44,y0+8,336,y1-y0-8))
    if not r: return None
    def d(s,k):
        n=len(c['c']); x0=404; W=528; sw=W/n; v=c['v'][0]; hs=(540-y0-128); Hs=[hs*(.34+.66*(z-min(v)*.55)/(max(v)-min(v)*.55)) for z in v]; t=16
        for i in range(n):
            x=x0+i*sw; y=540-Hs[i]; hot=i==n-1; f=lin(*(C['金'] if hot else C['调']),90); poly(s,[(x,y),(x+18,y-t),(x+sw+18 if i==n-1 else x+sw+18,y-t),(x+sw,y)],alpha(C['金'][0] if hot else C['台'],100)); poly(s,[(x,y),(x+sw,y),(x+sw,540),(x,540)],f)
            if hot: poly(s,[(x+sw,y),(x+sw+18,y-t),(x+sw+18,540),(x+sw,540)],alpha(C['金'][1],100)); poly(s,[(x+sw,y),(x+sw+18,y-t),(x+sw+18,540),(x+sw,540)],alpha('000000',28))
            with ink():
                setink(X,LUM((C['金'] if hot else C['调'])[0])); text(s,(x,y+10,sw,30),[para(run(c['c'][i],18,w='Bold'),'ctr',100)],'ctr')
            lb=fmtn(v[i],c['u']); fs=min(46 if hot else 36,(sw-8)/wid(lb,1)); text(s,(x+2,y-t-fs*1.25,sw+14,fs*1.2),[para(bigrun(lb,fs),'ctr',100)],'ctr')
        p=[(x0-6,540-Hs[0]-t-72)]+[(x0+(i+.5)*sw,540-Hs[i]-t-74-(12 if i==n-1 else 0)) for i in range(n)]; p=[(a,max(y0+34,b)) for a,b in p]; gr,_=growth(c)
        f=min(19,300/size(c['说明'] or c['h'][0])); text(s,(x0,y0+4,300,30),[para(run(c['说明'] or c['h'][0],f,'绿','Bold'),ls=100)],'ctr'); lw=size(gr)*20+44; xx,yy=x0+14,y0+38; shape(s,(xx-14,yy,lw,34),lin(*C['金']),'roundRect',adj=50000); glyph(s,'ChartLineUp',(xx-4,yy+7,20,20),SOLID(C['金字'])); text(s,(xx+22,yy,lw-34,34),[para(run(gr,18,w='Bold').replace(FILL('白'),SOLID(C['金字'])),ls=100)],'ctr'); r(s,X,k)
    return 1.15,d
def 对峙(X,g,y0,y1):   # 两边对比撑满整宽，别的托在下面
    if not g.vs or len(g.vs)>3: return None
    h=150 if len(g.vs)==2 else 200; r=lay(rest(g,('对比',)),(46,y0+h+26,868,y1-y0-h-26))
    if not r: return None
    return 1.0,lambda s,k:(duel(s,X,g.vs,(0,y0+6,960,h)),r(s,X,k))
def ring(s,X,cx,cy,D_,k=0):   # 中心圆：优先用真人稿的圆环
    L=[r for r in X.rings if .8<ar(X,r)<1.25 and X.inf[r].get('边',0)>=60]
    if L: r=L[k%len(L)]; part(X,r,s,(cx-D_/2,cy-D_/2,D_,D_)); return X.inf[r]['亮'],r
    for q,a in((1,16),(.86,26)): shape(s,(cx-D_*q/2,cy-D_*q/2,D_*q,D_*q),alpha(C['调'][0],a),'ellipse',alpha(C['线'],60),1)
    shape(s,(cx-D_*.36,cy-D_*.36,D_*.72,D_*.72),lin(*C['调'],60),'ellipse',shadow=(12,3,C['影色'],45)); return LUM(C['调'][0]),None
def sides(n,first='左'): a=(n+1)//2; return (a,n-a)
def total(c,ns):   # 哪个数字是这张图的合计：数对上，单位或名字也要对上
    for z in ns:
        a=num_(z['值']); m={v for v in gram2(z['名'])&gram2((c['说明'] or '')+'|'+''.join(c['h'])) if '|' not in v}
        if a and abs(a[0]-sum(c['v'][0]))<1e-6 and (m or c['u'] and a[1]==c['u']): return z
def 环心(X,g,y0,y1):   # 中间一个环，要点和数字围在两边，近的往外让
    c=next((d for d in g.ch if len(d['v'])==1 and 3<=len(d['c'])<=5 and not d['time'] and d['u']!='%' and min(d['v'][0])>0 and total(d,g.ns)),None) or next((d for d in g.ch if d['k']=='环' and min(d['v'][0])>0),None)
    if (g.ch and not c) or len(g.ch)>1 or g.vs or g.tab or g.tree or g.pics or not 3<=len(g.pts)<=6: return None
    tot=total(c,g.ns) if c else None; ns=[z for z in g.free if z is not tot]; it=[('点',{a:b for a,b in z.items() if a!='数' or b is not tot}) for z in g.pts]+[('数',z) for z in ns]
    if len(it)>8: return None
    na,nb=sides(len(it)); A_,B_=[],[]
    for kind,z in it: (A_ if len(A_)<na and (len(A_)<=len(B_)) or len(B_)>=nb else B_).append((kind,z))
    H=y1-y0; D_=min(250,H*.62) if c else min(284,H*.7); cx,cy=480,y0+H/2+4; w=250 if c else 270; Rn=D_/2*(1.5 if c else 1)+12
    def pos(sd,i,n):
        st=H/n; yy=y0+(i+.5)*st; dy=yy-cy; off=math.sqrt(max(0,Rn*Rn-dy*dy)) if abs(dy)<Rn else 0; nx=cx+sd*max(off+20,D_*.42 if n>2 else off+20); ed=nx+sd*(22 if c else 26); return st,yy,nx,ed,(max(34,ed-w) if sd<0 else ed),min(w,(ed-34) if sd<0 else 926-ed)
    for sd,L in((-1,A_),(1,B_)):
        for i,(kind,z) in enumerate(L):
            st,*_,ww=pos(sd,i,len(L))
            if kind=='点' and not fitp(z,ww-46,st-8,lo=12): return None
    def d(s,k):
        if c:
            from pptx.chart.data import CategoryChartData as CD; from pptx.enum.chart import XL_CHART_TYPE as T; from pptx.util import Pt; from pptx.dml.color import RGBColor as RGB
            for q,a in((1.5,10),(1.24,18)): shape(s,(cx-D_*q/2,cy-D_*q/2,D_*q,D_*q),alpha(C['调'][0],a),'ellipse',alpha(C['线'],40),1)
            itv=sorted(zip(c['c'],c['v'][0]),key=lambda q:-q[1]); cd=CD(); cd.categories=[a for a,_ in itv]; cd.add_series(c['h'][0],[b for _,b in itv]); gf=s.shapes.add_chart(T.DOUGHNUT,*map(pt,(cx-D_/2-8,cy-D_/2-8,D_+16,D_+16)),cd); uid[0]+=1; gf._element[0].find(P+'cNvPr').set('id',str(uid[0])); ch=gf.chart; ch.has_legend=False; ch.has_title=False; ch.font.size=Pt(12); se=ch.plots[0].series[0]
            for i in range(len(itv)): z=C['环'][i%len(C['环'])]; q=se.points[i]; q.format.fill.solid(); q.format.fill.fore_color.rgb=RGB.from_string(z); q.format.line.color.rgb=RGB.from_string(C['环缝']); q.format.line.width=Pt(2)
            for q in ch._chartSpace.iter('{http://schemas.openxmlformats.org/drawingml/2006/chart}holeSize'): q.set('val','60')
            T1=re.sub('[（(].*?[）)]','',c['说明'] or c['h'][0]).strip() or g.t; T2=re.sub('(构成|占比|分布|情况|比例|结构|组成|来源|原因)$','',T1); more=bool(tot) and not(T2 in tot['名'] or tot['名'] in T1)
            if tot: f=min(44,D_*.42/wid(tot['值'],1)); y_=cy-f*(1.2 if more else .95); text(s,(cx-D_*.3,y_,D_*.6,f*1.2),[para(bigrun(tot['值'],f),'ctr',100)],'ctr'); text(s,(cx-D_*.28,y_+f*1.23,D_*.56,26),[para(run(tot['名'],min(14,D_*.52/size(tot['名'])),w='Bold'),'ctr',100)],'ctr')
            if more: n_,f2=capfit(T1,D_*.44,2,12,10); text(s,(cx-D_*.23,y_+f*1.23+26,D_*.46,n_*f2*1.3+2),[para(run(T1,f2),'ctr',100)],'t')
            if not tot: n_,f2=capfit(T1,D_*.5,3,17,12); text(s,(cx-D_*.27,cy-n_*f2*.68,D_*.54,n_*f2*1.36),[para(run(T1,f2,w='Bold'),'ctr',104)],'ctr')
            tt=sum(b for _,b in itv); an=90; gp=14
            for i,(a,b) in enumerate(itv):   # 每一段在环外写名字和数
                m=math.radians(an-b/tt*180); an-=b/tt*360; R_=D_/2+30; px,py=cx+R_*math.cos(m),cy-R_*math.sin(m); f=14; ww=max(size(a),size(fmtn(b,c['u'])))*f+14; hh=36; bx=px-ww/2+(ww*.32*math.cos(m)); by=py-hh/2; text(s,(bx,by,ww,hh),[para(run(a,13,w='Bold'),'ctr',95),para(run(fmtn(b,c['u']),15,'黄','Heavy'),'ctr',95)],'ctr')
        else:
            l,rr=ring(s,X,cx,cy,D_,k)
            with ink():
                setink(X,l); t=g.t; r2=two(t) if size(t)>5 else (t,); f=min(30,D_*.44/max(map(size,r2))); text(s,(cx-D_*.3,cy-f*1.35,D_*.6,f*2.7),[para(run(q,f,'反' if l<138 else '白','题'),'ctr',108) for q in r2],'ctr')
        ic=iter(icons_for([z.get('题') or z.get('名') or '' for _,z in A_+B_]))
        for sd,L in((-1,A_),(1,B_)):
            for i,(kind,z) in enumerate(L):
                st,yy,nx,ed,x,ww=pos(sd,i,len(L)); icn=next(ic)
                bx=ed-19 if sd<0 else ed+19; rect(s,(min(nx,bx),yy-.6,abs(bx-nx),1.2),SOLID(C['线'])); shape(s,(nx-4,yy-4,8,8),SOLID(C['强']),'ellipse')
                if kind=='点': badge(s,X,icn,bx+sd*2,yy,36); tx=(x,ww-46,'r') if sd<0 else (ed+48,ww-46,'l'); item(s,X,z,(tx[0],yy-st/2+4,tx[1],st-8),tx[2],va='ctr')
                else: tx=(x,ww-26,'r') if sd<0 else (ed+28,ww-26,'l'); num(s,X,z,(tx[0],yy-min(st,84)/2,tx[1],min(st,84)),tx[2],40,15)
    return 1.12 if c else 1.0,d
def 半环(X,g,y0,y1):   # 大环贴着左边出血，主数字坐在环里，别的沿着环往下走
    if not g.ns or g.ch or g.vs or g.tab or g.tree or g.pics or not 2<=len(g.pts)<=5: return None
    z0=g.hero; it=[('数',z) for z in g.free if z is not z0]+[('点',z) for z in g.pts]
    if z0 not in g.free: return None
    if len(it)>6 or len(it)<3: return None
    H=y1-y0+20; cy=y0+H/2; cx=150; R_=min(214,H*.56); st=H/len(it)
    for k_,z in it:
        if k_=='点' and not fitp(z,470,st-8,lo=13): return None
    def d(s,k):
        for q,a in((1.16,10),(1.0,14)): shape(s,(cx-R_*q,cy-R_*q,2*R_*q,2*R_*q),alpha(C['调'][0],a),'ellipse',alpha(C['线'],55),1)
        shape(s,(cx-R_*.78,cy-R_*.78,R_*1.56,R_*1.56),lin(*C['调'],60),'ellipse',shadow=(18,4,C['影色'],45)); free(s,sector(cx,cy,R_*.86,R_*.92,-62,62),lin(*C['金'],90))
        with ink(): setink(X,LUM(C['调'][0])); num(s,X,z0,(cx-118,cy-62,R_*.78+104,124),'ctr',min(78,(R_*.78+96)/wid(z0['值'],1)),17)
        ic=icons_for([z.get('题') or z.get('名') or z.get('文') or '' for _,z in it])
        for i,(kind,z) in enumerate(it):
            yy=y0-8+(i+.5)*st; dy=yy-cy; nx=cx+math.sqrt(max(0,(R_*1.16)**2-dy*dy)); badge(s,X,ic[i] if not(g.o and kind=='点') else str(i+1-(len(it)-len(g.pts))),nx,yy,42); x=nx+36; w=916-x
            if kind=='点' and not z['题']: item(s,X,z,(x,yy-st/2+3,w,st-6),fs=18,va='ctr')
            elif kind=='点':
                tw=min(200,max(120,size(z['题'])*20+20)); text(s,(x,yy-22,tw,44),[para(run(z['题'],min(21,tw/max(1,size(z['题']))),'绿','Bold'),ls=100)],'ctr'); item(s,X,{**z,'题':''},(x+tw+8,yy-st/2+3,w-tw-8,st-6),fs=18,va='ctr'); rect(s,(x+tw-4,yy-13,1.4,26),SOLID(C['线']))
            else: tw=min(240,wid(z['值'],38)+16); text(s,(x,yy-26,tw,52),[para(bigrun(z['值'],38),ls=100)],'ctr'); text(s,(x+tw+6,yy-22,w-tw-6,44),[para(run(z['名'],18,w='Bold'),ls=100)],'ctr')
            if i<len(it)-1: rect(s,(x,yy+st/2,w,1),grad([(0,C['线'],55),(100,C['线'],0)],0))
    return 1.08,d
def 扇面(X,g,y0,y1):   # 底部中间一个扇面，几瓣对几条，字沿扇面散开
    n=len(g.pts)
    if not 3<=n<=5 or g.ch or g.vs or g.tab or g.tree or g.pics or len(g.free)>3: return None
    R2=min(262,(540-y0)*.6); R1,R0=R2*.56,R2*.49; cx,cy=480,534; seg=180/n; pos=[]
    for i,z in enumerate(g.pts):
        a=180-(i+.5)*seg; m=math.radians(a); px,py=cx+(R2+14)*math.cos(m),cy-(R2+14)*math.sin(m); mid=abs(a-90)<12
        if mid: b=(cx-120,y0+6,240,py-y0-14)
        else:
            w=min(268,(px-50) if a>90 else 910-px); h=(118 if n==5 else 150); b=((px-w) if a>90 else px,max(y0+4,py-h*(.62 if abs(a-90)<60 else .5)),w,h)
        if b[2]<150 or b[3]<54 or not fitp(z,b[2]-10,b[3],lo=12): return None
        pos.append((a,b,px,py,mid))
    fr=g.free; side=[(44,y0+6),(700,y0+6),(700,y0+6)]
    if len(fr)>2 or fr and n==4 : return None
    def d(s,k):
        for q,a in((196,5),(110,7),(26,12)): shape(s,(cx-R2-q,cy-R2-q,2*(R2+q),2*(R2+q)),alpha(C['调'][0],a),'ellipse',alpha(C['线'],a*3+8),1)
        ic=icons_for([z['题'] for z in g.pts])
        for i,(z,(a,b,px,py,mid)) in enumerate(zip(g.pts,pos)):
            hot=i%2==0; f=lin(*(C['调'] if hot else C['冷']),90); free(s,sector(cx,cy,R1,R2,a+seg/2-1.1,a-seg/2+1.1),f,shadow=(8,2,C['影色'],35)); m=math.radians(a); rr=(R1+R2)/2; g_=42; gx,gy=cx+rr*math.cos(m),cy-rr*math.sin(m); col=C['调字'] if hot else C['冷字']; glyph(s,ic[i],(gx-g_/2,gy-g_/2,g_,g_),SOLID(col))
            item(s,X,z,b,'ctr' if mid else 'r' if a>90 else 'l',tf=22,fs=17,va='b' if mid else 'ctr')
            if not mid: q=px+(10 if a<90 else -10)
        shape(s,(cx-R0,cy-R0,2*R0,2*R0),lin(*C['金'],90),'ellipse',shadow=(10,-2,C['影色'],35))
        r2=two(g.t) if size(g.t)>5 else (g.t,); f=min(30,R0*1.4/max(map(size,r2)))
        with ink(): text(s,(cx-R0*.84,cy-R0*.86,R0*1.68,R0*.78),[para(run(q,f,w='题').replace(FILL('白'),SOLID(C['金字'])),'ctr',105) for q in r2],'ctr')
        for z,(x,y) in zip(fr,side): num(s,X,z,(x,y,216,78),'l' if x<400 else 'r',40,15)
    return 1.05,d
def 波路(X,g,y0,y1):   # 一条起伏的路，节点一上一下
    n=len(g.pts)
    fr=g.free; ya=y0
    if not 3<=n<=6 or g.ch or g.vs or g.tab or g.tree or g.pics or len(fr)>4: return None
    y0+=86 if fr else 0; H=y1-y0; x0=104 if n<5 else 72; wl={3:236,4:206,5:184,6:160}[n]; st=(918-wl-x0)/(n-1)   # 最后一项的字也站在竖线右边
    X_=[x0+i*st for i in range(n)]; mid=y0+H*.53; Y_=[mid+(26 if i%2==0 else -26)-(i-(n-1)/2)*12 for i in range(n)]
    ww=lambda i:min(262,2*st-28,918-X_[i]); bx=lambda i:(X_[i]+12,y0+4,ww(i),Y_[i]+17-y0-44) if i%2 else (X_[i]+12,Y_[i]+17+36,ww(i),y1-Y_[i]-17-36)
    for i,z in enumerate(g.pts):
        b=bx(i)
        if b[3]<40 or not fitp(z,b[2],b[3],21,16,lo=12): return None
    def d(s,k):
        for i,z in enumerate(fr): num(s,X,z,(46+i*868/len(fr),ya+2,868/len(fr),80),'ctr',44,15); i and rect(s,(46+i*868/len(fr),ya+16,1,52),alpha(C['线'],60))
        P0=[(-20,mid+60)]+list(zip(X_,Y_))+[(980,Y_[-1]-34)]
        up=curve(P0); dn=curve([(a,b+34) for a,b in P0][::-1]); free(s,up+[('L',*dn[0][1:])]+dn[1:]+[('Z',)],lin(*C['调']),shadow=(14,5,C['影色'],40)); free(s,curve([(a,b+17) for a,b in P0]),None,ln=alpha(C['金'][0],90),lw=1.6); ic=icons_for([z['题'] for z in g.pts])
        for i,z in enumerate(g.pts):
            x,y=X_[i],Y_[i]+17; u=i%2==1; D_=52
            if u: rect(s,(x-.7,y0+8,1.4,y-y0-34),SOLID(C['线'])); item(s,X,z,bx(i),fs=16,tf=21)
            else: rect(s,(x-.7,y+26,1.4,y1-y-20),SOLID(C['线'])); item(s,X,z,bx(i),fs=16,tf=21)
            shape(s,(x-D_/2,y-D_/2,D_,D_),lin(*C['金'],60),'ellipse',shadow=(8,2,C['影色'],45)); text(s,(x-D_/2,y-D_/2,D_,D_),[para(run(f'{i+1:02d}',21,w='Heavy').replace(FILL('白'),SOLID(C['金字'])),'ctr',100)],'ctr')
    return 1.12 if g.o or re.search('计划|安排|步|四季度|路线|下一',g.t+g.say) else .96,d
def 圆链(X,g,y0,y1):   # 大圆一个扣一个，高低错开
    n=len(g.pts)
    if not 3<=n<=5 or g.ch or g.vs or g.tab or g.tree or g.pics or len(g.free)>4: return None
    fr=g.free; h=y1-y0-(84 if fr else 0); ov=.9 if n>=5 else .84; D_=min(h*.86,916/(1+ov*(n-1)),268); 
    if D_<150: return None
    for z in g.pts:
        if not fitp(z,D_*.72,D_*.52,tf=18,fs=15,lo=12): return None
    def d(s,k):
        W=D_*(1+ov*(n-1)); x=480-W/2; am=max(0,min(h-D_-8,D_*.52)); yb=y0+max(4,(h-D_-am)/2); P_=[(x+i*D_*ov,yb+(am if i%2==0 else 0)) for i in range(n)]; X.inf and free(s,curve([(-10,yb+D_/2+am+30)]+[(a+D_/2,b+D_/2) for a,b in P_]+[(970,yb+D_/2-20)]),None,ln=alpha(C['线'],55),lw=2)
        for q in(0,1):
            for i,z in enumerate(g.pts):
                if (i%2==0)!=(q==0): continue
                a,b=P_[i]; hot=i%2==0; f=C['调'] if hot else C['白板']; shape(s,(a,b,D_,D_),lin(*C['金'],60),'ellipse',shadow=(14,4,C['影色'],45)); shape(s,(a+6,b+6,D_-12,D_-12),lin(*f,60),'ellipse')
                with ink():
                    setink(X,LUM(f[0])); badge(s,X,icons_for([v['题'] for v in g.pts])[i],a+D_/2,b+D_*.17,30,False); item(s,X,z,(a+D_*.14,b+D_*.27,D_*.72,D_*.54),'ctr',tf=18,fs=15,va='ctr')
        if fr:
            m=len(fr); w=860/m
            for i,z in enumerate(fr): num(s,X,z,(50+i*w,y1-80,w,80),'ctr',42,15)
    return 1.0,d
def 斜柱(X,g,y0,y1):   # 一排斜切的高柱，越往右越高，出血到页底
    n=len(g.pts)
    if not 3<=n<=5 or g.ch or g.vs or g.tab or g.tree or g.pics or len(g.free)>3: return None
    fr=g.free; W=900/n; sk=34; 
    for z in g.pts:
        if not fitp(z,W-58,150,lo=12): return None
    def d(s,k):
        top=[y0+(126-i*26/(n-1) if fr else 34-i*10) for i in range(n)]; ic=icons_for([z['题'] for z in g.pts])
        for i,z in enumerate(g.pts):
            x=26+i*W; t=top[i]; dx=lambda y:(540-y)/(540-y0)*sk; hot=i%2==0; f=C['调'] if hot else C['冷']; poly(s,[(x+dx(t),t),(x+W-10+dx(t),t),(x+W-10,540),(x,540)],lin(*f,90),shadow=(10,3,C['影色'],40)); poly(s,[(x+dx(t),t),(x+W-10+dx(t),t),(x+W-10+dx(t+5),t+5),(x+dx(t+5),t+5)],lin(*C['金']))
            with ink():
                setink(X,LUM(f[0])); text(s,(x+dx(t)+W-104,t+10,84,50),[para(run(f'{i+1:02d}',38,'黄','Heavy'),'r',100)],'ctr'); glyph(s,ic[i],(x+dx(t)+18,t+18,38,38),SOLID(C['强'])); item(s,X,z,(x+30,t+78,W-58,540-t-96),fs=19 if n<=3 else 17,tf=26 if n<=3 else 22); g_=min(W*.62,150); glyph(s,ic[i],(x+W-g_-26,540-g_-8,g_,g_),alpha(C['强'],13))
        m=len(fr)
        for i,z in enumerate(fr): num(s,X,z,(46+i*300,y0+9,280,84),'l',46,16)
    return 1.02,d
def 居中(X,g,y0,y1):   # 图表站在中间的台面上，两边是要点和数字
    if len(g.ch)!=1 or g.vs or g.tab or g.tree or g.pics or not 2<=len(g.pts)+len(g.ns)<=8 or not g.ns: return None
    c=g.ch[0]
    if len(c['c'])>8: return None
    w=438; x=480-w/2; H=y1-y0; cb=AChart(c)
    if cb.fit(w,H-70)[0]<0: return None
    L=[('数',z) for z in g.ns]; R_=[('点',{k:v for k,v in z.items() if k!='数'}) for z in g.pts]
    if abs(len(L)-len(R_))>1: L,R_=(L[:-1],[L[-1]]+R_) if len(L)>len(R_) else (L+[R_[0]],R_[1:])
    for sd in(L,R_):
        for kd,z in sd:
            if kd=='点' and not fitp(z,196,H/len(sd)-14,lo=12): return None
    def d(s,k):
        bh=54; free(s,[('M',x-46,y1-8),('C',x+40,y1-bh,x+w-40,y1-bh,x+w+46,y1-8),('C',x+w-60,y1+24,x+60,y1+24,x-46,y1-8),('Z',)],lin(*C['调']),shadow=(16,6,C['影色'],45)); free(s,[('M',x-10,y1-14),('C',x+70,y1-bh+6,x+w-70,y1-bh+6,x+w+10,y1-14),('C',x+w-90,y1+8,x+90,y1+8,x-10,y1-14),('Z',)],alpha(C['金'][0],85))
        with ink(): cb.draw(s,X,(x,y0+6,w,H-44),1,k)
        ic=iter(icons_for([z.get('名') or z.get('题') for _,z in L+R_]))
        for sd,q in((0,L),(1,R_)):
            st=(H-6)/len(q)
            for i,(kd,z) in enumerate(q):
                yy=y0+4+i*st; b=(38,yy,204,st-8) if sd==0 else (x+w+22,yy,204,st-8); icn=next(ic); al='r' if sd==0 else 'l'
                if kd=='数': num(s,X,z,b,al,44 if z is not g.hero else 50,15)
                else: item(s,X,z,b,al,tf=20,va='ctr')
                e=(b[0]+b[2]+4 if sd==0 else b[0]-10); rect(s,(e,yy+st*.18,3,st*.56),lin(*C['金'],90))
    return 1.06,d
def 山脊(X,g,y0,y1):   # 走势画成一道山脊，铺满页底，数值立在山头
    c=next((d for d in g.ch if len(d['v'])==1 and 3<=len(d['c'])<=7 and d['time'] and min(d['v'][0])>0 and not K.PLAN.search(d['c'][-1])),None)
    if not c: return None
    q=G_(); q.__dict__.update(g.__dict__); q.ch=[d for d in g.ch if d is not c]; hb=236; r=lay(rest(q),(46,y0+8,868,540-hb-y0-14)) if rest(q) else None
    if not r or 540-hb-y0<150: return None
    def d(s,k):
        v=c['v'][0]; n=len(v); lo,hi=min(v),max(v); st=960/n; amp=62*min(1,(hi-lo)/hi/.2); yy=lambda z:540-hb+84+(62-amp)*.5+(1-(z-lo)/((hi-lo) or 1))*amp;   # 差得少就画得平
        P_=[((i+.5)*st,yy(z)) for i,z in enumerate(v)]; Pn=[(-30,P_[0][1]+26)]+P_+[(990,P_[-1][1]-(14 if v[-1]>=v[-2] else -20))]
        for dy,f in((-20,alpha(C['调'][0],26)),(0,lin(*C['调'],90))): cv=curve([(a,b+dy+(16*math.sin(a/90) if dy else 0)) for a,b in Pn]); free(s,cv+[('L',990,540),('L',-30,540),('Z',)],f,shadow=(14,-3,C['影色'],30) if not dy else None)
        free(s,curve(Pn),None,ln=SOLID(C['金'][0]),lw=3); hot=n-1 if (growth(c) or (0,0))[0] else v.index(hi)
        for i,(x,y) in enumerate(P_):
            big_=i==hot; fs=46 if big_ else 34; shape(s,(x-9,y-9,18,18),lin(*C['金'],60),'ellipse','<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>',2,shadow=(6,2,C['影色'],45)); lab=fmtn(v[i],c['u']); w=wid(lab,fs)+16; text(s,(x-w/2,y-fs*1.24-12,w,fs*1.2),[para(bigrun(lab,fs),'ctr',100)],'ctr')
            with ink(): setink(X,LUM(C['调'][0])); text(s,(x-st/2,y+20,st,30),[para(run(c['c'][i],18,w='Bold'),'ctr',100)],'ctr')
        with ink():
            setink(X,LUM(C['调'][0])); gr=growth(c); z=(c['说明'] or c['h'][0])+(('：'+gr[0]) if gr else ''); text(s,(46,502,868,26),[para(run(z,16,'黄','Bold'),'ctr',100)],'ctr')
        r(s,X,k)
    return 1.1,d
def 领奖台(X,g,y0,y1):   # 排名：前三名站台子，后面的列在旁边
    c=next((d for d in g.ch if len(d['v'])==1 and len(d['c'])>=5 and not d['time'] and not ordered(d['c']) and max(map(size,d['c']))<=7 and min(d['v'][0])>=0),None)
    if not c or len(g.ch)>1 or g.vs or g.tab or g.tree or g.pics: return None
    it=sorted(zip(c['c'],c['v'][0]),key=lambda q:-q[1]); L=rest(g,('图表',)); r=lay(L,(556,y0+8,366,y1-y0-10)) if L else None
    if L and not r: return None
    if len({v for _,v in it[:4]})<4: return None   # 前几名有并列就不排名次
    def d(s,k):
        f=min(18,430/size(c['说明'] or c['h'][0])); text(s,(44,y0+4,460,30),[para(run('▍',f,'黄')+run(c['说明'] or c['h'][0],f,w='Bold'),ls=100)],'ctr'); m=it[0][1]; H=540-y0; low=it[3:]; ly=540-46-len(low)*0; W=150; bx=48; bot=540-96; ht=lambda v:(bot-y0-150)*(.42+.58*(v/m)**1.6)
        for sl,j in((0,1),(1,0),(2,2)):
            a,v=it[j]; x=bx+sl*W; h=ht(v); y=bot-h; hot=j==0; f1=C['金'] if hot else C['调']; poly(s,[(x,y),(x+16,y-14),(x+W+(16 if sl==2 or hot else 0)-0,y-14),(x+W,y)],alpha(hx_(f1[0],.35),100)); shape(s,(x,y,W,h),lin(*f1,90),shadow=(10,2,C['影色'],35))
            with ink():
                setink(X,LUM(f1[0])); text(s,(x,y+8,W,54),[para(run(str(j+1),44,'黄' if not hot else '白','Heavy').replace(FILL('白'),SOLID(C['金字'])),'ctr',100)],'ctr'); fs=min(20,(W-14)/size(a)); text(s,(x,y+h-36,W,30),[para(run(a,fs,w='Bold').replace(FILL('白'),SOLID(C['金字'] if hot else C['调字'])),'ctr',100)],'ctr')
            fs=44 if hot else 34; text(s,(x-6,y-18-fs*1.2,W+20,fs*1.2),[para(bigrun(fmtn(v,c['u']),fs),'ctr',100)],'ctr')
        n=len(low); w=3*W/n; poly(s,[(0,bot),(bx+3*W+34,bot),(bx+3*W,540),(0,540)],lin(*C['冷'],0))
        with ink():
            setink(X,LUM(C['冷'][0]))
            for i,(a,v) in enumerate(low): x=bx+i*w; text(s,(x,bot+10,w,30),[para(run(f'{1+sum(u>v for _,u in it)} ',15,'黄','Heavy')+run(a,min(15,(w-22)/size(a)),w='Bold'),'ctr',100)],'ctr'); text(s,(x,bot+40,w,36),[para(bigrun(fmtn(v,c['u']),min(24,(w-10)/wid(fmtn(v,c['u']),1))),'ctr',100)],'ctr')
        if r: r(s,X,k)
    return 1.04,d
def less(g,**k): q=G_(); q.__dict__.update(g.__dict__); q.__dict__.update(k); return q
def star_(g):   # 能放大当主图的照片
    if g.pair: return None
    L=[p for p in g.pics if p.kind=='照片' and p.w>=640 and .72<=p.r<=2.3]; return next((p for p in L if p.main),None) or (max(L,key=lambda p:min(p.w,1600)*min(p.h,1200)) if L else None)
def 斜图(X,g,y0,y1):   # 主照片斜切着贴住右边，出血到页边
    p=star_(g)
    if not p: return None
    q=less(g,pics=[z for z in g.pics if z is not p]); r=None
    if not rest(q): return None
    for e in(0,84):   # 字多就让照片窄一点
        r=lay(rest(q),(44,y0+8,480+e,y1-y0-8))
        if r: break
    if not r: return None
    def d(s,k):
        yt=y0-4; shot(s,X,p,quad((612+e,yt),(960,yt),(960,540),(540+e,540))); poly(s,[(600+e,yt),(607+e,yt),(535+e,540),(528+e,540)],lin(*C['金'],90)); poly(s,[(590+e,yt),(594+e,yt),(522+e,540),(518+e,540)],alpha(C['调'][0],80))
        if p.cap: f=min(16,330/size(p.cap)); w=size(p.cap)*f+44; poly(s,[(960-w,540-52),(960,540-52),(960,540-18),(960-w-9,540-18)],lin(*C['调'],0)); text(s,(960-w+6,540-52,w-14,34),[para(run(p.cap,f,w='Bold').replace(FILL('白'),SOLID(C['调字'])),'ctr',100)],'ctr')
        r(s,X,k)
    return 1.14,d
def 斜叠(X,g,y0,y1):   # 两到四张照片叠成一列，斜切着贴住右边
    n=len(g.pics)
    if g.pair or not 2<=n<=4 or any(p.kind!='照片' or p.r<.9 for p in g.pics) or not rest(less(g,pics=[])): return None
    r=None
    for e in(0,70):
        r=lay(rest(less(g,pics=[])),(44,y0+8,500+e,y1-y0-8))
        if r: break
    if not r: return None
    def d(s,k):
        yt=y0-4; H=540-yt; ex=lambda y:630+e-72*(y-yt)/H; g_=6; wt=[1.25 if z is star_(g) and n>2 else 1 for z in g.pics]; y=yt
        poly(s,[(ex(yt)-12,yt),(ex(yt)-5,yt),(ex(540)-5,540),(ex(540)-12,540)],lin(*C['金'],90)); poly(s,[(ex(yt)-22,yt),(ex(yt)-18,yt),(ex(540)-18,540),(ex(540)-22,540)],alpha(C['调'][0],80))
        for i,p in enumerate(g.pics):
            h=(H-g_*(n-1))*wt[i]/sum(wt); b=y+h; shot(s,X,p,quad((ex(y),y),(960,y),(960,b),(ex(b),b)),shadow=False)
            if p.cap: f=min(14.5,320/size(p.cap)); w=size(p.cap)*f+36; poly(s,[(960-w,b-34),(960,b-34),(960,b-6),(960-w-7,b-6)],lin(*C['调'],0)); text(s,(960-w+4,b-34,w-10,28),[para(run(p.cap,f,w='Bold').replace(FILL('白'),SOLID(C['调字'])),'ctr',100)],'ctr')
            y=b+g_
        r(s,X,k)
    return 1.15,d
def 弧图(X,g,y0,y1):   # 主照片装在大圆里，从右边探进来
    p=star_(g)
    if not p or p.r>1.9: return None
    H=540-y0; R_=min(276,H*.55); cx,cy=960-R_*.62,y0+R_+20; q=less(g,pics=[z for z in g.pics if z is not p]); r=lay(rest(q),(44,y0+8,cx-R_-34-44,y1-y0-8)) if rest(q) else None
    if not r: return None
    def d(s,k):
        for v,a in((34,9),(18,16)): shape(s,(cx-R_-v,cy-R_-v,2*(R_+v),2*(R_+v)),alpha(C['调'][0],a),'ellipse',alpha(C['线'],50),1)
        shape(s,(cx-R_-7,cy-R_-7,2*R_+14,2*R_+14),lin(*C['金'],60),'ellipse',shadow=(14,4,C['影色'],45)); shot(s,X,p,ring_(cx,cy,R_),shadow=False)
        if p.cap: f=min(16,320/size(p.cap)); w=size(p.cap)*f+40; tag(s,X,p.cap,(cx-w/2-30,min(540-46,cy+R_-52),w,34),f,0)
        r(s,X,k)
    return 1.1,d
def 铺景(X,g,y0,y1):   # 照片铺在页底，上沿是一道起伏，数字压在照片上
    p=star_(g)
    if not p or len(g.pics)>1 or not 1<=len(g.ns)<=4 or p.r<1.2: return None
    hb=212; r=lay(rest(less(g,pics=[]),('数字',)),(46,y0+8,868,540-hb-y0-6))
    if not r: return None
    def d(s,k):
        top=540-hb; e=[(-10,top+34),(180,top+10),(420,top+30),(680,top+6),(970,top+30)]; cv=curve(e); free(s,[(c[0],*[v-(10 if i%2 else 0) for i,v in enumerate(c[1:])]) for c in cv]+[('L',970,540),('L',-10,540),('Z',)],lin(*C['金'],0)); shot(s,X,p,cv+[('L',970,540),('L',-10,540),('Z',)],shadow=False); free(s,cv+[('L',970,540),('L',-10,540),('Z',)],grad([(0,C['调'][1],8),(48,C['调'][1],56),(100,C['调'][1],86)],90)); n=len(g.ns); w=860/n
        with ink():
            setink(X,LUM(C['调'][1]))
            for i,z in enumerate(g.ns): num(s,X,z,(50+i*w,top+66,w,108),'ctr',62 if z is g.hero else 50,17); i and rect(s,(50+i*w,top+84,1,74),alpha(C['金'][0],60))
            if p.cap: f=min(13,300/size(p.cap)); text(s,(620,512,316,22),[para(run(p.cap,f),'r',100)],'ctr')
        r(s,X,k)
    return 1.12,d
def 圆图(X,g,y0,y1):   # 图配字：照片装进圆里，一高一低，字跟在下面
    if not g.pair or g.ch or g.vs or g.tab or g.tree or g.ns: return None
    ps,it=g.pics,g.p['要点']; n=len(it)
    if not 3<=n<=5 or any(p.kind!='照片' for p in ps): return None
    E_=[extra(p.cap,z) for p,z in zip(ps,it)]; ex=22 if any(E_) else 0; cw=880/n; H=y1-y0-ex; D_=min(cw-24,H-150,226); zz=min(40,H-D_-118); 
    if D_<130 or zz<0 or any(not fitp({'题':'','文':z['文']},cw-26,H-D_-zz-52,fs=16,lo=12) for z in it): return None
    def d(s,k):
        P_=[(40+(i+.5)*cw,y0+D_/2+8+(zz if i%2 else 0)) for i in range(n)]; free(s,curve([(-10,P_[0][1]+30)]+P_+[(970,P_[-1][1]-30)]),None,ln=alpha(C['线'],70),lw=2)
        for i,((cx,cy),p,z) in enumerate(zip(P_,ps,it)):
            shape(s,(cx-D_/2-5,cy-D_/2-5,D_+10,D_+10),lin(*C['金'],60),'ellipse',shadow=(12,4,C['影色'],45)); shot(s,X,p,ring_(cx,cy,D_/2),shadow=False); t=z['题'] or p.cap; yy=cy+D_/2-14
            if t: f=min(19,(cw-40)/size(t)); lw=max(size(t)*f/.78+14,96); tag(s,X,(f'{i+1}  ' if g.o else '')+t,(cx-lw/2,yy,lw,34),f,0)
            b={'题':'','文':z['文']}; hh=y1-yy-42-ex
            if E_[i]: text(s,(cx-cw/2+8,yy+38,cw-16,20),[para(run(E_[i],max(8.5,min(13,(cw-20)/size(E_[i]))),'黄','Bold'),'ctr',100)],'ctr')
            item(s,X,b,(cx-cw/2+13,yy+42+ex,cw-26,hh),'ctr',fs=16)
    return 1.16,d
def 胶片(X,g,y0,y1):   # 几张照片斜切成一条，横贯整页
    if g.pair or not 3<=len(g.pics)<=6 or any(p.kind!='照片' for p in g.pics): return None
    q=less(g,pics=[]); n=len(g.pics); hb=218 if n<=4 else 180; r=lay(rest(q),(46,y0+8,868,540-hb-y0-30)) if rest(q) else None
    if not r: return None
    def d(s,k):
        t=540-hb-6; b=540-6; sl=46; W=(960+sl)/n; poly(s,[(0,t-8),(960,t-8),(960,540),(0,540)],lin(*C['调'],0))
        for i,p in enumerate(g.pics):
            a=-sl+i*W+(sl if i else 0); x0=i*W-(sl if i==0 else 0); L=[(max(0,i*W),t),(min(960,(i+1)*W-6),t),(min(960,(i+1)*W-6-sl),b),(max(0,i*W-sl),b)]
            if i==n-1: L[1]=(960,t); L[2]=(960,b)
            shot(s,X,p,quad(*L),shadow=False)
            lx=max(0,i*W-sl); capbar(s,X,p.cap,(lx,t,L[2][0]-lx,b-t),'ctr')
        r(s,X,k)
    return 1.1,d
def folk(s,X,ps,base,y0,y1):   # 人物：圆头像一高一低，名字、职务、介绍跟在下面
    n=len(ps); cw=min(290,880/n); x0=480-cw*n/2; H=y1-y0; D_=min(cw-50,H*.42,190); zz=min(30,H*.06); P_=[(x0+(i+.5)*cw,y0+D_/2+10+(zz if i%2 else 0)) for i in range(n)]; free(s,curve([(-10,P_[0][1]+40)]+P_+[(970,P_[-1][1]-30)]),None,ln=alpha(C['线'],70),lw=2)
    for i,((cx,cy),q) in enumerate(zip(P_,ps)):
        p=Pic({'文件':q['图'],'类':'人像'},base); im=p.im
        if im.mode=='RGBA' and im.getchannel('A').getextrema()[0]<20: b=im.getchannel('A').point(lambda v:255*(v>40)).getbbox(); im=im.crop(b); p.im=im; p.w,p.h=im.size; p.r=p.w/p.h
        p.at='上'; shape(s,(cx-D_/2-6,cy-D_/2-6,D_+12,D_+12),lin(*C['金'],60),'ellipse',shadow=(12,4,C['影色'],45)); shape(s,(cx-D_/2,cy-D_/2,D_,D_),lin(*C['调'],90),'ellipse'); shot(s,X,p,ring_(cx,cy,D_/2),shadow=False)
        y=cy+D_/2+12; f=min(27,(cw-20)/size(q['名'])); text(s,(cx-cw/2+6,y,cw-12,38),[para(run(q['名'],f,'绿','题'),'ctr',100)],'ctr'); y+=42
        if q['职']: f=min(16,(cw-60)/size(q['职'])); lw=size(q['职'])*f/.76+16; tag(s,X,q['职'],(cx-lw/2,y,lw,30),f,0); y+=40
        if q['介绍']:
            hh=y1-y; b={'题':'','文':q['介绍']}; fs=fitp(b,cw-30,hh,fs=17,lo=11)
            if not fs: raise ValueError('人物介绍太长，每人压到 40 字以内')
            item(s,X,b,(cx-cw/2+15,y,cw-30,hh),'ctr' if lines(q['介绍'],fs,cw-30)<=3 else 'l',fs=fs)
def hx_(c,k): return ''.join(f'{round(int(c[i:i+2],16)+(255-int(c[i:i+2],16))*k):02X}' for i in(0,2,4))
def 分区(X,g,y0,y1):   # 兜底：一格一格切
    r=lay(rest(g),(46,y0+8,868,y1-y0-8)); return (.5,lambda s,k:r(s,X,k)) if r else None
FALL=[]   # 画到一半换掉的构图，测试时看
FULL=('斜图','斜叠','弧图','铺景','胶片','斜分','铺底','阶梯','斜柱','扇面','山脊','领奖台')
COMP=[斜图,斜叠,弧图,铺景,圆图,胶片,领奖台,山脊,斜分,铺底,阶梯,对峙,环心,半环,扇面,波路,圆链,斜柱,居中,分区]
# ---------- 整页
def base(s,X):
    for r in X.el:
        if r[0]=='底': part(X,r,s)
    if X.J.get('底光'):
        rect(s,(0,0,960,540),grad([(0,C['调'][0],52),(55,C['调'][0],0)],50)); rect(s,(0,0,960,540),grad([(0,C['冷'][0],0),(62,C['冷'][0],0),(100,C['冷'][0],38)],40))
        for q in(210,262,320,384): free(s,[('M',960,540-q)]+[('C',*b,*c,*d) for _,b,c,d in arc(960,540,q,90,180)],None,ln=alpha(C['金'][1],20),lw=1)
def head(s,X,t,sub='',ch=None): pass
def sayf(X,t,say,ch):   # 标题右边给一句话留了多宽，能用多大的字
    J=X.J; m=J['题']; x=m['框'][0]; fs=min(m['字'],380/size(t)); x=480-size(t)*fs*1.03/2 if m.get('中') else x; x1=x+size(t)*fs*1.04; r=960-m['右']; r_=r-20
    if ch:
        L,i=ch; W_=sum(size(z)*13+28 for z in L)
        if J['导航']=='签' and W_-2*len(L)<r-x1-30: r_=r-W_-20
        elif J['导航']=='码': r_=r-size(L[i])*14-12-24-62
        else: r_=r-size(L[i])*14-10-24-len(L)*20
    return x1,r_,min(19,(r_-x1-34)/size(say))
def saytop(s,say,y): f=min(20,700/size(say)); text(s,(46,y,868,34),[para(run('▍',f,'黄')+run(say,f,w='Bold'),ls=100)],'ctr')
def title(s,X,t,say,ch):
    J=X.J; m=J['题']; x,y,w,h=m['框']; fs=min(m['字'],(560 if J['话']!='题旁' else 380)/size(t)); x=480-size(t)*fs*1.03/2 if m.get('中') else x; e=part(X,'标题0',s,(x,y,max(w,size(t)*fs+20),h)); settext(e,t,fs); nowrap(e,al='l'); [z.set('typeface',m['体']) for z in e.iter(A+'latin',A+'ea')]; x1=x+size(t)*fs*1.04
    r=960-m['右']
    with ink():
        setink(X,m['亮'])
        if ch:
            L,i=ch
            if J['导航']=='签' and sum(size(z)*13+26 for z in L)<r-x1-30:
                a=r
                for j,z in reversed(list(enumerate(L))): lw=size(z)*13+22; a-=lw+6; shape(s,(a,m['航'],lw,24),lin(*C['金']) if i==j else alpha(C['白板'][0],88),'roundRect',adj=50000); text(s,(a,m['航'],lw,24),[para(run(z,12.5,w='Bold').replace(FILL('白'),SOLID(C['金字'] if i==j else '3A3A3A')),'ctr',100)],'ctr')
                r=a
            elif J['导航']=='码':
                z=L[i]; tw=size(z)*14+12; text(s,(r-tw,m['航']-2,tw,28),[para(run(z,14,w='Bold'),'r',100)],'ctr'); text(s,(r-tw-62,m['航']-9,54,42),[para(run(f'{i+1:02d}',32,'黄','Heavy'),'r',100)],'ctr'); rect(s,(r-tw-2,m['航']+2,1.4,20),SOLID(C['线']))
            else:
                z=L[i]; tw=size(z)*14+10; n=len(L); text(s,(r-tw,m['航'],tw,24),[para(run(z,13.5,w='Bold'),'r',100)],'ctr')
                for j in range(n): rect(s,(r-tw-14-(n-j)*20,m['航']+9,15,5),SOLID(C['强'] if j==i else C['线']),'parallelogram')
        if say and J['话']=='题旁': _,r_,f=sayf(X,t,say,ch); text(s,(x1+12,y,r_-x1,h),[para(run('│ ',f,'黄')+run(say,f,w='Bold'),ls=100)],'ctr')
    y0=J['顶']
    if say and J['话']=='题下':
        f=min(J['话号'],620/size(say)); tw=size(say)*f*1.02; b=J['话框']; text(s,(170,b[0],620,b[1]),[para(run(say,f,'绿','题'),'ctr',100)],'ctr')
        for q in(-1,1): cx=480+q*(tw/2+70); rect(s,(cx-46,b[0]+b[1]/2-.7,92,1.4),grad([(0,C['线'],0 if q<0 else 95),(100,C['线'],95 if q<0 else 0)],0)); shape(s,(480+q*(tw/2+18)-4,b[0]+b[1]/2-4,8,8),SOLID(C['强']),'diamond')
    if say and J['话']=='底条': pass
    return y0
def page_people(s,X,p,k,base_,ch):
    J=X.J; base(s,X); y0,y1=J['顶'],J['底']; say=p['一句话']; bar=say and J['话']=='底条'
    if say and J['话']=='题旁' and sayf(X,p['标题'],say,ch)[2]<12.5: saytop(s,say,y0); y0+=36; say=''
    setink(X,J['底色']['亮']); folk(s,X,p['人物'],base_,y0+4,y1-(44 if bar else 0)); title(s,X,p['标题'],say,ch); X.hist=getattr(X,'hist',[])+['人物']
    if bar: f=min(20,700/size(say)); w=size(say)*f+120; tag(s,X,say,(480-w/2,y1-34,w,36),f)
    return ['人物']
def order_(X,g,y0,y1,k):
    o=[]
    for i,f in enumerate(COMP):
        z=f(X,g,y0,y1)
        if z: n=f.__name__; o.append((z[0]-(.4 if g.o and n in('环心','半环','扇面','居中') else 0)+X.J.get('偏好',{}).get(n,0)-.6*X.hist.count(n)-(.25 if X.hist[-1:]==[n] else 0),n,z[1]))
    return sorted(o,key=lambda z:-z[0])
def page(s,X,p,k,M,pics,ts,ch):
    J=X.J; g=digest(p,pics,ts); X.hist=getattr(X,'hist',[]); base(s,X); y1=J['底']
    say=p['一句话']; bar=say and J['话']=='底条'; Y1=y1-(44 if bar else 0); y0=J['顶']
    for d in p['图表']:
        if not d.get('点亮') and len(d['v'])==1 and not d['time'] and not ordered(d['c']) and not growth({**d}):
            for z in(p['一句话'],' '.join(q['题'] for q in p['要点'])):
                m=[c for c in d['c'] if size(c)>=2 and (c in z or len(c)>3 and c[:-1] in z)]
                if len(m)==1: d['点亮']=m[0]
                if m: break
    for q in pics:
        if size(q.cap)>36: raise ValueError(f'图片说明“{q.cap[:8]}…”太长，压到 20 个字以内')
    Q[1]=M; Q[2]=868; Q[0]=868*(Y1-y0); small=say and J['话']=='题旁' and sayf(X,p['标题'],say,ch)[2]<12.5; at=lambda a,b,m:[(*z,m) for z in order_(X,g,a,b,k)]
    if bar: o=sorted([z for z in at(y0,Y1,'底') if z[1] not in FULL]+[z for z in at(y0+40,y1,'顶') if z[1] in FULL],key=lambda z:-z[0]) or at(y0+40,y1,'顶')
    else: o=at(y0+38,y1,'顶') if small else at(y0,y1,'')
    if not o: raise ValueError('这页东西太多，一页放不下，拿掉一样或者拆成两页')
    T=s.shapes._spTree; n0=len(T); R0=set(s.part.rels); err=None
    for _,n,d,m in o:
        setink(X,J['底色']['亮'])
        try: d(s,k); break
        except Exception as e:
            err=err or e; FALL.append((n,repr(e)[:80]))
            for z in list(T)[n0:]: T.remove(z)
            for r in set(s.part.rels)-R0: s.part.drop_rel(r)
    else: raise err
    setink(X,J['底色']['亮']); X.hist.append(n); title(s,X,p['标题'],'' if small else say,ch)
    if m=='顶': saytop(s,say,y0)
    elif m=='底': f=min(20,700/size(say)); w=size(say)*f+120; tag(s,X,say,(480-w/2,y1-34,w,36),f)
    M.now=[n]; return [n]
Skin.turnof=turnof
# ---------- 封面、目录
def brush(s,X,t,gold,x,y,w,h,al='l'):   # 毛笔字一字一框，大小、颜色跟着原封面的字走
    J=X.J['封面']; st=J['字']; m=max(q['号'] for q in st); r=(t,) if len(t)<=6 else two(t); n=max(map(len,r)); u=min(w/(n*.98+.2),h/len(r)/1.12,J.get('大',150)); k=0
    for j,q in enumerate(r):
        x0=x+(w-len(q)*u*.98)/2 if al=='ctr' else x+j*u*.35
        for z in q:
            f=st[k%len(st)]; g=max(.84,f['号']/m); fs=u*1.16*(g if len(st)>1 else 1); cx=x0+u*.49; cy=y+h/2+(j-(len(r)-1)/2)*u*1.14+(u*.05 if k%2 else -u*.04); fill=FILL('黄') if z in gold else f['填'] or SOLID('FFFFFF')
            uid[0]+=1; s.shapes._spTree.append(parse_xml(f'<p:sp xmlns:p="{P[1:-1]}" xmlns:a="{NS}"><p:nvSpPr><p:cNvPr id="{uid[0]}" name="题字 {uid[0]}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{pt(cx-u)}" y="{pt(cy-fs*.68)}"/><a:ext cx="{pt(2*u)}" cy="{pt(fs*1.36)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="none" lIns="0" rIns="0" tIns="0" bIns="0" anchor="ctr"/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="zh-CN" sz="{int(fs*100)}" dirty="0">{fill}{f["效"]}<a:latin typeface="{J["体"]}"/><a:ea typeface="{J["体"]}"/></a:rPr><a:t>{esc(z)}</a:t></a:r></a:p></p:txBody></p:sp>'.replace('xmlns:a="'+NS+'" xmlns:a=','xmlns:a='))); x0+=u*.98; k+=1
def cover(X,c,base):
    s=X.cover; J=X.J['封面']; t=re.sub(r'\s','',c['标题']) if all(ord(z)>127 or z==' ' for z in c['标题']) else c['标题']; sub=c['副标题']; who=c.get('署名',''); b=J['框']; x,y,w,h=J.get('区') or [max(36,b[0]*960+16),max(26,b[1]*540+18),max(430,min(700,(b[2]-b[0])*960)),max(150,min(250,(b[3]-b[1])*540-40))]; al=J.get('齐','l')
    for r,*b in J.get('添',[]):
        if r in X.inf and not c.get('图'): part(X,r,s,tuple(b) or tuple(v*k for v,k in zip(X.inf[r]['框'],(960,540,960,540))))
    w=min(w,J.get('宽',999)); L=[dict(z) for z in J['槽'] if z['号']<=38 and z['框'][1]>.42] if not J.get('区') else []
    if L and (L[0]['底'] or L[0]['框'])[2]*960<max(230,size(sub)*15): L=[]
    if L:
        b=L[0]['底'] or L[0]['框']; h=min(h,b[1]*540-y-10); q=L[1]['底'] or L[1]['框'] if len(L)>1 else None; n=size(who)*17+60
        if b[0]<.03: L[0].update(框=[(x+6)/960,b[1],min(.6,b[2]+b[0]-(x+6)/960),b[3]],底=None); b=L[0]['框']
        if not q or abs(q[0]-b[0])>.05 or q[1]<b[1]+b[3]-.01: L[1:]=[dict(框=[b[0],b[1]+b[3]+.022,n/960,.063],底=None,号=17,亮=L[0]['亮'])]
    if c.get('图'):
        p=Pic(c['图'],base); im=ImageOps.fit(p.im.convert('RGB'),(1160,1080),Image.LANCZOS,centering=(.5,.42)); m=Image.new('L',(1160,1)); [m.putpixel((i,0),int(255*min(1,max(0,(i-60)/560))**1.2)) for i in range(1160)]; im.putalpha(m.resize((1160,1080))); buf=io.BytesIO(); im.save(buf,'PNG'); buf.seek(0); e=part(X,'铺图',s,(380,0,580,540)); _,rid=s.part.get_or_add_image_part(buf); bf=e.find(P+'blipFill'); bf.find(A+'blip').set(R+'embed',rid); [bf.remove(z) for z in bf.findall(A+'srcRect')]; [q.getparent().remove(q) for q in list(e.iter(A+'ln'))]
    with ink():
        setink(X,J.get('亮',40))
        if all(ord(z)>127 for z in t) and len(t)<=14: brush(s,X,t,c.get('亮字',''),x,y,w,h,al)
        else: r=two(t) if size(t)>10 else (t,); fs=min(64,w/max(map(size,r))/1.02); text(s,(x,y,w+60,h),[para(run(q,fs,'黄','题'),al,112) for q in r],'ctr')
        for z,q,lo in zip(L[:2],(sub,who),(25,17)):
            if not q: continue
            b=[v*k for v,k in zip(z['底'] or z['框'],(960,540,960,540))]; hold=bool(z['底']); f=min(max(z['号'],lo) if not hold else 24,(b[2]-(50 if hold else 0))/size(q)/1.05); f=min(f,30); setink(X,z['亮']); a_='ctr' if hold or al=='ctr' else 'l'
            if q is who and not hold: tag(s,X,q,(b[0],b[1],size(q)*17+60,34),17,0)
            else: text(s,(b[0],b[1],b[2]+(0 if hold else 16),b[3]),[para(run(q,f if q is not who else min(f,21),w='Bold'),a_,100)],'ctr')
        if not L:
            f=min(23,(w-60)/size(sub)); bw=size(sub)*f+80; bx=x+(w-bw)/2 if al=='ctr' else x; tag(s,X,sub,(bx,y+h+16,bw,42),f,0)
            if who: text(s,(x if al!='ctr' else x+(w-300)/2,y+h+72,300 if al=='ctr' else 460,30),[para(run(who,17,w='Bold'),al,100)],'ctr')
def toc(X,s,L,sub):
    sub=['、'.join(v for v in z.split('、') if v.strip()) or L[i] for i,z in enumerate(sub)]
    [s.shapes._spTree.remove(e) for e in list(s.shapes._spTree)[2:]]; base(s,X); setink(X,X.J['底色']['亮']); n=len(L); y0=max(56,X.J['顶']-(26 if X.J['目录']!='柱' else 6)); H=520-y0; k=X.J['目录']
    if k=='环':
        cy=y0+H/2; cx=190; R_=min(200,H*.47); l,r=ring(s,X,cx,cy,R_*2,0)
        with ink():
            setink(X,l); rr=X.inf[r] if r else None; shape(s,(cx-R_*.56,cy-R_*.56,R_*1.12,R_*1.12),lin(*C['调'],60),'ellipse',shadow=(10,3,C['影色'],45)); setink(X,LUM(C['调'][0])); text(s,(cx-120,cy-48,240,70),[para(run('目录',52,'黄','题'),'ctr',100)],'ctr'); text(s,(cx-100,cy+22,200,24),[para(run('CONTENTS',14,w='Bold'),'ctr',100)],'ctr')
        st=min(98,H/n)
        for i,z in enumerate(L):
            yy=cy+(i-(n-1)/2)*st; dy=yy-cy; nx=cx+math.sqrt(max(0,(R_*1.16)**2-dy*dy)); badge(s,X,str(i+1),nx,yy,46); text(s,(nx+42,yy-32,930-nx-42,36),[para(run(z,min(27,(880-nx)/tsz(z)),'绿','题'),ls=100)],'ctr'); text(s,(nx+42,yy+6,930-nx-42,24),[para(run(sub[i],max(11,min(14.5,(884-nx)/size(sub[i])/1.04))),ls=100)],'ctr'); i<n-1 and rect(s,(nx+42,yy+st/2,430,1),grad([(0,C['线'],55),(100,C['线'],0)],0))
    elif k=='柱':
        text(s,(46,y0+4,300,62),[para(run('目录',46,'黄','题'),ls=100)],'ctr'); text(s,(156,y0+22,240,30),[para(run('CONTENTS',17,w='Bold'),ls=100)],'ctr'); W=884/n; t=y0+92; sk=36
        for i,z in enumerate(L):
            x=22+i*W; tt=t+(n-1-i)*12; dx=lambda y:(540-y)/(540-t)*sk; hot=i%2==0; f=C['调'] if hot else C['冷']; poly(s,[(x+dx(tt),tt),(x+W-12+dx(tt),tt),(x+W-12,540),(x,540)],lin(*f,90),shadow=(12,3,C['影色'],40)); poly(s,[(x+dx(tt),tt),(x+W-12+dx(tt),tt),(x+W-12+dx(tt+6),tt+6),(x+dx(tt+6),tt+6)],lin(*C['金']))
            with ink(): setink(X,LUM(f[0])); text(s,(x+36,tt+34,W-60,84),[para(run(f'{i+1:02d}',66,'黄','Heavy'),ls=100)],'ctr'); fs=min(27,(W-46)/tsz(z)); text(s,(x+30,tt+132,W-30,40),[para(run(z,fs,'绿','题'),ls=100)],'ctr'); q=sub[i].split('、'); f=min(16,max(11.5,(W-44)/max(map(size,q))/1.04)); text(s,(x+28,tt+182,W-40,200),[para(run(a,f),ls=150) for a in q]); g_=min(W*.6,130); glyph(s,icons_for(L)[i],(x+W-g_-24,540-g_-10,g_,g_),alpha(C['强'],13))
    else:
        text(s,(64,y0+H*.22,170,150),[para(run('目',74,'黄','题'),ls=92),para(run('录',74,'黄','题'),ls=92)],'ctr'); text(s,(64,y0+H*.22+190,170,26),[para(run('CONTENTS',15,w='Bold'),ls=100)],'ctr'); rect(s,(232,y0+30,1.6,H-60),grad([(0,C['线'],0),(50,C['线'],100),(100,C['线'],0)],90)); st=min(104,H/n)
        for i,z in enumerate(L):
            yy=y0+H/2+(i-(n-1)/2)*st; x=290+(i%2)*44; r=card(X,560,st-16,0)
            with ink():
                if r: part(X,r,s,(x,yy-st/2+8,560,st-16)); setink(X,X.inf[r]['亮'])
                else: shape(s,(x,yy-st/2+8,580,st-16),grad([(0,C['调'][0],78),(100,C['调'][0],12)],0),'roundRect',grad([(0,C['金'][0],80),(100,C['金'][0],10)],0),1,adj=50000); setink(X,LUM(C['调'][0]))
                badge(s,X,f'{i+1}',x+6,yy,50); text(s,(x+50,yy-st/2+12,230,st-24),[para(run(z,27,'绿','题'),ls=100)],'ctr'); q=sub[i]; f=min(15,250/size(q)*1.9); text(s,(x+290,yy-st/2+10,256,st-20),[para(run(q,max(12.5,f)),ls=118)],'ctr')
