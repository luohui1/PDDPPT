"""把拆好的零件收成一套风格：自动配色、量可用区、去掉不用的、嵌字体。fin.py 名…  → ../皮/自动/<风格名>.pptx + .json"""
import sys,io,re,copy,json,math,os,glob,colorsys,collections; HERE=os.path.dirname(os.path.abspath(__file__)); TOOL=os.path.dirname(HERE); WORK=HERE+'/工作/'; os.makedirs(WORK,exist_ok=True); sys.path[:0]=[HERE,TOOL]
import mk4; from mk4 import *; from cut import slim
from lxml import etree
from PIL import ImageStat,ImageChops
O=WORK; DST=TOOL+'/皮/自动/'; os.makedirs(DST,exist_ok=True); CF=json.load(open(HERE+'/veto.json',encoding='utf-8'))
rgb=lambda c:[int(c[i:i+2],16) for i in(0,2,4)]; hx=lambda r:''.join(f'{max(0,min(255,round(v))):02X}' for v in r); lum=lambda c:sum(a*b for a,b in zip(rgb(c),(.299,.587,.114)))
def hls(c): return colorsys.rgb_to_hls(*[v/255 for v in rgb(c)])
def mk(h,l,s): return hx([v*255 for v in colorsys.hls_to_rgb(h%1,max(0,min(1,l)),max(0,min(1,s)))])
hd=lambda a,b:min(abs(hls(a)[0]-hls(b)[0]),1-abs(hls(a)[0]-hls(b)[0]))*360
def rl(c): return sum(k*((v/12.92) if v<=.03928 else ((v+.055)/1.055)**2.4) for k,v in zip((.2126,.7152,.0722),[q/255 for q in rgb(c)]))
def con(a,b): a,b=sorted((rl(a),rl(b)),reverse=True); return (a+.05)/(b+.05)
def tune(c,bgs,t,up):   # 调深浅，直到在这几种底上都看得清
    h,l,s=hls(c)
    for i in range(60):
        if min(con(c,b) for b in bgs)>=t: return c
        l+=.012 if up else -.012; c=mk(h,l,s)
    return c
sat=lambda c:hls(c)[2]*(1-abs(2*hls(c)[1]-1)) if False else (max(rgb(c))-min(rgb(c)))/255
def res(z):   # 把“加深、提亮”这些修饰算成最终颜色
    c=(z.get('val') or '').upper()
    if not re.fullmatch('[0-9A-F]{6}',c): return None
    for k in z:
        v=int(k.get('val') or 0)/100000; h,l,s=hls(c); g=k.tag.split('}')[1]
        if g=='lumMod': c=mk(h,l*v,s)
        elif g=='lumOff': c=mk(h,l+v,s)
        elif g=='shade': c=hx([q*v for q in rgb(c)])
        elif g=='tint': c=hx([255-(255-q)*v for q in rgb(c)])
        elif g=='satMod': c=mk(h,l,s*v)
    return c
def fonts(f,names):
    src=FONTS
    b=Presentation(f); e=b.part._element; o=e.find(P+'embeddedFontLst')
    if o is not None: [b.part.drop_rel(c.get(R+'id')) for z in o for c in z if c.get(R+'id')]; e.remove(o)   # 原稿自己嵌的先拿掉，免得同名打架
    L=e.makeelement(P+'embeddedFontLst',{}); k=0
    for n in sorted(names):
        if n not in src: continue
        a=Presentation(src[n])
        for z in a.part._element.iter(P+'embeddedFont'):
            if z.find(P+'font').get('typeface')!=n: continue
            z=copy.deepcopy(z)
            for c in z:
                if c.get(R+'id'): k+=1; q=Part(PackURI(f'/ppt/fonts/pf{k}.fntdata'),'application/x-fontdata',b.part.package,a.part.related_part(c.get(R+'id')).blob); c.set(R+'id',b.part.relate_to(q,'http://schemas.openxmlformats.org/officeDocument/2006/relationships/font'))
            L.append(z)
    if len(L): e.find(P+'notesSz').addnext(L); e.set('embedTrueTypeFonts','1')
    e.attrib.pop('saveSubsetFonts',None); b.save(f)
_f=HERE+'/字体来源.json'; FONTS=json.load(open(_f,encoding='utf-8')) if os.path.isfile(_f) else {}   # {"字体名":"嵌了这个字体的.pptx"}，没有就不嵌
def see(e,s):   # 这个零件透不透：透的换到别的底色上，字就看不清
    z=[q for q in e.iter() if q.tag in(P+'spPr',P+'pic')]; big=None
    for q in z:
        if q.tag==P+'pic':
            b=next(q.iter(A+'blip'),None)
            try: im=Image.open(io.BytesIO(s.part.related_part(b.get(R+'embed')).blob)).convert('RGBA').resize((40,40)); a=sum(im.crop((6,14,34,26)).getchannel('A').getdata())/(28*12)
            except Exception: a=0
            big=max(big or 0,a/255); continue
        f=next((k for k in q if k.tag in(A+'solidFill',A+'gradFill',A+'pattFill',A+'blipFill')),None)
        if f is None: big=big or 0; continue
        al=[int(k.get('val'))/1e5 for k in f.iter(A+'alpha')]; m=len(list(f.iter(A+'srgbClr')))+len(list(f.iter(A+'schemeClr'))); al+=[1]*max(0,m-len(al)); big=max(big or 0,sum(al)/len(al) if al else 1)
    return (big or 0)<.85
def fin(n):
    J=json.load(open(O+n+'.json',encoding='utf-8')); F=CF.get(n,{}); pr=Presentation(O+n+'.pptx'); c,s=list(pr.slides)[:2]; el={e[0].find(P+'cNvPr').get('name')[3:]:e for e in s.shapes._spTree if e.tag in TAGS and (e[0].find(P+'cNvPr').get('name') or '').startswith('零件:')}
    inf=J['零件']; drop=set(F.get('丢',[])); g=sorted(glob.glob(f'{O}{n}_r/slide_*.*')); rs=json.load(open(f'{O}{n}_rs.json',encoding='utf-8')); I=lambda i:Image.open(g[i]).convert('RGB').resize((960,540),Image.LANCZOS); base=I(2)
    keep_=set(F.get('留',[])); bad=lambda r:r not in keep_ and (r in drop or r not in inf or (r[0] not in '底标' and not inf[r].get('用')) or (r[0]=='卡' and inf[r].get('乱',0)>26) or (r[0]=='签' and inf[r].get('乱',0)>26))
    for r in list(el):
        if bad(r): el[r].getparent().remove(el.pop(r)); inf.pop(r,None)
    inf={r:v for r,v in inf.items() if r in el}
    for r,o in inf.items():   # 异形卡片的可用区、铺底能不能放字
        if r[0] in '卡签饰': o['框']=[round(v/k,4) for v,k in zip(absbox(el[r]),(pr.slide_width,pr.slide_height)*2)]
        if r[0] in '卡签饰' and see(el[r],s): o['透']=1
        if r[0] not in '卡铺': continue
        m=ImageChops.difference(I(3+rs.index(r)),base).convert('L').point(lambda v:255 if v>7 else 0); x,y,w,h=[v*k for v,k in zip(o['框'],(960,540,960,540))]
        if r[0]=='卡':
            b=m.crop((int(max(0,x+w*.03)),int(max(0,y)),int(min(960,x+w*.97)),int(min(540,y+h)))); W,H=b.size
            if W<9 or H<9: continue
            row=[sum(b.crop((0,j,W,j+1)).getdata())/255/W for j in range(H)]; med=sorted(row)[H//2]
            cov=sum(row)/H; o['盖']=round(cov,2)
            if .16<cov<.8 and r not in keep_: o['弃']=1
            im=I(3+rs.index(r)); q=[ImageStat.Stat(im.crop((int(x+w*.25),int(y+h*j/40),int(x+w*.75),max(int(y+h*j/40)+1,int(y+h*(j+1)/40))))).mean for j in range(40)]; J_=[(sum(abs(a-b) for a,b in zip(q[j],q[j+1])),j+1) for j in range(2,18)]; d_,j_=max(J_)
            if d_>70 and cov>.8: o['头']=round((j_+.6)/40,3); o['头亮']=round(sum(a*b for a,b in zip(q[max(1,j_//2)],(.299,.587,.114))))
            if med>.8: t=next((j for j in range(H) if row[j]>.8),0)/H; o['顶']=round(t,2) if .06<t<.45 else 0
        else:
            t=o['实'][1]; t+=int((540-t)*.28); b=m.crop((60,t,900,536)); o['平']=int(ImageStat.Stat(b).mean[0]/255>.9)
    for r in [r for r in inf if inf[r].get('弃')]: el[r].getparent().remove(el.pop(r)); inf.pop(r)
    # ---- 配色：先收真人稿零件上的渐变，再定主色、金色、冷色
    B_=hx(J['底色']['rgb']); light=J['底色']['亮']>=138; pairs=[]
    for r,e in el.items():
        if r[0] in '底标': continue
        for q in e.iter(A+'gradFill'):
            st=[(int(z.get('pos')),res(z[0]),min([int(k.get('val')) for k in z[0].iter(A+'alpha')] or [100000])) for z in q.iter(A+'gs') if len(z) and z[0].tag==A+'srgbClr']; st=[z[1].upper() for z in sorted(st) if z[2]>=60000 and re.fullmatch('[0-9A-Fa-f]{6}',z[1] or '')]
            if len(st)>=2: a,b=st[0],st[-1]; pairs.append((a,b,inf[r]['框'][2]*inf[r]['框'][3]))
    w=collections.Counter()
    for k,v in J['颜色']:
        if sat(k)>.22: w[k]+=v
    fam=lambda k:sum(v for z,v in w.items() if hd(z,k)<22)*(1 if sat(k)>.35 else .6)*(.12 if 22<=hls(k)[0]*360<=64 else 1)*(2.2 if hd(k,B_)<25 and sat(B_)>.08 and not light else 1)*(1 if 30<lum(k)<190 else .6)   # 金黄只当点缀，不当主色
    dom=max(w,key=fam) if w else '2E6FD0'
    if F.get('看'): print([(k,round(v,2),round(fam(k),2)) for k,v in w.most_common(12)])
    if F.get('主'): dom=F['主']
    def score(p): a,b,z=p; m=(sat(a)+sat(b))/2; l=(lum(a)+lum(b))/2; return m*(1 if 38<l<138 else .3)*(1 if hd(a,dom)<30 or sat(a)<.1 else .35)*(1 if hd(b,dom)<30 or sat(b)<.1 else .35)*min(1,(abs(lum(a)-lum(B_))+abs(lum(b)-lum(B_)))/60)
    tp=max(pairs,key=score,default=None); h,l,q=hls(dom)
    T=list(tp[:2]) if tp and score(tp)>.18 else [mk(h,.36,max(.55,q)),mk(h,.22,max(.55,q))]
    if F.get('调'): T=F['调']
    gh=lambda k:hls(k)[0]*360; gold=[p for p in pairs if 24<=gh(p[0])<=51 and 24<=gh(p[1])<=51 and sat(p[1])+sat(p[0])>.45 and (lum(p[0])+lum(p[1]))/2>135]; Gd=max(gold,key=lambda p:min(1.3,sat(p[0])+sat(p[1]))+min(60,abs(lum(p[0])-lum(p[1])))/60-(max(sat(p[0]),sat(p[1]))>.95)*.5,default=None); Gd=list(Gd[:2]) if Gd else ['FBE3A2','E2A93B']
    if Gd and abs(lum(Gd[0])-lum(Gd[1]))<14: Gd=[hx([v+(255-v)*.35 for v in rgb(Gd[0])]),mk(hls(Gd[0])[0],hls(Gd[0])[1]*.80,max(.6,hls(Gd[0])[2]))]
    if F.get('金'): Gd=F['金']
    if lum(Gd[0])<lum(Gd[1]): Gd=Gd[::-1]
    if abs(lum(T[0])-lum(T[1]))<12: hh,ll,ss=hls(T[1]); T[1]=mk(hh,ll*.68,ss)
    if lum(T[0])<lum(T[1]): T=T[::-1]
    hh,ll,ss=hls(T[0]); cold=F.get('冷') or ([mk(hh,.80,.22),mk(hh,.68,.24)] if light else [mk(hh,.27,.30),mk(hh,.17,.36)])
    if not F.get('调') and lum(T[0])>118: hh,ll,ss=hls(T[0]); T=[tune(mk(hh,min(ll,.42),min(ss,.85)),['FFFFFF'],3.4,False)]; T.append(mk(hh,hls(T[0])[1]*.62,min(ss,.85)))
    onT='FFFFFF' if lum(T[0])*.5+lum(T[1])*.5<150 else '2A1A12'; onG=tune(T[1],[Gd[0],Gd[1]],5,False); onC='FFFFFF' if lum(cold[0])<140 else tune(T[1],[cold[0]],5,False)
    G2=lambda a,b:f'<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="{a}"/></a:gs><a:gs pos="100000"><a:srgbClr val="{b}"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="1"/></a:gradFill>'; SO=lambda a:f'<a:solidFill><a:srgbClr val="{a}"/></a:solidFill>'
    mid_=hx([(a+b)/2 for a,b in zip(rgb(T[0]),rgb(T[1]))]); dark=[mid_]+([] if light else [B_]); hot=tune(Gd[1] if sat(Gd[1])>sat(Gd[0]) else Gd[0],dark,4.2,True); hot2=tune(Gd[0],dark,4.6,True); lb=['FFFFFF',B_] if light else ['FFFFFF','EFE6D8']; deep=tune(T[0],lb,4.8,False); amber=tune(Gd[1],lb,1.9,False); sub=mk(hls(dom)[0]+.08,.42,.45)
    def mono(k,l0,l1,n_): hh,_,ss=hls(k); return [mk(hh,l0+(l1-l0)*i/(n_-1),max(.35,min(.8,ss))) for i in range(n_)]
    bar_d=tune(T[0] if sat(T[0])>.25 else dom,[B_] if not light else [T[1]],2.6,True); bar_l=tune(T[0],lb,3.2,False)
    gr=lambda a,t:mk(hls(a)[0],t,.14)
    墨={'深':dict(字='FFFFFF',反='FFFFFF',强=hot2,文强=hot2,题=G2(tune(Gd[0],dark,5,True),hot2),强填=G2(hx([v+(255-v)*.45 for v in rgb(hot2)]),hot),浅=False,线=hot,淡=gr(dom,.75),主=bar_d,亮=hot,亮2=hot2,旧=gr(dom,.62),轴=gr(dom,.55),系=[bar_d,hot,gr(dom,.72)],环=[hot,bar_d,hx([v+(255-v)*.55 for v in rgb(bar_d)]),gr(dom,.62),gr(dom,.42)],环缝=T[1],影=False),
        '浅':dict(字='2B2320' if hls(dom)[0]*360<60 or hls(dom)[0]*360>330 else '1E2A2A',反='FFFFFF',强=deep,文强=deep,题=SO(deep),强填=G2(deep,tune(T[1],lb,6,False)),浅=True,线=amber if light else deep,淡=gr(dom,.75),主=bar_l,亮=amber if hd(amber,bar_l)>25 else 'E08A1E',亮2=Gd[0],旧=gr(dom,.68),轴=gr(dom,.62),系=[bar_l,amber,gr(dom,.55)],环=[bar_l,amber,hx([v+(255-v)*.45 for v in rgb(bar_l)]),gr(dom,.6),gr(dom,.78)],环缝='FFFFFF',影=False)}
    top=F.get('顶'); base_l=lambda b:lum(hx(ImageStat.Stat(base.crop(b)).mean)); t=J['零件'].get('标题0'); strip=[o['框'] for r,o in inf.items() if r[0]=='底' and o['框'][2]>.8 and .03<o['框'][3]<.14 and .06<o['框'][1]<.2]
    x,y,ww,hh_=t['框']; body=F.get('题左',x*960+7); tb=(y+hh_)*540; ex=t.get('例','')
    talk=F.get('话') or ('题下' if strip else '题旁' if re.search('：|—|\\||｜',ex) else '底条')
    ty=[0,0]; ink_=lambda im,yy:lum(hx(ImageStat.Stat(im.crop((60,yy,900,yy+3))).mean))
    ref=ink_(base,420); y1=540
    while y1>470 and abs(ink_(base,y1-3)-ref)>26: y1-=3
    y1=min(508,y1-8); hb=max([ (o['框'][1]+o['框'][3])*540 for r,o in inf.items() if r[0]=='底' and o['框'][1]<.05 and o['框'][2]>.8 and .03<o['框'][3]<.22] or [0])
    if talk=='题下': st_=strip[0] if strip else None; tf=[st_[1]*540,st_[3]*540] if st_ else [max(tb,hb)+4,40]; T0=tf[0]+tf[1]+6
    else: tf=None; T0=max(tb-4,hb+6)
    ft=F.get('字体',{}); name=F.get('名',n); m=dict(框=[body,y*540,ww*960,hh_*540],字=min(30,t.get('字',28)),体=ft.get('题','微软雅黑'),亮=base_l((int(body),int(y*540),int(body)+300,int(tb))),航=round((y+hh_/2)*540-12),右=F.get('右',40))
    if F.get('题字'): m['字']=F['题字']
    if F.get('题中'): m['中']=1
    cv=I(0); keepd=[e for e in list(c.shapes._spTree)[2:]]
    for i,z in enumerate(J['封面槽']): b=z['框']; z['亮']=round(lum(hx(ImageStat.Stat(cv.crop((int(max(0,b[0])*960),int(b[1]*540),int((b[0]+b[2])*960),int((b[1]+b[3])*540)))).mean)))
    if '槽' in F: J['封面槽']=F['槽']
    dead=[[v/k for v,k in zip(absbox(e),(pr.slide_width,pr.slide_height)*2)] for e in keepd if e[0].find(P+'cNvPr').get('name')[3:] in set(F.get('封面丢',[]))]
    for z in J['封面槽']:   # 底条被丢掉的、大得不像底条的，就当没有底条
        if z['底'] and (z['底'][2]>.7 or any(max(abs(a-b) for a,b in zip(z['底'],q))<.02 for q in dead)): z['底']=None
    for z in J['封面槽'][2:]:   # 用不上的署名底条拿掉，留一条就够
        b=z['底']
        for e in list(keepd):
            x_,y_,w_,h_=[v/k for v,k in zip(absbox(e),(pr.slide_width,pr.slide_height)*2)]; q=J['封面槽'][1]; near=lambda k:k['框'][1]-.03<y_+h_/2<k['框'][1]+k['框'][3]+.03 and x_>-.01 and x_+w_<.55
            if h_<.12 and w_<.45 and near(z) and not near(q): e.getparent().remove(e); keepd.remove(e)
    R0=dict(名=name,说明=F.get('说明',''),源=n,底色=J['底色'],零件=inf,签位=(J['签位'][0][0] if J['签位'] else '内左'),题=m,话=talk,话框=tf,话号=F.get('话号',24),顶=round(top or T0),底=round(F.get('底',y1)),导航=F.get('导航','点'),底光=F.get('底光',0),铺宽=F.get('铺宽',{}),目录=F.get('目录','环'),偏好=F.get('偏好',{}),封面=dict(框=J['封面标题框'],槽=J['封面槽'],字=J['封面字'],体=ft.get('封','演示流云楷'),**F.get('封面',{})),
        色=dict(调=T,金=Gd,冷=cold,调字=onT,金字=onG,冷字=onC,白板=['FFFFFF',F.get('纸','F3ECE2' if hls(dom)[0]*360<60 or hls(dom)[0]*360>330 else 'E9F1F4')],台=hx([v+(255-v)*.35 for v in rgb(T[0])]),影色=mk(hls(dom)[0],.10,.5) if light else '000000',底=B_,题体=ft.get('题','微软雅黑'),数体=ft.get('数',ft.get('题','微软雅黑')),字体=ft.get('文','微软雅黑'),表色=[T[0],cold[0],cold[1]]),墨=墨)
    # 通用小件：连线、照片框、表格，取自以前收好的那份，颜色跟着走
    q=Presentation(TOOL+'/皮/学术蓝.pptx'); a=list(q.slides)[1]; tt=theme(a); t_=s.shapes._spTree
    for r in('照片','表','连线','铺图','大箭','电脑'):
        e=next((z for z in a.shapes._spTree if z.tag in TAGS and z[0].find(P+'cNvPr').get('name')=='零件:'+r),None)
        if e is not None: e=bake(bring(e,a,s),tt); e[0].find(P+'cNvPr').set('name','零件:'+r); t_.append(e); [z.set('id',str(30000+hash(r)%9000+k)) for k,z in enumerate(e.iter(P+'cNvPr'))]
    if F.get('封面垫'): e=c.shapes.add_shape(1,0,0,pr.slide_width,pr.slide_height)._element; e[0].find(P+'cNvPr').set('name','封面:垫'); q=e.find(P+'spPr'); [q.remove(z) for z in list(q)[2:]]; [q.append(z) for z in etree.fromstring('<r xmlns:a="'+A[1:-1]+'"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="%s"/></a:gs><a:gs pos="100000"><a:srgbClr val="%s"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:ln><a:noFill/></a:ln></r>'%tuple(F['封面垫']))]; [e.remove(z) for z in e.findall(P+'style')]; c.shapes._spTree.insert(2,e)
    for i,e in enumerate(list(c.shapes._spTree)[2:]):   # 封面丢掉绑死题材的照片
        if e[0].find(P+'cNvPr').get('name')[3:] in set(F.get('封面丢',[])): e.getparent().remove(e)
    slim(pr,c,s); f=DST+name+'.pptx'; pr.save(f); fonts(f,{ft.get('题'),ft.get('数'),ft.get('封','演示流云楷')}-{None}); import wash; wash.wash(f)
    json.dump(R0,open(DST+name+'.json','w',encoding='utf-8'),ensure_ascii=False,indent=1); print(n,name,'主',dom,'调',T,'金',Gd,'冷',cold,'话',talk,'顶',R0['顶'],'底',R0['底'],os.path.getsize(f)//1024,'KB',collections.Counter(r[0] for r in inf)); return R0
if __name__=='__main__':
    R_=[fin(n) for n in sys.argv[1:]]; o=Image.new('RGB',(900,64*len(R_)),'white'); from PIL import ImageDraw,ImageFont; d=ImageDraw.Draw(o); ff=ImageFont.truetype('C:/Windows/Fonts/msyhbd.ttc',15)
    for i,r in enumerate(R_):
        z=[r['色']['底']]+r['色']['调']+r['色']['金']+r['色']['冷']+[r['墨']['深'][k] for k in('强','主','亮','旧')]+[r['墨']['浅'][k] for k in('强','主','亮','旧')]
        for j,k in enumerate(z): d.rectangle((90+j*54,i*64+2,90+j*54+50,i*64+60),fill='#'+k)
        d.text((4,i*64+20),r['名'],'black',ff)
    o.save(O+'_色.png')
