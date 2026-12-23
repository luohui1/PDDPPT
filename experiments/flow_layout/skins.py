"""风格：每套来自一份真人稿。这里只管颜色、标题、封面、背景、时间线，排版在 flow.py 和 parts.py"""
from parts import *
import parts as K
G=lambda a,b:f'<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="{a}"/></a:gs><a:gs pos="100000"><a:srgbClr val="{b}"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="1"/></a:gradFill>'
SOLID=lambda c:f'<a:solidFill><a:srgbClr val="{c}"/></a:solidFill>'
DEEP=dict(影=True,字='FFFFFF',反='FFFFFF',浅=False,区=(46,100,868,408),染=None)
S={
 '青山绿':dict(DEEP,file='青山绿',说明='乡村、农业、文旅、生态、非遗、公益',字体='思源',强='FFC000',文强='FFC000',题=G('AEF4D6','3CE49C'),线='71EBB7',淡='AEF4D6',主='1ABD79',亮='FFC000',旧='7FA79A',系=['13925C','CC9200','5B9BE0'],环=['FFC000','3CE49C','1ABD79','13925C','8FB8AB'],环缝='12463C',轴='5E8F80',染=('#061C17','#113F36','#2F7462'),罩=('0C322C','06231C','0B3A31'),
   禁=set(),图说=['丝带','角签','斜签','上条'],图说0='丝带',话=['话下','话条','话上'],配=['光框','题签卡','错落','交错行'],路=['夜路']),
 '工业蓝':dict(DEEP,调=('19C6F2','1B5BE8'),亮2='FFE08A',箭='右',表色=('1C6FE0','0E2F86','0A2468'),file='工业蓝',说明='工厂、制造、工程、科技、软件、数据、安全、物流',字体='微软雅黑',强='FFD34D',文强='FFD34D',题=G('9BFBFF','2FD3F5'),线='3FB9F5',淡='9FD8FF',主='2E90FA',亮='FFC53D',旧='7F97C9',系=['2E90FA','C98A00','17B3A3'],环=['FFC53D','5CC8FF','2E90FA','1C5FC4','8FA6D6'],环缝='0A1F5C',轴='4A6DB5',染=('#030B2B','#0A2468','#2C63B8'),罩=('061640','040D30','07194F'),
   禁={'云卡','云签行'},图说=['通栏','角签','斜签','上条'],图说0='通栏',话=['话下','话条','话上'],配=['台卡','条下','错落','交错行'],路=['波路']),
 '学术蓝':dict(file='学术蓝',说明='毕业答辩、课题申报、研究报告、教学、机关单位正式汇报',字体='微软雅黑',影=False,浅=True,字='262626',反='FFFFFF',强='A61B1B',文强='1C468A',题=SOLID('31589D'),线='31589D',淡='A9BFE3',主='4A78C2',亮='A61B1B',旧='A7B4C8',系=['2F5BA8','B3261E','C98A12'],环=['31589D','A61B1B','6F9AD8','C98A12','A7B4C8'],环缝='FFFFFF',轴='9AA9C2',区=(46,82,868,424),染=None,罩=('FFFFFF','FFFFFF','FFFFFF'),
   禁={'云卡','云签行'},加={'六角行','栏卡'},图说=['通栏','角签','上条'],图说0='通栏',话=['题旁','话下','话条'],配=['条下','题签卡','错落','交错行'],路=['蛇路','轴路']),
}
S['医护青']=dict(S['学术蓝'],file='医护青',说明='医院、护理、健康、养老、药品、检验、食品安全',字='22384A',强='E0661A',文强='0A7FA6',题='<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="0B7DB0"/></a:gs><a:gs pos="100000"><a:srgbClr val="0FA39B"/></a:gs></a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>',线='2BB3CE',淡='A9DDE8',主='1493BC',亮='E8752A',亮2='F6B06A',旧='A9BFCB',系=['0E86B0','D9641A','6F74C4'],环=['0E86B0','E8752A','35B8B0','8C90D2','B4C6CF'],轴='A8C4CF',调=('1C9FD0','19BFB4'),区=(36,84,888,436),图说=['角签'],图说0='角签',带=('0A6F9E','12968F'),路=['轴路','蛇路'],加=set(),封='毛笔')
S['商务蓝']=dict(S['医护青'],说明='公司汇报、经营分析、销售、餐饮、零售、金融、机关、培训',色相=('蓝',),景='商务',字='1F2D46',强='E0661A',文强='1559B7',题='<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="1550A8"/></a:gs><a:gs pos="100000"><a:srgbClr val="2B86E8"/></a:gs></a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>',线='3E8EE6',淡='BCD7F7',主='2E7BDA',旧='A9B8CC',系=['2468C8','D9641A','1E9E8F'],环=['2468C8','E8752A','4FB3C8','8C9BD8','B7C4D6'],轴='A8B8CE',调=('3E9BF0','1E5FD0'),带=('1550A8','2B7BE0'),框=('3E8EE6','B5D6FB','EFF6FE','5A8AC4'),封色=('2F86DC','0A3C82','06204F'))
def shift(hexv,a,b=None):   # 把一套蓝整体转成另一个色相，灰和白不动
    import colorsys as cs; f=lambda h:[int(h[i:i+2],16)/255 for i in(0,2,4)]; h,l,s=cs.rgb_to_hls(*f(hexv))
    if a=='蓝':   # 青绿一段全压到蓝里
        if s<.06 or not .38<h<.64: return hexv
        return ''.join(f'{round(v*255):02X}' for v in cs.hls_to_rgb(.575+(h-.5)*.35,l,s))
    ha,hb=cs.rgb_to_hls(*f(a))[0],cs.rgb_to_hls(*f(b))[0]
    if s<.08 or l>.985: return hexv
    if .5<h<.72: h=(h-ha+hb)%1; l=l*.98
    elif h<.05 or h>.95: h,s,l=.055,min(s,.74),max(l,.44)
    else: return hexv
    return ''.join(f'{round(v*255):02X}' for v in cs.hls_to_rgb(h,l,s))
import glob
for _f in sorted(glob.glob(D+'/皮/自动/*.json')):   # 程序从真人稿自动拆出来的风格
    _j=json.load(open(_f,encoding='utf-8')); S[_j['名']]=dict(S['学术蓝'],自动=_j,file='自动/'+_j['名'],说明=_j['说明'],墨=_j['墨'],区=(46,_j['顶'],868,_j['底']-_j['顶']),**_j['色'],**_j['墨']['浅' if _j['底色']['亮']>=138 else '深'])
for _k in [k for k,v in S.items() if not os.path.isfile(f'{D}/皮/{v["file"]}.pptx')]: del S[_k]   # 仓库里没带的风格文件不列出来
class Skin:
    def __init__(X,name):
        X.name=name; X.c=S[name]; K.C.clear(); K.C.update(X.c); X.pr=Presentation(f'{D}/皮/{X.c["file"]}.pptx'); X.cover,X.src=list(X.pr.slides)[:2]; X.part=X.src.part
        nm=lambda s,p:{e[0].find(P+'cNvPr').get('name')[3:]:e for e in s.shapes._spTree if e.tag in(P+'sp',P+'pic',P+'grpSp',P+'cxnSp',P+'graphicFrame') and (e[0].find(P+'cNvPr').get('name') or '').startswith(p)}
        if X.c.get('色相'):
            th=[r.target_part for r in X.pr.slide_masters[0].part.rels.values() if 'theme' in r.reltype][0]; th._blob=re.sub(rb'(srgbClr val=")([0-9A-Fa-f]{6})',lambda m:m[1]+shift(m[2].decode(),*X.c['色相']).encode(),th.blob)
            for r in [X.cover._element,X.src._element]+[l._element for l in X.pr.slide_layouts]+[X.pr.slide_masters[0]._element]:
                for c in r.iter(A+'srgbClr'): c.set('val',shift(c.get('val'),*X.c['色相']))
        X.el=nm(X.src,'零件:'); X.cv=nm(X.cover,'封面:')
        if X.auto: import mix; mix.setup(X); return
        if '头条' in X.el or '地格' in X.el:
            for k,e in X.el.items():
                if k!='标题字': [q.getparent().remove(q) for q in list(e.iter(P+'txBody')) if q.getparent().tag==P+'sp']
    def has(X,r): return r in X.el
    auto=property(lambda X:bool(X.c.get('自动')))
# ---------- 标题
def nav(s,X,ch,x0):   # 章节导航：浅色用标签，深色用左上角章名加右上角进度
    L,i=ch; n=len(L)
    if X.has('签亮'):
        w=min(104,(944-x0-8*(n-1))/n); f=min(14,(w-12)/max(map(size,L)))
        if f<10.5: return
        for k,z in enumerate(L): a=944-(n-k)*(w+8)+8; part(X,'签亮' if k==i else '签暗',s,(a,32,w,28)); text(s,(a,32,w,28),[para(run(z,f,'反' if k==i else '白','Bold'),'ctr',100)],'ctr')
    elif X.name=='学术蓝':
        ws=[size(z)*13.5+24 for z in L]; a=936-sum(ws)-4*(n-1)
        if a<x0: return
        for k,z in enumerate(L):
            if k==i: shape(s,(a,20,ws[k],28),lin(C['主'],C['线'],0),'roundRect',adj=16000)
            text(s,(a,20,ws[k],28),[para(run(z,13.5,'反' if k==i else '白','Bold' if k==i else 'Regular'),'ctr',100)],'ctr'); a+=ws[k]+4
    else:
        text(s,(24,18,150,26),[para(run(f'{i+1:02d}',19,'黄','题')+run('  '+L[i],13.5,w='Bold'),ls=100)],'ctr'); rect(s,(24,46,118,1.5),grad([(0,C['亮'],90),(100,C['线'],0)],0))
        for k in range(n): rect(s,(936-(n-k)*21,27,17,7),SOLID(C['亮'] if k==i else '3A62B8' if X.name=='工业蓝' else '3F8F74'),'parallelogram')
def head(s,X,t,sub='',ch=None):
    if X.has('头条'):
        fs=min(27,330/size(t)); e=size(t)*fs+44; part(X,'头条',s); part(X,'头线',s,(7,70,e-7,0)); text(s,(34,22,e+20,46),[para(run(t,fs,'绿','题').replace('微软雅黑','微软雅黑'),ls=100)],'ctr'); room=944-(len(ch[0])*92 if ch else 0)-e
        if room>150: part(X,'头尾',s,(e,38,141,32))
        ch and nav(s,X,ch,e+(150 if room>150 else 16)); return
    if ch: nav(s,X,ch,size(t)*30+60)
    if X.name=='青山绿':
        el=[part(X,i,s) for i in('题影','题字','题左','题右')]
        for e in el[:2]: settext(e,t); w=max(192,size(t)*42+20); o=xfrm(e); y=int(o.find(A+'off').get('y'))/12700; h=int(o.find(A+'ext').get('cy'))/12700; place(e,(479-w/2,y,w,h)); [b.set('wrap','none') for b in e.iter(A+'bodyPr')]; [q.get_or_add_pPr().set('algn','ctr') for q in e.iter(A+'p')]
        half=size(t)*21+14; place(el[2],(479-half-59,38,59,17)); place(el[3],(479+half,38,59,17))
    elif X.name=='工业蓝':
        part(X,'标题架',s); fs=min(34,290/size(t)/1.1); e=part(X,'标题字',s,(330,9,300,62)); settext(e,t,fs); nowrap(e); [q.set('spc',str(int(600 if size(t)<=5 else 250 if size(t)<=7 else 0))) for q in e.iter(A+'rPr')]
    else:
        fs=28; e=part(X,'标题字',s,(40,9,880,46)); settext(e,t,fs); nowrap(e,al='l')
        if sub: text(s,(40+size(t)*fs+16,13,880-size(t)*fs-16,40),[para(run('—— '+sub,19),ls=100)],'ctr')
# ---------- 封面
def nice(im,ramp): g=ImageOps.autocontrast(im.convert('L'),cutoff=1); return ImageOps.colorize(g,ramp[0],ramp[2],mid=ramp[1])
def swap(s,e,im,box,q=90):
    buf=io.BytesIO(); im.convert('RGB').save(buf,'JPEG',quality=q); buf.seek(0); _,rid=s.part.get_or_add_image_part(buf); bf=e.find(P+'blipFill'); b=bf.find(A+'blip'); b.set(R+'embed',rid); [b.remove(z) for z in list(b)]; [bf.remove(z) for z in bf.findall(A+'srcRect')]; place(e,box)
WORDS=set('处理 研究 分析 设计 应用 系统 管理 改造 汇报 质量 项目 技术 工程 优化 方法 方案 影响 建设 发展 年度 季度 工作 总结 安全 服务 数据 平台 报告 答辩 申报 课题 评价 控制 检测 制备 性能 机制 模型 学习 教学 医院 护理 健康 企业 公司 市场 经营 情况 计划 安排 推广 智能 网络 环境 材料 废水 生产 运营 活动 文化 旅游 乡村 产业 基于 关于 探索 实践 创新 提升 实现 开发 构建 城市 社区 学生 大学 学校 机器 器人 自动 动化 动线 信息 息化 人工 智慧 食品 药品 絮凝 凝剂'.split())
LONG='第?[一二三四上下]季度|上半年|下半年|全年|年度|季度|月度|机器人|车间|护理部?|经营会|经营|质量|总结|汇报|报告|项目|改造|方案|计划|研究|分析|管理|服务|建设|发展|推广|验收|技术|系统|平台|工程|教育|培训|销售|市场|运营|产品|公司|医院|学校|学院|社区|乡村|振兴|产业|旅游|文化|安全|生产|设备|智能|数字化?|信息化?|片区|门店|客户|会议|工作|述职|答辩|申报|开题|废水|絮凝剂|淀粉|处理'
def inside(t,i): return any(m.start()<i<m.end() for m in re.finditer(LONG,t))
def two(t,keep=''):   # 长标题拆两行：写了空格就断在空格处，没写就尽量断在词边
    a=[i for i,z in enumerate(t) if z==' ' and min(size(t[:i]),size(t[i+1:]))>=3 and not(ord(t[i-1])<128 and ord(t[i+1])<128)]
    if a: i=min(a,key=lambda i:abs(i-len(t)/2)); return t[:i],t[i+1:]
    n=len(t); best=min(range(max(1,n//2-4),min(n-1,n//2+4)+1),key=lambda i:abs(i-n/2)-(1.6 if t[i-1] in '的与和及、，·：' else 0)+(3 if t[i] in '的与和及、，·：' or (ord(t[i])<128 and ord(t[i-1])<128) else 0)+(3 if t[i-1:i+1] in WORDS else 0)+(4 if inside(t,i) else 0)+(9 if keep and any(j<i<j+len(keep) for j in range(n) if t.startswith(keep,j)) else 0)); return t[:best],t[best:]
def twin(X):   # 复制一份干净封面，做封底
    s=X.pr.slides.add_slide(X.cover.slide_layout); T=s.shapes._spTree; [T.remove(e) for e in list(T)[2:]]
    for e in list(X.cover.shapes._spTree)[2:]:
        e=copy.deepcopy(e)
        for b in e.iter(A+'blip'):
            if b.get(R+'embed'): b.set(R+'embed',s.part.relate_to(X.cover.part.related_part(b.get(R+'embed')),RT.IMAGE)); [b.remove(z) for z in b.findall(A+'extLst')]
        for q in list(e.iter(P+'custDataLst',A+'hlinkClick',A+'hlinkHover')): q.getparent().remove(q)
        T.append(e)
    return s
def brush(s,X,t,gold,src,x,y,W,H):   # 毛笔标题：一字一框，大小错落；长的分两行
    ks=[k for k in range(2,len(t)-1)]; r=(t,) if len(t)<=6 else two(t); m=max(map(len,r)); w=min(122 if len(r)==1 else 100,W/m,H/len(r)/1.12); a,b=src; at=a
    for j,q in enumerate(r):
        for i,z in enumerate(q):
            g=z in gold; e=copy.deepcopy(b if g else a); uid[0]+=1; e[0].find(P+'cNvPr').set('id',str(uid[0])); fs=w*(1.40 if g else 1.24 if i%2==0 else 1.13)*(.92 if len(r)==1 else 1); settext(e,z,fs); at.addprevious(e); cx=x+(j*w*.42)+(i+.5)*w; cy=y+H/2+(j-(len(r)-1)/2)*w*1.16+(7 if i%2 else -5); place(e,(cx-w,cy-fs*.66,w*2,fs*1.3)); [z_.set('wrap','none') for z_ in e.iter(A+'bodyPr')]; [z_.set('anchor','ctr') for z_ in e.iter(A+'bodyPr')]; [z_.get_or_add_pPr().set('algn','ctr') for z_ in e.iter(A+'p')]
def city_pic(X):   # 底稿自带的城市夜景，按风格转成蓝色
    im=Image.open(io.BytesIO(X.cover.part.related_part(next((X.cv0 if hasattr(X,'cv0') else X.cv)['底'].iter(A+'blip')).get(R+'embed')).blob)).convert('RGB'); h,q,v=im.convert('HSV').split(); return Image.merge('HSV',(h.point(lambda z:148 if 90<z<170 else z),q,v)).convert('RGB')
def cover_med(X,c,p):
    s=X.cover; v=X.cv; t=re.sub(r'\s','',c['标题']) if size(c['标题'])<=12 else c['标题']; sub=c['副标题']; who=c.get('署名','')
    for k in('盾','分子'): k in v and v[k].getparent().remove(v[k])
    city=not p and C.get('景')=='商务'; c1,c2,c3=C.get('封色',('2FB6DC','0A5C82','06304F'))
    im=city_pic(X) if city else ImageOps.fit(p.im.convert('RGB'),(1160,1080),Image.LANCZOS,centering=(.55,.4)) if p else ImageOps.fit(Image.open(io.BytesIO(X.src.part.related_part(next(X.el['景诊'].iter(A+'blip')).get(R+'embed')).blob)).convert('RGB').crop((60,0,1360,1273)),(1160,1080),Image.LANCZOS,centering=(.4,.5))
    if city: im=im.crop((im.width-int(im.height*.72),int(im.height*.28),im.width,im.height))
    im=im.resize((870,810),Image.LANCZOS); m=Image.new('L',(870,1)); [m.putpixel((i,0),int(255*min(1,max(0,(i-30)/470))**1.2)) for i in range(870)]; im.putalpha(m.resize((870,810)))
    e=part(X,'铺图',s,(380,0,580,540)); buf=io.BytesIO(); im.save(buf,'PNG'); buf.seek(0); _,rid=s.part.get_or_add_image_part(buf); bf=e.find(P+'blipFill'); bf.find(A+'blip').set(R+'embed',rid); [bf.remove(z) for z in bf.findall(A+'srcRect')]; v['罩1'].addnext(e)
    n0=len(s.shapes._spTree); rect(s,(0,0,960,540),grad([(0,c1,55 if city else 0),(55,c2,10),(100,c3,70 if city else 80)],90)); new=list(s.shapes._spTree)[n0:]; [e.addnext(z) for z in reversed(new)]
    if all(ord(z)>127 for z in t) and size(t)<=12: brush(s,X,t,c.get('亮字',''),(v['字'],v['字']),46,62,560,196)
    else:
        r=two(t,c.get('亮字','')) if size(t)>10 else (t,); fs=min(64,600/max(map(size,r))/1.02); text(s,(50,70,700,190),[para(run(q,fs,'反','题'),ls=112) for q in r],'ctr')
    v['字'].getparent().remove(v['字']); bw=min(600,size(sub)*21+70); place(v['副底'],(50,280,bw,36)); v['副题'].getparent().remove(v['副题']); text(s,(50,280,bw,36),[para(run(sub,min(21,(bw-40)/size(sub)),'反','Bold'),'ctr',100)],'ctr')
    if who: w=size(who)*17+80; place(v['署底'],(50,338,w,28)); v['署名'].getparent().remove(v['署名']); text(s,(50,333,w,30),[para(run(who,17,'反','Bold'),'ctr',100)],'ctr')
    else: [v[k].getparent().remove(v[k]) for k in('署底','署名')]
# ---------- 目录、封底
def toc(X,s,L,sub,pool):
    if X.auto: import mix; return mix.toc(X,s,L,sub)
    n=len(L); st=min(92,400/n)
    def fit(z,w,f):   # 目录里的小字：放不下先缩字号，再少列几页
        q=z.split('、')
        while len(q)>1 and size('、'.join(q))*11.5>w: q.pop()
        z='、'.join(q); return z,max(10.5,min(f,w/size(z)*.98))
    if X.has('目录'):
        back(s,X,'常'); part(X,'地格',s,(0,384,960,156)); part(X,'目录',s); text(s,(120,206,234,90),[para(run('目录',62,'反','题'),'ctr',100)],'ctr'); text(s,(120,292,234,28),[para(run('CONTENTS',17,'绿','Bold'),'ctr',100)],'ctr')
        for i,z in enumerate(L):
            an=math.radians((i-(n-1)/2)*min(22,84/max(1,n-1))); cx,cy=237+291*math.cos(an),270+291*math.sin(an); part(X,'目点',s,(cx-20,cy-20,40,40)); text(s,(cx-20,cy-20,40,40),[para(run(str(i+1),20,'反','Bold'),'ctr',100)],'ctr'); text(s,(cx+36,cy-28,376,34),[para(run(z,25,'反','Bold'),ls=100)],'ctr'); z2,f2=fit(sub[i],370,14); text(s,(cx+36,cy+6,376,24),[para(run(z2,f2,'绿'),ls=100)],'ctr')
        return
    if C.get('景')=='商务': part(X,'廊',s,(0,-5,960,550)); m=city_pic(X); e=part(X,'铺图',s,(0,0,350,540)); m=m.crop((int(m.width*.3),0,int(m.width*.3)+int(m.height*.648),m.height)); b=io.BytesIO(); m.save(b,'JPEG',quality=90); b.seek(0); bf=e.find(P+'blipFill'); bf.find(A+'blip').set(R+'embed',s.part.get_or_add_image_part(b)[1]); [bf.remove(z) for z in bf.findall(A+'srcRect')]
    elif X.has('廊'): part(X,'廊',s,(0,-5,960,550)); part(X,'景诊',s,(0,0,350,540)); bf=s.shapes._spTree[-1].find(P+'blipFill'); [bf.remove(z) for z in bf.findall(A+'srcRect')]; q=bf.makeelement(A+'srcRect',{'l':'20000','r':'16500'}); bf.find(A+'blip').addnext(q)
    else:
        back(s,X,'常'); X.name=='学术蓝' and rect(s,(0,0,960,540),grad([(0,'FFFFFF',100),(100,'EAF1FB',100)],60))
        if pool: pic_on(s,X,'铺图',pool[0],(0,0,350,540))
    a,b=C.get('调',(C['主'],C['线'])); rect(s,(0,0,350,540),grad([(0,a,30),(55,a,70),(100,b,92)],70)); text(s,(20,196,310,84),[para(run('目录',64,'反','题').replace(FILL('反'),SOLID('FFFFFF')),'ctr',100)],'ctr'); text(s,(20,284,310,28),[para(run('CONTENTS',18,'反','Bold').replace(FILL('反'),SOLID('FFFFFF')),'ctr',100)],'ctr')
    for i,z in enumerate(L):
        y=270+(i-(n-1)/2)*st; part(X,'说框' if X.has('说框') else '题框',s,(410,y-st*.4,500,st*.8)); bare(X,'题签',s,(396,y-19,52,38)); text(s,(396,y-19,52,38),[para(run(f'{i+1:02d}',19,'反','Bold'),'ctr',100)],'ctr'); z2,f2=fit(sub[i],414,13.5); text(s,(470,y-st*.4,420,st*.8),[para(run(z,min(22,st*.3),'绿','Bold'),ls=100),para(run(z2,f2),ls=112)],'ctr')
def cover(X,c,base):
    if X.auto: import mix; return mix.cover(X,c,base)
    if X.c.get('封')=='毛笔': return cover_med(X,c,Pic(c['图'],base) if c.get('图') else None)
    s=X.cover; v=X.cv; t=c['标题'] if size(c['标题'])>9 else re.sub(r'(?<=[^\x00-\x7f]) +(?=[^\x00-\x7f])','',c['标题']); sub=c['副标题']; who=c.get('署名',''); p=Pic(c['图'],base) if c.get('图') else None; L=lambda e:[z.set('wrap','none') for z in e.iter(A+'bodyPr')]; fit=lambda q,m,w:min(m,w/max(1,size(q)))
    if X.name=='青山绿':
        if size(t)<=6: e=v['标题']; fs=min(150,640/size(t)); settext(e,t,fs); [q.attrib.pop('spc',None) for q in e.iter(A+'rPr')]; place(e,(46,250-fs*1.25,700,fs*1.35)); L(e)
        else:
            v['标题'].getparent().remove(v['标题']); r=two(t) if size(t)>9 else (t,); fs=min(66,640/max(map(size,r))/1.04); text(s,(56,226-len(r)*fs*1.25,720,len(r)*fs*1.25),[para(run(q,fs,'反','Heavy'),ls=100) for q in r],'b')
        settext(v['副题'],sub,fit(sub,20,300)); settext(v['署名'],who,18); L(v['署名']); L(v['副题'])
        if p: old=v['底']; n=photo(s,X,p,(0,0,960,540),line=False); old.addprevious(n); old.getparent().remove(old)
    elif X.name=='工业蓝':
        if p: swap(s,v['底'],nice(ImageOps.fit(p.im.convert('RGB'),(1320,1080),Image.LANCZOS,centering=(.62,.45)),('#040F3A','#2B57A8','#EAF3FF')),(300,0,660,540))
        else:   # 没给图：不拿稿子自带的机器照片凑数，换成同一套稿子的光波
            e=part(X,'波',s,(330,250,760,150)); v['罩'].addnext(e); v['底'].getparent().remove(v['底'])
        gold=c.get('亮字',''); a,b=v['字1'],v['字2']; tr=a.getparent()
        if size(t)<=6 and all(ord(z)>127 for z in t):   # 短标题：一个字一个框，毛笔字大小错落
            n=len(t); w=min(124,620/n); x=44
            for i,z in enumerate(t):
                g=z in gold; e=copy.deepcopy(b if g else a); uid[0]+=1; e[0].find(P+'cNvPr').set('id',str(uid[0])); fs=w*(1.42 if g else 1.26 if i%2==0 else 1.16); settext(e,z,fs); a.addprevious(e); place(e,(x+i*w-40,165-fs*.66+(8 if i%2 else -6),w+80,fs*1.3)); L(e); [q.get_or_add_pPr().set('algn','ctr') for q in e.iter(A+'p')]
            v['星'].getparent().remove(v['星'])
        else:
            r=two(t,gold) if size(t)>9 else (t,); fs=min(76,(640 if len(r)>1 else 700)/max(map(size,r))/1.03)
            for i,q in enumerate(r):
                j=q.find(gold) if gold else -1; parts_=[(q[:j],'反'),(gold,'黄'),(q[j+len(gold):],'反')] if j>=0 else [(q,'反')]
                text(s,(44,250-(len(r)-i)*fs*1.28,760,fs*1.28),[para(''.join(run(z,fs,k,'题') for z,k in parts_ if z),ls=100)],'ctr')
            v['星'].getparent().remove(v['星'])
        tr.remove(a); tr.remove(b); settext(v['副题'],sub,fit(sub,30,560)); L(v['副题']); place(v['副题'],(44,276,600,48)); settext(v['署名'],who,18); place(v['署名'],(40,464,420,28)); L(v['署名']); [q.get_or_add_pPr().set('algn','l') for q in v['署名'].iter(A+'p')]
    else:
        r=two(t) if size(t)>15 else (t,); fs=min(54,820/max(map(size,r))/1.05,132/len(r)/1.22); e=v['标题']; settext(e,'\n'.join(r),fs); b=next(e.iter(P+'txBody')); ps=b.findall(A+'p'); q0=ps[0]
        if len(r)>1: q1=copy.deepcopy(q0); q0.addnext(q1); [z.__setattr__('text',k) for z,k in((next(q0.iter(A+'t')),r[0]),(next(q1.iter(A+'t')),r[1]))]
        place(e,(66,128,828,154)); [z.set('anchor','ctr') for z in e.iter(A+'bodyPr')]; [z.get_or_add_pPr().set('algn','ctr') for z in e.iter(A+'p')]; e.getparent().remove(v['副题']) ; e.getparent().remove(v['署名'])
        if p:   # 有图：照片铺在横幅下面
            n=photo(s,X,p,(27,293,905,220),line=False); e.addprevious(n); text(s,(66,44,828,52),[para(run(sub,fit(sub,26,800),'绿','Bold'),'ctr',100)],'ctr')
            if who: w=size(who)*17+60; part(X,'丝带',s,(932-w,473,w,40)); text(s,(932-w,473,w,40),[para(run(who,17,'反','Bold'),'ctr',100)],'ctr')
        else: text(s,(66,318,828,46),[para(run(sub,fit(sub,26,800),'绿','Bold'),'ctr',100)],'ctr'); who and text(s,(66,384,828,40),[para(run(who,19),'ctr',100)],'ctr')
# ---------- 时间线（整页）：每套真人稿有自己的画法
def road_kind(X,items,M):
    n=len(items)
    if not all(q['题'] and q['文'] and size(q['题'])<=9 for q in items): return None
    big=max(size(q['文']) for q in items); ok=[]
    if '夜路' in X.c['路'] and 3<=n<=4 and all(size(q['题'])<=6 and size(q['文'])<=(42,46,58,28)[i] for i,q in enumerate(items)): ok.append('夜路')
    if '波路' in X.c['路'] and 3<=n<=6 and big<=(52 if n<=4 else 34): ok.append('波路')
    if '蛇路' in X.c['路'] and n==4 and big<=70: ok.append('蛇路')
    if '轴路' in X.c['路'] and 3<=n<=6 and big<=80: ok.append('轴路')
    ok=[k for k in ok if M.pen(k)<=.13]; return M.pick(ok) if ok else None
def road(s,X,kind,items,y0):
    n=len(items)
    if kind=='夜路': return K.road(s,X,items,y0>105)
    if kind=='波路':
        part(X,'波',s,(-7,227,1071,177)); st=868/n; w=min(270,st*1.72); fs=17 if n<=4 else 15; W=[(0,480),(120,370),(243,312),(370,345),(497,394),(620,330),(740,232),(826,215),(960,250)]; wave=lambda v:next(b+(v-a)/(c-a)*(e-b) for (a,b),(c,e) in zip(W,W[1:]) if a<=v<=c)
        for i,q in enumerate(items):
            x=56+i*st; up=i%2==0; ww=min(w,914-x); h=lines(q['文'],fs,ww-14)*fs*1.34+8; tw=min(max(96,size(q['题'])*17+34),ww); wy=wave(x); ty=y0+2 if up else 418; a,b=(ty,wy) if up else (wy,ty+30)
            part(X,'波线',s,(x,a,0,b-a)); rect(s,(x-5,wy-5,10,10),SOLID(X.c['亮']),'ellipse'); label(s,X,'丝带',q['题'],(x,ty,tw,30),17); text(s,(x+10,ty+36,ww-14,h),[para(rich(q['文'],fs),ls=122)])
    elif kind=='蛇路':
        kk=min(1,(500-y0)/404); part(X,'蛇',s,(66,y0+12,820,392*kk)); X2=66+(451-100)/709*820; pos=[(66,y0+12+38*kk),(66,y0+12+220*kk),(X2,y0+12+226*kk),(X2,y0+12+38*kk)]
        for q,(x,y) in zip(items,pos): part(X,'点外',s,(x-10.5,y-10.5,21,21)); part(X,'点内',s,(x-6.5,y-6.5,13,13)); text(s,(x+20,y-17,370,34),[para(run(q['题'],24,'绿','Bold'),ls=100)],'ctr'); text(s,(x+20,y+22,374,130),[para(rich(q['文'],21 if size(q['文'])<=46 else 18),ls=128)])
    else:
        H=506-y0; part(X,'轴',s,(473,y0+2,14,H)); st=(H-16)/n; fs=20 if n<=4 else 18   # 轴在正中，左右交替
        for i,q in enumerate(items):
            y=y0+32+i*st; L=i%2==0; bx=70 if L else 516; al='r' if L else 'l'; part(X,'点外',s,(469.5,y-10.5,21,21)); part(X,'点内',s,(473.5,y-6.5,13,13)); text(s,(bx,y-19,374,38),[para(run(q['题'],25,'绿','Bold'),al,100)],'ctr'); text(s,(bx,y+22,374,min(st*2-50,532-y-22)),[para(rich(q['文'],fs),al,124)])

def _late(n):
    def f(*a,**k):
        import blocks; return getattr(blocks,n)(*a,**k)
    return f
lin,shape,bare=_late('lin'),_late('shape'),_late('bare')
