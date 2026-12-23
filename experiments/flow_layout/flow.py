"""素材进来现排版：同一套真人稿的零件 + 按图片比例、条数、字数算位置。用法 python flow.py 内容.json 成品.pptx"""
import json,os,re,sys
from collections import Counter
sys.path[:0]=[os.path.dirname(os.path.abspath(__file__))]
from blocks import *
from lxml import etree
# ---------- 先把 AI 写的东西理顺，写错的用中文说清楚
KEYS={'章','标题','图','要点','图文对应','有先后','数字','表格','图表','结构','人物','一句话'}
_ok=set()
def opens(f):   # 坏图、改了后缀的 HEIC 先拦下来
    if f in _ok: return
    try:
        with Image.open(f) as im: im.load()
    except Exception: raise ValueError(f'图片 {os.path.basename(f)} 打不开，可能是文件坏了或是改了后缀的 HEIC，换成正常的 jpg 或 png') from None
    _ok.add(f)
def clean(p,base):
    if not isinstance(p,dict): raise ValueError('每一页要写成 {"标题":…}')
    bad=[k for k in p if k not in KEYS]
    if bad: raise ValueError(f'不认识“{"、".join(map(str,bad))}”，只能用：{"、".join(sorted(KEYS))}')
    S=lambda v:'' if v is None else str(v).strip(); L=lambda v:[] if v in(None,'',{}) else v if isinstance(v,list) else [v]; yes=lambda v:v is True or str(v).strip().lower() in('true','是','1'); q={'章':S(p.get('章')),'标题':S(p.get('标题')),'一句话':S(p.get('一句话')),'有先后':yes(p.get('有先后')),'图文对应':yes(p.get('图文对应'))}
    if not 1<=size(q['标题'])<=14: raise ValueError('标题要 2～12 个字')
    if size(q['一句话'])>34: raise ValueError('“一句话”太长，压到 25 个字以内')
    def pic(f):
        if not f: raise ValueError('有一张图没写“文件”')
        if not os.path.isfile(os.path.join(base,f)): raise ValueError(f'找不到图片 {f}，检查文件名和后缀')
        opens(os.path.join(base,f)); return f
    q['图']=[{**(g if isinstance(g,dict) else {}),'文件':pic(S(g.get('文件') if isinstance(g,dict) else g)),'说明':S(g.get('说明')) if isinstance(g,dict) else ''} for g in L(p.get('图'))]
    if len(q['图'])>8: raise ValueError('一页最多 8 张图，拆成两页')
    q['要点']=[z for z in ({'题':S(g.get('题')),'文':S(g.get('文'))} if isinstance(g,dict) else {'题':'','文':S(g)} for g in L(p.get('要点'))) if z['题'] or z['文']]
    if len(q['要点'])>6: raise ValueError('一页最多 6 条要点，拆成两页')
    q['数字']=[]
    for g in L(p.get('数字')):
        if not isinstance(g,dict) or not S(g.get('值')) or not S(g.get('名')): raise ValueError('“数字”每个都要写成 {"值":"46万元","名":"线上销售额"}')
        q['数字'].append({'值':S(g['值']),'名':S(g['名'])})
    if len(q['数字'])>5: raise ValueError('一页最多 5 个数字')
    tb=p.get('表格'); q['表格']=None
    if tb:
        if not isinstance(tb,list) or len(tb)<2 or any(not isinstance(r,list) or not r or len(r)!=len(tb[0]) for r in tb): raise ValueError('“表格”要是二维数组，至少两行，每行格数和表头一样多')
        if len(tb)>11 or len(tb[0])>8: raise ValueError('表格最多 11 行 8 列，拆成两页')
        q['表格']=[[S(c) for c in r] for r in tb]
    q['人物']=[]
    for g in L(p.get('人物')):
        if not isinstance(g,dict) or not S(g.get('名')) or not S(g.get('图')): raise ValueError('“人物”每个都要有“图”和“名”')
        q['人物'].append({'图':pic(S(g['图'])),'名':S(g['名']),'职':S(g.get('职')),'介绍':S(g.get('介绍'))})
    if len(q['人物'])>5: raise ValueError('一页最多 5 个人，拆成两页')
    if q['人物'] and (q['图'] or q['要点'] or q['表格'] or q['数字']): raise ValueError('人物页不放图、要点、数字、表格，拆成两页')
    g=p.get('图表'); q['图表']=[]
    if g:
        g=g if isinstance(g,list) and all(isinstance(z,dict) for z in g) else [g if isinstance(g,dict) else {'数据':g}]
        if len(g)>3: raise ValueError('一页最多 3 张图表')
        q['图表']=[{**chart_spec(z.get('数据')),'说明':S(z.get('说明')),**({'点亮':S(z['点亮'])} if S(z.get('点亮')) else {})} for z in g]
        for z in q['图表']:
            w=z['点亮']; m=[n for n in z['c'] if n==w] or [n for n in z['c'] if w and (w in n or n in w)]
            if w and len(z['v'])>1: raise ValueError('有几列数值的图表不能写“点亮”，删掉它')
            if w and len(m)!=1: raise ValueError(f'“点亮”要写图表里某一项的名称：{"、".join(z["c"])}')
            z['点亮']=m[0] if w else ''
    g=p.get('结构'); q['结构']=None
    if g:
        b=g.get('分支') if isinstance(g,dict) else None
        if not isinstance(b,list) or not S(g.get('中心')) or not 2<=len(b)<=5: raise ValueError('“结构”写成 {"中心":"合作社","分支":[{"题":"种植组","下":["育秧","插秧"]}]}，2～5 个分支')
        q['结构']={'中心':S(g['中心']),'分支':[{'题':S(z.get('题')) if isinstance(z,dict) else S(z),'下':[S(v) for v in L(z.get('下')) if S(v)] if isinstance(z,dict) else []} for z in b]}
        if any(not z['题'] or len(z['下'])>4 for z in q['结构']['分支']): raise ValueError('“结构”每个分支都要有“题”，下面最多 4 项')
    if q['人物'] and (q['图表'] or q['结构']): raise ValueError('人物页不放图表、结构，拆成两页')
    if sum(bool(q[k]) for k in('表格','图表','结构'))>2: raise ValueError('表格、图表、结构一页最多放两样，拆成两页')
    if (q['表格'] or q['图表'] or q['结构']) and len(q['图'])>4: raise ValueError('这页已经有表或图表，照片最多再放 4 张')
    if q['图文对应'] and len(q['图'])!=len(q['要点']): raise ValueError('“图文对应”要求图和要点一样多，一张图配一条')
    if q['图文对应'] and len(q['图'])>4: raise ValueError('“图文对应”一页 2～4 组，拆成两页')
    if q['图文对应'] and (q['表格'] or q['图表'] or q['结构']): raise ValueError('“图文对应”的页不再放表格、图表、结构，拆成两页')
    if not any(q[k] for k in('图','要点','数字','表格','图表','结构','人物')): raise ValueError('这页只有标题，没有内容')
    return q
# ---------- 一页：把能用的摆法都试一遍，最近用过的扣分，所以相邻页不会一个样
class Log:
    def __init__(s): s.pages=[]; s.n=Counter(); s.pool=[]; s.out=[]; s.amb=0
    def pen(s,t): return .42*(len(s.pages)>0 and t in s.pages[-1])+.2*(len(s.pages)>1 and t in s.pages[-2])+.12*s.n[t]
    def pick(s,ts): return min(ts,key=s.pen)
def page(pr,X,p,base,k,M,ch=None):
    if X.auto and p['人物']:
        import mix; s=pr.slides.add_slide(X.src.slide_layout); [s.shapes._spTree.remove(e) for e in list(s.shapes._spTree)[2:]]; M.now=[]; return M.done(mix.page_people(s,X,p,k,base,ch),k,M.now[:],[])
    if X.auto: import mix; s=pr.slides.add_slide(X.src.slide_layout); [s.shapes._spTree.remove(e) for e in list(s.shapes._spTree)[2:]]; pics=[Pic(d,base) for d in p['图']]; return M.done(mix.page(s,X,p,k,M,pics,None,ch),k,M.now[:],pics)
    s=pr.slides.add_slide(X.src.slide_layout); use=[]; order=p['有先后']; say=p['一句话']; ns=p['数字']; items=p['要点']; ppl=p['人物']; tab=p['表格']; pics=[Pic(d,base) for d in p['图']]; chars=sum(size(q['题']+q['文']) for q in items); ts=tiles(pics); shots=all(q.kind=='照片' for q in pics)
    for c in p['图表']: b=Box('图表',c,c['说明'],*((1.5,1.9,2.5) if c['k']=='环' else (1.15,1.6,2.4) if len(p['图表'])==1 else (.72 if len(c['c'])<=3 else .95,1.3,2.4))); b.narrow=len(p['图表'])>1; ts.append(b)
    if p['结构']: ts.append(Box('结构',p['结构'],'',1.3,1.9,2.4))
    if tab: r=max(360,sum(max(size(z[j]) for z in tab) for j in range(len(tab[0])))*18+len(tab[0])*26)/(len(tab)*40); ts.append(Box('表格',tab,'',r*.62,r,r*1.5))
    if tab and len(ts)==1 and not items and not ns and re.search('合计|总计|共计',tab[-1][0]) and len(tab[0])>=3 and all(re.search(r'\d{4}|年|月|季',z) for z in tab[0][1:]):   # 有合计又跨年份：旁边补一张合计走势
        try: c=chart_spec([['','合计']]+[[a,b] for a,b in zip(tab[0][1:],tab[-1][1:])]); ts.append(Box('图表',c,tab[-1][0],.8,1.0,1.5))
        except ValueError: pass
    ins=insight(ts[0].data) if len(ts)==1 and ts[0].kind=='图表' and not items and not ns else []
    lone=say if len(ts)==1 and len(pics) and ts[0].kind=='文件' and not items and not ns else ''   # 只有一份证书或合同：结论放大摆到旁边
    hd=''
    if lone: say=''
    elif not say and len(ts)==1 and pics and ts[0].kind=='文件' and len(items)==1 and not ns and re.search('荣誉|证书|奖|称号|认证',p['标题']+ts[0].cap+items[0]['题']+items[0]['文']): lone=items[0]['文'] or items[0]['题']; hd=items[0]['题'] if items[0]['文'] else ''
    big=len(ts)==1 and len(pics)==1 and shots and pics[0].w>=1100 and 1.25<=pics[0].r<=2.5
    # 两样以上的内容：分区排
    kn=sum(bool(z) for z in(ns,p['图表'],tab,p['结构'],pics,items and not p['图文对应']))
    if not ppl and not(kn==2 and pics and items and len(pics)==1 and len(items)<=2 and big) and (kn>=2 or kn==1 and not pics and not (order and items) or p['图文对应'] or len(p['图表'])>1):
        back(s,X,'常',None,k); head(s,X,p['标题'],'',ch); return M.done(['常']+compose(s,X,p,X.c['区'],k,M,pics,ts),k,M.now[:],pics)
    # 背景
    bg='常'; side=None; rk=None
    if order and not ts and not ns and items: rk=road_kind(X,items,M)
    if rk: bg=rk
    elif big and len(items)<=3 and chars<=130 and len(ns)<=3 and not order and M.pen('大图')<.12 and '大图' not in sum(M.pages[-3:],[]): bg='大图'; side=calm_side(pics[0])
    elif not pics and X.c['染'] and M.pool and (not ts or M.n['染']<3) and M.pen('染')<.3: bg='染'
    use.append(bg); back(s,X,bg,pics[0] if bg=='大图' else M.pool[M.n['染']%len(M.pool)] if bg=='染' else None,side)
    x,y,W,H=X.c['区']; spots=[z for z in X.c['话'] if not(z=='话上' and (bg=='大图' or ppl))]
    if '题旁' in spots: spots=['题旁'] if size(p['标题'])*28+size(say)*19+60<=860 and M.pen('题旁')<.7 else [z for z in spots if z!='题旁']
    if rk=='夜路': spots=['路上']
    if rk=='波路' or rk in('蛇路','轴路') and '题旁' not in spots: spots=['话上']
    z=M.pick(spots) if say else ''; head(s,X,p['标题'],say if z=='题旁' else '',ch)
    if say:   # 结论：标题旁、标题下，或者底部
        use.append(z); by={'话上':84,'路上':76}.get(z,y+H-40); f0=min({'话上':24,'路上':19}.get(z,26 if not C['浅'] else 23),W/size(say)*.92)
        if z!='题旁':
            if z=='话条': ww=min(W,size(say)*f0*1.1+170); bar(s,X,'',(480-ww/2,by,ww,40),f0)
            text(s,(x,by,W,40),[para(rich(say,f0,'Bold',1.18 if not C['浅'] else 1.1),'ctr',100)],'ctr'); H-={'话上':36,'路上':0}.get(z,56); y+=36 if z=='话上' else 0
    if rk: road(s,X,rk,items,y if rk!='夜路' else 110 if say else 100); return M.done(use,k,['时间线·'+rk])
    if ppl:
        w=M.pick(['人列','人卡']) if X.has('人框') and len(ppl) in(1,2,4) and any(size(q['介绍'])>12 for q in ppl) else '人卡'; use.append(w); (people_side if w=='人列' else draw_people)(s,X,ppl,(x,y,W,H),base); return M.done(use,k,[w])
    if bg=='大图':
        w=W*.44 if items or ns else W; bx=x if side=='左' else x+W-w
        if not items and not ns: p0=pics[0]; p0.cap and ribbon(s,X,p0.cap,(bx,y,W,H-4)); return M.done(use,k,['整页大图'])
        h=H
        if ns and not items: nw=min(w,250); nh=min(H,len(ns)*104+16); nums_col(s,X,ns,(bx if side=='左' else bx+w-nw,y+(H-nh)/2,nw,nh)); ns=[]
        if ns: nh=min(92,H*.26); (nums_laurel if len(ns)<=2 and X.name=='青山绿' and M.pen('桂冠')<M.pen('数条') else draw_nums)(s,X,ns,(bx,y+H-nh,w,nh)); h-=nh+14
        if items:
            pl=[q for q in text_plans(items,w,h,order) if q[1] in('一张卡','角框卡','云卡','斜条')]
            if not pl: raise ValueError('字太多，一页放不下，拆成两页')
            b=max(pl,key=lambda q:q[0]-M.pen(q[1])); use.append(b[1]); draw_text(s,X,items,(bx,y,w,h),b,order,edge=side=='右')
        pics[0].cap and ribbon(s,X,pics[0].cap,(x+w+30 if side=='左' else x,y,W-w-30,H-4)); return M.done(use,k,['整页大图',use[-1]])
    if lone:
        dw=min(W*.5,H*ts[0].r); R=k%2==0; dh=min(H,dw/ts[0].r); draw_tile(s,X,ts[0],(x+W-dw-20 if R else x+20,y+(H-dh)/2,dw,dh),False)   # 证书合同整张露出来，不裁
        b=(x+10 if R else x+dw+50,y,W-dw-60,H); w='桂冠证书' if re.search('荣誉|证书|奖|称号|认证',p['标题']+ts[0].cap+lone) else '角框卡'; use.append(w)
        if w=='桂冠证书': honor(s,X,lone,b,hd)
        else: draw_text(s,X,[{'题':'','文':lone}],b,next(q for q in text_plans([{'题':'','文':lone}],b[2],b[3],False,True) if q[1]!='斜条'),False)
        return M.done(use,k,[w])
    if ins: w=190; R=k%2==0; nums_col(s,X,ins,(x+W-w if R else x,y+14,w,H-14)); W-=w+20; x+=0 if R else w+20; use.append('图表带增幅')
    if ns:   # 数字：底部一条 / 桂冠 / 侧边一列 / 单独一页放大
        if not ts and not items: draw_nums(s,X,ns,(x+40,y+H*.14,W-80,H*.66),True); use.append('大数'); M.out.append('  ↑ 这一页只有数字，有相关的图就配上'); return M.done(use,k,['大数字'])
        lau=X.name=='青山绿' and len(ns)<=4 and all(size(q['值'])<=6 and size(q['名'])<=8 for q in ns); opt=['数条']+(['桂冠'] if lau else [])+(['数列'] if 2<=len(ns)<=4 and H>=300 and (ts or len(items)<=4) and not (tab or p['结构']) else []); z=M.pick(opt); use.append(z)
        if z=='数列': w=196; R=k%2==0; nums_col(s,X,ns,(x+W-w if R else x,y+4,w,H-8)); W-=w+20; x+=0 if R else w+20
        else: h=(74 if ts else 112) if z=='数条' else 92; (draw_nums if z=='数条' else nums_laurel)(s,X,ns,(x,y+H-h,W,h)); H-=h+16
    # 一张图配一条字
    if p['图文对应'] and len(pics)==len(items) and all(isinstance(t,Tile) for t in ts) and 2<=len(items)<=4:
        for a,b in zip(pics,items):   # 说明和小标题重复就只留小标题
            if not b['题']: b['题']=a.cap
            if a.cap and a.cap in b['题']: a.cap=''
        can={'光框':W/len(items)>=190,'题签卡':W/len(items)>=190,'台卡':W/len(items)>=190,'条下':True,'错落':len(items)>2 and H>=330,'交错行':len(items)<=3 and H/len(items)>=112}; opt=[z for z in X.c['配'] if can[z]]
        for z in sorted(opt,key=M.pen):
            try: n0=len(s.shapes._spTree); (rows_zig(s,X,pics,items,(x,y,W,H),order) if z=='交错行' else pairs(s,X,pics,items,(x,y,W,H),z,order)); use.append(z); return M.done(use,k,[z],pics)
            except ValueError as e: err=e; [s.shapes._spTree.remove(q) for q in list(s.shapes._spTree)[n0:]]
        if opt: raise err
    if ts and not items:
        if len(pics)==len(ts)>=5 and shots and not order and not any(q.main for q in pics) and W>800 and H>300 and M.pen('照片墙')<=M.pen('拼图'): use.append('照片墙'); wall(s,X,pics,(x,y,W,H)); return M.done(use,k,['透视照片墙'],pics)
        if tab and len(ts)==1 and vs_ok(tab) and M.pen('对比条')<=M.pen('整表'): versus(s,X,tab,(x,y,W,H)); use.append('对比条'); return M.done(use,k,['两方对比'])
        if tab and len(ts)==1: draw_table(s,X,tab,(x+30,y,W-60,H)); use.append('整表'); return M.done(use,k,['整表'])
        use.append('拼图'); g=30 if order else GAP; sc,o=pack(ts,W,H,order=order)
    elif items and not ts:
        pl=text_plans(items,W,H,order,True)
        if not pl: raise ValueError('字太多，一页放不下，拆成两页')
        b=max(pl,key=lambda q:q[0]-M.pen(q[1])); use.append(b[1])
        if b[1]=='斜条': w=min(W,max(size(q['题'] or q['文']) for q in items)*b[2]['fs']+230); x+=(W-w)/2; W=w
        if chars<110 and not ns: M.out.append('  ↑ 这一页偏空：没有图、字也少，有相关的图就配上，没有就不用管')
        draw_text(s,X,items,(x,y,W,H),b,order); return M.done(use,k,[b[1],f'{b[2]["fs"]:g}号'])
    else:
        best=None
        for f in [i/100 for i in range(24,71,2)]:
            for way in('左右','上下'):
                tb,vb=((W*f-GAP/2,H),(W*(1-f)-GAP/2,H)) if way=='左右' else ((W,H*f-GAP/2),(W,H*(1-f)-GAP/2))
                if tb[0]<200 or tb[1]<60 or vb[1]<120: continue
                pl=text_plans(items,*tb,order)
                if not pl: continue
                sv,o=pack(ts,*vb,order=order); b=max(pl,key=lambda q:q[0]*.9-M.pen(q[1])); q=(sv+b[0]*.9-M.pen(b[1])+.45*(vb[0]*vb[1])/(W*H)-(.16 if way=='上下' and M.pages and '上下' in M.pages[-1] else 0)-(5*max(0,.73-vb[1]/H) if way=='上下' and p['图表'] else 0),way,f,b,tb,vb,o)
                if best is None or q[0]>best[0]: best=q
        if not best: raise ValueError('图加字一页放不下，拆成两页')
        _,way,f,pl,tb,vb,o=best; use+=[way,pl[1]]
        if way=='左右':
            z=M.pick(['字左','字右']); use.append(z)
            if z=='字左': draw_text(s,X,items,(x,y,*tb),pl,order); x+=tb[0]+GAP
            else: draw_text(s,X,items,(x+vb[0]+GAP,y,*tb),pl,order,edge=x+W>900)
        else: draw_text(s,X,items,(x,y+vb[1]+GAP,*tb),pl,order)
    if any(min(b[2],b[3])<44 for _,b in o): raise ValueError('图太多或太细长，摆出来看不清，拆成两页或换图')
    if order and len(ts)>1 and not items:
        for i,(t,_) in enumerate(o): t.cap=f'{i+1}  {t.cap}' if t.cap else ''
    ph=[(t,b) for t,b in o if t.kind=='照片' and t.cap]; row=len({round(b[1]) for _,b in o})==1; can={'斜签':all(b[2]>=190 for _,b in ph),'上条':row and len(o)<=3 and len(ph)==len(o) and all(b[3]>=215 for _,b in o)}; cs=M.pick([z for z in X.c['图说'] if can.get(z,True)]) if ph else X.c['图说0']; ph and use.append(cs)
    for t,(a,b,c,d) in o:
        if isinstance(t,Tile) and t.pics[0].w<c*1.25: M.out.append(f'  ↑ {os.path.basename(t.pics[0].file)} 只有 {t.pics[0].w} 像素宽，放大会糊，有清楚的原图就换上')
    for t,(a,b,c,d) in sorted(o,key=lambda q:-q[1][0]): draw_tile(s,X,t,(x+a,y+b,c,d),False,cs)
    if order and row and len(o)>1 and not items:
        for t,(a,b,c,d) in o[:-1]: arrow(s,X,x+a+c+GAP/2,y+b+d/2,44,26)
    M.done(use,k,[z for z in use if z!='常'],pics)
def done(M,use,k,what,pics=()):
    M.pages.append(use); M.n.update(use); M.out.append(f'第{k-1}页《{M.title}》 '+' · '.join(map(str,what)))
Log.done=done
def slim(pr):   # 原稿嵌了十几套完整字体，只留成品里真用到的
    used=set()
    for s in pr.slides:
        for e in s._element.iter(A+'latin',A+'ea'): used.add(e.get('typeface'))
        xml=etree.tostring(s._element,encoding='unicode'); ids=set(re.findall(r'"(rId\d+)"',xml))   # 零件原来带的图已经换掉，别一起存进去
        for r,v in list(s.part.rels.items()):
            if r not in ids and v.reltype==RT.IMAGE: s.part.drop_rel(r)
    for f in list(pr.part._element.iter(P+'embeddedFont')):
        n=f.find(P+'font').get('typeface')
        if n in used and n not in('等线','等线 Light','微软雅黑','黑体','Arial Bold','Impact'): continue
        for c in list(f): 
            if c.get(R+'id'): pr.part.drop_rel(c.get(R+'id'))
        f.getparent().remove(f)
def main(src,out):
    try: d=json.load(open(src,encoding='utf-8-sig'))
    except ValueError as e: print(f'{src} 不是合格的 JSON（多逗号、少引号，或没存成 UTF-8）：{e}'); return 1
    if not isinstance(d,dict) or not isinstance(d.get('封面'),dict) or not isinstance(d.get('页面'),list) or not d['页面']: print('最外层要有“封面”{…} 和“页面”[…]'); return 1
    base=os.path.dirname(os.path.abspath(src)); M=Log(); bad=[]; st=str(d.get('风格') or '').strip()
    if st not in S: print('要改：\n- 最外层写上 "风格"，按这份材料的场景从下面选一个：\n'+'\n'.join(f'    {k}：{v["说明"]}' for k,v in S.items())); return 1
    X=Skin(st); pr=X.pr; c={k:str(v).strip() for k,v in d['封面'].items() if v is not None}
    if not 2<=size(c.get('标题',''))<=26: bad.append('封面：标题要 2～24 个字')
    if not 1<=size(c.get('副标题',''))<=28: bad.append('封面：副标题要写，最多 26 个字')
    if size(c.get('署名',''))>34: bad.append('封面：署名太长，压到 30 个字以内')
    if c.get('图') and not os.path.isfile(os.path.join(base,c['图'])): bad.append(f'封面：找不到图片 {c["图"]}')
    elif c.get('图'):
        try: opens(os.path.join(base,c['图']))
        except ValueError as e: bad.append(f'封面：{e}')
    if c.get('亮字') and c['亮字'] not in c.get('标题',''): bad.append('封面：“亮字”要是标题里连着的几个字')
    if not bad:   # 纯文字页的背景从本稿的横幅照片里取，染成同一个色
        seen=set()
        for g in [c.get('图')]+[g for p in d['页面'] if isinstance(p,dict) for g in (p.get('图') if isinstance(p.get('图'),list) else [])]:
            f=g.get('文件') if isinstance(g,dict) else g
            if not isinstance(f,str) or f in seen or not os.path.isfile(os.path.join(base,f)): continue
            seen.add(f)
            try: q=Pic(g,base)
            except Exception: continue
            if q.kind=='照片' and 1.25<=q.r<=2.6 and q.w>=900: M.pool.append(q)
            if len(M.pool)==4: break
    zs=[str(p.get('章') or '').strip() if isinstance(p,dict) else '' for p in d['页面']]; L=[]   # 章：连着的几页算一章
    for z in zs:
        if z and (not L or L[-1]!=z): L.append(z)
    if L and (len(set(L))!=len(L) or not all(zs)): bad.append('“章”：每一页都要写，同一章的页要连着放，章名不能重复'); L=[]
    if L and not 2<=len(L)<=6: bad.append('“章”要分 2～6 章'); L=[]
    if any(size(z)>7 for z in L): bad.append('“章”的名字压到 6 个字以内'); L=[]
    chs=lambda i:(L,L.index(zs[i])) if L else None; C['题名']=c.get('标题','')
    if L and not bad: end=twin(X); ts_=pr.slides.add_slide(X.src.slide_layout); toc(X,ts_,L,['、'.join(str(p.get('标题') or '') for p,z in zip(d['页面'],zs) if z==c_) for c_ in L],M.pool or ([Pic(c['图'],base)] if c.get('图') else []))
    for k,p in enumerate(d['页面'],2):
        name=p.get('标题') if isinstance(p,dict) else p
        M.title=name
        try: page(pr,X,clean(p,base),base,k,M,chs(k-2))
        except ValueError as e: bad.append(f'第{k-1}页《{name}》：{e}')
        except Exception as e: bad.append(f'第{k-1}页《{name}》：程序没排出来（{type(e).__name__}: {e}），把这页内容改简单些')
    if bad: print('要改：\n'+'\n'.join('- '+b for b in bad)); return 1
    has=lambda p:sum(min(2,len(p[z]) if z=='图表' else len(p[z])//2+1) if z in('图表','图') and isinstance(p.get(z),list) else bool(p.get(z)) for z in('数字','图表','图','要点','表格','结构','人物')); thin=[f'第{i}页《{p.get("标题")}》' for i,p in enumerate(d['页面'],1) if has(p)<2 and not p.get('人物')]
    if thin: M.out.append('建议改：'+'、'.join(thin)+' 只放了一样内容，显得空。把同一主题的数字、图表、照片或要点并进来，或者和相邻的页合并')
    low=[p['标题'] for p in d['页面'] if not str(p.get('有先后') or '').lower() in('true','是','1') and not any(p.get(z) for z in('图表','图','表格','结构','人物')) and sum(size(str(q.get('题') or '')+str(q.get('文') or '')) if isinstance(q,dict) else size(str(q)) for q in (p.get('要点') if isinstance(p.get('要点'),list) else []))<70 and not thin]
    if len(low)>1: M.out.append('建议改：'+'、'.join(f'《{z}》' for z in low)+' 这几页没有图表也没有照片，字也少。能比大小的数字（比如今年和去年、我们和对方）画成“图表”；内容还是少，就把其中两页合成一页，合完检查章名')
    if not L: M.out.append('建议改：每页都写上“章”（整份 3～5 章），程序会自动加目录页、章节导航和致谢页')
    if L:   # 封底：和封面同一个画面，换成致谢
        o=(X.cover,X.cv); X.cover=end; X.cv={e[0].find(P+'cNvPr').get('name')[3:]:e for e in end.shapes._spTree if len(e) and e[0].find(P+'cNvPr') is not None and (e[0].find(P+'cNvPr').get('name') or '').startswith('封面:')}; cover(X,{**c,'标题':'感谢聆听','副标题':c['标题'].replace(' ',''),'亮字':'' if X.c.get('封')=='毛笔' else '谢'},base); X.cover,X.cv=o
    cover(X,c,base); ids=pr.slides._sldIdLst; q=list(ids); e=q[1]; ids.remove(e); pr.part.drop_rel(e.get(R+'id'))
    if L: ids.remove(q[2]); ids.append(q[2])
    for z in list(pr.part._element.iter('{http://schemas.microsoft.com/office/powerpoint/2010/main}sectionLst')): w=z.getparent(); w.getparent().remove(w)
    slim(pr); pr.save(out); print('\n'.join(M.out)); print(f'已生成 {out}，{len(ids)} 页，风格：{st}'); return 0
if __name__=='__main__': sys.exit(main(*sys.argv[1:3]))
