"""自动拆一份真人稿：常驻底、标题、卡片、标签、圆环、铺底、数字饰。输出 工作/<名>.pptx（1 封面 2 零件）和 .json
用法：cut.py 名 真人稿.pptx"""
import sys,os,io,re,copy,json,collections,math,hashlib; HERE=os.path.dirname(os.path.abspath(__file__)); TOOL=os.path.dirname(HERE); WORK=HERE+'/工作/'; os.makedirs(WORK,exist_ok=True); sys.path[:0]=[HERE,TOOL]
import mk4; from mk4 import *; from scan import walk,look,T as TG
from PIL import ImageStat
OUTD=WORK
VETO=json.load(open(HERE+'/veto.json',encoding='utf-8'))   # 看过渲染图以后决定扔掉的
def txt(e): return ''.join(t.text or '' for t in e.iter(A+'t')).strip()
def sz(e): return max([int(r.get('sz')) for r in e.iter(A+'rPr') if r.get('sz')] or [0])/100
def alpha(e,part):   # 图片是不是抠好的透明图
    b=next(e.iter(A+'blip'),None)
    try: im=Image.open(io.BytesIO(part.related_part(b.get(R+'embed')).blob)); return im.mode in('RGBA','LA','P') and im.convert('RGBA').getchannel('A').getextrema()[0]<200
    except Exception: return None
def shot(e,part):   # 零件里夹着照片（颜色又多又杂），多半是人或产品
    for b in e.iter(A+'blip'):
        try: im=Image.open(io.BytesIO(part.related_part(b.get(R+'embed')).blob)).convert('RGBA').resize((48,48))
        except Exception: return True
        px=[q for q in im.getdata() if q[3]>200]; import colorsys
        if len(px)>500 and len({(r//32,g//32,b_//32) for r,g,b_,_ in px})>26: return True
    return False
def ok(e):   # 能单独拿出来的
    if e.tag==P+'graphicFrame': return False
    return not any(True for _ in e.iter(A+'grpFill'))
def cut(name,path):
    pr=Presentation(path); W,H=pr.slide_width,pr.slide_height; S=list(pr.slides); E=[[(e,x/W,y/H,w/W,h/H) for e,x,y,w,h in walk(s.shapes._spTree)] for s in S]; veto=set(VETO.get(name,{}).get('丢',[]))
    C=collections.defaultdict(set)
    for i,L in enumerate(E):
        for e,x,y,w,h in L: C[(look(e,S[i].part) or 'T',)+tuple(round(v*40) for v in(x,y,w,h))].add(i)
    key=lambda i,q:(look(q[0],S[i].part) or 'T',)+tuple(round(v*40) for v in q[1:])
    n=len(S); often={k for k,v in C.items() if len(v)>=max(3,.3*n)}
    lay=collections.Counter(s.slide_layout.name for s in S[1:]).most_common(1)[0][0]
    body=max(range(1,n),key=lambda i:(sum(key(i,q) in often for q in E[i])+(3 if S[i].slide_layout.name==lay else 0),-i)); body=VETO.get(name,{}).get('正文页',body+1)-1
    Th=[theme(s) for s in S]; got=[]; info={}
    def add(role,i,els,box):
        r=f'{role}{sum(1 for g in got if g[0].rstrip("0123456789")==role)}'
        if r in veto: got.append((r,None)); return None
        if role in('卡','圆','饰','签') and any(shot(e,S[i].part) for e in els): return None
        z=[bake(bring(e,S[i],S[body]),Th[i]) for e in els]
        for e in z:
            for b in list(e.iter(P+'txBody')): 
                if role!='标题': b.getparent().remove(b)
        got.append((r,group(z) if len(z)>1 else z[0])); info[r]=dict(页=i+1,框=[round(v,4) for v in box]); return r
    # 常驻底：正文页里多页同位置出现的，按原来的层次；角上的标志不要
    bg=S[body]._element.find(P+'cSld').find(P+'bg'); bp=bg.find(P+'bgPr') if bg is not None else None; bf=next((k for k in bp if k.tag in(A+'solidFill',A+'gradFill')),None) if bp is not None else None
    if bf is not None: e=parse_xml(f'<p:sp xmlns:p="{P[1:-1]}" xmlns:a="{NS}"><p:nvSpPr><p:cNvPr id="1" name="底色"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{W}" cy="{H}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{etree.tostring(bf,encoding="unicode")}<a:ln><a:noFill/></a:ln></p:spPr></p:sp>'); S[body].shapes._spTree.append(e); add('底',body,[e],(0,0,1,1)); e.getparent().remove(e)
    if bg is not None: S[body]._element.find(P+'cSld').remove(bg)
    for q in E[body]:
        e,x,y,w,h=q
        if key(body,q) not in often or txt(e) or not ok(e): continue
        if e.tag==P+'pic' and x>.7 and y<.15 and w<.25: continue
        add('底',body,[e],(x,y,w,h))
    # 标题：靠上、多页同位置、字最大
    ti=collections.Counter()
    for i,L in enumerate(E):
        for e,x,y,w,h in L:
            t=txt(e)
            if i and len(t)>=2 and y+h/2<.17 and sz(e)>=18 and x<.6: ti[(round(x*20),round(y*20))]+=1
    if ti:
        a,b=ti.most_common(1)[0][0]; c=[(i,q) for i,L in enumerate(E) for q in L if i and len(txt(q[0]))>=2 and sz(q[0])>=18 and (round(q[1]*20),round(q[2]*20))==(a,b)]; i,q=max(c,key=lambda z:sz(z[1][0]))
        r=add('标题',i,[q[0]],q[1:]); r and info[r].update(字=sz(q[0]),左=min(z[1][1] for z in c),例=txt(q[0])[:12])
    # 卡片、标签、圆环、铺底、数字饰
    cards=collections.defaultdict(list); labs=collections.defaultdict(list); beds=collections.defaultdict(list); rings=[]; orn=[]; rel=collections.Counter()
    for i,L in enumerate(E):
        if i==0: continue
        tx=[q for q in L if txt(q[0])]; k0={key(i,q) for q in L}&often
        for j,q in enumerate(L):
            e,x,y,w,h=q; v=look(e,S[i].part)
            if not v or w<=0 or h<=0 or not ok(e) or key(i,q) in often: continue
            pic=e.tag==P+'pic'; al=alpha(e,S[i].part) if pic else None
            if pic and not al: continue
            ins=[t for t in tx if t[1]>x-.01 and t[2]>y-.01 and t[1]+t[3]<x+w+.01 and t[2]+t[4]<y+h+.01]; m=sum(len(txt(t[0])) for t in ins)
            if w>=.9 and .15<=h<=.8 and y+h>=.93: beds[v].append((i,q,[e])); continue
            if .12<w<.85 and .14<h<.8 and m>=10 and not v.startswith('ellipse'):   # 卡片：连同贴在同一位置的描边、底纹
                same=[o[0] for o in L if o[0] is not e and look(o[0],S[i].part) and ok(o[0]) and not txt(o[0]) and (o[0].tag!=P+'pic' or alpha(o[0],S[i].part)) and max(0,min(x+w,o[1]+o[3])-max(x,o[1]))*max(0,min(y+h,o[2]+o[4])-max(y,o[2]))/max(1e-9,w*h+o[3]*o[4]-max(0,min(x+w,o[1]+o[3])-max(x,o[1]))*max(0,min(y+h,o[2]+o[4])-max(y,o[2])))>.72]
                els=[o[0] for o in L if o[0] is e or o[0] in same]; cards[v].append((i,q,els,m))
                for t in L:   # 标签压在卡片哪儿
                    if t[0] is e or not look(t[0],S[i].part) or not 2<=len(txt(t[0]))<=14 or t[4]>.12: continue
                    if t[1]>=x-.02 and t[1]+t[3]<=x+w+.02 and y-.06<t[2]<y+.12: rel[('骑' if t[2]<y-.005 else '内')+('中' if abs(t[1]+t[3]/2-x-w/2)<.03 else '左')]+=1
            elif .05<w<.42 and .03<h<.115 and w*16/9>h*1.7 and ins and 2<=len(txt(ins[-1][0]))<=14 and e.tag==P+'sp': labs[v].append((i,q,[e],ins[-1][0]))
        ce=[(j,q) for j,q in enumerate(L) if look(q[0],S[i].part) and ok(q[0]) and .9<q[3]*W/max(1,q[4]*H)<1.1 and .03<q[3]<.42 and (q[0].tag!=P+'pic' or alpha(q[0],S[i].part))]; seen=set()   # 圆环：同一圆心套着几层
        for j,q in sorted(ce,key=lambda z:-z[1][3]):
            if j in seen or q[3]<.1: continue
            cx,cy=q[1]+q[3]/2,q[2]+q[4]/2; g=[(a,b) for a,b in ce if a not in seen and abs(b[1]+b[3]/2-cx)<.012 and abs(b[2]+b[4]/2-cy)<.02 and b[3]<=q[3]+.001]
            if len(g)>=2: seen|={a for a,_ in g}; rings.append((i,q,[b[0] for _,b in sorted(g)],len(g)+q[3]*8))
        for t in tx:   # 数字饰：和数字编在一组里的花边
            if not re.match(r'^\D{0,8}[\dX.,]+\s*[%％万亿+个家项年人次篇倍]*',txt(t[0])) or sz(t[0])<14: continue
            g=t[0].getparent()
            if g.tag!=P+'grpSp': continue
            le=[o for o in L if g in o[0].iterancestors()]; x0,y0,x1,y1=min(o[1] for o in le),min(o[2] for o in le),max(o[1]+o[3] for o in le),max(o[2]+o[4] for o in le); dec=[o[0] for o in le if not txt(o[0]) and look(o[0],S[i].part) and ok(o[0])]
            if dec and .06<x1-x0<.3 and .05<y1-y0<.3 and len(dec)<60: orn.append((i,(t[0],x0,y0,x1-x0,y1-y0),dec,hash(tuple(sorted(look(d,S[i].part) for d in dec)))))
    rich_=lambda v:('/' in v)*1.5+(v.startswith('pic')*1)+(v.count('|')>1 and v.split('|')[-1]!='')*.8
    for v,L in sorted(cards.items(),key=lambda z:-(rich_(z[0])+min(3,len({q[0] for q in z[1]}))+len(z[1][0][2])*.5))[:16]:
        L.sort(key=lambda z:-(len(z[2])*3+min(z[3],80)/40)); i,q,els,m=L[0]; r=add('卡',i,els,q[1:]); r and info[r].update(次=len(L),样=v[:60])
    seen=set()
    for v,L in sorted(labs.items(),key=lambda z:-(rich_(z[0])+min(4,len(z[1])*.5))):
        g=(v.split('|')[0],round(L[0][1][3]/L[0][1][4]/2));
        if g in seen or len(seen)>=9: continue
        seen.add(g); i,q,els,t=L[0]; r=add('签',i,els,q[1:])
        if r:
            rp=next((z for z in t.iter(A+'rPr')),None); f=next((c for c in rp if c.tag in(A+'solidFill',A+'gradFill')),None) if rp is not None else None
            info[r].update(次=len(L),样=v[:60],字色=etree.tostring(bake(copy.deepcopy(f),Th[i]),encoding='unicode') if f is not None else '')
    for v,L in sorted(beds.items(),key=lambda z:-len(z[1]))[:7]: i,q,els=L[0]; r=add('铺',i,els,q[1:]); r and info[r].update(次=len(L),样=v[:60])
    for i,q,els,_ in sorted(rings,key=lambda z:-z[3])[:9]: r=add('圆',i,els,q[1:]); r and info[r].update(层=len(els))
    seen=set()
    for i,q,els,hh in orn:
        if hh in seen or len(seen)>=4: continue
        seen.add(hh); r=add('饰',i,els,q[1:]); r and info[r].update(层=len(els))
    # 封面：去掉所有字和字旁的小碎件，按名单去掉和题材绑死的照片
    c=S[0]; Cv=E[0]; big=[q for q in Cv if len(txt(q[0]))==1 and sz(q[0])>=80]; tl=max((q for q in Cv if txt(q[0])),key=lambda q:sz(q[0]),default=None); keep=[]
    drop=set(VETO.get(name,{}).get('封面丢',[]))
    for q in Cv:
        e,x,y,w,h=q; idn=e[0].find(P+'cNvPr').get('id')
        if txt(e) or idn in drop or e.tag==P+'cxnSp' or not ok(e) or (w*h<.02 and e.tag!=P+'pic') or w*h<.004 or y<-.1 and y+h<.02 or look(e,c.part) is None: continue
        keep.append(q)
    style=[]
    for q in(big or [tl]):
        rp=next(q[0].iter(A+'rPr')); z=bake(copy.deepcopy(rp),Th[0]); f=next((k for k in z if k.tag in(A+'solidFill',A+'gradFill')),None); ef=z.find(A+'effectLst'); ea=z.find(A+'ea'); style.append(dict(字=txt(q[0])[:1],号=sz(q[0]),填=etree.tostring(f,encoding='unicode') if f is not None else '',效=etree.tostring(ef,encoding='unicode') if ef is not None else '',体=ea.get('typeface') if ea is not None else ''))
    slots=[]   # 封面上原来放副标题、署名的地方
    for q in sorted([q for q in Cv if q not in big and q is not tl and len(txt(q[0]))>=4 and q[1]>0 and q[2]>.3],key=lambda q:-sz(q[0])*len(txt(q[0]))**.3):
        e,x,y,w,h=q; un=[o for o in keep if o[0] is not e and o[1]<=x+w*.3 and o[1]+o[3]>=x+w*.7 and o[2]<=y+h*.6 and o[2]+o[4]>=y+h*.4 and o[4]<.3 and o[3]<.75]; slots.append(dict(框=[round(v,3) for v in(x,y,w,h)],号=sz(e),底=[round(v,3) for v in un[-1][1:]] if un else None,齐=next((z.get('algn') for z in e.iter(A+'pPr') if z.get('algn')),'l')))
    ct=c.shapes._spTree; new=[bake(bring(q[0],c,c),Th[0]) for q in keep]
    [ct.remove(z) for z in list(ct)[2:]]
    for i,(q,e) in enumerate(zip(keep,new)):
        for b in list(e.iter(P+'txBody')): b.getparent().remove(b)
        ct.append(e); e[0].find(P+'cNvPr').set('name','封面:'+q[0][0].find(P+'cNvPr').get('id') if q[0][0].find(P+'cNvPr') is not None else f'封面:{i}'); e[0].find(P+'cNvPr').set('id',str(10+i))
    s=S[body]; t=s.shapes._spTree; [t.remove(e) for e in list(t)[2:]]
    for i,(r,e) in enumerate([g for g in got if g[1] is not None]):
        t.append(e); [z.set('id',str(100+i*300+k)) for k,z in enumerate(e.iter(P+'cNvPr'))]; e[0].find(P+'cNvPr').set('name','零件:'+r)
        for z in e.iter(P+'cNvPr'): z.attrib.pop('descr',None); z.attrib.pop('title',None); [z.remove(k) for k in list(z)]
        for x in e.iter(A+'t'): x.text='字' if (x.text or '').strip() else x.text
    slim(pr,c,s); f=OUTD+name+'.pptx'; pr.save(f)
    cols=collections.Counter()   # 全稿颜色，按面积加权
    for i,L in enumerate(E):
        for e,x,y,w,h in L:
            sp=e.find(P+'spPr')
            if sp is None or e.tag==P+'pic': continue
            for q in [k for k in sp if k.tag in(A+'solidFill',A+'gradFill')]:
                cc=[(Th[i].get(z.get('val'),z.get('val')) if z.tag==A+'schemeClr' else z.get('val')) for z in q.iter(A+'srgbClr',A+'schemeClr')]
                for z in cc:
                    if z and re.fullmatch('[0-9A-Fa-f]{6}',z): cols[z.upper()]+=min(.12,max(w,0)*max(h,0))/len(cc)
    tcol=collections.Counter()
    for i,L in enumerate(E):
        for e,*_ in L:
            for r in e.iter(A+'r'):
                rp=r.find(A+'rPr'); q=rp.find(A+'solidFill') if rp is not None else None
                if q is not None and len(q): z=q[0]; v=Th[i].get(z.get('val'),z.get('val')); v and re.fullmatch('[0-9A-Fa-f]{6}',v) and tcol.update({v.upper():len(r.find(A+'t').text or '')*(sz(r) or 16)/16})
    json.dump(dict(名=name,页数=n,正文页=body+1,零件=info,签位=rel.most_common(4),封面字=style,封面槽=slots[:4],封面标题框=[round(v,3) for v in (min(q[1] for q in(big or [tl])),min(q[2] for q in(big or [tl])),max(q[1]+q[3] for q in(big or [tl])),max(q[2]+q[4] for q in(big or [tl])))],颜色=cols.most_common(24),字色=tcol.most_common(10)),open(OUTD+name+'.json','w',encoding='utf-8'),ensure_ascii=False,indent=1)
    print(name,'正文页',body+1,len(got),collections.Counter(g[0].rstrip('0123456789') for g in got),rel.most_common(3),__import__('os').path.getsize(f)//1024,'KB')
def slim(pr,c,s):   # 只留封面和零件两页，其余页、版式、母版都去掉
    ids=pr.slides._sldIdLst; S=list(pr.slides); order=[None,None]
    for e,q in zip(list(ids),S):
        if q is c or q.part is c.part: order[0]=e
        elif q.part is s.part: order[1]=e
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
    k=pr.core_properties; k.author=k.last_modified_by=k.title=k.comments=k.keywords=k.subject=k.category=''
if __name__=='__main__': cut(sys.argv[1],sys.argv[2])
