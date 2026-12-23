"""皮文件最后一步：去掉看不见的来源信息（图片描述、作者、插件编号、照片里的拍摄信息、外部链接）"""
import sys,re,zipfile,os
DROP=('ppt/commentAuthors.xml','docProps/custom.xml','docProps/thumbnail.jpeg')
def jpg(b):   # 去掉 EXIF、XMP、Photoshop 段，图像数据不动
    if b[:2]!=b'\xff\xd8': return b
    o=b[:2]; i=2
    while i+4<=len(b) and b[i]==0xff and b[i+1]!=0xda:
        L=int.from_bytes(b[i+2:i+4],'big')
        if b[i+1] not in(0xe1,0xed,0xfe): o+=b[i:i+2+L]
        i+=2+L
    return o+b[i:]
def wash(f):
    z=zipfile.ZipFile(f); D=[(i.filename,z.read(i)) for i in z.infolist() if i.filename not in DROP]; z.close()
    with zipfile.ZipFile(f+'.tmp','w',zipfile.ZIP_DEFLATED) as o:
        for n,b in D:
            if n=='[Content_Types].xml':
                for d in DROP: b=re.sub(rb'<Override [^>]*PartName="/'+re.escape(d.encode())+rb'"[^>]*/>',b'',b)
            elif n in('_rels/.rels','ppt/_rels/presentation.xml.rels'): b=re.sub(rb'<Relationship [^>]*Target="[^"]*(?:commentAuthors\.xml|custom\.xml|thumbnail\.jpeg)"[^>]*/>',b'',b)
            elif n=='docProps/app.xml': b=re.sub(rb'<(Company|Manager)>[^<]*</\1>',rb'<\1></\1>',b); b=re.sub(rb'<(TitlesOfParts|HeadingPairs)>.*?</\1>',b'',b,flags=re.S)
            elif n=='docProps/core.xml': b=re.sub(rb'<(dc:creator|cp:lastModifiedBy|dc:title|dc:subject|cp:keywords|dc:description|cp:category)>[^<]*</\1>',rb'<\1></\1>',b)
            elif '/tags/' in n: b=re.sub(rb'(<p:tag name="[^"]*" val=")[^"]*"',rb'\1"',b)
            elif 'theme/theme' in n and n.endswith('.xml'): b=re.sub(rb'(<a:theme [^>]*?name=")[^"]*(")',rb'\1theme\2',b,count=1)
            elif n.lower().endswith(('.jpg','.jpeg')): b=jpg(b)
            if n.startswith('ppt/') and n.endswith('.xml') and '/tags/' not in n: b=re.sub(rb'(<p:cNvPr [^>]*?)\s(?:descr)="[^"]*"',rb'\1',b); b=re.sub(rb'(<p:cNvPr [^>]*?)\s(?:title)="[^"]*"',rb'\1',b)
            o.writestr(n,b)
    os.replace(f+'.tmp',f); return f
def left(f):
    z=zipfile.ZipFile(f); r=[]
    for n in z.namelist():
        b=z.read(n)
        if n.endswith(('.xml','.rels')):
            t=b.decode('utf8','ignore'); q=re.findall(r'51ppt|1ppt|islide|禁止|倒卖|出品|大学|学院|有限公司|化工|descr="[^"]+"',t); u=[x for x in re.findall(r'Target="(https?://[^"]+)"',t)]; q+=u
            if q: r.append((n,sorted(set(q))[:4]))
        elif n.lower().endswith(('.jpg','.jpeg')) and (b'Exif\0' in b[:4000] or b'ns.adobe.com' in b[:9000]): r.append((n,'EXIF'))
    return r
if __name__=='__main__':
    for f in sys.argv[1:]: wash(f); print(os.path.basename(f),round(os.path.getsize(f)/1e6,1),'MB 还剩',left(f))
