import json,os
HERE=os.path.dirname(os.path.abspath(__file__)); TOOL=os.path.dirname(HERE)
P=dict(宣纸红='斜分 对峙 环心 半环 扇面',墨绿金='领奖台 山脊 斜分 圆链 波路',鎏金红='铺底 阶梯 环心 斜柱 扇面',国潮红='居中 对峙 铺底 斜柱 圆链',清新绿='铺底 山脊 居中 半环 波路',深空蓝='领奖台 阶梯 斜分 环心 斜柱',夜绿='居中 阶梯 环心 斜柱 波路')
V=json.load(open(HERE+'/veto.json',encoding='utf-8')); EX={'深空蓝':{'领奖台':1.0,'斜分':.95,'环心':.75,'斜柱':.6}}
for v in V.values():
    v['偏好']={k:round(.6-.03*i,2) for i,k in enumerate(P[v['名']].split())}; v['偏好'].update(EX.get(v['名'],{})); f=f"{TOOL}/皮/自动/{v['名']}.json"
    if not os.path.isfile(f): continue
    J=json.load(open(f,encoding='utf-8')); J['偏好']=v['偏好']; json.dump(J,open(f,'w',encoding='utf-8'),ensure_ascii=False,indent=1)
json.dump(V,open(HERE+'/veto.json','w',encoding='utf-8'),ensure_ascii=False,indent=1)
