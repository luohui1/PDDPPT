"""privacy.vendor_lexicon: the single template-vendor list (cloud audit 2026-12-18) and its line-level edits."""
from __future__ import annotations

import pytest

from openppt.privacy.vendor_lexicon import (
    FICTION_BY_KIND,
    FICTIONAL_VALUE_RE,
    SIGNATURE_LINE_RE,
    VENDOR_ANYWHERE_RE,
    VENDOR_NAME_ONLY_RE,
    clean_vendor_meta,
    find_vendor_hits,
    is_signature_line,
    rewrite_vendor_text,
    strip_vendor_tokens,
    vendor_text_edits,
)

SIGNATURE_LINES = [
    "慧灵办公学术答辩PPT制作",
    "半刻不晚团队PPT比赛设计案例",
    "制作PPT就找正合韦意",
    "亮亮图文旗舰店https://liangliangtuwen.tmall.com",
    "亮亮图文旗舰店  亮亮图文旗舰店",
    "©方能演亦",
    "WRYD TEAM PPT to DESIGN",
    "公众号：康帅PPT",
    "设计师康帅作品禁止倒卖",
    "更多作品请在夕小觉搜索夕小觉",
    "谢谢您购买夕小觉工作室的作品",
    "大橘PPT",
    "斯琪的兔窝",
    "professional ppt design",
]

# (template line, expected line after the field-level scrub)
REWRITES = [
    ("负责人：半刻不晚", "负责人：张三"),
    ("申报人：慧灵", "申报人：张三"),
    ("负 责 人 ：科技学院  半刻不晚", "负 责 人 ：科技学院  张三"),
    ("汇报人：XXX     工作部门：猪七爷", "汇报人：XXX     工作部门：示例团队"),
    ("答辩学生：亮亮图文", "答辩学生：张三"),
    ("指导老师：不晚PPT", "指导老师：张三"),
    ("：慧灵PPT演示", "：张三"),
    ("：八二PPT", "：张三"),
    ("汇  报  人：1982", "汇  报  人：张三"),
    ("依托单位：1982", "依托单位：示例大学"),
    ("申报人：素材设计", "申报人：张三"),
    ("汇报人：PPT", "汇报人：张三"),
    ("负责人：十一", "负责人：张三"),
    ("参加大学：半刻不晚", "参加大学：示例大学"),
    ("发明人：寻创设计（负责人）", "发明人：张三（负责人）"),
    ("负责人：半刻不晚  公众号：半刻不晚PPT", "负责人：张三"),
    ("XXXXX慧灵大学", "XXXXX示例大学"),
    ("所属高校：半刻不晚", "所属高校：示例大学"),
    ("项目负责人 |   半刻不晚", "项目负责人 |   张三"),
    ("创始人半刻不晚带队实地走访下沉乡村基层", "创始人张三带队实地走访下沉乡村基层"),
    ("汇报人：寻学长", "汇报人：张三"),
    ("康小帅", "张三"),
    ("半刻不晚大学", "示例大学"),
    ("在半刻不晚设计有限公司实习", "在示例设计有限公司实习"),
    ("八二PPT科技大学XXX学院   教授", "示例科技大学XXX学院   教授"),
    ("PPT科技大学", "示例科技大学"),
    ("半刻不晚项目大赛", "示例项目大赛"),
    ("半刻不晚设计", "示例设计"),
    ("演亦文化", "示例文化"),
    ("慧灵", "张三"),
    ("半刻不晚", "张三"),
    ("不晚", "张三"),
    ("半刻不晚 博士生", "张三 博士生"),
    ("半刻不晚（18级）", "张三（18级）"),
    ("睿创设计/设计专业", "张三/设计专业"),
    ("请输入相关内容，制作PPT就找正合韦意", "请输入相关内容"),
    ("此条内容已作脱敏处理，仅作排版展示，制作PPT就找正合韦意", "此条内容已作脱敏处理，仅作排版展示"),
    (
        "更多使用说明和作品请详阅模版最末的使用手册亮亮图文旗舰店https://liangliangtuwen.tmall.com",
        "更多使用说明和作品请详阅模版最末的使用手册",
    ),
    (
        "您的内容打在这里，或者通过复制您的文本后，在此框中选择粘贴，并选择猪七爷旗舰店猪七爷留",
        "您的内容打在这里，或者通过复制您的文本后，在此框中选择粘贴，并选择留",
    ),
]

# Real body text and look-alikes that must never be touched (D052 p13, D057 p8, D074 p12, S177 p16, ...).
NEGATIVES = [
    "智慧灵活", "智慧灵动的设计", "聪慧灵巧", "公众号推广", "微信公众号运营", "建立微信公众号，每周三更",
    "设计师", "3D设计师", "首席设计师", "设计师阿芸", "清源守望创新工作室", "省级技能大师工作室", "微信小程序",
    "旗舰产品", "天猫和京东旗舰店销售额力争上升到30%", "访问 https://www.tmall.com 了解更多", "为时不晚",
    "现在开始也不晚", "负责人：张三，不晚于6月提交", "康师傅", "阳光健康帅气", "探寻创新路径", "追寻创意灵感",
    "热爱设计", "素材设计", "负责人：素材设计组组长", "1982年", "依托单位：1982年成立的研究所", "汇报时间：1982年5月",
    "稻壳", "稻谷壳综合利用", "熊猫老师", "大熊猫保护基地", "米菲兔", "八二年", "大宇集团", "幻云", "产品设计",
    "外观设计专利", "版权保护", "授权专利", "软件著作权", "凌晨两点", "李睿创", "睿创微纳", "物联网", "作品展示",
    "互联网+", "合作品牌", "出品周期", "原创性开发", "谢谢您购买我们的产品", "出自【诗经·小雅】", "更多作品请在官网查看",
    "严禁倒卖文物", "侵权必究", "演示文稿", "PPT制作技巧", "毕业答辩PPT模板", "走进PPT世界", "我爱PPT", "第一章",
    "第一，提升效率", "十一月", "负责人：十一月到岗", "国庆十一黄金周", "刘十三", "赵寅教授", "朝夕觉察", "大橘猫",
    "笑熬浆糊的日子", "小云朵素材", "锐旗科技有限公司", "365天VIP服务", "才高八斗", "贾宝玉", "悬崖峭壁", "宝玉石鉴定",
    "不走旁门左道，坚持正道", "全景网络监测", "拍摄图网格划分", "打包图纸", "高像素拍摄", "定稿设计", "Docker容器",
    "VCG控制器", "iSlider轮播", "Upper limit", "helicopter", "汇报人：张三", "负责人：XXX", "指导老师：李教授",
    "此条内容已作脱敏处理，仅作排版展示", "汇报人：XXX PPT", "小帅哥", "寻学长的建议很重要", "候选人：张三 1982", "申报人：李四 素材设计",
    # review R2: real names, credits and footers users write themselves
    "汇报人：陈慧灵", "汇报人：李慧灵", "项目负责人 | 李慧灵", "主讲人：王康帅", "图片来源：视觉中国", "国潮设计：融合视觉中国元素",
    "课件下载：www.math.pku.edu.cn", "资料下载：www.nsfc.gov.cn/publish", "应聘岗位：素材设计", "XX研究院 版权所有，盗版必究",
    "版权所有，盗版必究", "竞品分析：稿定设计、Canva、创客贴",
]


@pytest.mark.parametrize("line", SIGNATURE_LINES)
def test_signature_lines_are_cleared_whole(line: str) -> None:
    assert is_signature_line(line), line
    assert rewrite_vendor_text(line) == ""
    edits = vendor_text_edits(line)
    assert [e.kind for e in edits] == ["signature"]


@pytest.mark.parametrize(("line", "expected"), REWRITES)
def test_field_level_rewrites(line: str, expected: str) -> None:
    assert find_vendor_hits(line), line
    assert not is_signature_line(line), line
    out = rewrite_vendor_text(line)
    assert out == expected
    assert find_vendor_hits(out) == []


@pytest.mark.parametrize("text", NEGATIVES)
def test_negatives_never_match(text: str) -> None:
    assert find_vendor_hits(text) == []
    assert not is_signature_line(text)
    assert rewrite_vendor_text(text) == text
    assert vendor_text_edits(text) == []


def test_layout_context_strips_instead_of_inventing_names() -> None:
    assert rewrite_vendor_text("半刻不晚", context="layout") == ""
    assert rewrite_vendor_text("负责人：半刻不晚", context="layout") == "负责人：张三"


@pytest.mark.parametrize(
    "name",
    [
        "公众号：康帅PPT16", "康帅原创PPT设计-倒卖必究18-23", "旁门左道出品", "PA-光效滑动-旁门左道PPT", "米菲PPT38",
        "幻云PPT-演示军团34", "www.pptcool.com5", "出自【趣你的PPT】(微信:qunideppt)：最优质的PPT资源库", "îşḻiḍe-文本框",
        "ïšḻïďê-Freeform: Shape", "iSlide", "柒惟PPT设计团队—柒惟1", "ppter.com", "koppt.cn", "爱设计-12", "小云素材_5",
        "@PPT世界丨叶宏泽&安逸-3", "稻壳儿搜索【幻雨工作室】_17", "学论网-专注原创-www.xuelun.me",
        "powerpoint template design by DAJU_PPT正版来源小红书大橘PPT微信DAJU_PPT请勿抄袭搬运！盗版必究！",
        "http://photo-static-api.fotomore.com/creative/vcg/400/new/VCG2153540ba9e.jpg?uid=386",
        "templates\\picture_hover\\&pky190_sjzg_VCG2153540ba9e&2&src_toppic_inpsrchzd1&", "透明素材内的花瓣采集图片-无视雀念念",
        "照片占位｜团队成员头像｜原页：半刻不晚｜请换成用户自己的照片或开源图片", "8_51PPT模板网 www.51pptmoban.com", "OfficePLUS",
        "http://www.51pptmoban.com/", "http://www.shangwuppt.com/", "E:\\lizzy\\PPT-by lizzy\\自制PNG\\iphone5-b.png",
        "C:\\Users\\李小晓\\Desktop\\a.png", "视觉中国-VCG41N1234567", "稿定设计出品-背景图", "原创作品，盗版必究",
    ],
)
def test_name_mode_catches_shape_names_alt_text_and_links(name: str) -> None:
    assert find_vendor_hits(name, where="name"), name


@pytest.mark.parametrize(
    "name",
    ["Rectangle 5", "图片 3", "文本框 17", "Freeform 3", "PA-文本框 14", "MH_Entry_1", "KSO_GT1.1", "FocoSlide", "Picture 6",
     "is lide", "公域：淘宝店铺、抖音大V", "Office Theme", "标题幻灯片", "http://www.pptv.com", "https://example.com"],
)
def test_name_mode_negatives(name: str) -> None:
    assert find_vendor_hits(name, where="name") == []


def test_clean_vendor_meta_keeps_clean_segments() -> None:
    assert (
        clean_vendor_meta("照片占位｜团队成员头像｜原页：半刻不晚｜请换成用户自己的照片或开源图片")
        == "照片占位｜团队成员头像｜请换成用户自己的照片或开源图片"
    )
    assert clean_vendor_meta("双龙戏珠 双面绣大摆件 芝然斋出品") == "双龙戏珠 双面绣大摆件"
    assert clean_vendor_meta("8_51PPT模板网 www.51pptmoban.com") == ""
    assert clean_vendor_meta("公众号：康帅PPT16") == ""
    assert clean_vendor_meta("Office Theme") == "Office Theme"


def test_strip_vendor_tokens_keeps_label() -> None:
    assert strip_vendor_tokens("负责人：半刻不晚") == "负责人："
    assert strip_vendor_tokens("可自由编辑亮亮图文旗舰店https://liangliangtuwen.tmall.com") == "可自由编辑"


def test_regexes_are_the_public_interface() -> None:
    assert VENDOR_ANYWHERE_RE.search("半刻不晚") and not VENDOR_ANYWHERE_RE.search("公众号")
    assert VENDOR_NAME_ONLY_RE.search("公众号：康帅PPT")
    assert SIGNATURE_LINE_RE.search("制作PPT就找正合韦意")


def test_body_text_hits_include_label_values_and_strict_ads() -> None:
    assert find_vendor_hits("汇报人：1982") == ["1982"]
    assert "制作PPT就找" in find_vendor_hits("请输入内容，制作PPT就找XX")
    # name-only marks are not body-text hits
    assert find_vendor_hits("公众号：康帅PPT") == ["康帅"]
    assert find_vendor_hits("关注我们的公众号") == []


@pytest.mark.parametrize("text", [
    *FICTION_BY_KIND.values(), "主讲人：张三", "公司名称：示例团队", "在示例设计有限公司实习", "示例科技大学", "汇报人：示例姓名",
    "示范单位", "成员：李四、王五",
])
def test_fictional_stand_ins_are_recognised(text: str) -> None:
    assert FICTIONAL_VALUE_RE.search(text)


@pytest.mark.parametrize("text", ["正文示例文字", "以下为示例：数据来源", "代码示例与说明", "示范学院建设成果"])
def test_ordinary_words_are_not_fictional_stand_ins(text: str) -> None:
    assert FICTIONAL_VALUE_RE.search(text) is None
