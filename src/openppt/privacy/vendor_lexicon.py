"""Single source of truth for template vendor / author / studio marks (cloud-vault audit, 2026-12-18).

Every module that needs to recognise template-shop branding imports from here instead of keeping its own list.
Interface (stable; implementers code against it):

- ``VENDOR_ANYWHERE_RE``: tokens that are vendor marks wherever they appear (slide text, tables, shape names...).
- ``VENDOR_NAME_ONLY_RE``: tokens that are vendor marks only in shape names / alt text / signature lines
  (too generic to strip from body text).
- ``SIGNATURE_LINE_RE``: phrases that only advertise a vendor (``制作PPT就找X``, ``design by X``...).
- ``find_vendor_hits(text, *, where="text") -> list[str]``: matched vendor tokens (``where`` in
  {"text", "name"}; "name" also applies the name-only list and the signature phrases).
- ``is_signature_line(text) -> bool``: the whole line only advertises a vendor (clear it, do not rewrite it).
- ``strip_vendor_tokens(text) -> str``: text with vendor tokens (and attached shop / URL decorations) removed.

Field-level helpers used by the assemble-time scrub (``privacy.sanitizer``):

- ``vendor_text_edits(text, *, context="slide") -> list[VendorEdit]``: span edits that clean one text line:
  signature lines are cleared, ``负责人：半刻不晚`` keeps the label and gets a fictional value (张三 / 示例大学 /
  示例团队), ``半刻不晚大学`` becomes ``示例大学``, vendor tokens inside other text are stripped.
- ``rewrite_vendor_text(text, *, context="slide") -> str``: the same edits applied.
- ``clean_vendor_meta(value) -> str``: shape name / alt text / theme name with vendor segments dropped.
- ``FICTION_BY_KIND`` / ``FICTIONAL_VALUE_RE``: the fictional stand-ins the scrub writes (and older ones); left in a
  finished deck they are unfilled fields (the rewriter audit reports them as ``must_fill_unfilled``).

Built from the cloud audit of all 1005 vault files (cool 170 + sci 201 + capsule 634; scratchpad
cloud_scan/text/vendors_text.json) plus the local 86-template audit. Negatives that must never match (智慧灵活,
公众号推广, 设计师, 工作室, 微信小程序, 旗舰产品, 为时不晚, 健康帅气, 探寻创新, 1982年 ...) are pinned in
tests/test_vendor_lexicon.py.
"""

from __future__ import annotations

import re
from typing import NamedTuple

# --- vendor tokens that are marks wherever they appear --------------------------------------------------------------
_ANYWHERE = [
    # studios whose names were typed into templates as sample names / signatures
    r"半刻不晚", r"(?<!半刻)不晚(?:PPT|TT|(?=工作室|设计))",
    # 慧灵 / 康帅 are also parts of real names (陈慧灵, 王康帅): glued after another Chinese character they are a name,
    # unless the vendor's own brand follows (使用慧灵办公模板, 康帅PPT) or it is the signature 设计师康帅作品.
    r"(?:(?<![\u4e00-\u9fff])|(?<=设计师))慧灵(?![活动巧敏秀气性感魂])", r"慧灵(?=\s*(?:办公|PPT|演示))",
    r"(?:(?<![\u4e00-\u9fff])|(?<=设计师))康帅(?![傅气哥])", r"康帅(?=\s*(?:PPT|Slide|原创|作品))", r"康小帅",
    r"正合韦意", r"亮亮图文", r"liangliangtuwen",
    r"方能演亦", r"演亦(?=文化)",
    r"寻创(?![新意作造业建])", r"professional\s+ppt\s+design",
    r"柒惟", r"猪七爷", r"小南杂货铺", r"八二\s*PPT", r"博士学长的百宝箱",
    r"夕小觉", r"【夕觉】", r"chn\.666\.com/works", r"笑熬浆糊\s*PPT", r"赵寅\s*PPT", r"郑少\s*PPT", r"周小周\s*PPT",
    r"唯芯设计", r"阿简学习日记", r"斯琪的兔窝", r"P界达人", r"会做PPT的\s*刘十三", r"小陶\s*设计",
    r"十一的\s*PPT", r"(?<![A-Za-z])WRYD(?![A-Za-z])", r"小云素材", r"锐旗设计", r"9ppt\.taobao",
    r"陈西设计之家", r"幻雨工作室", r"小蜜锋", r"常小二", r"旁门左道\s*(?:PPT|出品|chupin)",
    r"睿创\s*PPT", r"八斗\s*(?:[|｜]\s*)?(?:PPT|定制|模板)", r"设计宝玉", r"baoyu3461", r"峭壁\.pptx", r"玄雨泽",
    r"(?<![A-Za-z])PPT(?=(?:科技|专业|有限)?(?:大学|学院|有限公司))", r"Hason\s*PPT", r"haibao\s*ppt", r"美秀图腾", r"像素[答笞]辩", r"PPT竞技场",
    # PPT shops / template download sites
    r"大橘\s*PPT", r"DAJU_?PPT", r"大宇\s*PPT", r"DAYU_?PPT", r"米菲\s*PPT", r"幻云\s*PPT", r"演示军团",
    r"趣你的?\s*PPT", r"qunideppt", r"叶宏泽", r"(?<![a-z0-9.])pptx\.cn", r"PPT世界\s*[丨|\-]", r"学论网", r"xuelun\.me",
    r"演界网", r"(?<![a-z0-9])yanj\.cn", r"锦十七",
    r"第一\s*PPT", r"(?<![0-9a-z])(?:1|2|33)ppt\.com", r"(?<!\d)51\s*PPT模板", r"51pptmoban", r"51miz", r"觅知网",
    r"不倒翁ID", r"熊猫办公", r"熊猫设计出品", r"tukuppt", r"千库网", r"千图网", r"包图网", r"ibaotu", r"(?<!拍)摄图网",
    r"699pic", r"昵[图享]网", r"nipic\.com", r"六图网", r"图行天下", r"photophoto\.cn", r"全景网(?!络)", r"quanjing\.com",
    r"素材公社", r"tooopen", r"freepik", r"众图网", r"美工云", r"meigongyun", r"sucai63", r"mockupcloud", r"graphicsfuel",
    r"yybs100", r"ieart\.cc", r"gaoding", r"优品\s*PPT", r"sheji99",
    r"稻壳儿", r"稻壳设计师", r"(?<![a-z])docer", r"wpscdn",
    r"(?<![a-z])islide(?![a-z])", r"pptcool", r"koppt", r"(?<![a-z])ppter(?![a-z])", r"OfficePLUS",
    r"shangwuppt", r"pptfans", r"rapidbbs", r"(?<![0-9A-Za-z])365VIP(?![A-Za-z])", r"iTianKong", r"chenying0907",
    r"598969553",
    # stock-photo fingerprints (shape names / alt text / URLs)
    r"fotomore", r"(?<![A-Za-z])VCG\d[0-9A-Za-z]{6,}", r"_sjzg_", r"&pky\d+",
]

# Vendor names the templates also used as sample PERSON names (半刻不晚 博士生, 慧灵 in a member table): a standalone one
# on a slide becomes 张三; any other vendor standing alone is a signature and is cleared.
_PERSONA_RE = re.compile(r"半刻不晚|不晚|慧灵|康帅|康小帅|寻学长|云学长|亮亮图文|猪七爷|寻创|睿创|八二|方能演亦|演亦|十一|1982|素材设计|峭壁|宝玉|PPT$",
                         re.IGNORECASE)

# --- marks only in shape names / alt text / theme names / hyperlinks (too generic for body text) --------------------
_NAME_ONLY = [
    r"公众号", r"(?<![热喜])爱设计", r"旁门左道", r"启智设计", r"PPT世界", r"站酷", r"zcool", r"花瓣采集", r"huaban",
    r"优文库", r"1848\.cn", r"视频素材网", r"芝然斋", r"lizzy", r"无视雀念念", r"Lxingye", r"Gouppppp", r"淡墨痕",
    r"(?:图片素材|设计素材|摄影作品|源文件下载)\s", r"_熊猫办公", r"51miz-[PE]\d+",
    r"睿创设计", r"正版来源", r"旗舰店", r"淘宝(?:网|店)(?!铺)", r"小红书", r"veer-\d+", r"picture_hover",
    r"docerresourceshop", r"微信\s*[:：]", r"原页：", r"帅\s+康",
    # real names users write in body text too: a photo credit (图片来源：视觉中国), a competitor (竞品：稿定设计)
    r"视觉[中申]\s*[国囤]", r"稿定(?:设计|科技)",
    # author machines / chat-app file names left in alt text and link targets
    r"^\s*[A-Za-z]:[\\/]", r"file:///", r"/private/var/folders/", r"[\\/]Users[\\/][^\\/]+[\\/]", r"Tencent Files",
    r"kaimatting", r"webwxgetmsgimg", r"微信图片_", r"微信截图_", r"QQ图片\d",
    r"小红书号\s*[:：]?\s*\d{6,}", r"抖音号\s*[:：]?\s*\d{6,}", r"wxid_\w+", r"(?<![\w.])QQ\s*[:：]?\s*\d{6,}",
    # template-site hyperlinks (http://www.51pptmoban.com/, http://www.1ppt.com/...)
    r"https?://(?:www\.)?(?:[a-z0-9-]*ppt(?!v\.)[a-z0-9-]*|51pptmoban|rapidbbs|51miz|yanj|xuelun)\.(?:com|cn|net|cc|me)\b",
    # iSlide obfuscated shape names (îşḻiḍe-Freeform ...)
    r"(?<![a-z])[iíìïîı][sşṣṧšŝ$ṥ][lḻļḷĺľ1ŀḽ][iíìïîı][dḍḓďḋḑḏ][eéèêëḙḛ](?![a-z])",
]

# --- phrases that only exist to advertise a vendor (the clause they start is an ad) ---------------------------------
# Unambiguous anywhere (also reported by find_vendor_hits on body text).
_SIGNATURE_STRICT = [
    r"制作\s*PPT\s*就找", r"PPT\s*比赛设计案例", r"(?:倒卖|盗卖|盗图)必究",
    r"(?:作品|设计|模板|PPT)[^，。,]{0,6}(?:禁止|严禁)\s*(?:倒卖|盗卖|转卖)", r"请勿抄袭搬运", r"未授权任何店铺",
    r"出自【[^】]{0,12}PPT[^】]{0,6}】", r"出自【[^】]{1,20}】\s*[(（]\s*微信", r"稻壳儿搜索",
    r"powerpoint\s+template\s+design\s+by",
    # a school / government / organisation site is a real course page (课件下载：www.math.pku.edu.cn), not a shop
    r"(?:模板|素材|背景图片|图表|教程|课件|教案|试卷|手抄报|个人简历|字体|资料)下载\s*[:：]\s*(?:https?://)?www\."
    r"(?![\w.-]*\.(?:edu|gov|org|ac)(?![\w-]))",
    r"(?:行业|节日|优秀)\s*PPT\s*(?:模板|下载)?\s*[:：]\s*www\.", r"PPT\s*模板下载\s*[:：]",
    r"下载更多免费模板", r"更多模板烦请登录", r"每个页面都是作者精心制作",
]
# Ads in template text, but phrases a user could legitimately write (谢谢您购买我们的产品, 出自【诗经】): they only
# count next to a vendor, a strict phrase or an ad word.
_SIGNATURE_LOOSE = [
    r"出自\s*【[^】]{1,20}】", r"更多(?:优秀)?作品请在", r"谢谢您购买", r"感谢您下载", r"微信搜索即可",
    r"PPT\s*(?:企业)?(?:定制|设计)\s*服务", r"PPT\s*定制[、，,]\s*模[版板]销售", r"定制\s*PPT\s*设计",
    r"最专的\s*PPT", r"最精的\s*PPT", r"PPT首席设计师",
    r"(?<![\w.])(?!www\.|detail\.|item\.|s\.|world\.|miao\.)[A-Za-z0-9-]+\.(?:tmall|taobao)\.com",
    r"旗舰店\s*(?:https?://|www\.)", r"淘宝(?:网|店)\s*\S{2,16}?出品",
    r"design\s+by\s+[A-Za-z0-9_]+", r"设计师\S{1,8}作品", r"(?:禁止|严禁|请勿)\s*(?:倒卖|盗卖|转卖|商用)", r"本素材由", r"版权声明",
    r"COPYRIGHT\s+NOTICE", r"正版来源", r"盗版必究",  # 版权所有，盗版必究 is an ordinary copyright footer
]
_SIGNATURE = _SIGNATURE_STRICT + _SIGNATURE_LOOSE

# --- vendor names that templates typed as a sample value: a mark only after a label / as the whole line -------------
# token -> where it counts: "whole" (the whole line only), "line" (whole line or after a colon), "label" (after a
# colon only), "known" (after a known person/school/unit label only; 1982 / 十一 / PPT are normal words elsewhere),
# "known_or_bare" (after a known label, or after a colon that starts the line: the label sits in another run).
_VALUE_ONLY = {
    "不晚": "line",
    "睿创设计": "line",
    "寻学长": "line",  # persona of 寻创 (cloud audit person_samples)
    "云学长": "line",
    "素材设计": "known_or_bare",  # 申报人：素材设计 / a bare ：素材设计, never 应聘岗位：素材设计
    "1982": "known",
    "十一": "known",
    "PPT": "known",
    "峭壁": "whole",
    "宝玉": "whole",
}


def _alt(patterns: list[str]) -> str:
    return "|".join(f"(?:{p})" for p in patterns)


VENDOR_ANYWHERE_RE = re.compile(_alt(_ANYWHERE), re.IGNORECASE)
VENDOR_NAME_ONLY_RE = re.compile(_alt(_NAME_ONLY), re.IGNORECASE)
SIGNATURE_LINE_RE = re.compile(_alt(_SIGNATURE), re.IGNORECASE)
_SIGNATURE_STRICT_RE = re.compile(_alt(_SIGNATURE_STRICT), re.IGNORECASE)
# Everything that marks a vendor in a shape name / alt text / theme name / hyperlink.
VENDOR_META_RE = re.compile(_alt(_ANYWHERE + _NAME_ONLY + _SIGNATURE), re.IGNORECASE)

# --- labels whose value a template filled with a vendor name ----------------------------------------------------------
_PERSON_LABELS = [
    "项目负责人", "负责人", "汇报人", "主讲人", "答辩人", "答辩学生", "答辩者", "学生", "指导老师", "指导教师", "导师",
    "申报人", "申请人", "候选人", "姓名", "第一作者", "作者", "发明人", "设计人", "演讲人", "演讲者", "讲师", "主持人",
    "团队成员", "成员", "队长", "组长", "联系人", "制作人", "报告人", "汇报者", "讲解人", "参赛人", "参赛者",
    "创始人", "法定代表人", "法人",
]
_SCHOOL_LABELS = ["依托单位", "所在学校", "毕业院校", "培养单位", "就读学校", "所属高校", "所属院校", "高校", "学校", "院校",
                  "学院", "大学"]
_ORG_LABELS = [
    "工作单位", "所在单位", "申报单位", "单位", "工作部门", "部门", "项目组别", "组别", "团队名称", "团队",
    "公司名称", "公司", "机构", "企业", "数据来源", "资料来源", "图片来源", "来源", "主办方", "承办方", "主办", "承办",
]
_LABEL_KIND = {**{k: "person" for k in _PERSON_LABELS}, **{k: "school" for k in _SCHOOL_LABELS},
               **{k: "org" for k in _ORG_LABELS}}
FICTION_BY_KIND = {"person": "张三", "school": "示例大学", "org": "示例团队"}
# Every agreed fictional stand-in: the values above, the scrub's 示例 + institution / studio suffix (示例设计, 示例文化,
# 示例科技大学) and the older de-identification names (李四 / 王五 / 示例姓名 / 示范单位). Template text holding one is a
# field still to be filled; 示例 before an ordinary word (正文示例文字) is not a stand-in.
FICTIONAL_VALUE_RE = re.compile(
    "|".join([*(re.escape(v) for v in sorted(set(FICTION_BY_KIND.values()), key=len, reverse=True)),
              r"李四", r"王五",
              r"示例(?=\s*(?:设计有限公司|有限公司|公司|大学|学院|科技|专业|文化|集团|研究院|研究所|实验室|中心|学校|设计"
              r"|工作室|团队|单位|高校|姓名))",
              r"示范(?:单位|高校)"])
)


def _spaced(word: str) -> str:
    return r"\s*".join(re.escape(ch) for ch in word)


_LABEL_ALT = "(?P<label>" + "|".join(_spaced(k) for k in sorted(_LABEL_KIND, key=len, reverse=True)) + ")"
_LABEL_TAIL_RE = re.compile(_LABEL_ALT + r"\s*[:：]\s*$")
# ``项目负责人 |   半刻不晚``: a bar only separates a value from a known label.
_LABEL_BAR_TAIL_RE = re.compile(_LABEL_ALT + r"\s*[|｜]\s*$")
# A person role right before a glued vendor makes it a person (创始人半刻不晚带队…).
_PERSON_BEFORE_RE = re.compile(r"(?:创始人|负责人|主理人|老师|教授|博士|同学|学长|学姐|队长|经理|总监|主任|CEO)\s*$")

# Decorations glued to a vendor token: brand variants (慧灵PPT演示, 慧灵办公, 康帅Slide) and ad trimmings
# (亮亮图文旗舰店https://..., ©方能演亦, 公众号：康帅PPT, 稻壳儿搜索【幻雨工作室】).
_BRAND_AFTER_RE = re.compile(r"\s*(?:PPT\s*演示|PPT|演示|办公|TT|Slide)", re.IGNORECASE)
_URL_CHARS = r"[A-Za-z0-9_\-./?=&%#:~+]"
_AD_AFTER_RE = re.compile(
    rf"\s*(?:旗舰店|出品|(?:https?://|www\.){_URL_CHARS}*|[A-Za-z0-9-]+\.(?:tmall|taobao)\.com{_URL_CHARS}*)", re.IGNORECASE
)
_AD_BEFORE_RE = re.compile(r"(?:©|@|公众号\s*[:：]?|微信\s*[:：]?|小红书|淘宝(?:网|店)?)\s*$", re.IGNORECASE)
# What follows a vendor used as an organisation: institutional suffixes keep the suffix (半刻不晚大学 -> 示例大学);
# studio suffixes belong to the brand when a person label asked for a name (发明人：寻创设计 -> 发明人：张三).
_INST_SUFFIX_RE = re.compile(r"\s*(?:设计有限公司|有限公司|公司|大学|学院|科技|专业|文化|集团|研究院|研究所|实验室|中心|学校)")
_GLUED_CJK_RE = re.compile(r"[\u4e00-\u9fff]")
_PERSON_TITLE_RE = re.compile(r"(?:博士|硕士|本科|教授|副教授|老师|同学|先生|女士|主任|院士|研究员|讲师|博导|硕导|等)")
_STUDIO_SUFFIX_RE = re.compile(r"\s*(?:PPT设计工作室|设计工作室|设计师|设计|工作室|团队)")
# Advertising words that make a short line containing a vendor a pure signature.
_AD_MARKER_RE = re.compile(
    r"PPT\s*(?:制作|设计|模板|比赛)?|设计案例|作品|原创|©|copyright|design|TEAM|模板|素材|出品|旗舰店|https?://\S*|www\.\S*",
    re.IGNORECASE,
)
_URL_RE = re.compile(
    rf"(?:https?://|www\.){_URL_CHARS}+|[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.(?:com|cn|cc|net|me)(?:/{_URL_CHARS}*)?", re.IGNORECASE
)
_CLAUSE_END_RE = re.compile(r"[，。,;；！!？?|｜\n]")
_SEP_CHARS = " \t　，,、；;：:|｜-—_·•/／"
_VALUE_LEAD = " \t\u3000：:|｜/／(（、，,"
_GLUE_RE = re.compile(r"^[\s\-—_·•|｜/／、]*$")


class VendorEdit(NamedTuple):
    """Replace ``text[start:end]`` with ``repl``; ``kind`` in signature|label|org|name|strip."""

    start: int
    end: int
    repl: str
    kind: str


def _norm_len(s: str) -> int:
    """Visible-character count ignoring whitespace, punctuation, digits and XXX filler."""
    return len(re.sub(r"[\s\W_\dXx]+", "", s or ""))


def _label_context(text: str, start: int) -> tuple[bool, str]:
    """(in a ``label：value`` context, label kind or "") for a span beginning at ``start``."""
    before = text[:start]
    c = max(before.rfind("："), before.rfind(":"))
    if c < 0:
        bar = max(before.rfind("|"), before.rfind("｜"))
        m = _LABEL_BAR_TAIL_RE.search(before[: bar + 1]) if bar >= 0 and not before[bar + 1:].strip() else None
        if m:
            return True, _LABEL_KIND.get(re.sub(r"\s+", "", m.group("label")), "")
        return False, ""
    between = before[c + 1:]
    if len(between) > 24 or _CLAUSE_END_RE.search(between):
        return False, ""
    if c > 0 and before[c - 1].isdigit() and between[:1].isdigit():
        return False, ""  # 12:30
    m = _LABEL_TAIL_RE.search(before[: c + 1])
    if m:
        return True, _LABEL_KIND.get(re.sub(r"\s+", "", m.group("label")), "")
    return True, ""


def _value_only_spans(text: str) -> list[tuple[int, int]]:
    out: list[tuple[int, int]] = []
    for tok, mode in _VALUE_ONLY.items():
        for m in re.finditer(re.escape(tok), text, re.IGNORECASE):
            s, e = m.start(), m.end()
            if s > 0 and text[s - 1] not in _VALUE_LEAD:
                continue  # part of a longer word (半刻不晚, 1982年)
            if not re.match(r"\s*(?:$|[/／|｜(（,，])", text[e:]):
                continue
            in_label, kind = _label_context(text, s)
            colon = max(text.rfind("：", 0, s), text.rfind(":", 0, s))
            if in_label and mode in ("label", "known", "known_or_bare"):
                # the token must be the whole value (申报人：PPT), not a word after it (汇报人：XXX PPT)
                in_label = not text[colon + 1:s].strip()
            whole = not text[:s].strip()
            if mode == "whole" and whole and not text[e:].strip():
                out.append((s, e))
            elif mode == "line" and (whole or in_label):
                out.append((s, e))
            elif mode == "label" and in_label:
                out.append((s, e))
            elif mode == "known" and in_label and kind:
                out.append((s, e))
            elif mode == "known_or_bare" and in_label and (kind or (colon >= 0 and not text[:colon].strip())):
                out.append((s, e))
    return out


def _signature_spans(text: str) -> list[tuple[int, int, bool]]:
    """Ad phrases extended to the end of their clause (``制作PPT就找正合韦意``); third item: strict phrase."""
    out = []
    for m in SIGNATURE_LINE_RE.finditer(text):
        end_m = _CLAUSE_END_RE.search(text, m.end())
        out.append((m.start(), end_m.start() if end_m else len(text), bool(_SIGNATURE_STRICT_RE.match(m.group(0)))))
    return out


def _vendor_spans(text: str) -> list[tuple[int, int, bool, bool]]:
    """(start, end, brandish, ad) for each vendor token with its glued decorations."""
    out = []
    for m in VENDOR_ANYWHERE_RE.finditer(text):
        s, e = m.start(), m.end()
        brandish = "ppt" in m.group(0).lower()
        ad = False
        while True:
            b = _BRAND_AFTER_RE.match(text, e)
            if b and b.end() > e:
                e, brandish = b.end(), True
                continue
            a = _AD_AFTER_RE.match(text, e)
            if a and a.end() > e:
                e, ad = a.end(), True
                continue
            break
        pre = _AD_BEFORE_RE.search(text[:s])
        if pre:
            s, ad = pre.start(), True
        out.append((s, e, brandish, ad))
    # URLs that point at a vendor (https://liangliangtuwen.tmall.com, www.1ppt.com/moban/) are one span.
    for m in _URL_RE.finditer(text):
        if VENDOR_META_RE.search(m.group(0)):
            out.append((m.start(), m.end(), False, True))
    return out


def _merge(spans: list[tuple[int, int, str]], text: str) -> list[tuple[int, int, str]]:
    """Merge overlapping spans and spans separated only by glue (``亮亮图文旗舰店  亮亮图文旗舰店``)."""
    rank = {"signature": 3, "ad": 2, "vendor": 1, "value": 0}
    out: list[list] = []
    adish = ("signature", "ad")
    for s, e, k in sorted(spans):
        gap = text[out[-1][1]:s] if out and s > out[-1][1] else ""
        if out and (
            s <= out[-1][1]
            or (gap == "" and (k in adish or out[-1][2] in adish))
            or (_GLUE_RE.match(gap) and k in adish and out[-1][2] in adish)
        ):
            out[-1][1] = max(out[-1][1], e)
            if rank[k] > rank[out[-1][2]]:
                out[-1][2] = k
        else:
            out.append([s, e, k])
    return [(s, e, k) for s, e, k in out]


def _tidy_strip(text: str, s: int, e: int) -> tuple[int, int]:
    """Widen a deletion so it does not leave dangling separators (``请输入内容，制作PPT就找X`` -> ``请输入内容``)."""
    n = len(text)
    left, right = text[:s], text[e:]
    if not right.strip():
        while s > 0 and text[s - 1] in _SEP_CHARS and text[s - 1] not in "：:":
            s -= 1
        return s, n
    if not left.strip():
        while e < n and text[e] in _SEP_CHARS:
            e += 1
        return 0, e
    if s > 0 and e < n and text[s - 1] in _SEP_CHARS and text[e] in _SEP_CHARS:
        e += 1
    return s, e


def vendor_text_edits(text: str | None, *, context: str = "slide") -> list[VendorEdit]:
    """Edits that remove vendor marks from one line of template text (``context`` "slide" | "layout").

    Order of decisions: a line that only advertises a vendor is cleared; a vendor typed as the value of a label keeps
    the label and gets a fictional value; a vendor before an institution suffix becomes 示例; a vendor that is the
    line's name (``半刻不晚 博士生``) becomes 张三 on slides; anything else is stripped.
    """
    if not text or not text.strip():
        return []
    raw: list[tuple[int, int, str]] = []
    flags: dict[tuple[int, int], tuple[bool, bool]] = {}
    for s, e, brandish, ad in _vendor_spans(text):
        raw.append((s, e, "ad" if ad else "vendor"))
        flags[(s, e)] = (brandish, ad)
    for s, e in _value_only_spans(text):
        raw.append((s, e, "value"))
    sigs = _signature_spans(text)
    any_strict = any(st for _a, _b, st in sigs)
    for s, e, strict in sigs:
        outside = text[:s] + " " + text[e:]
        # Loose phrases (谢谢您购买, 出自【…】, 版权声明) only count next to a vendor, a strict phrase or an ad word.
        if strict or raw or any_strict or _AD_MARKER_RE.search(outside):
            raw.append((s, e, "signature"))
    if not raw:
        return []
    spans = _merge(raw, text)
    brandish_any = any(b for (b, _a) in flags.values())

    # 1) whole-line signature
    any_label = any(_label_context(text, s)[0] for s, _e, k in spans if k in ("vendor", "value"))
    rest = text
    for s, e, _k in sorted(spans, reverse=True):
        rest = rest[:s] + " " + rest[e:]
    has_marker = bool(_AD_MARKER_RE.search(rest))
    residue = _norm_len(_AD_MARKER_RE.sub(" ", rest))
    kinds = {k for _s, _e, k in spans}
    strong = bool(kinds & {"signature", "ad"}) or has_marker
    persona_any = any(_PERSONA_RE.search(text[s:e]) for s, e, k in spans if k in ("vendor", "value"))
    if not any_label and (
        (strong and residue <= 5) or (brandish_any and residue <= 2) or (not persona_any and residue <= 2)
    ):
        return [VendorEdit(0, len(text), "", "signature")]

    edits: list[VendorEdit] = []
    for s, e, k in spans:
        if k in ("signature", "ad"):
            s2, e2 = _tidy_strip(text, s, e)
            edits.append(VendorEdit(s2, e2, "", "strip"))
            continue
        in_label, label_kind = _label_context(text, s)
        if _INST_SUFFIX_RE.match(text, e):
            edits.append(VendorEdit(s, e, "示例", "org"))
            continue
        studio = _STUDIO_SUFFIX_RE.match(text, e)
        if in_label:
            if studio and label_kind in ("org", "school", ""):
                edits.append(VendorEdit(s, e, "示例", "label"))
            else:
                e2 = studio.end() if studio else e
                edits.append(VendorEdit(s, e2, FICTION_BY_KIND.get(label_kind or "person"), "label"))
            continue
        if context == "slide" and _PERSON_BEFORE_RE.search(text[:s]) and _PERSONA_RE.search(text[s:e]) and not studio:
            edits.append(VendorEdit(s, e, "张三", "name"))
            continue
        if studio or (_GLUED_CJK_RE.match(text, e) and not _PERSON_TITLE_RE.match(text, e)):
            # 半刻不晚设计 / 半刻不晚项目大赛 / 慧灵学术答辩: the vendor names an organisation or event
            edits.append(VendorEdit(s, e, "示例", "org"))
            continue
        other = _norm_len(text[:s] + " " + text[e:])
        if (
            context == "slide"
            and other <= 12
            and _PERSONA_RE.search(text[s:e])
            and not _CLAUSE_END_RE.search(text.strip())
        ):
            edits.append(VendorEdit(s, e, "张三", "name"))
            continue
        s2, e2 = _tidy_strip(text, s, e)
        edits.append(VendorEdit(s2, e2, "", "strip"))
    # Widened strips may now touch; keep them disjoint and ordered.
    edits.sort(key=lambda x: x.start)
    disjoint: list[VendorEdit] = []
    for ed in edits:
        if disjoint and ed.start < disjoint[-1].end:
            prev = disjoint[-1]
            disjoint[-1] = VendorEdit(prev.start, max(prev.end, ed.end), prev.repl + ed.repl, prev.kind)
        else:
            disjoint.append(ed)
    return disjoint


def apply_edits(text: str, edits: list[VendorEdit]) -> str:
    out = text
    for ed in sorted(edits, key=lambda x: x.start, reverse=True):
        out = out[: ed.start] + ed.repl + out[ed.end:]
    return out


def rewrite_vendor_text(text: str | None, *, context: str = "slide") -> str:
    """``text`` with :func:`vendor_text_edits` applied."""
    if not text:
        return text or ""
    return apply_edits(text, vendor_text_edits(text, context=context))


def find_vendor_hits(text: str | None, *, where: str = "text") -> list[str]:
    """Vendor tokens found in ``text``.

    ``where="text"``: anywhere-vendor tokens, vendor names typed as a label value (``汇报人：1982``) and unambiguous
    ad phrases (``制作PPT就找``). ``where="name"`` (shape names, alt text, theme / layout names, hyperlinks) also uses
    the name-only list and every signature phrase.
    """
    if not text:
        return []
    hits = [m.group(0) for m in VENDOR_ANYWHERE_RE.finditer(text)]
    if where == "name":
        hits += [m.group(0) for m in VENDOR_NAME_ONLY_RE.finditer(text)]
        hits += [m.group(0) for m in SIGNATURE_LINE_RE.finditer(text)]
    else:
        hits += [text[s:e] for s, e in _value_only_spans(text)]
        hits += [m.group(0) for m in _SIGNATURE_STRICT_RE.finditer(text)]
    return hits


def is_signature_line(text: str | None) -> bool:
    """True when the whole line only advertises a template vendor (to be cleared and hidden, not rewritten).

    ``慧灵办公学术答辩PPT制作`` / ``半刻不晚团队PPT比赛设计案例`` / ``制作PPT就找正合韦意`` / ``亮亮图文旗舰店https://...``
    are signature lines; ``负责人：半刻不晚`` is a label with a vendor value (False); a vendor token inside a long
    sentence is stripped, not a signature (False).
    """
    edits = vendor_text_edits(text, context="layout")
    return len(edits) == 1 and edits[0].kind == "signature"


def strip_vendor_tokens(text: str) -> str:
    """Remove vendor tokens and their glued shop / URL decorations, tidy dangling separators (``负责人：半刻不晚`` ->
    ``负责人：``)."""
    s = text or ""
    spans = [(a, b) for a, b, _br, _ad in _vendor_spans(s)] + _value_only_spans(s)
    for a, b in sorted(spans, reverse=True):
        s = s[:a] + s[b:]
    s = re.sub(r"[ \t]{2,}", " ", s)
    return s.strip()


def clean_vendor_meta(value: str | None) -> str:
    """Shape name / alt text / theme name with vendor segments dropped ("" when nothing clean is left).

    ``照片占位｜团队成员头像｜原页：半刻不晚｜请换成…`` keeps the three clean segments; ``8_51PPT模板网 www.51pptmoban.com``
    and ``公众号：康帅PPT16`` become "".
    """
    v = value or ""
    if not VENDOR_META_RE.search(v):
        return v
    sep = "｜" if "｜" in v else ("|" if "|" in v else " ")
    segs = [s for s in re.split(r"\s*[｜|]\s*|\s+", v) if s]
    kept = [s for s in segs if not VENDOR_META_RE.search(s)]
    out = sep.join(kept).strip()
    if not out or VENDOR_META_RE.search(out) or _norm_len(out) == 0:
        return ""
    return out
