"""Proven anchor pool (package data ``data/anchor_pool_v1.json``) and the template suggester behind
``openppt templates suggest`` and the default anchor of ``assemble``.

An offline sweep assembled every template once as the only anchor of a 12-page outline (cover, TOC, 4 chapter
dividers, content, closing). Class A: the anchor was used, TOC, closing and all 4 dividers are its own pages, no page
was dropped. Class B: own TOC and closing, but dividers omitted / borrowed (or one content page dropped). Only A and
B are listed. Each record: code, mode, cls, name, rel, hue / polarity / style, topics (flagship: catalog topic
labels; scientific: deck kinds such as 基金申报 / 开题), one_line, preview (vault path, sha256, size of the flagship
preview sheet), reasons (why B), fit (chart / comparison-table page counts, ``photo_pages`` = sweep pages that kept
photo frames with no images given) and the sweep health.

Ranking (``rank_anchors``): topic relevance tier first (2 = a catalog topic label / scientific deck kind the topic
names, 1 = a phrase shared with the deck name or one-liner, or a general academic deck), then class A before B,
outline fit (chart / table pages, photo frames against the outline's images) and a small topic-seeded jitter;
anchors used recently (the template usage log of ``diversity``, switched off by ``OPENPPT_USAGE_FILE=off``) lose up
to 45 points, enough to fall behind unused decks of the same tier and class. ``suggest_anchors`` then keeps
candidates whose look (hue + polarity + main style, or the template family when the hue is unknown) and design
differ.

Class S ("structure supplied") joins A / B for flagship decks whose own pages lack a TOC or closing: the engine supplies
them (a same-colour page borrowed with ``--max-donors 1``, the anchor-synthesised closing, the elastic TOC) and the
rendered pages were judged to look native. ``supplied`` records which pages came from where; S ranks between A and B
(``CLASS_BONUS``) and, like B, is no automatic anchor for an outline with chapter dividers unless it lists them.

Imagery (``classify_imagery``): every flagship record carries ``imagery`` (the deck's visual subject: neutral, tech,
industry, rural, heritage, party, medical, eco, edu, consumer) and ``fx`` (dark neon / 3D stage look). A deck is
on-topic for its imagery only when the topic names it (catalog label, a phrase of the deck's name / one-liner, or
for party red a public-service topic); strong off-topic imagery (tech / rural / heritage / party / medical, and any
neon look on a non-tech topic) is held out of ``templates suggest`` and the automatic anchor, weaker off-topic
imagery is ranked lower with a flag, and neutral decks are preferred for topics that name no domain (年度总结,
营销总结, 社区工作汇报). Header capacity (``heading``: content pages whose title slot holds fewer than 13 characters)
feeds the outline fit so decks whose headers force a 2-5 character title rank behind decks with real sentence headers.

Care topics (``care_only``: 养老 / 护理 with no clinical word) name a service, not a clinic: their catalog label
生物医药/健康 neither clears medical-product imagery nor counts as a topic match for a medical deck, and they rank
neutral decks first like other generic topics; ``care`` imagery (elderly hands, nursing) fits them and public-welfare
topics. Party red for a public topic that does not name the party ranks behind neutral decks. A deck marked
``imagery_slots`` (its subject imagery sits only in replaceable picture slots, none in masters / layouts) is
``neutralized`` for an off-topic generic topic: offered as neutral behind the truly neutral decks, and its unreplaced
subject photos are hidden at rewrite (``stock_imagery_hide_reason`` -> spec template ``_auto_hide_stock_pics``).
``suggest_anchors`` returns one ``pick`` (best clean candidate, one-line reason, runner-up) so a model can commit
without browsing previews; ``pick_diverse`` keeps clean fitting decks ahead of new looks that do not fit.

Tone (r4): beside what a deck shows, how it feels — ``tone`` (reviewed, else ``classify_tone``): formal / warm / tech /
academic / business. ``topic_tone`` maps the topic plus its audience (``--audience`` / the outline's ``audience``) to
the tones that fit and the ones ruled out (tech-flashy for leaders, a tea brand, volunteers); ``rank_anchors`` adds
``TONE_WANT_PTS`` / subtracts ``TONE_CLASH`` and the pick's reason names the tone. ``subject_pics`` (reviewed media
pixel sizes) lists template pictures showing a subject although the look carries none (D016's dashboards) and
fictitious brand / contest marks: hidden at rewrite when the topic does not name the tag (``stock_imagery_plan``).
"""

from __future__ import annotations

import json
import re
import shutil
import tempfile
from functools import lru_cache
from pathlib import Path
from typing import Any, Iterable, Mapping, Sequence

from .diversity import anchor_recency_penalty, normalize_deck_stem, topic_hash_int
from .flagship_catalog import _TOPIC_WORDS, topic_labels

POOL_PATH = Path(__file__).resolve().parents[1] / "data" / "anchor_pool_v1.json"
MODES = ("flagship_3d", "scientific")
CLASS_BONUS = {"A": 30.0, "S": 12.0, "B": 0.0}
TIER_WEIGHT = 100.0
SOFT_FLAG_PENALTY = 60.0  # suggest: a quality flag puts a deck after the clean ones of its topic tier, not out
PREVIEW_PAGES = 6  # pages rendered into a sheet for templates the vault has no preview for

# Scientific deck kinds (from the template name) and the outline genres asking for them. "毕业答辩" is the general
# defence kind: a bare 答辩 counts only when no specific kind is named.
_SCI_KINDS: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("基金申报", ("基金", "自然科学", "申报", "申请", "重点研发", "青年科学", "人才")),
    ("开题", ("开题",)),
    ("中期", ("中期",)),
    ("组会/文献", ("组会", "文献")),
    ("结题/奖项", ("结题", "科学进步", "进步奖")),
    ("职称/述职", ("职称", "教授", "述职")),
    ("毕业答辩", ("毕业", "学位", "论文答辩")),
)
_GENRE_KINDS: dict[str, tuple[str, ...]] = {
    "答辩": ("毕业答辩",),
    "开题": ("开题",),
    "中期": ("中期", "毕业答辩"),
    "基金": ("基金申报",),
    "组会": ("组会/文献",),
}
_DATA_SCENES = frozenset({"market_charts", "finance_equity", "financial_plan"})
_TABLE_SCENES = frozenset({"comparison_table"})
# Words too common in template names / one-liners to say anything about a topic (removed before a shared phrase
# counts; what is left must still be 2+ characters).
_STOP_WORDS = (
    "模板", "模版", "汇报", "答辩", "项目", "研究", "系统", "设计", "基于", "应用", "通用", "适合", "页面", "好用",
    "齐全", "目录", "过渡", "封底", "封面", "结构", "完整", "图表", "主题", "风格", "科技", "ppt", "深底", "浅底",
    "光效", "实景", "大图", "创新", "创业", "路演", "工作", "报告", "平台", "方案", "发展", "建设", "智能",
)
# Catalog topics whose decks carry strong domain imagery (fields, party red, ink painting): a deck whose main topic
# is one of them and matches none of the topic's labels falls behind every other deck of its tier, class B included
# (DOMAIN_PENALTY > A's bonus).
DOMAIN_PENALTY = 35.0
_DOMAIN_TOPICS = frozenset({"农业/乡村振兴", "红色/思政", "文化/非遗/文旅"})
_COLOR_WORD_RE = re.compile(
    r"(?:深|浅|亮|墨|藏|海军|海岸线|浙大|北大|清华|中山|高级|中国)?(?:蓝|红|紫|绿|灰|橙|黑|金|青|粉|棕)+色?(?:系)?"
)



# ---- imagery -----------------------------------------------------------------------------------------------------
# What a flagship deck shows (``imagery``: a list of tags, [] / "neutral" = nothing domain-specific) and whether it has
# the dark neon / 3D-stage look (``fx``). Pool records carry both (``scripts/build_anchor_pool.py`` writes them from the
# catalog plus reviewed overrides); ``classify_imagery`` is the rule that fills them and the fallback for records
# without them.
NEUTRAL = "neutral"
IMAGERY_LABELS: dict[str, frozenset[str]] = {
    "tech": frozenset({"信息科技/AI", "智能制造/硬件"}),
    "industry": frozenset({"智能制造/硬件"}),
    "rural": frozenset({"农业/乡村振兴"}),
    "heritage": frozenset({"文化/非遗/文旅"}),
    "party": frozenset({"红色/思政"}),
    "medical": frozenset({"生物医药/健康"}),
    # Elderly hands / nursing: only a care topic or a public-welfare one (``_PUBLIC_IMAGERY``) names it; the 教育/公益
    # label of a training topic does not (an elder's hands on a new-staff training cover).
    "care": frozenset(),
    "eco": frozenset({"环保/能源"}),
    "edu": frozenset({"教育/公益"}),
    "consumer": frozenset({"商业/消费"}),
}
# Off-topic imagery that is held out (robots on a 养老 summary, rice fields on a SaaS pitch) vs ranked lower.
HOLD_IMAGERY = frozenset({"tech", "rural", "heritage", "party", "medical"})
SOFT_IMAGERY_PENALTY = 45.0
NEUTRAL_BONUS = 40.0
# A deck whose domain imagery sits only in replaceable picture slots (``imagery_slots``: the engine hides those
# pictures when no image is given) is offered as neutral for an off-topic generic topic, behind the truly neutral ones.
NEUTRALIZED_BONUS = 30.0  # 10 behind a truly neutral deck: a better tone (TONE_WANT_PTS) can put it ahead
# Imagery baked into masters / colours (party red, fields, ink) never comes off with the pictures.
_BAKED_IMAGERY = frozenset({"party", "rural", "heritage"})
# Party red for a public-service topic that does not name the party (社区养老, 政务汇报): allowed, but behind neutral decks.
PUBLIC_PARTY_PENALTY = 30.0
_FX_STYLES = frozenset({"科技光效", "3D立体舞台"})
_TECH_LABELS = IMAGERY_LABELS["tech"]
# Topics of public service work (community, street office, government report): party red and public-welfare decks fit.
_PUBLIC_WORDS = ("党", "政务", "政府", "社区", "街道", "乡镇", "机关", "居委", "基层", "民政", "公共服务", "工作报告", "服务站", "服务中心",
                 "志愿", "公益")
_PUBLIC_IMAGERY = frozenset({"party", "edu", "care"})
HEALTH = "生物医药/健康"
# 养老 / 护理 name a care service, not a clinic: the catalog vocabulary files them under 生物医药/健康, but they never make
# medical-product imagery (止血明胶, 牙齿检测 AI, 医疗器械) on-topic; only clinical words do. A care-only topic counts as
# a generic service topic (neutral decks first) and clears ``care`` imagery (elderly hands, nursing).
_CARE_WORDS = ("养老", "敬老", "助老", "为老", "老年", "老人", "长者", "银龄", "康养", "颐养", "适老", "护理", "照护", "托育", "托老")
_CLINICAL_WORDS = ("医", "药", "生物", "基因", "蛋白", "细胞", "临床", "病", "疫苗", "诊断", "器械", "牙", "口腔", "手术", "血", "康复")


def care_only(text: str | None) -> bool:
    """True when ``text`` names elderly / nursing care and no clinical subject (社区养老 yes, 医养结合 no)."""
    t = str(text or "")
    return any(w in t for w in _CARE_WORDS) and not any(w in t for w in _CLINICAL_WORDS)
# Words that make a shared phrase generic (a deck is not on-topic because both say 年度 / 服务).
_GENERIC_PHRASES = frozenset({
    "年度", "服务", "管理", "企业", "公司", "产品", "中心", "社区", "总结", "计划", "市场", "营销", "品牌", "运营",
    "业务", "团队", "成果", "数据", "技术", "行业", "未来", "创新", "发展", "战略", "能力", "价值", "实践", "商业", "计划书",
    "融资", "方案", "课程", "校园", "平台", "政务", "政策", "规划", "报告", "汇报", "阶段", "工作",
})


def classify_imagery(entry: Mapping[str, Any]) -> tuple[list[str], bool]:
    """``(imagery tags, fx)`` of a flagship record from its catalog labels: style tags 红色党建 / 田园乡村 / 国潮非遗 and
    the main topic label give the tags (``[]`` = neutral), dark ``科技光效`` / ``3D立体舞台`` the fx flag."""
    style = {str(x) for x in entry.get("style") or []}
    topics = [str(t) for t in entry.get("topics") or []]
    main = topics[0] if topics else ""
    tags: list[str] = []

    def add(tag: str) -> None:
        if tag not in tags:
            tags.append(tag)

    if "红色党建" in style or main == "红色/思政":
        add("party")
    if "田园乡村" in style or main == "农业/乡村振兴":
        add("rural")
    if "国潮非遗" in style or main == "文化/非遗/文旅":
        add("heritage")
    for tag, labels in (
        ("medical", {"生物医药/健康"}), ("eco", {"环保/能源"}), ("edu", {"教育/公益"}), ("consumer", {"商业/消费"}),
        ("industry", {"智能制造/硬件"}), ("tech", {"信息科技/AI"}),
    ):
        if main in labels:
            add(tag)
    fx = bool(style & _FX_STYLES) and str(entry.get("polarity") or "") == "深底"
    return tags, fx


def deck_imagery(entry: Mapping[str, Any]) -> tuple[list[str], bool]:
    """The record's own ``imagery`` / ``fx`` (reviewed), else ``classify_imagery``. Flagship decks only; scientific
    records are neutral."""
    if entry.get("mode") == "scientific":
        return [], False
    raw = entry.get("imagery")
    if isinstance(raw, str):
        raw = [] if raw == NEUTRAL else [raw]
    if isinstance(raw, list) or "fx" in entry:
        tags = [str(t) for t in raw or [] if t and t != NEUTRAL]
        fx = bool(entry["fx"]) if "fx" in entry else classify_imagery(entry)[1]
        return tags, fx
    return classify_imagery(entry)


IMAGERY_NAMES = {"tech": "科技", "industry": "工业装备", "rural": "田园农业", "heritage": "国潮非遗", "party": "红色党建",
                 "medical": "医疗", "care": "养老照护", "eco": "环保", "edu": "教育公益", "consumer": "消费品"}


def imagery_label(entry: Mapping[str, Any]) -> str:
    """The deck's imagery for people: Chinese tag names joined by 、 (``通用`` when neutral) plus ``（霓虹光效）``."""
    tags, fx = deck_imagery(entry)
    names = []
    for t in tags:
        base, _, words = t.partition(":")  # "consumer:咖啡,茶" -> 消费品（咖啡、茶）
        name = IMAGERY_NAMES.get(base, base if base != "tag" else "")
        subj = words.replace(",", "、")
        names.append(f"{name}（{subj}）" if name and subj else (name or subj))
    label = ("、".join(n for n in names if n) or "通用") + ("（霓虹光效）" if fx else "")
    if entry.get("imagery_state") == "neutralized":  # set by rank_anchors for this topic
        return f"通用（{label}配图都在图片位，没给图时引擎自动隐藏）"
    return label


def is_neutral(entry: Mapping[str, Any]) -> bool:
    tags, fx = deck_imagery(entry)
    return not tags and not fx


def _specific_phrases(topic: str, entry: Mapping[str, Any], *, name_only: bool = False) -> list[str]:
    """Domain phrases the topic shares with the deck: a run of the topic that the deck's name (``name_only``) or name /
    one-liner also carries and that says something about a domain (it contains a word of the catalog's topic
    vocabulary, or is a 2+ character term outside the generic business vocabulary and, for the one-liner, a domain
    word as well). 养老 in 「VR养老」 counts; 规划 / 政务 / 总结 in a one-liner do not."""
    text = str(entry.get("name") or "") if name_only else f"{entry.get('name') or ''} {entry.get('one_line') or ''}"
    domain_words = tuple(w for words in _TOPIC_WORDS.values() for w in words)
    out = []
    for w in _shared_phrases(topic, text, limit=8):
        core = w
        for g in sorted(_GENERIC_PHRASES | set(_STOP_WORDS), key=len, reverse=True):
            core = core.replace(g, "")
        if len(core) < 2 and not re.fullmatch(r"[a-z0-9.+-]{2,}", w):
            continue
        if name_only or any(d in w for d in domain_words) or re.fullmatch(r"[a-z0-9.+-]{2,}", w):
            out.append(w)
    return out


def topic_domain(needs: Mapping[str, Any]) -> dict[str, Any]:
    """What the topic names: ``labels`` (catalog labels; the outline's own when the topic names none), ``tech``,
    ``public`` (a public-service / government work topic) and ``generic`` (no domain at all, or only business /
    education)."""
    topic = str(needs.get("topic") or "")
    strong = topic_labels(topic)
    src = topic if strong else str(needs.get("text") or "")
    labels = set(strong or topic_labels(src))
    public = any(w in topic for w in _PUBLIC_WORDS)
    care = HEALTH in labels and care_only(src)
    img_labels = labels - {HEALTH} if care else labels
    return {
        "labels": labels,
        "img_labels": img_labels,  # labels that make imagery on-topic (a care-only 健康 label clears no medical deck)
        "care": care,
        "tech": bool(labels & _TECH_LABELS),
        "public": public,
        "party": any(w in topic for w in ("党", "红色", "思政", "革命", "爱国")),
        "generic": img_labels <= {"商业/消费", "教育/公益"},
    }


def _phrase_cleared_tags(phrases: Sequence[str], tags: Sequence[str]) -> set[str]:
    """Imagery tags a shared phrase makes on-topic, judged per tag: a phrase naming a catalog domain clears only the
    tags of that domain (「ai」 clears ``tech``, never ``medical``); a subject phrase naming no domain (「竹中」, a
    deck's own project word) clears the deck's main tag only. One shared word never clears every tag."""
    plain = [t for t in tags if ":" not in t]
    out: set[str] = set()
    for w in phrases:
        labels = topic_labels(w)
        extra = {t for t in plain if any(x in w for x in _TAG_EXTRA_WORDS.get(t, ()))}
        if labels or extra:
            out |= {t for t in plain if IMAGERY_LABELS.get(t, frozenset()) & labels} | extra
        elif plain:
            out.add(plain[0])
    return out


# Words that name a tag's imagery although the catalog vocabulary files them elsewhere (中医 / 本草 are 医 there, but a
# TCM deck's ink-and-herb look is heritage imagery as well).
_TAG_EXTRA_WORDS: dict[str, tuple[str, ...]] = {"heritage": ("中医", "中药", "本草", "药材", "国医")}


def imagery_verdict(entry: Mapping[str, Any], needs: Mapping[str, Any]) -> dict[str, Any]:
    """How the deck's imagery sits with the topic: ``state`` in ``ok`` / ``neutral`` / ``soft`` / ``hold`` and a
    ``reason``. Every imagery tag has to be named by the topic (a catalog label of it, a specific phrase shared with
    the deck's name / one-liner, public service for party red and public-welfare decks); the neon / 3D-stage look
    needs a tech label or a shared phrase as well."""
    if entry.get("mode") == "scientific":
        return {"state": "ok", "reason": ""}
    tags, fx = deck_imagery(entry)
    if not tags and not fx:
        return {"state": NEUTRAL, "reason": ""}
    topic = str(needs.get("topic") or "")
    dom = topic_domain(needs)
    # A domain phrase shared with the name / one-liner, or the deck's own subject named by the topic (「止血明胶」).
    phrases = list(dict.fromkeys(_specific_phrases(topic, entry) + _specific_phrases(topic, entry, name_only=True)))
    if dom.get("care"):  # 「健康」 shared with a health-check deck does not make it a 养老 deck; 「养老」 does
        phrases = [w for w in phrases if HEALTH not in topic_labels(w) or any(c in w for c in _CARE_WORDS)]
    cleared = _phrase_cleared_tags(phrases, tags)
    off: list[str] = []
    for t in tags:
        if ":" in t:  # "consumer:咖啡,茶": imagery of one subject, on-topic only when the topic names it
            base, _, words = t.partition(":")
            if any(w and w in topic for w in words.split(",")):
                continue
            t = base
            off.append(t)
            continue
        if IMAGERY_LABELS.get(t, frozenset()) & dom.get("img_labels", dom["labels"]) or t in cleared:
            continue
        if any(x in topic for x in _TAG_EXTRA_WORDS.get(t, ())):
            continue
        if t == "care" and dom.get("care"):
            continue
        if dom["public"] and t in _PUBLIC_IMAGERY:
            continue
        off.append(t)
    fx_off = fx and not dom["tech"] and not _specific_phrases(topic, entry, name_only=True)
    if not off and not fx_off:
        return {"state": "ok", "reason": ""}
    parts = [IMAGERY_NAMES.get(t, t) for t in off] + (["霓虹光效/3D 舞台"] if fx_off else [])
    if not fx_off and entry.get("imagery_slots") and not set(off) & _BAKED_IMAGERY:
        # Every off-topic picture sits in a replaceable slot: the engine hides the ones no image replaces.
        return {"state": "neutralized", "reason": "、".join(parts) + "配图都在图片位，没给图时引擎自动隐藏"}
    reason = "模板意象是" + "、".join(parts) + "，主题没有提到"
    hard = fx_off or any(t in HOLD_IMAGERY for t in off)
    return {"state": "hold" if hard else "soft", "reason": reason}


# ---- tone --------------------------------------------------------------------------------------------------------
# How the deck feels, beside what it shows: a dark blue light-wave deck carries no subject (imagery neutral) yet is far
# too flashy for a street office reporting to district leaders or for a tea brand. ``tone`` (a list, main tone first)
# is judged from the preview sheets / renders (review ``tone``), else ``classify_tone`` reads it off hue / polarity /
# style. ``topic_tone`` maps the topic plus the audience to the tones that fit, and ``rank_anchors`` ranks by it.
TONES = ("formal", "warm", "tech", "academic", "business")
TONE_NAMES = {"formal": "正式政务", "warm": "暖色清新", "tech": "科技炫光", "academic": "学术素净", "business": "简约商务"}
TONE_WANT_PTS = (36.0, 18.0, 8.0)  # the topic's first / second / third tone as the deck's main tone
TONE_SECOND_SHARE = 0.5  # a wanted tone that is only the deck's second tone
TONE_CLASH = 45.0  # the deck's main tone is one the topic / audience rules out (tech-flashy for leaders, a tea brand)


def classify_tone(entry: Mapping[str, Any]) -> list[str]:
    """The deck's tones from its catalog labels: dark ``科技光效`` / ``3D立体舞台`` = tech, ``红色党建`` (or party
    imagery) = formal, ink / fields / flat illustration (or rural / heritage imagery) / orange = warm, light green / teal
    business = business then warm, other business = business; scientific templates are academic."""
    if entry.get("mode") == "scientific":
        return ["academic"]
    style = {str(x) for x in entry.get("style") or []}
    pol, hue = str(entry.get("polarity") or ""), str(entry.get("hue") or "")
    if pol == "深底" and style & _FX_STYLES:
        return ["tech"]
    if "红色党建" in style:
        return ["formal"]
    if style & {"国潮非遗", "田园乡村", "插画扁平"}:
        return ["warm"]
    base_tags = {t.partition(":")[0] for t in deck_imagery(entry)[0]}
    if "party" in base_tags:
        return ["formal"]
    if base_tags & {"rural", "heritage"}:  # fields / forests / ink photos without the matching style label
        return ["warm", "business"]
    if hue == "棕橙":
        return ["warm", "business"]
    if pol == "浅底" and hue in ("绿", "青"):
        return ["business", "warm"]
    return ["business"]


def deck_tone(entry: Mapping[str, Any]) -> list[str]:
    """The record's reviewed ``tone`` (str or list, main tone first), else ``classify_tone``."""
    raw = entry.get("tone")
    if isinstance(raw, str):
        raw = [raw]
    if isinstance(raw, list):
        tones = [str(t) for t in raw if str(t) in TONES]
        if tones:
            return list(dict.fromkeys(tones))
    return classify_tone(entry)


def tone_label(entry: Mapping[str, Any]) -> str:
    """``简约商务、暖色清新`` (main tone first)."""
    return "、".join(TONE_NAMES[t] for t in deck_tone(entry))


# Software / digital product words: they lift the topic rules' tech ban and make dashboard / code screenshots
# (``subject_pics`` tag ``tech``) on-topic although the catalog vocabulary files no tech label for them (跨境电商SaaS).
_DIGITAL_WORDS = ("saas", "SaaS", "软件", "互联网", "数字化", "大数据", "云平台", "算法", "小程序", "APP", "物联网",
                  "区块链", "数据平台", "管理系统", "信息化")


# Topic rules, every matching one counts (first match first): (words, tones that fit in order, tech-flashy ruled out,
# what the rule calls the topic). A tech topic (catalog label 信息科技/AI or 智能制造/硬件) puts tech first and rules
# nothing out.
_TONE_TOPICS: tuple[tuple[tuple[str, ...], tuple[str, ...], bool, str], ...] = (
    # Software / digital products first: plain business, the tech look allowed (it lifts the tech ban of the other
    # rules: a SaaS for e-commerce is no tea brand).
    (_DIGITAL_WORDS, ("business", "tech"), False, "数字化/软件"),
    (("政务", "政府", "街道", "乡镇", "机关", "居委", "基层", "民政", "人大", "政协", "区委", "市委", "县委", "党委",
      "党建", "党支部", "公共服务", "工作报告", "社区"), ("formal", "business"), True, "政务/公共服务汇报"),
    (("志愿", "公益", "慈善", "关爱", "助老", "助残", "敬老", "社工", "帮扶", "留守"), ("warm", "formal"), True, "志愿公益"),
    (_CARE_WORDS, ("warm", "business"), True, "照护服务"),
    (("营销", "品牌", "消费", "茶饮", "奶茶", "咖啡", "餐饮", "零售", "门店", "美妆", "食品", "服装", "文创", "电商",
      "会员", "饮品", "烘焙", "母婴"), ("warm", "business"), True, "消费品牌"),
    (("培训", "课件", "教学", "课程", "入职", "讲座", "授课", "学员", "通识课", "微课", "教研"),
     ("business", "warm", "academic"), True, "培训课件"),
    (("答辩", "论文", "开题", "课题", "学术", "基金", "组会", "中期检查", "文献", "研究进展", "综述", "实验室"),
     ("academic", "business"), True, "学术汇报"),
    # Campus life for students (a class meeting, safety / mental-health education, freshman orientation): fresh and
    # plain, never the neon tech stage (r6: 「大学新生校园安全教育主题班会」 got the neon-blue D016).
    (("班会", "主题班会", "安全教育", "新生", "开学", "入学教育", "军训", "宿舍", "团日", "主题教育", "心理健康",
      "防诈", "校园安全", "文明校园", "思政课"), ("warm", "business", "formal"), True, "校园/学生教育"),
    (("发布会", "新品", "上市", "产品发布"), ("business", "warm"), True, "产品发布"),
    (("文旅", "旅游", "非遗", "文创", "家乡", "民宿", "古镇", "乡村"), ("warm", "business"), True, "文旅/乡村"),
    (("年度", "年终", "总结", "述职", "汇报", "规划", "工作计划", "复盘", "结题", "进展"), ("business", "formal"), True,
     "工作汇报"),
    (("路演", "融资", "商业计划", "创业", "招商"), ("business",), False, "路演"),
)
# Audience rules (``--audience`` / the outline's ``audience`` / words of the topic itself): they go before the topic's.
_TONE_AUDIENCES: tuple[tuple[tuple[str, ...], tuple[str, ...], bool, str], ...] = (
    (("领导", "上级", "区委", "市委", "县委", "党委", "政府", "主管部门", "书记", "常委", "机关"), ("formal", "business"), True,
     "给领导汇报"),
    (("投资人", "投资方", "资方", "股东", "投资机构", "基金经理"), ("business",), False, "给投资人"),
    (("消费者", "顾客", "客户", "加盟商", "经销商", "会员", "粉丝"), ("warm", "business"), True, "面向客户/消费者"),
    (("员工", "新员工", "同事", "学员", "学生", "新生", "大一", "本科生", "同学", "班级", "家长", "教师", "老师"),
     ("business", "warm"), True, "面向员工/学员"),
    (("专家", "评委", "评审", "导师", "答辩委员会", "学者"), ("academic", "business"), False, "面向专家评审"),
    (("居民", "群众", "志愿者", "村民", "老人", "长者"), ("warm", "formal"), True, "面向居民群众"),
)
_TOPIC_LEADER_WORDS = ("领导", "上级", "书记")


def topic_tone(needs: Mapping[str, Any]) -> dict[str, Any]:
    """The tones that fit the topic and its audience: ``want`` (best first), ``avoid`` (tones ruled out: tech-flashy for a
    non-tech topic whose rule or audience says so) and ``label`` (``政务/公共服务汇报、给领导汇报``). A tech topic wants tech
    first and rules nothing out; a topic no rule names wants plain business."""
    topic = str(needs.get("topic") or "")
    audience = str(needs.get("audience") or "")
    want: list[str] = []
    avoid_tech = audience_no_tech = False
    labels: list[str] = []
    for k, (words, tones, no_tech, name) in enumerate(_TONE_AUDIENCES):
        # The topic itself only names an audience by leaders (「向区领导汇报」); 「大学生志愿服务」 names no audience.
        if any(w in audience for w in words) or (k == 0 and any(w in topic for w in _TOPIC_LEADER_WORDS)):
            want += tones
            audience_no_tech = audience_no_tech or no_tech
            labels.append(name)
    tech_topic = bool(topic_domain(needs).get("tech"))
    if tech_topic:
        want.insert(min(len(want), 1 if labels else 0), "tech")
        labels.append("科技主题")
    if str(needs.get("genre") or "") in ("答辩", "开题", "中期", "基金", "组会"):
        want.append("academic")
    allow_tech = False
    for words, tones, no_tech, name in _TONE_TOPICS:
        if any(w in topic for w in words):
            want += tones
            avoid_tech = avoid_tech or no_tech
            allow_tech = allow_tech or "tech" in tones
            labels.append(name)
    want = list(dict.fromkeys(want or ["business"]))
    # A software topic lifts the topic rules' tech ban, never the audience's (a digital-government report to leaders).
    avoid = ["tech"] if not tech_topic and (audience_no_tech or (avoid_tech and not allow_tech)) else []
    return {"want": [t for t in want if t not in avoid], "avoid": avoid, "label": "、".join(dict.fromkeys(labels))}


def tone_fit(entry: Mapping[str, Any], tone: Mapping[str, Any]) -> tuple[float, str]:
    """``(points, note)`` of the deck's tone for the topic's ``topic_tone``: its main tone as the topic's 1st / 2nd /
    3rd wanted tone, half that for a wanted second tone, ``-TONE_CLASH`` for a main tone the topic rules out."""
    tones = deck_tone(entry)
    want = list(tone.get("want") or [])
    avoid = set(tone.get("avoid") or [])
    label = str(tone.get("label") or "这个主题")
    main = tones[0] if tones else "business"
    if main in avoid:
        return -TONE_CLASH, f"风格是{TONE_NAMES[main]}，和{label}不搭（宜{TONE_NAMES[want[0]] if want else '简约商务'}），排在后面"
    if main in want:
        i = want.index(main)
        return TONE_WANT_PTS[min(i, 2)], f"风格是{TONE_NAMES[main]}，合{label}" + ("" if i == 0 else f"（首选{TONE_NAMES[want[0]]}）")
    second = next((t for t in tones[1:] if t in want), None)
    if second:
        i = want.index(second)
        return TONE_WANT_PTS[min(i, 2)] * TONE_SECOND_SHARE, f"风格是{tone_label(entry)}，{TONE_NAMES[second]}一面合{label}"
    return 0.0, f"风格是{TONE_NAMES[main]}，不是{label}的首选（{TONE_NAMES[want[0]] if want else '简约商务'}）"


# ---- pool data ---------------------------------------------------------------------------------------------------

@lru_cache(maxsize=4)
def _load(path_str: str) -> tuple[dict[str, Any], ...]:
    try:
        data = json.loads(Path(path_str).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return ()
    rows = data.get("anchors") if isinstance(data, dict) else None
    return tuple(r for r in (rows or []) if isinstance(r, dict) and r.get("code") and r.get("cls") in CLASS_BONUS)


def load_anchor_pool(mode: str | None = None, *, path: str | Path | None = None) -> list[dict[str, Any]]:
    """Pool records (class A / B), optionally of one mode. Empty when the data file is missing."""
    rows = _load(str(path or POOL_PATH))
    return [dict(r) for r in rows if mode is None or r.get("mode") == mode]


def _norm_key(s: Any) -> str:
    s = str(s or "").strip().replace("\\", "/").lower()
    return re.sub(r"\.pptx$", "", s)


def pool_entry(query: str | None, mode: str | None = None, *, pool: Sequence[Mapping[str, Any]] | None = None) -> dict[str, Any] | None:
    """The record a code (D014 / S049), rel, rel file name or template name names exactly; None otherwise."""
    q = _norm_key(query)
    if not q:
        return None
    for r in pool if pool is not None else load_anchor_pool(mode):
        if mode and r.get("mode") != mode:
            continue
        rel = _norm_key(r.get("rel"))
        if q in {_norm_key(r.get("code")), _norm_key(r.get("name")), rel, rel.rsplit("/", 1)[-1]} - {""}:
            return dict(r)
    return None


def sci_kinds(text: str | None) -> list[str]:
    """Scientific deck kinds a template name / topic names (``毕业答辩`` for a bare 答辩 with no specific kind)."""
    t = str(text or "")
    kinds = [k for k, words in _SCI_KINDS if any(w in t for w in words)]
    if not kinds and "答辩" in t:
        kinds.append("毕业答辩")
    return kinds


def look_label(entry: Mapping[str, Any]) -> str:
    """``蓝·深底·科技光效/实景大图`` (only the parts that are known)."""
    parts = [entry.get("hue"), entry.get("polarity"), "/".join(entry.get("style") or [])]
    return "·".join(str(p) for p in parts if p)


def _family(entry: Mapping[str, Any]) -> str:
    rel = str(entry.get("rel") or "").replace("\\", "/")
    return rel.rsplit("/", 1)[0] if "/" in rel else str(entry.get("mode") or "")


def look_key(entry: Mapping[str, Any]) -> tuple[str, ...]:
    """What two candidates must not share: hue + polarity + main style; the template family (vault folder) when the
    hue is unknown (unlabelled scientific decks)."""
    hue = str(entry.get("hue") or "")
    if not hue:
        return ("?", _family(entry))
    style = list(entry.get("style") or [])
    return (hue, str(entry.get("polarity") or ""), str(style[0]) if style else "")


def design_stem(entry: Mapping[str, Any]) -> str:
    """The template's design without its colour variant: ``B-201红色…`` and ``B-201蓝色…`` share a stem."""
    name = str(entry.get("name") or "")
    name = re.sub(r"【[^】]*】|（[^）]*）|\([^)]*\)", lambda m: "" if _COLOR_WORD_RE.search(m.group(0)) else m.group(0), name)
    name = _COLOR_WORD_RE.sub("", name)
    return re.sub(r"[\s_]+", "", name).lower() or normalize_deck_stem(str(entry.get("name") or ""))


# ---- what the deck has to hold -----------------------------------------------------------------------------------

def _truthy(v: Any) -> bool:
    if isinstance(v, (dict, list)):
        return bool(v)
    return v not in (None, "", False)


def plan_needs(
    topic: str | None,
    *,
    scenes: Sequence[str] | None = None,
    photos: Sequence[int | None] | None = None,
    outline: Mapping[str, Any] | None = None,
    audience: str | None = None,
) -> dict[str, Any]:
    """What the deck must hold, from the topic, the planned scenes / image counts and (when given) the outline:
    topic, extra text (outline chapters and page titles), genre, audience (``audience`` or the outline's
    ``audience``: who the deck is for, it steers the tone), chapter dividers, data / table pages, pages with images
    (``known`` = scenes or an outline were given)."""
    texts: list[str] = []
    genre = ""
    chart_pages = table_pages = 0
    pages = outline.get("pages") if isinstance(outline, Mapping) and isinstance(outline.get("pages"), list) else None
    if isinstance(outline, Mapping):
        genre = str(outline.get("genre") or "")
        audience = audience or str(outline.get("audience") or "")
        texts += [str(c) for c in outline.get("chapters") or [] if isinstance(c, str)]
    if pages is not None:
        for p in pages:
            if not isinstance(p, Mapping):
                continue
            if isinstance(p.get("title"), str) and p.get("scene") not in ("cover", "closing", "toc"):
                texts.append(p["title"])
            chart_pages += 1 if _truthy(p.get("data")) else 0
            table_pages += 1 if _truthy(p.get("table")) else 0
        scenes = scenes or [str(p.get("scene") or "") for p in pages if isinstance(p, Mapping)]
    elif scenes:
        chart_pages = sum(1 for s in scenes if s in _DATA_SCENES)
        table_pages = sum(1 for s in scenes if s in _TABLE_SCENES)
    ph = [int(x) for x in photos or [] if isinstance(x, (int, float)) and not isinstance(x, bool)]
    return {
        "topic": str(topic or ""),
        "text": " ".join(t for t in texts if t.strip()),
        "genre": genre,
        "audience": str(audience or ""),
        "known": bool(scenes) or pages is not None,
        "dividers": sum(1 for s in scenes or [] if s == "section_divider"),
        "chart_pages": chart_pages,
        "table_pages": table_pages,
        "photo_pages": sum(1 for x in ph if x > 0),
        "images": sum(max(0, x) for x in ph),
    }


# ---- ranking -----------------------------------------------------------------------------------------------------

def _shared_phrases(query: str, text: str, limit: int = 3) -> list[str]:
    """Phrases of ``query`` that ``text`` also contains: maximal shared runs of 2+ CJK characters (stop words
    removed) and shared ASCII words (``ai``, ``5g``), at most ``limit``."""
    q, t = str(query or "").lower(), str(text or "").lower()
    out: list[str] = []
    for w in re.findall(r"[a-z0-9][a-z0-9.+-]*", q):
        if len(w) >= 2 and w not in _STOP_WORDS and re.search(rf"(?<![a-z0-9]){re.escape(w)}(?![a-z0-9])", t):
            out.append(w)
    for run in re.findall(r"[\u4e00-\u9fff]+", q):
        i = 0
        while i < len(run) - 1:
            k = len(run)
            while k - i >= 2 and run[i:k] not in t:
                k -= 1
            if k - i >= 2:
                core = run[i:k]
                for sw in _STOP_WORDS:
                    core = core.replace(sw, "")
                if len(core) >= 2:
                    out.append(run[i:k])
                i = k
            else:
                i += 1
    return list(dict.fromkeys(out))[:limit]


def _label_points(hits: Sequence[str], deck_topics: Sequence[str], base: float) -> float:
    """``base`` for a deck's main topic, 75 % for its second, 50 % after that."""
    pts = 0.0
    for h in hits:
        pos = list(deck_topics).index(h) if h in deck_topics else 2
        pts += base * (1.0, 0.75, 0.5)[min(pos, 2)]
    return pts


def _topic_match(entry: Mapping[str, Any], needs: Mapping[str, Any]) -> tuple[int, float, list[str]]:
    """(tier, points, matched labels / phrases). A label the topic itself names counts 8 points on the deck's main
    topic (less on its later ones); labels only the outline's chapters / titles name count 3 and give tier 2 only
    when the topic names none. Shared phrases with the deck name / one-liner give tier 1. Scientific decks of the
    general defence kind are tier 1 for any academic topic. A flagship deck whose main topic carries domain imagery the
    topic does not name is held back (``DOMAIN_PENALTY``, at most tier 1) whatever its other labels match."""
    topic = str(needs.get("topic") or "")
    extra = str(needs.get("text") or "")
    deck_topics = [str(t) for t in entry.get("topics") or []]
    sci = entry.get("mode") == "scientific"
    if sci:
        strong = set(_GENRE_KINDS.get(str(needs.get("genre") or ""), ())) | set(sci_kinds(topic))
        weak = set(sci_kinds(extra)) - strong
    else:
        strong = topic_labels(topic)
        weak = topic_labels(extra) - strong
        deck_text = f"{entry.get('name') or ''} {entry.get('one_line') or ''}"
        if (topic_domain(needs).get("care") and "care" not in deck_imagery(entry)[0]
                and not any(w in deck_text for w in _CARE_WORDS)):
            # 社区养老 names no medical subject: a medical-product deck's 生物医药/健康 label is no topic match.
            strong, weak = strong - {HEALTH}, weak - {HEALTH}
    hits_s = [t for t in deck_topics if t in strong]
    hits_w = [t for t in deck_topics if t in weak]
    words = _shared_phrases(f"{topic} {extra}", f"{entry.get('name') or ''} {entry.get('one_line') or ''}")
    points = _label_points(hits_s, deck_topics, 8.0) + _label_points(hits_w, deck_topics, 3.0) + 2.0 * len(words)
    # A deck whose imagery (rice fields, party red, ink, robots, neon stages) the topic does not name is held back even
    # when a later label of it matches: 乡村振兴 + 环保/能源 is no deck for a solar-storage pitch.
    verdict = imagery_verdict(entry, needs)
    domain_main = not sci and verdict["state"] in ("hold", "soft")
    if not sci:
        points += 2.0 if "通用" in deck_topics else 0.0
        deck_nm = str(entry.get("name") or "")
        user_hay = f"{topic} {extra}"
        if any(ip_tok in deck_nm and ip_tok not in user_hay for ip_tok in ("敦煌", "郭煌", "三星堆", "故宫", "冬奥", "亚运")):
            domain_main = True
            points -= 12.0
        if domain_main:
            points -= DOMAIN_PENALTY
    if (hits_s or (hits_w and not strong)) and not domain_main:
        tier = 2
    elif hits_s or hits_w or words or (
        sci and any(k in deck_topics for k in ("毕业答辩", "基金申报", "组会/文献", "开题", "中期", "结题/奖项"))
    ):
        tier = 1
    else:
        tier = 0
    return tier, points, hits_s + hits_w + [f"「{w}」" for w in words]


HEADING_FULL = 13  # characters a header slot must hold for a one-sentence heading


def _heading_fit(entry: Mapping[str, Any], needs: Mapping[str, Any]) -> tuple[float, list[str]]:
    """Header-slot points: ``heading`` = {"pages": content pages swept, "short": pages whose title slot holds fewer than
    ``HEADING_FULL`` characters, "min_cap": the smallest}. Decks whose headers force a 2-5 character title (痛点 /
    对比表) rank behind decks with sentence headers; no data = no points."""
    h = entry.get("heading") if isinstance(entry.get("heading"), Mapping) else None
    if not h or not isinstance(h.get("pages"), int) or h["pages"] <= 0 or not isinstance(h.get("short"), int):
        return 0.0, []
    share = h["short"] / h["pages"]
    cap = h.get("min_cap")
    if share == 0:
        return 4.0, ["标题位都放得下一句话结论"]
    if share <= 0.25:
        return 1.0, []
    pts = -min(14.0, 16.0 * share)
    where = f"最短只放 {cap} 字，" if isinstance(cap, int) else ""
    return pts, [f"{h['short']}/{h['pages']} 页的标题位偏短（{where}只能写词不能写结论句）"]


def _fit(entry: Mapping[str, Any], needs: Mapping[str, Any]) -> tuple[float, list[str]]:
    """Outline fit points and notes: chart / table pages for the outline's data / tables, photo frames for its images."""
    fit = entry.get("fit") if isinstance(entry.get("fit"), Mapping) else {}
    pts, notes = 0.0, []
    want_c, want_t = int(needs.get("chart_pages") or 0), int(needs.get("table_pages") or 0)
    have_c, have_t = fit.get("charts"), fit.get("tables")
    if want_c and isinstance(have_c, int):
        if have_c >= want_c:
            pts += 10.0 if needs.get("known") else 5.0
            notes.append(f"图表页 {have_c} 张，放得下大纲的 {want_c} 页数据")
        elif have_c > 0:
            pts -= 3.0 if needs.get("known") else 0.0
            notes.append(f"图表页只有 {have_c} 张（大纲 {want_c} 页数据）")
        else:
            pts -= 20.0 if needs.get("known") else 10.0
            notes.append("没有原生图表页（大纲有数据页，建议换带图表页的候选或加 --max-donors 1 借同色系图表页）")
    if want_t and isinstance(have_t, int):
        if have_t > 0:
            pts += 8.0 if needs.get("known") else 4.0
            notes.append(f"有原生对比表页 {have_t} 张")
        else:
            pts -= 14.0 if needs.get("known") else 7.0
            notes.append("没有原生对比表页（对比页将用母版原生并列对比卡片页承载）")
    unknown = [n for n, w, h in (("图表页", want_c, have_c), ("对比表页", want_t, have_t)) if w and not isinstance(h, int)]
    if unknown:
        # never measured (a scientific deck not yet scanned): rank it behind a measured deck that has them
        # (r7_thesis: S105 was picked for an outline with charts and a table, and had neither)
        pts -= 3.0
        notes.append(f"{'、'.join(unknown)}数量没测过：assemble 后先看 outline_fit，缺了就换备选")
    want_d, have_d = int(needs.get("dividers") or 0), fit.get("dividers")
    b_no_div = entry.get("cls") == "B" and any(
        r in ("过渡页省略", "过渡页借用") for r in (entry.get("reasons") or [])
    )
    if want_d and b_no_div and not (isinstance(have_d, int) and have_d >= min(2, want_d)):
        # the pool sweep found no real divider (B class): rank it like a measured deck without one, and leave the
        # what-to-do to the class note (r9_lab: B-class S066 ranked first for an outline with three dividers, and
        # its why told the AI twice, two different ways)
        pts -= 8.0
        want_d = 0
    if want_d and isinstance(have_d, int):
        if have_d >= min(2, want_d):
            pts += 5.0
            notes.append(f"有原生过渡页 {have_d} 张")
        elif have_d == 1:
            notes.append("原生过渡页只有 1 张，其余章节要克隆同一张")
        else:
            pts -= 8.0
            # real dividers sit almost only in rural-revival and dark tech decks: say up front what works, so the AI
            # does not spend two assemble runs finding out (r8: three of three runs hit exit 3 first)
            notes.append(
                "没有原生过渡页：用这套就先把大纲里的 section_divider 页删掉再 assemble（章节靠目录和标题编号），"
                "不删会先借同色系的，借不到停下（退出码 3）"
            )
    hp, hn = _heading_fit(entry, needs)
    pts += hp
    notes += hn
    heavy = fit.get("photo_pages")
    if isinstance(heavy, int) and needs.get("known"):
        if int(needs.get("images") or 0) > 0:
            got = min(heavy, int(needs.get("photo_pages") or 0))
            pts += 1.5 * got
            if got:
                notes.append(f"带图片位的版式多（标准大纲里 {heavy} 页），放得下大纲的图")
        elif heavy >= 2:
            pts -= min(6.0, 1.5 * heavy)
            notes.append(f"图片位偏多（标准大纲里 {heavy} 页带图片位），没给图就要补图或 hide_pics")
    return pts, notes


def _measured_fit(entry: Mapping[str, Any], bank: Mapping[str, Any] | None) -> Mapping[str, Any]:
    """The record, with chart / table page counts the sweep left unknown (scientific records: ``fit.charts`` None)
    read off the local slide bank's measured deck: pages with a native chart / table. r4_load: S140 has no chart page
    at all, yet ranked and was offered as runner-up for an outline with data without a word about it."""
    fit = entry.get("fit") if isinstance(entry.get("fit"), Mapping) else {}
    deck = _bank_deck(entry, bank) if bank else None
    sc_counts = (deck or {}).get("scene_counts") if isinstance((deck or {}).get("scene_counts"), Mapping) else None
    if sc_counts is not None and not isinstance(fit.get("dividers"), int):
        # the measured deck's own chapter dividers: the pool class says nothing reliable about them (r5_tea: S-class
        # D077 had none and assemble stopped with exit 3; B-class D137 had four). Counted the way assemble counts
        # them, not by the bank's scene label (r7: D012 / D118 labelled 4 / 1 dividers, assemble found none).
        try:
            from .scene_validator import is_divider_continuation, is_true_section_divider_meta

            md = str(entry.get("mode") or "flagship_3d")
            n_div = sum(
                1 for s in (deck or {}).get("slides") or []
                if isinstance(s, Mapping) and is_true_section_divider_meta(dict(s), mode=md)
                and not is_divider_continuation(dict(s), dict(deck or {}))
            )
            if n_div == 0 and entry.get("cls") == "A" and int(sc_counts.get("section_divider") or 0) >= 2:
                n_div = int(sc_counts.get("section_divider") or 0)
        except Exception:  # noqa: BLE001 - fall back to the label count
            n_div = int(sc_counts.get("section_divider") or 0)
        fit = {**fit, "dividers": n_div}
        entry = {**entry, "fit": fit}
    if isinstance(fit.get("charts"), int) and isinstance(fit.get("tables"), int):
        return entry
    slides = [s for s in (deck or {}).get("slides") or [] if isinstance(s, Mapping)]
    if not slides:
        return entry

    def _n(v: Any) -> int:
        return len(v) if isinstance(v, (list, tuple)) else int(v or 0) if isinstance(v, (int, float)) else 0

    measured = dict(fit)
    if not isinstance(fit.get("charts"), int):
        measured["charts"] = sum(1 for s in slides if _n(s.get("charts")) > 0)
    if not isinstance(fit.get("tables"), int):
        measured["tables"] = sum(1 for s in slides if _n(s.get("tables")) > 0 and s.get("scene") != "cover")
    return {**entry, "fit": measured}


_B_REASON_NOTES = {
    # assemble borrows a same-colour divider when it changes no other page, else stops with exit 3 (pages_dropped)
    "过渡页省略": "母版没有真过渡页：用这套就先把大纲里的 section_divider 页删掉再 assemble（章节靠目录和标题编号）；不删会先借同色系的，借不到停下（退出码 3）",
    "过渡页借用": "过渡页要从同色系模板借",
}


_PAGE_NAMES = {"toc": "目录", "closing": "封底", "dividers": "过渡页"}


def _class_note(entry: Mapping[str, Any], needs: Mapping[str, Any]) -> str:
    if entry.get("cls") == "A":
        fit_a = entry.get("fit") if isinstance(entry.get("fit"), Mapping) else {}
        if fit_a.get("dividers") == 0:
            # the pool class was set before the strict divider check: say what assemble will find (r8_street: D161
            # read "过渡页是母版原生" next to "没有原生过渡页")
            return "A 类：目录、封底是母版原生（过渡页实测没有真的，见下）"
        return "A 类：目录、过渡页、封底都是母版原生"
    if entry.get("cls") == "S":
        sup = entry.get("supplied") if isinstance(entry.get("supplied"), Mapping) else {}
        bits = [f"{_PAGE_NAMES.get(k, k)}：{v}" for k, v in sup.items() if v]
        if not sup.get("toc") and "目录导航栏代替" in (entry.get("reasons") or []):
            bits.insert(0, "目录：导航栏代替")  # a nav-bar deck has no TOC page; the bar on every page does its job
        return "S 类：母版自带的结构页不全，引擎补齐（" + ("；".join(bits) or "同色系借页 / 合成") + "）"
    reasons = [str(r) for r in entry.get("reasons") or []]
    detail = "；".join(_B_REASON_NOTES.get(r, r) for r in reasons) or "过渡页不全"
    if not int(needs.get("dividers") or 0) and needs.get("known"):
        return f"B 类（{detail}；这份大纲没有过渡页，不受影响）"
    return f"B 类：目录和封底原生，{detail}"


def rank_anchors(
    topic: str | None,
    mode: str,
    *,
    needs: Mapping[str, Any] | None = None,
    usage: Mapping[str, Any] | None = None,
    exclude: Mapping[str, str] | None = None,
    pool: Sequence[Mapping[str, Any]] | None = None,
    bank: Mapping[str, Any] | None = None,
    gates: bool = True,
    soft_flags: str = "exclude",
) -> list[dict[str, Any]]:
    """Every usable pool record of ``mode``, best first, with ``tier``, ``score``, ``recency`` and ``why``.

    ``exclude`` maps rel / code to a reason (blocked, measured unhealthy, broken package): those are left out, and
    so is every record the planner's own unnamed-anchor gates reject (``planner_gate_exclusions``; the local slide
    ``bank`` gives the measured deck, else the record's name / rel is checked against the audited lists) unless
    ``gates`` is False. ``soft_flags="rank"`` keeps records with only a quality flag (``planner_gate_split``) and
    ranks them ``SOFT_FLAG_PENALTY`` lower (after the clean ones of their topic tier) with the reason in ``why`` and
    ``flag`` (``templates suggest``: the agent judges the preview); the default ``"exclude"`` drops them (automatic
    pick). Deterministic for the same topic,
    needs and usage log."""
    needs = dict(needs or plan_needs(topic))
    if not needs.get("topic"):
        needs["topic"] = str(topic or "")
    rows = [dict(r) for r in (pool if pool is not None else load_anchor_pool(mode)) if r.get("mode") == mode]
    excl = {_norm_key(k) for k in (exclude or {})}
    flags: dict[str, str] = {}
    if gates:
        hard, soft = planner_gate_split(needs["topic"], mode, rows, bank, needs)
        excl |= {_norm_key(k) for k in hard}
        if soft_flags == "rank":
            flags = {_norm_key(k): v for k, v in soft.items()}
        else:
            excl |= {_norm_key(k) for k in soft}
    seed = str(topic or needs.get("topic") or needs.get("text") or "")
    dom = topic_domain(needs)
    tone = topic_tone(needs) if mode == "flagship_3d" else {"want": [], "avoid": [], "label": ""}
    out: list[dict[str, Any]] = []
    for r in rows:
        if {_norm_key(r.get("rel")), _norm_key(r.get("code"))} & excl:
            continue
        tier, t_pts, matched = _topic_match(r, needs)
        r = dict(_measured_fit(r, bank))
        f_pts, f_notes = _fit(r, needs)
        rec = pool_recency_penalty(str(r.get("name") or ""), usage)
        jitter = (topic_hash_int(seed, f"pool:{r['code']}") % 31) / 10.0
        tint = _scientific_tint(r) if mode == "scientific" else 0.0
        flag = flags.get(_norm_key(r.get("rel")))
        verdict = imagery_verdict(r, needs) if mode == "flagship_3d" else {"state": "ok", "reason": ""}
        neutralized = verdict["state"] == "neutralized"
        neutral_fit = mode == "flagship_3d" and (is_neutral(r) or neutralized) and bool(dom["generic"])
        if neutralized:
            # Its subject pictures come off: what is left is a plain layout, never a topic match ahead of real ones.
            tier = min(tier, 1)
        if dom.get("care"):
            matched = ["养老照护" if m == HEALTH else m for m in matched]
        if neutral_fit:
            tier = max(tier, 1)
            t_pts += NEUTRALIZED_BONUS if neutralized else NEUTRAL_BONUS
        party_behind = (
            mode == "flagship_3d" and "party" in deck_imagery(r)[0] and dom["public"] and not dom.get("party")
            and "红色/思政" not in dom["labels"]
        )
        tone_pts, tone_note = tone_fit(r, tone) if mode == "flagship_3d" else (0.0, "")
        if tone_pts < 0:
            # A look the topic / audience rules out (tech-flashy for leaders) is no topic match whatever a later
            # catalog label says (D016's 教育/公益 label on a training deck).
            tier = min(tier, 1)
        hl_val = r.get("health")
        health_pts = (
            5.0
            if (isinstance(hl_val, (int, float)) and float(hl_val) >= 96.0)
            else (-7.0 if (mode == "scientific" and hl_val is None) else 0.0)
        )
        score = (TIER_WEIGHT * tier + CLASS_BONUS.get(str(r.get("cls")), 0.0) + t_pts + f_pts + tone_pts + health_pts
                 - rec - tint + jitter)
        if party_behind:
            score -= PUBLIC_PARTY_PENALTY
            if tier == 0:  # a public-service topic: the red government look fits, behind the neutral decks
                tier = 1
                score += TIER_WEIGHT
        if flag:
            score -= SOFT_FLAG_PENALTY
        why = []
        if neutral_fit and neutralized:
            why.append(f"通用版式（{verdict['reason']}）")  # ``_order_notes`` adds where it ranks, true to the order
        elif neutral_fit and tier == 1 and not matched:
            why.append("通用风格，不带行业意象，适合没有行业限定的主题")
        elif tier == 2:
            why.append("主题对得上：" + "、".join(matched))
        elif tier == 1 and party_behind and not matched:
            why.append("红色党建风，公共服务主题能用")
        elif tier == 1:
            why.append("名称/简介沾边：" + "、".join(matched) if matched else "通用学术模板")
        else:
            why.append("主题不算贴，作为不同风格的补位")
        if tone_note:
            why.append(tone_note)
        why.append(_class_note(r, needs))
        why += f_notes
        if tint > 0:
            why.append("粉色调 / 带校徽的「学术答辩静」系列，规划器同样扣分")
        if party_behind:
            why.append("主题没点名党建，红色党建风扣分")
        if neutralized and not neutral_fit:
            why.append(verdict["reason"])
        if rec > 0:
            why.append("最近用过，排在后面")
        if flag:
            why.append(f"质量提示（{flag}），排在同档干净模板后面；看预览图再定")
            r["flag"] = flag
        if neutralized:
            r["imagery_state"] = "neutralized"
        if party_behind:
            r["_party_behind"] = True
        r.update(tier=tier, score=round(score, 2), recency=rec, why="；".join(why), neutral_fit=neutral_fit)
        if mode == "flagship_3d":
            r["tone_fit"] = round(tone_pts, 1)
        out.append(r)
    out.sort(key=lambda x: (-x["score"], x["code"]))
    _order_notes(out)
    return out


def _order_notes(ranked: list[dict[str, Any]]) -> None:
    """Order claims in ``why``, written only when the final ranking bears them out: a de-imaged deck (``neutralized``)
    or a party-red deck on a public topic says it ranks behind the truly neutral decks only when every truly neutral
    deck of the list is ahead of it; otherwise it says it is offered among them (recency, class and tone can reorder
    the bonuses)."""
    neutral_pos = [i for i, r in enumerate(ranked) if r.get("neutral_fit") and r.get("imagery_state") != "neutralized"
                   and not r.get("_party_behind")]
    for i, r in enumerate(ranked):
        party = bool(r.pop("_party_behind", False))
        if not (party or (r.get("neutral_fit") and r.get("imagery_state") == "neutralized")) or not neutral_pos:
            continue
        below = [str(ranked[j]["code"]) for j in neutral_pos if j > i]
        what = "通用模板" if party else "真正通用的模板"
        if not below:
            note = f"排在{what}后面"
        else:
            note = f"排在{what} {'、'.join(below[:3])}{' 等' if len(below) > 3 else ''} 前面（风格或类别更合适）"
        parts = str(r.get("why") or "").split("；")
        parts.insert(1 if parts else 0, note)
        r["why"] = "；".join(p for p in parts if p)


def _scientific_tint(entry: Mapping[str, Any]) -> float:
    from .scientific_bank import scientific_tint_penalty  # noqa: PLC0415

    pen = float(scientific_tint_penalty(dict(entry)))
    nm = f"{entry.get('name') or ''} {entry.get('rel') or ''}"
    if re.search(r"蕾丝|蝴蝶|花圈|卡通|可爱|萌宠|粉花", nm):
        pen += 28.0
    return pen


def _bank_deck(entry: Mapping[str, Any], bank: Mapping[str, Any] | None) -> dict[str, Any] | None:
    rel = bank_anchor_query(entry, bank) if bank else None
    if not rel:
        return None
    return next((dict(d) for d in (bank or {}).get("decks") or [] if isinstance(d, Mapping) and d.get("rel") == rel), None)


def planner_gate_split(
    topic: str | None,
    mode: str,
    pool: Iterable[Mapping[str, Any]] | None = None,
    bank: Mapping[str, Any] | None = None,
    needs: Mapping[str, Any] | None = None,
) -> tuple[dict[str, str], dict[str, str]]:
    """``({rel: reason} held, {rel: reason} quality flags)`` for pool records the planner would never pick as an
    unnamed anchor of ``topic``.

    Held for every caller: imagery the topic does not name (domain / heritage keywords judged on the file name, since
    a vault folder such as ``绿色-乡村振兴、科技`` mixes domains, and a screened main topic in ``_DOMAIN_TOPICS`` the
    topic does not name) and a cover whose text cannot be edited while editable ones exist (a preview cannot show
    it). Quality flags rank lower in ``templates suggest`` and are skipped by the
    automatic pick. A flag says where it comes from: ``旧审计`` when the record's name alone hits the v0.6.1 audited
    lists (made before the vault was cleaned), ``实测`` when only the local bank's measured deck fails."""
    rows = [r for r in (pool if pool is not None else load_anchor_pool(mode)) if r.get("mode") == mode]
    decks = [d for d in (bank or {}).get("decks") or [] if isinstance(d, Mapping)]
    hard: dict[str, str] = {}
    soft: dict[str, str] = {}
    topic_s = str(topic or "")
    if mode == "scientific":
        from .scientific_bank import unnamed_anchor_gate as sci_gate  # noqa: PLC0415

        editable = any(bool(d.get("cover_editable", True)) for d in decks)
        for r in rows:
            if not r.get("rel"):
                continue
            measured = _bank_deck(r, bank)
            deck = measured or dict(r)
            if editable and not deck.get("cover_editable", True):
                hard[str(r["rel"])] = "封面文字不可编辑"
                continue
            why = sci_gate(deck, topic_s)
            if why:
                listed = measured is None or sci_gate(dict(r), topic_s) is not None
                soft[str(r["rel"])] = f"{'旧审计' if listed else '实测'}：{why}"
        return hard, soft
    from .cool_bank import unnamed_anchor_quality_gate, unnamed_anchor_topic_gate  # noqa: PLC0415

    editable = any(bool(d.get("cover_editable")) for d in decks)
    imagery_needs = {**dict(needs or {}), "topic": topic_s}
    for r in rows:
        if not r.get("rel"):
            continue
        bare = {k: v for k, v in r.items() if k in ("name", "rel", "code")}
        measured = _bank_deck(r, bank)
        deck = measured or bare
        named = {**deck, "rel": str(deck.get("rel") or "").replace("\\", "/").rsplit("/", 1)[-1]}
        why = unnamed_anchor_topic_gate(named, topic_s)
        verdict = imagery_verdict(r, imagery_needs)
        tags = set(deck_imagery(r)[0])
        public_ok = (verdict["state"] == "ok" and bool(tags) and tags <= _PUBLIC_IMAGERY
                     and topic_domain(imagery_needs)["public"])
        # A reviewed subject tag (``rural:茶,饮品``: tea-garden pictures) the topic names: the review knows the subject
        # better than the folder name (「乡村振兴」 folder, tea topic).
        subject_ok = verdict["state"] == "ok" and any(
            ":" in t and any(w and w in topic_s for w in t.partition(":")[2].split(",")) for t in tags)
        if why and (verdict["state"] == "neutralized" or public_ok or subject_ok):
            # The name's domain (止血 / 医心) is the pictures the engine hides for this topic; or the reviewed imagery is
            # public-welfare / party only and the topic is public service (a red welfare deck in a 红旅非遗 folder for a
            # street-office report) whatever the folder name suggests. Industry imagery on a chip pitch keeps the gate.
            why = None
        if not why and verdict["state"] == "hold":
            why = verdict["reason"]
        if why:
            hard[str(r["rel"])] = why
            continue
        if verdict["state"] == "soft":
            soft[str(r["rel"])] = f"意象：{verdict['reason']}"
            continue
        if editable and "cover_editable" in deck and not deck.get("cover_editable"):
            hard[str(r["rel"])] = "封面文字不可编辑"
            continue
        why = unnamed_anchor_quality_gate(deck)
        if why:
            listed = measured is None or unnamed_anchor_quality_gate(bare) is not None
            soft[str(r["rel"])] = f"{'旧审计' if listed else '实测'}：{why}"
    return hard, soft


def planner_gate_exclusions(
    topic: str | None,
    mode: str,
    pool: Iterable[Mapping[str, Any]] | None = None,
    bank: Mapping[str, Any] | None = None,
) -> dict[str, str]:
    """``{rel: reason}`` for pool records the planner would never pick as an unnamed anchor of ``topic``, with the
    planner's own reason (``cool_bank.unnamed_anchor_gate`` / ``scientific_bank.unnamed_anchor_gate``: v0.6.1 dirty /
    tacky lists, cleanliness, mixed light interiors, domain clashes, non-editable covers). The measured deck of the
    local slide ``bank`` is checked when it lists the record, else the record itself (name / rel: the audited lists).
    ``rank_anchors`` uses ``planner_gate_split`` instead, which also lets ``templates suggest`` show quality flags."""
    rows = [r for r in (pool if pool is not None else load_anchor_pool(mode)) if r.get("mode") == mode]
    decks = [d for d in (bank or {}).get("decks") or [] if isinstance(d, Mapping)]
    out: dict[str, str] = {}
    if mode == "scientific":
        from .scientific_bank import unnamed_anchor_gate as sci_gate  # noqa: PLC0415

        editable = any(bool(d.get("cover_editable", True)) for d in decks)
        for r in rows:
            deck = _bank_deck(r, bank) or dict(r)
            why = sci_gate(deck, str(topic or ""), editable_cover_pool=editable)
            if why and r.get("rel"):
                out[str(r["rel"])] = why
        return out
    from .cool_bank import unnamed_anchor_gate as flag_gate  # noqa: PLC0415

    editable = any(bool(d.get("cover_editable")) for d in decks)
    for r in rows:
        deck = _bank_deck(r, bank) or {k: v for k, v in r.items() if k in ("name", "rel", "code")}
        why = flag_gate(deck, str(topic or ""), editable_cover_pool=editable)
        if why and r.get("rel"):
            out[str(r["rel"])] = why
    return out


def pool_recency_penalty(name: str, usage: Mapping[str, Any] | None) -> float:
    """Rotation penalty from the usage log: ``anchor_recency_penalty`` (45 for the last 4 anchors, then 32 / 18 / 6)
    when this very template was used; half of it when only another template of the same name stem was (a colour /
    numbered sibling: ``学术答辩静 (1)`` for ``学术答辩静 (10)``; the log keeps one entry per stem)."""
    if not usage or not name:
        return 0.0
    anchors = [a for a in usage.get("anchors") or [] if isinstance(a, Mapping)]
    stem = normalize_deck_stem(name)
    if any(str(a.get("name") or "") == name for a in anchors):
        # Rank this template's own last use: siblings sharing its stem must not count as it.
        own = [a if str(a.get("name") or "") == name or a.get("stem") != stem else {**a, "stem": ""} for a in anchors]
        return anchor_recency_penalty(name, {"anchors": own})
    return 0.5 * anchor_recency_penalty(name, {"anchors": anchors})


def pick_diverse(ranked: Sequence[Mapping[str, Any]], n: int) -> tuple[list[dict[str, Any]], bool]:
    """The first ``n`` of ``ranked`` whose look (``look_key``) and design (``design_stem``) differ; when the pool
    cannot fill ``n`` that way the best remaining ones are added and the flag is True. Clean records (no quality /
    imagery ``flag``) that fit the topic (tier 1+ or a neutral fit) come first, then clean ones that do not, then
    flagged ones: a second fitting clean deck of the same look beats a new look that does not fit."""
    chosen: list[dict[str, Any]] = []
    keys: set[tuple[str, ...]] = set()
    stems: set[str] = set()
    relaxed = False
    def fits(r: Mapping[str, Any]) -> bool:
        return int(r.get("tier") or 0) >= 1 or bool(r.get("neutral_fit"))

    clean_fit = [r for r in ranked if not r.get("flag") and fits(r)]
    clean_rest = [r for r in ranked if not r.get("flag") and not fits(r)]
    flagged = [r for r in ranked if r.get("flag")]
    for group, diverse in ((clean_fit, True), (clean_fit, False), (clean_rest, True), (clean_rest, False),
                           (flagged, True), (flagged, False)):
        for r in group:
            if len(chosen) >= n:
                break
            if any(c["code"] == r["code"] for c in chosen):
                continue
            k, s = look_key(r), design_stem(r)
            if diverse and (k in keys or s in stems):
                continue
            if k in keys or s in stems:
                relaxed = True
            chosen.append(dict(r))
            keys.add(k)
            stems.add(s)
    return chosen, relaxed


def _pick_line(c: Mapping[str, Any]) -> str:
    """One line on why ``c`` fits: its topic fit, its class and the one caveat worth knowing."""
    why = [w for w in str(c.get("why") or "").split("；") if w]
    fit = why[0] if why else ""
    cls = {"A": "目录/过渡页/封底都是母版原生", "S": "目录/封底由引擎用本模板补齐", "B": "目录/封底原生、过渡页要借用（借不到 assemble 会停下）"}.get(
        str(c.get("cls")), "")
    caveat = next((w for w in why[1:] if "标题位偏短" in w or "图片位偏多" in w or "没有原生" in w), "")
    tone = next((w for w in why[1:] if w.startswith("风格是")), "")
    if not tone and c.get("mode") == "flagship_3d":
        tone = f"风格是{tone_label(c)}"
    return "；".join(x for x in (fit, tone, cls, caveat) if x)


def _pick_fields(c: Mapping[str, Any]) -> dict[str, Any]:
    """What a pick / runner-up carries besides code and reason: class, tone, imagery and the vault preview sheet
    (``preview``: the pool path; ``templates suggest`` replaces it with the local file of the candidate)."""
    out: dict[str, Any] = {"code": c["code"], "name": c.get("name"), "class": c.get("cls"), "tone": tone_label(c)}
    if c.get("mode") == "flagship_3d":
        out["imagery"] = imagery_label(c)
    prev = c.get("preview") if isinstance(c.get("preview"), Mapping) else None
    out["preview"] = str(prev.get("path")) if prev and prev.get("path") else None
    return out


def decisive_pick(cands: Sequence[Mapping[str, Any]]) -> dict[str, Any] | None:
    """The one template to use (the best clean candidate; a flagged one only when nothing is clean) with a one-line
    reason naming its topic fit and tone, its class / tone / imagery / preview, and the runner-up, so a model can
    commit at once instead of browsing previews."""
    if not cands:
        return None
    best = next((c for c in cands if not c.get("flag")), cands[0])
    rest = [c for c in cands if c["code"] != best["code"]]
    runner = next((c for c in rest if not c.get("flag")), rest[0] if rest else None)
    out: dict[str, Any] = {**_pick_fields(best), "reason": _pick_line(best)}
    if best.get("flag"):
        out["caution"] = f"候选都带质量提示，这套最好：{best['flag']}"
    if runner:
        out["runner_up"] = {**_pick_fields(runner), "reason": _pick_line(runner)}
    return out


def suggest_anchors(
    topic: str | None,
    mode: str,
    *,
    needs: Mapping[str, Any] | None = None,
    usage: Mapping[str, Any] | None = None,
    exclude: Mapping[str, str] | None = None,
    n: int = 4,
    pool: Sequence[Mapping[str, Any]] | None = None,
    bank: Mapping[str, Any] | None = None,
) -> dict[str, Any]:
    """``n`` diverse candidates (A before B within a topic tier, recently used ones later): ``candidates``,
    ``diversity_relaxed`` and ``pool_size`` (records of the mode left after the held gates of
    ``planner_gate_split``; quality-flagged ones count, ranked lower)."""
    ranked = rank_anchors(
        topic, mode, needs=needs, usage=usage, exclude=exclude, pool=pool, bank=bank, soft_flags="rank",
    )
    chosen, relaxed = pick_diverse(ranked, max(1, int(n)))
    eff = dict(needs or plan_needs(topic))
    pick_from: Sequence[Mapping[str, Any]] = chosen
    if int(eff.get("dividers") or 0) > 0:
        # The outline has chapter dividers: the pick is a deck that has its own (class A / S) whenever one is on
        # the list; a class B pick stops assemble with exit 3 when no same-colour divider can be borrowed (r5_tea D077).
        own = [c for c in chosen if str(c.get("cls")) in ("A", "S")]
        pick_from = own + [c for c in chosen if c not in own] if own else chosen
    return {"candidates": chosen, "diversity_relaxed": relaxed, "pool_size": len(ranked), "pick": decisive_pick(pick_from)}


def auto_anchor(
    topic: str | None,
    mode: str,
    *,
    needs: Mapping[str, Any] | None = None,
    usage: Mapping[str, Any] | None = None,
    exclude: Mapping[str, str] | None = None,
    pool: Sequence[Mapping[str, Any]] | None = None,
    bank: Mapping[str, Any] | None = None,
) -> dict[str, Any] | None:
    """The anchor ``assemble`` uses when none is named: the best topic-matching class-A record (flagship: tier 2, a
    catalog topic matches; scientific: tier 1+, any academic deck kind) that passes the planner's own unnamed-anchor
    gates; class B only when the plan asks for no chapter divider. None when no proven anchor matches (the planner
    then picks by its own scoring). Rotates with the usage log like ``suggest_anchors``."""
    needs = dict(needs or plan_needs(topic))
    allowed = ("A",) if int(needs.get("dividers") or 0) > 0 or not needs.get("known") else ("A", "S", "B")
    min_tier = 1 if mode == "scientific" else 2
    for r in rank_anchors(topic, mode, needs=needs, usage=usage, exclude=exclude, pool=pool, bank=bank):
        if (r["tier"] >= min_tier or (r.get("neutral_fit") and mode == "flagship_3d")) and r.get("cls") in allowed:
            return r
    return None


def _plain_rel(rel: str) -> str:
    """A rel without vendor / colour tags in 【】 in its file name (vault cleaning renamed some files that way)."""
    folder, _, stem = _norm_key(rel).rpartition("/")
    return f"{folder}/{re.sub(r'【[^】]*】', '', stem).strip()}"


def bank_anchor_query(entry: Mapping[str, Any], bank: Mapping[str, Any] | None) -> str | None:
    """The rel of the slide-bank deck this pool record names (what the planners take as ``anchor_query``), or None
    when the local bank does not list it. An older cache may still carry a file under its pre-cleaning name
    (``【tag】name``): that deck is accepted when it is the only one matching."""
    decks = [d for d in (bank or {}).get("decks") or [] if isinstance(d, Mapping) and d.get("rel")]
    rel = _norm_key(entry.get("rel"))
    if not rel:
        return None
    hits = [d for d in decks if _norm_key(d.get("rel")) == rel]
    if not hits:
        plain = _plain_rel(rel)
        hits = [d for d in decks if _plain_rel(str(d.get("rel"))) == plain]
    return str(hits[0]["rel"]) if len(hits) == 1 else None


STOCK_PHOTO_MIN_AREA = 0.03  # share of the slide: smaller pictures are icons / badges, not the deck's subject photos


# Template pictures showing a subject although the deck's look carries none (D016: monitor mock-ups, heat-map /
# dashboard / gauge screenshots, code screenshots, a 5G badge, a globe): pool ``subject_pics`` = {tag: [[w, h], ...]},
# the media pixel sizes read off the deck's media sheet. A tag the topic does not name is hidden at rewrite whatever
# its size (``stock_imagery_plan`` -> ``only_px``); ``brand`` (the template's fictitious company logo) never fits.
SUBJECT_PIC_NAMES = {
    "tech": "科技大屏/监控截图配图（显示器、热力图、仪表盘、代码截图、5G 徽标、地球）",
    "brand": "模板自带的虚构品牌标",
}


def _subject_tag_named(tag: str, needs: Mapping[str, Any]) -> bool:
    if tag == "brand":
        return False
    dom = topic_domain(needs)
    if tag == "tech":
        topic = str(needs.get("topic") or "")
        return bool(dom.get("tech")) or any(w in topic for w in _DIGITAL_WORDS)
    return bool(IMAGERY_LABELS.get(tag, frozenset()) & dom.get("img_labels", dom["labels"]))


def subject_pic_sizes(entry: Mapping[str, Any], needs: Mapping[str, Any]) -> tuple[set[tuple[int, int]], list[str]]:
    """``({(w, h), ...}, [tag names])`` of the record's ``subject_pics`` whose tag the topic does not name."""
    raw = entry.get("subject_pics") if isinstance(entry.get("subject_pics"), Mapping) else {}
    sizes: set[tuple[int, int]] = set()
    names: list[str] = []
    for tag, items in raw.items():
        if _subject_tag_named(str(tag), needs):
            continue
        got = {(int(x[0]), int(x[1])) for x in items or [] if isinstance(x, (list, tuple)) and len(x) == 2}
        if got:
            sizes |= got
            names.append(SUBJECT_PIC_NAMES.get(str(tag), str(tag)))
    return sizes, names


def stock_imagery_plan(contract: Mapping[str, Any]) -> dict[str, Any] | None:
    """What the engine hides of the anchor's unreplaced template pictures for this contract (``rewrite`` / spec
    template), or None: ``{"reason", "only_px", "big_photos"}``. A pool deck marked ``imagery_slots`` whose imagery the
    topic does not name (state ``neutralized``) loses its big subject photos (``big_photos``: every content picture of
    3 %+ of the slide) plus its listed ``subject_pics`` the topic does not name (``only_px``, any size, e.g. a brand
    mark); any other deck with such ``subject_pics`` loses exactly those pictures (``big_photos`` False), the rest of
    its look stays."""
    entry, needs = _contract_pool_entry(contract)
    if not entry:
        return None
    sizes, names = subject_pic_sizes(entry, needs)
    if entry.get("imagery_slots"):
        v = imagery_verdict(entry, needs)
        if v["state"] == "neutralized":
            # Big subject photos come off; listed pictures (a fictitious brand mark of any size) as well.
            return {"reason": v["reason"], "only_px": frozenset(sizes) or None, "big_photos": True}
    if sizes:
        return {"reason": "、".join(names) + "：主题没有提到，没给图时引擎自动隐藏", "only_px": frozenset(sizes),
                "big_photos": False}
    return None


def _contract_pool_entry(contract: Mapping[str, Any]) -> tuple[dict[str, Any] | None, dict[str, Any]]:
    """The flagship pool record of the contract's anchor and the contract's needs (topic + outline)."""
    if not isinstance(contract, Mapping) or contract.get("custom_user_template"):
        return None, {}
    if str(contract.get("mode") or "flagship_3d") != "flagship_3d":
        return None, {}
    anchor = contract.get("anchor_deck")
    if isinstance(anchor, Mapping):
        keys = [((anchor.get("catalog") or {}).get("code") if isinstance(anchor.get("catalog"), Mapping) else None),
                anchor.get("rel"), anchor.get("name")]
    else:
        keys = [anchor]
    entry = None
    for k in keys:
        entry = pool_entry(str(k), "flagship_3d") if k else None
        if entry:
            break
    if not entry:
        return None, {}
    outline = contract.get("outline") if isinstance(contract.get("outline"), Mapping) else None
    try:
        needs = plan_needs(str(contract.get("topic") or ""), outline=outline)
    except Exception:  # noqa: BLE001 - an odd outline must not break the spec template
        needs = plan_needs(str(contract.get("topic") or ""))
    return entry, needs


def stock_imagery_hide_reason(contract: Mapping[str, Any]) -> str | None:
    """Why the engine hides the anchor's unreplaced subject photos for this contract (``rewrite`` / spec template), or
    None: the anchor is a pool deck marked ``imagery_slots`` whose imagery the contract's topic does not name (state
    ``neutralized``), so its medical / product / eco photos come off and the plain layouts stay; or a deck whose
    ``subject_pics`` the topic does not name (``stock_imagery_plan`` says which pictures)."""
    plan = stock_imagery_plan(contract)
    return plan["reason"] if plan else None


SCI_CODE_RE = re.compile(r"[Ss]\d{3}")


def resolve_anchor_query(
    query: str | None,
    mode: str,
    bank: Mapping[str, Any] | None = None,
    *,
    codes: Mapping[str, str] | None = None,
) -> str | None:
    """A scientific vault code (``S049``) in ``--anchor-query`` becomes the template's rel (the scientific planner
    matches names and rels only; flagship planners know D-codes themselves): the pool's record, a bank deck carrying
    that code, else ``codes`` (the vault manifest's code -> rel, which also covers templates outside the pool, such
    as ``templates list`` codes). Anything else, and a code none of them knows, is returned unchanged."""
    q = str(query or "").strip()
    if mode != "scientific" or not SCI_CODE_RE.fullmatch(q):
        return query
    hit = pool_entry(q, mode)
    if hit:
        return bank_anchor_query(hit, bank) or str(hit.get("rel") or query)
    for d in (bank or {}).get("decks") or []:
        if isinstance(d, Mapping) and str(d.get("code") or "").upper() == q.upper() and d.get("rel"):
            return str(d["rel"])
    rel = {str(k).upper(): str(v) for k, v in (codes or {}).items()}.get(q.upper())
    if rel:
        return bank_anchor_query({"rel": rel}, bank) or rel
    return query


# ---- local state: blocklist, measured health, broken packages ----------------------------------------------------

def local_exclusions(cache_dir: Path | None = None, pool: Iterable[Mapping[str, Any]] | None = None) -> dict[str, str]:
    """``{rel: reason}`` for pool templates this machine must not suggest: blocked by the user, measured below the
    health floor, or a package that failed to open."""
    from .scene_validator import HEALTH_FLOOR, _load_geometry_store, blocked_entry, load_template_blocklist  # noqa: PLC0415

    out: dict[str, str] = {}
    try:
        blocklist = load_template_blocklist(cache_dir)
    except Exception:  # noqa: BLE001
        blocklist = {}
    try:
        store = _load_geometry_store(cache_dir)
    except Exception:  # noqa: BLE001
        store = {}
    for r in pool if pool is not None else load_anchor_pool():
        rel = str(r.get("rel") or "")
        if not rel:
            continue
        hit = blocked_entry({"rel": rel, "name": r.get("name"), "title": ""}, blocklist) if blocklist else None
        if hit:
            out[rel] = f"已拉黑：{hit[1]}"
            continue
        ent = store.get(rel) if isinstance(store, dict) else None
        if isinstance(ent, dict):
            if ent.get("broken"):
                out[rel] = "模板包打不开"
                continue
            h = ent.get("health")
            if isinstance(h, dict) and isinstance(h.get("score"), (int, float)) and float(h["score"]) < HEALTH_FLOOR:
                out[rel] = f"实测健康分 {float(h['score']):.0f}"
    return out


# ---- previews ----------------------------------------------------------------------------------------------------

def ensure_preview(
    entry: Mapping[str, Any], cache_dir: Path | None = None, *, fetch: bool = True, download_template: bool = True,
    render: bool = True,
) -> dict[str, Any]:
    """A local preview image of the template: ``{"preview": path | None, "preview_source", "preview_note"}``.

    Flagship decks: the vault's preview sheet, downloaded once into the vault cache through ``MSCoolVault`` with the
    pool's sha256 and size checked (a cached copy is checked the same way). Scientific templates: the precomputed
    sheet at the pool-relative path (``previews/sci/Sxxx_sheet.jpg``) of the scientific dataset, checked the same
    way; when it is not there (not uploaded, offline) or a template has no preview record, the first
    ``PREVIEW_PAGES`` pages rendered into a sheet by the normal render path (PowerPoint or LibreOffice), kept in the
    cache. ``fetch=False`` only returns what is already cached. ``download_template=False`` renders only a template
    already on this machine (``templates suggest`` keeps its time budget: a whole template can take minutes to
    download) and marks the result ``template_not_local``; ``render=False`` stops before a render and marks the result
    ``needs_render`` (the caller checks that PowerPoint is free first). A failure leaves ``preview`` None and says why; the
    candidate stays usable."""
    prev = entry.get("preview") if isinstance(entry.get("preview"), Mapping) else None
    if prev and prev.get("path") and entry.get("mode") == "scientific":
        got = _scientific_vault_sheet(prev, cache_dir, fetch=fetch)
        if got.get("preview"):
            return got
        res = _rendered_sheet(entry, cache_dir, fetch=fetch, download_template=download_template, render=render)
        if got.get("preview_note") and not res.get("preview"):
            res["preview_note"] = f"{got['preview_note']}；{res.get('preview_note') or ''}".rstrip("；")
        return res
    if prev and prev.get("path"):
        from ..vault.connectors import MSCoolVault, compute_sha256  # noqa: PLC0415
        from .cool_bank import _resolve_ms_root  # noqa: PLC0415

        root = _resolve_ms_root(cache_dir)
        sha = str(prev.get("sha256") or "") or None
        size = int(prev["size"]) if prev.get("size") else None
        if not fetch:
            local = root / Path(*[x for x in str(prev["path"]).split("/") if x])
            ok = local.is_file() and (size is None or local.stat().st_size == size)
            if ok and (not sha or compute_sha256(local).lower() == sha.lower()):
                return {"preview": str(local.resolve()), "preview_source": "vault_sheet", "preview_note": ""}
            return {"preview": None, "preview_source": None, "preview_note": "预览图还没下载（去掉 --no-preview 会下载）"}
        try:
            path = MSCoolVault(cache_dir=root).fetch_file(
                str(prev["path"]), timeout=60, expected_sha256=sha, expected_size=size,
            )
            return {"preview": str(Path(path).resolve()), "preview_source": "vault_sheet", "preview_note": ""}
        except Exception as exc:  # noqa: BLE001 - offline / checksum: the candidate stays usable
            return {"preview": None, "preview_source": None, "preview_note": f"预览图下载失败（{_short(exc)}）"}
    return _rendered_sheet(entry, cache_dir, fetch=fetch, download_template=download_template, render=render)


def _scientific_vault_sheet(prev: Mapping[str, Any], cache_dir: Path | None, *, fetch: bool) -> dict[str, Any]:
    """The scientific dataset's precomputed sheet at ``prev["path"]`` (sha256 / size checked, cached copy first)."""
    from ..vault.connectors import HFScientificVault, compute_sha256  # noqa: PLC0415
    from .scientific_bank import _resolve_hf_root  # noqa: PLC0415

    root = Path(_resolve_hf_root(cache_dir))
    rel = str(prev["path"]).replace("\\", "/")
    sha = str(prev.get("sha256") or "").lower() or None
    size = int(prev["size"]) if prev.get("size") else None

    def _ok(p: Path) -> bool:
        return (p.is_file() and (size is None or p.stat().st_size == size)
                and (not sha or compute_sha256(p).lower() == sha))

    local = root / Path(*[x for x in rel.split("/") if x])
    if _ok(local):
        return {"preview": str(local.resolve()), "preview_source": "vault_sheet", "preview_note": ""}
    if not fetch:
        return {"preview": None, "preview_source": None, "preview_note": ""}
    try:
        path = Path(HFScientificVault(cache_dir=root).fetch_file(rel, timeout=60))
    except Exception as exc:  # noqa: BLE001 - not uploaded / offline: fall back to rendering
        return {"preview": None, "preview_source": None, "preview_note": f"库里预览图取不到（{_short(exc)}）"}
    if _ok(path):
        return {"preview": str(path.resolve()), "preview_source": "vault_sheet", "preview_note": ""}
    path.unlink(missing_ok=True)
    return {"preview": None, "preview_source": None, "preview_note": "库里预览图校验不符，已丢弃"}


def _short(exc: BaseException) -> str:
    code = getattr(exc, "code", None)
    msg = getattr(exc, "message", None) or str(exc)
    return f"{code}：{msg}"[:160] if code else f"{type(exc).__name__}：{msg}"[:160]


def _rendered_sheet(
    entry: Mapping[str, Any], cache_dir: Path | None, *, fetch: bool = True, download_template: bool = True,
    render: bool = True,
) -> dict[str, Any]:
    from .scientific_bank import _resolve_hf_root  # noqa: PLC0415

    rel = str(entry.get("rel") or "")
    if entry.get("mode") != "scientific" or not rel:
        return {"preview": None, "preview_source": None, "preview_note": "库里没有这套的预览图；组装后用 openppt render 看"}
    root = Path(_resolve_hf_root(cache_dir))
    sheet = root / "previews" / f"{entry['code']}_sheet.png"
    if sheet.is_file() and sheet.stat().st_size > 0:
        return {"preview": str(sheet.resolve()), "preview_source": "rendered", "preview_note": f"前 {PREVIEW_PAGES} 页渲染图"}
    if not fetch:
        return {"preview": None, "preview_source": None, "preview_note": "库里没有预览图（去掉 --no-preview 会渲染前几页）"}
    local = root / Path(*[p for p in rel.replace("\\", "/").split("/") if p])
    if not download_template and not (local.is_file() and local.stat().st_size > 0):
        return {"preview": None, "preview_source": None, "template_not_local": True,
                "preview_note": "模板还没下载到本机，这次没渲染预览"}
    if not render:
        return {"preview": None, "preview_source": None, "needs_render": True,
                "preview_note": f"要渲染前 {PREVIEW_PAGES} 页才有预览"}
    try:
        from ..critic.renderer import render_pptx_to_pngs  # noqa: PLC0415
        from ..vault.connectors import HFScientificVault  # noqa: PLC0415

        tpl = local if local.is_file() and local.stat().st_size > 0 else HFScientificVault(cache_dir=root).fetch_file(rel, timeout=120)
        with tempfile.TemporaryDirectory(prefix="openppt_preview_") as tmpd:
            res = render_pptx_to_pngs(Path(tpl), Path(tmpd), pages=list(range(1, PREVIEW_PAGES + 1)), write_overview=True)
            grid = res.get("overview_png")
            if not grid or not Path(grid).is_file():
                raise RuntimeError("渲染没有产出图片")
            sheet.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(grid, sheet)
        return {"preview": str(sheet.resolve()), "preview_source": "rendered", "preview_note": f"前 {PREVIEW_PAGES} 页渲染图"}
    except Exception as exc:  # noqa: BLE001 - no renderer / offline: say so, the candidate stays usable
        return {"preview": None, "preview_source": None, "preview_note": f"没有预览图，渲染前几页也失败了（{_short(exc)}）"}
