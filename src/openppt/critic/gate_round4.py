"""Round-4 delivery-gate checks: what the r3 judges saw at 3.5-5/10 while the engine scored 9-10.

Every item is ``{"slide", "code", "msg", "fix", ...}`` (review level) with a fix that names the slot, spec key or
command to change:

- ``template_sample_image_kept``: a template screenshot left in its device mockup, or a device frame whose screen
  picture was hidden (an empty monitor / phone), both byte-for-byte the template's media while the spec neither
  replaced, hid nor kept them on purpose (``"keep_pics": [i]``). Needs a filled spec: a raw template is all samples.
- ``title_truncated``: the cover's big title is half a word of the outline title (山野 for 山野茶事..., 分类 for
  ...垃圾分类...) or drops words from its middle (基于Transformer负荷预测 for 基于Transformer的短期电力负荷预测).
- ``text_wall``: a content page that is mostly small body text with no picture, chart or table.
- ``table_font_mixed``: table body cells shrunk one by one, so columns show different type sizes.
- ``text_spread``: a justified / distributed paragraph whose line holds a few characters stretched across the box
  (a long number or Latin token wrapped to the next line).
- ``parallel_size_mixed``: parallel items (same template box and size, in a row or column) at different type sizes.
- ``toc_order_mismatch``: the TOC lists the chapters in another order than the body.
"""
from __future__ import annotations

import math
from pathlib import Path
import re
from typing import Any

from lxml import etree as ET

from ..ooxml.package import Package
from .gate_round3 import (
    _A,
    _EMU,
    _P,
    _R,
    _SWAP_CMD,
    _TRANSITION,
    Box,
    _chapters,
    _char_units,
    _contract_slides,
    _int,
    _norm,
    _quote,
    _same_label,
    _scenes,
    _shape_name,
    _slot_cap,
    _slot_of,
    _spec_slides,
    _world,
    text_bodies,
    text_body,
)

_OVERLAY_ROLES = frozenset({"lighting_overlay", "backdrop_photo", "donor_backdrop_overlay"})


def _area(b: Box | list[float]) -> float:
    return max(0.0, float(b[2])) * max(0.0, float(b[3]))


def _inter(a: Box | list[float], b: Box | list[float]) -> float:
    ix = max(0.0, min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0]))
    iy = max(0.0, min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1]))
    return ix * iy


def _box(v: Any) -> Box | None:
    if isinstance(v, (list, tuple)) and len(v) == 4:
        try:
            return (float(v[0]), float(v[1]), float(v[2]), float(v[3]))
        except (TypeError, ValueError):
            return None
    return None


def _is_cjk(ch: str) -> bool:
    return 0x3400 <= ord(ch) <= 0x9FFF or 0xF900 <= ord(ch) <= 0xFAFF


def _slide_pt(pkg: Package) -> tuple[float, float]:
    cx, cy = pkg.slide_size_emu()
    return cx / _EMU, cy / _EMU


def _scene_of(scenes: dict[int, str], s_no: int, n: int) -> str:
    sc = scenes.get(s_no, "")
    if not sc and s_no == 1:
        return "cover"
    if not sc and s_no == n and n >= 3:
        return "closing"
    return sc


# ------------------------------------------------------------------------------- 1. template sample images kept


def _live_pics(pkg: Package, part: str) -> list[tuple[ET._Element, Box, str]]:
    rels = {r["id"]: r["resolved"] for r in pkg.relationships(part) if not r["external"]}
    out: list[tuple[ET._Element, Box, str]] = []
    for ln, el, bx in _world(pkg, part):
        if ln != "pic":
            continue
        bl = el.find(f".//{_A}blip")
        mp = rels.get(bl.get(f"{_R}embed", ""), "") if bl is not None else ""
        out.append((el, bx, str(mp or "")))
    return out


def _same_media(live_mp: str, tpl_mp: str, pkg: Package, tpl_parts: dict[str, bytes] | None) -> bool:
    """The live picture still shows the template's media: same part (its bytes equal the template deck's when that
    deck is at hand), or the engine's slimmed copy of it (``<stem>_slim.jpg``)."""
    if not live_mp or not tpl_mp:
        return False
    if live_mp == tpl_mp:
        if tpl_parts is not None and tpl_mp in tpl_parts and live_mp in pkg.parts:
            return tpl_parts[tpl_mp] == pkg.parts[live_mp]
        return True
    a = live_mp.rsplit("/", 1)[-1].rsplit(".", 1)[0]
    b = tpl_mp.rsplit("/", 1)[-1].rsplit(".", 1)[0]
    return re.sub(r"_slim(?:_\w+)?$", "", a) == b


def _box_match(a: Box, b: Box) -> float | None:
    """Distance score of a live box against a contract box (None: not the same picture)."""
    dc = math.hypot((a[0] + a[2] / 2) - (b[0] + b[2] / 2), (a[1] + a[3] / 2) - (b[1] + b[3] / 2))
    dsz = abs(a[2] - b[2]) + abs(a[3] - b[3])
    if dc <= 22.0 and dsz <= 56.0:
        return dc + dsz
    if _inter(a, b) >= 0.7 * max(1.0, min(_area(a), _area(b))) and dsz <= 0.3 * (b[2] + b[3]):
        return 60.0 + dc + dsz
    return None


def _template_parts(contract: dict[str, Any] | None) -> dict[str, bytes] | None:
    src = (contract or {}).get("source_pptx") if isinstance(contract, dict) else None
    if not isinstance(src, str) or not src or not Path(src).is_file():
        return None
    try:
        import zipfile

        with zipfile.ZipFile(src) as zf:
            return {n: zf.read(n) for n in zf.namelist() if n.startswith("ppt/media/")}
    except Exception:  # noqa: BLE001 - no template bytes: fall back to the media part names
        return None


def audit_template_sample_images(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """Template screenshots left in their device mockups, and device frames whose screen picture was hidden."""
    s_slides = _spec_slides(spec)
    if not s_slides or not isinstance(contract, dict) or contract.get("custom_user_template"):
        return []
    slides = pkg.slides()
    sw, sh = _slide_pt(pkg)
    slide_area = sw * sh
    c_slides = _contract_slides(contract)
    tpl_parts: dict[str, bytes] | None = None
    tpl_loaded = False
    items: list[dict[str, Any]] = []
    for s_no, part in enumerate(slides, start=1):
        c_sl = c_slides.get(s_no) or {}
        cpics = [p for p in c_sl.get("replaceable_pics") or [] if isinstance(p, dict) and _box(p.get("box_pt"))]
        if len(cpics) < 2:
            continue
        s_sl = s_slides.get(s_no) or {}
        pics_cfg = s_sl.get("pics") if isinstance(s_sl.get("pics"), dict) else {}
        keep_ok = {str(x) for x in (s_sl.get("keep_pics") or []) if str(x).strip()} | {
            str(k) for k, v in pics_cfg.items() if v == "keep" or (isinstance(v, dict) and v.get("keep"))
        }
        if not tpl_loaded:
            tpl_parts, tpl_loaded = _template_parts(contract), True
        live = _live_pics(pkg, part)
        state: dict[int, str] = {}
        # global assignment: same-media pairs first (a frame and the screen inside it overlap a lot), then by distance
        pairs: list[tuple[int, float, int, int, bool]] = []
        for p in cpics:
            pid, b = _int(p.get("pic_idx")), _box(p["box_pt"])
            if pid is None or b is None:
                continue
            state[pid] = "gone"
            for j, (_el, bx, mp) in enumerate(live):
                d = _box_match(bx, b)
                if d is not None:
                    same = _same_media(mp, str(p.get("media_part") or ""), pkg, tpl_parts)
                    pairs.append((0 if same else 1, d, pid, j, same))
        done_p: set[int] = set()
        used: set[int] = set()
        for _rank, _d, pid, j, same in sorted(pairs):
            if pid in done_p or j in used:
                continue
            done_p.add(pid)
            used.add(j)
            state[pid] = "kept" if same else "replaced"
        shots: list[tuple[int, int]] = []  # (screenshot, frame)
        empty_frames: list[tuple[int, int]] = []  # (frame, hidden screen)
        for f in cpics:
            fid, fb = _int(f.get("pic_idx")), _box(f["box_pt"])
            if fid is None or fb is None or state.get(fid) != "kept" or str(fid) in keep_ok:
                continue
            if str(f.get("role") or "") in _OVERLAY_ROLES or _area(fb) < 0.015 * slide_area or _area(fb) > 0.6 * slide_area:
                continue
            for sc in cpics:
                sid, sb = _int(sc.get("pic_idx")), _box(sc["box_pt"])
                if sid is None or sb is None or sid == fid or str(sc.get("role") or "") in _OVERLAY_ROLES:
                    continue
                ratio = _area(sb) / max(1.0, _area(fb))
                if _inter(sb, fb) < 0.85 * max(1.0, _area(sb)) or not 0.2 <= ratio <= 0.95:
                    continue
                aspect = sb[2] / max(1.0, sb[3])
                if min(sb[2], sb[3]) < 40.0 or not 0.4 <= aspect <= 2.6:
                    continue
                opaque = float(sc.get("alpha_frac") or 0.0) < 0.1
                if state.get(sid) == "kept" and opaque and str(sid) not in keep_ok:
                    shots.append((sid, fid))
                elif (
                    state.get(sid) == "gone"
                    and str(sc.get("role") or "") == "content_photo"
                    and float(f.get("alpha_frac") or 0.0) >= 0.3
                ):
                    empty_frames.append((fid, sid))
        if not shots and not empty_frames:
            continue
        fb_area = {int(_int(p.get("pic_idx")) or 0): _area(p["box_pt"]) for p in cpics if _int(p.get("pic_idx")) is not None}
        best_frame: dict[int, int] = {}
        for sid, fid in shots:  # a screen inside two overlapping mockups belongs to the smaller one
            if sid not in best_frame or fb_area.get(fid, 0.0) < fb_area.get(best_frame[sid], 0.0):
                best_frame[sid] = fid
        shots = sorted(best_frame.items())
        empty_frames = list(dict.fromkeys(empty_frames))
        found: list[str] = []
        fixes: list[str] = []
        if shots:
            ids = [s for s, _f in shots]
            frames = sorted({f for _s, f in shots})
            found.append(f"模板自带的截图/样图 {'、'.join(map(str, ids))} 还在设备样机 {'、'.join(map(str, frames))} 里")
            fixes.append(
                f"给 rewrite_spec 第{s_no}页 pics.{ids[0]}.src 写你自己的截图/照片路径（其余 {'、'.join(map(str, ids[1:]))} 同理）"
                if len(ids) > 1 else f"给 rewrite_spec 第{s_no}页 pics.{ids[0]}.src 写你自己的截图/照片路径"
            )
            fixes.append(f"没有图就把 {sorted(set(ids) | set(frames))} 都写进 hide_pics（截图和外框一起藏）")
        if empty_frames:
            frames = [f for f, _s in empty_frames]
            screens = [s for _f, s in empty_frames]
            found.append(f"屏幕图 {'、'.join(map(str, screens))} 藏掉后，设备外框 {'、'.join(map(str, frames))} 空着留在页上")
            fixes.append(
                f"给 pics.{screens[0]}.src 写一张真实截图/照片放回屏幕里，或把外框 {'、'.join(map(str, frames))} 也加进 hide_pics"
            )
        fixes.append("故意保留模板图就在这页写 \"keep_pics\": [序号]；版面因此空了就运行 " + _SWAP_CMD.format(s=s_no, scene="<本页 scene>"))
        items.append({
            "slide": s_no, "code": "template_sample_image_kept",
            "msg": f"第 {s_no} 页留着模板的样图：" + "；".join(found) + "，和本稿内容无关",
            "fix": "；".join(fixes),
            "pics": sorted({s for s, _f in shots} | {f for f, _s in empty_frames}),
        })
    return items


# ----------------------------------------------------------------------------------------- 2. cover title cut


def _outline_cover(contract: dict[str, Any] | None, spec_slide: dict[str, Any] | None) -> tuple[str, str]:
    ol = (spec_slide or {}).get("_outline") if isinstance(spec_slide, dict) else None
    if isinstance(ol, dict) and str(ol.get("title") or "").strip():
        return str(ol.get("title")).strip(), str(ol.get("subtitle") or "").strip()
    outline = (contract or {}).get("outline") if isinstance(contract, dict) else None
    for pg in (outline or {}).get("pages") or [] if isinstance(outline, dict) else []:
        if isinstance(pg, dict) and pg.get("scene") == "cover" and str(pg.get("title") or "").strip():
            return str(pg["title"]).strip(), str(pg.get("subtitle") or "").strip()
    return "", ""


def _squash(text: str) -> str:
    return re.sub(r"\s+", "", str(text or ""))


_WORD_GLUE = frozenset("的之与和及对在于为向从")


def _key_dropped(full: str, short: str) -> str:
    """The characters ``short`` drops from the middle of ``full`` when it is an in-order subsequence of it ('' when
    it is not one). Function words (的/之/与/和/及) and punctuation do not count."""
    f, s = full.lower(), short.lower()
    i = 0
    dropped: list[str] = []
    last_hit = -1
    for ch in f:
        if i < len(s) and ch == s[i]:
            i += 1
            last_hit = len(dropped)
            dropped.append("")
        else:
            dropped.append(ch)
    if i < len(s):
        return ""
    mid = "".join(dropped[: last_hit + 1]) if last_hit >= 0 else ""
    return re.sub(r"[的之与和及\W_]", "", mid)


def audit_cover_title(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """The cover's big title shows half a word of the outline title, or drops words from its middle."""
    slides = pkg.slides()
    if not slides or not isinstance(contract, dict):
        return []
    scenes = _scenes(contract, len(slides))
    cov = next((s for s in sorted(scenes) if scenes[s] == "cover"), 1)
    if not 1 <= cov <= len(slides):
        return []
    c_sl = _contract_slides(contract).get(cov) or {}
    s_sl = _spec_slides(spec).get(cov) or {}
    o_title, _o_sub = _outline_cover(contract, s_sl)
    full = _squash(o_title)
    if len(full) < 4:
        return []
    title_slots = {
        str(sl.get("slot_id")): sl for sl in c_sl.get("slots") or []
        if isinstance(sl, dict) and str(sl.get("role_hint") or "") in ("cover_title", "title") and sl.get("slot_id")
    }
    if not title_slots:
        return []
    # A split-character art title (one box per glyph: 山 / 野 / 茶 / 事) is one title: its followers read as the lead.
    lead_of: dict[str, str] = {}
    vertical: set[str] = set()
    for cl in c_sl.get("char_clusters") or []:
        if not isinstance(cl, dict) or not cl.get("lead_slot_id"):
            continue
        lead = str(cl["lead_slot_id"])
        for m in cl.get("member_slot_ids") or []:
            lead_of[str(m)] = lead
        if str(cl.get("orientation") or "") == "vertical":
            vertical.add(lead)
    parts: dict[str, list[tuple[str, float, Box]]] = {}
    for ln, el, bx in _world(pkg, slides[cov - 1]):
        if ln != "sp":
            continue
        sl = _slot_of(c_sl, _shape_name(el), bx)
        if sl is None:
            continue
        sid = lead_of.get(str(sl.get("slot_id")), str(sl.get("slot_id")))
        if sid not in title_slots:
            continue
        tb = text_body(el, bx)
        if tb is None or not _squash(tb.text):
            continue
        parts.setdefault(sid, []).append((_squash(tb.text), max(p for _b, p in tb.lines), bx))
    shown: list[tuple[str, float, Box, str]] = []  # (text, pt, box, slot)
    for sid, ps in parts.items():
        ps.sort(key=(lambda t: (t[2][1], t[2][0])) if sid in vertical else (lambda t: (t[2][0], t[2][1])))
        x0 = min(p[2][0] for p in ps)
        y0 = min(p[2][1] for p in ps)
        x1 = max(p[2][0] + p[2][2] for p in ps)
        y1 = max(p[2][1] + p[2][3] for p in ps)
        shown.append(("".join(p[0] for p in ps), max(p[1] for p in ps), (x0, y0, x1 - x0, y1 - y0), sid))
    if not shown:
        return []
    art = max(shown, key=lambda t: t[1])
    a = art[0]
    reading = "".join(t[0] for t in sorted(shown, key=lambda t: (round(t[2][1] / 12.0), t[2][0])))
    fl, al = full.lower(), a.lower()
    if fl == al or fl in reading.lower():
        return []
    shown_ids = {t[3] for t in shown}
    hidden_big = [
        sid for sid, sl in title_slots.items()
        if sid not in shown_ids and sid != art[3]
        and float(sl.get("max_pt") or 0.0) >= 0.35 * float((title_slots.get(art[3]) or {}).get("max_pt") or art[1])
    ]
    art_cap = _slot_cap(s_sl, art[3])
    problem = ""
    k = fl.find(al)
    if k >= 0 and sum(_char_units(ch) for ch in a) <= 6.0:
        # a word starts after a non-CJK character, a date unit after digits (2026年|垃圾分类) or a function word
        left_ok = k == 0 or not _is_cjk(full[k - 1]) or full[k - 1] in _WORD_GLUE or (
            full[k - 1] in "年月日" and k >= 2 and full[k - 2].isdigit()
        )
        end = k + len(a)
        right_ok = end >= len(full) or not _is_cjk(full[end]) or full[end] in _WORD_GLUE
        if not right_ok:
            # the next title line carries on from the art title (垃圾分类 / 工作汇报 for 垃圾分类工作推进情况汇报)
            rest = reading.lower()[len(al):] if reading.lower().startswith(al) else ""
            right_ok = len(rest) >= 2 and fl[end:].startswith(rest[:2])
        if not (left_ok and right_ok):
            run0, run1 = k, end
            while run0 > 0 and _is_cjk(full[run0 - 1]) and full[run0 - 1] not in _WORD_GLUE and not (
                full[run0 - 1] in "年月日" and run0 >= 2 and full[run0 - 2].isdigit()
            ):
                run0 -= 1
            while run1 < len(full) and _is_cjk(full[run1]) and full[run1] not in _WORD_GLUE and run1 - run0 < max(4, len(a) + 2):
                run1 += 1
            word = full[run0:run1]
            problem = (
                f"封面大字标题只显示「{a}」，是大纲标题「{_quote(o_title, 24)}」里「{_quote(word, 10)}」截下的半个词，"
                "看不出完整题目"
            )
    elif k < 0 and sum(_char_units(ch) for ch in a) >= 6.0:
        lost = _key_dropped(full, a)
        if len(lost) >= 2:
            problem = (
                f"封面标题「{_quote(a, 24)}」把大纲标题「{_quote(o_title, 28)}」中间的「{_quote(lost, 10)}」删掉了，"
                "题目意思变了"
            )
    if not problem:
        return []
    if hidden_big:
        problem += f"；第二行大字标题位 {'、'.join(hidden_big)} 被藏掉，版面只剩半个标题"
    cap_txt = f"（≤{art_cap}字）" if art_cap else ""
    other = [sid for sid in title_slots if sid != art[3]]
    other_caps = [f"{sid}（≤{_slot_cap(s_sl, sid)}字）" if _slot_cap(s_sl, sid) else sid for sid in other]
    fix = (
        f"走短名路线：rewrite_spec 第{cov}页 slots.{art[3]}{cap_txt} 写一个能单独成立的整词（主题/品牌短名，不拆词），"
        + (f"{'、'.join(other_caps)} 写标题其余部分（移出 hide_slots），" if other_caps else "")
        + "完整标题写进副标题位；整句放得下就直接写完整标题。"
        + f"标题位都太短就运行 {_SWAP_CMD.format(s=cov, scene='cover')} 换一张标题位更宽的封面"
    )
    return [{"slide": cov, "code": "title_truncated", "msg": f"第 {cov} 页{problem}", "fix": fix}]


# ------------------------------------------------------------------------------------------------- 3. text wall


def audit_text_wall(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """Content pages that are mostly small body text, with no picture, chart or table to break it up."""
    slides = pkg.slides()
    sw, sh = _slide_pt(pkg)
    k = sw / 960.0
    slide_area = sw * sh
    scenes = _scenes(contract, len(slides))
    c_slides = _contract_slides(contract)
    items: list[dict[str, Any]] = []
    for s_no, part in enumerate(slides, start=1):
        scene = _scene_of(scenes, s_no, len(slides))
        if scene in _TRANSITION:
            continue
        final = _world(pkg, part)
        overlay = [
            _box(p.get("box_pt")) for p in (c_slides.get(s_no) or {}).get("replaceable_pics") or []
            if isinstance(p, dict) and str(p.get("role") or "") in _OVERLAY_ROLES and _box(p.get("box_pt"))
        ]
        from .gate_checks import _fill_visible

        visual = 0.0
        for ln, el, bx in final:
            if ln == "graphicFrame":
                visual += _area(bx)
            elif ln == "pic" and _area(bx) < 0.6 * slide_area and not any(
                o and _inter(bx, o) >= 0.6 * max(1.0, _area(bx)) for o in overlay
            ):
                visual += _area(bx)
            elif ln == "sp" and 0.002 * slide_area <= _area(bx) <= 0.25 * slide_area and _fill_visible(el):
                # a vector diagram / icon / arrow (no sentence inside): a panel behind the text is no visual
                tb = text_body(el, bx)
                if tb is None or sum(_char_units(ch) for ch in tb.text if not ch.isspace()) <= 6:
                    visual += _area(bx)
        if visual >= 0.10 * slide_area:
            continue
        units = 0.0
        lines = 0
        pts: list[float] = []
        ink: list[Box] = []
        for tb in text_bodies(final):
            if tb.box[1] + tb.box[3] / 2.0 < 0.12 * sh or tb.box[1] > 0.94 * sh:
                continue
            small = [(b, p) for b, p in tb.lines if p <= 18.5 * k]  # body type, not headings
            if not small or len(small) < 0.6 * len(tb.lines):
                continue
            n_u = sum(_char_units(ch) for ch in tb.text if not ch.isspace())
            if n_u < 12:
                continue
            units += n_u
            lines += len(small)
            pts.extend(p for _b, p in small)
            ink.extend(b for b, _p in small)
        if units < 240 or lines < 7 or not ink:
            continue
        x0, y0 = min(b[0] for b in ink), min(b[1] for b in ink)
        x1, y1 = max(b[0] + b[2] for b in ink), max(b[1] + b[3] for b in ink)
        if (y1 - y0) < 0.45 * sh * 0.77 or (x1 - x0) < 0.45 * sw:
            continue
        avg_pt = sum(pts) / len(pts) / k
        items.append({
            "slide": s_no, "code": "text_wall",
            "msg": (
                f"第 {s_no} 页整页约 {round(units)} 字、{lines} 行正文（平均约 {avg_pt:.1f}pt）铺满版面，没有图、表或卡片分层，"
                "像一堵文字墙，会场读不完也看不清"
            ),
            "fix": (
                # (the spec's "notes" key is accepted but written nowhere: details go to another page)
                f"① 第{s_no}页只留 3–5 条要点、每条 ≤30 字，细节拆到下一页（大纲加一页）；"
                f"② 或运行 {_SWAP_CMD.format(s=s_no, scene=scene or '<本页 scene>')} 换成卡片/图示版式，一条要点一张卡；"
                "③ 有数据就改成图表（大纲 data），有图就放 images"
            ),
            "chars": round(units),
        })
    return items


# -------------------------------------------------------------------------------------------- 4. table fonts


def _cell_pt(tc: ET._Element) -> float | None:
    sizes = [int(r.get("sz")) / 100.0 for r in tc.iter(f"{_A}rPr") if (r.get("sz") or "").isdigit()]
    txt = "".join(t.text or "" for t in tc.iter(f"{_A}t")).strip()
    return max(sizes) if sizes and txt else None


def audit_table_fonts(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """Table body cells shrunk one by one: columns at different type sizes."""
    from .gate_checks import _table_index

    slides = pkg.slides()
    c_slides = _contract_slides(contract)
    items: list[dict[str, Any]] = []
    for s_no, part in enumerate(slides, start=1):
        order = 0
        for ln, el, bx in _world(pkg, part):
            if ln != "graphicFrame":
                continue
            tbl = el.find(f".//{_A}tbl")
            if tbl is None:
                continue
            rows = tbl.findall(f"{_A}tr")
            idx = _table_index(c_slides.get(s_no) or {}, bx, order)
            order += 1
            if len(rows) < 3:
                continue
            def _row_texts(tr: ET._Element) -> list[str]:
                return [t for t in ("".join(x.text or "" for x in tc.iter(f"{_A}t")).strip() for tc in tr.findall(f"{_A}tc")) if t]

            # header rows (a merged title row sits above the column heads) and a 合计 / total row are styled apart
            head = 2 if len(_row_texts(rows[0])) <= 1 else 1
            last = _row_texts(rows[-1])
            tail = 1 if last and re.match(r"(合\s*计|总\s*计|小\s*计|total|sum)", last[0], re.IGNORECASE) else 0
            cells: list[tuple[int, int, float, str]] = []
            for r_i, tr in enumerate(rows[head:len(rows) - tail], start=head):
                for c_i, tc in enumerate(tr.findall(f"{_A}tc")):
                    pt = _cell_pt(tc)
                    if pt is not None:
                        cells.append((r_i, c_i, pt, "".join(t.text or "" for t in tc.iter(f"{_A}t")).strip()))
            if len(cells) < 4:
                continue
            sizes = [c[2] for c in cells]
            modal = max(set(round(s * 2) / 2 for s in sizes), key=lambda v: sum(1 for s in sizes if abs(s - v) < 0.3))
            # a row set at one size of its own (a header row under a merged title, a bold 合计 row) is styling
            styled = {
                r for r in {c[0] for c in cells}
                if len(row := [c[2] for c in cells if c[0] == r]) >= 1
                and max(row) - min(row) < 0.3 and abs(row[0] - modal) >= 1.5
            }
            off = [c for c in cells if abs(c[2] - modal) >= 1.5 and c[0] not in styled]
            if len(off) < 2 or max(sizes) - min(sizes) < 1.5:
                continue
            shrunk = sum(1 for c in off if c[2] < modal) >= len(off) / 2.0
            cols = sorted({c[1] + 1 for c in off})
            longest = max(off, key=lambda c: len(c[3]))
            items.append({
                "slide": s_no, "code": "table_font_mixed",
                "msg": (
                    f"第 {s_no} 页表格 {idx} 有 {len(off)} 格被单独{'缩小' if shrunk else '放大'}（第 {'、'.join(map(str, cols))} 列，"
                    f"{min(c[2] for c in off):.1f}–{max(c[2] for c in off):.1f}pt，其余 {modal:.1f}pt），各列字号不一致"
                ),
                "fix": (
                    f"rewrite_spec 第{s_no}页 tables.{idx}.cells 里把被缩小的格子写短（如「{_quote(longest[3], 12)}」压到 "
                    f"≤{max(2, len(longest[3]) * 2 // 3)} 字，单位挪进表头），全表就回到同一字号；放不下就删一列或拆成两张表"
                ),
            })
    return items


# ------------------------------------------------------------------------------------- 5. justified text spread


_TOKEN_RE = re.compile(r"[A-Za-z0-9.,:;%/+\-–—_@#&$€¥￥()（）]+|\s+|.", re.DOTALL)


def _break_lines(text: str, pt: float, avail: float) -> list[float]:
    """Natural widths of the lines a paragraph wraps into (CJK breaks anywhere, Latin / number runs never)."""
    lines: list[float] = []
    cur = 0.0
    for tok in _TOKEN_RE.findall(text):
        w = sum(_char_units(ch) for ch in tok) * pt
        if tok.isspace():
            cur += w if cur > 0 else 0.0
            continue
        if cur > 0 and cur + w > avail + 0.5:
            lines.append(cur)
            cur = 0.0
        cur += w
    if cur > 0:
        lines.append(cur)
    return lines


def audit_text_spread(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """Justified / distributed paragraphs whose lines hold a few characters stretched across the box."""
    slides = pkg.slides()
    c_slides = _contract_slides(contract)
    items: list[dict[str, Any]] = []
    for s_no, part in enumerate(slides, start=1):
        hits: list[tuple[str, str | None, float]] = []
        for ln, el, bx in _world(pkg, part):
            if ln != "sp":
                continue
            tx = el.find(f"{_P}txBody")
            if tx is None:
                continue
            body = tx.find(f"{_A}bodyPr")
            if body is not None and (str(body.get("vert") or "horz") not in ("horz", "") or body.get("wrap") == "none"):
                continue
            xf = el.find(f"{_P}spPr/{_A}xfrm")
            if xf is not None and (_int(xf.get("rot")) or 0) % 21600000:
                continue
            ins = lambda key, d: (_int(body.get(key)) / _EMU if body is not None and _int(body.get(key)) is not None else d)  # noqa: E731
            avail = bx[2] - ins("lIns", 7.2) - ins("rIns", 7.2)
            na = body.find(f"{_A}normAutofit") if body is not None else None
            scale = max(0.25, min(1.0, (_int(na.get("fontScale")) or 100000) / 100000.0)) if na is not None else 1.0
            if avail < 30:
                continue
            for p in tx.findall(f"{_A}p"):
                ppr = p.find(f"{_A}pPr")
                algn = str(ppr.get("algn") or "") if ppr is not None else ""
                if algn not in ("just", "dist", "thaiDist", "justLow"):
                    continue
                text = "".join(t.text or "" for t in p.iter(f"{_A}t"))
                if len(_norm(text)) < 4:
                    continue
                pts = [int(r.get("sz")) / 100.0 for r in p.iter(f"{_A}rPr") if (r.get("sz") or "").isdigit()]
                pt = (max(pts) if pts else 18.0) * scale
                lim = 0.5 if algn in ("dist", "thaiDist") else 0.62
                worst = 0.0
                # the estimate at the em width and at a 10% narrower face (display / condensed fonts): a line that
                # only spills under the em estimate is a font-width guess, not a stretched paragraph
                for f in (1.0, 0.9):
                    widths = _break_lines(text, pt * f, avail)
                    stretched = widths if algn in ("dist", "thaiDist") else widths[:-1]
                    worst = max(worst, min((w / avail for w in stretched), default=1.0))
                if worst < lim:
                    sl = _slot_of(c_slides.get(s_no), _shape_name(el), bx)
                    hits.append((text, str(sl.get("slot_id")) if sl and sl.get("slot_id") else None, worst))
        if not hits:
            continue
        txt, sid, worst = min(hits, key=lambda h: h[2])
        where = f"slots.{sid}" if sid else f"写着「{_quote(txt, 10)}」的槽位"
        items.append({
            "slide": s_no, "code": "text_spread",
            "msg": (
                f"第 {s_no} 页 {len(hits)} 段两端/分散对齐的文字被拉散（如「{_quote(txt, 16)}」一行只占约 "
                f"{round(worst * 100)}% 宽，字距被撑大）"
            ),
            "fix": (
                f"rewrite_spec 第{s_no}页 {where}：长数字/英文串（如「0.98/2.98/6.98万」）前加换行 \\n 让它单独起一行，"
                "或把这句改短成一行放得下；每段只写一条短句"
            ),
        })
    return items


# ------------------------------------------------------------------------------------- 6. parallel items sizes


def audit_parallel_sizes(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """Parallel items (same template box and size, in one row or column) shown at different type sizes."""
    slides = pkg.slides()
    c_slides = _contract_slides(contract)
    s_slides = _spec_slides(spec)
    items: list[dict[str, Any]] = []
    for s_no, part in enumerate(slides, start=1):
        c_sl = c_slides.get(s_no)
        if not isinstance(c_sl, dict):
            continue
        shown: list[tuple[dict[str, Any], float, str, Box]] = []
        for ln, el, bx in _world(pkg, part):
            if ln != "sp":
                continue
            sl = _slot_of(c_sl, _shape_name(el), bx)
            if sl is None or not sl.get("max_pt") or str(sl.get("role_hint") or "") in ("nav_tab", "footer"):
                continue
            tb = text_body(el, bx)
            if tb is None or sum(_char_units(ch) for ch in tb.text if not ch.isspace()) > 16 or "\n" in tb.text.strip():
                continue
            shown.append((sl, max(p for _b, p in tb.lines), tb.text.strip(), bx))
        groups: list[list[tuple[dict[str, Any], float, str, Box]]] = []
        for ent in shown:
            sl, _pt, _t, bx = ent
            for g in groups:
                gs, _gp, _gt, gb = g[0]
                if (
                    abs(float(gs.get("max_pt") or 0) - float(sl.get("max_pt") or 0)) < 0.6
                    and abs(gb[2] - bx[2]) <= 0.1 * max(gb[2], bx[2]) + 2.0
                    and abs(gb[3] - bx[3]) <= 0.1 * max(gb[3], bx[3]) + 2.0
                    and any(abs(m[3][1] - bx[1]) <= 6.0 or abs(m[3][0] - bx[0]) <= 6.0 for m in g)
                ):
                    g.append(ent)
                    break
            else:
                groups.append([ent])
        worst: tuple[list[tuple[dict[str, Any], float, str, Box]], float] | None = None
        for g in groups:
            if len(g) < 3:
                continue
            big = max(e[1] for e in g)
            small = min(e[1] for e in g)
            if big / max(1.0, small) >= 1.18 and big - small >= 2.0 and (worst is None or big / small > worst[1]):
                worst = (g, big / small)
        if worst is None:
            continue
        g = worst[0]
        big = max(e[1] for e in g)
        shrunk = [e for e in g if e[1] <= big / 1.12]
        s_sl = s_slides.get(s_no)
        demo = shrunk[0]
        sid = str(demo[0].get("slot_id") or "")
        cap = _slot_cap(s_sl, sid)
        items.append({
            "slide": s_no, "code": "parallel_size_mixed",
            "msg": (
                f"第 {s_no} 页 {len(g)} 个并列条目字号不一（{min(e[1] for e in g):.1f}–{big:.1f}pt）："
                + "、".join(f"「{_quote(e[2], 8)}」{e[1]:.1f}pt" for e in shrunk[:3]) + " 被单独缩小"
            ),
            "fix": (
                f"rewrite_spec 第{s_no}页把被缩小的并列项写短，和其他项一样长"
                + (f"（slots.{sid} ≤{cap}字）" if sid and cap else (f"（slots.{sid}）" if sid else ""))
                + "，单位/说明挪到下方小字槽；并列项不要单独写 sz"
            ),
        })
    return items


# ---------------------------------------------------------------------------------------- 7. TOC order vs body


def audit_toc_order(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """The TOC page lists the chapters in another order than the body (the outline's chapter order)."""
    chapters = _chapters(contract)
    plan = (contract or {}).get("chapter_plan") if isinstance(contract, dict) else None
    if len(chapters) < 3 or not isinstance(plan, list):
        return []
    slides = pkg.slides()
    c_slides = _contract_slides(contract)
    toc_s = next((_int(e.get("toc_slide")) for e in plan if isinstance(e, dict) and _int(e.get("toc_slide"))), None)
    if not toc_s or not 1 <= toc_s <= len(slides):
        return []
    c_sl = c_slides.get(toc_s) or {}
    entries: list[tuple[Box, str, str]] = []
    want_ids = {str(e.get("toc_slot_id")) for e in plan if isinstance(e, dict) and e.get("toc_slot_id")}
    for ln, el, bx in _world(pkg, slides[toc_s - 1]):
        if ln != "sp":
            continue
        sl = _slot_of(c_sl, _shape_name(el), bx)
        if sl is None or str(sl.get("slot_id")) not in want_ids:
            continue
        tb = text_body(el, bx)
        if tb is not None and _norm(tb.text):
            entries.append((bx, tb.text.strip(), str(sl.get("slot_id"))))
    if len(entries) < 3:
        return []
    # reading order of the numbered entries: the TOC number next to each entry, else top-to-bottom / left-to-right
    num_of: dict[str, int] = {}
    nums = {str(e.get("toc_num_slot_id")): str(e.get("toc_slot_id")) for e in plan if isinstance(e, dict)}
    for ln, el, bx in _world(pkg, slides[toc_s - 1]):
        sl = _slot_of(c_sl, _shape_name(el), bx) if ln == "sp" else None
        if sl is None or str(sl.get("slot_id")) not in nums:
            continue
        tb = text_body(el, bx)
        m = re.search(r"\d+", tb.text) if tb is not None else None
        if m:
            num_of[nums[str(sl.get("slot_id"))]] = int(m.group(0))
    if len(num_of) >= len(entries) - 1:
        ordered = sorted(entries, key=lambda e: (num_of.get(e[2], 99), e[0][1], e[0][0]))
    else:
        ordered = sorted(entries, key=lambda e: (round(e[0][1] / 30.0), e[0][0]))
    got: list[int] = []
    for _b, txt, _sid in ordered:
        k = next((i for i, n in enumerate(chapters, start=1) if _same_label(txt, n)), None)
        if k is None:
            return []
        got.append(k)
    if got == sorted(got) or len(set(got)) != len(got):
        return []
    fix_parts = [f"目录第 {pos} 项（slots.{sid}）写「{chapters[pos - 1]}」" for pos, (_b, _t, sid) in enumerate(ordered, start=1)
                 if pos <= len(chapters) and got[pos - 1] != pos]
    return [{
        "slide": toc_s, "code": "toc_order_mismatch",
        "msg": (
            f"第 {toc_s} 页目录的章节顺序是 " + " / ".join(f"「{t}」" for _b, t, _s in ordered)
            + "，正文按「" + " / ".join(chapters) + "」的顺序讲，读者对不上"
        ),
        "fix": "按大纲章序重写目录：" + "；".join(fix_parts[:6]) + "（或调整大纲 chapters 的顺序后重新 assemble）",
    }]


# --------------------------------------------------------------------------------------------- orchestrator


# ---------------------------------------------------------------------- 8. most of a page's content slots hidden

# fillable content slots (titles, nav, TOC entries, section numbers and cover/closing meta are judged elsewhere)
_FILL_ROLES = frozenset({"card_title", "card_body", "single_char", "kpi_value", "slide_kicker"})
HIDDEN_SHARE_MIN = 0.6
HIDDEN_MIN = 5


def audit_hidden_slots(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """A content page whose spec hides most of the template's content slots: the matrix lines, step frames and
    circle diagrams stay on the page with nothing in them (r3_waste P6-P9: 10 of 16 slots hidden, judges: '中间空洞，
    阶段只有标题，没有内容'). The render-based empty_area check misses it on a busy backdrop."""
    slides = pkg.slides()
    if not isinstance(contract, dict) or len(contract.get("slides") or []) != len(slides):
        return []  # slide numbers no longer line up with the contract / spec
    scenes = _scenes(contract, len(slides))
    c_slides = _contract_slides(contract)
    s_slides = _spec_slides(spec)
    items: list[dict[str, Any]] = []
    for s_no in range(1, len(slides) + 1):
        scene = _scene_of(scenes, s_no, len(slides))
        sp = s_slides.get(s_no)
        if scene in _TRANSITION or not isinstance(sp, dict):
            continue
        hide = {str(x) for x in sp.get("hide_slots") or []}
        c_sl = c_slides.get(s_no) or {}
        chart_boxes = [
            ch["box_pt"] for ch in c_sl.get("charts") or []
            if isinstance(ch, dict) and isinstance(ch.get("box_pt"), (list, tuple)) and len(ch["box_pt"]) == 4
        ]

        def _on_chart(slot: dict[str, Any]) -> bool:
            # the template's own labels around its chart (19% / 药店服务 by a donut) go with the old data, and the
            # engine's spec_template hides them itself (r7_clinic S06): no empty frame is left behind
            b = slot.get("box_pt")
            if not (isinstance(b, (list, tuple)) and len(b) == 4):
                return False
            cx, cy = float(b[0]) + float(b[2]) / 2.0, float(b[1]) + float(b[3]) / 2.0
            return any(cb[0] <= cx <= cb[0] + cb[2] and cb[1] <= cy <= cb[1] + cb[3] for cb in chart_boxes)

        slots = [
            x for x in c_sl.get("slots") or []
            if isinstance(x, dict) and str(x.get("role_hint") or x.get("role") or "") in _FILL_ROLES and x.get("slot_id")
            and not _on_chart(x)
        ]
        hidden = [x for x in slots if str(x["slot_id"]) in hide]
        if len(hidden) < HIDDEN_MIN or len(hidden) < HIDDEN_SHARE_MIN * len(slots):
            continue
        ids = [str(x["slot_id"]) for x in hidden]
        items.append({
            "slide": s_no, "code": "slots_mostly_hidden",
            "msg": (
                f"第 {s_no} 页模板有 {len(slots)} 个内容位，spec 隐藏了 {len(hidden)} 个（{'、'.join(ids[:6])}"
                f"{'…' if len(ids) > 6 else ''}），表格线、步骤框、圆环这些空架子还在页上，看起来是没做完的页"
            ),
            "fix": (
                f"二选一：① 运行 {_SWAP_CMD.format(s=s_no, scene=scene or '<本页 scene>')} 换成内容位和要点数差不多的版式，"
                f"再按输出的 new_slide_spec_template 重填这页；② 把大纲这页的要点写进这些槽位（移出 hide_slots，每槽照字数上限写）"
            ),
            "hidden_slots": ids,
        })
    return items


# ------------------------------------------------------------------------------------------ 9. placeholder art


def audit_placeholder_art(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """A grey person silhouette / "photo here" glyph still standing where a picture belongs."""
    from .placeholder_art import is_placeholder_art

    s_slides = _spec_slides(spec)
    if not s_slides:
        return []  # a raw template (no rewrite spec) shows its photo placeholders by design
    slides = pkg.slides()
    sw, sh = _slide_pt(pkg)
    c_slides = _contract_slides(contract) if isinstance(contract, dict) else {}
    verdict: dict[str, bool] = {}
    items: list[dict[str, Any]] = []
    for s_no, part in enumerate(slides, start=1):
        s_sl = s_slides.get(s_no) or {}
        keep_ok = {str(x) for x in (s_sl.get("keep_pics") or [])}
        cpics = [
            p for p in (c_slides.get(s_no) or {}).get("replaceable_pics") or []
            if isinstance(p, dict) and _box(p.get("box_pt")) and _int(p.get("pic_idx")) is not None
        ]
        found: list[str] = []
        for el, bx, mp in _live_pics(pkg, part):
            if not mp or not 0.015 * sw * sh <= _area(bx) <= 0.6 * sw * sh or mp not in pkg.parts:
                continue
            if el.find(f".//{_A}tile") is not None:
                continue  # a tiled grey texture is a backdrop, not a photo placeholder
            if mp not in verdict:
                verdict[mp] = is_placeholder_art(pkg.parts[mp])
            if not verdict[mp]:
                continue
            best = min(
                ((d, _int(p["pic_idx"])) for p in cpics if (d := _box_match(bx, _box(p["box_pt"]))) is not None),
                default=None,
            )
            pid = str(best[1]) if best else ""
            if pid and pid in keep_ok:
                continue
            found.append(pid)
        if not found:
            continue
        ids = [x for x in found if x]
        where = f"图片位 {'、'.join(ids)}" if ids else "图片位"
        items.append({
            "slide": s_no,
            "code": "placeholder_image_kept",
            "msg": f"第 {s_no} 页{where}还是灰色人像剪影/「照片占位」示意图，像没做完的草稿",
            "fix": (
                f"rewrite_spec 第{s_no}页 pics.{ids[0] if ids else '<序号>'} 填一张图（matplotlib 画的图表/示意图，或用户给的照片）；"
                f"没有合适的图就把序号放进 hide_pics，再看渲染图那块空出来的地方要不要换页"
                f"（{_SWAP_CMD.format(s=s_no, scene='<同场景>')}）"
            ),
        })
    return items


_WIDE_SCRIPT_TOKENS = ("演示", "行楷", "手书", "春风", "夏行", "毛笔", "书法", "草书")


def _ink_factor(el: ET._Element) -> float:
    """Script / brush faces (演示夏行楷, 演示新手书) draw about 1.2 em a character, not the 1.0 em text_body assumes."""
    for tag in ("ea", "latin"):
        for f in el.iter(f"{_A}{tag}"):
            face = str(f.get("typeface") or "")
            if any(t in face for t in _WIDE_SCRIPT_TOKENS):
                return 1.2
    return 1.0


def _scaled_lines(tb: Any) -> list[tuple[Box, float]]:
    f = _ink_factor(tb.el)
    if f == 1.0:
        return list(tb.lines)
    bx = tb.box
    out: list[tuple[Box, float]] = []
    for (x, y, w, h), pt in tb.lines:
        nw = w * f
        if abs((x + w) - (bx[0] + bx[2])) < abs(x - bx[0]) and abs((x + w / 2) - (bx[0] + bx[2] / 2)) > 2.0:
            nx = x + w - nw  # right-aligned line grows to the left
        elif abs((x + w / 2) - (bx[0] + bx[2] / 2)) <= 2.0 and abs(x - bx[0]) > 8.0:
            nx = x - (nw - w) / 2  # centred
        else:
            nx = x
        out.append(((nx, y, nw, h), pt))
    return out


def audit_text_collision(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """Two texts printed on top of each other: a header title running into its subtitle (r6_waste S04: 「推进概况」 in
    演示夏行楷 over 「四项基础机制…」), a long figure line over its neighbour. At least about one character of the smaller
    text must sit under the other's glyphs; the same text stacked (shadow copy), faded texts and a giant number
    behind small text (2.6x the size) are designs, not collisions."""
    if not _spec_slides(spec):
        return []  # a raw template: its overlaps are the designer's
    items: list[dict[str, Any]] = []
    sw_, sh_ = _slide_pt(pkg)
    sw_sh = sw_ * sh_
    for s_no, part in enumerate(pkg.slides(), start=1):
        bodies = [tb for tb in text_bodies(_world(pkg, part)) if tb.opacity >= 0.5]
        lines = [_scaled_lines(tb) for tb in bodies]
        pairs: list[tuple[str, str]] = []
        for i in range(len(bodies)):
            for j in range(i + 1, len(bodies)):
                a, b = bodies[i], bodies[j]
                if _norm(a.text) == _norm(b.text) or not _norm(a.text) or not _norm(b.text):
                    continue
                pa = max(pt for _l, pt in lines[i])
                pb = max(pt for _l, pt in lines[j])
                if max(pa, pb) > 2.6 * min(pa, pb):
                    continue
                hit = False
                for la, pta in lines[i]:
                    for lb, ptb in lines[j]:
                        ix = min(la[0] + la[2], lb[0] + lb[2]) - max(la[0], lb[0])
                        iy = min(la[1] + la[3], lb[1] + lb[3]) - max(la[1], lb[1])
                        small = min(pta, ptb)
                        if ix >= 0.8 * small and iy >= 0.4 * min(la[3], lb[3]):
                            hit = True
                            break
                    if hit:
                        break
                if hit:
                    pairs.append((a.text.replace("\n", " ")[:12], b.text.replace("\n", " ")[:12]))
        # text over a picture the spec filled (the engine names it openppt_rw_*): a matplotlib figure under a
        # template caption / figure line (r6_waste S05: 「资源化33.8/37.9…」 printed across the bars)
        rw_pics = [bx for _el, bx, mp in _live_pics(pkg, part) if mp.rsplit("/", 1)[-1].startswith("openppt_rw")]
        world = _world(pkg, part) if rw_pics else []
        chips = [
            bx for ln, el, bx in world
            if ln == "sp" and (sp_pr := el.find(f"{_P}spPr")) is not None
            and (sp_pr.find(f"{_A}solidFill") is not None or sp_pr.find(f"{_A}gradFill") is not None)
        ]
        for k, tb in enumerate(bodies if rw_pics else []):
            # a caption chip (its own backing, or a filled shape right under it) reads on any picture
            # (r2_yanglao S8: 「专业力量不足」 on a rounded label over the illustration)
            cx_t = tb.block[0] + tb.block[2] / 2.0 if tb.block else tb.box[0] + tb.box[2] / 2.0
            cy_t = tb.block[1] + tb.block[3] / 2.0 if tb.block else tb.box[1] + tb.box[3] / 2.0
            if any(c[0] <= cx_t <= c[0] + c[2] and c[1] <= cy_t <= c[1] + c[3] and _area(c) < 0.2 * sw_sh for c in chips):
                continue
            for pb in rw_pics:
                if any(
                    min(lb[0] + lb[2], pb[0] + pb[2]) - max(lb[0], pb[0]) >= 1.6 * pt
                    and min(lb[1] + lb[3], pb[1] + pb[3]) - max(lb[1], pb[1]) >= 0.6 * lb[3]
                    for lb, pt in lines[k]
                ):
                    pairs.append((tb.text.replace("\n", " ")[:12], "插图"))
                    break
        if not pairs:
            continue
        a_t, b_t = pairs[0]
        items.append({
            "slide": s_no,
            "code": "text_overlaps_text",
            "msg": f"第 {s_no} 页文字叠在一起：「{a_t}」压着「{b_t}」" + (f" 等 {len(pairs)} 处" if len(pairs) > 1 else ""),
            "fix": (
                f"打开第 {s_no} 页渲染图核对：压住了就把其中一段写短（标题 2-4 字、副标题一句短话），"
                f"或把它放进 hide_slots；版式本身挤就换页（{_SWAP_CMD.format(s=s_no, scene='<同场景>')}）"
            ),
        })
    return items


def audit_vertical_latin(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """East-Asian vertical text (eaVert) keeps Chinese upright and lays digits and Latin on their side: a figure
    line written into a vertical slot reads sideways (r9_town S11: 「2027至2031年预计营收0.85、1.28…亿元」)."""
    if not _spec_slides(spec):
        return []
    items: list[dict[str, Any]] = []
    for s_no, part in enumerate(pkg.slides(), start=1):
        bad: list[str] = []
        for ln, el, _bx in _world(pkg, part):
            if ln != "sp":
                continue
            bp = el.find(f"{_P}txBody/{_A}bodyPr")
            if bp is None or (bp.get("vert") or "") not in ("eaVert", "mongolianVert"):
                continue
            nv = el.find(f"{_P}nvSpPr/{_P}cNvPr")
            if nv is not None and nv.get("hidden") in ("1", "true"):
                continue
            txt = "".join(t.text or "" for t in el.iter(f"{_A}t"))
            n_ascii = len(re.findall(r"[A-Za-z0-9]", txt))
            if n_ascii >= 6 or re.search(r"[A-Za-z0-9.%]{5,}", txt):
                bad.append(re.sub(r"\s+", "", txt)[:14])
        if bad:
            items.append({
                "slide": s_no,
                "code": "vertical_text_latin",
                "msg": f"第 {s_no} 页竖排文字里有数字/英文（「{bad[0]}」），竖排时它们横躺着，读不顺",
                "fix": "竖排槽只写中文短句，数字放进图表或横排的槽；或把这个槽放进 hide_slots",
            })
    return items


def audit_emptied_frames(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """A template picture hidden (spec hide_pics, or a stock photo the engine hid because no image was given) that sat
    inside a ring / frame drawing: the frame now holds nothing (r9_hr S05: three gold medallions, empty)."""
    sp_slides = _spec_slides(spec)
    if not sp_slides:
        return []
    c_slides = _contract_slides(contract)
    scenes = _scenes(contract, len(pkg.slides()))
    items: list[dict[str, Any]] = []
    for s_no, part in enumerate(pkg.slides(), start=1):
        if _scene_of(scenes, s_no, len(pkg.slides())) in ("cover", "closing", "section_divider", "toc"):
            continue  # an emptied stage on a structure page is the page's open space, not a missing card picture
        sl_spec = sp_slides.get(s_no) or {}
        c_sl = c_slides.get(s_no) or {}
        filled = {str(k) for k in (sl_spec.get("pics") or {})} if isinstance(sl_spec.get("pics"), dict) else set()
        hidden = {str(i) for i in (sl_spec.get("hide_pics") or [])} | {
            str(i) for i in (sl_spec.get("_auto_hide_stock_pics") or [])
        }
        hidden -= filled
        hidden -= {str(i) for i in (sl_spec.get("keep_pics") or [])}
        if not hidden:
            continue
        boxes = [
            _box(p.get("box_pt")) for p in c_sl.get("replaceable_pics") or []
            if str(p.get("pic_idx")) in hidden and str(p.get("role") or "") in ("content_photo", "decor_or_icon")
        ]
        boxes = [b for b in boxes if b and _area(b) >= 900.0]
        if not boxes:
            continue
        world = _world(pkg, part)
        empty = 0
        for pb in boxes:
            cx, cy = pb[0] + pb[2] / 2.0, pb[1] + pb[3] / 2.0
            framed = False
            filled_here = False
            for ln, el, bx in world:
                ov = _inter(bx, pb)
                if ov <= 0:
                    continue
                if ln in ("pic", "graphicFrame"):
                    if _area(bx) <= 4.0 * _area(pb) and ov >= 0.25 * _area(pb):
                        filled_here = True
                    continue
                if ln != "sp":
                    continue
                if any((t.text or "").strip() for t in el.iter(f"{_A}t")):
                    if ov >= 0.15 * min(_area(pb), max(1.0, _area(bx))):
                        filled_here = True
                    continue
                if not (bx[0] <= cx <= bx[0] + bx[2] and bx[1] <= cy <= bx[1] + bx[3]):
                    continue
                geom = el.find(f"{_P}spPr/{_A}prstGeom")
                prst = geom.get("prst") if geom is not None else ""
                concentric = (
                    abs(bx[0] + bx[2] / 2.0 - cx) <= 0.25 * bx[2] and abs(bx[1] + bx[3] / 2.0 - cy) <= 0.25 * bx[3]
                    and bx[0] <= pb[0] + 2.0 and bx[1] <= pb[1] + 2.0
                    and bx[0] + bx[2] >= pb[0] + pb[2] - 2.0 and bx[1] + bx[3] >= pb[1] + pb[3] - 2.0
                )
                if prst in ("ellipse", "arc", "donut", "blockArc", "roundRect", "rect", "snipRoundRect", "octagon",
                            "hexagon") and concentric and 1.05 * _area(pb) <= _area(bx) <= 3.5 * _area(pb):
                    framed = True  # a ring / mount drawn tight around the picture, not a big arc it sat on
            if framed and not filled_here:
                empty += 1
        if empty:
            items.append({
                "slide": s_no,
                "code": "emptied_photo_frame",
                "msg": f"第 {s_no} 页 {empty} 个图位的图片隐藏了，外面的圆框/相框还在，里面空着",
                "fix": (
                    "在本页 pics 里给这些图位填图（matplotlib 画的图标或小图，pic_idx 见 spec_template），"
                    f"或换没有这些框的版式（{_SWAP_CMD.format(s=s_no, scene='<同场景>')}）"
                ),
            })
    return items


def run_round4_checks(
    pkg: Package,
    *,
    contract: dict[str, Any] | None = None,
    spec: dict[str, Any] | None = None,
    render_dir: str | Path | None = None,
) -> tuple[list[dict[str, Any]], dict[str, str]]:
    """All round-4 review items (each check fails soft: its error is returned, the others still run)."""
    review: list[dict[str, Any]] = []
    errors: dict[str, str] = {}
    for name, fn in (
        ("sample_images", audit_template_sample_images),
        ("cover_title", audit_cover_title),
        ("text_wall", audit_text_wall),
        ("table_fonts", audit_table_fonts),
        ("text_spread", audit_text_spread),
        ("parallel_sizes", audit_parallel_sizes),
        ("toc_order", audit_toc_order),
        ("hidden_slots", audit_hidden_slots),
        ("placeholder_art", audit_placeholder_art),
        ("text_collision", audit_text_collision),
        ("vertical_latin", audit_vertical_latin),
        ("emptied_frames", audit_emptied_frames),
    ):
        try:
            review.extend(fn(pkg, contract=contract, spec=spec))
        except Exception as exc:  # noqa: BLE001 - one failing check must not sink the verdict
            errors[name] = f"{type(exc).__name__}: {exc}"[:200]
    return review, errors


__all__ = [
    "audit_cover_title",
    "audit_emptied_frames",
    "audit_hidden_slots",
    "audit_parallel_sizes",
    "audit_placeholder_art",
    "audit_table_fonts",
    "audit_template_sample_images",
    "audit_text_collision",
    "audit_text_spread",
    "audit_text_wall",
    "audit_toc_order",
    "audit_vertical_latin",
    "run_round4_checks",
]

