"""Chart readability gate: what the chart XML and its frame size prove about a rendered chart.

- ``chart_axis_unreadable``: a visible value axis with more tick labels than its height holds. Hard when the labels
  truly collide (> 12 ticks, or the labels need more than 1.5x the axis length: the "white vertical bar" of 25
  overlapping numbers); review in the band between (tight, still legible).
- ``chart_data_invisible`` (hard when nothing visible is left): the data sits in a transparent helper series.
- ``chart_axis_range``: data outside a fixed axis min / max (clipped), or a fixed axis 4x the data (flat bars).
- ``chart_legend_unfilled``: the legend shows a template series the spec did not fill ("系列 2", empty, all 0).
- ``chart_category_crowded``: horizontal category labels wider than their slot and not turned.
- ``chart_font_small``: axis / data-label / legend text below 8 pt at slide scale.
- ``chart_series_low_contrast`` (round 4): a data series fainter than 3:1 (lines) / 2:1 (bars) on what lies behind
  the chart, or a line under 1.5 pt that is not crisp (under 4.5:1): dark-blue hairlines on a dark slide.
- ``chart_number_format`` (round 4): a template percent format on numbers that are not fractions (2.1 -> 210%).
- ``chart_too_small`` (round 4): a small chart left alone on a page whose other chart slots were hidden (one of
  four small multiples, the empty cards still on the page).
- ``chart_monotony``: three or more data pages with the same chart type and colours.

``audit_chart_readability(pkg, contract=...)`` returns ``{"review": [...], "hard": [...]}``; every item is
``{"slide", "code", "chart_idx", "msg", "fix"}`` and the fix names the spec key to change.
"""
from __future__ import annotations

from collections import defaultdict
import copy
import json
import math
from typing import Any, Optional

from lxml import etree as ET

from ..ooxml.package import Package
from ..rewriter import chart_fit as cf
from .gate_checks import _chart_part, _slide_size_pt, _world_shapes

_C = cf._C
_A = cf._A

MAX_TICKS = 12
HARD_OVERLAP = 1.5  # tick labels needing this many times the axis length are stacked on each other
SMALL_CHART_AREA = 0.04  # of the slide: one of four small multiples
# Same command as the rest of the gate (gate_round3._SWAP_CMD): swap on assembled.pptx so the next rewrite keeps it.
_SWAP = (
    "openppt swap-slide work/assembled.pptx --contract work/contract.json --spec-template work/spec_template.json "
    "--spec work/rewrite_spec.json --slide {s} --scene {scene}"
)


def _scenes(contract: dict[str, Any] | None) -> dict[int, str]:
    out: dict[int, str] = {}
    for it in (contract or {}).get("slide_scenes") or []:
        if isinstance(it, dict) and str(it.get("slide", "")).isdigit():
            out[int(it["slide"])] = str(it.get("target_scene") or "")
    return out


def _swap(s_no: int, scenes: dict[int, str], fallback: str = "market_charts") -> str:
    return _SWAP.format(s=s_no, scene=scenes.get(s_no) or fallback)


def _contract_chart_counts(contract: dict[str, Any] | None) -> dict[int, int]:
    """slide -> data chart slots the template page had (decorative mini charts left out)."""
    out: dict[int, int] = {}
    for sl in (contract or {}).get("slides") or [] if isinstance(contract, dict) else []:
        if isinstance(sl, dict) and str(sl.get("slide", "")).isdigit():
            out[int(sl["slide"])] = sum(
                1 for c in sl.get("charts") or [] if isinstance(c, dict) and not c.get("is_decorative")
            )
    return out


def _spec_hidden_charts(spec: dict[str, Any] | None) -> dict[int, set[int]]:
    """slide -> chart indexes the rewrite_spec hid (``hide_charts``); slides as a dict ("4": {...}) or a list."""
    raw = (spec or {}).get("slides") if isinstance(spec, dict) else None
    items = raw.items() if isinstance(raw, dict) else (
        ((sl.get("slide"), sl) for sl in raw if isinstance(sl, dict)) if isinstance(raw, list) else ()
    )
    out: dict[int, set[int]] = {}
    for k, sl in items:
        if not isinstance(sl, dict) or not str(k).strip().isdigit():
            continue
        idx = {int(x) for x in sl.get("hide_charts") or [] if str(x).strip().isdigit()}
        if idx:
            out[int(k)] = idx
    return out

_ALT_BY_SHAPE = {
    "time": ["glow_area_2d", "combo_column_line"],
    "share": ["doughnut_2d"],
    "category": ["progress_bar_2d", "bar_3d", "radar_2d"],
    "two_measures": ["combo_column_line"],
}
_ALT_ZH = {
    "glow_area_2d": "面积趋势", "combo_column_line": "柱线组合", "doughnut_2d": "环形占比",
    "progress_bar_2d": "横向进度条", "bar_3d": "横向条形", "radar_2d": "雷达多指标",
}


def _chart_frames(pkg: Package, part: str) -> list[tuple[int, str, tuple[float, float, float, float], ET._Element]]:
    out = []
    n = 0
    for ln, el, bx in _world_shapes(pkg, part):
        if ln != "graphicFrame":
            continue
        cp = _chart_part(pkg, part, el)
        if cp is None:
            continue
        out.append((n, cp, bx, el))
        n += 1
    return out


def chart_signature(root: ET._Element) -> tuple[str, tuple[str, ...]]:
    """(chart kind, series colours) of the visible data series, for spotting identical charts across pages."""
    data = [i for i in cf.series_infos(root) if not i["helper"]]
    tags = sorted({cf.local(i["group"]) for i in data})
    parts = []
    for t in tags:
        g = next(i["group"] for i in data if cf.local(i["group"]) == t)
        bd = g.find(f"{_C}barDir")
        gr = g.find(f"{_C}grouping")
        sh = g.find(f".//{_C}shape")
        parts.append("-".join(x for x in (t, bd.get("val") if bd is not None else "", gr.get("val") if gr is not None else "",
                                           sh.get("val") if sh is not None else "") if x))
    colors = tuple(c for c in (cf.color_key(i["ser"]) for i in data[:2]) if c)
    return "+".join(parts), colors


def _spec_cats_vals(root: ET._Element) -> tuple[list[str], list[dict[str, Any]]]:
    data = [i for i in cf.series_infos(root) if not i["helper"]]
    cats = cf.cache_values(data[0]["ser"].find(f"{_C}cat")) if data else []
    return cats, [{"name": i["name"], "values": i["old_vals"]} for i in data]


def _check_chart(
    root: ET._Element, s_no: int, ci: int, bx: tuple[float, float, float, float], k_pt: float,
    *, scenes: dict[int, str] | None = None, backdrop: tuple[str | None, dict[str, str]] | None = None,
    slide_w_pt: float = 960.0,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    review: list[dict[str, Any]] = []
    hard: list[dict[str, Any]] = []
    fw, fh = bx[2], bx[3]
    key = f"rewrite_spec 第{s_no}页 charts.{ci}"
    head = f"第 {s_no} 页第 {ci + 1} 张图表"
    infos = cf.series_infos(root)
    data = [i for i in infos if not i["helper"]]
    circular = any(cf.local(i["group"]) in cf.CIRCULAR_TAGS for i in data)

    # data drawn in an invisible series (the visible one was dropped / left empty)
    def _stacked(g: ET._Element) -> bool:  # invisible spacer series of waterfall / floating bars are by design
        gr = g.find(f"{_C}grouping")
        return gr is not None and gr.get("val") in ("stacked", "percentStacked")

    hid = [
        i for i in infos
        if i["helper"] and i["old_vals"] and not _stacked(i["group"]) and not cf.is_track(i)
        and not any(cf._same_values(i["old_vals"], d["old_vals"]) for d in data)
    ]
    if hid and not circular:
        no_visible = not any(d["old_vals"] for d in data)
        item = {
            "slide": s_no, "code": "chart_data_invisible", "chart_idx": ci,
            "msg": f"{head}的数据写进了透明的辅助系列「{hid[0]['name'] or '未命名'}」，" + ("图上看不到任何数据" if no_visible else "有一组数据画不出来"),
            "fix": f"用当前引擎重新 rewrite（数据会先写进可见系列，辅助系列跟随或删除）；仍报就在 {key} 写 \"chart_type\": \"column_3d\" 或别的显式类型，让引擎重画这张图",
        }
        (hard if no_visible else review).append(item)

    by_ax = cf.axis_values(root)
    plot_w, plot_h = cf.plot_box_pt(root, fw, fh)
    for ax in cf._axes(root, "valAx"):
        if cf.is_deleted(ax):
            continue
        aid = ax.find(f"{_C}axId")
        info = by_ax.get(aid.get("val") if aid is not None else "", None)
        if not info or not info["vals"] or info["percent"]:
            continue
        lo, hi = min(info["vals"]), max(info["vals"])
        sc = cf.axis_scale(ax)
        horizontal = cf._ax_pos(ax) in ("b", "t")
        f_pt = cf.element_font_pt(ax, root)
        span = plot_w if horizontal else plot_h
        eff = cf.effective_ticks(lo, hi, sc, info["length"], office_auto_min=True)
        if eff is not None:
            a_min, a_max, n_t = eff
            per = (f_pt * 3.0) if horizontal else (f_pt * 1.15)
            if n_t > MAX_TICKS or n_t * per > span * 1.05:
                # Hard only when the labels truly run into each other; a tight but legible axis is a review item.
                collide = n_t > MAX_TICKS or n_t * per > span * HARD_OVERLAP
                fit = max(2, cf.max_intervals(span, f_pt, horizontal))
                a0, a1, st = cf.pick_scale(0.0 if lo >= 0 else lo, hi, min(5, fit), fit)
                (hard if collide else review).append({
                    "slide": s_no, "code": "chart_axis_unreadable", "chart_idx": ci,
                    "msg": (
                        f"{head}数值轴固定步长 {sc['major']:g}，{a_min:g}~{a_max:g} 要画 {n_t} 个刻度，"
                        f"轴{'宽' if horizontal else '高'}只有约 {span:.0f}pt（{f_pt:g}pt 字最多放 {fit + 1} 个），"
                        + ("刻度文字叠成一条，图读不出来" if collide else "刻度文字挤在一起")
                    ),
                    "fix": (
                        f"用当前引擎重新 rewrite（按新数据重算刻度，约 {a0:g}~{a1:g}、步长 {st:g}）；这张图不在 rewrite_spec 里就在 {key} "
                        f"填大纲 data，不要这张图就把 {ci} 写进 hide_charts"
                    ),
                })
                continue
        if sc.get("max") is not None and hi > sc["max"] + 1e-9 or sc.get("min") is not None and lo < sc["min"] - 1e-9:
            review.append({
                "slide": s_no, "code": "chart_axis_range", "chart_idx": ci,
                "msg": f"{head}数据范围 {lo:g}~{hi:g} 超出模板固定的坐标轴 {sc.get('min')}~{sc.get('max')}，柱/线被截断",
                "fix": f"用当前引擎重新 rewrite（会去掉不合适的固定 max/min）；或在 {key} 把数值换成同一单位（如万→亿）让量级落在轴内",
            })
        elif hi > 0 and lo >= 0:
            a_max = sc.get("max") or (eff[1] if eff else None)
            if a_max and a_max > 4.0 * hi:
                review.append({
                    "slide": s_no, "code": "chart_axis_range", "chart_idx": ci,
                    "msg": f"{head}数据最大 {hi:g}，坐标轴却到 {a_max:g}，柱/线压在底部几乎看不见",
                    "fix": f"用当前引擎重新 rewrite（会按数据重算轴上限和步长）；仍报就在 {key} 检查 values 的单位是否与模板一致",
                })

    # legend shows template series the spec did not fill
    lg = root.find(f".//{_C}legend")
    if lg is not None and not circular:
        deleted = cf.legend_deleted_positions(root)
        bad = []
        for i in infos:
            if i["pos"] in deleted:
                continue
            empty = not i["old_vals"] or all(abs(v) < 1e-12 for v in i["old_vals"])
            if cf._DEFAULT_NAME_RE.match((i["name"] or "").strip()) or empty or i["opacity"] <= 0.06:
                bad.append(i["name"] or f"系列{i['pos'] + 1}")
        if bad:
            review.append({
                "slide": s_no, "code": "chart_legend_unfilled", "chart_idx": ci,
                "msg": f"{head}图例里有没填的模板系列「{'、'.join(bad[:4])}」（默认名、空值或透明），读者会以为少了数据",
                "fix": f"在 {key} 的 series 里给每组数据写 name（图例显示的就是它），多出来的系列删掉后用当前引擎重新 rewrite（没填的模板系列会被删掉，图例跟着更新）",
            })

    # category labels wider than their slot
    cats = cf.cache_values(data[0]["ser"].find(f"{_C}cat")) if data else []
    if cats and not circular:
        got = cf.category_slot(root, len(cats), (fw, fh))
        if got is not None:
            ax, slot, f_pt, horizontal = got
            skip = cf.tick_skip(ax)
            if skip > 1:  # every k-th label shown (a long time axis): each shown label has k slots
                slot *= len(cats) / max(1, math.ceil(len(cats) / skip))
            widest = max(cf.text_units(c) for c in cats) * f_pt
            if horizontal and cf.label_rotation(ax) == 0 and widest + cf.LABEL_GAP_EM * f_pt > slot * 1.04:
                short = cf.shorter_labels(cats, max(2.0, slot / max(1.0, f_pt) - 0.3))
                review.append({
                    "slide": s_no, "code": "chart_category_crowded", "chart_idx": ci,
                    "msg": f"{head}类别标签最宽约 {widest:.0f}pt，每类只有 {slot:.0f}pt，标签会重叠或被隔一个省略",
                    "fix": f"在 {key} 写 \"categories\": {json.dumps(short, ensure_ascii=False)}（与 values 一一对应），然后重新 rewrite",
                })

    # small text at slide scale
    small: list[str] = []
    pa = cf.plot_area(root)
    holders: list[tuple[str, Optional[ET._Element]]] = []
    if pa is not None:
        for ax in pa:
            if cf.local(ax) in ("catAx", "valAx", "dateAx") and not cf.is_deleted(ax):
                tlp = ax.find(f"{_C}tickLblPos")
                if tlp is None or tlp.get("val") != "none":
                    holders.append(("坐标轴", ax))
        for dl in pa.iter(f"{_C}dLbls"):
            sv = dl.find(f"{_C}showVal")
            if not cf.is_deleted(dl) and sv is not None and sv.get("val") in ("1", "true"):
                holders.append(("数据标签", dl))
    if lg is not None:
        holders.append(("图例", lg))
    for what, h in holders:
        pt = cf.element_font_pt(h, root) * k_pt
        if pt < cf.GATE_MIN_CHART_PT - 1e-6:
            small.append(f"{what} {pt:.1f}pt")
    if small:
        review.append({
            "slide": s_no, "code": "chart_font_small", "chart_idx": ci,
            "msg": f"{head}文字太小（{'、'.join(dict.fromkeys(small))}，按 13.33 英寸页面算），投影看不清",
            "fix": (
                f"在 {key} 填 data 用当前引擎重新 rewrite（轴、数据标签、图例至少 {cf.MIN_CHART_PT:g}pt）；"
                f"图框只有 {fw:.0f}x{fh:.0f}pt 放不下就减少类别，或换大图位的版式：{_swap(s_no, scenes or {})}"
            ),
        })

    # a template percent format on numbers that are not fractions
    bad_fmt = cf.fit_number_format(copy.deepcopy(root))
    if bad_fmt:
        review.append({
            "slide": s_no, "code": "chart_number_format", "chart_idx": ci,
            "msg": f"{head}沿用了模板的百分比格式（0%），数值不是小数，2.1 会显示成 210%，读者看到的数字是错的",
            # (there is no spec key for a number format: rewrite resets it on every chart it fills)
            "fix": f"在 {key} 填大纲 data 后用当前引擎重新 rewrite（引擎把非小数数据的百分比格式改回常规）；这张图不要就放进 hide_charts",
        })

    # series that do not stand out from what lies behind the chart
    if backdrop is not None and backdrop[0]:
        full = cf.series_contrast_report(root, backdrop[0], backdrop[1], slide_w_pt=slide_w_pt)
        rep = [r for r in full if r["faint"]]
        if rep:
            # "colors" maps to the data series in order: keep the readable ones, replace the faint ones
            used = [r["mark"]["hex"] for r in full]
            picks: list[str] = []
            for r in full:
                if r["contrast"] >= r["need"]:
                    picks.append(r["mark"]["hex"])
                else:
                    picks.append(cf.visible_color(r["bg"], backdrop[1], r["need"], prefer=r["mark"]["hex"], avoid=used + picks))
            what = "；".join(
                f"「{r['info']['name'] or '系列'}」#{r['mark']['hex']} 对比度 {r['contrast']:.1f}"
                + (f"、线宽 {r['width960']:.2g}pt" if r["mark"]["kind"] == "line" and r["width960"] < cf.GATE_THIN_LINE_PT else "")
                for r in rep[:3]
            )
            review.append({
                "slide": s_no, "code": "chart_series_low_contrast", "chart_idx": ci,
                "msg": f"{head}的数据系列和背景 #{rep[0]['bg']} 太接近或线太细，投影上几乎看不见（{what}）",
                "fix": (
                    f"用当前引擎重新 rewrite（线宽至少 {cf.MIN_LINE_PT:g}pt，太暗/太浅的系列换成对比度够的主题色）"
                    + (
                        f"；或在 {key} 写 \"colors\": {json.dumps(['#' + p for p in picks], ensure_ascii=False)}"
                        if len(full) == len(data) else ""
                    )
                ),
            })
    return review, hard


def _render_dominant_hex(render_dir: Any, s_no: int, bx: tuple[float, float, float, float], slide_wh: tuple[float, float]) -> Optional[str]:
    """The colour that fills most of a chart frame in the rendered slide (4-bit bins), or None without a render."""
    if not render_dir:
        return None
    try:
        from PIL import Image

        from .visual_qa import _find_rendered_slide_png

        png = _find_rendered_slide_png(render_dir, s_no)
        if png is None:
            return None
        with Image.open(png) as im:
            im = im.convert("RGB")
            k = im.width / max(1.0, slide_wh[0])
            box = (
                max(0, int(bx[0] * k)), max(0, int(bx[1] * k)),
                min(im.width, int((bx[0] + bx[2]) * k)), min(im.height, int((bx[1] + bx[3]) * k)),
            )
            if box[2] - box[0] < 4 or box[3] - box[1] < 4:
                return None
            crop = im.crop(box)
            crop.thumbnail((96, 96))
            px = list(crop.getdata())
        bins: dict[tuple[int, int, int], list[tuple[int, int, int]]] = defaultdict(list)
        for p in px:
            bins[(p[0] >> 4, p[1] >> 4, p[2] >> 4)].append(p)  # coarse: a soft page gradient stays one bin
        top = max(bins.values(), key=len)
        if len(top) < 0.2 * len(px):  # no colour dominates (photo / gradient behind): no verdict
            return None
        return "".join(f"{round(sum(p[i] for p in top) / len(top)):02X}" for i in range(3))
    except Exception:  # noqa: BLE001
        return None


def _faint_on_render(root: ET._Element, render_hex: str, scheme: dict[str, str], slide_w_pt: float) -> bool:
    """Still a faint series when judged against what the render shows behind the chart."""
    try:
        return any(r["faint"] for r in cf.series_contrast_report(root, render_hex, scheme, slide_w_pt=slide_w_pt))
    except Exception:  # noqa: BLE001
        return True


def audit_chart_readability(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None,
    render_dir: Any = None,
) -> dict[str, list[dict[str, Any]]]:
    review: list[dict[str, Any]] = []
    hard: list[dict[str, Any]] = []
    sw, sh = _slide_size_pt(pkg)
    k_pt = 960.0 / max(1.0, sw)
    scenes = _scenes(contract)
    n_slides = len(pkg.slides())
    # contract / spec slide numbers only line up with this deck while no page was dropped or added
    same_pages = isinstance(contract, dict) and len(contract.get("slides") or []) == n_slides
    c_charts = _contract_chart_counts(contract) if same_pages else {}
    hidden_by_spec = _spec_hidden_charts(spec) if same_pages else {}
    resolver = None
    try:
        from .auditor import _BackdropResolver

        resolver = _BackdropResolver(dict(pkg.parts), "FFFFFF")
    except Exception:  # noqa: BLE001  (no backdrop: the contrast check is skipped)
        resolver = None
    sigs: dict[tuple[str, tuple[str, ...]], list[tuple[int, int, str]]] = defaultdict(list)
    for s_no, part in enumerate(pkg.slides(), start=1):
        seen_sig: set[tuple[str, tuple[str, ...]]] = set()
        frames = _chart_frames(pkg, part)
        shown_data: list[tuple[int, tuple[float, float, float, float], int]] = []
        for ci, cp, bx, el in frames:
            if bx[2] < 120 or bx[3] < 70:
                continue
            try:
                root = pkg.xml(cp)
            except Exception:  # noqa: BLE001
                continue
            if cf.plot_area(root) is None:
                continue
            # any series with numbers: a chart whose numbers all sit in a transparent helper is the blank-chart case
            if not any(i["old_vals"] for i in cf.series_infos(root)):
                continue
            backdrop = None
            if resolver is not None:
                try:
                    backdrop = cf.frame_backdrop(pkg.parts, part, pkg.xml(part), el, resolver=resolver)
                except Exception:  # noqa: BLE001
                    backdrop = None
            r, h = _check_chart(root, s_no, ci, bx, k_pt, scenes=scenes, backdrop=backdrop, slide_w_pt=sw)
            if backdrop is not None and any(x.get("code") == "chart_series_low_contrast" for x in r):
                # the resolver reads shape boxes: a swoosh whose box covers the frame but whose curve stays below
                # the bars (D070 sample) is not what the bars sit on. Confirm against the rendered slide.
                rh = _render_dominant_hex(render_dir, s_no, bx, (sw, sh))
                if rh is not None and not _faint_on_render(root, rh, backdrop[1], sw):
                    r = [x for x in r if x.get("code") != "chart_series_low_contrast"]
            elif backdrop is not None and render_dir is not None:
                # the other way round: the resolver reads a lighter panel / swoosh (#195985) while the bars sit on
                # the dark page the render shows (#142C64; r6_safety S04 navy bars at 1.1:1). Judge on the render.
                rh = _render_dominant_hex(render_dir, s_no, bx, (sw, sh))
                if rh is not None and rh.upper() != str(backdrop[0]).upper():
                    try:
                        on_render = any(
                            x["faint"] for x in cf.series_contrast_report(root, rh, backdrop[1], slide_w_pt=sw)
                        )
                    except Exception:  # noqa: BLE001
                        on_render = False
                    if on_render:
                        r2, _h2 = _check_chart(
                            root, s_no, ci, bx, k_pt, scenes=scenes, backdrop=(rh, backdrop[1]), slide_w_pt=sw
                        )
                        r += [x for x in r2 if x.get("code") == "chart_series_low_contrast"]
            review.extend(r)
            hard.extend(h)
            n_cat = max((len(cf.cache_values(s.find(f"{_C}cat"))) for _g, s in cf.all_series(root)), default=0)
            shown_data.append((ci, bx, n_cat))
            sig = chart_signature(root)
            if sig[0] and sig not in seen_sig:
                seen_sig.add(sig)
                cats, ser = _spec_cats_vals(root)
                sigs[sig].append((s_no, ci, cf.data_shape(cats, ser)))
        # one small chart left on a page whose other chart slots were hidden: the empty cards stay, the data is tiny
        n_slots = max(c_charts.get(s_no, 0), sum(1 for f in frames if f[2][2] >= 120 and f[2][3] >= 70))
        n_hidden = max(n_slots - len(shown_data), len(hidden_by_spec.get(s_no, ())))
        if len(shown_data) == 1 and n_hidden >= 1:
            ci, bx, n_cat = shown_data[0]
            if bx[2] * bx[3] < SMALL_CHART_AREA * sw * sh:
                review.append({
                    "slide": s_no, "code": "chart_too_small", "chart_idx": ci,
                    "msg": (
                        f"第 {s_no} 页只留了第 {ci + 1} 张图表（{bx[2]:.0f}x{bx[3]:.0f}pt，约占页面 "
                        f"{bx[2] * bx[3] / (sw * sh):.0%}），本页另外 {n_hidden} 个图表位被隐藏，空卡片还留在页上，"
                        f"{n_cat or '这些'} 个数据点挤在小图里看不清"
                    ),
                    "fix": (
                        f"换成一张大图的版式：{_swap(s_no, scenes)}；或者把本页其余图表位也填上真实数据"
                        f"（rewrite_spec 第{s_no}页 charts.N，不要用 0 占位），各图用同一单位"
                    ),
                })
    for (kind, colors), pages in sigs.items():
        if len(pages) < 3:
            continue
        alts = []
        used: set[str] = set()
        for s_no, ci, shape in pages[1:]:
            pick = next((a for a in _ALT_BY_SHAPE.get(shape, []) if a not in used), None) or (_ALT_BY_SHAPE.get(shape) or ["progress_bar_2d"])[0]
            used.add(pick)
            alts.append(f"第{s_no}页 charts.{ci} 写 \"chart_type\": \"{pick}\"（{_ALT_ZH.get(pick, pick)}）")
        review.append({
            "slide": pages[0][0], "code": "chart_monotony", "chart_idx": pages[0][1],
            "pages": [p[0] for p in pages],
            "msg": (
                f"第 {'、'.join(str(p[0]) for p in pages)} 页的图表是同一种类型、同一套颜色（{kind}"
                f"{'，' + '/'.join(colors) if colors else ''}），{len(pages)} 页数据页看起来一模一样"
            ),
            "fix": (
                "保留第一页，其余按数据换一种画法：" + "；".join(alts[:4])
                + "；或保留 \"chart_type\": \"auto\"（引擎按数据选饼图/折线/柱状并沿用模板样式），或给其中一页写 \"colors\": [\"#…\"] 换强调色"
            ),
        })
    return {"review": review, "hard": hard}
