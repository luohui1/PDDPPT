"""``openppt figure-style``: size, fonts and colours for a figure the AI draws itself (matplotlib) for a picture slot.

The gate cannot read the axes inside a PNG, so the figure has to be right when it is drawn. For each picture slot
this prints the slot size in inches, a ``figsize`` equal to it (one point in the figure is one point on the slide)
and a ``dpi`` that stays sharp, the smallest font sizes that still read on the slide (axis text at least 14 pt at
the 13.33-inch slide scale), how many ticks / category labels fit at that size, and the template's palette: theme
accents that stand out from what lies behind the slot, the text colour, the background luminance, plus a
ready-to-paste matplotlib ``rcParams`` block.
"""
from __future__ import annotations

import json
import math
import posixpath
import zipfile
from pathlib import Path
from typing import Any, Optional

from lxml import etree as ET

from .palettes import clamp_hex, mix_hex, relative_luminance, wcag_contrast

# Smallest sizes that read on a projected slide, in points at the 960 pt (13.33 in) slide width.
MIN_PT = {"tick": 14.0, "label": 14.0, "legend": 14.0, "title": 16.0, "note": 12.0}
LINE_PT = 2.25  # same floor as native chart lines (chart_fit.MIN_LINE_PT)
SERIES_CONTRAST = 3.0  # lines / markers against the slide (WCAG non-text contrast)
MAX_PX = 3000  # longest side of the PNG
_ACCENTS = ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6")
_TEXT_SLOTS = ("tx1", "dk1", "tx2", "dk2", "bg1", "lt1", "bg2", "lt2")
_FIGURE_ROLES = ("content_photo",)


def _deck_path(contract_path: Path, contract: dict[str, Any], pptx: Optional[str]) -> Optional[Path]:
    for cand in (pptx, contract_path.parent / "assembled.pptx", contract.get("source_pptx")):
        if cand and Path(cand).is_file():
            return Path(cand)
    return None


def frame_insets(box: list[float], others: list[tuple[str, list[float], bool]]) -> list[float]:
    """(left, top, right, bottom) points of the slot a template picture frame cuts off: a shape without text that
    covers most of the slot but is offset from it (r2_yolo P11: the frame starts 12.5 pt right of the picture), so
    tick labels at the figure's edge would sit on its border. `others` = (tag, box, has_text) of the slide shapes."""
    x, y, w, h = box
    ins = [0.0, 0.0, 0.0, 0.0]
    for tag, (fx, fy, fw, fh), has_text in others:
        if tag not in ("sp", "cxnSp"):
            continue
        ox = min(x + w, fx + fw) - max(x, fx)
        oy = min(y + h, fy + fh) - max(y, fy)
        if ox <= 0 or oy <= 0:
            continue
        if has_text:
            if (
                tag == "sp"
                and fw <= 0.62 * w
                and 12.0 <= fh <= 0.26 * h
                and ox >= 0.45 * fw
                and oy >= 0.45 * fh
                and fy <= y + 10.0
                and (fy + fh) <= y + 0.28 * h
            ):
                ins[1] = max(ins[1], min(0.28 * h, max(0.0, (fy + fh) - y + 3.0)))
            continue
        if ox * oy < 0.6 * w * h or sum(abs(a - b) for a, b in zip((fx, fy, fw, fh), box)) <= 2.0:
            continue
        cut = [max(0.0, fx - x), max(0.0, fy - y), max(0.0, (x + w) - (fx + fw)), max(0.0, (y + h) - (fy + fh))]
        if cut[0] + cut[2] < 0.25 * w and cut[1] + cut[3] < 0.25 * h:
            ins = [max(a, b) for a, b in zip(ins, cut)]
    return [round(v, 1) for v in ins]


def _drop_stacked_photos(root: ET._Element, box: list[float]) -> int:
    """Pictures under the slot that cover most of it are template photos the rewrite replaces or hides (a duplicate
    layer, the placeholder photo itself), not the page behind the figure: read the page without them (r9_town: D166
    is a white page, yet the stock photo under P4's slot read #7A766D and the figure was told to draw white text)."""
    from .rewriter.slot_contract import _iter_tree_world

    tree = root.find("{http://schemas.openxmlformats.org/presentationml/2006/main}cSld/"
                     "{http://schemas.openxmlformats.org/presentationml/2006/main}spTree")
    if tree is None:
        return 0
    x, y, w, h = (float(v) for v in box)
    gone = 0
    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
    for ln, el, bx in list(_iter_tree_world(tree)):
        if ln == "sp" and sum(abs(a - b) for a, b in zip(bx, (x, y, w, h))) <= 4.0:
            # the slot itself is a shape filled with the photo (D166 P4: a circle with a picture fill): its fill
            # goes with the photo, the page behind it is what the figure sits on
            sp_pr = el.find(f"{{{p_ns}}}spPr")
            bf = sp_pr.find(f"{{{a_ns}}}blipFill") if sp_pr is not None else None
            if bf is not None:
                sp_pr.replace(bf, ET.Element(f"{{{a_ns}}}noFill"))
                gone += 1
            continue
        if ln != "pic":
            continue
        ox = min(x + w, bx[0] + bx[2]) - max(x, bx[0])
        oy = min(y + h, bx[1] + bx[3]) - max(y, bx[1])
        if ox <= 0 or oy <= 0 or ox * oy < 0.5 * w * h or bx[2] * bx[3] > 4.0 * w * h:
            continue
        if el.getparent() is not None:
            el.getparent().remove(el)
            gone += 1
    return gone


def _slot_backdrop(zmap: dict[str, bytes], part: str, box: list[float]) -> tuple[Optional[str], dict[str, str], list[float]]:
    """(hex the page shows behind the slot, theme colour slots, frame insets) with the gate's own resolver."""
    from .critic.auditor import _BackdropResolver
    from .rewriter.slot_contract import _iter_tree_world

    res = _BackdropResolver(zmap, "FFFFFF")
    root = ET.fromstring(zmap[part])
    try:
        _drop_stacked_photos(root, box)
    except Exception:  # noqa: BLE001 - read the page as it is
        pass
    ctx = res.slide_ctx(part, root)
    scheme = dict(ctx.get("scheme") or {})
    tree = root.find("{http://schemas.openxmlformats.org/presentationml/2006/main}cSld/"
                     "{http://schemas.openxmlformats.org/presentationml/2006/main}spTree")
    best = None
    others: list[tuple[str, list[float], bool]] = []
    for ln, el, bx in _iter_tree_world(tree) if tree is not None else []:
        d = sum(abs(a - b) for a, b in zip(bx, box))
        if d <= 4.0 and (best is None or d < best[0]):
            best = (d, el)
        has_text = any((t.text or "").strip() for t in el.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}t"))
        others.append((ln, list(bx), has_text))
    insets = frame_insets(box, others)
    if best is None:
        return clamp_hex(ctx["stage"].hex, "FFFFFF"), scheme, insets
    return clamp_hex(res.text_backdrop(ctx, best[1]).hex, "FFFFFF"), scheme, insets


def _is_grey(hx: str) -> bool:
    r, g, b = (int(hx[i:i + 2], 16) for i in (0, 2, 4))
    return max(r, g, b) - min(r, g, b) < 24


def palette_for(bg_hex: str, scheme: dict[str, str]) -> dict[str, Any]:
    """Series colours (theme accents that pass 3:1 on `bg_hex`, in theme order, topped up with lightened /
    darkened accents), the text colour (theme text slot with the best contrast) and a grid colour."""
    bg = clamp_hex(bg_hex, "FFFFFF")
    accents = [clamp_hex(scheme[a]) for a in _ACCENTS if scheme.get(a)]
    # accents that read as they are first, then the others lightened (dark page) / darkened (light page); greys last
    pool = sorted(accents or ["4472C4", "ED7D31", "70AD47", "A5A5A5"], key=lambda h: _is_grey(h))
    series = [a for a in pool if wcag_contrast(a, bg) >= SERIES_CONTRAST]
    toward = "FFFFFF" if wcag_contrast("FFFFFF", bg) >= wcag_contrast("000000", bg) else "000000"
    for a in pool:
        if len(series) >= 4:
            break
        if a in series:
            continue
        for t in (0.25, 0.45, 0.65, 0.85):
            c = mix_hex(a, toward, t)
            if wcag_contrast(c, bg) >= SERIES_CONTRAST and c not in series:
                series.append(c)
                break
    series.sort(key=_is_grey)
    # the template's own text colour when it reads (first theme text slot at 4.5:1), else the best contrast
    texts = [clamp_hex(scheme[k]) for k in _TEXT_SLOTS if scheme.get(k)]
    text = next((h for h in texts if wcag_contrast(h, bg) >= 4.5), None) or max(
        texts + ["FFFFFF", "1F2937"], key=lambda h: wcag_contrast(h, bg)
    )
    return {
        "background": bg,
        "background_luminance": round(relative_luminance(bg), 3),
        "dark_background": relative_luminance(bg) < 0.25,
        "series": series,
        "text": text,
        "text_contrast": round(wcag_contrast(text, bg), 1),
        "grid": mix_hex(text, bg, 0.75),
        "theme_accents": accents,
    }


def style_for_slot(box_pt: list[float], slide_w_pt: float, pal: dict[str, Any], fonts: list[str],
                   insets_pt: Optional[list[float]] = None) -> dict[str, Any]:
    """figsize / dpi / font floors / fit hints / rcParams for one slot (`box_pt` = x, y, w, h in points;
    `insets_pt` = what a picture frame cuts off each side, ``frame_insets``)."""
    w_pt, h_pt = float(box_pt[2]), float(box_pt[3])
    w_in, h_in = round(w_pt / 72.0, 2), round(h_pt / 72.0, 2)
    l_in, t_in, r_in, b_in = ((v + 3.0) / 72.0 if v > 0 else 0.0 for v in (insets_pt or [0.0] * 4))  # + frame border
    base_pad = max(0.08, 0.05 * min(w_in, h_in))
    # constrained_layout pads are symmetric: the larger side wins
    w_pad, h_pad = round(max(base_pad, l_in, r_in), 3), round(max(base_pad, t_in, b_in), 3)
    k = max(1.0, slide_w_pt) / 960.0  # a 4:3 (720 pt) slide shows the same point size larger
    sizes = {name: round(v * k, 1) for name, v in MIN_PT.items()}
    dpi = int(min(300, math.floor(MAX_PX / max(w_in, h_in, 0.1))))
    tick = sizes["tick"]
    # what is left after the frame pads, tick labels, axis labels and a title
    plot_h, plot_w = (h_pt - 144.0 * h_pad) * 0.72, (w_pt - 144.0 * w_pad) * 0.80
    fits = {
        "max_y_ticks": max(2, int(plot_h // (tick * 2.0)) + 1),
        "max_x_labels_4_chars": max(1, int(plot_w // (tick * 4.6))),
        "max_x_labels_2_chars": max(1, int(plot_w // (tick * 2.6))),
        "max_series": max(1, min(len(pal["series"]), 4 if w_in >= 4.0 else 3)),
    }
    rc: dict[str, Any] = {
        "figure.figsize": [w_in, h_in],
        "figure.dpi": dpi,
        "savefig.dpi": dpi,
        "figure.constrained_layout.use": True,
        # template picture frames often draw their border over the slot's edge: keep tick labels off it
        "figure.constrained_layout.w_pad": w_pad,
        "figure.constrained_layout.h_pad": h_pad,
        "savefig.transparent": True,
        "font.family": "sans-serif",
        "font.sans-serif": fonts,
        "axes.unicode_minus": False,
        "font.size": sizes["tick"],
        "axes.titlesize": sizes["title"],
        "axes.labelsize": sizes["label"],
        "xtick.labelsize": sizes["tick"],
        "ytick.labelsize": sizes["tick"],
        "legend.fontsize": sizes["legend"],
        "lines.linewidth": LINE_PT,
        "lines.markersize": 6.0,
        "axes.linewidth": 1.0,
        "text.color": "#" + pal["text"],
        "axes.labelcolor": "#" + pal["text"],
        "axes.titlecolor": "#" + pal["text"],
        "xtick.color": "#" + pal["text"],
        "ytick.color": "#" + pal["text"],
        "axes.edgecolor": "#" + pal["grid"],
        "grid.color": "#" + pal["grid"],
        "axes.grid": True,
        "axes.grid.axis": "y",
        "grid.linewidth": 0.8,
        "axes.spines.top": False,
        "axes.spines.right": False,
        "axes.facecolor": "none",
        "figure.facecolor": "none",
        "legend.frameon": False,
    }
    cycle = ", ".join(f'"#{c}"' for c in pal["series"])
    lines = [f"    {json.dumps(key)}: {json.dumps(val, ensure_ascii=False)}," for key, val in rc.items()]
    py = (
        "import matplotlib as mpl\n"
        "mpl.rcParams.update({\n" + "\n".join(lines).replace(": true,", ": True,").replace(": false,", ": False,") + "\n"
        f"    \"axes.prop_cycle\": mpl.cycler(color=[{cycle}]),\n"
        "})\n"
        "# 保存时不要 bbox_inches=\"tight\"（会改尺寸、比例对不上槽位）：plt.savefig(路径)"
    )
    return {"size_in": [w_in, h_in], "figsize": [w_in, h_in], "dpi": dpi, "pixels": [round(w_in * dpi), round(h_in * dpi)],
            "min_font_pt": sizes, "fits": fits, "rcparams": rc, "python": py}


def figure_style(
    contract_path: str | Path,
    *,
    slide: Optional[int] = None,
    pic: Optional[int] = None,
    pptx: Optional[str] = None,
) -> dict[str, Any]:
    """One entry per picture slot the AI can fill with a drawn figure (content pictures; with `pic` the named slot
    whatever its role)."""
    c_path = Path(contract_path)
    contract = json.loads(c_path.read_text(encoding="utf-8"))
    sw = float((contract.get("slide_size_pt") or [960.0, 540.0])[0])
    fp = contract.get("font_profile") or {}
    fonts = [f for f in dict.fromkeys([fp.get("body_ea"), fp.get("body_latin"), "Microsoft YaHei", "SimHei", "DejaVu Sans"]) if f]
    deck = _deck_path(c_path, contract, pptx)
    zmap: dict[str, bytes] = {}
    if deck is not None:
        with zipfile.ZipFile(deck) as z:
            zmap = {n: z.read(n) for n in z.namelist() if n.endswith((".xml", ".rels")) or n.startswith("ppt/media/")}
    out: list[dict[str, Any]] = []
    for sl in contract.get("slides") or []:
        s_no = int(sl.get("slide") or 0)
        if slide is not None and s_no != slide:
            continue
        for p in sl.get("replaceable_pics") or []:
            k = int(p.get("pic_idx", -1))
            if pic is not None and k != pic:
                continue
            if pic is None and (p.get("role") not in _FIGURE_ROLES or min(p["box_pt"][2], p["box_pt"][3]) < 72.0):
                continue
            bg, scheme, insets = "FFFFFF", {}, [0.0] * 4
            part = str(sl.get("part") or "")
            if part in zmap:
                try:
                    bg, scheme, insets = _slot_backdrop(zmap, part, list(p["box_pt"]))
                    bg = bg or "FFFFFF"
                except Exception:  # noqa: BLE001  (no deck detail: white page, default accents)
                    bg, scheme, insets = "FFFFFF", {}, [0.0] * 4
            pal = palette_for(bg, scheme)
            st = style_for_slot(list(p["box_pt"]), sw, pal, fonts, insets)
            st.pop("rcparams", None)  # the same settings are in st["python"], ready to paste
            save_as = posixpath.join(c_path.parent.as_posix(), f"fig_s{s_no:02d}_p{k}.png")
            out.append({
                "slide": s_no, "pic": k, "role": p.get("role"), **st, "frame_insets_pt": insets,
                "palette": pal, "save_as": save_as,
                "spec": {"pics": {str(k): {"src": save_as, "fit": "contain"}}},
                "advice": (
                    f"第 {s_no} 页图片位 {k}：{st['size_in'][0]}x{st['size_in'][1]} 英寸。按 figsize={st['figsize']}、dpi={st['dpi']} 画，"
                    f"坐标轴字至少 {st['min_font_pt']['tick']:g}pt、图例 {st['min_font_pt']['legend']:g}pt、标题 {st['min_font_pt']['title']:g}pt；"
                    f"这么大纵轴最多约 {st['fits']['max_y_ticks']} 个刻度、横轴最多约 {st['fits']['max_x_labels_4_chars']} 个四字类别、"
                    f"{st['fits']['max_series']} 组系列，数据更多就拆图或换大图位的版式。"
                    f"颜色只用 palette.series（主题色，在{'深色' if pal['dark_background'] else '浅色'}背景 #{pal['background']} 上看得清），"
                    f"文字用 #{pal['text']}，透明背景保存"
                ),
            })
    return {"contract": c_path.as_posix(), "deck": deck.as_posix() if deck else None, "slide_w_pt": sw, "slots": out,
            "note": "" if out else "没有可放图的图片位（只列 content_photo；用 --slide N --pic K 指定任意图片位）"}
