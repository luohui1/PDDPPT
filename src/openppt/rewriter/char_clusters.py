"""Detect split single-character display clusters and resolve lossless distribute-or-merge rewrite plans."""
from __future__ import annotations

import copy
import re
from typing import Any, Optional

from lxml import etree as ET

from ..ooxml.package import A_NS, P_NS

EMU_PER_PT = 12700.0

FIXED_STRUCTURAL_ANY_SLIDE: set[str] = {"目录", "汇报目录"}
FIXED_STRUCTURAL_TOC_SLIDE: set[str] = {"目录", "汇报目录", "提纲", "导航", "致谢", "感谢"}
FIXED_STRUCTURAL_UPPER: set[str] = {"VS", "PK"}

_TEMPLATE_BUDGET_PREFIX_RE = re.compile(
    r"^\[[^\[\]\r\n]*?(?:单字|第?\d+[行段])<=[0-9.]+字\]\s*"
)


def cjk_units_cluster(text: str) -> float:
    """Estimate Chinese-equivalent visual width units (CJK=1.0, ASCII=0.55, punct/space=0.35)."""
    u = 0.0
    for ch in text or "":
        if "\u4e00" <= ch <= "\u9fff" or "\u3000" <= ch <= "\u303f" or "\uff00" <= ch <= "\uffef":
            u += 1.0
        elif ch in ("\n", "\r", "\t"):
            continue
        elif ch.isspace() or ch in ",.;:!?-_/\\|()[]{}'\"~`@#$%^&*+=<>":
            u += 0.35
        else:
            u += 0.55
    return round(u, 2)


def strip_slot_template_prefix(val: Any) -> Any:
    """Strip `[role pt | N行<=M字] ` template prefixes from str/list/dict rewrite values."""
    if isinstance(val, str):
        return _TEMPLATE_BUDGET_PREFIX_RE.sub("", val)
    if isinstance(val, list):
        return [strip_slot_template_prefix(x) for x in val]
    if isinstance(val, dict):
        if "t" in val and isinstance(val["t"], (str, list)):
            out = dict(val)
            out["t"] = strip_slot_template_prefix(val["t"])
            return out
        return {k: strip_slot_template_prefix(v) for k, v in val.items()}
    return val


def _stripped_text(text: str) -> str:
    return re.sub(r"\s+", "", str(text or ""))


def _is_cluster_candidate_char(stripped: str) -> bool:
    """True for single non-digit CJK or alphanumeric glyph (`len == 1`, not pure step digit)."""
    if len(stripped) != 1:
        return False
    if stripped.isdigit():
        return False
    ch = stripped[0]
    return ch.isalnum() or ("\u4e00" <= ch <= "\u9fff")


def _box_tuple(raw_box: Any) -> tuple[float, float, float, float]:
    vals = list(raw_box or [0.0, 0.0, 0.0, 0.0])
    while len(vals) < 4:
        vals.append(0.0)
    return (float(vals[0]), float(vals[1]), float(vals[2]), float(vals[3]))


def _has_intervening_slot_horizontal(
    cur_box: tuple[float, float, float, float],
    nxt_box: tuple[float, float, float, float],
    other_boxes: list[tuple[str, tuple[float, float, float, float]]],
    exclude_ids: set[str],
) -> bool:
    cur_cx = cur_box[0] + cur_box[2] * 0.5
    cur_cy = cur_box[1] + cur_box[3] * 0.5
    nxt_cx = nxt_box[0] + nxt_box[2] * 0.5
    nxt_cy = nxt_box[1] + nxt_box[3] * 0.5
    lo_cx = min(cur_cx, nxt_cx) + 2.0
    hi_cx = max(cur_cx, nxt_cx) - 2.0
    if hi_cx <= lo_cx:
        return False
    avg_cy = 0.5 * (cur_cy + nxt_cy)
    max_h = max(cur_box[3], nxt_box[3], 12.0)
    span_w = max(abs(nxt_box[0] + nxt_box[2] - cur_box[0]), 24.0)
    for oid, obx in other_boxes:
        if oid in exclude_ids:
            continue
        ocx = obx[0] + obx[2] * 0.5
        ocy = obx[1] + obx[3] * 0.5
        if not (lo_cx < ocx < hi_cx):
            continue
        if abs(ocy - avg_cy) > max_h * 0.65:
            continue
        # Ignore wide background/subtitle banners that span across both glyphs rather than sitting between them
        if obx[0] <= cur_cx and (obx[0] + obx[2]) >= nxt_cx:
            continue
        if obx[2] <= span_w * 1.15:
            return True
    return False


def _has_intervening_slot_vertical(
    cur_box: tuple[float, float, float, float],
    nxt_box: tuple[float, float, float, float],
    other_boxes: list[tuple[str, tuple[float, float, float, float]]],
    exclude_ids: set[str],
) -> bool:
    cur_cx = cur_box[0] + cur_box[2] * 0.5
    cur_cy = cur_box[1] + cur_box[3] * 0.5
    nxt_cx = nxt_box[0] + nxt_box[2] * 0.5
    nxt_cy = nxt_box[1] + nxt_box[3] * 0.5
    lo_cy = min(cur_cy, nxt_cy) + 2.0
    hi_cy = max(cur_cy, nxt_cy) - 2.0
    if hi_cy <= lo_cy:
        return False
    avg_cx = 0.5 * (cur_cx + nxt_cx)
    max_w = max(cur_box[2], nxt_box[2], 12.0)
    span_h = max(abs(nxt_box[1] + nxt_box[3] - cur_box[1]), 24.0)
    for oid, obx in other_boxes:
        if oid in exclude_ids:
            continue
        ocx = obx[0] + obx[2] * 0.5
        ocy = obx[1] + obx[3] * 0.5
        if not (lo_cy < ocy < hi_cy):
            continue
        if abs(ocx - avg_cx) > max_w * 0.85:
            continue
        if obx[1] <= cur_cy and (obx[1] + obx[3]) >= nxt_cy:
            continue
        if obx[3] <= span_h * 1.15:
            return True
    return False


def _recommended_cluster_max_chars(
    k: int,
    *,
    cluster_kind: str,
    orientation: str,
    max_pt: float,
    is_cover: bool,
    is_closing: bool,
) -> int:
    if cluster_kind == "fixed_structural":
        return k
    if orientation == "vertical":
        if is_cover or is_closing:
            return min(8, max(4, k + 2))
        return 4 if k <= 2 else min(6, k + 2)
    if is_cover and (max_pt >= 24.0 or k >= 3):
        return min(12, max(k * 2 + 2, 10))
    if is_closing and (max_pt >= 24.0 or k >= 3):
        return min(10, max(k * 2, 8))
    if k <= 2 and max_pt < 34.0:
        return 4
    return min(12, max(4, k * 2 + 2))


def detect_char_clusters(
    slots: list[dict[str, Any]],
    *,
    slide_idx: int,
    total_slides: int,
    target_scene: str = "",
    slide_size_pt: tuple[float, float] = (960.0, 540.0),
) -> list[dict[str, Any]]:
    """Detect groups of `K >= 2` single-character shapes forming a split display word or title."""
    sw_pt, sh_pt = float(slide_size_pt[0]), float(slide_size_pt[1])
    candidates: list[dict[str, Any]] = []
    non_candidate_boxes: list[tuple[str, tuple[float, float, float, float]]] = []
    slide_upper_tokens: set[str] = set()

    for idx, sl in enumerate(slots or []):
        sid = str(sl.get("slot_id") or f"s{slide_idx:02d}_t{idx:02d}")
        bx = _box_tuple(sl.get("box_pt"))
        if bx[0] >= sw_pt - 2.0 or bx[1] >= sh_pt - 2.0 or (bx[0] + bx[2]) <= 2.0 or (bx[1] + bx[3]) <= 2.0:
            continue
        stripped = _stripped_text(sl.get("text") or "")
        if not stripped:
            continue
        slide_upper_tokens.add(stripped.upper())
        pt = float(sl.get("max_pt") or 0.0)
        if _is_cluster_candidate_char(stripped) and pt >= 18.0:
            candidates.append({
                "slot_id": sid,
                "char": stripped,
                "box": bx,
                "pt": pt,
                "order_idx": idx,
            })
        else:
            non_candidate_boxes.append((sid, bx))

    if len(candidates) < 2:
        return []

    is_toc_context = (
        target_scene == "toc"
        or bool(slide_upper_tokens & {"目录", "汇报目录", "CONTENTS", "CONTENT", "CATALOG", "TABLEOFCONTENTS"})
    )
    is_cover = (target_scene == "cover") or (not target_scene and slide_idx == 1 and not is_toc_context)
    is_closing = (target_scene == "closing") or (
        not target_scene and not is_cover and not is_toc_context and slide_idx == total_slides and total_slides >= 3
    )

    used_ids: set[str] = set()
    raw_groups: list[tuple[str, list[dict[str, Any]]]] = []

    # Pass 1: Horizontal / staggered rows sorted left-to-right
    horiz_sorted = sorted(candidates, key=lambda c: (round(c["box"][0], 1), round(c["box"][1], 1), c["order_idx"]))
    for start_c in horiz_sorted:
        if start_c["slot_id"] in used_ids:
            continue
        chain = [start_c]
        g_min_pt = start_c["pt"]
        g_max_pt = start_c["pt"]
        while True:
            cur = chain[-1]
            cur_bx = cur["box"]
            cur_cy = cur_bx[1] + cur_bx[3] * 0.5
            chain_mean_cy = sum(item["box"][1] + item["box"][3] * 0.5 for item in chain) / len(chain)
            chain_max_h = max(item["box"][3] for item in chain)
            best_nxt: Optional[dict[str, Any]] = None
            best_dist = 1e9
            for cand in horiz_sorted:
                cid = cand["slot_id"]
                if cid in used_ids or any(cid == m["slot_id"] for m in chain):
                    continue
                nxt_bx = cand["box"]
                dx = nxt_bx[0] - cur_bx[0]
                max_dx = max(cur_bx[2], nxt_bx[2]) * 2.4 + 28.0
                if dx < 0.0 or dx > max_dx:
                    continue
                nxt_cy = nxt_bx[1] + nxt_bx[3] * 0.5
                if abs(nxt_cy - cur_cy) > max(cur_bx[3], nxt_bx[3]) * 0.95:
                    continue
                if abs(nxt_cy - chain_mean_cy) > max(chain_max_h, nxt_bx[3]) * 1.2:
                    continue
                new_max_pt = max(g_max_pt, cand["pt"])
                new_min_pt = min(g_min_pt, cand["pt"])
                if new_min_pt <= 0.0 or (new_max_pt / new_min_pt) > 1.45:
                    continue
                if _has_intervening_slot_horizontal(
                    cur_bx,
                    nxt_bx,
                    non_candidate_boxes,
                    exclude_ids={m["slot_id"] for m in chain} | {cid},
                ):
                    continue
                dist = dx + abs(nxt_cy - cur_cy) * 0.35
                if dist < best_dist:
                    best_dist = dist
                    best_nxt = cand
            if best_nxt is None:
                break
            chain.append(best_nxt)
            g_max_pt = max(g_max_pt, best_nxt["pt"])
            g_min_pt = min(g_min_pt, best_nxt["pt"])

        if len(chain) >= 2:
            for item in chain:
                used_ids.add(item["slot_id"])
            raw_groups.append(("horizontal", chain))

    # Pass 2: Vertical 2-4 char emblem stacks among remaining unclustered candidates
    vert_sorted = sorted(
        (c for c in candidates if c["slot_id"] not in used_ids),
        key=lambda c: (round(c["box"][1], 1), round(c["box"][0], 1), c["order_idx"]),
    )
    for start_c in vert_sorted:
        if start_c["slot_id"] in used_ids:
            continue
        chain = [start_c]
        g_min_pt = start_c["pt"]
        g_max_pt = start_c["pt"]
        while len(chain) < 4:
            cur = chain[-1]
            cur_bx = cur["box"]
            cur_cx = cur_bx[0] + cur_bx[2] * 0.5
            chain_mean_cx = sum(item["box"][0] + item["box"][2] * 0.5 for item in chain) / len(chain)
            chain_max_w = max(item["box"][2] for item in chain)
            best_nxt = None
            best_dist = 1e9
            for cand in vert_sorted:
                cid = cand["slot_id"]
                if cid in used_ids or any(cid == m["slot_id"] for m in chain):
                    continue
                nxt_bx = cand["box"]
                dy = nxt_bx[1] - cur_bx[1]
                max_dy = max(cur_bx[3], nxt_bx[3]) * 1.9
                if dy < 0.0 or dy > max_dy:
                    continue
                nxt_cx = nxt_bx[0] + nxt_bx[2] * 0.5
                if abs(nxt_cx - cur_cx) > max(cur_bx[2], nxt_bx[2]) * 0.85:
                    continue
                if abs(nxt_cx - chain_mean_cx) > max(chain_max_w, nxt_bx[2]) * 0.95:
                    continue
                new_max_pt = max(g_max_pt, cand["pt"])
                new_min_pt = min(g_min_pt, cand["pt"])
                if new_min_pt <= 0.0 or (new_max_pt / new_min_pt) > 1.45:
                    continue
                if _has_intervening_slot_vertical(
                    cur_bx,
                    nxt_bx,
                    non_candidate_boxes,
                    exclude_ids={m["slot_id"] for m in chain} | {cid},
                ):
                    continue
                dist = dy + abs(nxt_cx - cur_cx) * 0.35
                if dist < best_dist:
                    best_dist = dist
                    best_nxt = cand
            if best_nxt is None:
                break
            chain.append(best_nxt)
            g_max_pt = max(g_max_pt, best_nxt["pt"])
            g_min_pt = min(g_min_pt, best_nxt["pt"])

        if 2 <= len(chain) <= 4:
            for item in chain:
                used_ids.add(item["slot_id"])
            raw_groups.append(("vertical", chain))

    # Sort discovered clusters in slide visual reading order
    raw_groups.sort(key=lambda pair: (round(pair[1][0]["box"][1] / 28.0), round(pair[1][0]["box"][0], 1)))

    clusters_out: list[dict[str, Any]] = []
    for c_idx, (orientation, chain) in enumerate(raw_groups):
        member_ids = [m["slot_id"] for m in chain]
        combined_text = "".join(m["char"] for m in chain)
        max_pt = round(max(m["pt"] for m in chain), 1)
        ux0 = min(m["box"][0] for m in chain)
        uy0 = min(m["box"][1] for m in chain)
        ux1 = max(m["box"][0] + m["box"][2] for m in chain)
        uy1 = max(m["box"][1] + m["box"][3] for m in chain)
        union_box = [round(ux0, 1), round(uy0, 1), round(max(1.0, ux1 - ux0), 1), round(max(1.0, uy1 - uy0), 1)]

        is_fixed = (
            combined_text in FIXED_STRUCTURAL_ANY_SLIDE
            or combined_text.upper() in FIXED_STRUCTURAL_UPPER
            or (is_toc_context and combined_text in FIXED_STRUCTURAL_TOC_SLIDE)
        )
        cluster_kind = "fixed_structural" if is_fixed else "merged_title"
        rec_max = _recommended_cluster_max_chars(
            len(member_ids),
            cluster_kind=cluster_kind,
            orientation=orientation,
            max_pt=max_pt,
            is_cover=is_cover,
            is_closing=is_closing,
        )
        clusters_out.append({
            "cluster_id": f"s{slide_idx:02d}_c{c_idx:02d}",
            "cluster_kind": cluster_kind,
            "lead_slot_id": member_ids[0],
            "member_slot_ids": member_ids,
            "follower_slot_ids": member_ids[1:],
            "combined_text": combined_text,
            "max_pt": max_pt,
            "orientation": orientation,
            "union_box_pt": union_box,
            "recommended_max_chars": rec_max,
        })

    return clusters_out


def _lookup_slot_raw(by_key: dict[str, Any], sid: str) -> tuple[Optional[str], Any]:
    """Look up slot entry in `by_key` by `slot_id` or fallback numeric index key (`"0"`, `"1"`, ...)."""
    if sid in by_key:
        return (sid, by_key[sid])
    if "_t" in sid:
        tail = sid.rsplit("_t", 1)[-1]
        if tail.isdigit():
            idx_key = str(int(tail))
            if idx_key in by_key:
                return (idx_key, by_key[idx_key])
    return (None, None)


_MID_DOT_CHARS = (chr(0xB7), chr(0x30FB))


def _scrub_mid_dots(s: str) -> str:
    for d_ch in _MID_DOT_CHARS:
        s = s.replace(d_ch, " ")
    return s


def _extract_text_and_opts(raw_val: Any) -> tuple[Optional[str], dict[str, Any], bool]:
    """Return `(cleaned_text_or_None, style_opts_dict, is_explicit_hide)`."""
    if raw_val is None:
        return (None, {}, False)
    cleaned = strip_slot_template_prefix(raw_val)
    if isinstance(cleaned, dict):
        opts = {k: v for k, v in cleaned.items() if k not in ("t", "text")}
        if cleaned.get("hide"):
            return ("", opts, True)
        t_field = cleaned.get("t", cleaned.get("text", None))
        if t_field is None:
            return (None, opts, False)
        if isinstance(t_field, list):
            txt = "\n".join(str(x).strip() for x in t_field if str(x).strip())
        else:
            txt = str(t_field)
        txt = _scrub_mid_dots(txt).strip()
        return (txt, opts, False)
    if isinstance(cleaned, list):
        txt = "\n".join(str(x).strip() for x in cleaned if str(x).strip())
        txt = _scrub_mid_dots(txt).strip()
        return (txt, {}, False)
    txt = _scrub_mid_dots(str(cleaned)).strip()
    return (txt, {}, False)


def _split_two_balanced_lines(text: str) -> str:
    """Split a long display title (>10.5 CJK units) into 2 visually balanced lines."""
    if "\n" in text:
        return text
    s = text.strip()
    if len(s) <= 2:
        return s
    # Prefer splitting at a natural space or slash/dash near the midpoint
    mid = len(s) / 2.0
    best_sep_idx: Optional[int] = None
    best_sep_dist = 1e9
    for i, ch in enumerate(s):
        if 2 <= i <= len(s) - 2 and (ch.isspace() or ch in "|-/:："):
            d = abs(i - mid)
            if d < best_sep_dist:
                best_sep_dist = d
                best_sep_idx = i
    if best_sep_idx is not None and best_sep_dist <= max(2.5, len(s) * 0.22):
        ch = s[best_sep_idx]
        left = s[:best_sep_idx].strip()
        right = s[best_sep_idx + 1 :].strip() if (ch.isspace() or ch in "|-/") else s[best_sep_idx:].strip()
        if left and right:
            return f"{left}\n{right}"

    total_u = cjk_units_cluster(s)
    target_half = total_u * 0.5
    acc_u = 0.0
    split_pos = max(1, len(s) // 2)
    best_u_diff = 1e9
    for i in range(1, len(s)):
        acc_u = cjk_units_cluster(s[:i])
        diff = abs(acc_u - target_half)
        if diff < best_u_diff:
            best_u_diff = diff
            split_pos = i
    return f"{s[:split_pos].strip()}\n{s[split_pos:].strip()}"


def _compute_horizontal_merge_geometry(
    txt: str,
    union_box: tuple[float, float, float, float],
    orig_max_pt: float,
    slide_size_pt: tuple[float, float],
    obstacle_boxes: list[tuple[float, float, float, float]],
) -> tuple[str, tuple[float, float, float, float], float, str, bool]:
    """Compute `(formatted_txt, merged_box_pt, recommended_sz_pt, algn, is_multiline)` for horizontal display clusters."""
    ux, uy, uw, uh = union_box
    slide_w, slide_h = float(slide_size_pt[0]), float(slide_size_pt[1])
    slide_area = max(1.0, slide_w * slide_h)
    margin_pt = 28.0

    left_limit = min(ux, margin_pt) if ux < margin_pt else margin_pt
    right_limit = max(ux + uw, slide_w - margin_pt) if (ux + uw) > (slide_w - margin_pt) else (slide_w - margin_pt)

    for ox, oy, ow, oh in obstacle_boxes:
        if ow <= 4.0 or oh <= 4.0:
            continue
        # Ignore full-slide background layers
        if (ow * oh) >= 0.46 * slide_area:
            continue
        # Ignore backing banners/glows that already overlap the union box
        ix = min(ux + uw, ox + ow) - max(ux, ox)
        iy = min(uy + uh, oy + oh) - max(uy, oy)
        if ix > 8.0 and iy > 8.0:
            continue
        # Only clamp against obstacles in the same vertical band
        v_ov = min(uy + uh - 3.0, oy + oh) - max(uy + 3.0, oy)
        if v_ov <= 6.0:
            continue
        if ox >= ux + uw - 8.0:
            right_limit = min(right_limit, ox - 12.0)
        elif (ox + ow) <= ux + 8.0:
            left_limit = max(left_limit, ox + ow + 12.0)

    right_limit = max(right_limit, ux + uw)
    left_limit = min(left_limit, ux)

    union_cx = ux + uw * 0.5
    is_centered = abs(union_cx - slide_w * 0.5) <= slide_w * 0.14
    is_left = (not is_centered) and (ux < slide_w * 0.32 or (right_limit - ux) >= (ux + uw - left_limit))

    cjk_u = max(0.8, cjk_units_cluster(txt))
    is_multiline = ("\n" in txt) or (cjk_u > 10.5)
    formatted_txt = _split_two_balanced_lines(txt) if is_multiline else txt
    line_u = max((cjk_units_cluster(seg) for seg in formatted_txt.split("\n")), default=cjk_u)

    # Desired width at original font size with comfortable padding so single-line text never clips
    desired_w = max(uw, line_u * orig_max_pt * 1.12 + 16.0)

    if is_centered:
        algn = "ctr"
        half_span = max(uw * 0.5, min(union_cx - left_limit, right_limit - union_cx))
        max_avail_w = max(uw, half_span * 2.0)
        target_w = min(max_avail_w, desired_w)
        target_x = union_cx - target_w * 0.5
    elif is_left:
        algn = "l"
        avail_from_ux = max(uw, right_limit - ux)
        fit_at_ux = (avail_from_ux - 12.0) / max(1.0, line_u * 1.08)
        if desired_w <= avail_from_ux or fit_at_ux >= min(orig_max_pt, max(28.0, orig_max_pt * 0.62)):
            target_x = ux
            target_w = min(desired_w, avail_from_ux)
        else:
            # Allow subtle leftward shift toward left_limit only when right obstacle is genuinely tight
            extra_left = min(max(0.0, ux - left_limit), min(24.0, desired_w - avail_from_ux))
            target_x = ux - extra_left
            target_w = min(desired_w, max(uw, right_limit - target_x))
    else:
        algn = "r"
        right_edge = ux + uw
        avail_to_left = max(uw, right_edge - left_limit)
        target_w = min(avail_to_left, desired_w)
        target_x = right_edge - target_w

    min_sz_floor = min(orig_max_pt, 24.0 if orig_max_pt >= 28.0 else 14.0)
    raw_fit_sz = (target_w - 12.0) / max(1.0, line_u * 1.08)

    # If 1-line text at 24pt would still overflow a very narrow obstacle-clamped span, fall back to 2 balanced lines
    if not is_multiline and raw_fit_sz < min_sz_floor and len(txt) >= 4:
        is_multiline = True
        formatted_txt = _split_two_balanced_lines(txt)
        line_u = max((cjk_units_cluster(seg) for seg in formatted_txt.split("\n")), default=cjk_u * 0.55)
        raw_fit_sz = (target_w - 12.0) / max(1.0, line_u * 1.08)

    recommended_sz_pt = round(min(orig_max_pt, max(min_sz_floor, raw_fit_sz)), 1)
    if is_multiline:
        need_h = recommended_sz_pt * 2.55 + 8.0
        target_h = max(uh, min(need_h, max(uh, slide_h - margin_pt - uy)))
    else:
        target_h = max(uh, recommended_sz_pt * 1.42 + 6.0)

    merged_box = (
        round(target_x, 1),
        round(uy, 1),
        round(max(24.0, target_w), 1),
        round(max(18.0, target_h), 1),
    )
    return (formatted_txt, merged_box, recommended_sz_pt, algn, is_multiline)


def _compute_vertical_merge_geometry(
    txt: str,
    union_box: tuple[float, float, float, float],
    orig_max_pt: float,
    slide_size_pt: tuple[float, float],
) -> tuple[str, tuple[float, float, float, float], float, str, bool]:
    """Compute `(formatted_txt, merged_box_pt, recommended_sz_pt, algn, is_multiline)` for vertical emblem stacks."""
    ux, uy, uw, uh = union_box
    _slide_w, slide_h = float(slide_size_pt[0]), float(slide_size_pt[1])
    compact = re.sub(r"\s+", "", txt)
    chars = list(compact) if compact else [txt]
    formatted_txt = "\n".join(chars) if len(chars) >= 2 else compact
    n_lines = max(1, len(chars))

    max_avail_h = max(uh, slide_h - 28.0 - uy)
    desired_h = max(uh, n_lines * orig_max_pt * 1.28 + 10.0)
    target_h = min(max_avail_h, desired_h)

    min_sz_floor = min(orig_max_pt, 16.0)
    fit_by_h = (target_h - 8.0) / max(1.0, n_lines * 1.26)
    fit_by_w = (max(uw, orig_max_pt * 1.35) - 4.0) / 1.08
    recommended_sz_pt = round(min(orig_max_pt, max(min_sz_floor, min(fit_by_h, fit_by_w))), 1)
    target_w = max(uw, recommended_sz_pt * 1.45 + 6.0)
    target_x = ux + (uw - target_w) * 0.5
    merged_box = (
        round(max(4.0, target_x), 1),
        round(uy, 1),
        round(target_w, 1),
        round(target_h, 1),
    )
    return (formatted_txt, merged_box, recommended_sz_pt, "ctr", n_lines > 1)


def resolve_cluster_rewrite_plan(
    clusters: list[dict[str, Any]],
    by_key: dict[str, Any],
    hide_slot_ids: set[str],
    sp_boxes: dict[str, tuple[float, float, float, float]],
    *,
    slide_size_pt: tuple[float, float] = (960.0, 540.0),
    obstacle_boxes: list[tuple[float, float, float, float]] | None = None,
) -> dict[str, Any]:
    """Resolve distribute-vs-merge-vs-error actions for split single-character clusters on a slide.

    Returns a dict containing:
    - `slot_overrides`: `{slot_id: new_spec}` to apply onto `by_key`
    - `merged_boxes_pt`: `{lead_slot_id: (x_pt, y_pt, w_pt, h_pt)}` for auto-merged wide/tall boxes
    - `auto_remove_slot_ids`: `set[str]` of follower slot IDs merged into `lead_slot_id` (remove shapes cleanly)
    - `extra_hide_slot_ids`: `set[str]` of follower slot IDs hidden when `lead_slot_id` was hidden/emptied
    - `repeated_char_errors`: `list[dict[str, Any]]` catching `"空","空","空","空"` / `"空","空"` bugs
    - `cluster_actions`: `list[dict[str, Any]]` structured trace per cluster
    """
    slot_overrides: dict[str, Any] = {}
    merged_boxes_pt: dict[str, tuple[float, float, float, float]] = {}
    auto_remove_slot_ids: set[str] = set()
    extra_hide_slot_ids: set[str] = set()
    repeated_char_errors: list[dict[str, Any]] = []
    cluster_actions: list[dict[str, Any]] = []
    obs_list = list(obstacle_boxes or [])

    for cl in clusters or []:
        cid = str(cl.get("cluster_id") or "")
        ckind = str(cl.get("cluster_kind") or "merged_title")
        member_ids = [str(x) for x in (cl.get("member_slot_ids") or [])]
        if len(member_ids) < 2:
            continue
        lead_id = str(cl.get("lead_slot_id") or member_ids[0])
        follower_ids = [str(x) for x in (cl.get("follower_slot_ids") or member_ids[1:])]
        k = len(member_ids)
        orig_combined = str(cl.get("combined_text") or "")
        orig_max_pt = float(cl.get("max_pt") or 36.0)
        orientation = str(cl.get("orientation") or "horizontal")

        # Compute union box from live sp_boxes if available, falling back to cluster["union_box_pt"]
        live_member_boxes = [sp_boxes[mid] for mid in member_ids if mid in sp_boxes]
        if len(live_member_boxes) == len(member_ids):
            ux0 = min(b[0] for b in live_member_boxes)
            uy0 = min(b[1] for b in live_member_boxes)
            ux1 = max(b[0] + b[2] for b in live_member_boxes)
            uy1 = max(b[1] + b[3] for b in live_member_boxes)
            union_box = (ux0, uy0, max(1.0, ux1 - ux0), max(1.0, uy1 - uy0))
        else:
            union_box = _box_tuple(cl.get("union_box_pt") or [60.0, 120.0, 240.0, 64.0])

        per_member_txt: dict[str, Optional[str]] = {}
        per_member_opts: dict[str, dict[str, Any]] = {}
        per_member_hide: dict[str, bool] = {}
        for mid in member_ids:
            _k_found, raw_v = _lookup_slot_raw(by_key, mid)
            t_str, m_opts, m_hide = _extract_text_and_opts(raw_v)
            if mid in hide_slot_ids:
                m_hide = True
            per_member_txt[mid] = t_str
            per_member_opts[mid] = m_opts
            per_member_hide[mid] = m_hide

        filled_members = [
            mid for mid in member_ids
            if per_member_txt[mid] is not None and per_member_txt[mid] != "" and not per_member_hide[mid]
        ]
        filled_followers = [
            fid for fid in follower_ids
            if per_member_txt[fid] is not None and per_member_txt[fid] != "" and not per_member_hide[fid]
        ]

        # Check Case 2 repeated identical 1-char fill across all K members (even on fixed_structural like TOC "空"+"空"!)
        if len(filled_members) == k:
            member_strs = [str(per_member_txt[mid] or "").strip() for mid in member_ids]
            joined_new = "".join(member_strs)
            if (
                all(len(s) == 1 for s in member_strs)
                and len(set(member_strs)) == 1
                and not member_strs[0].isdigit()
                and joined_new != orig_combined
            ):
                repeated_char_errors.append({
                    "cluster_id": cid,
                    "lead_slot_id": lead_id,
                    "member_slot_ids": member_ids,
                    "text": joined_new,
                    "detail": (
                        f"Split-char cluster {cid} ({orig_combined!r}, {k} boxes) received identical single char "
                        f"{member_strs[0]!r} in every box -> {joined_new!r}. Fill the unified title on {lead_id} only."
                    ),
                })
                cluster_actions.append({
                    "cluster_id": cid,
                    "action": "repeated_char_error",
                    "lead_slot_id": lead_id,
                    "text": joined_new,
                })
                continue

        if ckind == "fixed_structural":
            if per_member_hide[lead_id] or per_member_txt[lead_id] == "":
                for fid in follower_ids:
                    hide_slot_ids.add(fid)
                    extra_hide_slot_ids.add(fid)
                cluster_actions.append({"cluster_id": cid, "action": "hide", "lead_slot_id": lead_id, "text": ""})
            else:
                cluster_actions.append({
                    "cluster_id": cid,
                    "action": "fixed_structural",
                    "lead_slot_id": lead_id,
                    "text": orig_combined,
                })
            continue

        # Editable "merged_title" cluster
        # Case 1: Followers omitted or empty (default 1-pass spec_template.json workflow)
        if not filled_followers:
            lead_txt = per_member_txt[lead_id]
            lead_opts = per_member_opts[lead_id]
            if per_member_hide[lead_id] or (lead_txt is not None and lead_txt == ""):
                hide_slot_ids.add(lead_id)
                for fid in follower_ids:
                    hide_slot_ids.add(fid)
                    extra_hide_slot_ids.add(fid)
                cluster_actions.append({
                    "cluster_id": cid,
                    "action": "hide",
                    "lead_slot_id": lead_id,
                    "text": "",
                    "removed_slot_ids": list(follower_ids),
                })
                continue

            if lead_txt is None:
                cluster_actions.append({
                    "cluster_id": cid,
                    "action": "untouched",
                    "lead_slot_id": lead_id,
                    "text": orig_combined,
                })
                continue

            txt = lead_txt.strip()
            # Guard against literal repeated-char string like "空空空空" typed into lead_id
            if (
                len(txt) >= 2
                and len(set(txt)) == 1
                and ("\u4e00" <= txt[0] <= "\u9fff")
                and txt != orig_combined
            ):
                repeated_char_errors.append({
                    "cluster_id": cid,
                    "lead_slot_id": lead_id,
                    "member_slot_ids": member_ids,
                    "text": txt,
                    "detail": f"Cluster {cid} lead slot {lead_id} filled with repeated identical CJK char {txt!r}.",
                })

            # Exact K-character match (no whitespace/newlines) -> distribute 1 char per original calligraphy shape!
            if (
                len(txt) == k
                and "\n" not in txt
                and all(not ch.isspace() for ch in txt)
                and orientation in ("horizontal", "vertical")
            ):
                for idx_m, mid in enumerate(member_ids):
                    ch_str = txt[idx_m]
                    hide_slot_ids.discard(mid)
                    if lead_opts:
                        slot_overrides[mid] = {**lead_opts, "t": ch_str}
                    else:
                        slot_overrides[mid] = ch_str
                cluster_actions.append({
                    "cluster_id": cid,
                    "action": "distribute",
                    "lead_slot_id": lead_id,
                    "text": txt,
                    "removed_slot_ids": [],
                })
                continue

            # Auto-merge into lead_slot_id and mark follower_slot_ids for clean removal!
            for fid in follower_ids:
                auto_remove_slot_ids.add(fid)

            # Build non-cluster obstacles on this slide (other non-member text boxes + caller obstacle_boxes)
            member_set = set(member_ids)
            combined_obstacles = list(obs_list)
            for other_sid, other_bx in sp_boxes.items():
                if other_sid not in member_set and other_sid not in hide_slot_ids:
                    combined_obstacles.append(other_bx)

            if orientation == "vertical":
                fmt_txt, merged_box, rec_sz, algn, is_multi = _compute_vertical_merge_geometry(
                    txt, union_box, orig_max_pt, slide_size_pt
                )
            else:
                fmt_txt, merged_box, rec_sz, algn, is_multi = _compute_horizontal_merge_geometry(
                    txt, union_box, orig_max_pt, slide_size_pt, combined_obstacles
                )

            merged_spec: dict[str, Any] = {
                **lead_opts,
                "t": fmt_txt,
                "wrap": is_multi,
                "margin_lr": float(lead_opts.get("margin_lr", 2.0)),
                "anchor": str(lead_opts.get("anchor", "ctr")),
                "algn": str(lead_opts.get("algn", algn)),
                "clear_autofit": not is_multi,
            }
            if "sz" not in lead_opts:
                merged_spec["sz"] = rec_sz

            slot_overrides[lead_id] = merged_spec
            merged_boxes_pt[lead_id] = merged_box
            cluster_actions.append({
                "cluster_id": cid,
                "action": "merge",
                "lead_slot_id": lead_id,
                "text": fmt_txt,
                "merged_box_pt": merged_box,
                "recommended_sz_pt": float(merged_spec["sz"]),
                "removed_slot_ids": list(follower_ids),
            })
            continue

        # Case 2 (non-error): Caller explicitly filled distinct chars across member boxes
        cluster_actions.append({
            "cluster_id": cid,
            "action": "keep_per_box",
            "lead_slot_id": lead_id,
            "text": "".join(str(per_member_txt[mid] or "") for mid in member_ids),
            "removed_slot_ids": [],
        })

    return {
        "slot_overrides": slot_overrides,
        "merged_boxes_pt": merged_boxes_pt,
        "auto_remove_slot_ids": auto_remove_slot_ids,
        "extra_hide_slot_ids": extra_hide_slot_ids,
        "repeated_char_errors": repeated_char_errors,
        "cluster_actions": cluster_actions,
    }


def _group_chain_and_sp_tree(sp_el: ET._Element) -> tuple[Optional[ET._Element], list[ET._Element]]:
    """Return `(spTree_or_None, [outermost_grpSp, ..., innermost_grpSp])` for `sp_el`."""
    groups: list[ET._Element] = []
    sp_tree: Optional[ET._Element] = None
    cur = sp_el.getparent()
    while cur is not None:
        ln = cur.tag.split("}")[-1]
        if ln == "grpSp":
            groups.append(cur)
        elif ln == "spTree":
            sp_tree = cur
            break
        cur = cur.getparent()
    groups.reverse()
    return (sp_tree, groups)


def _compute_group_transform_to_parent(
    groups: list[ET._Element],
) -> tuple[float, float, float, float, list[tuple[float, float, float, float]], bool]:
    """Compute `(tx_pt, ty_pt, sx, sy, group_world_boxes, has_rot_or_flip)` from `spTree` down `groups`."""
    tx, ty, sx, sy = 0.0, 0.0, 1.0, 1.0
    group_boxes: list[tuple[float, float, float, float]] = []
    has_rot_or_flip = False

    for g in groups:
        xf = g.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
        if xf is None:
            group_boxes.append((tx, ty, 0.0, 0.0))
            continue
        if xf.get("rot") not in (None, "0") or xf.get("flipH") in ("1", "true") or xf.get("flipV") in ("1", "true"):
            has_rot_or_flip = True
        off = xf.find(f"{{{A_NS}}}off")
        ext = xf.find(f"{{{A_NS}}}ext")
        ch_off = xf.find(f"{{{A_NS}}}chOff")
        ch_ext = xf.find(f"{{{A_NS}}}chExt")

        gx_pt = int(off.get("x", "0")) / EMU_PER_PT if off is not None else 0.0
        gy_pt = int(off.get("y", "0")) / EMU_PER_PT if off is not None else 0.0
        gw_emu = int(ext.get("cx", "0")) if ext is not None else 0
        gh_emu = int(ext.get("cy", "0")) if ext is not None else 0

        world_gx = tx + gx_pt * sx
        world_gy = ty + gy_pt * sy
        world_gw = (gw_emu / EMU_PER_PT) * sx
        world_gh = (gh_emu / EMU_PER_PT) * sy
        group_boxes.append((world_gx, world_gy, world_gw, world_gh))

        if ch_ext is not None:
            cw_emu = int(ch_ext.get("cx", "0"))
            ch_emu = int(ch_ext.get("cy", "0"))
            if cw_emu > 0 and gw_emu > 0:
                sx = sx * (gw_emu / float(cw_emu))
            if ch_emu > 0 and gh_emu > 0:
                sy = sy * (gh_emu / float(ch_emu))
        if ch_off is not None:
            cx0_pt = int(ch_off.get("x", "0")) / EMU_PER_PT
            cy0_pt = int(ch_off.get("y", "0")) / EMU_PER_PT
            tx = world_gx - cx0_pt * sx
            ty = world_gy - cy0_pt * sy
        else:
            tx = world_gx
            ty = world_gy

    return (tx, ty, sx, sy, group_boxes, has_rot_or_flip)


def _ensure_sp_xfrm(sp_el: ET._Element) -> Optional[ET._Element]:
    sp_pr = sp_el.find(f"{{{P_NS}}}spPr")
    if sp_pr is None:
        return None
    xf = sp_pr.find(f"{{{A_NS}}}xfrm")
    if xf is None:
        xf = ET.Element(f"{{{A_NS}}}xfrm")
        sp_pr.insert(0, xf)
    if xf.find(f"{{{A_NS}}}off") is None:
        xf.insert(0, ET.Element(f"{{{A_NS}}}off", x="0", y="0"))
    if xf.find(f"{{{A_NS}}}ext") is None:
        off_idx = list(xf).index(xf.find(f"{{{A_NS}}}off"))
        xf.insert(off_idx + 1, ET.Element(f"{{{A_NS}}}ext", cx="12700", cy="12700"))
    return xf


def _cleanup_empty_ancestor_groups(grp: Optional[ET._Element]) -> None:
    cur = grp
    while cur is not None and cur.tag.split("}")[-1] == "grpSp":
        has_drawable = any(
            ch.tag.split("}")[-1] not in ("nvGrpSpPr", "grpSpPr", "extLst")
            for ch in cur
        )
        if has_drawable:
            break
        parent = cur.getparent()
        if parent is None:
            break
        parent.remove(cur)
        cur = parent


def set_shape_world_box_pt(
    sp_el: ET._Element,
    target_box_pt: tuple[float, float, float, float],
) -> bool:
    """Set `<p:sp>` world-coordinate bounding box `(x_pt, y_pt, w_pt, h_pt)` cleanly.

    Handles both direct `<p:spTree>` children and shapes nested inside `<p:grpSp>`.
    When `target_box_pt` exceeds a tight ancestor `<p:grpSp>` or the group applies anisotropic/rotated
    transforms, promotes `sp_el` cleanly to `<p:spTree>` immediately above its outermost group so the
    expanded title box is never clipped or distorted.
    """
    xf = _ensure_sp_xfrm(sp_el)
    if xf is None:
        return False

    wx, wy, ww, wh = (
        float(target_box_pt[0]),
        float(target_box_pt[1]),
        max(1.0, float(target_box_pt[2])),
        max(1.0, float(target_box_pt[3])),
    )
    sp_tree, groups = _group_chain_and_sp_tree(sp_el)

    if not groups:
        off = xf.find(f"{{{A_NS}}}off")
        ext = xf.find(f"{{{A_NS}}}ext")
        if off is not None:
            off.set("x", str(int(round(wx * EMU_PER_PT))))
            off.set("y", str(int(round(wy * EMU_PER_PT))))
        if ext is not None:
            ext.set("cx", str(max(int(EMU_PER_PT), int(round(ww * EMU_PER_PT)))))
            ext.set("cy", str(max(int(EMU_PER_PT), int(round(wh * EMU_PER_PT)))))
        return True

    tx, ty, sx, sy, group_boxes, has_rot_or_flip = _compute_group_transform_to_parent(groups)
    exceeds_group = any(
        gbw <= 0.0
        or gbh <= 0.0
        or wx < gbx - 2.0
        or wy < gby - 2.0
        or (wx + ww) > (gbx + gbw + 2.0)
        or (wy + wh) > (gby + gbh + 2.0)
        for (gbx, gby, gbw, gbh) in group_boxes
    )
    anisotropic = sx <= 1e-6 or sy <= 1e-6 or abs(sx - sy) > 0.05

    if (exceeds_group or anisotropic or has_rot_or_flip) and sp_tree is not None:
        # Resolve rare <a:grpFill/> before detaching from group
        sp_pr = sp_el.find(f"{{{P_NS}}}spPr")
        if sp_pr is not None and sp_pr.find(f"{{{A_NS}}}grpFill") is not None:
            gf_el = sp_pr.find(f"{{{A_NS}}}grpFill")
            replacement_fill: Optional[ET._Element] = None
            for g in reversed(groups):
                g_pr = g.find(f"{{{P_NS}}}grpSpPr")
                if g_pr is not None:
                    for ftag in ("solidFill", "gradFill", "noFill", "pattFill", "blipFill"):
                        cand_f = g_pr.find(f"{{{A_NS}}}{ftag}")
                        if cand_f is not None:
                            replacement_fill = copy.deepcopy(cand_f)
                            break
                if replacement_fill is not None:
                    break
            if gf_el is not None:
                if replacement_fill is not None:
                    sp_pr.replace(gf_el, replacement_fill)
                else:
                    sp_pr.replace(gf_el, ET.Element(f"{{{A_NS}}}noFill"))

        outer_grp = groups[0]
        old_parent = sp_el.getparent()
        if old_parent is not None:
            old_parent.remove(sp_el)
        ins_pos = list(sp_tree).index(outer_grp) + 1 if outer_grp in list(sp_tree) else len(sp_tree)
        sp_tree.insert(ins_pos, sp_el)
        if old_parent is not None and old_parent.tag.split("}")[-1] == "grpSp":
            _cleanup_empty_ancestor_groups(old_parent)

        off = xf.find(f"{{{A_NS}}}off")
        ext = xf.find(f"{{{A_NS}}}ext")
        if off is not None:
            off.set("x", str(int(round(wx * EMU_PER_PT))))
            off.set("y", str(int(round(wy * EMU_PER_PT))))
        if ext is not None:
            ext.set("cx", str(max(int(EMU_PER_PT), int(round(ww * EMU_PER_PT)))))
            ext.set("cy", str(max(int(EMU_PER_PT), int(round(wh * EMU_PER_PT)))))
        return True

    # Fits cleanly inside ancestor group(s): apply exact inverse linear chOff/chExt mapping
    eff_sx = sx if sx > 1e-6 else 1.0
    eff_sy = sy if sy > 1e-6 else 1.0
    lx_pt = (wx - tx) / eff_sx
    ly_pt = (wy - ty) / eff_sy
    lw_pt = ww / eff_sx
    lh_pt = wh / eff_sy

    off = xf.find(f"{{{A_NS}}}off")
    ext = xf.find(f"{{{A_NS}}}ext")
    if off is not None:
        off.set("x", str(int(round(lx_pt * EMU_PER_PT))))
        off.set("y", str(int(round(ly_pt * EMU_PER_PT))))
    if ext is not None:
        ext.set("cx", str(max(int(EMU_PER_PT), int(round(lw_pt * EMU_PER_PT)))))
        ext.set("cy", str(max(int(EMU_PER_PT), int(round(lh_pt * EMU_PER_PT)))))
    return True


def expand_and_merge_cluster_in_slide_xml(
    plan: dict[str, Any],
    sp_lookup: dict[str, ET._Element],
    sp_boxes: dict[str, tuple[float, float, float, float]],
) -> list[ET._Element]:
    """Apply `merged_boxes_pt` geometry updates from `resolve_cluster_rewrite_plan` onto slide XML elements.

    Updates `sp_boxes[lead_id]` in place, ensures `<a:normAutofit/>` on multi-line merged boxes,
    and returns the list of follower `<p:sp>` elements marked in `auto_remove_slot_ids` for removal.
    """
    merged_boxes: dict[str, tuple[float, float, float, float]] = plan.get("merged_boxes_pt") or {}
    slot_overrides: dict[str, Any] = plan.get("slot_overrides") or {}
    for lead_id, target_box in merged_boxes.items():
        sp_el = sp_lookup.get(lead_id)
        if sp_el is None:
            continue
        if set_shape_world_box_pt(sp_el, target_box):
            sp_boxes[lead_id] = target_box
        ov = slot_overrides.get(lead_id)
        if isinstance(ov, dict) and ov.get("wrap"):
            body_pr = sp_el.find(f"{{{P_NS}}}txBody/{{{A_NS}}}bodyPr")
            if body_pr is not None:
                body_pr.set("wrap", "square")
                for tag in ("noAutofit", "spAutoFit"):
                    old_af = body_pr.find(f"{{{A_NS}}}{tag}")
                    if old_af is not None:
                        body_pr.remove(old_af)
                if body_pr.find(f"{{{A_NS}}}normAutofit") is None:
                    ET.SubElement(body_pr, f"{{{A_NS}}}normAutofit")

    to_remove: list[ET._Element] = []
    for fid in sorted(plan.get("auto_remove_slot_ids") or ()):
        f_el = sp_lookup.get(fid)
        if f_el is not None:
            to_remove.append(f_el)
    return to_remove
