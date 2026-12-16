"""Materialize OOXML 7-tier design cascades into self-contained explicit DrawingML."""
from __future__ import annotations

from copy import deepcopy
import re

from lxml import etree as ET

from .package import A, NS, Package, local
from .typography import substitute_cjk_or_latin_font
from ..palettes import apply_color_transforms

MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"

DEFAULT_CLR_MAP = {
    "bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2",
    "accent1": "accent1", "accent2": "accent2", "accent3": "accent3",
    "accent4": "accent4", "accent5": "accent5", "accent6": "accent6",
    "hlink": "hlink", "folHlink": "folHlink",
}
CLR_SLOTS = (
    "dk1", "lt1", "dk2", "lt2",
    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
)
SPPR_ORDER = (
    "xfrm", "custGeom", "prstGeom",
    "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill",
    "ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst",
)
RPR_ORDER = (
    "ln",
    "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill",
    "effectLst", "effectDag", "highlight",
    "uLnTx", "uLn", "uFillTx", "uFill",
    "latin", "ea", "cs", "sym",
    "hlinkClick", "hlinkMouseOver", "rtl", "extLst",
)
FILL_TAGS = {"noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"}
COLOR_TAGS = {"srgbClr", "schemeClr", "sysClr", "prstClr"}
PRESET_COLORS = {
    "black": "000000", "white": "FFFFFF", "red": "FF0000", "dkRed": "8B0000",
    "orange": "FFA500", "gold": "FFD700", "yellow": "FFFF00", "green": "008000",
    "dkGreen": "006400", "teal": "008080", "cyan": "00FFFF", "blue": "0000FF",
    "dkBlue": "00008B", "navy": "000080", "purple": "800080", "gray": "808080",
    "grey": "808080", "ltGray": "D3D3D3", "dkGray": "A9A9A9", "silver": "C0C0C0",
}


def insert_ordered(parent: ET._Element, child: ET._Element, order: tuple[str, ...]) -> None:
    tag = local(child)
    if tag not in order:
        parent.append(child)
        return
    pos = order.index(tag)
    for idx, existing in enumerate(parent):
        ename = local(existing)
        if ename in order and order.index(ename) > pos:
            parent.insert(idx, child)
            return
    parent.append(child)


def unwrap_alternate_content(subtree: ET._Element) -> None:
    for ac in list(subtree.findall(".//" + MC + "AlternateContent")):
        parent = ac.getparent()
        if parent is None:
            continue
        fb = ac.find(MC + "Fallback")
        branch = fb if fb is not None else (ac[0] if len(ac) else None)
        idx = list(parent).index(ac)
        parent.remove(ac)
        if branch is not None:
            for offset, child in enumerate(list(branch)):
                parent.insert(idx + offset, deepcopy(child))


def sanitize_transferred_subtree(subtree: ET._Element) -> None:
    for cd in list(subtree.findall(".//p:custDataLst", NS)) + list(subtree.findall(".//p:tags", NS)):
        par = cd.getparent()
        if par is not None:
            par.remove(cd)
    for cid in list(subtree.xpath('.//*[local-name()="creationId"]')):
        par = cid.getparent()
        if par is not None:
            par.remove(cid)
    for ext in list(subtree.findall(".//a:extLst/a:ext", NS)) + list(subtree.findall(".//p:extLst/p:ext", NS)):
        if len(ext) == 0 and not (ext.text or "").strip():
            lst = ext.getparent()
            if lst is not None:
                lst.remove(ext)
                if len(lst) == 0 and lst.getparent() is not None and local(lst) == "extLst":
                    lst.getparent().remove(lst)


class CascadeContext:
    """Theme + master + layout + slide cascade resolver for a single source slide."""

    def __init__(self, pkg: Package, slide_part: str) -> None:
        self.pkg = pkg
        self.slide_part = slide_part
        self.chain = pkg.chain(slide_part)
        self.slide_root = pkg.xml(slide_part)
        self.layout_root = pkg.xml(self.chain["layout"]) if self.chain.get("layout") in pkg.parts else None
        self.master_root = pkg.xml(self.chain["master"]) if self.chain.get("master") in pkg.parts else None
        self.theme_root = pkg.xml(self.chain["theme"]) if self.chain.get("theme") in pkg.parts else None
        self._override_clr = None
        if self.chain.get("themeOverrides"):
            ov_part = self.chain["themeOverrides"][0]
            if ov_part in pkg.parts:
                self._override_clr = pkg.xml(ov_part).find("a:clrScheme", NS)

        self.clr_map = self._build_clr_map()
        self.clr_scheme = self._build_clr_scheme()
        self.font_scheme = self._build_font_scheme()
        self.fill_styles, self.bg_fill_styles, self.ln_styles, self.effect_styles = self._build_fmt_scheme()
        self.layout_placeholders = self._index_placeholders(self.layout_root)
        self.master_placeholders = self._index_placeholders(self.master_root)
        self.master_tx_styles = self.master_root.find("p:txStyles", NS) if self.master_root is not None else None
        self.pres_default_tx = pkg.xml("ppt/presentation.xml").find("p:defaultTextStyle", NS)

    def _build_clr_map(self) -> dict[str, str]:
        mapping = dict(DEFAULT_CLR_MAP)
        if self.master_root is not None:
            cm = self.master_root.find("p:clrMap", NS)
            if cm is not None:
                mapping.update(cm.attrib)
        for root in (self.layout_root, self.slide_root):
            if root is None:
                continue
            ovr = root.find("p:clrMapOvr", NS)
            if ovr is None:
                continue
            if ovr.find("a:masterClrMapping", NS) is not None and self.master_root is not None:
                cm = self.master_root.find("p:clrMap", NS)
                if cm is not None:
                    mapping = {**DEFAULT_CLR_MAP, **dict(cm.attrib)}
            else:
                custom = ovr.find("a:overrideClrMapping", NS)
                if custom is not None:
                    mapping.update(custom.attrib)
        return mapping

    def _raw_color_base(self, color_el: ET._Element) -> str | None:
        t = local(color_el)
        if t == "srgbClr":
            v = color_el.get("val", "")
            return v.upper() if re.fullmatch(r"[0-9A-Fa-f]{6}", v) else None
        if t == "sysClr":
            v = color_el.get("lastClr", "")
            if re.fullmatch(r"[0-9A-Fa-f]{6}", v):
                return v.upper()
            return "FFFFFF" if "window" in (color_el.get("val") or "").lower() else "000000"
        if t == "prstClr":
            return PRESET_COLORS.get(color_el.get("val", ""), "000000")
        return None

    def _build_clr_scheme(self) -> dict[str, str]:
        out = {
            "dk1": "000000", "lt1": "FFFFFF", "dk2": "1F2937", "lt2": "F3F4F6",
            "accent1": "2563EB", "accent2": "10B981", "accent3": "F59E0B",
            "accent4": "EF4444", "accent5": "8B5CF6", "accent6": "06B6D4",
            "hlink": "2563EB", "folHlink": "7C3AED",
        }
        cs = self._override_clr
        if cs is None and self.theme_root is not None:
            cs = self.theme_root.find("a:themeElements/a:clrScheme", NS)
        if cs is None:
            return out
        for slot in CLR_SLOTS:
            el = cs.find("a:" + slot, NS)
            if el is None or not len(el):
                continue
            c0 = el[0]
            base = self._raw_color_base(c0)
            if base:
                eff, _ = apply_color_transforms(base, list(c0))
                out[slot] = eff
        return out

    def resolve_token_rgb(self, token: str) -> str | None:
        return self.clr_scheme.get(self.clr_map.get(token, token))

    def resolve_color_element_base(self, color_el: ET._Element, ph_hex: str | None = None) -> str | None:
        t = local(color_el)
        if t == "schemeClr":
            val = color_el.get("val", "")
            return ph_hex if val == "phClr" else self.resolve_token_rgb(val)
        return self._raw_color_base(color_el)

    def _build_font_scheme(self) -> dict[str, str]:
        defaults = {
            "+mj-lt": "Segoe UI", "+mn-lt": "Segoe UI",
            "+mj-ea": "Microsoft YaHei", "+mn-ea": "Microsoft YaHei",
            "+mj-cs": "Arial", "+mn-cs": "Arial",
        }
        if self.theme_root is None:
            return defaults
        fs = self.theme_root.find("a:themeElements/a:fontScheme", NS)
        if fs is None:
            return defaults
        for prefix, tag in (("+mj", "majorFont"), ("+mn", "minorFont")):
            node = fs.find("a:" + tag, NS)
            if node is None:
                continue
            lat, ea, cs = node.find("a:latin", NS), node.find("a:ea", NS), node.find("a:cs", NS)
            hans = next((f.get("typeface") for f in node.findall("a:font", NS) if f.get("script") == "Hans" and f.get("typeface")), None)
            if lat is not None and lat.get("typeface"):
                defaults[prefix + "-lt"] = lat.get("typeface")
            ea_face = (ea.get("typeface") if ea is not None and ea.get("typeface") else None) or hans or defaults.get(prefix + "-lt")
            if ea_face:
                defaults[prefix + "-ea"] = ea_face
            if cs is not None and cs.get("typeface"):
                defaults[prefix + "-cs"] = cs.get("typeface")
        return defaults

    def resolve_font_token(self, typeface: str | None, script: str = "ea") -> str:
        if not typeface or not typeface.strip():
            raw = self.font_scheme["+mn-ea" if script == "ea" else "+mn-lt"]
        elif typeface.startswith("+"):
            raw = self.font_scheme.get(typeface, self.font_scheme["+mn-ea" if script == "ea" else "+mn-lt"])
        else:
            raw = typeface.strip()
        resolved, _ = substitute_cjk_or_latin_font(raw)
        return resolved

    def _build_fmt_scheme(self):
        fills, bg_fills, lines, effects = [], [], [], []
        if self.theme_root is None:
            return fills, bg_fills, lines, effects
        fmt = self.theme_root.find("a:themeElements/a:fmtScheme", NS)
        if fmt is None:
            return fills, bg_fills, lines, effects
        for attr, lst in (("a:fillStyleLst", fills), ("a:bgFillStyleLst", bg_fills), ("a:lnStyleLst", lines), ("a:effectStyleLst", effects)):
            el = fmt.find(attr, NS)
            if el is not None:
                lst.extend(list(el))
        return fills, bg_fills, lines, effects

    def _index_placeholders(self, root: ET._Element | None) -> dict[tuple[str, str], ET._Element]:
        out: dict[tuple[str, str], ET._Element] = {}
        if root is None:
            return out
        for sp in root.findall(".//p:sp", NS):
            ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
            if ph is not None:
                ptype, pidx = ph.get("type", "obj"), ph.get("idx", "0")
                out[(ptype, pidx)] = sp
                out.setdefault((ptype, "*"), sp)
                out.setdefault(("*", pidx), sp)
        return out

    def match_placeholder(self, ph_el: ET._Element) -> tuple[ET._Element | None, ET._Element | None]:
        ptype, pidx = ph_el.get("type", "obj"), ph_el.get("idx", "0")
        return (
            self.layout_placeholders.get((ptype, pidx))
            or self.layout_placeholders.get(("*", pidx))
            or self.layout_placeholders.get((ptype, "*")),
            self.master_placeholders.get((ptype, pidx))
            or self.master_placeholders.get(("*", pidx))
            or self.master_placeholders.get((ptype, "*")),
        )


def _substitute_ph_clr(subtree: ET._Element, ref_color_el: ET._Element | None, ctx: CascadeContext) -> ET._Element:
    cloned = deepcopy(subtree)
    if ref_color_el is None:
        ph_base = ctx.resolve_token_rgb("accent1") or "2563EB"
        ref_transforms: list[ET._Element] = []
    else:
        ph_base = ctx.resolve_color_element_base(ref_color_el) or "2563EB"
        ref_transforms = [deepcopy(c) for c in ref_color_el if isinstance(c.tag, str)]
    for sc in list(cloned.iter(A + "schemeClr")):
        if sc.get("val") == "phClr":
            own = [deepcopy(c) for c in sc if isinstance(c.tag, str)]
            sc.tag = A + "srgbClr"
            sc.attrib.clear()
            sc.set("val", ph_base)
            for c in list(sc):
                sc.remove(c)
            for tr in ref_transforms + own:
                sc.append(tr)
    return cloned


def materialize_element_cascade(pkg: Package, slide_part: str, element: ET._Element) -> ET._Element:
    """Materialize theme colors, font tokens, placeholders, and style matrix into explicit DrawingML."""
    ctx = CascadeContext(pkg, slide_part)
    result = deepcopy(element)
    unwrap_alternate_content(result)
    sanitize_transferred_subtree(result)

    targets = [result] + [
        d for d in result.iter()
        if isinstance(d.tag, str) and local(d) in ("sp", "pic", "cxnSp") and d is not result
    ]
    for node in targets:
        style = node.find("p:style", NS)
        sp_pr = node.find("p:spPr", NS)
        if style is not None and sp_pr is not None:
            fill_ref = style.find("a:fillRef", NS)
            has_fill = node.find("p:blipFill", NS) is not None or any(local(c) in FILL_TAGS for c in sp_pr)
            if fill_ref is not None and not has_fill:
                idx = int(fill_ref.get("idx", "0") or 0)
                ref_clr = next((c for c in fill_ref if local(c) in COLOR_TAGS), None)
                tpl = ctx.fill_styles[idx - 1] if 1 <= idx <= len(ctx.fill_styles) else (
                    ctx.bg_fill_styles[idx - 1001] if idx >= 1001 and (idx - 1001) < len(ctx.bg_fill_styles) else None
                )
                if tpl is not None:
                    insert_ordered(sp_pr, _substitute_ph_clr(tpl, ref_clr, ctx), SPPR_ORDER)
                fill_ref.set("idx", "0")
            ln_ref = style.find("a:lnRef", NS)
            if ln_ref is not None and sp_pr.find("a:ln", NS) is None:
                idx = int(ln_ref.get("idx", "0") or 0)
                ref_clr = next((c for c in ln_ref if local(c) in COLOR_TAGS), None)
                if 1 <= idx <= len(ctx.ln_styles):
                    insert_ordered(sp_pr, _substitute_ph_clr(ctx.ln_styles[idx - 1], ref_clr, ctx), SPPR_ORDER)
                ln_ref.set("idx", "0")
            eff_ref = style.find("a:effectRef", NS)
            if eff_ref is not None and sp_pr.find("a:effectLst", NS) is None:
                idx = int(eff_ref.get("idx", "0") or 0)
                ref_clr = next((c for c in eff_ref if local(c) in COLOR_TAGS), None)
                if 1 <= idx <= len(ctx.effect_styles):
                    inner = ctx.effect_styles[idx - 1].find("a:effectLst", NS)
                    if inner is not None and len(inner) > 0:
                        insert_ordered(sp_pr, _substitute_ph_clr(inner, ref_clr, ctx), SPPR_ORDER)
                eff_ref.set("idx", "0")

        if local(node) == "sp":
            ph = node.find("p:nvSpPr/p:nvPr/p:ph", NS)
            l_sp, m_sp = ctx.match_placeholder(ph) if ph is not None else (None, None)
            if sp_pr is not None and sp_pr.find("a:xfrm", NS) is None:
                for donor in (l_sp, m_sp):
                    if donor is not None and donor.find("p:spPr/a:xfrm", NS) is not None:
                        insert_ordered(sp_pr, deepcopy(donor.find("p:spPr/a:xfrm", NS)), SPPR_ORDER)
                        break
            if ph is not None and ph.getparent() is not None:
                ph.getparent().remove(ph)
            tx = node.find("p:txBody", NS)
            if tx is not None:
                for rpr in tx.findall(".//a:rPr", NS) + tx.findall(".//a:defRPr", NS):
                    for script, suffix in (("latin", "-lt"), ("ea", "-ea"), ("cs", "-cs")):
                        fn = rpr.find("a:" + script, NS)
                        raw_f = fn.get("typeface") if fn is not None else None
                        if raw_f:
                            res_f = ctx.resolve_font_token(raw_f, script="ea" if script == "ea" else "lt")
                            fn.set("typeface", res_f)

    for el in list(result.iter()):
        if isinstance(el.tag, str) and local(el) in ("schemeClr", "sysClr", "prstClr"):
            base = ctx.resolve_color_element_base(el)
            if base:
                children = [deepcopy(c) for c in el if isinstance(c.tag, str)]
                el.tag = A + "srgbClr"
                el.attrib.clear()
                el.set("val", base.upper())
                for c in list(el):
                    el.remove(c)
                for ch in children:
                    el.append(ch)
    return result
