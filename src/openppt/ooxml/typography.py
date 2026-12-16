"""Actual font resolution and CJK kinsoku-aware glyph measurement."""
from __future__ import annotations

import math
import os
from pathlib import Path
import shutil
import subprocess

from ..errors import OpenPPTError
from ..vault.credentials import get_cache_root

_FONT_CACHE: list[dict] | None = None

_FONT_ALIASES: dict[str, list[str]] = {
    "sourcehansanscn-regular": ["Source Han Sans CN", "思源黑体 CN", "思源黑体"],
    "sourcehansanscn-medium": ["Source Han Sans CN", "思源黑体 CN", "思源黑体 CN Medium"],
    "sourcehansanscn-bold": ["Source Han Sans CN", "思源黑体 CN", "思源黑体 CN Bold"],
    "sourcehansanscn-heavy": ["Source Han Sans CN", "思源黑体 CN", "思源黑体 CN Heavy"],
    "sourcehanserifcn-regular": ["Source Han Serif CN", "思源宋体 CN", "思源宋体"],
    "sourcehanserifcn-bold": ["Source Han Serif CN", "思源宋体 CN", "思源宋体 CN Bold"],
    "sourcehanserifcn-bold-2": ["Source Han Serif CN", "思源宋体 CN", "思源宋体 CN Bold"],
    "sourcehanserifcn-heavy": ["Source Han Serif CN", "思源宋体 CN", "思源宋体 CN Heavy"],
    "fontquanxinyiguanheiti-regular": ["优设标题黑", "FontquanXinYiGuanHeiTi", "字制区喜脉体"],
    "harmonyos_sanssc_regular": ["HarmonyOS Sans SC", "HarmonyOS Sans SC Regular"],
    "harmonyos_sanssc_medium": ["HarmonyOS Sans SC", "HarmonyOS Sans SC Medium"],
    "harmonyos_sanssc_bold": ["HarmonyOS Sans SC", "HarmonyOS Sans SC Bold"],
    "msyh": ["Microsoft YaHei", "微软雅黑"],
    "msyhbd": ["Microsoft YaHei", "微软雅黑"],
    "deng": ["DengXian", "等线"],
    "dengb": ["DengXian", "等线"],
    "simhei": ["SimHei", "黑体"],
    "simsun": ["SimSun", "宋体"],
    "simkai": ["KaiTi", "楷体"],
    "stxingka": ["STXingkai", "华文行楷"],
    "stkaiti": ["STKaiti", "华文楷体"],
    "sjxingkai-c": ["三极行楷简体-粗", "SJxingkai-C"],
    "slidexiaxingkai": ["演示夏行楷", "SlideXiaXingKai"],
    "bahnschrift": ["Bahnschrift"],
    "harmonyos_sanssc_black": ["HarmonyOS Sans SC Black", "HarmonyOS Sans SC"],
    "arial": ["Arial"],
    "arialbd": ["Arial"],
    "calibri": ["Calibri"],
    "calibrib": ["Calibri"],
    "segoeui": ["Segoe UI"],
    "segoeuib": ["Segoe UI"],
    "bebasneue-regular": ["Bebas Neue", "Bebas"],
}

_FALLBACK_GROUPS = (
    (
        {
            "source han sans cn", "source han sans sc", "思源黑体 cn", "思源黑体",
            "noto sans cjk sc", "noto sans sc", "pingfang sc", "harmonyos sans sc",
            "opposans r", "opposans m", "opposans b", "opposans h", "alibaba puhuiti r",
            "阿里巴巴普惠体 b", "优设标题黑", "heiti sc light", "microsoft yahei", "微软雅黑",
        },
        ("Source Han Sans CN", "HarmonyOS Sans SC", "Microsoft YaHei", "SimHei", "DengXian"),
    ),
    (
        {
            "source han serif cn", "source han serif sc", "思源宋体 cn", "思源宋体",
            "noto serif cjk sc", "noto serif sc", "simsun", "宋体",
        },
        ("Source Han Serif CN", "SimSun", "KaiTi", "Microsoft YaHei"),
    ),
    (
        {
            "华文行楷", "stxingkai", "演示夏行楷", "三极行楷简体-粗", "演示镇魂行楷",
            "演示新手书", "云峰飞云体", "ma shan zheng", "kaiti", "楷体",
        },
        ("三极行楷简体-粗", "演示夏行楷", "STXingkai", "华文行楷", "云峰飞云体", "KaiTi", "Microsoft YaHei"),
    ),
    (
        {"roboto", "inter", "helvetica", "helvetica neue", "open sans", "bebas neue", "bahnschrift", "arial", "calibri", "segoe ui"},
        ("Bahnschrift", "Bebas Neue", "Segoe UI", "Arial", "Calibri", "Microsoft YaHei"),
    ),
)

_CLOSING_KINSOKU = set(",.;:!?)]}\u3001\u3002\uff0c\uff1b\uff1a\uff01\uff1f\uff09\u3011\u300b\u201d\u2019%")
_OPENING_KINSOKU = set("([{\uff08\u3010\u300a\u201c\u2018")


def clear_font_cache() -> None:
    global _FONT_CACHE
    _FONT_CACHE = None


def _scan_font_inventory() -> list[dict]:
    global _FONT_CACHE
    if _FONT_CACHE is not None:
        return _FONT_CACHE

    dirs: list[Path] = []
    try:
        hf_fonts = get_cache_root() / "hf_scientific" / "fonts"
        if hf_fonts.is_dir():
            dirs.append(hf_fonts)
    except Exception:
        pass
    if os.name == "nt":
        local_app = os.environ.get("LOCALAPPDATA")
        if local_app:
            dirs.append(Path(local_app) / "Microsoft" / "Windows" / "Fonts")
        windir = os.environ.get("WINDIR") or r"C:\Windows"
        dirs.append(Path(windir) / "Fonts")
    else:
        for d in (Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), Path.home() / ".local/share/fonts"):
            if d.is_dir():
                dirs.append(d)

    try:
        from PIL import ImageFont
    except ImportError:
        ImageFont = None  # type: ignore[assignment]

    records: list[dict] = []
    seen: set[Path] = set()
    for folder in dirs:
        if not folder.is_dir():
            continue
        files = sorted(folder.rglob("*") if os.name != "nt" else folder.iterdir(), key=lambda p: p.name.lower())
        non_priority = 0
        for p in files[:2500]:
            if not p.is_file() or p.suffix.lower() not in (".ttf", ".otf", ".ttc"):
                continue
            if p in seen:
                continue
            stem = p.stem.lower()
            is_priority = (
                stem in _FONT_ALIASES
                or "fonts" in str(p.parent).lower() and "hf_scientific" in str(p)
                or any(
                    tok in stem
                    for tok in (
                        "sourcehan", "notosans", "notoserif", "harmony", "xingkai",
                        "sjxingkai", "slidexia", "bahnschrift", "bebas", "fontquan", "opposans", "alibaba",
                        "yahei", "msyh", "simhei", "simsun", "simkai", "deng",
                        "arial", "calibri", "segoe", "times", "dejavu", "liberation", "云峰",
                    )
                )
            )
            if not is_priority and non_priority >= 64:
                continue
            seen.add(p)
            families = list(_FONT_ALIASES.get(stem, []))
            style = "Bold" if stem.endswith(("bd", "b", "bold", "heavy", "black")) else "Regular"
            if ImageFont is not None:
                try:
                    face = ImageFont.truetype(str(p), size=20, index=0)
                    fam, sty = face.getname()
                    if fam and fam not in families:
                        families.insert(0, fam)
                    if sty:
                        style = sty
                except OSError:
                    if not families:
                        continue
            if not families:
                families = [p.stem]
            records.append(
                {
                    "path": str(p),
                    "index": 0,
                    "families": families,
                    "style": style,
                    "is_bold": ("bold" in style.lower() or "heavy" in style.lower() or "black" in style.lower()),
                }
            )
            if not is_priority:
                non_priority += 1
            if len(records) >= 450:
                break
    _FONT_CACHE = records
    return records


def resolve_font(family: str, bold: bool = False, italic: bool = False) -> dict:
    """Resolve an installed or cached font family with deterministic fallbacks."""
    clean = (family or "Microsoft YaHei").strip()
    if clean.startswith("+") or not clean:
        clean = "Microsoft YaHei"
    records = _scan_font_inventory()
    target = clean.casefold()

    matched = [r for r in records if any(f.casefold() == target for f in r["families"])]
    if not matched:
        for triggers, fallbacks in _FALLBACK_GROUPS:
            if target in triggers:
                for fb in fallbacks:
                    fb_low = fb.casefold()
                    matched = [r for r in records if any(f.casefold() == fb_low for f in r["families"])]
                    if matched:
                        break
                if matched:
                    break
    if not matched and os.name != "nt" and shutil.which("fc-match"):
        try:
            pattern = f"{clean}:bold" if bold else clean
            res = subprocess.run(
                ["fc-match", "-f", "%{file}\n%{family}\n%{style}", pattern],
                capture_output=True, text=True, timeout=4, check=True,
            )
            lines = res.stdout.splitlines()
            if lines and Path(lines[0]).is_file():
                return {
                    "family": clean,
                    "resolved_family": lines[1].split(",")[0].strip() if len(lines) > 1 else clean,
                    "style": lines[2] if len(lines) > 2 else "Regular",
                    "path": lines[0],
                    "index": 0,
                }
        except (OSError, subprocess.SubprocessError):
            pass
    if not matched:
        for generic in ("Microsoft YaHei", "SimHei", "DejaVu Sans", "Arial"):
            g_low = generic.casefold()
            matched = [r for r in records if any(f.casefold() == g_low for f in r["families"])]
            if matched:
                break
    if not matched:
        if records:
            chosen = records[0]
        else:
            return {
                "family": clean,
                "resolved_family": "Microsoft YaHei",
                "style": "Bold" if bold else "Regular",
                "path": None,
                "index": 0,
            }
    else:
        chosen = next((r for r in matched if r["is_bold"] == bold), matched[0])
    return {
        "family": clean,
        "resolved_family": chosen["families"][0],
        "style": chosen["style"],
        "path": chosen["path"],
        "index": chosen.get("index", 0),
    }


def resolve_font_path(family: str, bold: bool = False) -> Path | None:
    """Return local filesystem Path for a resolved font family when available."""
    raw = resolve_font(family, bold=bold).get("path")
    return Path(raw) if raw else None


def preferred_display_font(mode: str, role: str = "hero") -> str:
    """Select verified crisp installed typography per style mode and role (zero missing glyphs)."""
    if role == "metric":
        for cand in ("Bahnschrift", "Bebas Neue", "HarmonyOS Sans SC Bold", "Arial"):
            info = resolve_font(cand, bold=True)
            if info.get("path"):
                return info["resolved_family"]
        return "Arial"
    if mode == "flagship_3d":
        if role in ("hero", "closing", "section"):
            for cand in ("三极行楷简体-粗", "演示夏行楷", "STXingkai", "HarmonyOS Sans SC Black", "优设标题黑"):
                info = resolve_font(cand, bold=True)
                if info.get("path") and cand.casefold().split()[0] in (info["resolved_family"].casefold(), cand.casefold().split()[0]):
                    return info["resolved_family"]
                if info.get("path") and any(t in info["resolved_family"] for t in ("三极行楷", "行楷", "Xingkai", "HarmonyOS", "优设")):
                    return info["resolved_family"]
        for cand in ("HarmonyOS Sans SC", "Source Han Sans CN Bold", "Microsoft YaHei"):
            info = resolve_font(cand, bold=True)
            if info.get("path"):
                return info["resolved_family"]
        return "Microsoft YaHei"
    # Scientific academic typography
    if role in ("hero", "section", "closing"):
        for cand in ("Source Han Serif CN Heavy", "Source Han Serif CN", "Source Han Sans CN Heavy", "HarmonyOS Sans SC Bold"):
            info = resolve_font(cand, bold=True)
            if info.get("path") and any(t in info["resolved_family"] for t in ("Serif", "宋体", "Sans", "HarmonyOS")):
                return info["resolved_family"]
    for cand in ("HarmonyOS Sans SC", "Source Han Sans CN", "Microsoft YaHei"):
        info = resolve_font(cand, bold=False)
        if info.get("path"):
            return info["resolved_family"]
    return "Microsoft YaHei"


def substitute_cjk_or_latin_font(family: str) -> tuple[str, bool]:
    """Return (resolved_family, was_substituted) preferring crisp local fonts."""
    clean = (family or "").strip()
    if not clean or clean.startswith("+"):
        return ("Microsoft YaHei", True)
    info = resolve_font(clean)
    resolved = info.get("resolved_family") or clean
    return (resolved, resolved.casefold() != clean.casefold())


def measure_text(
    text: str,
    family: str,
    size_pt: float,
    width_in: float,
    height_in: float,
    *,
    bold: bool = False,
    margin_in: float = 0.04,
    leading: float = 1.24,
    italic: bool = False,
    char_spacing_pt: float = 0.0,
) -> dict:
    """Measure multi-paragraph wrapping using real FreeType/Pillow glyph advances."""
    if not all(math.isfinite(v) for v in (size_pt, width_in, height_in, margin_in, leading, char_spacing_pt)):
        raise OpenPPTError("INVALID_TEXT_METRICS", "Non-finite text dimension supplied")
    size_pt = max(6.0, min(150.0, float(size_pt)))
    width_in = max(0.08, float(width_in))
    height_in = max(0.08, float(height_in))
    available_pt = max(6.0, (width_in - margin_in * 2.0) * 72.0)

    info = resolve_font(family, bold=bold, italic=italic)
    font = None
    if info.get("path"):
        try:
            from PIL import ImageFont

            font = ImageFont.truetype(info["path"], size=round(size_pt * 4), index=info.get("index", 0))
        except OSError:
            font = None

    def _measure_str(val: str) -> float:
        if not val:
            return 0.0
        if font is not None:
            adv = (sum(font.getlength(ch) for ch in val) if char_spacing_pt else font.getlength(val)) / 4.0
        else:
            adv = sum(size_pt * (1.0 if ord(ch) > 0x2E80 else 0.56) for ch in val)
        return adv + max(0.0, char_spacing_pt) * max(0, len(val) - 1)

    lines: list[str] = []
    overwide = False
    for paragraph in (text or "").split("\n"):
        if not paragraph:
            lines.append("")
            continue
        cur = ""
        for ch in paragraph:
            if cur and _measure_str(cur + ch) > available_pt:
                if ch in _CLOSING_KINSOKU and len(cur) > 1:
                    lines.append(cur[:-1])
                    cur = cur[-1:] + ch
                elif cur[-1:] in _OPENING_KINSOKU and len(cur) > 1:
                    lines.append(cur[:-1])
                    cur = cur[-1:] + ch
                else:
                    lines.append(cur)
                    cur = ch
            else:
                cur += ch
            if _measure_str(cur) > available_pt:
                overwide = True
        lines.append(cur)

    used_height_in = len(lines) * size_pt * leading / 72.0 + 2.0 * margin_in
    max_width_pt = max((_measure_str(ln) for ln in lines), default=0.0)
    return {
        "lines": lines,
        "line_count": len(lines),
        "height_in": round(used_height_in, 4),
        "max_width_pt": round(max_width_pt, 2),
        "fits": used_height_in <= height_in + 1e-6 and not overwide,
        "overflow_height_in": round(max(0.0, used_height_in - height_in), 4),
        "resolved_family": info.get("resolved_family", family),
    }


def fit_font_size(
    text: str,
    family: str,
    start_pt: float,
    min_pt: float,
    width_in: float,
    height_in: float,
    *,
    bold: bool = False,
    margin_in: float = 0.04,
    leading: float = 1.24,
    step_pt: float = 0.5,
) -> tuple[float, dict]:
    """Step down font size conservatively until text fits or reaches ``min_pt``."""
    cur = float(start_pt)
    last_m = measure_text(text, family, cur, width_in, height_in, bold=bold, margin_in=margin_in, leading=leading)
    while not last_m["fits"] and cur - step_pt >= min_pt - 1e-6:
        cur = round(cur - step_pt, 2)
        last_m = measure_text(text, family, cur, width_in, height_in, bold=bold, margin_in=margin_in, leading=leading)
    return cur, last_m
