"""Regression tests for the external race-audit bundle fixes (downloader, scorer, palette themes, fonts)."""
from __future__ import annotations

import io
import json
import re
import zipfile
from pathlib import Path

import pytest

import openppt.cli  # noqa: F401  (imported first: avoids a known circular import)
from openppt.errors import VaultError
from openppt.vault import connectors


# --------------------------------------------------------------------------------------------------
# BUG-01 / BUG-11 downloader
# --------------------------------------------------------------------------------------------------

class _Resp:
    def __init__(self, body: bytes, status: int = 200, headers: dict[str, str] | None = None, cut: int | None = None):
        self._buf = io.BytesIO(body if cut is None else body[:cut])
        self.status = status
        self.headers = headers or {}

    def read(self, n: int = -1) -> bytes:
        return self._buf.read(n)

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False


def _script(monkeypatch, responses: list, seen: list):
    it = iter(responses)

    def fake_urlopen(req, timeout=None):
        seen.append(dict(req.header_items()))
        r = next(it)
        if isinstance(r, Exception):
            raise r
        return r

    monkeypatch.setattr(connectors.urllib.request, "urlopen", fake_urlopen)
    monkeypatch.setattr(connectors.time, "sleep", lambda s: None)


def test_truncated_json_is_not_cached_and_part_kept_for_resume(tmp_path, monkeypatch):
    payload = json.dumps({"a": list(range(200))}).encode()
    cut = len(payload) // 2
    seen: list = []
    _script(
        monkeypatch,
        [
            _Resp(payload, headers={"Content-Length": str(len(payload))}, cut=cut),  # silently truncated
            _Resp(payload[cut:], 206, {
                "Content-Range": f"bytes {cut}-{len(payload) - 1}/{len(payload)}",
                "Content-Length": str(len(payload) - cut),
            }),
        ],
        seen,
    )
    dest = tmp_path / "bank.json"
    connectors._atomic_download_candidates(["https://x.test/bank.json"], dest, [{}], retries=3)
    assert json.loads(dest.read_text("utf-8")) == {"a": list(range(200))}
    assert "Range" not in {k.title(): v for k, v in seen[0].items()}
    assert {k.title(): v for k, v in seen[1].items()}["Range"] == f"bytes={cut}-"


def test_206_with_wrong_start_offset_discards_part(tmp_path, monkeypatch):
    payload = b'{"k": 1}'
    dest = tmp_path / "m.json"
    (tmp_path / ".m.json.part").write_bytes(payload[:3])
    seen: list = []
    _script(
        monkeypatch,
        [
            _Resp(payload[5:], 206, {"Content-Range": f"bytes 5-{len(payload) - 1}/{len(payload)}"}),  # wrong start
            _Resp(payload, headers={"Content-Length": str(len(payload))}),
        ],
        seen,
    )
    connectors._atomic_download_candidates(["https://x.test/m.json"], dest, [{}], retries=3)
    assert json.loads(dest.read_text("utf-8")) == {"k": 1}


def test_full_length_invalid_json_is_discarded_not_replaced(tmp_path, monkeypatch):
    bad = b'{"k": '  # complete per Content-Length but invalid JSON
    seen: list = []
    _script(monkeypatch, [_Resp(bad, headers={"Content-Length": str(len(bad))})] * 3, seen)
    dest = tmp_path / "bad.json"
    with pytest.raises(VaultError) as ei:
        connectors._atomic_download_candidates(["https://x.test/bad.json"], dest, [{}], retries=1)
    assert "VAULT_CORRUPT_JSON" in repr(ei.value) or "JSON" in str(ei.value)
    assert not dest.exists()
    assert not (tmp_path / ".bad.json.part").exists()  # full length arrived and invalid -> drop


def test_poisoned_json_cache_is_refetched(tmp_path, monkeypatch):
    dest = tmp_path / "bank.json"
    dest.write_text('{"truncated": [1, 2', encoding="utf-8")
    good = b'{"ok": true}'
    seen: list = []
    _script(monkeypatch, [_Resp(good, headers={"Content-Length": str(len(good))})], seen)
    connectors._atomic_download_candidates(["https://x.test/bank.json"], dest, [{}], retries=1)
    assert json.loads(dest.read_text("utf-8")) == {"ok": True}
    assert len(seen) == 1


def test_valid_cache_hit_makes_no_request(tmp_path, monkeypatch):
    dest = tmp_path / "bank.json"
    dest.write_text('{"ok": 1}', encoding="utf-8")
    seen: list = []
    _script(monkeypatch, [], seen)
    assert connectors._atomic_download_candidates(["https://x.test/bank.json"], dest, [{}]) == dest
    assert seen == []


def test_truncated_zip_keeps_part_then_resumes(tmp_path, monkeypatch):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("a.txt", "hello" * 500)
    data = buf.getvalue()
    cut = len(data) // 2
    seen: list = []
    _script(
        monkeypatch,
        [
            _Resp(data, headers={"Content-Length": str(len(data))}, cut=cut),
            _Resp(data[cut:], 206, {"Content-Range": f"bytes {cut}-{len(data) - 1}/{len(data)}"}),
        ],
        seen,
    )
    dest = tmp_path / "t.pptx"
    connectors._atomic_download_candidates(["https://x.test/t.pptx"], dest, [{}], retries=3)
    assert zipfile.is_zipfile(dest) and dest.read_bytes() == data


# --------------------------------------------------------------------------------------------------
# Scorer: BUG-04 / 05 / 09 / 10
# --------------------------------------------------------------------------------------------------

def test_scorer_leak_pattern_tier_label_and_visual_dedup():
    from openppt.critic.quality_scorer import score_presentation

    audit = {
        "leaks": [{"slide": 3, "pattern": "XX大学"}],
        "hard_issues": 1,
        "layout_warnings": [],
    }
    visual = {"errors": [{"type": "duplicate_lazy_reuse", "slide": 4, "pic_idx": 1, "message": "dup image"}]}
    res = score_presentation(None, rewrite_result={"audit": audit, "visual_audit": visual}, mode="scientific")
    purity = res["dimensions"]["template_purity"]["items"]
    assert any("XX大学" in it["detail"] for it in purity)
    craft = res["dimensions"]["visual_data_craft"]["items"]
    dups = [it for it in craft if it["code"] == "duplicate_lazy_reuse"]
    assert len(dups) == 1 and dups[0]["points"] == -0.3
    assert res["pass_gate"] is False and res["hard_issues"] == 1


def test_tier_label_blocked_when_cap_hides_hard_issue():
    from openppt.critic.quality_scorer import score_presentation

    res = score_presentation(None, rewrite_result={"audit": {"hard_issues": 2}}, mode="scientific")
    assert res["score"] == 8.5 and not res["pass_gate"]
    assert "硬门禁" in res["tier_label"] and "可交付" in res["tier_label"].split("|")[1]
    assert "无红线硬伤" not in res["tier_label"]


def test_partial_render_is_not_visually_verified(tmp_path):
    from pptx import Presentation

    from openppt.critic.quality_scorer import score_presentation

    prs = Presentation()
    for _ in range(4):
        prs.slides.add_slide(prs.slide_layouts[6])
    p = tmp_path / "d.pptx"
    prs.save(str(p))
    part = {"rendered_slides": 1, "visual_qa_warnings": []}
    full = {"rendered_slides": 4, "visual_qa_warnings": []}
    assert score_presentation(p, rendered_visual_qa=part)["visual_rendered_checked"] is False
    assert score_presentation(p, rendered_visual_qa=full)["visual_rendered_checked"] is True


# --------------------------------------------------------------------------------------------------
# BUG-03 multi-master themes
# --------------------------------------------------------------------------------------------------

_THEME = (
    '<?xml version="1.0" encoding="UTF-8"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'name="T"><a:themeElements><a:clrScheme name="c">'
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="{dk2}"/></a:dk2><a:lt2><a:srgbClr val="EEEEEE"/></a:lt2>'
    '<a:accent1><a:srgbClr val="{a1}"/></a:accent1><a:accent2><a:srgbClr val="{a2}"/></a:accent2>'
    '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="{a1}"/></a:accent4>'
    '<a:accent5><a:srgbClr val="{a1}"/></a:accent5><a:accent6><a:srgbClr val="{a1}"/></a:accent6>'
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>'
    "</a:clrScheme></a:themeElements></a:theme>"
)
_REL = '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{}</Relationships>'
_RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"


def _multi_master_pptx(path: Path) -> Path:
    """theme1 (red, orphan) is first in the zip; the only slide binds master2 -> theme2 (green, orange accent2)."""
    slide = (
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree>'
        + "".join(
            '<p:sp><p:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></p:spPr></p:sp>' for _ in range(6)
        )
        + '<p:sp><p:spPr><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></p:spPr></p:sp>'
        "</p:spTree></p:cSld></p:sld>"
    )
    parts = {
        "ppt/theme/theme1.xml": _THEME.format(dk2="BB3B31", a1="BB3B31", a2="D77B73"),
        "ppt/theme/theme2.xml": _THEME.format(dk2="498A4D", a1="37683A", a2="ED7D31"),
        "ppt/slideMasters/slideMaster1.xml": "<p:sldMaster/>",
        "ppt/slideMasters/slideMaster2.xml": "<p:sldMaster/>",
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": _REL.format(
            f'<Relationship Id="rId1" Type="{_RT}theme" Target="../theme/theme1.xml"/>'
        ),
        "ppt/slideMasters/_rels/slideMaster2.xml.rels": _REL.format(
            f'<Relationship Id="rId1" Type="{_RT}theme" Target="../theme/theme2.xml"/>'
        ),
        "ppt/slideLayouts/slideLayout1.xml": "<p:sldLayout/>",
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _REL.format(
            f'<Relationship Id="rId1" Type="{_RT}slideMaster" Target="../slideMasters/slideMaster2.xml"/>'
        ),
        "ppt/slides/slide1.xml": slide,
        "ppt/slides/_rels/slide1.xml.rels": _REL.format(
            f'<Relationship Id="rId1" Type="{_RT}slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        ),
        "ppt/tableStyles.xml": '<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<a:tblStyle><a:wholeTbl><a:tcTxStyle><a:fontRef idx="minor"><a:srgbClr val="ED7D31"/></a:fontRef></a:tcTxStyle>'
        "</a:wholeTbl></a:tblStyle></a:tblStyleLst>",
    }
    with zipfile.ZipFile(path, "w") as z:
        for n, d in parts.items():
            z.writestr(n, d)
    return path


def test_active_theme_resolution_and_recolour_of_used_theme(tmp_path):
    from openppt.palette_design import apply_designer_palette, read_theme_scheme, resolve_active_themes
    from openppt.palette_design import CURATED

    src = _multi_master_pptx(tmp_path / "mm.pptx")
    with zipfile.ZipFile(src) as z:
        files = {n: z.read(n) for n in z.namelist()}
    assert resolve_active_themes(files)["active"] == ["ppt/theme/theme2.xml"]

    out = tmp_path / "out.pptx"
    pal = CURATED["forest_gold"] if "forest_gold" in CURATED else next(iter(CURATED.values()))
    stats = apply_designer_palette(src, out, pal, recolor_media=False)
    assert stats["active_themes"] == ["ppt/theme/theme2.xml"]
    assert stats["active_themes_touched"] == 1 and not stats["warnings"]
    with zipfile.ZipFile(out) as z:
        t2_new = read_theme_scheme(z.read("ppt/theme/theme2.xml").decode())
        table = z.read("ppt/tableStyles.xml").decode()
    t2_old = read_theme_scheme(files["ppt/theme/theme2.xml"].decode())
    assert t2_new["accent1"] != t2_old["accent1"]
    assert t2_new["accent2"] != t2_old["accent2"], "secondary (orange) accent slot must follow the palette"
    assert re.search(r'srgbClr val="([0-9A-F]{6})"', table).group(1) != "ED7D31"


def test_no_active_theme_touched_warns(tmp_path):
    from openppt.palette_design import apply_designer_palette, CURATED

    src = tmp_path / "plain.pptx"
    with zipfile.ZipFile(src, "w") as z:
        z.writestr("ppt/slides/slide1.xml", "<p:sld/>")
    stats = apply_designer_palette(src, tmp_path / "o.pptx", next(iter(CURATED.values())), recolor_media=False)
    assert stats["active_themes_touched"] == 0 and stats["warnings"]


# --------------------------------------------------------------------------------------------------
# BUG-16 / BUG-17
# --------------------------------------------------------------------------------------------------

def test_strip_md_drops_katakana_middle_dot():
    from openppt.rewriter.semantic_autobinder import _strip_md

    assert "\u30fb" not in _strip_md("**研究**・方法\u00b7结果")
    assert _strip_md("A\u30fbB") == "A B"


def test_swatch_caption_and_font_fallbacks(tmp_path):
    from PIL import ImageFont

    from openppt import palette_gen
    from openppt.visuals import domain_artists

    f = palette_gen._swatch_font(12, candidates=("/nope/x.ttc", "/also/missing.ttf"))
    assert isinstance(f, (ImageFont.ImageFont, ImageFont.FreeTypeFont))
    src = Path(palette_gen.__file__).read_text(encoding="utf-8")
    assert "  \u00b7  " not in src
    assert any("NotoSansCJK" in p for p in palette_gen._SWATCH_FONT_CANDIDATES)
    assert any("PingFang" in p for p in palette_gen._SWATCH_FONT_CANDIDATES)
    assert any("PingFang" in p for p in domain_artists._SYSTEM_FONT_FALLBACKS)
    assert any("NotoSansCJK" in p for p in domain_artists._SYSTEM_FONT_FALLBACKS_BOLD)
    assert domain_artists._load_pil_font(14) is not None
