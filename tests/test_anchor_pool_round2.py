"""Round-2 pool fixes: each imagery tag judged on its own, the donor-style rule for borrowed TOC / divider / closing
pages (planner and hot-swap), the re-judged v0.6.1 dirty list, the sweep classifier (restyled own pages, navbar
decks) and scientific preview sheets read from the dataset path. Offline: pool and donor data ship with the package;
logic cases use small synthetic records."""
from __future__ import annotations

import hashlib
import importlib.util
import json
from pathlib import Path
from typing import Any

import pytest

import openppt.cli  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)
from openppt.scene_bank import anchor_pool as ap
from openppt.scene_bank import donor_style as ds
from openppt.vault import connectors

REPO = Path(__file__).resolve().parents[1]


@pytest.fixture(autouse=True)
def _no_usage(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("OPENPPT_USAGE_FILE", "off")


def _rec(code: str, imagery: list[str], **kw: Any) -> dict[str, Any]:
    base = {"code": code, "mode": "flagship_3d", "cls": "A", "name": f"{code}-测试", "rel": f"x/{code}.pptx",
            "hue": "蓝", "polarity": "浅底", "style": ["简约商务"], "topics": ["通用"], "one_line": "", "reasons": [],
            "fit": {}, "imagery": imagery, "fx": False}
    base.update(kw)
    return base


# ---- reviewer #9: one shared word does not clear every tag ---------------------------------------------------------

@pytest.mark.parametrize(("imagery", "topic", "state"), [
    (["tech", "medical"], "AI芯片设计创业路演", "hold"),  # "AI" names the tech look, not the hospital one
    (["tech", "medical"], "AI医疗影像辅助诊断平台", "ok"),
    (["heritage", "medical"], "中医药健康管理平台创业计划书", "ok"),  # 中医 names heritage, 医 names medical
    (["heritage", "party"], "非遗竹编文创品牌推广方案", "hold"),  # 非遗 clears heritage only
    (["heritage"], "非遗竹编文创品牌推广方案", "ok"),
])
def test_each_imagery_tag_is_judged_on_its_own(imagery: list[str], topic: str, state: str) -> None:
    assert ap.imagery_verdict(_rec("D930", imagery), ap.plan_needs(topic))["state"] == state


# ---- donor style -----------------------------------------------------------------------------------------------------

def _style_file(tmp_path: Path) -> Path:
    decks = {
        "X01": {"id": "a1", "hue": 250.0, "chroma": 0.1, "lum": 0.1, "pages": {}},  # dark blue anchor
        "X02": {"id": "d2", "hue": 255.0, "chroma": 0.1, "lum": 0.1, "veto": {"9": "近乎空白"}, "pages": {
            "2": [0.08, 252.0, 0.09, 0.0],  # dark blue TOC, no photo
            "3": [0.08, 250.0, 0.09, 0.3],  # tractor photo
            "4": [0.80, 250.0, 0.09, 0.0],  # made for a light stage
            "5": [0.08, 140.0, 0.09, 0.0],  # green
            "9": [0.08, 250.0, 0.09, 0.0],
        }},
    }
    f = tmp_path / "style.json"
    f.write_text(json.dumps({"version": 1, "decks": decks}), encoding="utf-8")
    return f


def test_donor_verdict_rules_on_a_small_table(tmp_path: Path) -> None:
    f = _style_file(tmp_path)
    anchor, donor = {"id": "a1"}, {"id": "d2"}
    assert ds.structure_donor_verdict(anchor, donor, 2, path=f) == (True, "")
    assert "照片" in ds.structure_donor_verdict(anchor, donor, 3, path=f)[1]
    assert "浅底" in ds.structure_donor_verdict(anchor, donor, 4, path=f)[1]
    assert "色相" in ds.structure_donor_verdict(anchor, donor, 5, path=f)[1]
    assert "复核否决" in ds.structure_donor_verdict(anchor, donor, 9, path=f)[1]
    # No measurement for either deck: no verdict, the planner's own family / polarity rules decide.
    assert ds.structure_donor_verdict({"id": "zz"}, donor, 3, path=f) == (True, "")


def test_vault_donor_verdicts_match_the_render_review() -> None:
    def ok(a: str, d: str, p: int) -> bool:
        return ds.structure_donor_verdict({"code": a}, {"code": d}, p)[0]

    assert ok("D006", "D027", 3)  # beige TOC from the same family, no picture
    assert not ok("D006", "D027", 32)  # closing whose calligraphy title is a picture
    assert not ok("D154", "D066", 24)  # misty-mountain photo strip (a soft photo the detail test missed)
    assert not ok("D035", "D093", 10)  # herbal-medicine photos in picture-filled frames
    assert not ok("D170", "D045", 2)  # TOC over a field photo
    assert not ok("D020", "D061", 23)  # vetoed: near-empty pale closing
    assert not ok("D063", "D044", 2)  # dark hexagon TOC on a mint deck
    assert not ok("D117", "D133", 26)  # divider with a row of village thumbnails (small photos add up)
    assert not ok("D020", "D150", 15)  # vetoed: dark-blue word-art closing with silhouettes on a pale deck
    assert ok("D001", "D016", 18)  # same dark-blue family, no photo


def test_hot_swap_runs_the_donor_check_for_structure_pages_only(monkeypatch: pytest.MonkeyPatch) -> None:
    from openppt.errors import VaultError
    from openppt.scene_bank import scene_validator as sv
    from openppt.scene_bank.cool_bank import load_cool_bank

    try:
        bank = load_cool_bank(None)
    except Exception as exc:  # pragma: no cover - no cached vault
        pytest.skip(f"flagship bank unavailable: {exc}")
    anchor = next((d for d in bank.get("decks") or [] if str(d.get("name", "")).startswith("36-矿井")), None)
    if anchor is None:  # pragma: no cover
        pytest.skip("36-矿井 not in the cached bank")
    asked: list[tuple[str, int]] = []

    def veto_all(a: dict, d: dict, p: int, **_kw: object) -> tuple[bool, str]:
        asked.append((str(d.get("rel")), int(p)))
        return False, "x"

    def offline(self: Any, *_a: Any, **_k: Any) -> Path:
        raise VaultError("TEST_OFFLINE", "no network in tests")

    monkeypatch.setattr(sv, "structure_donor_verdict", veto_all)
    monkeypatch.setattr(connectors.MSCoolVault, "fetch_file", offline)
    meta = {"rel": anchor["rel"], "name": anchor["name"]}
    for scene, want_checks in (("toc", True), ("market_charts", False)):
        asked.clear()
        with pytest.raises(sv.NoEligibleSlideError):
            sv._find_verified_replacement_slide(
                mode="flagship_3d", target_scene=scene, resolved_style=anchor["color_family"],
                anchor_deck_meta=meta, excluded_pairs=set(), expected_polarity="dark",
            )
        assert bool(asked) is want_checks, scene
        assert all(rel != anchor["rel"] for rel, _p in asked)  # the anchor's own pages are never questioned


# ---- the v0.6.1 dirty list, re-judged on the cleaned vault -----------------------------------------------------------

def test_dirty_list_keeps_only_decks_the_render_review_kept() -> None:
    from openppt.scene_bank.cool_bank import _KNOWN_DIRTY_FLAGSHIP_PENALTIES, _dirty_flagship_deck_penalty

    review = json.loads((REPO / "scripts" / "anchor_pool_review.json").read_text(encoding="utf-8"))
    listed = {tok for tok, _p in _KNOWN_DIRTY_FLAGSHIP_PENALTIES}
    verdicts = {code: v["dirty"] for code, v in review.items() if isinstance(v, dict) and "dirty" in v}
    assert len(verdicts) >= 25 and all(v["evidence"] for v in verdicts.values())
    for code, v in verdicts.items():
        toks = {t.strip() for t in v["token"].split("/")}
        assert bool(toks & listed) is v["keep"], (code, v)
    assert _dirty_flagship_deck_penalty({"name": "45-智星鸿运", "rel": "x/45-智星鸿运.pptx"}) == 0.0
    assert _dirty_flagship_deck_penalty({"name": "39-桥平科技", "rel": "x/39-桥平科技.pptx"}) >= 50.0


# ---- sweep classifier ------------------------------------------------------------------------------------------------

def _builder() -> Any:
    spec = importlib.util.spec_from_file_location("build_anchor_pool", REPO / "scripts" / "build_anchor_pool.py")
    mod = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(mod)
    return mod


def _sweep(per: list[tuple[int, str, str]], plan_roles: dict[int, str], gaps: list[dict] | None = None) -> dict:
    return {"id": "D999", "rc": 0, "asm": {
        "per_slide": [list(x) for x in per], "scene_gaps": gaps or [], "issues": [], "health": {"score": 95.0},
        "chapter_pages": {"requested": {"section_divider": 4}}, "donor_slides": [{"slide": 2, "deck_name": "46-乙"}]},
        "plan": [(i, sc, plan_roles.get(i, "anchor"), "x", i) for i, sc, _ro in per]}


def test_classifier_reads_restyled_own_pages_and_navbar_decks() -> None:
    m = _builder()
    base = [(1, "cover", "anchor"), (2, "toc", "anchor"), (3, "market_overview", "anchor"), (4, "closing", "anchor")]
    # The per-slide summary says "anchor"; the plan knows the TOC is the anchor's own page restyled.
    res = m.classify_sweep(_sweep(base, {2: "anchor_synth"}))
    assert res["cls"] == "S?" and res["toc"] == "synth" and res["supplied"]["toc"] == "母版页合成"
    # A late donor swap shows only in the per-slide summary: it wins over the plan.
    swapped = [(1, "cover", "anchor"), (2, "toc", "donor"), (3, "market_overview", "anchor"), (4, "closing", "anchor")]
    res = m.classify_sweep(_sweep(swapped, {}))
    assert res["toc"] == "borrowed" and res["supplied"]["toc"].startswith("借同色系")
    # A navigation-bar deck has no TOC page by design.
    nav = [(1, "cover", "anchor"), (2, "market_overview", "anchor"), (3, "closing", "anchor")]
    res = m.classify_sweep(_sweep(nav, {}, gaps=[{"scene": "toc", "reason": "navbar_deck_has_no_toc"}]))
    assert res["toc"] == "navbar" and res["cls"] == "B"
    res = m.classify_sweep(_sweep(nav, {}))
    assert res["cls"] == "C"


# ---- scientific previews from the dataset ----------------------------------------------------------------------------

def _sci_entry(data: bytes) -> dict[str, Any]:
    return {"code": "S900", "mode": "scientific", "rel": "",
            "preview": {"path": "previews/sci/S900_sheet.jpg", "sha256": hashlib.sha256(data).hexdigest(),
                        "size": len(data)}}


def test_scientific_preview_reads_the_pool_relative_dataset_path(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    data = b"\xff\xd8 sci sheet \xff\xd9"
    dest = tmp_path / "hf_scientific" / "previews" / "sci" / "S900_sheet.jpg"
    dest.parent.mkdir(parents=True)
    dest.write_bytes(data)
    for fetch in (True, False):
        got = ap.ensure_preview(_sci_entry(data), tmp_path, fetch=fetch)
        assert got["preview"] == str(dest.resolve()) and got["preview_source"] == "vault_sheet"
    dest.unlink()
    served = tmp_path / "served.jpg"
    monkeypatch.setattr(connectors.time, "sleep", lambda *_a: None)
    monkeypatch.setattr(connectors.HFScientificVault, "_candidate_urls", lambda self, rel: [served.as_uri()])
    import urllib.request as _ur

    real_open = _ur.OpenerDirector.open
    monkeypatch.setattr(connectors.urllib.request, "urlopen",
                        lambda req, timeout=None: real_open(_ur.build_opener(), req, timeout=timeout))
    served.write_bytes(data)
    got = ap.ensure_preview(_sci_entry(data), tmp_path, fetch=True)
    assert got["preview_source"] == "vault_sheet" and Path(got["preview"]).read_bytes() == data
    # Wrong bytes on the dataset: dropped, and the (here impossible) local render is the fallback.
    dest.unlink()
    served.write_bytes(bytes(reversed(data)))
    got = ap.ensure_preview(_sci_entry(data), tmp_path, fetch=True)
    assert got["preview"] is None and "校验不符" in got["preview_note"] and not dest.exists()


def test_pool_scientific_records_carry_checked_preview_sheets() -> None:
    rows = ap.load_anchor_pool("scientific")
    with_prev = [r for r in rows if r.get("preview")]
    assert rows and len(with_prev) == len(rows)
    for r in with_prev:
        assert r["preview"]["path"] == f"previews/sci/{r['code']}_sheet.jpg"
        assert len(r["preview"]["sha256"]) == 64 and int(r["preview"]["size"]) > 0


def test_clone_across_slides_reencodes_a_picture_python_pptx_cannot_add() -> None:
    """A vault master with a WEBP picture used to stop the whole assembly (36-矿井 in the v0.6.2 sweep)."""
    import io

    from PIL import Image
    from pptx import Presentation
    from pptx.util import Emu

    from openppt.assembler.shell_harmonizer import _clone_element_across_slides

    donor, target = Presentation(), Presentation()  # donor page and target deck live in different packages
    src = donor.slides.add_slide(donor.slide_layouts[6])
    dst = target.slides.add_slide(target.slide_layouts[6])
    png = io.BytesIO()
    Image.new("RGB", (8, 8), (200, 10, 10)).save(png, "PNG")
    png.seek(0)
    pic = src.shapes.add_picture(png, 0, 0, Emu(100000), Emu(100000))
    webp = io.BytesIO()
    Image.new("RGB", (8, 8), (10, 200, 10)).save(webp, "WEBP")
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
    rid = pic._element.find(".//a:blip", ns).get(f"{{{ns['r']}}}embed")
    src.part.related_part(rid)._blob = webp.getvalue()
    cloned, _ = _clone_element_across_slides(pic._element, src.part, dst.part, 100)
    new_rid = cloned.find(".//a:blip", ns).get(f"{{{ns['r']}}}embed")
    blob = dst.part.related_part(new_rid).blob
    assert Image.open(io.BytesIO(blob)).format == "PNG"
