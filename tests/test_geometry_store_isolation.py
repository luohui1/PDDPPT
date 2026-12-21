"""Tests never write derived state into the real template cache: the chapter-page geometry store, the template
usage memory and the scientific bank index are redirected by tests/conftest.py, while cache-backed tests still
read the real cache (OPENPPT_CACHE_DIR is not overridden)."""
from __future__ import annotations

import hashlib
import json
from pathlib import Path

import openppt.cli  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)
from pptx import Presentation
from pptx.util import Pt

from openppt.scene_bank import diversity, scientific_bank
from openppt.scene_bank import scene_validator as sv
from openppt.vault.credentials import get_cache_root

PROBE = "FakeIsolationProbe.pptx"


def _real_root() -> Path:
    return get_cache_root().resolve()


def _fingerprint(path: Path) -> tuple[int, int, str] | None:
    if not path.is_file():
        return None
    st = path.stat()
    return st.st_mtime_ns, st.st_size, hashlib.sha256(path.read_bytes()).hexdigest()


def _outside_real_cache(path: Path | None) -> bool:
    return path is not None and not Path(path).resolve().is_relative_to(_real_root())


def _divider_and_content_deck(path: Path) -> None:
    prs = Presentation()
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)
    num = s1.shapes.add_textbox(Pt(380), Pt(190), Pt(200), Pt(120))
    num.text_frame.text = "01"
    num.text_frame.paragraphs[0].runs[0].font.size = Pt(96)
    head = s1.shapes.add_textbox(Pt(330), Pt(330), Pt(300), Pt(50))
    head.text_frame.text = "项目背景"
    head.text_frame.paragraphs[0].runs[0].font.size = Pt(32)
    s2 = prs.slides.add_slide(blank)
    title = s2.shapes.add_textbox(Pt(40), Pt(30), Pt(300), Pt(44))
    title.text_frame.text = "一、项目背景"
    title.text_frame.paragraphs[0].runs[0].font.size = Pt(30)
    body = s2.shapes.add_textbox(Pt(60), Pt(140), Pt(800), Pt(200))
    body.text_frame.text = "高原电网线路长、环境恶劣，人工巡检效率低且风险高。"
    body.text_frame.paragraphs[0].runs[0].font.size = Pt(20)
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    prs.save(str(path))


def test_recording_geometry_leaves_the_real_store_untouched(tmp_path: Path) -> None:
    real_store = _real_root() / sv._GEOMETRY_FILE
    before = _fingerprint(real_store)
    real_keys = set(json.loads(real_store.read_text(encoding="utf-8"))) if before else set()

    # Checked before anything is recorded, so a broken redirect cannot litter the real store.
    assert _outside_real_cache(sv._geometry_store_path(None))
    assert _outside_real_cache(sv._geometry_store_path(_real_root() / "ms_cool"))
    # A root the test passes itself is not redirected.
    assert sv._geometry_store_path(tmp_path) == tmp_path / sv._GEOMETRY_FILE

    deck = tmp_path / "t.pptx"
    _divider_and_content_deck(deck)
    assert sv.record_template_geometry(deck, PROBE) == {1: True, 2: False}  # the cli anchor path: cache_root=None
    sv.record_template_geometry(deck, "FakeIsolationProbe2.pptx", cache_root=_real_root() / "hf_scientific")
    sv.record_broken_template("FakeBrokenProbe.pptx", "BadZipFile: isolation probe")

    assert _fingerprint(real_store) == before
    store = sv._load_geometry_store(None)
    assert {PROBE, "FakeIsolationProbe2.pptx", "FakeBrokenProbe.pptx"} <= set(store)
    # The per-test copy is seeded from the real store, so cache-backed planning sees the same verdicts.
    assert real_keys <= set(store)
    bank = {"decks": [{"rel": PROBE, "slides": [{"p": 1}, {"p": 2}]}, {"rel": "FakeBrokenProbe.pptx", "slides": []}]}
    sv.apply_chapter_geometry(bank)
    assert [s["div_geo_ok"] for s in bank["decks"][0]["slides"]] == [True, False]
    assert bank["decks"][1]["broken"]


def test_each_test_starts_from_the_real_store_again() -> None:
    # Probes recorded by the test above stay in its own copy.
    assert PROBE not in sv._load_geometry_store(None)


def test_usage_memory_never_reaches_the_real_cache(monkeypatch) -> None:
    real_usage = _real_root() / "recent_template_usage.json"
    before = _fingerprint(real_usage)
    monkeypatch.delenv("OPENPPT_USAGE_FILE", raising=False)  # rotation memory on, default location

    assert _outside_real_cache(diversity._usage_file(None))
    assert diversity.load_recent_usage(None) == {"anchors": [], "donors": []}  # empty, not the real memory
    diversity.record_plan_usage("FakeIsolationProbe", [("FakeDonorProbe", 2)])
    assert [a["name"] for a in diversity.load_recent_usage(None)["anchors"]] == ["FakeIsolationProbe"]
    assert _fingerprint(real_usage) == before


def test_scientific_bank_index_is_not_rewritten() -> None:
    real_index = _real_root() / "hf_scientific" / "scientific_slide_bank.json"
    before = _fingerprint(real_index)
    # The real hf root comes back as a shadowing path; checked before the bank (re)builds its index.
    assert type(scientific_bank._resolve_hf_root(None)) is not type(Path())

    bank = scientific_bank.build_or_load_scientific_bank()
    again = scientific_bank.build_or_load_scientific_bank()  # served from the session shadow when it rescanned
    assert [d["rel"] for d in again["decks"]] == [d["rel"] for d in bank["decks"]]
    # Templates are still read from the real cache.
    assert all(Path(d["path"]).resolve().is_relative_to(_real_root()) for d in bank["decks"] if d.get("path"))
    assert _fingerprint(real_index) == before
