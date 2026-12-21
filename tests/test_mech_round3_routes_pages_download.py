"""Round 3: long titles in short slots, spec/deck page mapping, reused template pages, nav prefill, download deadline."""
from __future__ import annotations

import http.server
import sys
import threading
import time
from pathlib import Path

import openppt.cli  # noqa: F401  (import order: cli before scene_bank)
import pytest

from openppt.errors import OpenPPTError, VaultError
from openppt.outline import _reused_template_pages
from openppt.rewriter.faithful_rewriter import _slot_text_of, _slot_with_text, rewrite_assembled_deck
from openppt.rewriter.slot_contract import build_spec_template, extract_slot_contract
from openppt.rewriter.spec_pages import parse_scene_tag, spec_page_mismatches
from openppt.rewriter.title_route import route_long_title, short_title
from openppt.vault import connectors

sys.path.insert(0, str(Path(__file__).parent))
from test_mech_round3_nav_ghost_emblem import _nav_contract, _nav_deck  # noqa: E402

SENTENCE = "全年服务1.86万人次同比增长18%"


# ---- 5. long title in a short title slot -------------------------------------------------------------------------

def test_sentence_moves_to_the_free_headline_slot_and_the_title_gets_a_label() -> None:
    slots = {"s03_t00": SENTENCE}
    plan = {"title_slot": "s03_t00", "title_cap": 4, "headline_slot": "s03_t02", "headline_cap": 18}
    rec = route_long_title(3, plan, slots, set(), _slot_text_of, _slot_with_text, chapter="工作回顾")
    assert rec["routed"] and slots == {"s03_t00": "工作回顾", "s03_t02": SENTENCE}
    assert "s03_t02" in rec["warning"]


def test_without_a_free_wider_slot_the_warning_names_the_exact_edit() -> None:
    slots = {"s03_t00": SENTENCE, "s03_t02": "别的内容"}
    plan = {"title_slot": "s03_t00", "title_cap": 4, "headline_slot": "s03_t02"}
    rec = route_long_title(3, plan, slots, set(), _slot_text_of, _slot_with_text, chapter="工作回顾")
    assert not rec["routed"] and slots["s03_t00"] == SENTENCE
    assert '"s03_t00"' in rec["warning"] and "≤4 字" in rec["warning"] and '"s03_t02"' in rec["warning"]
    no_slot = route_long_title(3, {"title_slot": "s03_t00", "title_cap": 4}, {"s03_t00": SENTENCE}, set(),
                               _slot_text_of, _slot_with_text)
    assert '"headline"' in no_slot["warning"] and "swap-slide" in no_slot["warning"]


def test_titles_that_fit_are_left_alone() -> None:
    assert route_long_title(3, {"title_slot": "t", "title_cap": 7}, {"t": "番茄病害"}, set(), _slot_text_of, _slot_with_text) is None
    assert short_title("番茄病害，减产两成", 4) == "番茄病害"
    assert short_title("番茄病害减产明显，人工识别效率低", 4) is None  # never a cut-off fragment
    assert short_title("全年服务1.86万人次同比增长18%", 4, "工作回顾") == "工作回顾"


# ---- 3. the page a spec slide was filled for --------------------------------------------------------------------

def _scenes() -> list[dict]:
    return [
        {"slide": 6, "target_scene": "case_impact", "deck_name": "27-可降解止血明胶", "orig_p": 10},
        {"slide": 9, "target_scene": "timeline_roadmap", "deck_name": "27-可降解止血明胶", "orig_p": 10},
        {"slide": 4, "target_scene": "process_workflow", "deck_name": "27-可降解止血明胶", "orig_p": 6},
    ]


def test_scene_stamp_against_contract_pages() -> None:
    assert parse_scene_tag("case_impact | 27-可降解止血明胶 p3") == {"scene": "case_impact", "deck": "27-可降解止血明胶", "page": 3}
    spec = {"slides": {
        "6": {"_scene": "case_impact | 27-可降解止血明胶 p3"},
        "4": {"_scene": "process_workflow | 27-可降解止血明胶 p6"},
    }}
    rows = spec_page_mismatches(spec, {"slide_scenes": _scenes()})
    assert rows == [{"slide": 6, "spec_page": "27-可降解止血明胶 p3", "deck_page": "27-可降解止血明胶 p10", "scene": "case_impact"}]


def test_rewrite_refuses_a_spec_filled_for_other_pages(tmp_path: Path) -> None:
    src = _nav_deck(tmp_path / "nav.pptx")
    c = extract_slot_contract(src)
    c["slide_scenes"] = [{"slide": s, "target_scene": "general_layout", "deck_name": "t", "orig_p": s + 10} for s in range(1, 6)]
    spec = {"contract": c, "slides": {"2": {"_scene": "general_layout | t p3", "slots": {}}}}
    with pytest.raises(OpenPPTError) as exc:
        rewrite_assembled_deck(src, spec, out_pptx=tmp_path / "out.pptx")
    assert exc.value.code == "SPEC_PAGE_MISMATCH" and "第2页" in exc.value.message and "spec_template" in exc.value.message


def test_two_content_slides_cut_from_one_template_page_are_flagged() -> None:
    issues = _reused_template_pages({"slide_scenes": _scenes()}, {6: 6, 9: 9, 4: 4})
    assert [(i["code"], i["slide"]) for i in issues] == [("template_page_reused", 9)]
    assert "--slide 9 --scene timeline_roadmap" in issues[0]["fix"]
    toc_twice = [
        {"slide": 2, "target_scene": "toc", "deck_name": "d", "orig_p": 9},
        {"slide": 5, "target_scene": "tech_architecture", "deck_name": "d", "orig_p": 9},
    ]
    assert _reused_template_pages({"slide_scenes": toc_twice}, {}) == []


# ---- 1. nav tabs prefilled with the TOC chapter names -------------------------------------------------------------

def test_spec_template_prefills_nav_tabs_with_chapter_names(tmp_path: Path) -> None:
    src = _nav_deck(tmp_path / "nav.pptx")
    c = _nav_contract(src)
    c["slide_scenes"] = [{"slide": 1, "target_scene": "cover", "deck_name": "t", "orig_p": 1}] + [
        {"slide": s, "target_scene": "general_layout", "deck_name": "t", "orig_p": s} for s in range(2, 6)
    ]
    tpl = build_spec_template(c)
    vals = [str(tpl["sync_groups"][f"sync_{k:02d}"]).rsplit("] ", 1)[-1] for k in range(1, 5)]
    assert vals == ["研究背景", "研究方法", "实验结果", "结论展望"]


# ---- 7. download total deadline ----------------------------------------------------------------------------------

class _Trickle(http.server.BaseHTTPRequestHandler):
    def do_GET(self) -> None:  # noqa: N802
        self.send_response(200)
        self.send_header("Content-Length", str(1_000_000))
        self.end_headers()
        try:
            for _ in range(200):
                self.wfile.write(b"x" * 1000)
                self.wfile.flush()
                time.sleep(0.05)
        except OSError:
            pass

    def log_message(self, *args) -> None:
        pass


def test_a_trickling_download_stops_at_its_total_deadline(tmp_path: Path, monkeypatch, capsys) -> None:
    srv = http.server.ThreadingHTTPServer(("127.0.0.1", 0), _Trickle)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    monkeypatch.setattr(connectors, "_PROGRESS_EVERY_S", 0.3)
    url = f"http://127.0.0.1:{srv.server_address[1]}/big.bin"
    dest = tmp_path / "big.bin"
    t0 = time.monotonic()
    try:
        with pytest.raises(VaultError) as exc:
            connectors._atomic_download_candidates([url], dest, [{}], timeout=5, deadline_s=1.5, retries=3)
    finally:
        srv.shutdown()
    assert time.monotonic() - t0 < 6.0  # the per-read timeout alone never fires on a trickle
    assert exc.value.code == "VAULT_DOWNLOAD_DEADLINE"
    assert "OPENPPT_DOWNLOAD_DEADLINE" in exc.value.message and "断点续传" in exc.value.message
    assert (tmp_path / ".big.bin.part").is_file() and not dest.exists()
    assert "openppt: 下载 big.bin" in capsys.readouterr().err


def test_deadline_comes_from_the_environment(monkeypatch) -> None:
    monkeypatch.setenv("OPENPPT_DOWNLOAD_DEADLINE", "900")
    assert connectors.download_deadline_s() == 900.0
    monkeypatch.setenv("OPENPPT_DOWNLOAD_DEADLINE", "junk")
    assert connectors.download_deadline_s() == connectors._DEFAULT_DOWNLOAD_DEADLINE_S
    assert connectors.download_deadline_s(12) == 12.0
