"""Round-4 mechanics: divider labels, stretched alignment, cover art routing, headline fallback, figure paths,
dropped-page stop, institutional lockups, elastic cards, swap-slide fallbacks / numbering, and the downloader
(mirror ranking, parallel ranged pieces, archive checks)."""

from __future__ import annotations

import copy
import http.server
import io
import json
import threading
import zipfile
from pathlib import Path

import pytest
from lxml import etree as ET

import openppt.cli as cli_mod  # noqa: F401 - import order: cli before scene_bank (circular import)
from openppt.outline import _resolve_path
from openppt.rewriter import faithful_rewriter as fr
from openppt.rewriter.card_fit import card_entries, plan_card_drop
from openppt.rewriter.emblem import blob_digest, crest_lockup_like, find_logo_marks
from openppt.rewriter.ghost_text import is_section_label, mark_fade_ghost_slots
from openppt.rewriter.headline import headline_unplaced_fix
from openppt.rewriter.slot_semantics import refresh_numbering_title
from openppt.rewriter.title_route import route_cover_art_title
from openppt.scene_bank.scene_validator import _swap_fallback_plan
from openppt.vault import connectors

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"


# ---- 0. a divider's fading 'Part 1' is a label, never a ghost ----------------------------------------------------

@pytest.mark.parametrize("txt", ["Part 1", "PART 02", "part one", "01", "第二章", "Chapter 3", "三"])
def test_section_labels(txt: str) -> None:
    assert is_section_label(txt)


@pytest.mark.parametrize("txt", ["市场与痛点", "Market", "Thank You", "2026年度"])
def test_words_are_not_section_labels(txt: str) -> None:
    assert not is_section_label(txt)


def test_fading_part_label_over_the_chapter_title_is_not_marked_ghost() -> None:
    slots = [
        {"slot_id": "s03_t00", "text": "Part 1", "fade_fill": True, "box_pt": [300, 150, 360, 70], "max_pt": 54},
        {"slot_id": "s03_t01", "text": "市场与痛点", "box_pt": [280, 190, 400, 70], "max_pt": 54},
        {"slot_id": "s03_t02", "text": "MARKET", "fade_fill": True, "box_pt": [300, 195, 360, 60], "max_pt": 54},
        {"slot_id": "s03_t03", "text": "旧", "fade_fill": True, "fade_ghost": True, "ghost_of": "x",
         "box_pt": [0, 0, 10, 10], "max_pt": 10},
    ]
    marked = mark_fade_ghost_slots(slots)
    assert "s03_t00" not in marked and not slots[0].get("fade_ghost")
    assert marked == ["s03_t02"]  # a real echo word still folds
    assert "fade_ghost" not in slots[3]  # stale flags from an earlier pass are cleared


# ---- 4. dist / just alignment that pulls characters apart --------------------------------------------------------

def _tx(algn: str, text: str, sz: int = 2000, box_w_emu: int | None = None) -> ET._Element:
    body = ET.fromstring(
        f'<p:txBody xmlns:p="{P_NS}" xmlns:a="{A_NS}"><a:bodyPr lIns="0" rIns="0"/>'
        f'<a:p><a:pPr algn="{algn}"/><a:r><a:rPr lang="zh-CN" sz="{sz}"/><a:t>{text}</a:t></a:r></a:p></p:txBody>'
    )
    return body


def _algn(body: ET._Element) -> str:
    return body.find(f"{{{A_NS}}}p/{{{A_NS}}}pPr").get("algn")


def test_short_distributed_label_is_centred() -> None:
    body = _tx("dist", "年度总结")
    assert fr._relax_stretched_alignment(body, (0, 0, 300, 40)) == 1
    assert _algn(body) == "ctr"


def test_line_that_fills_its_box_keeps_dist() -> None:
    body = _tx("dist", "一二三四五六七八九十", sz=2000)  # ~212 pt of text in a 215 pt line
    assert fr._relax_stretched_alignment(body, (0, 0, 215, 40)) == 0
    assert _algn(body) == "dist"


def test_justified_line_broken_by_a_long_number_goes_left() -> None:
    body = _tx("just", "年费订阅：0.98/2.98/6.98万元每年起", sz=1400)
    assert fr._relax_stretched_alignment(body, (0, 0, 120, 60)) == 1
    assert _algn(body) == "l"


def test_justified_cjk_paragraph_without_long_token_is_left_alone() -> None:
    body = _tx("just", "这是一段很长很长的中文正文需要换行显示在卡片里面", sz=1400)
    assert fr._relax_stretched_alignment(body, (0, 0, 120, 60)) == 0
    assert _algn(body) == "just"


# ---- 3. cover art title: a whole short name, the rest on the title line ------------------------------------------

def _cover_slots() -> list[dict]:
    return [
        {"slot_id": "s01_t00", "role_hint": "cover_title", "box_pt": [259.3, 72.8, 426.3, 124.3], "max_pt": 138.0, "orig_u": 2.0},
        {"slot_id": "s01_t01", "role_hint": "cover_title", "box_pt": [64.3, 202.0, 843.0, 63.0], "max_pt": 66.0, "orig_u": 6.0, "budget_u": [5.0, 12.0]},
        {"slot_id": "s01_t02", "role_hint": "cover_subtitle", "box_pt": [259.0, 285.4, 447.1, 40.1], "max_pt": 24.9, "orig_u": 17.0, "budget_u": [14.0, 20.0]},
    ]


def test_cover_art_slot_takes_the_whole_brand_name_and_never_cuts_it() -> None:
    slots = {"s01_t00": {"t": "山野", "sz": 112}, "s01_t01": "", "s01_t02": "山野茶事2026年度市场营销总结"}
    hidden = {"s01_t01"}
    r = route_cover_art_title(
        1, _cover_slots(), slots, hidden, fr._slot_text_of, fr._slot_with_text,
        deck_title="山野茶事2026年度市场营销总结",
    )
    assert r is not None and r["name"] == "山野茶事"
    assert fr._slot_text_of(slots["s01_t00"]) == "山野茶事"
    assert fr._slot_text_of(slots["s01_t02"]) == "2026年度市场营销总结"
    assert "s01_t01" in hidden  # the hidden wide line stays hidden: the rest sits where it already was


def test_cover_art_slot_four_char_topic_moves_rest_to_the_title_line() -> None:
    slots = {"s01_t00": {"t": "分类", "sz": 110}, "s01_t01": "垃圾分类工作汇报", "s01_t02": "某街道2026年推进情况"}
    r = route_cover_art_title(
        1, _cover_slots(), slots, set(), fr._slot_text_of, fr._slot_with_text, deck_title="垃圾分类工作汇报",
    )
    assert r is not None and r["name"] == "垃圾分类"
    assert fr._slot_text_of(slots["s01_t01"]) == "工作汇报"
    assert slots["s01_t02"] == "某街道2026年推进情况"  # filler content elsewhere is never taken over


# ---- 8. a headline the page cannot place: exact edits ------------------------------------------------------------

def test_unplaced_headline_warning_names_the_body_slot_edit() -> None:
    c_slots = [
        {"slot_id": "s08_t00", "role_hint": "slide_title", "box_pt": [40, 20, 200, 40]},
        {"slot_id": "s08_t01", "role_hint": "body", "box_pt": [60, 120, 400, 200]},
    ]
    msg = headline_unplaced_fix(
        8, "全年门店增至126家，同店增长12%", c_slots, {"s08_t01": ["第一行", "第二行"]}, set(),
        {"title_slot": "s08_t00", "title_cap": 6}, "pain_points",
    )
    assert "s08_t01" in msg and "全年门店增至126家，同店增长12%" in msg and "第一行" in msg
    assert "swap-slide" in msg and "headline" in msg


# ---- 9. outline figures: work/x.png and x.png both resolve -------------------------------------------------------

def test_figure_paths_resolve_with_or_without_the_work_prefix(tmp_path: Path, monkeypatch) -> None:
    work = tmp_path / "work"
    work.mkdir()
    (work / "fig.png").write_bytes(b"x")
    monkeypatch.chdir(tmp_path / "work")
    assert _resolve_path("fig.png", work) == work / "fig.png"
    assert _resolve_path("work/fig.png", work).resolve() == (work / "fig.png").resolve()
    assert _resolve_path(str(work / "fig.png"), None) == work / "fig.png"
    assert _resolve_path("missing.png", work) == work / "missing.png"


# ---- 5. assemble never drops outline pages silently --------------------------------------------------------------

def test_dropped_pages_message_lists_pages_and_fixes() -> None:
    assert cli_mod._dropped_pages_message({"page_map": {"1": 1, "2": 2}}, "D079") is None
    msg = cli_mod._dropped_pages_message({"page_map": {"1": 1, "3": None, "6": None}}, "D079")
    assert msg and "3、6" in msg and "--max-donors 1" in msg and "D079" in msg
    assert cli_mod.ASSEMBLE_PAGES_DROPPED_EXIT == 3


def test_divider_gaps_come_from_the_plan_policy() -> None:
    plan = {"assembly_policy": {"scene_gaps": [{"scene": "section_divider", "reason": "anchor_has_no_true_divider"},
                                               {"scene": "toc", "reason": "other"}]}}
    gaps = cli_mod._divider_gaps(plan)
    assert len(gaps) == 1 and gaps[0]["scene"] == "section_divider"


# ---- 1. emblem hide: institutional lockups, never plain square pictures ------------------------------------------

def _png(draw) -> bytes:
    from PIL import Image, ImageDraw

    im = Image.new("RGBA", (360, 120), (0, 0, 0, 0))
    draw(ImageDraw.Draw(im))
    buf = io.BytesIO()
    im.save(buf, "PNG")
    return buf.getvalue()


def _lockup_png() -> bytes:
    def d(dr):
        dr.ellipse((4, 4, 116, 116), outline=(255, 255, 255, 255), width=6)  # the crest ring
        dr.rectangle((40, 40, 80, 80), fill=(255, 255, 255, 255))  # something inside the crest
        for i in range(4):  # the wordmark
            dr.rectangle((140 + i * 52, 35, 180 + i * 52, 85), fill=(255, 255, 255, 255))
    return _png(d)


def _wordart_png() -> bytes:
    def d(dr):
        for i in range(6):
            dr.rectangle((10 + i * 58, 30, 50 + i * 58, 90), fill=(255, 255, 255, 255))
    return _png(d)


def _pic(name: str) -> ET._Element:
    return ET.fromstring(
        f'<p:pic xmlns:p="{P_NS}" xmlns:a="{A_NS}"><p:nvPicPr><p:cNvPr id="5" name="{name}"/></p:nvPicPr></p:pic>'
    )


def test_crest_lockup_detector() -> None:
    assert crest_lockup_like(_lockup_png())
    assert not crest_lockup_like(_wordart_png())
    assert not crest_lockup_like(None)


def test_logo_marks_lockup_and_running_mark_but_not_square_icons() -> None:
    lock, icon, run = _pic("组合 16"), _pic("图片 3"), _pic("图片 9")
    blobs = {id(lock): _lockup_png(), id(icon): _wordart_png(), id(run): b"running-mark-bytes"}
    leaves = [
        ("pic", lock, (330.0, 66.0, 300.0, 100.0)),  # wide white lockup, upper half
        ("pic", icon, (100.0, 300.0, 60.0, 60.0)),  # plain square picture, no logo role or name
        ("pic", run, (40.0, 20.0, 120.0, 40.0)),  # shows the layouts' running corner mark
    ]
    marks = find_logo_marks(
        leaves, (960.0, 540.0), {"replaceable_pics": []}, blob_of=lambda el: blobs.get(id(el)),
        running_marks={blob_digest(b"running-mark-bytes")},
    )
    found = {id(e) for m in marks for e in m["els"]}
    assert id(lock) in found and id(run) in found and id(icon) not in found


def test_logo_role_on_a_square_picture_is_a_mark() -> None:
    el = _pic("图片 2")
    c_slide = {"replaceable_pics": [{"box_pt": [800, 20, 60, 60], "role": "content_photo", "sub_role": "brand_or_badge"}]}
    marks = find_logo_marks([("pic", el, (800.0, 20.0, 60.0, 60.0))], (960.0, 540.0), c_slide)
    assert len(marks) == 1 and marks[0]["els"] == [el]


# ---- 2. elastic cards ---------------------------------------------------------------------------------------------

def _card_row(drop: set[int]):
    entries, shapes = [], []
    for i in range(4):
        x = 60.0 + i * 222.0
        entries.append((f"head{i}", (x + 47.0, 169.0, 90.0, 57.0), i in drop))
        shapes += [
            (f"frame{i}", (x, 130.0, 200.0, 300.0)),
            (f"banner{i}", (x - 4.0, 163.0, 189.0, 73.0)),
            (f"body{i}", (x + 8.0, 219.0, 162.0, 139.0)),
        ]
    shapes.append(("wave", (0.0, 400.0, 960.0, 140.0)))
    return entries, shapes


def test_empty_card_is_dropped_and_the_row_closes_up_centred() -> None:
    entries, shapes = _card_row({2})
    plan = plan_card_drop(entries, shapes)
    assert plan["kind"] == "row"
    assert set(plan["remove"]) == {"frame2", "banner2", "body2"}
    moved = {k: dx for k, dx, _dy in plan["shifts"]}
    assert "wave" not in moved and "frame2" not in moved
    # three cards at pitch 222 around the old row centre (cards 0..3 -> centre between 1 and 2)
    assert moved["head0"] == pytest.approx(111.0) and moved["frame1"] == pytest.approx(111.0)
    assert moved["head3"] == pytest.approx(-111.0) and moved["body3"] == pytest.approx(-111.0)


def test_full_row_or_grid_is_left_alone() -> None:
    entries, shapes = _card_row(set())
    assert plan_card_drop(entries, shapes)["remove"] == []
    grid = [(f"h{i}", (100.0 + (i % 2) * 300.0, 100.0 + (i // 2) * 200.0, 90.0, 40.0), i == 3) for i in range(4)]
    assert plan_card_drop(grid, [])["shifts"] == []


def test_card_entries_prefer_heads_then_bodies() -> None:
    heads = [{"slot_id": f"s04_t0{i}", "role_hint": "card_title"} for i in range(3)]
    bodies = [{"slot_id": f"s05_t0{i}", "role_hint": "card_body"} for i in range(4)]
    assert card_entries(heads + bodies) == ["s04_t00", "s04_t01", "s04_t02"]
    assert card_entries(heads[:2] + bodies) == [b["slot_id"] for b in bodies]
    assert card_entries(heads[:2]) == []


# ---- 6. swap-slide: numbering follows the new page, scene fallbacks ----------------------------------------------

def test_numbering_title_slot_follows_the_swapped_page() -> None:
    num = {"content_titles": {"4": "s04_t00", "7": "s07_t03"}}
    assert refresh_numbering_title(num, 7, {"_title_plan": {"title_slot": "s07_t00"}}) == "s07_t00"
    assert num["content_titles"] == {"4": "s04_t00", "7": "s07_t00"}
    fresh = {"content_titles": {"7": "s07_t02"}}
    assert refresh_numbering_title(num, 7, {"_title_plan": {"title_slot": "s07_t00"}}, fresh) == "s07_t02"
    assert refresh_numbering_title(num, 9, {"_title_plan": {"title_slot": "s09_t00"}}) is None  # not a content page
    assert "9" not in num["content_titles"]
    num2 = {"content_titles": {"5": "s05_t01"}}
    refresh_numbering_title(num2, 5, {})
    assert num2["content_titles"] == {}


def test_carry_over_updates_the_spec_numbering(tmp_path: Path) -> None:
    from openppt.rewriter.slot_semantics import carry_over_into_spec

    sp = tmp_path / "rewrite_spec.json"
    sp.write_text(json.dumps({"numbering": {"content_titles": {"7": "s07_t03"}}, "slides": {"7": {}}}), encoding="utf-8")
    res = carry_over_into_spec(str(sp), 7, {}, {"_title_plan": {"title_slot": "s07_t00"}})
    assert res["ok"] and res.get("numbering_title_slot") == "s07_t00"
    assert json.loads(sp.read_text(encoding="utf-8"))["numbering"]["content_titles"]["7"] == "s07_t00"


def test_swap_fallback_plan() -> None:
    plan = _swap_fallback_plan("scientific", "pain_points", False)
    assert plan[0] == ("comparison_table", False) and plan[-1] == ("pain_points", True)
    assert ("general_layout", False) in plan
    assert _swap_fallback_plan("flagship_3d", "pain_points", False)[-1] != ("pain_points", True)
    assert _swap_fallback_plan("scientific", "pain_points", True)[-1] != ("pain_points", True)  # own template only
    assert _swap_fallback_plan("scientific", "section_divider", False) == []
    assert _swap_fallback_plan("scientific", "unknown_scene", False) == [("general_layout", False), ("unknown_scene", True)]


# ---- 7. downloads: mirror ranking, parallel ranged pieces, archive checks ----------------------------------------

def _zip_bytes(n_members: int = 6, size: int = 400_000) -> bytes:
    import os as _os

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_STORED) as zf:
        for i in range(n_members):
            zf.writestr(f"ppt/media/m{i}.bin", _os.urandom(size))
    return buf.getvalue()


class _RangeServer(http.server.ThreadingHTTPServer):
    payload = b""
    hits: list = []


class _RangeHandler(http.server.BaseHTTPRequestHandler):
    def do_GET(self) -> None:  # noqa: N802
        data = self.server.payload
        self.server.hits.append(self.headers.get("Range"))
        rng = self.headers.get("Range")
        if rng and rng.startswith("bytes="):
            a, _, b = rng[6:].partition("-")
            start, end = int(a), (int(b) if b else len(data) - 1)
            end = min(end, len(data) - 1)
            self.send_response(206)
            self.send_header("Content-Range", f"bytes {start}-{end}/{len(data)}")
            body = data[start:end + 1]
        else:
            self.send_response(200)
            body = data
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        try:
            self.wfile.write(body)
        except OSError:
            pass

    def log_message(self, *args) -> None:
        pass


def _serve(payload: bytes):
    srv = _RangeServer(("127.0.0.1", 0), _RangeHandler)
    srv.payload, srv.hits = payload, []
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv


def test_parallel_ranged_download_of_an_archive_is_intact(tmp_path: Path, monkeypatch) -> None:
    payload = _zip_bytes()
    a, b = _serve(payload), _serve(payload)
    try:
        urls = [f"http://127.0.0.1:{s.server_address[1]}/deck.pptx" for s in (a, b)]
        dest = tmp_path / "cache" / "deck.pptx"
        out = connectors._atomic_download_candidates(urls, dest, [{}], timeout=10, rank_dir=tmp_path / "cache")
    finally:
        a.shutdown()
        b.shutdown()
    assert out.read_bytes() == payload
    assert not list(dest.parent.glob(".deck.pptx.part*")) and not (dest.parent / ".deck.pptx.lock").exists()
    ranges = [h for h in a.hits + b.hits if h and h != f"bytes=0-{connectors._PROBE_BYTES - 1}"]
    assert len(ranges) >= 2  # the body came in several ranged pieces
    rank = json.loads((tmp_path / "cache" / "mirror_rank.json").read_text(encoding="utf-8"))
    assert set(rank["bps"]) == {"127.0.0.1"}


def test_rank_is_per_vault_cache_and_memory_only_without_one(tmp_path: Path) -> None:
    connectors._save_rank(tmp_path, {"ms-resolve": 9.0, "huggingface.co": 1.0})
    connectors._MIRROR_RANK.clear()
    assert connectors._load_rank(tmp_path) == {"ms-resolve": 9.0, "huggingface.co": 1.0}
    connectors._save_rank(None, {"x": 1.0})
    assert connectors._load_rank(None) == {"x": 1.0}
    assert not (Path.cwd() / "mirror_rank.json").exists()
    order = connectors._order_by_rank(
        ["https://huggingface.co/a", "https://www.modelscope.cn/models/x/resolve/master/a"], {"ms-resolve": 9.0, "huggingface.co": 1.0}
    )
    assert "modelscope" in order[0]


def test_a_corrupt_cached_archive_is_downloaded_again(tmp_path: Path, capsys) -> None:
    payload = _zip_bytes(3, 50_000)
    dest = tmp_path / "deck.pptx"
    broken = bytearray(payload)
    broken[200:260] = b"\0" * 60  # inside the first stored member: the directory still reads
    dest.write_bytes(bytes(broken))
    srv = _serve(payload)
    try:
        out = connectors._atomic_download_candidates(
            [f"http://127.0.0.1:{srv.server_address[1]}/deck.pptx"], dest, [{}], timeout=10
        )
    finally:
        srv.shutdown()
    assert out.read_bytes() == payload
    assert "已损坏" in capsys.readouterr().err


def test_archive_intact_accepts_a_stale_manifest_hash_when_members_read(tmp_path: Path) -> None:
    p = tmp_path / "d.pptx"
    p.write_bytes(_zip_bytes(2, 1000))
    assert connectors._archive_intact(p, "0" * 64)
    assert (tmp_path / ".d.pptx.ok").is_file()


def test_modelscope_resolve_is_tried_before_the_files_api(tmp_path: Path) -> None:
    v = connectors.MSCoolVault(cache_dir=tmp_path)
    urls = [u for u in v._candidate_urls("decks_full/D016.pptx") if "modelscope" in u]
    assert urls and "/resolve/" in urls[0]
