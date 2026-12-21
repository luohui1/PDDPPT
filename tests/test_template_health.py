"""Template health (S4): only what the engine cannot repair is scored.

Synthetic decks pin exact scores per signal (empty frames, layout-baked brand text, low-res kept images, domain-locked
walls, divider style mix, chapter numbers drawn as graphics). Reference decks are read from the real cache when it is
present (read only) and skipped otherwise.
"""
from __future__ import annotations

import io
import json
from pathlib import Path
from typing import Any

import numpy as np
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Pt
import pytest

import openppt.cli  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)
from openppt.rewriter.slot_contract import extract_slot_contract
from openppt.scene_bank.template_health import HEALTH_VERSION, SIGNALS, compute_template_health

ZERO = {s: 0.0 for s in SIGNALS}


# ---- fixture helpers -----------------------------------------------------------------------------------------------

def _deck() -> Any:
    prs = Presentation()
    prs.slide_width = Pt(960)
    prs.slide_height = Pt(540)
    return prs


def _blank(prs: Any) -> Any:
    return prs.slides.add_slide(prs.slide_layouts[6])


def _text(slide: Any, x: float, y: float, w: float, h: float, text: str, size: float) -> Any:
    shp = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    shp.text_frame.text = text
    shp.text_frame.paragraphs[0].runs[0].font.size = Pt(size)
    return shp


def _noise(seed: int, w: int, h: int) -> io.BytesIO:
    rng = np.random.default_rng(seed)
    buf = io.BytesIO()
    Image.fromarray(rng.integers(20, 235, size=(h, w, 3), dtype=np.uint8)).save(buf, format="PNG")
    buf.seek(0)
    return buf


def _flat(w: int, h: int, rgb: tuple[int, int, int] = (255, 255, 255)) -> io.BytesIO:
    buf = io.BytesIO()
    Image.new("RGB", (w, h), rgb).save(buf, format="PNG")
    buf.seek(0)
    return buf


def _ramp(w: int, h: int) -> io.BytesIO:
    row = np.linspace(30, 220, w, dtype=np.uint8)
    arr = np.repeat(np.repeat(row[None, :, None], h, axis=0), 3, axis=2)
    buf = io.BytesIO()
    Image.fromarray(arr).save(buf, format="PNG")
    buf.seek(0)
    return buf


def _picture(slide: Any, img: io.BytesIO, x: float, y: float, w: float, h: float, name: str | None = None) -> Any:
    pic = slide.shapes.add_picture(img, Pt(x), Pt(y), Pt(w), Pt(h))
    if name:
        pic.name = name
    return pic


def _rect(slide: Any, x: float, y: float, w: float, h: float, name: str, fill: str = "theme") -> Any:
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
    shp.name = name
    if fill == "solid":
        shp.fill.solid()
    elif fill == "gradient":
        shp.fill.gradient()
    elif fill == "none":
        shp.fill.background()
    return shp


def _cover(prs: Any) -> None:
    s = _blank(prs)
    _text(s, 80, 200, 800, 80, "智能巡检机器人项目汇报", 44)
    _text(s, 80, 300, 400, 30, "汇报单位：某某团队", 18)


def _content(prs: Any, title: str = "研究内容") -> Any:
    s = _blank(prs)
    _text(s, 60, 30, 400, 40, title, 28)
    _text(s, 60, 110, 400, 120, "这里是正文内容说明文字，介绍本页的要点。", 16)
    _text(s, 500, 110, 400, 120, "这里是另一段正文内容，补充说明数据来源。", 16)
    return s


def _closing(prs: Any) -> None:
    s = _blank(prs)
    _text(s, 280, 220, 400, 90, "感谢聆听", 60)


def _divider(prs: Any, number: str | None, title: str, *, at_left: bool = False) -> Any:
    s = _blank(prs)
    if number is not None:
        if at_left:
            _text(s, 60, 330, 200, 120, number, 80)
        else:
            _text(s, 380, 120, 200, 150, number, 120)
    _text(s, 300 if at_left else 280, 360 if at_left else 320, 360 if at_left else 400, 60, title, 40)
    return s


def _save(prs: Any, path: Path) -> Path:
    prs.save(str(path))
    return path


def _health(path: Path, **kw: Any) -> dict[str, Any]:
    return compute_template_health(path, extract_slot_contract(path), explain=True, **kw)


# ---- synthetic decks -----------------------------------------------------------------------------------------------

def test_clean_deck_scores_100(tmp_path: Path) -> None:
    prs = _deck()
    _cover(prs)
    toc = _blank(prs)
    _text(toc, 80, 40, 200, 60, "目录", 40)
    for i, title in enumerate(["研究背景", "研究方法", "研究结论"]):
        _text(toc, 300, 150 + i * 90, 80, 50, f"0{i + 1}", 28)
        _text(toc, 400, 150 + i * 90, 300, 50, title, 24)
    for i, title in enumerate(["研究背景", "研究方法", "研究结论"]):
        _divider(prs, f"0{i + 1}", title)
        _content(prs, title)
    _closing(prs)
    path = _save(prs, tmp_path / "clean.pptx")

    h = _health(path)
    assert h["hv"] == HEALTH_VERSION
    assert h["score"] == 100.0
    assert h["pen"] == ZERO
    assert h["pages"] == {}
    assert h["reasons"] == []
    assert h["facts"]["tocs"] == [2]
    assert h["facts"]["dividers"] == [3, 5, 7]
    # The contract is extracted when the caller has none.
    plain = compute_template_health(path)
    assert {k: plain[k] for k in ("score", "pen", "pages")} == {k: h[k] for k in ("score", "pen", "pages")}
    assert "facts" not in plain


def test_empty_frames_engine_cannot_fill(tmp_path: Path) -> None:
    prs = _deck()
    _cover(prs)                                                          # p1
    _rect(_content(prs), 300, 260, 300, 200, "Picture 3", "solid")       # p2: solid mask left without its photo
    _rect(_content(prs), 300, 260, 300, 200, "图片 5-mask")              # p3: theme-filled picture mask
    s = _content(prs)                                                    # p4: mask with its photo on top -> fine
    _rect(s, 300, 260, 300, 200, "Picture 7", "solid")
    _picture(s, _noise(1, 300, 200), 300, 260, 300, 200)
    _rect(_content(prs), 0, 0, 960, 540, "Picture 9-mask", "gradient")   # p5: full-slide gradient overlay -> fine
    _rect(_content(prs), 300, 260, 300, 200, "Picture 11", "none")       # p6: outline only -> fine
    _picture(_content(prs), _flat(300, 200), 300, 260, 300, 200, "图片 12")  # p7: flat white stand-in for a photo
    s = _content(prs)                                                    # p8: flat card under text -> fine
    _picture(s, _flat(300, 200, (40, 60, 120)), 300, 260, 300, 200, "图片 14")
    _text(s, 310, 270, 280, 180, "卡片里的说明文字", 16)
    s = _blank(prs)                                                      # p9: help page -> skipped, not penalised
    _text(s, 60, 30, 400, 40, "使用说明", 28)
    _rect(s, 300, 260, 300, 200, "Picture 13", "solid")
    prs.slides.add_slide(prs.slide_layouts[8])                           # p10: empty <p:ph type="pic">
    path = _save(prs, tmp_path / "frames.pptx")

    h = _health(path)
    assert h["facts"]["placeable"] == 9
    assert h["facts"]["skipped_help"] == [9]
    assert h["pen"] == {**ZERO, "frames": 44.4}  # 100 x 4/9
    assert h["score"] == 55.6
    assert h["pages"] == {"2": ["frames"], "3": ["frames"], "7": ["frames"], "10": ["frames"]}
    assert h["reasons"] and h["reasons"][0].startswith("空图片框：第2、3、7、10页")


def test_brand_counts_only_layout_text_the_engine_cannot_reach(tmp_path: Path) -> None:
    prs = _deck()
    branded, plain = prs.slide_layouts[5], prs.slide_layouts[6]
    pages = [prs.slides.add_slide(branded) for _ in range(2)]
    pages += [prs.slides.add_slide(plain) for _ in range(4)]
    hidden_master = prs.slides.add_slide(branded)
    hidden_master._element.set("showMasterSp", "0")  # p7 hides layout / master shapes
    for i, s in enumerate(pages + [hidden_master]):
        _text(s, 60, 120, 500, 60, f"第{i + 1}页的正文内容说明", 18)
    _text(pages[5], 700, 500, 200, 24, "半刻不晚设计", 10)  # page's own text box: rewritten like template text
    # Bake vendor text into the layouts. 熊猫办公 is in the vendor lexicon's anywhere list, so the rewriter scrubs it
    # from layout text and it costs nothing. 启智设计 is a vendor mark only where names are judged (shape names, alt
    # text), so the text scrub leaves it in the layout and the deck carries it: that is what ``brand`` counts.
    # (This fixture used 亮亮图文旗舰店 until MASTER_WATERMARK_RE became the full anywhere lexicon; the engine now
    # scrubs that one too, so it no longer shows the penalty.)
    for layout, word in ((branded, "启智设计工作室"), (plain, "熊猫办公")):
        tb = _text(pages[0], 760, 510, 180, 20, word, 9)
        layout.shapes._spTree.append(tb._element)
    path = _save(prs, tmp_path / "brand.pptx")

    h = _health(path)
    assert h["pen"] == {**ZERO, "brand": 14.3}  # 50 x 2/7
    assert h["score"] == 85.7
    assert h["pages"] == {"1": ["brand"], "2": ["brand"]}
    assert "启智设计" in h["reasons"][0]


def test_lowres_counts_only_detailed_images_the_output_keeps(tmp_path: Path) -> None:
    prs = _deck()
    _cover(prs)
    s = _blank(prs)                                                   # p2: 300 px backdrop on 960 pt -> 22 dpi
    _picture(s, _noise(2, 300, 169), 0, 0, 960, 540, "Backdrop")
    _text(s, 60, 30, 400, 40, "研究背景", 28)
    s = _blank(prs)                                                   # p3: sharp backdrop -> fine
    _picture(s, _noise(3, 1600, 900), 0, 0, 960, 540, "Backdrop")
    _text(s, 60, 30, 400, 40, "研究方法", 28)
    s = _content(prs)                                                 # p4: low-res content photo is replaced -> fine
    _picture(s, _noise(4, 60, 40), 300, 260, 300, 200, "Photo")
    s = _blank(prs)                                                   # p5: smooth ramp upscales without blur -> fine
    _picture(s, _ramp(300, 169), 0, 0, 960, 540, "Glow")
    _text(s, 60, 30, 400, 40, "研究结论", 28)
    _content(prs)
    path = _save(prs, tmp_path / "lowres.pptx")

    h = _health(path)
    assert h["pen"] == {**ZERO, "lowres": 6.7}  # 40 x 1/6
    assert h["score"] == 93.3
    assert h["pages"] == {"2": ["lowres"]}


def _domain_deck(tmp_path: Path) -> Path:
    prs = _deck()
    _cover(prs)                                                       # p1
    s = _content(prs, "荣誉证书")                                       # p2: certificate wall
    for i in range(3):
        _picture(s, _noise(10 + i, 150, 210), 80 + i * 200, 250, 150, 210)
    s = _content(prs, "团队成员")                                       # p3: portrait grid
    for i in range(4):
        _picture(s, _noise(20 + i, 120, 160), 60 + i * 160, 300, 120, 160)
    s = _content(prs, "专利与应用")                                     # p4: activity photos under weak wording -> fine
    for i in range(3):
        _picture(s, _noise(30 + i, 200, 130), 60 + i * 260, 300, 200, 130)
    s = _content(prs, "全国布局")                                       # p5: a province map
    grp = s.shapes.add_group_shape()
    grp.name = "中国地图"
    for i in range(26):
        x0, y0 = 300 + (i % 6) * 60, 250 + (i // 6) * 50
        ff = grp.shapes.build_freeform(Pt(x0), Pt(y0), scale=1.0)
        ff.add_line_segments([(Pt(x0 + 50), Pt(y0)), (Pt(x0 + 40), Pt(y0 + 40)), (Pt(x0), Pt(y0 + 30))])
        ff.convert_to_shape()
    for _ in range(4):
        _content(prs)                                                 # p6-p9
    _closing(prs)                                                     # p10
    return _save(prs, tmp_path / "domain.pptx")


def test_domain_locked_walls_and_maps(tmp_path: Path) -> None:
    path = _domain_deck(tmp_path)
    contract = extract_slot_contract(path)

    flagship = compute_template_health(path, contract, mode="flagship_3d", explain=True)
    assert flagship["pen"] == {**ZERO, "domain": 5.0}  # 25 x 2/10: maps are a flagship scene
    assert flagship["score"] == 95.0
    assert flagship["pages"] == {"2": ["domain"], "3": ["domain"]}
    assert flagship["facts"]["details"]["domain"] == ["2:cert_wall", "3:person_grid"]

    scientific = compute_template_health(path, contract, mode="scientific")
    assert scientific["pen"] == {**ZERO, "domain": 7.5}  # 25 x 3/10: no scientific scene asks for a map
    assert scientific["score"] == 92.5
    assert scientific["pages"] == {"2": ["domain"], "3": ["domain"], "5": ["domain"]}


def test_divider_style_mix_counts_numbered_dividers_only(tmp_path: Path) -> None:
    prs = _deck()
    _cover(prs)                                    # p1
    _divider(prs, "01", "研究背景")                 # p2
    _content(prs)                                  # p3
    _divider(prs, "02", "研究方法")                 # p4
    _content(prs)                                  # p5
    _divider(prs, "03", "研究结论", at_left=True)   # p6: number moved and shrunk
    s = _blank(prs)                                # p7: slogan page, no chapter mark -> not a divider
    _text(s, 180, 200, 600, 100, "机遇与挑战同在", 54)
    _content(prs)                                  # p8
    _closing(prs)                                  # p9
    path = _save(prs, tmp_path / "dividers.pptx")

    h = _health(path)
    assert h["facts"]["dividers"] == [2, 4, 6]
    assert h["facts"]["unmarked_divider_like"] == [7]
    assert h["pen"] == {**ZERO, "divider": 8.0}  # 24 x (1 - 2/3)
    assert h["score"] == 92.0
    assert h["pages"] == {"6": ["divider"]}


def test_chapter_numbers_drawn_as_pictures(tmp_path: Path) -> None:
    prs = _deck()
    _cover(prs)                                                          # p1
    toc = _blank(prs)                                                    # p2: numbers are pictures
    _text(toc, 80, 40, 200, 60, "目录", 40)
    for i, title in enumerate(["研究背景", "研究方法", "研究结论"]):
        _picture(toc, _noise(40 + i, 60, 50), 300, 150 + i * 90, 60, 50, f"0{i + 1}.png")
        _text(toc, 400, 150 + i * 90, 300, 50, title, 24)
    for i, title in enumerate(["研究背景", "研究方法"]):                    # p3, p5
        s = _blank(prs)
        _picture(s, _noise(50 + i, 150, 120), 405, 120, 150, 120, f"0{i + 1}.png")
        _text(s, 280, 320, 400, 60, title, 44)
        _content(prs, title)                                             # p4, p6
    _closing(prs)                                                        # p7
    path = _save(prs, tmp_path / "num_pics.pptx")

    h = _health(path)
    assert h["facts"]["dividers"] == [3, 5]
    assert h["pen"] == {**ZERO, "numbers": 20.0}  # 20 x 3/3 chapter pages
    assert h["score"] == 80.0
    assert h["pages"] == {"2": ["numbers"], "3": ["numbers"], "5": ["numbers"]}


def _curve_divider(prs: Any, title: str, points: list[tuple[float, float]], *, number: str | None = None) -> None:
    s = _blank(prs)
    ff = s.shapes.build_freeform(Pt(points[0][0]), Pt(points[0][1]), scale=1.0)
    ff.add_line_segments([(Pt(x), Pt(y)) for x, y in points[1:]])
    shp = ff.convert_to_shape()
    shp.name = "任意多边形 5"
    if number is not None:
        _text(s, 60, 60, 120, 80, number, 60)
    _text(s, 280, 320, 400, 60, title, 44)


def test_chapter_numbers_drawn_as_unnamed_curves(tmp_path: Path) -> None:
    box = [(405, 120), (555, 120), (555, 240), (405, 240)]
    zigzag = [(405, 120), (555, 180), (405, 240), (480, 180)]

    prs = _deck()
    _cover(prs)
    _curve_divider(prs, "研究背景", box)       # p2
    _content(prs)
    _curve_divider(prs, "研究方法", zigzag)    # p4: same spot, different outline -> a number drawn as a curve
    _content(prs)
    _closing(prs)
    h = _health(_save(prs, tmp_path / "curves.pptx"))
    assert h["facts"]["dividers"] == [2, 4]
    assert h["pen"] == {**ZERO, "numbers": 20.0}
    assert h["score"] == 80.0
    assert h["pages"] == {"2": ["numbers"], "4": ["numbers"]}

    prs = _deck()  # the same ornament on text-numbered dividers is decoration
    _cover(prs)
    _curve_divider(prs, "研究背景", box, number="01")
    _content(prs)
    _curve_divider(prs, "研究方法", box, number="02")
    _content(prs)
    _closing(prs)
    h = _health(_save(prs, tmp_path / "ornament.pptx"))
    assert h["facts"]["dividers"] == [2, 4]
    assert h["score"] == 100.0
    assert h["pen"] == ZERO


def test_deck_of_help_pages_only_scores_zero(tmp_path: Path) -> None:
    prs = _deck()
    for title in ("使用说明", "字体说明"):
        s = _blank(prs)
        _text(s, 60, 30, 400, 40, title, 28)
    h = _health(_save(prs, tmp_path / "help.pptx"))
    assert h["score"] == 0.0
    assert h["facts"]["placeable"] == 0
    assert h["reasons"] == ["没有可用页面：全部是使用说明/帮助页"]


# ---- reference decks from the real cache (read only) ----------------------------------------------------------------

def _flagship_deck(root: Path, name: str) -> Path | None:
    manifest = root / "ms_cool" / "manifest_v12.json"
    if not manifest.is_file():
        return None
    for d in json.loads(manifest.read_text(encoding="utf-8")).get("decks") or []:
        if str(d.get("orig_rel") or "").endswith(name) and d.get("vault_path"):
            p = root / "ms_cool" / str(d["vault_path"])
            return p if p.is_file() else None
    return None


def _scientific_deck(root: Path, file_name: str) -> Path | None:
    base = root / "hf_scientific" / "templates"
    return next(iter(sorted(base.rglob(file_name))), None) if base.is_dir() else None


def test_reference_deck_25_blue_is_unhealthy(_real_cache_root: Path | None) -> None:
    path = _flagship_deck(_real_cache_root, "25-蓝色模板.pptx") if _real_cache_root else None
    if path is None:
        pytest.skip("25-蓝色模板 is not in the local template cache")
    h = compute_template_health(path, mode="flagship_3d")
    assert h["score"] < 60, h
    assert "frames" in h["pages"].get("4", []), h  # picture masks left without photos


def test_reference_deck_academic_15_is_healthy(_real_cache_root: Path | None) -> None:
    path = _scientific_deck(_real_cache_root, "学术答辩静 (15).pptx") if _real_cache_root else None
    if path is None:
        pytest.skip("学术答辩静 (15) is not in the local template cache")
    h = compute_template_health(path, mode="scientific")
    assert h["score"] >= 85, h
