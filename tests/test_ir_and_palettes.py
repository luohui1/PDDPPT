"""Tests for forgiving OpenPPT-IR coercion and OKLCH palette math."""
from __future__ import annotations

from openppt.ir import OpenPPTBrief
from openppt.palettes import derive_custom_palette, get_palette, hex_to_oklch, oklch_to_hex, wcag_contrast


def test_ir_forgiving_coercion_and_middle_dot_scrub() -> None:
    raw = {
        "topic": "测试专题 · 能源智控",
        "style": "3d",
        "nav_labels": ["痛点", "架构", "实证"],
        "pages": [
            {"type": "hero", "title": "封面标题 · 第一版"},
            {
                "role": "cards",
                "title": "关键模块",
                "items": [
                    {"name": "子模块A", "desc": "效率提升 **3.5倍**", "bullets": "- 点1\n- 点2"},
                    "纯文本条目B",
                ],
            },
            {
                "layout": "table",
                "title": "对比表",
                "table_spec": {
                    "rows": [
                        {"指标": "功耗", "基线": "100W", "本方案": "42W"},
                        {"指标": "延迟", "基线": "18ms", "本方案": "4ms"},
                    ]
                },
            },
        ],
    }
    brief = OpenPPTBrief.model_validate(raw)
    assert brief.mode == "flagship_3d"
    assert brief.palette == "neon_blue"
    assert brief.chapters == ["痛点", "架构", "实证"]
    assert "\u00b7" not in brief.topic and "·" not in brief.topic
    assert brief.slides[0].archetype == "cover"
    assert brief.slides[1].archetype == "bento_cards"
    assert brief.slides[1].units[0].bullets == ["点1", "点2"]
    assert brief.slides[1].units[1].body == "纯文本条目B"
    assert brief.slides[2].archetype == "comparison_table"
    assert brief.slides[2].table is not None
    assert brief.slides[2].table.headers == ["指标", "基线", "本方案"]
    assert len(brief.slides[2].table.rows) == 2


def test_oklch_roundtrip_and_custom_palette_wcag() -> None:
    for hx in ("0F3D7A", "00D4FF", "14532D", "F59E0B", "881337"):
        l, c, h = hex_to_oklch(hx)
        rt = oklch_to_hex(l, c, h)
        # Round-trip within 2 RGB channels tolerance
        for i in (0, 2, 4):
            assert abs(int(hx[i : i + 2], 16) - int(rt[i : i + 2], 16)) <= 2

    sci_pal = derive_custom_palette("1B6B4A", mode="scientific")
    assert not sci_pal.is_dark_stage
    assert wcag_contrast(sci_pal.text_main, sci_pal.stage_bg) >= 10.0

    d3_pal = derive_custom_palette("0B4F8A", mode="flagship_3d")
    assert d3_pal.is_dark_stage
    assert wcag_contrast(d3_pal.text_main, d3_pal.card_bg) >= 7.0
    assert get_palette("nsfc_navy").name == "nsfc_navy"
