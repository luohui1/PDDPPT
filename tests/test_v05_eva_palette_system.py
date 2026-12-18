"""Unit tests for the Eva Design System (colors.eva.design) PPTX 100..900 harmonic color tuner."""
from __future__ import annotations

from lxml import etree as ET

from openppt.ooxml.package import NS
from openppt.palettes import (
    EVA_SHADE_STEPS,
    apply_eva_system_to_theme_xml,
    generate_eva_pptx_system,
    generate_eva_scale,
    get_palette,
    hex_to_oklch,
    oklab_distance,
    wcag_contrast,
)


def test_eva_100_900_scale_preserves_500_and_strictly_monotonic_lightness() -> None:
    for seed in ("3366FF", "0F3D7A", "00D4FF", "881337", "14532D", "7C3AED"):
        ramp = generate_eva_scale(seed)
        assert tuple(ramp.keys()) == EVA_SHADE_STEPS
        assert ramp[500] == seed
        lightnesses = [hex_to_oklch(ramp[step])[0] for step in EVA_SHADE_STEPS]
        for i in range(len(lightnesses) - 1):
            assert lightnesses[i] > lightnesses[i + 1], f"Non-monotonic L at {EVA_SHADE_STEPS[i]}->{EVA_SHADE_STEPS[i+1]} for {seed}: {lightnesses}"
        # Extreme 100 must be a clean soft tint (not neon high-chroma)
        assert hex_to_oklch(ramp[100])[1] < hex_to_oklch(ramp[400])[1] + 0.02


def test_eva_pptx_system_60_30_10_contrast_and_chart_separation() -> None:
    # Light academic PPTX system
    sys_light = generate_eva_pptx_system("#3366FF", mode="scientific", polarity="light")
    assert sys_light.is_dark_stage is False
    assert wcag_contrast(sys_light.palette.text_main, sys_light.palette.stage_bg) >= 10.0
    assert wcag_contrast(sys_light.palette.primary, "FFFFFF") >= 4.5
    series_l = sys_light.palette.chart_series
    assert len(series_l) == 6
    for i in range(len(series_l)):
        assert wcag_contrast(series_l[i], sys_light.palette.card_bg) >= 2.4
        for j in range(i + 1, len(series_l)):
            assert oklab_distance(series_l[i], series_l[j]) >= 0.12

    # Dark 3D flagship PPTX system
    sys_dark = generate_eva_pptx_system("#3366FF", mode="flagship_3d", polarity="dark")
    assert sys_dark.is_dark_stage is True
    assert wcag_contrast(sys_dark.palette.text_main, sys_dark.palette.stage_bg) >= 11.0
    assert wcag_contrast(sys_dark.palette.text_main, sys_dark.palette.card_bg) >= 8.0
    series_d = sys_dark.palette.chart_series
    assert len(series_d) == 6
    for i in range(len(series_d)):
        assert wcag_contrast(series_d[i], sys_dark.palette.card_bg) >= 2.4
        for j in range(i + 1, len(series_d)):
            assert oklab_distance(series_d[i], series_d[j]) >= 0.12


def test_get_palette_eva_prefix_and_ooxml_theme_injection() -> None:
    pal_dark = get_palette("eva_dark:#7C3AED", mode="scientific")
    assert pal_dark.is_dark_stage is True
    pal_light = get_palette("eva_light:#059669", mode="flagship_3d")
    assert pal_light.is_dark_stage is False

    a_ns = NS["a"]
    theme_xml = ET.fromstring(
        f'<a:theme xmlns:a="{a_ns}" name="Office Theme">'
        "<a:themeElements>"
        '<a:clrScheme name="Custom">'
        '<a:dk1><a:srgbClr val="000000"/></a:dk1>'
        '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="111111"/></a:dk2>'
        '<a:lt2><a:srgbClr val="EEEEEE"/></a:lt2>'
        '<a:accent1><a:srgbClr val="0000FF"/></a:accent1>'
        '<a:accent2><a:srgbClr val="00FF00"/></a:accent2>'
        '<a:accent3><a:srgbClr val="FF0000"/></a:accent3>'
        '<a:accent4><a:srgbClr val="FFFF00"/></a:accent4>'
        '<a:accent5><a:srgbClr val="FF00FF"/></a:accent5>'
        '<a:accent6><a:srgbClr val="00FFFF"/></a:accent6>'
        '<a:hlink><a:srgbClr val="0000EE"/></a:hlink>'
        '<a:folHlink><a:srgbClr val="551A8B"/></a:folHlink>'
        "</a:clrScheme>"
        "</a:themeElements>"
        "</a:theme>"
    )
    eva_sys = generate_eva_pptx_system("#0F3D7A", mode="scientific", polarity="light")
    updated = apply_eva_system_to_theme_xml(theme_xml, eva_sys)
    assert updated == 12
    acc1 = theme_xml.find(".//a:clrScheme/a:accent1/a:srgbClr", NS)
    assert acc1 is not None and acc1.get("val") == eva_sys.ooxml_clr_scheme["accent1"]


def test_cli_palette_subcommand_json_and_theme_sync(tmp_path, capsys) -> None:
    import json
    import zipfile
    from openppt.cli import main as cli_main

    rc = cli_main(["palette", "--brand", "#3366FF", "--mode", "flagship_3d"])
    assert rc == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["brand_hex"] == "#3366FF"
    assert payload["polarity"] == "dark"
    assert payload["scales"]["primary"]["500"] == "#3366FF"
    assert len(payload["chart_series"]) == 6
    assert "canvas_60_bg" in payload["pptx_60_30_10_roles"]

    # Create a tiny synthetic PPTX zip with ppt/theme/theme1.xml and test --from-pptx + --apply-theme
    src_pptx = tmp_path / "seed.pptx"
    out_pptx = tmp_path / "themed.pptx"
    a_ns = NS["a"]
    p_ns = NS["p"]
    with zipfile.ZipFile(src_pptx, "w") as zf:
        zf.writestr(
            "ppt/theme/theme1.xml",
            (
                f'<a:theme xmlns:a="{a_ns}" name="T">'
                "<a:themeElements>"
                '<a:clrScheme name="C">'
                '<a:dk1><a:srgbClr val="000000"/></a:dk1>'
                '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
                '<a:dk2><a:srgbClr val="112233"/></a:dk2>'
                '<a:lt2><a:srgbClr val="F1F5F9"/></a:lt2>'
                '<a:accent1><a:srgbClr val="7C3AED"/></a:accent1>'
                '<a:accent2><a:srgbClr val="00FF00"/></a:accent2>'
                '<a:accent3><a:srgbClr val="FF0000"/></a:accent3>'
                '<a:accent4><a:srgbClr val="FFFF00"/></a:accent4>'
                '<a:accent5><a:srgbClr val="FF00FF"/></a:accent5>'
                '<a:accent6><a:srgbClr val="00FFFF"/></a:accent6>'
                '<a:hlink><a:srgbClr val="0000EE"/></a:hlink>'
                '<a:folHlink><a:srgbClr val="551A8B"/></a:folHlink>'
                "</a:clrScheme>"
                "</a:themeElements>"
                "</a:theme>"
            ),
        )
        zf.writestr(
            "ppt/slides/slide1.xml",
            f'<p:sld xmlns:p="{p_ns}" xmlns:a="{a_ns}"><p:cSld><p:spTree/></p:cSld></p:sld>',
        )

    rc2 = cli_main(
        [
            "palette",
            "--from-pptx",
            str(src_pptx),
            "--mode",
            "scientific",
            "--apply-theme",
            str(src_pptx),
            "-o",
            str(out_pptx),
        ]
    )
    assert rc2 == 0
    payload2 = json.loads(capsys.readouterr().out)
    assert payload2["brand_hex"] == "#7C3AED"
    assert payload2["applied_theme"]["clr_scheme_slots_updated"] == 12
    assert out_pptx.is_file()
