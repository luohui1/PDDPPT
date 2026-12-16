"""Tests for OpenPPT Interactive Studio Workbench HTTP endpoints, UI contract, and upload flows."""
from __future__ import annotations

import base64
from contextlib import contextmanager
import io
import json
from pathlib import Path
import re
import subprocess
import threading
from typing import Iterator
import urllib.error
import urllib.request

from PIL import Image
import pytest

from openppt import studio as studio_mod
from openppt.engines.composer import build_deck
from openppt.ooxml.package import Package
from openppt.palettes import PALETTES
from openppt.rewriter import extract_slot_contract
from openppt.studio import create_studio_server


@contextmanager
def _running_studio() -> Iterator[str]:
    srv = create_studio_server("127.0.0.1", 0)
    port = srv.server_address[1]
    thread = threading.Thread(target=srv.serve_forever, daemon=True)
    thread.start()
    try:
        yield f"http://127.0.0.1:{port}"
    finally:
        srv.shutdown()
        srv.server_close()


def _http_call(
    url: str,
    *,
    method: str = "GET",
    data: bytes | None = None,
    headers: dict[str, str] | None = None,
    timeout: float = 15.0,
) -> tuple[int, dict[str, str], bytes]:
    req = urllib.request.Request(url, data=data, headers=headers or {}, method=method)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return int(resp.status), {k.lower(): v for k, v in resp.headers.items()}, resp.read()
    except urllib.error.HTTPError as err:
        return int(err.code), {k.lower(): v for k, v in err.headers.items()}, err.read()


def _make_sample_pptx_bytes(tmp_path: Path, title: str = "上传母版测试") -> bytes:
    brief = {
        "topic": title,
        "mode": "scientific",
        "palette": "nsfc_navy",
        "slides": [
            {"archetype": "cover", "title": title, "subtitle": "Studio Upload Inspection"},
            {
                "archetype": "bento_cards",
                "title": "核心能力概览",
                "units": [
                    {"badge": "01", "title": "矢量排版", "body": "原生可编辑形状与主题色绑定"},
                    {"badge": "02", "title": "安全校验", "body": "自动清除宏与隐私元数据"},
                ],
            },
        ],
    }
    out_p = tmp_path / "sample_tpl.pptx"
    pptx_bytes, _ = build_deck(brief, out_path=out_p, use_templates=False)
    return pptx_bytes


def test_studio_live_reload_status_and_cache_policy() -> None:
    with _running_studio() as base:
        status, headers, raw = _http_call(f"{base}/api/dev/status")
        assert status == 200
        assert "no-store" in headers["cache-control"]
        dev = json.loads(raw)
        assert dev["hot_reload"] is True and dev["compile_state"] == "ok"
        assert dev["ui_signature"] and isinstance(dev["reload_generation"], int)
        assert isinstance(dev["recent_files"], list)
        status, headers, raw = _http_call(f"{base}/")
        assert status == 200 and "no-store" in headers["cache-control"]
        assert raw.decode("utf-8") == studio_mod.render_studio_html()


def _studio_script() -> str:
    scripts = re.findall(r"<script>(.*?)</script>", studio_mod.render_studio_html(), re.DOTALL)
    assert scripts
    return "\n".join(scripts)


def test_studio_javascript_syntax() -> None:
    check = subprocess.run(["node", "--check"], input=_studio_script(), encoding="utf-8", capture_output=True)
    assert check.returncode == 0, check.stderr


def test_studio_html_workbench_and_zero_middle_dots() -> None:
    with _running_studio() as base:
        status, headers, raw = _http_call(f"{base}/")
        assert status == 200
        assert "text/html" in headers.get("content-type", "")
        html = raw.decode("utf-8")

        status_idx, _, raw_idx = _http_call(f"{base}/index.html")
        assert status_idx == 200
        assert raw_idx == raw

        for required_token in (
            "Full-Control",
            "自动",
            "recipe",
            "/api/catalog/slides",
            "/api/component/preview",
            "/api/vault/upload",
            "上传自有 .pptx 模板",
            "keep_branding",
            "整套 1:1 原位载入编辑",
            'id="slideSlotEditor"',
            "应用组件与槽位并导出 PPTX",
            "仅入库供跨套混搭",
            "应用上传模板主题色",
            "ui_dashboard",
            "arch_blueprint",
            "workflow_loop",
            "metric_spotlight",
            "cylinder_3d",
            "trend_arrow",
            "pedestal",
            "harmonize_shell",
        ):
            assert required_token in html

        for forbidden_dot in (chr(0xB7), chr(0x30FB), chr(0xFF65), "&" + "middot;"):
            assert forbidden_dot not in html

    studio_src = Path(studio_mod.__file__).resolve().read_text(encoding="utf-8")
    test_src = Path(__file__).resolve().read_text(encoding="utf-8")
    for src_text in (studio_src, test_src):
        for forbidden_dot in (chr(0xB7), chr(0x30FB), chr(0xFF65), "&" + "middot;"):
            assert forbidden_dot not in src_text


def test_studio_info_components_fonts_and_png_preview() -> None:
    with _running_studio() as base:
        st, _, raw = _http_call(f"{base}/api/info")
        assert st == 200
        info = json.loads(raw.decode("utf-8"))
        assert info["version"] == "0.1.0"
        assert len(info["palettes"]) == len(PALETTES) == 20
        assert info["motifs_count"] > 0
        assert "scientific" in info["priors"]
        assert info["fonts_count"] >= 24
        assert info["components_count"] >= 13
        assert info["control_ready"] is True

        st_f, _, raw_f = _http_call(f"{base}/api/catalog/fonts")
        assert st_f == 200
        fonts_payload = json.loads(raw_f.decode("utf-8"))
        fonts = fonts_payload if isinstance(fonts_payload, list) else fonts_payload["fonts"]
        assert len(fonts) >= 24

        st_p, _, raw_p = _http_call(f"{base}/api/catalog/palettes")
        assert st_p == 200
        pal_payload = json.loads(raw_p.decode("utf-8"))
        pals = pal_payload if isinstance(pal_payload, list) else pal_payload["palettes"]
        assert len(pals) == len(PALETTES)

        st_c, _, raw_c = _http_call(f"{base}/api/components?category=visual_card")
        assert st_c == 200
        comp_data = json.loads(raw_c.decode("utf-8"))
        comp_ids = {c["component_id"] for c in comp_data["components"]}
        assert comp_ids == {"ui_dashboard", "arch_blueprint", "workflow_loop", "metric_spotlight"}

        preview_req = json.dumps({
            "component_id": "ui_dashboard",
            "props": comp_data["components"][0]["example"],
            "style": "neon_blue",
            "mode": "flagship_3d",
            "width": 800,
            "height": 500,
        }).encode("utf-8")
        st_img, img_hdrs, img_bytes = _http_call(
            f"{base}/api/component/preview",
            method="POST",
            data=preview_req,
            headers={"Content-Type": "application/json"},
        )
        assert st_img == 200
        assert img_hdrs.get("content-type") == "image/png"
        assert img_bytes[:8] == b"\x89PNG\r\n\x1a\n"
        assert len(img_bytes) > 5000
        im = Image.open(io.BytesIO(img_bytes))
        assert im.size == (800, 500)


def test_studio_error_handling_400_404() -> None:
    with _running_studio() as base:
        st_get_404, _, _ = _http_call(f"{base}/api/unknown-endpoint")
        assert st_get_404 == 404

        st_post_404, _, _ = _http_call(
            f"{base}/api/unknown-post",
            method="POST",
            data=b"{}",
            headers={"Content-Type": "application/json"},
        )
        assert st_post_404 == 404

        st_bad_json, _, _ = _http_call(
            f"{base}/api/build",
            method="POST",
            data=b"{not valid json",
            headers={"Content-Type": "application/json"},
        )
        assert st_bad_json == 400

        st_non_obj, _, _ = _http_call(
            f"{base}/api/recipe/draft",
            method="POST",
            data=b"[1, 2, 3]",
            headers={"Content-Type": "application/json"},
        )
        assert st_non_obj == 400

        st_bad_comp, _, _ = _http_call(
            f"{base}/api/component/preview",
            method="POST",
            data=json.dumps({"component_id": "missing_comp", "props": {}}).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        assert st_bad_comp == 400

        st_no_ref, _, _ = _http_call(f"{base}/api/catalog/slide-svg")
        assert st_no_ref == 400

        st_no_deck, _, _ = _http_call(f"{base}/api/vault/inspect")
        assert st_no_deck == 400

        st_bad_bool, _, _ = _http_call(f"{base}/api/catalog/slides?has_chart=maybe")
        if st_bad_bool != 503:
            assert st_bad_bool == 400

        # Invalid/corrupt bytes uploaded to /api/vault/upload must return 400 JSON
        st_bad_b64, _, raw_bad_b64 = _http_call(
            f"{base}/api/vault/upload",
            method="POST",
            data=json.dumps({
                "filename": "corrupt.pptx",
                "data_b64": base64.b64encode(b"NOT_A_VALID_PPTX_ARCHIVE").decode("ascii"),
            }).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        assert st_bad_b64 == 400
        assert "error" in json.loads(raw_bad_b64.decode("utf-8"))

        st_bad_bin, _, raw_bad_bin = _http_call(
            f"{base}/api/vault/upload",
            method="POST",
            data=b"CORRUPT_BINARY_PAYLOAD",
            headers={"Content-Type": "application/octet-stream", "X-Filename": "bad.pptx"},
        )
        assert st_bad_bin == 400
        assert "error" in json.loads(raw_bad_bin.decode("utf-8"))


def test_uploaded_slot_edits_reach_rewrite_export(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("OPENPPT_CACHE_DIR", str(tmp_path / "cache"))
    monkeypatch.setenv("OPENPPT_OFFLINE", "1")
    source = _make_sample_pptx_bytes(tmp_path, title="上传母版测试")
    rewrite = studio_mod.rewrite_deck_in_place
    received = []

    def record_rewrite(deck, spec, output):
        contract = json.loads(Path(spec["contract"]).read_text(encoding="utf-8"))
        received.append((contract["keep_branding"], spec["keep_branding"]))
        return rewrite(deck, spec, output)

    monkeypatch.setattr(studio_mod, "rewrite_deck_in_place", record_rewrite)
    with _running_studio() as base:
        status, _, raw = _http_call(
            f"{base}/api/vault/upload", method="POST", data=source,
            headers={"Content-Type": "application/octet-stream", "X-Filename": "school.pptx"},
        )
        assert status == 200, raw
        upload = json.loads(raw)
        recipe, contract = upload["recipe_1to1"], upload["contract"]
        assert recipe["keep_branding"] is contract["keep_branding"] is True
        title = next(s for s in contract["slides"][0]["slots"] if s["text"] == "上传母版测试")
        recipe["slides"][0]["slot_overrides"] = {title["slot_id"]: "校企合作计划"}
        # Exercise the workbench's actual payload builder without starting the browser UI.
        script = _studio_script().rsplit("initStudio();", 1)[0]
        script += "\nconst [recipe, contract] = " + json.dumps([recipe, contract]) + ";"
        script += "\nconsole.log(JSON.stringify(buildRewriteSpec(recipe, contract)));"
        result = subprocess.run(["node"], input=script, encoding="utf-8", capture_output=True, check=True)
        spec = json.loads(result.stdout)
        assert spec["keep_branding"] is True
        assert spec["slides"]["1"]["slots"] == {title["slot_id"]: "校企合作计划"}
        assert spec["slides"]["2"]["slots"] == {}
        status, _, data = _http_call(
            f"{base}/api/recipe/rewrite-export", method="POST",
            data=json.dumps({"recipe": recipe, "rewrite_spec": spec}).encode(),
            headers={"Content-Type": "application/json"},
        )
        assert status == 200, data[:500]
        assert received == [(True, True)]
        assert Package(data).validate() == []
        edited = tmp_path / "edited.pptx"
        edited.write_bytes(data)
        pages = extract_slot_contract(edited)["slides"]
        assert next(s["text"] for s in pages[0]["slots"] if s["slot_id"] == title["slot_id"]) == "校企合作计划"
        assert [s["text"] for s in pages[1]["slots"]] == [s["text"] for s in contract["slides"][1]["slots"]]


def test_studio_upload_catalog_and_recipe_roundtrip(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    cache_dir = tmp_path / "openppt_cache"
    cache_dir.mkdir(parents=True, exist_ok=True)
    monkeypatch.setenv("OPENPPT_CACHE_DIR", str(cache_dir))
    monkeypatch.setenv("OPENPPT_OFFLINE", "1")

    sample_pptx_bytes = _make_sample_pptx_bytes(tmp_path, title="测试企业自有母版")

    with _running_studio() as base:
        # 1) JSON base64 upload via /api/vault/upload
        b64_payload = json.dumps({
            "filename": "brand_deck.pptx",
            "data_b64": base64.b64encode(sample_pptx_bytes).decode("ascii"),
            "name": "企业定制蓝金母版",
            "mode": "scientific",
            "keep_branding": True,
        }).encode("utf-8")
        st_up, _, raw_up = _http_call(
            f"{base}/api/vault/upload",
            method="POST",
            data=b64_payload,
            headers={"Content-Type": "application/json"},
        )
        assert st_up == 200
        up_data = json.loads(raw_up.decode("utf-8"))
        assert up_data["deck"]["deck_id"].startswith("custom:")
        assert up_data["theme_colors"].get("primary")
        assert up_data["recipe_1to1"].get("slides")
        assert up_data["contract"]["slide_count"] == 2
        deck_id = up_data["deck"]["deck_id"]

        # 2) Raw binary application/octet-stream upload via /api/vault/upload
        st_bin, _, raw_bin = _http_call(
            f"{base}/api/vault/upload",
            method="POST",
            data=sample_pptx_bytes,
            headers={
                "Content-Type": "application/octet-stream",
                "X-Filename": "raw_upload.pptx",
                "X-Template-Name": "raw_binary_tpl",
                "X-Mode": "scientific",
                "X-Keep-Branding": "false",
            },
        )
        assert st_bin == 200
        bin_data = json.loads(raw_bin.decode("utf-8"))
        assert bin_data["deck"]["deck_id"].startswith("custom:")
        assert bin_data["deck"]["keep_branding"] is False

        # 3) Inspect uploaded deck via GET /api/vault/inspect
        st_insp, _, raw_insp = _http_call(f"{base}/api/vault/inspect?deck_id={urllib.request.quote(deck_id)}")
        assert st_insp == 200
        insp_data = json.loads(raw_insp.decode("utf-8"))
        assert insp_data["deck"]["deck_id"] == deck_id
        assert insp_data["recipe_1to1"]["slides"]

        # 4) Catalog decks, slides (including mode=custom filter), and SVG wireframe rendering
        st_decks, _, raw_decks = _http_call(f"{base}/api/catalog/decks?mode=custom&limit=20")
        assert st_decks == 200
        decks_obj = json.loads(raw_decks.decode("utf-8"))
        deck_ids = {d["deck_id"] for d in decks_obj["decks"]}
        assert deck_id in deck_ids

        st_slides, _, raw_slides = _http_call(f"{base}/api/catalog/slides?mode=custom&limit=20")
        assert st_slides == 200
        slides_obj = json.loads(raw_slides.decode("utf-8"))
        assert len(slides_obj["slides"]) >= 2
        first_ref = slides_obj["slides"][0]["slide_ref"]

        st_svg, svg_hdrs, raw_svg = _http_call(
            f"{base}/api/catalog/slide-svg?ref={urllib.request.quote(first_ref)}"
        )
        assert st_svg == 200
        assert "image/svg+xml" in svg_hdrs.get("content-type", "")
        svg_text = raw_svg.decode("utf-8")
        assert svg_text.startswith("<svg")

        # 5) Local path BYOT registration via /api/vault/register
        local_tpl = tmp_path / "local_byot.pptx"
        local_tpl.write_bytes(sample_pptx_bytes)
        st_reg, _, raw_reg = _http_call(
            f"{base}/api/vault/register",
            method="POST",
            data=json.dumps({"pptx_path": str(local_tpl), "name": "local_byot_tpl", "mode": "scientific"}).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        assert st_reg == 200
        reg_obj = json.loads(raw_reg.decode("utf-8"))
        assert reg_obj["deck_id"].startswith("custom:")

        # 6) Compose 1:1 uploaded recipe with custom_palette + font_profile override
        recipe_1to1 = dict(up_data["recipe_1to1"])
        recipe_1to1["custom_palette"] = {"primary": "#1D4ED8", "accent": "#0EA5E9", "mode": "scientific"}
        recipe_1to1["font_profile"] = {"display_ea": "OPPOSans H", "body_ea": "OPPOSans R", "body_latin": "Roboto"}
        st_1to1_bin, _, raw_1to1_bin = _http_call(
            f"{base}/api/recipe/compose",
            method="POST",
            data=json.dumps({"recipe": recipe_1to1, "download": True}).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        assert st_1to1_bin == 200
        assert raw_1to1_bin[:2] == b"PK"

        # 7) Recipe draft, compose (JSON + binary download), and rewrite-export
        st_draft, _, raw_draft = _http_call(
            f"{base}/api/recipe/draft",
            method="POST",
            data=json.dumps({
                "topic": "全可控工作台集成测试",
                "mode": "scientific",
                "style": "nsfc_navy",
                "chapters": ["背景", "方案"],
                "anchor_ref": first_ref,
            }).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        assert st_draft == 200
        draft_data = json.loads(raw_draft.decode("utf-8"))
        recipe = draft_data["recipe"]

        st_comp_json, _, raw_comp_json = _http_call(
            f"{base}/api/recipe/compose",
            method="POST",
            data=json.dumps({"recipe": recipe, "download": False}).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        assert st_comp_json == 200
        comp_json = json.loads(raw_comp_json.decode("utf-8"))
        assert set(comp_json.keys()) >= {"summary", "contract", "recipe"}
        assert comp_json["contract"]["slide_count"] >= 1

        st_comp_bin, _, raw_comp_bin = _http_call(
            f"{base}/api/recipe/compose",
            method="POST",
            data=json.dumps({"recipe": recipe, "download": True}).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        assert st_comp_bin == 200
        assert raw_comp_bin[:2] == b"PK"

        first_slot = comp_json["contract"]["slides"][0]["slots"][0]
        rewrite_spec = {
            "mode": "scientific",
            "style": "nsfc_navy",
            "slides": {
                "1": {
                    "slots": {
                        first_slot["slot_id"]: "工作台重写标题",
                    }
                }
            },
        }
        st_rw, _, raw_rw = _http_call(
            f"{base}/api/recipe/rewrite-export",
            method="POST",
            data=json.dumps({"recipe": recipe, "rewrite_spec": rewrite_spec}).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        assert st_rw == 200
        assert raw_rw[:2] == b"PK"
