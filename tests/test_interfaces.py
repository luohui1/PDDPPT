"""Tests for CLI, MCP server, Studio HTTP workbench, and credential hygiene."""
from __future__ import annotations

import json
from pathlib import Path
import threading
import urllib.request

from openppt.cli import main as cli_main
from openppt.mcp_server import handle_rpc_request
from openppt.studio import create_studio_server
from openppt.vault.credentials import get_secret


def test_cli_schema_build_and_audit(tmp_path: Path, capsys) -> None:
    assert cli_main(["schema"]) == 0
    captured = json.loads(capsys.readouterr().out)
    assert "scientific_palettes" in captured
    assert "roadmap_diagram" in captured["archetypes"]

    brief_path = tmp_path / "brief.json"
    out_pptx = tmp_path / "out.pptx"
    brief_path.write_text(json.dumps({
        "topic": "CLI测试课题",
        "mode": "scientific",
        "palette": "nsfc_navy",
        "slides": [
            {"archetype": "cover", "title": "CLI测试标题"},
            {"archetype": "bento_cards", "title": "核心结论", "units": [{"title": "指标A", "body": "提升 **40%**"}]},
        ],
    }, ensure_ascii=False), encoding="utf-8")

    assert cli_main(["build", str(brief_path), "-o", str(out_pptx)]) == 0
    build_out = json.loads(capsys.readouterr().out)
    assert build_out["hard_issues"] == 0
    assert out_pptx.is_file()

    assert cli_main(["audit", str(out_pptx)]) == 0
    audit_out = json.loads(capsys.readouterr().out)
    assert audit_out["hard_issues"] == 0


def test_mcp_rpc_roundtrip(tmp_path: Path) -> None:
    init_resp = handle_rpc_request({"jsonrpc": "2.0", "id": 1, "method": "initialize"})
    assert init_resp and init_resp["result"]["serverInfo"]["name"] == "openppt"

    list_resp = handle_rpc_request({"jsonrpc": "2.0", "id": 2, "method": "tools/list"})
    tool_names = [t["name"] for t in list_resp["result"]["tools"]]
    assert set(tool_names) == {
        "openppt_schema",
        "openppt_build",
        "openppt_audit",
        "openppt_assemble",
        "openppt_rewrite",
        "openppt_recolor",
    }

    out_pptx = tmp_path / "mcp.pptx"
    build_resp = handle_rpc_request({
        "jsonrpc": "2.0",
        "id": 3,
        "method": "tools/call",
        "params": {
            "name": "openppt_build",
            "arguments": {
                "output_path": str(out_pptx),
                "brief": {
                    "topic": "MCP构建测试",
                    "mode": "flagship_3d",
                    "slides": [{"archetype": "cover", "title": "MCP 3D 封面"}],
                },
            },
        },
    })
    payload = json.loads(build_resp["result"]["content"][0]["text"])
    assert payload["audit"]["hard_issues"] == 0
    assert out_pptx.is_file()


def test_studio_http_endpoints() -> None:
    srv = create_studio_server("127.0.0.1", 0)
    port = srv.server_address[1]
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/info", timeout=5) as r:
            info = json.loads(r.read().decode("utf-8"))
            assert len(info["palettes"]) == 12

        req = urllib.request.Request(
            f"http://127.0.0.1:{port}/api/export",
            data=json.dumps({
                "brief": {
                    "topic": "Studio Export Test",
                    "slides": [{"archetype": "cover", "title": "Studio Test"}],
                }
            }).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=10) as r:
            blob = r.read()
            assert blob[:2] == b"PK"
    finally:
        srv.shutdown()
        srv.server_close()


def test_source_contains_no_tokens() -> None:
    openppt_root = Path(__file__).resolve().parents[1]
    for py_file in openppt_root.rglob("*.py"):
        if py_file.resolve() == Path(__file__).resolve():
            continue
        txt = py_file.read_text(encoding="utf-8", errors="ignore")
        assert ("hf_" + "ZKL") not in txt
        assert ("ms-" + "023c") not in txt
    assert get_secret("NONEXISTENT_OPENPPT_TEST_KEY") is None
