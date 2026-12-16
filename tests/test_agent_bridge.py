"""Tests for Zero-API-Key Agent-coupled Studio session bridge."""
from __future__ import annotations

import io
from pathlib import Path
import zipfile

from openppt.control.agent_bridge import (
    complete_agent_request,
    detect_local_cli_agents,
    enqueue_agent_request,
    load_studio_session,
    pull_agent_inbox,
    push_agent_state,
    report_studio_progress,
    sync_browser_session,
)


def test_independent_studio_participants(tmp_path: Path) -> None:
    def report(actor: str, message: str) -> None:
        report_studio_progress("draft", cache_dir=tmp_path, actor=actor, message=message, page=1)

    report("Codex", "Layout")
    report("豆包", "Artwork")
    report("Codex", "Charts")
    state = load_studio_session("draft", cache_dir=tmp_path, since_revision=0)
    assert state["unchanged"]
    assert {item["actor"]: item["message"] for item in state["active_agents"]} == {"Codex": "Charts", "豆包": "Artwork"}
    report("CODEX", "")
    state = load_studio_session("draft", cache_dir=tmp_path)
    assert state["active_agents"] == [state["progress"]]
    assert state["progress"]["actor"] == "豆包"
    assert not load_studio_session("other", cache_dir=tmp_path)["active_agents"]


def _mini_pptx_bytes() -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("ppt/presentation.xml", "<p:presentation xmlns:p='http://schemas.openxmlformats.org/presentationml/2006/main'/>")
    return buf.getvalue()


def test_agent_bridge_session_sync_lock_queue_and_complete(tmp_path: Path) -> None:
    cache_dir = tmp_path / "cache"
    rec = {
        "topic": "Dify 开源智能体平台",
        "mode": "flagship_3d",
        "style": "cobalt_light",
        "slides": [{"out_slide": 1, "target_scene": "cover", "slide_ref": "cool:demo#p01"}],
    }
    snap1 = sync_browser_session(
        session_id="test_sess",
        recipe=rec,
        slot_overrides={"1": {"s01_t00": "用户手写锁定标题", "s01_t01": "副标题初稿"}},
        locked_slots={"1": ["s01_t00"]},
        pptx_bytes=_mini_pptx_bytes(),
        cache_dir=cache_dir,
    )
    rev1 = snap1["revision"]
    assert rev1 == 1
    assert snap1["has_pptx"] is True
    assert snap1["agent_connection"]["requires_api_key"] is False

    unchanged = load_studio_session("test_sess", cache_dir=cache_dir, since_revision=rev1)
    assert unchanged["unchanged"] is True

    queued = enqueue_agent_request(
        "test_sess",
        instruction="重写第1页副标题并增加对比表",
        selected_slide_idx=0,
        execution_mode="mcp_copilot",
        cache_dir=cache_dir,
    )
    req_id = queued["request"]["request_id"]
    assert len(queued["pending_requests"]) == 1

    inbox = pull_agent_inbox("test_sess", cache_dir=cache_dir)
    assert inbox["locked_slots"] == {"1": ["s01_t00"]}
    assert inbox["pending_requests"][0]["request_id"] == req_id

    pptx_v2 = tmp_path / "v2.pptx"
    pptx_v2.write_bytes(_mini_pptx_bytes())

    completed = complete_agent_request(
        "test_sess",
        req_id,
        reply="Agent 已生成副标题，尊重锁定标题",
        pptx_path=pptx_v2,
        slot_overrides={"1": {"s01_t00": "Agent试图覆盖标题", "s01_t01": "企业级 AI 工作流引擎"}},
        actor="antigravity-agent",
        cache_dir=cache_dir,
    )
    assert completed["pending_requests"] == []
    assert completed["completed_requests"][0]["status"] == "completed"
    # Locked slot preserved while unlocked slot updated cleanly!
    assert completed["slot_overrides"]["1"]["s01_t00"] == "用户手写锁定标题"
    assert completed["slot_overrides"]["1"]["s01_t01"] == "企业级 AI 工作流引擎"

    pushed = push_agent_state(
        "test_sess",
        pptx_path=pptx_v2,
        message="CLI sync push",
        cache_dir=cache_dir,
    )
    assert pushed["revision"] > completed["revision"]
    assert isinstance(detect_local_cli_agents(), list)
