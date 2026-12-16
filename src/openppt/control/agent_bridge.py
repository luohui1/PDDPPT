"""Shared Agent-coupled Studio session bridge (MCP + CLI + local CLI worker, zero external API key)."""
from __future__ import annotations

import base64
import copy
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import threading
import uuid
import zipfile
from typing import Any

from ..vault.credentials import get_cache_root

_SESSION_LOCK = threading.RLock()
_VALID_SID_RE = re.compile(r"[^A-Za-z0-9_-]+")
_MIDDLE_DOT_RE = re.compile(r"\s*[\u00b7\u30fb\uff65]\s*")
_ACTIVE_WORKERS: dict[str, threading.Thread] = {}


def _clean_text(val: Any) -> str:
    if val is None:
        return ""
    cleaned = _MIDDLE_DOT_RE.sub(" | ", str(val))
    return re.sub(r" {2,}", " ", cleaned).strip()


def _clean_nested(obj: Any) -> Any:
    if isinstance(obj, str):
        return _MIDDLE_DOT_RE.sub(" | ", obj)
    if isinstance(obj, list):
        return [_clean_nested(x) for x in obj]
    if isinstance(obj, tuple):
        return [_clean_nested(x) for x in obj]
    if isinstance(obj, dict):
        return {k: _clean_nested(v) for k, v in obj.items()}
    return obj


def _utc_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def sanitize_session_id(session_id: str | None = "active") -> str:
    raw = _VALID_SID_RE.sub("_", str(session_id or "active").strip()).strip("_")
    return (raw or "active")[:48]


def _resolve_sessions_root(cache_dir: Path | str | None = None) -> Path:
    root = Path(cache_dir) if cache_dir is not None else get_cache_root()
    return (root / "studio_sessions").resolve()


def resolve_session_dir(session_id: str | None = "active", *, cache_dir: Path | str | None = None) -> Path:
    sid = sanitize_session_id(session_id)
    d = _resolve_sessions_root(cache_dir) / sid
    d.mkdir(parents=True, exist_ok=True)
    return d


def detect_local_cli_agents() -> list[dict[str, Any]]:
    """Detect already-authenticated local coding-agent CLIs on the user's machine (zero API key config)."""
    agents: list[dict[str, Any]] = []
    for name, label in (
        ("codex", "Codex CLI (本机已登录会话)"),
        ("claude", "Claude Code CLI"),
    ):
        exe = shutil.which(name) or shutil.which(f"{name}.cmd") or shutil.which(f"{name}.exe")
        if exe:
            agents.append({
                "id": name,
                "label": label,
                "executable": exe,
                "requires_api_key": False,
                "available": True,
            })
    return agents


def _repo_root_hint() -> Path:
    return Path(__file__).resolve().parents[3]


def _default_session_doc(sid: str) -> dict[str, Any]:
    return {
        "session_id": sid,
        "revision": 0,
        "created_at": _utc_iso(),
        "updated_at": _utc_iso(),
        "updated_by": "studio",
        "topic": "",
        "mode": "flagship_3d",
        "style": "auto",
        "anchor_ref": None,
        "pptx_file": None,
        "pptx_sha256": None,
        "recipe": None,
        "slot_overrides": {},
        "locked_slots": {},
        "contract": None,
        "pending_requests": [],
        "completed_requests": [],
        "activity_log": [],
    }


def _atomic_write_json(path: Path, payload: dict[str, Any]) -> None:
    tmp = path.with_name(f".{path.name}.{os.getpid()}.{threading.get_ident()}.tmp")
    tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(str(tmp), str(path))


def _atomic_write_bytes(path: Path, data: bytes) -> str:
    tmp = path.with_name(f".{path.name}.{os.getpid()}.{threading.get_ident()}.tmp")
    tmp.write_bytes(data)
    os.replace(str(tmp), str(path))
    return hashlib.sha256(data).hexdigest()[:16]


def _read_session_doc_locked(session_dir: Path, sid: str) -> dict[str, Any]:
    meta_p = session_dir / "session.json"
    if meta_p.is_file():
        try:
            doc = json.loads(meta_p.read_text(encoding="utf-8"))
            if isinstance(doc, dict):
                doc.setdefault("session_id", sid)
                doc.setdefault("revision", 0)
                doc.setdefault("slot_overrides", {})
                doc.setdefault("locked_slots", {})
                doc.setdefault("pending_requests", [])
                doc.setdefault("completed_requests", [])
                doc.setdefault("activity_log", [])
                return doc
        except Exception:
            pass
    return _default_session_doc(sid)


def _append_activity(doc: dict[str, Any], *, actor: str, action: str, summary: str) -> None:
    log = list(doc.get("activity_log") or [])
    log.insert(0, {
        "ts": _utc_iso(),
        "actor": _clean_text(actor) or "studio",
        "action": _clean_text(action) or "update",
        "summary": _clean_text(summary),
    })
    doc["activity_log"] = log[:40]


def _refresh_contract_if_needed(
    pptx_p: Path,
    contract: dict[str, Any] | None,
    recipe: dict[str, Any] | None,
) -> dict[str, Any] | None:
    if contract is not None and isinstance(contract, dict) and contract.get("slides"):
        return _clean_nested(contract)
    if not pptx_p.is_file():
        return contract
    try:
        from ..rewriter.slot_contract import extract_slot_contract

        slide_scenes = None
        if isinstance(recipe, dict) and isinstance(recipe.get("slides"), list):
            slide_scenes = [
                {
                    "slide": int(sl.get("out_slide") or idx),
                    "target_scene": str(sl.get("target_scene") or "general_layout"),
                    "deck_name": str(sl.get("deck_name") or ""),
                    "orig_p": int(sl.get("orig_p") or idx),
                    "slide_ref": str(sl.get("slide_ref") or ""),
                }
                for idx, sl in enumerate(recipe["slides"], start=1)
                if isinstance(sl, dict)
            ]
        fresh = extract_slot_contract(pptx_p, slide_scenes=slide_scenes)
        if isinstance(recipe, dict):
            for k in ("topic", "mode", "resolved_style", "font_profile", "custom_palette", "anchor_ref", "keep_branding"):
                if k in recipe and recipe[k] is not None:
                    fresh[k] = copy.deepcopy(recipe[k])
        return _clean_nested(fresh)
    except Exception:
        return contract


def _preserve_locked_overrides(
    new_overrides: dict[str, Any] | None,
    existing_overrides: dict[str, Any] | None,
    locked_slots: dict[str, list[str]] | None,
) -> dict[str, dict[str, str]]:
    merged: dict[str, dict[str, str]] = {}
    if isinstance(existing_overrides, dict):
        for s_k, s_map in existing_overrides.items():
            if isinstance(s_map, dict):
                merged[str(s_k)] = {str(k): str(v) for k, v in s_map.items()}
    if isinstance(new_overrides, dict):
        for s_k, s_map in new_overrides.items():
            if not isinstance(s_map, dict):
                continue
            sk = str(s_k)
            locked_for_slide = set((locked_slots or {}).get(sk) or [])
            dest = merged.setdefault(sk, {})
            for slot_id, val in s_map.items():
                if str(slot_id) in locked_for_slide and str(slot_id) in dest:
                    continue
                dest[str(slot_id)] = _clean_text(val) if isinstance(val, str) else str(val)
    return merged


def _build_public_snapshot(
    doc: dict[str, Any],
    session_dir: Path,
    *,
    include_pptx: bool = False,
    include_contract: bool = True,
) -> dict[str, Any]:
    local_agents = detect_local_cli_agents()
    pptx_rel = doc.get("pptx_file")
    pptx_p = (session_dir / str(pptx_rel)) if pptx_rel else (session_dir / "current.pptx")
    has_pptx = bool(pptx_p.is_file())
    out: dict[str, Any] = {
        "session_id": doc["session_id"],
        "revision": int(doc.get("revision") or 0),
        "updated_at": doc.get("updated_at"),
        "updated_by": doc.get("updated_by"),
        "topic": doc.get("topic") or "",
        "mode": doc.get("mode") or "flagship_3d",
        "style": doc.get("style") or "auto",
        "anchor_ref": doc.get("anchor_ref"),
        "has_pptx": has_pptx,
        "pptx_path": str(pptx_p.resolve()) if has_pptx else None,
        "pptx_sha256": doc.get("pptx_sha256"),
        "file_is_source": doc.get("file_is_source", has_pptx and not doc.get("recipe")),
        "recipe": doc.get("recipe"),
        "slot_overrides": doc.get("slot_overrides") or {},
        "locked_slots": doc.get("locked_slots") or {},
        "pending_requests": list(doc.get("pending_requests") or []),
        "completed_requests": list(doc.get("completed_requests") or [])[:12],
        "activity_log": list(doc.get("activity_log") or [])[:20],
        "agent_connection": {
            "requires_api_key": False,
            "mcp_tools": [
                "openppt_studio_get_session",
                "openppt_studio_pull_requests",
                "openppt_studio_push_state",
                "openppt_studio_complete_request",
            ],
            "cli_handoff": f"openppt studio-inbox --session {doc['session_id']}",
            "cli_push": f"openppt studio-push --session {doc['session_id']}",
            "local_cli_agents": local_agents,
            "worker_running": doc["session_id"] in _ACTIVE_WORKERS and _ACTIVE_WORKERS[doc["session_id"]].is_alive(),
        },
    }
    if include_contract:
        out["contract"] = doc.get("contract")
    if include_pptx and has_pptx:
        raw_bytes = pptx_p.read_bytes()
        out["pptx_b64"] = base64.b64encode(raw_bytes).decode("ascii")
    return out


def report_studio_progress(
    session_id: str = "active", *, message: str, actor: str = "Agent",
    page: int | None = None, x: float | None = None, y: float | None = None,
    cache_dir: Path | str | None = None,
) -> dict[str, Any]:
    """Report work without changing the revision or touching the user's deck."""
    if page is not None and (type(page) is not int or page < 1):
        raise ValueError("page is one-based")
    if (x is None) != (y is None) or (x is not None and page is None):
        raise ValueError("a pointer requires page, x and y")
    if any(v is not None and (type(v) not in (int, float) or not 0 <= v <= 1) for v in (x, y)):
        raise ValueError("x and y must be fractions between 0 and 1")
    sid = sanitize_session_id(session_id)
    with _SESSION_LOCK:
        sdir = resolve_session_dir(sid, cache_dir=cache_dir)
        doc = _read_session_doc_locked(sdir, sid)
        name = _clean_text(actor)[:36] or "Agent"
        # CLI and MCP run in separate processes. Give each actor its own
        # atomic record so concurrent updates never replace another actor.
        key = hashlib.sha256(name.casefold().encode("utf-8")).hexdigest()[:24]
        path = sdir / ("progress.json" if name.casefold() == "agent" else f"progress-{key}.json")
        if not _clean_text(message):
            path.unlink(missing_ok=True)
            return {"session_id": sid, "progress": None}
        event = {"revision": int(doc.get("revision") or 0),
                 "ts": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
                 "actor": name, "message": _clean_text(message)[:180],
                 "page": page, "x": x, "y": y}
        _atomic_write_json(path, event)
        return {"session_id": sid, "progress": event}


def _recent_progress(sdir: Path, revision: int) -> dict[str, Any]:
    now = datetime.now(timezone.utc)
    active: list[dict[str, Any]] = []
    for path in sdir.glob("progress*.json"):
        try:
            if now.timestamp() - path.stat().st_mtime >= 30:
                continue
            event = json.loads(path.read_text(encoding="utf-8"))
            if not isinstance(event, dict) or event.get("revision") != revision:
                continue
            sent = datetime.fromisoformat(event["ts"].replace("Z", "+00:00"))
            if 0 <= (now - sent).total_seconds() < 30 and event.get("actor") and event.get("message"):
                active.append(event)
        except (OSError, ValueError, TypeError, KeyError, AttributeError):
            continue
    active.sort(key=lambda e: e["ts"], reverse=True)
    # Keep the latest single event for older Studio clients.
    return {"progress": active[0] if active else None, "active_agents": active}

def load_studio_session(
    session_id: str = "active",
    *,
    cache_dir: Path | str | None = None,
    include_pptx: bool = False,
    since_revision: int | None = None,
) -> dict[str, Any]:
    """Read the shared Agent-Workbench session state cleanly."""
    sid = sanitize_session_id(session_id)
    with _SESSION_LOCK:
        sdir = resolve_session_dir(sid, cache_dir=cache_dir)
        doc = _read_session_doc_locked(sdir, sid)
        rev = int(doc.get("revision") or 0)
        if since_revision is not None and int(since_revision) == rev:
            return {
                "unchanged": True,
                **_recent_progress(sdir, rev),
                "session_id": sid,
                "revision": rev,
                "updated_at": doc.get("updated_at"),
                "updated_by": doc.get("updated_by"),
                "pending_count": len(doc.get("pending_requests") or []),
                "worker_running": sid in _ACTIVE_WORKERS and _ACTIVE_WORKERS[sid].is_alive(),
            }
        snap = _build_public_snapshot(doc, sdir, include_pptx=include_pptx, include_contract=True)
        snap["unchanged"] = False
        snap.update(_recent_progress(sdir, rev))
        return snap


def sync_browser_session(
    session_id: str = "active",
    *,
    recipe: dict[str, Any] | None = None,
    slot_overrides: dict[str, Any] | None = None,
    locked_slots: dict[str, list[str]] | None = None,
    contract: dict[str, Any] | None = None,
    pptx_bytes: bytes | None = None,
    actor: str = "browser",
    summary: str = "同步画布状态到 Agent 会话",
    bump_revision: bool = True,
    expected_revision: int | None = None,
    cache_dir: Path | str | None = None,
) -> dict[str, Any]:
    """Persist Workbench state (pins, locks, uploaded deck, slot edits) for Agent access."""
    sid = sanitize_session_id(session_id)
    with _SESSION_LOCK:
        sdir = resolve_session_dir(sid, cache_dir=cache_dir)
        doc = _read_session_doc_locked(sdir, sid)
        if expected_revision is not None and int(doc.get("revision") or 0) != expected_revision:
            raise ValueError("Studio revision changed")
        if recipe is not None:
            clean_rec = _clean_nested(copy.deepcopy(recipe))
            doc["recipe"] = clean_rec
            doc["topic"] = _clean_text(clean_rec.get("topic") or doc.get("topic"))
            doc["mode"] = str(clean_rec.get("mode") or doc.get("mode") or "flagship_3d")
            doc["style"] = str(clean_rec.get("resolved_style") or clean_rec.get("style") or doc.get("style") or "auto")
            doc["anchor_ref"] = clean_rec.get("anchor_ref")
        if slot_overrides is not None:
            doc["slot_overrides"] = _clean_nested(copy.deepcopy(slot_overrides))
        if locked_slots is not None:
            norm_locks: dict[str, list[str]] = {}
            for k, arr in locked_slots.items():
                if isinstance(arr, list) and arr:
                    norm_locks[str(k)] = sorted({str(x) for x in arr if str(x).strip()})
            doc["locked_slots"] = norm_locks
        pptx_p = sdir / "current.pptx"
        if pptx_bytes:
            sha = _atomic_write_bytes(pptx_p, pptx_bytes)
            doc["file_is_source"] = recipe is None
            doc["pptx_file"] = "current.pptx"
            doc["pptx_sha256"] = sha
        if contract is not None:
            doc["contract"] = _clean_nested(copy.deepcopy(contract))
        elif doc.get("contract") is None and pptx_p.is_file():
            doc["contract"] = _refresh_contract_if_needed(pptx_p, None, doc.get("recipe"))

        doc["updated_at"] = _utc_iso()
        doc["updated_by"] = _clean_text(actor) or "browser"
        if bump_revision:
            doc["revision"] = int(doc.get("revision") or 0) + 1
        _append_activity(doc, actor=actor, action="sync", summary=summary)
        _atomic_write_json(sdir / "session.json", doc)
        return _build_public_snapshot(doc, sdir, include_pptx=False, include_contract=True)


def push_agent_state(
    session_id: str = "active",
    *,
    pptx_path: str | Path | None = None,
    recipe: dict[str, Any] | str | Path | None = None,
    slot_overrides: dict[str, Any] | str | Path | None = None,
    contract: dict[str, Any] | str | Path | None = None,
    actor: str = "openppt-agent",
    message: str = "Agent 已更新当前演示稿",
    complete_request_id: str | None = None,
    cache_dir: Path | str | None = None,
) -> dict[str, Any]:
    """Push generated or revised PPTX/recipe/overrides from an Agent straight to the open Studio canvas."""
    sid = sanitize_session_id(session_id)

    def _load_json_arg(val: Any) -> Any:
        if isinstance(val, (str, Path)) and str(val).strip():
            vp = Path(str(val))
            if vp.is_file():
                return json.loads(vp.read_text(encoding="utf-8"))
        return val

    rec_obj = _load_json_arg(recipe)
    ov_obj = _load_json_arg(slot_overrides)
    ctr_obj = _load_json_arg(contract)

    with _SESSION_LOCK:
        sdir = resolve_session_dir(sid, cache_dir=cache_dir)
        doc = _read_session_doc_locked(sdir, sid)
        if isinstance(rec_obj, dict):
            clean_rec = _clean_nested(copy.deepcopy(rec_obj))
            doc["recipe"] = clean_rec
            doc["topic"] = _clean_text(clean_rec.get("topic") or doc.get("topic"))
            doc["mode"] = str(clean_rec.get("mode") or doc.get("mode") or "flagship_3d")
            doc["style"] = str(clean_rec.get("resolved_style") or clean_rec.get("style") or doc.get("style") or "auto")
            doc["anchor_ref"] = clean_rec.get("anchor_ref")
        if isinstance(ov_obj, dict):
            doc["slot_overrides"] = _preserve_locked_overrides(
                ov_obj,
                doc.get("slot_overrides"),
                doc.get("locked_slots"),
            )
        pptx_dest = sdir / "current.pptx"
        if pptx_path is not None:
            src_p = Path(pptx_path).resolve()
            if not src_p.is_file():
                raise FileNotFoundError(f"PPTX not found for studio-push: {src_p}")
            with zipfile.ZipFile(str(src_p), "r") as zin:
                if "ppt/presentation.xml" not in zin.namelist():
                    raise ValueError(f"Invalid PPTX package (missing ppt/presentation.xml): {src_p}")
            sha = _atomic_write_bytes(pptx_dest, src_p.read_bytes())
            doc["pptx_file"] = "current.pptx"
            doc["pptx_sha256"] = sha
            doc["file_is_source"] = True
        elif rec_obj is not None or ov_obj is not None:
            doc["file_is_source"] = False
        doc["contract"] = _refresh_contract_if_needed(pptx_dest, ctr_obj if isinstance(ctr_obj, dict) else None, doc.get("recipe"))

        if complete_request_id:
            _mark_request_resolved_locked(doc, complete_request_id, status="completed", reply_message=message, actor=actor)

        doc["updated_at"] = _utc_iso()
        doc["updated_by"] = _clean_text(actor) or "openppt-agent"
        doc["revision"] = int(doc.get("revision") or 0) + 1
        _append_activity(doc, actor=actor, action="push", summary=message)
        _atomic_write_json(sdir / "session.json", doc)
        return _build_public_snapshot(doc, sdir, include_pptx=False, include_contract=True)


def _mark_request_resolved_locked(
    doc: dict[str, Any],
    request_id: str,
    *,
    status: str,
    reply_message: str,
    actor: str,
) -> bool:
    pending = list(doc.get("pending_requests") or [])
    completed = list(doc.get("completed_requests") or [])
    matched = None
    remaining: list[dict[str, Any]] = []
    for item in pending:
        if isinstance(item, dict) and item.get("request_id") == request_id:
            matched = dict(item)
        else:
            remaining.append(item)
    if matched is None:
        return False
    matched["status"] = status
    matched["completed_at"] = _utc_iso()
    matched["resolved_by"] = _clean_text(actor) or "openppt-agent"
    matched["reply"] = _clean_text(reply_message)
    doc["pending_requests"] = remaining
    completed.insert(0, matched)
    doc["completed_requests"] = completed[:30]
    return True


def pull_agent_inbox(session_id: str = "active", *, cache_dir: Path | str | None = None) -> dict[str, Any]:
    """Fetch pending Workbench requests plus locked-slot constraints for the active Agent."""
    sid = sanitize_session_id(session_id)
    with _SESSION_LOCK:
        sdir = resolve_session_dir(sid, cache_dir=cache_dir)
        doc = _read_session_doc_locked(sdir, sid)
        pptx_p = sdir / str(doc.get("pptx_file") or "current.pptx")
        return {
            "session_id": sid,
            "session_dir": str(sdir),
            "revision": int(doc.get("revision") or 0),
            "topic": doc.get("topic") or "",
            "mode": doc.get("mode") or "flagship_3d",
            "style": doc.get("style") or "auto",
            "anchor_ref": doc.get("anchor_ref"),
            "current_pptx_path": str(pptx_p.resolve()) if pptx_p.is_file() else None,
            "locked_slots": doc.get("locked_slots") or {},
            "slot_overrides": doc.get("slot_overrides") or {},
            "recipe": doc.get("recipe"),
            "pending_requests": list(doc.get("pending_requests") or []),
            "contract_slides_count": len(((doc.get("contract") or {}).get("slides") or [])),
        }


def complete_agent_request(
    session_id: str = "active",
    request_id: str = "",
    *,
    status: str = "completed",
    reply: str = "",
    pptx_path: str | Path | None = None,
    recipe: dict[str, Any] | str | Path | None = None,
    slot_overrides: dict[str, Any] | str | Path | None = None,
    contract: dict[str, Any] | str | Path | None = None,
    actor: str = "openppt-agent",
    cache_dir: Path | str | None = None,
) -> dict[str, Any]:
    """Complete a queued Workbench request and publish updated deck/state atomically."""
    sid = sanitize_session_id(session_id)
    eff_reply = _clean_text(reply) or ("已按请求更新演示稿" if status == "completed" else "请求未能自动执行")
    if pptx_path or recipe or slot_overrides or contract:
        snap = push_agent_state(
            sid,
            pptx_path=pptx_path,
            recipe=recipe,
            slot_overrides=slot_overrides,
            contract=contract,
            actor=actor,
            message=eff_reply,
            complete_request_id=request_id or None,
            cache_dir=cache_dir,
        )
        return snap

    with _SESSION_LOCK:
        sdir = resolve_session_dir(sid, cache_dir=cache_dir)
        doc = _read_session_doc_locked(sdir, sid)
        found = _mark_request_resolved_locked(doc, request_id, status=status, reply_message=eff_reply, actor=actor)
        if not found and request_id:
            raise KeyError(f"Request ID not found in pending queue: {request_id}")
        doc["updated_at"] = _utc_iso()
        doc["updated_by"] = _clean_text(actor) or "openppt-agent"
        doc["revision"] = int(doc.get("revision") or 0) + 1
        _append_activity(doc, actor=actor, action=status, summary=eff_reply)
        _atomic_write_json(sdir / "session.json", doc)
        return _build_public_snapshot(doc, sdir, include_pptx=False, include_contract=True)


def _run_local_codex_worker(
    *,
    sid: str,
    request_id: str,
    instruction: str,
    sdir: Path,
    cache_dir: Path | str | None,
) -> None:
    codex_exe = shutil.which("codex") or shutil.which("codex.cmd") or shutil.which("codex.exe")
    if not codex_exe:
        complete_agent_request(
            sid,
            request_id,
            status="failed",
            reply="未在本机 PATH 检测到 codex CLI，请直接使用当前对话 Agent 执行。",
            actor="local-cli-bridge",
            cache_dir=cache_dir,
        )
        return

    repo_root = _repo_root_hint()
    out_pptx = sdir / "worker_out.pptx"
    prompt = (
        f"OpenPPT Studio Workbench live request `{request_id}` in session `{sid}`.\n"
        f"Workspace repo: `{repo_root}`\n"
        f"Session directory: `{sdir}`\n"
        f"User instruction: {instruction}\n\n"
        "Steps:\n"
        f"1. Read `{sdir / 'session.json'}` (respect `locked_slots` so user-locked edits are preserved) and inspect `current.pptx` via `python -m openppt.cli`.\n"
        f"2. Apply the requested edits (update recipe, rewrite copy, swap slides, add native diagrams/charts) and save the resulting PPTX to `{out_pptx}`.\n"
        f"3. Run `python -m openppt.cli studio-reply --session {sid} --request-id {request_id} --pptx \"{out_pptx}\" --reply \"已完成请求并更新画布\"`.\n"
        "Do NOT configure or ask for external API keys; never emit middle dots."
    )
    cmd = [
        codex_exe,
        "-a",
        "never",
        "-c",
        'approval_policy="never"',
        "exec",
        "-s",
        "workspace-write",
        "-C",
        str(repo_root),
        "--add-dir",
        str(sdir),
        "-",
    ]
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    try:
        proc = subprocess.run(
            cmd,
            input=prompt,
            text=True,
            encoding="utf-8",
            errors="replace",
            capture_output=True,
            timeout=300,
            env=env,
        )
        inbox = pull_pending_safe(sid, cache_dir=cache_dir)
        still_pending = any(r.get("request_id") == request_id for r in inbox.get("pending_requests") or [])
        if still_pending:
            if proc.returncode == 0 and out_pptx.is_file():
                complete_agent_request(
                    sid,
                    request_id,
                    status="completed",
                    reply="本机 Codex CLI 已完成修改并同步回画布",
                    pptx_path=out_pptx,
                    actor="local-codex-cli",
                    cache_dir=cache_dir,
                )
            else:
                detail = (proc.stderr or proc.stdout or "").strip()[-240:]
                complete_agent_request(
                    sid,
                    request_id,
                    status="failed",
                    reply=f"本机 Codex CLI 执行结束但未推送结果 (rc={proc.returncode}): {detail or '请改用当前对话 Agent 接单'}",
                    actor="local-codex-cli",
                    cache_dir=cache_dir,
                )
    except Exception as exc:
        try:
            complete_agent_request(
                sid,
                request_id,
                status="failed",
                reply=f"本机 CLI 执行异常: {exc}",
                actor="local-codex-cli",
                cache_dir=cache_dir,
            )
        except Exception:
            pass


def pull_pending_safe(session_id: str = "active", *, cache_dir: Path | str | None = None) -> dict[str, Any]:
    try:
        return pull_agent_inbox(session_id, cache_dir=cache_dir)
    except Exception:
        return {"pending_requests": []}


def enqueue_agent_request(
    session_id: str = "active",
    *,
    instruction: str,
    selected_slide_idx: int = 0,
    focus_target: dict[str, Any] | None = None,
    recipe: dict[str, Any] | None = None,
    slot_overrides: dict[str, Any] | None = None,
    locked_slots: dict[str, list[str]] | None = None,
    contract: dict[str, Any] | None = None,
    execution_mode: str = "mcp_copilot",
    expected_revision: int | None = None,
    cache_dir: Path | str | None = None,
) -> dict[str, Any]:
    """Queue a generative/semantic user request from the Workbench for Agent execution (zero API key)."""
    sid = sanitize_session_id(session_id)
    clean_inst = _clean_text(instruction)
    if not clean_inst:
        raise ValueError("Missing required field: instruction")
    req_id = f"req_{uuid.uuid4().hex[:8]}"

    with _SESSION_LOCK:
        sdir = resolve_session_dir(sid, cache_dir=cache_dir)
        doc = _read_session_doc_locked(sdir, sid)
        if expected_revision is not None and int(doc.get("revision") or 0) != expected_revision:
            raise ValueError("Studio revision changed")
        if recipe is not None:
            clean_rec = _clean_nested(copy.deepcopy(recipe))
            doc["recipe"] = clean_rec
            doc["topic"] = _clean_text(clean_rec.get("topic") or doc.get("topic"))
            doc["mode"] = str(clean_rec.get("mode") or doc.get("mode") or "flagship_3d")
            doc["style"] = str(clean_rec.get("resolved_style") or clean_rec.get("style") or doc.get("style") or "auto")
            doc["anchor_ref"] = clean_rec.get("anchor_ref")
        if slot_overrides is not None:
            doc["slot_overrides"] = _clean_nested(copy.deepcopy(slot_overrides))
        if locked_slots is not None:
            doc["locked_slots"] = {
                str(k): sorted({str(x) for x in arr if str(x).strip()})
                for k, arr in locked_slots.items()
                if isinstance(arr, list) and arr
            }
        if contract is not None:
            doc["contract"] = _clean_nested(copy.deepcopy(contract))

        req_entry = {
            "request_id": req_id,
            "created_at": _utc_iso(),
            "status": "queued",
            "execution_mode": execution_mode,
            "selected_slide_idx": max(0, int(selected_slide_idx or 0)),
            "focus_target": _clean_nested(focus_target) if focus_target else None,
            "instruction": clean_inst,
        }
        pending = list(doc.get("pending_requests") or [])
        pending.append(req_entry)
        doc["pending_requests"] = pending[-20:]
        doc["updated_at"] = _utc_iso()
        doc["updated_by"] = "browser"
        doc["revision"] = int(doc.get("revision") or 0) + 1
        _append_activity(doc, actor="browser", action="request", summary=f"提交任务: {clean_inst[:80]}")
        _atomic_write_json(sdir / "session.json", doc)
        snap = _build_public_snapshot(doc, sdir, include_pptx=False, include_contract=True)

    worker_dispatched = False
    if execution_mode == "local_codex_cli" and detect_local_cli_agents():
        prev = _ACTIVE_WORKERS.get(sid)
        if prev is None or not prev.is_alive():
            th = threading.Thread(
                target=_run_local_codex_worker,
                kwargs={
                    "sid": sid,
                    "request_id": req_id,
                    "instruction": clean_inst,
                    "sdir": resolve_session_dir(sid, cache_dir=cache_dir),
                    "cache_dir": cache_dir,
                },
                daemon=True,
                name=f"openppt-codex-worker-{sid}",
            )
            _ACTIVE_WORKERS[sid] = th
            th.start()
            worker_dispatched = True

    snap["request"] = req_entry
    snap["worker_dispatched"] = worker_dispatched
    return snap
